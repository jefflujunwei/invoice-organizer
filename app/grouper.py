from __future__ import annotations

import itertools
import os
import re
from datetime import date, timedelta
from decimal import Decimal
from typing import Dict, List, Optional, Tuple

from .config import load_local_config
from .models import HeaderConfig, MissingRequirement, ParsedDoc, TripRow
from .utils import fmt_amount, round2, sanitize_filename, to_mmdd


def _parse_iso(d: str) -> Optional[date]:
    try:
        y, m, day = d.split("-")
        return date(int(y), int(m), int(day))
    except Exception:
        return None


def _extract_suffix_key(filename: str) -> str:
    """Extract Didi/Gaode pairing key from filename: '(1)', '(原始文件)', '', or '【...】'."""
    stem = os.path.splitext(filename)[0].strip()
    m_bracket = re.search(r"(【[^】]+】)", stem)
    if m_bracket:
        return m_bracket.group(1)
    m_paren = re.search(r"(\([^)]+\)|（[^）]+）)\s*$", stem)
    if m_paren:
        return m_paren.group(1).replace("（", "(").replace("）", ")")
    return "__BASE__"


def _same_amount(a: float, b: float) -> bool:
    return a > 0 and b > 0 and abs(a - b) < 0.011


def _merchant_overlap_score(inv: ParsedDoc, pay: ParsedDoc) -> int:
    inv_chars = set(re.findall(r"[\u4e00-\u9fff]", inv.merchant or ""))
    # Ignore generic business words when scoring merchant similarity
    stop = set("有限公司餐饮服务管理个体工商户新乡上海郑州高新区红旗区市省")
    inv_core = inv_chars - stop
    pay_text = (pay.merchant or "") + " " + (pay.raw_snippet or "")[:180]
    pay_chars = set(re.findall(r"[\u4e00-\u9fff]", pay_text)) - stop
    if not inv_core or not pay_chars:
        return 0
    return len(inv_core & pay_chars)


def pair_documents(docs: List[ParsedDoc], dining_date_mode: str = "payment") -> Tuple[List[ParsedDoc], List[str]]:
    """Pair ride invoices <-> itineraries, and dining invoices <-> payment screenshots
    (supporting BOTH 1-to-1 exact payments AND 1-to-N split payments such as voucher + WeChat Pay)."""
    warnings: List[str] = []

    for d in docs:
        d.pair_id = None
        d.pair_group_ids = []
        d.pair_status = "na"
        d.is_split_payment = False

    # 1. Pair ride_invoice <-> ride_itinerary
    ride_invs = [d for d in docs if d.included and d.doc_type == "ride_invoice"]
    ride_itis = [d for d in docs if d.included and d.doc_type == "ride_itinerary"]
    used_itis: set[str] = set()
    used_invs: set[str] = set()

    def _bind_ride(inv: ParsedDoc, iti: ParsedDoc):
        inv.pair_id = iti.id
        iti.pair_id = inv.id
        inv.pair_group_ids = [iti.id]
        iti.pair_group_ids = [inv.id]
        inv.pair_status = "paired"
        iti.pair_status = "paired"
        if iti.date:
            inv.date = iti.date
            inv.mmdd = to_mmdd(iti.date)
        if iti.time:
            inv.time = iti.time
        if iti.city:
            inv.city = iti.city
        inv.warnings = [w for w in inv.warnings if "行程单" not in w]
        iti.warnings = [w for w in iti.warnings if "发票" not in w]
        used_invs.add(inv.id)
        used_itis.add(iti.id)

    iti_by_key: Dict[str, List[ParsedDoc]] = {}
    for iti in ride_itis:
        iti_by_key.setdefault(_extract_suffix_key(iti.source_name), []).append(iti)

    for inv in ride_invs:
        key = _extract_suffix_key(inv.source_name)
        for iti in iti_by_key.get(key, []):
            if iti.id not in used_itis and _same_amount(inv.amount, iti.amount):
                _bind_ride(inv, iti)
                break

    for inv in ride_invs:
        if inv.id in used_invs:
            continue
        for iti in ride_itis:
            if iti.id not in used_itis and _same_amount(inv.amount, iti.amount) and inv.invoice_date and inv.invoice_date == iti.invoice_date:
                _bind_ride(inv, iti)
                break

    for inv in ride_invs:
        if inv.id in used_invs:
            continue
        for iti in ride_itis:
            if iti.id not in used_itis and _same_amount(inv.amount, iti.amount):
                _bind_ride(inv, iti)
                break

    for inv in ride_invs:
        if inv.id not in used_invs:
            inv.pair_status = "missing_partner"
            if "未匹配到行程单" not in inv.warnings:
                inv.warnings.append("未匹配到行程单")
            warnings.append(f"网约车发票 [{inv.source_name}] (¥{fmt_amount(inv.amount)}) 未匹配到行程单")

    for iti in ride_itis:
        if iti.id not in used_itis:
            iti.pair_status = "missing_partner"
            if "未匹配到发票" not in iti.warnings:
                iti.warnings.append("未匹配到发票")
            warnings.append(f"网约车行程单 [{iti.source_name}] ({iti.date} ¥{fmt_amount(iti.amount)}) 未匹配到发票")

    # 2. Pair dining_invoice <-> dining_payment (Pass A: 1-to-1 exact match)
    din_invs = [d for d in docs if d.included and d.doc_type == "dining_invoice"]
    din_pays = [d for d in docs if d.included and d.doc_type == "dining_payment"]
    used_pays: set[str] = set()
    matched_invs: set[str] = set()

    for inv in din_invs:
        best_pay: Optional[ParsedDoc] = None
        best_score = -1
        inv_dt = _parse_iso(inv.invoice_date or inv.date)

        for pay in din_pays:
            if pay.id in used_pays:
                continue
            if not _same_amount(inv.amount, pay.amount):
                continue
            score = 10
            pay_dt = _parse_iso(pay.date)
            if inv_dt and pay_dt:
                diff = abs((inv_dt - pay_dt).days)
                if diff <= 1:
                    score += 20
                elif diff <= 7:
                    score += 10
                elif diff <= 30:
                    score += 2
            score += min(_merchant_overlap_score(inv, pay) * 4, 20)
            if score > best_score:
                best_score = score
                best_pay = pay

        if best_pay is not None:
            inv.pair_id = best_pay.id
            best_pay.pair_id = inv.id
            inv.pair_group_ids = [best_pay.id]
            best_pay.pair_group_ids = [inv.id]
            inv.pair_status = "paired"
            best_pay.pair_status = "paired"
            used_pays.add(best_pay.id)
            matched_invs.add(inv.id)

            pay_date = best_pay.date
            inv_date = inv.invoice_date or inv.date
            if pay_date and inv_date and pay_date != inv_date:
                note = f"消费日{pay_date[5:]}，开票日{inv_date[5:]}"
                inv.notes = note
                best_pay.notes = note
                warnings.append(
                    f"餐饮 [{inv.merchant or inv.source_name}] (¥{fmt_amount(inv.amount)}) 消费日({pay_date})与开票日({inv_date})不同，当前按"
                    + ("消费日" if dining_date_mode == "payment" else "开票日")
                    + "命名"
                )
            eff_date = pay_date if (dining_date_mode == "payment" and pay_date) else (inv_date or pay_date)
            if eff_date:
                inv.date = eff_date
                inv.mmdd = to_mmdd(eff_date)
                best_pay.date = eff_date
                best_pay.mmdd = to_mmdd(eff_date)
            if not best_pay.city and inv.city:
                best_pay.city = inv.city
            inv.warnings = [w for w in inv.warnings if "支付截图" not in w]
            best_pay.warnings = [w for w in best_pay.warnings if "餐饮发票" not in w]

    # Pass B: 1-to-N split-payment matching (e.g., voucher ¥285 + WeChat Pay ¥208 == ¥493!)
    for inv in din_invs:
        if inv.id in matched_invs or inv.amount <= 0:
            continue
        rem_pays = [p for p in din_pays if p.id not in used_pays and p.amount > 0 and p.amount < inv.amount]
        if len(rem_pays) < 2:
            continue

        best_combo: Optional[Tuple[ParsedDoc, ...]] = None
        best_combo_score = -1
        inv_dt = _parse_iso(inv.invoice_date or inv.date)

        for r_size in (2, 3):
            if len(rem_pays) < r_size:
                break
            for combo in itertools.combinations(rem_pays, r_size):
                total = sum((Decimal(str(p.amount)) for p in combo), Decimal("0"))
                if abs(float(total) - inv.amount) >= 0.011:
                    continue
                # Score combo by merchant overlap & date proximity
                m_score = sum(_merchant_overlap_score(inv, p) for p in combo)
                d_score = 0
                for p in combo:
                    p_dt = _parse_iso(p.date)
                    if inv_dt and p_dt:
                        diff = abs((inv_dt - p_dt).days)
                        if diff <= 3:
                            d_score += 20
                        elif diff <= 10:
                            d_score += 10
                        elif diff > 45:
                            d_score -= 30
                score = m_score * 5 + d_score
                if score > best_combo_score and (m_score > 0 or d_score > 0):
                    best_combo_score = score
                    best_combo = combo

        if best_combo is not None:
            combo_list = sorted(best_combo, key=lambda x: (0 if x.date else 1, x.amount))
            inv.pair_id = combo_list[0].id
            inv.pair_group_ids = [p.id for p in combo_list]
            inv.pair_status = "paired"
            inv.is_split_payment = True
            matched_invs.add(inv.id)

            # Determine actual payment date from whichever payment screenshot has an explicit payment date
            explicit_dates = [p.date for p in combo_list if p.date]
            pay_date = explicit_dates[0] if explicit_dates else ""
            inv_date = inv.invoice_date or inv.date
            eff_date = pay_date if (dining_date_mode == "payment" and pay_date) else (inv_date or pay_date)
            if eff_date:
                inv.date = eff_date
                inv.mmdd = to_mmdd(eff_date)

            amt_expr = "+".join(fmt_amount(p.amount) for p in combo_list)
            date_diff_str = f"，消费日{pay_date[5:]}，开票日{inv_date[5:]}" if (pay_date and inv_date and pay_date != inv_date) else ""
            inv.notes = f"拼单支付({amt_expr}={fmt_amount(inv.amount)}){date_diff_str}"
            inv.warnings = [w for w in inv.warnings if "支付截图" not in w]

            for p in combo_list:
                used_pays.add(p.id)
                p.pair_id = inv.id
                p.pair_group_ids = [inv.id]
                p.pair_status = "paired"
                p.is_split_payment = True
                if eff_date:
                    p.date = eff_date
                    p.mmdd = to_mmdd(eff_date)
                if not p.city and inv.city:
                    p.city = inv.city
                p.notes = f"拼单支付(¥{fmt_amount(p.amount)}/{fmt_amount(inv.amount)}){date_diff_str}"
                p.warnings = [w for w in p.warnings if "日期" not in w and "支付" not in w and "餐饮发票" not in w]

            if pay_date and inv_date and pay_date != inv_date:
                warnings.append(
                    f"餐饮 [{inv.merchant or inv.source_name}] (¥{fmt_amount(inv.amount)}) 已自动匹配拼单支付({amt_expr})；消费日({pay_date})与开票日({inv_date})不同，当前按"
                    + ("消费日" if dining_date_mode == "payment" else "开票日")
                    + "命名"
                )

    for inv in din_invs:
        if inv.id not in matched_invs:
            inv.pair_status = "missing_partner"
            inv.warnings = [w for w in inv.warnings if "支付截图" not in w] + ["缺少对应支付记录截图"]
            warnings.append(f"餐饮发票 [{inv.merchant or inv.source_name}] ({inv.date} ¥{fmt_amount(inv.amount)}) 缺少支付记录截图")

    for pay in din_pays:
        if pay.id not in used_pays:
            pay.pair_status = "missing_partner"
            pay.warnings = [w for w in pay.warnings if "餐饮发票" not in w] + ["未匹配到对应餐饮发票"]
            warnings.append(f"支付截图 [{pay.source_name}] ({pay.date or '无日期'} ¥{fmt_amount(pay.amount)}) 未匹配到餐饮发票")

    # 3. Pair optional hotel_folio <-> hotel_invoice & match hotel_order_ref stay dates
    hot_invs = [d for d in docs if d.included and d.doc_type == "hotel_invoice"]
    hot_folios = [d for d in docs if d.included and d.doc_type == "hotel_folio"]
    used_folios: set[str] = set()
    for inv in hot_invs:
        for fol in hot_folios:
            if fol.id not in used_folios and _same_amount(inv.amount, fol.amount):
                inv.pair_id = fol.id
                fol.pair_id = inv.id
                inv.pair_status = "paired"
                fol.pair_status = "paired"
                if fol.date:
                    inv.date = fol.date
                    inv.mmdd = to_mmdd(fol.date)
                if not fol.city and inv.city:
                    fol.city = inv.city
                fol.warnings = [w for w in fol.warnings if "住宿发票" not in w]
                used_folios.add(fol.id)
                break

    for fol in hot_folios:
        if fol.id not in used_folios:
            fol.pair_status = "missing_partner"
            fol.warnings = [w for w in fol.warnings if "住宿发票" not in w] + ["未匹配到对应住宿发票"]
            warnings.append(f"住宿水单 [{fol.source_name}] ({fol.date or '无日期'} ¥{fmt_amount(fol.amount)}) 未匹配到住宿发票")

    # Match actual check-in/check-out stays from any hotel_order_ref screenshots in the folder
    raw_stays: List[dict] = []
    seen_stay_keys: set[tuple] = set()
    for d in docs:
        if d.doc_type == "hotel_order_ref" and d.hotel_stays:
            for st in d.hotel_stays:
                if st.get("nights", 0) >= 1:
                    k = (st["checkin"], st["checkout"], st["nights"], st.get("city", ""))
                    if k not in seen_stay_keys:
                        seen_stay_keys.add(k)
                        raw_stays.append(dict(st))

    if raw_stays and hot_invs:
        # Merge consecutive stays in same city (e.g. 07.22-07.23 + 07.23-07.24 -> 07.22-07.24, 2 nights)
        raw_stays.sort(key=lambda s: (s.get("city", ""), s["checkin"], s["checkout"]))
        merged_stays: List[dict] = []
        for st in raw_stays:
            if (
                merged_stays
                and merged_stays[-1].get("city", "") == st.get("city", "")
                and merged_stays[-1]["checkout"] == st["checkin"]
            ):
                merged_stays[-1]["checkout"] = st["checkout"]
                merged_stays[-1]["nights"] += st["nights"]
            else:
                merged_stays.append(dict(st))

        used_stay_idxs: set[int] = set()
        # Match hotel invoices (sorted by invoice_date asc, days desc so multi-night exact checkout matches first)
        for inv in sorted(hot_invs, key=lambda x: (x.invoice_date or x.date, -x.days)):
            inv_dt = _parse_iso(inv.invoice_date or inv.date)
            if not inv_dt:
                continue
            best_idx = None
            best_diff = 9999
            for idx, st in enumerate(merged_stays):
                if idx in used_stay_idxs:
                    continue
                if inv.city and st.get("city") and inv.city != st["city"]:
                    continue
                if st["nights"] != inv.days:
                    continue
                co_dt = _parse_iso(st["checkout"])
                if not co_dt or co_dt > inv_dt + timedelta(days=1):
                    continue
                diff = (inv_dt - co_dt).days
                if diff < best_diff:
                    best_diff = diff
                    best_idx = idx
            if best_idx is not None:
                used_stay_idxs.add(best_idx)
                st = merged_stays[best_idx]
                ci_s = st["checkin"][5:].replace("-", ".")
                co_s = st["checkout"][5:].replace("-", ".")
                inv.stay_range = f"{ci_s}-{co_s}"
                inv.stay_checkout = st["checkout"]
                inv.date = st["checkout"]
                inv.mmdd = to_mmdd(st["checkout"])
                inv.notes = f"实际入住 {inv.stay_range}（开票日 {(inv.invoice_date or '')[5:]}）"

    return docs, warnings


def build_target_name(doc: ParsedDoc, all_docs_by_id: Dict[str, ParsedDoc] | None = None) -> str:
    mmdd = doc.mmdd or to_mmdd(doc.date) or "0000"
    amt = fmt_amount(doc.amount) if doc.amount else "0"
    dt = doc.doc_type

    if dt == "rail":
        route = f"{doc.from_city}-{doc.to_city}" if (doc.from_city or doc.to_city) else "未知行程"
        base = f"{mmdd} 高铁 {route} {amt}"
    elif dt == "flight":
        route = f"{doc.from_city}-{doc.to_city}" if (doc.from_city or doc.to_city) else "未知航线"
        base = f"{mmdd} 飞机 {route} {amt}"
    elif dt == "ride_invoice":
        base = f"{mmdd} 网约车 {amt}"
    elif dt == "ride_itinerary":
        base = f"{mmdd} 网约车 {amt}行程单"
    elif dt == "hotel_invoice":
        city_part = f" {doc.city}" if doc.city else ""
        base = f"{mmdd} 住宿{city_part} {amt}"
    elif dt == "hotel_folio":
        city_part = f" {doc.city}" if doc.city else ""
        base = f"{mmdd} 住宿{city_part} {amt}水单"
    elif dt == "dining_invoice":
        base = f"{mmdd} 餐饮 {amt}"
    elif dt == "dining_payment":
        if doc.is_split_payment and doc.pair_id and all_docs_by_id and doc.pair_id in all_docs_by_id:
            parent_amt = fmt_amount(all_docs_by_id[doc.pair_id].amount)
            base = f"{mmdd} 餐饮 {parent_amt}支付记录({amt})"
        else:
            base = f"{mmdd} 餐饮 {amt}支付记录"
    else:
        stem = os.path.splitext(doc.source_name)[0]
        base = f"{mmdd} 其他 {stem}" if mmdd != "0000" else stem

    return sanitize_filename(base) + ".pdf"


def assign_target_names_and_sort(docs: List[ParsedDoc]) -> List[ParsedDoc]:
    """Assign standardized renamed .pdf filenames and resolve any collisions."""
    type_priority = {
        "hotel_invoice": 10,
        "hotel_folio": 11,
        "ride_invoice": 20,
        "ride_itinerary": 21,
        "dining_invoice": 30,
        "dining_payment": 31,
        "flight": 40,
        "rail": 50,
        "other": 90,
    }

    doc_by_id = {d.id: d for d in docs}
    for d in docs:
        d.mmdd = to_mmdd(d.date) or d.mmdd
        d.target_name = build_target_name(d, doc_by_id)

    def _group_amount(d: ParsedDoc) -> float:
        if d.doc_type == "dining_payment" and d.is_split_payment and d.pair_id in doc_by_id:
            return doc_by_id[d.pair_id].amount
        if d.doc_type in ("ride_invoice", "ride_itinerary", "dining_invoice", "dining_payment"):
            return d.amount
        return 0.0

    # Sort chronologically; keep invoice immediately followed by its itinerary / payment screenshot(s)
    docs.sort(key=lambda d: (
        d.mmdd or "9999",
        type_priority.get(d.doc_type, 80) // 10,
        _group_amount(d),
        type_priority.get(d.doc_type, 80),
        d.time or "99:99",
        d.target_name,
    ))

    # Deduplicate target_name collisions safely (preserving paired suffix consistency)
    seen: Dict[str, int] = {}
    suffix_for_pair: Dict[str, str] = {}

    for d in docs:
        if not d.included:
            continue
        if d.doc_type in ("ride_itinerary", "dining_payment", "hotel_folio") and not d.is_split_payment and d.pair_id in suffix_for_pair:
            suf = suffix_for_pair[d.pair_id]
            if suf:
                stem, ext = os.path.splitext(d.target_name)
                if d.doc_type == "ride_itinerary" and stem.endswith("行程单"):
                    d.target_name = f"{stem[:-3]}{suf}行程单{ext}"
                elif d.doc_type == "dining_payment" and stem.endswith("支付记录"):
                    d.target_name = f"{stem[:-4]}{suf}支付记录{ext}"
                elif d.doc_type == "hotel_folio" and stem.endswith("水单"):
                    d.target_name = f"{stem[:-2]}{suf}水单{ext}"
                else:
                    d.target_name = f"{stem}{suf}{ext}"

        key = d.target_name.lower()
        if key in seen:
            seen[key] += 1
            idx = seen[key]
            suf = f"({idx})"
            stem, ext = os.path.splitext(d.target_name)
            d.target_name = f"{stem}{suf}{ext}"
            if d.doc_type in ("ride_invoice", "dining_invoice", "hotel_invoice"):
                suffix_for_pair[d.id] = suf
        else:
            seen[key] = 1
            if d.doc_type in ("ride_invoice", "dining_invoice", "hotel_invoice"):
                suffix_for_pair[d.id] = ""

    return docs


def _dec_sum(vals: List[float]) -> float:
    s = sum((Decimal(str(v)) for v in vals), Decimal("0"))
    return round2(float(s))


def get_standalone_unpaired_dining_payments(docs: List[ParsedDoc]) -> List[ParsedDoc]:
    """Return included unpaired dining_payment docs not already covered by a larger unpaired
    dining_invoice from the same merchant (split-payment partial piece). Ensuring these are synced
    into trip_rows guarantees all dining expenses appear in the travel reimbursement sheet."""
    active = [d for d in docs if d.included]
    unpaired_invs = [d for d in active if d.doc_type == "dining_invoice" and d.pair_status != "paired" and d.amount > 0]
    unpaired_pays = [d for d in active if d.doc_type == "dining_payment" and d.pair_status != "paired" and d.amount > 0]

    standalone: List[ParsedDoc] = []
    for p in unpaired_pays:
        is_partial_of_existing_inv = any(
            inv.amount > p.amount and _merchant_overlap_score(inv, p) > 0
            for inv in unpaired_invs
        )
        if not is_partial_of_existing_inv:
            standalone.append(p)
    return standalone


def build_trip_rows(docs: List[ParsedDoc]) -> Tuple[List[TripRow], List[str]]:
    """Aggregate parsed documents into Excel reimbursement rows (one-way trip day logic)."""
    warnings: List[str] = []
    active = [d for d in docs if d.included]
    cfg = load_local_config()
    home_city = (cfg.get("home_city") or "上海").strip()

    transits = [d for d in active if d.doc_type in ("rail", "flight")]
    rides = [d for d in active if d.doc_type == "ride_invoice"]
    hotels = [d for d in active if d.doc_type == "hotel_invoice"]
    dinings = [d for d in active if d.doc_type == "dining_invoice"]
    standalone_din_pays = get_standalone_unpaired_dining_payments(active)
    others = [d for d in active if d.doc_type == "other" and d.amount > 0]

    transit_by_date: Dict[str, List[ParsedDoc]] = {}
    for d in transits:
        if d.date:
            transit_by_date.setdefault(d.date, []).append(d)

    rows_by_date: Dict[str, TripRow] = {}
    remarks_by_date: Dict[str, List[str]] = {}

    for d_str in sorted(transit_by_date.keys()):
        legs = sorted(transit_by_date[d_str], key=lambda x: (x.time or "99:99", x.doc_type != "flight"))
        dt = _parse_iso(d_str)
        first_leg = legs[0]
        last_leg = legs[-1]

        has_flight = any(x.doc_type == "flight" for x in legs)
        has_rail = any(x.doc_type == "rail" for x in legs)
        t_type = "飞机+高铁" if (has_flight and has_rail) else ("飞机" if has_flight else "高铁")

        dep_place = first_leg.from_city
        arr_place = last_leg.to_city
        row_notes: List[str] = []
        if dep_place == arr_place and len(legs) >= 2:
            mid = legs[0].to_city
            if mid and mid != dep_place:
                row_notes.append(f"当日往返({dep_place}-{mid}-{arr_place})")

        rows_by_date[d_str] = TripRow(
            id=f"row_{d_str}",
            dep_month=dt.month if dt else None,
            dep_day=dt.day if dt else None,
            dep_time=first_leg.time,
            dep_place=dep_place,
            arr_month=dt.month if dt else None,
            arr_day=dt.day if dt else None,
            arr_time="",
            arr_place=arr_place,
            transit_type=t_type,
            transit_amount=_dec_sum([x.amount for x in legs]),
            doc_ids=[x.id for x in legs],
        )
        remarks_by_date[d_str] = row_notes

    sorted_transit_dates = sorted(rows_by_date.keys())

    def _find_attach_date(target_date_str: str, prefer: str = "same_or_next", max_after: int = 4, max_before: int = 2) -> Optional[str]:
        if target_date_str in rows_by_date:
            return target_date_str
        t_dt = _parse_iso(target_date_str)
        if not t_dt or not sorted_transit_dates:
            return None
        after_cands = []
        before_cands = []
        for td in sorted_transit_dates:
            td_dt = _parse_iso(td)
            if not td_dt:
                continue
            diff = (td_dt - t_dt).days
            if 0 < diff <= max_after:
                after_cands.append((diff, td))
            elif -max_before <= diff < 0:
                before_cands.append((-diff, td))
        if prefer == "same_or_next":
            if after_cands:
                return min(after_cands)[1]
            if before_cands:
                return min(before_cands)[1]
        else:
            all_cands = after_cands + before_cands
            if all_cands:
                return min(all_cands)[1]
        return None

    def _ensure_standalone_row(d_str: str, place: str = "") -> TripRow:
        if d_str not in rows_by_date:
            dt = None if d_str == "9999-12-31" else _parse_iso(d_str)
            rows_by_date[d_str] = TripRow(
                id=f"row_{d_str}",
                dep_month=dt.month if dt else None,
                dep_day=dt.day if dt else None,
                dep_time="",
                dep_place=place,
                arr_month=dt.month if dt else None,
                arr_day=dt.day if dt else None,
                arr_time="",
                arr_place=place,
            )
            remarks_by_date[d_str] = []
        return rows_by_date[d_str]

    for r in rides:
        if not r.date:
            continue
        if r.date in rows_by_date:
            target = r.date
        else:
            r_dt = _parse_iso(r.date)
            attached = None
            if r_dt:
                prev_t = [td for td in sorted_transit_dates if td < r.date]
                next_t = [td for td in sorted_transit_dates if td > r.date]
                if prev_t and next_t:
                    p_dt = _parse_iso(prev_t[-1])
                    n_dt = _parse_iso(next_t[0])
                    if p_dt and n_dt and (n_dt - p_dt).days <= 6:
                        attached = next_t[0]
            if attached:
                target = attached
                remarks_by_date[target].append(f"含{r.date[5:]}网约车{fmt_amount(r.amount)}元")
            else:
                target = r.date
                _ensure_standalone_row(target, r.city)
                remarks_by_date[target].append("仅有网约车票据（如待补高铁/机票请核对）")

        row = rows_by_date[target]
        row.taxi_label = "出租车"
        row.taxi_amount = _dec_sum([row.taxi_amount or 0.0, r.amount])
        row.doc_ids.append(r.id)

    hotels_by_attach: Dict[str, List[ParsedDoc]] = {}
    for h in hotels:
        anchor_date = h.stay_checkout or h.date
        if not anchor_date:
            continue
        target = _find_attach_date(anchor_date, prefer="same_or_next", max_after=4, max_before=2)
        if not target:
            target = anchor_date
            _ensure_standalone_row(target, h.city)
        hotels_by_attach.setdefault(target, []).append(h)

    for target, h_list in hotels_by_attach.items():
        row = rows_by_date[target]
        types = sorted(set(h.tax_type for h in h_list if h.tax_type))
        row.hotel_type = "+".join(types) if types else "普票"
        row.hotel_amount = _dec_sum([row.hotel_amount or 0.0] + [h.amount for h in h_list])

        prev_transits = [td for td in sorted_transit_dates if td < target]
        prev_td = _parse_iso(prev_transits[-1]) if prev_transits else None

        if len(h_list) == 1:
            h = h_list[0]
            city_str = f"{h.city}" if h.city else ""
            if h.stay_range:
                remarks_by_date[target].append(f"{city_str}住宿为{h.stay_range}")
            else:
                h_dt = _parse_iso(h.date)
                if h_dt and h.days >= 1:
                    checkin = h_dt - timedelta(days=h.days)
                    ci_str = f"{checkin.month:02d}.{checkin.day:02d}"
                    co_str = f"{h_dt.month:02d}.{h_dt.day:02d}"
                    note = f"{city_str}住宿为{ci_str}-{co_str}"
                    if prev_td and checkin != prev_td and abs((h_dt - prev_td).days) <= 6:
                        note += "（入住日期请核对）"
                        warnings.append(f"住宿 [{h.source_name}] ({h.date} {h.days}天 ¥{fmt_amount(h.amount)}) 推断入住为 {ci_str}-{co_str}，与前次出发日 {prev_td.strftime('%m.%d')} 有差异，请核对")
                    remarks_by_date[target].append(note)
        else:
            parts = []
            for h in h_list:
                if h.stay_range:
                    ci_co = h.stay_range
                else:
                    h_dt = _parse_iso(h.date)
                    ci_co = ""
                    if h_dt and h.days >= 1:
                        checkin = h_dt - timedelta(days=h.days)
                        ci_co = f"{checkin.month:02d}.{checkin.day:02d}-{h_dt.month:02d}.{h_dt.day:02d}"
                parts.append(f"{h.city or ''}住宿{h.days}晚¥{fmt_amount(h.amount)}({ci_co})")
            all_known = all(bool(h.stay_range) for h in h_list)
            remarks_by_date[target].append("；".join(parts) + ("" if all_known else "（多张住宿票，入住日期请核对）"))
            if not all_known:
                warnings.append(f"{target} 关联了 {len(h_list)} 张住宿发票，请在 Excel 预览中核对入住日期与归属行")

        for h in h_list:
            row.doc_ids.append(h.id)

    def _short_merchant(name: str) -> str:
        s = (name or "").strip()
        if not s:
            return ""
        return s[:12] + ("…" if len(s) > 12 else "")

    all_billable_dinings: List[Tuple[ParsedDoc, bool]] = [(d, False) for d in dinings] + [
        (p, True) for p in standalone_din_pays
    ]

    for dn, is_pay_only in all_billable_dinings:
        eff_date = dn.date or dn.invoice_date or ""
        kind_label = "餐饮支付记录" if is_pay_only else "餐饮发票"
        missing_suffix = "（缺餐饮发票）" if is_pay_only else ("（缺支付截图）" if dn.pair_status == "missing_partner" else "")
        merch = _short_merchant(dn.merchant)
        merch_part = f"[{merch}]" if merch else ""
        amt_text = f"{fmt_amount(dn.amount)}元" if dn.amount > 0 else "（金额待补）"

        if not eff_date:
            target = "9999-12-31"
            _ensure_standalone_row(target, dn.city)
            remarks_by_date[target].append(f"{dn.city}{kind_label}{merch_part}{amt_text}{missing_suffix}（日期待补）")
            warnings.append(f"餐饮 [{dn.merchant or dn.source_name}] (¥{fmt_amount(dn.amount)}) 缺少日期，已放入报销单末尾单独行，请补全日期")
        elif eff_date in rows_by_date and rows_by_date[eff_date].transit_type:
            target = eff_date
            remarks_by_date[target].append(f"含当天{dn.city}{kind_label}{merch_part}{amt_text}{missing_suffix}")
        else:
            dn_dt = _parse_iso(eff_date)
            attached = None
            if dn_dt and (not home_city or dn.city != home_city):
                attached = _find_attach_date(eff_date, prefer="same_or_next", max_after=4, max_before=2)
            if attached:
                target = attached
                remarks_by_date[target].append(f"含{eff_date[5:]}{dn.city}{kind_label}{merch_part}{amt_text}{missing_suffix}")
            else:
                target = eff_date
                _ensure_standalone_row(target, dn.city)
                remarks_by_date[target].append(f"{eff_date[5:]}{dn.city}{kind_label}{merch_part}{amt_text}{missing_suffix}（请核对归属行程）")
                warnings.append(f"餐饮 [{dn.merchant or dn.source_name}] ({eff_date} {dn.city} ¥{fmt_amount(dn.amount)}) 未处于差旅行程日，已单独列行并计入报销单，可按需调整")

        row = rows_by_date[target]
        row.meal_days = (row.meal_days or 0) + 1
        row.meal_amount = _dec_sum([row.meal_amount or 0.0, dn.amount])
        row.doc_ids.append(dn.id)

    for ot in others:
        target = ot.date or "9999-12-31"
        row = _ensure_standalone_row(target, ot.city)
        row.other_item = (row.other_item + "、" if row.other_item else "") + (ot.merchant or "其他")
        row.other_amount = _dec_sum([row.other_amount or 0.0, ot.amount])
        row.doc_ids.append(ot.id)

    final_rows: List[TripRow] = []
    for d_str in sorted(rows_by_date.keys()):
        row = rows_by_date[d_str]
        if remarks_by_date.get(d_str):
            row.remark = "；".join(remarks_by_date[d_str])
        final_rows.append(row)

    return final_rows, warnings


def collect_missing_requirements(docs: List[ParsedDoc]) -> List[MissingRequirement]:
    """Collect explicit, actionable missing-pair items that must be supplemented before generation."""
    active = [d for d in docs if d.included]
    unpaired_din_invs = [d for d in active if d.doc_type == "dining_invoice" and d.pair_status == "missing_partner"]
    unpaired_din_pays = [d for d in active if d.doc_type == "dining_payment" and d.pair_status == "missing_partner"]

    items: List[MissingRequirement] = []

    for d in active:
        if d.pair_status != "missing_partner":
            continue

        amt_str = fmt_amount(d.amount) if d.amount else "未知"
        date_str = d.date or d.invoice_date or ""

        if d.doc_type == "dining_invoice":
            cand_hint = ""
            inv_dt = _parse_iso(d.invoice_date or d.date)
            likely_pays = []
            for p in unpaired_din_pays:
                if not (0 < p.amount < d.amount):
                    continue
                m_score = _merchant_overlap_score(d, p)
                p_dt = _parse_iso(p.date)
                close_date = bool(inv_dt and p_dt and abs((inv_dt - p_dt).days) <= 7)
                if m_score > 0 or close_date:
                    likely_pays.append((m_score, p))
            likely_pays.sort(key=lambda x: (-x[0], -x[1].amount))
            if likely_pays:
                picked = []
                acc = Decimal("0")
                for _, p in likely_pays:
                    if float(acc + Decimal(str(p.amount))) < d.amount - 0.005:
                        picked.append(p)
                        acc += Decimal(str(p.amount))
                if picked:
                    diff = round2(d.amount - float(acc))
                    names = "、".join(f"{p.source_name}(¥{fmt_amount(p.amount)})" for p in picked)
                    cand_hint = f"已检测到可能同笔的支付截图：{names}；若为拼单支付，还缺少约 ¥{fmt_amount(diff)} 的代金券/补差支付截图。"

            items.append(MissingRequirement(
                doc_id=d.id,
                doc_type=d.doc_type,
                source_name=d.source_name,
                date=date_str,
                amount=d.amount,
                merchant=d.merchant or "",
                category_label="餐饮缺支付截图",
                missing_what=f"缺少金额 ¥{amt_str} 的餐饮支付记录截图（微信/支付宝/银行付款截图；如为拼单，需补齐合计 ¥{amt_str} 的全部截图）",
                action_hint="请放入原文件夹后点「扫描新增文件」，或直接「选择补充文件」；暂不报销可点「暂不报销此项」或「暂存进度」。",
                candidate_hint=cand_hint,
            ))

        elif d.doc_type == "dining_payment":
            cand_hint = ""
            p_dt = _parse_iso(d.date)
            best_inv = None
            best_score = -1
            for inv in unpaired_din_invs:
                if inv.amount <= d.amount:
                    continue
                m_score = _merchant_overlap_score(inv, d)
                inv_dt = _parse_iso(inv.invoice_date or inv.date)
                close_date = bool(inv_dt and p_dt and abs((inv_dt - p_dt).days) <= 7)
                if m_score > 0 or close_date:
                    score = m_score * 5 + (10 if close_date else 0)
                    if score > best_score:
                        best_score = score
                        best_inv = inv
            if best_inv is not None:
                diff = round2(best_inv.amount - d.amount)
                cand_hint = f"可能属于餐饮发票「{best_inv.merchant or best_inv.source_name}」(¥{fmt_amount(best_inv.amount)}) 的拼单支付之一，当前还差约 ¥{fmt_amount(diff)} 的另一张支付/代金券截图。"

            items.append(MissingRequirement(
                doc_id=d.id,
                doc_type=d.doc_type,
                source_name=d.source_name,
                date=date_str,
                amount=d.amount,
                merchant=d.merchant or "",
                category_label="支付截图缺餐饮发票",
                missing_what=f"缺少对应金额 ¥{amt_str} 的餐饮电子发票（如为拼单支付，可能还缺少同笔其余支付截图或餐饮发票）",
                action_hint="请补充对应餐饮发票（或拼单的其余支付截图）；若误放或无需报销，可点「暂不报销此项」。",
                candidate_hint=cand_hint,
            ))

        elif d.doc_type == "ride_invoice":
            items.append(MissingRequirement(
                doc_id=d.id,
                doc_type=d.doc_type,
                source_name=d.source_name,
                date=date_str,
                amount=d.amount,
                merchant=d.merchant or "",
                category_label="网约车缺行程单",
                missing_what=f"缺少金额 ¥{amt_str} 的网约车电子行程报销单（滴滴/高德行程单 PDF）",
                action_hint="请在打车 App 下载对应订单的电子行程单并补充进来，核验配对后即可生成。",
            ))

        elif d.doc_type == "ride_itinerary":
            items.append(MissingRequirement(
                doc_id=d.id,
                doc_type=d.doc_type,
                source_name=d.source_name,
                date=date_str,
                amount=d.amount,
                merchant=d.merchant or "",
                category_label="网约车缺电子发票",
                missing_what=f"缺少 {date_str or '对应日期'} 金额 ¥{amt_str} 的网约车电子发票 PDF",
                action_hint="请补充对应订单的网约车电子发票 PDF；若暂未开票，可先「暂存进度」留待后续补齐。",
            ))

        elif d.doc_type == "hotel_folio":
            items.append(MissingRequirement(
                doc_id=d.id,
                doc_type=d.doc_type,
                source_name=d.source_name,
                date=date_str,
                amount=d.amount,
                merchant=d.merchant or "",
                category_label="住宿水单缺住宿发票",
                missing_what=f"缺少金额 ¥{amt_str} 的酒店住宿电子发票",
                action_hint="请补充对应的酒店住宿电子发票；若水单无需单独提交，可点「暂不报销此项」。",
            ))

    return items


def merge_trip_rows_preserving_edits(old_rows: List[TripRow], new_rows: List[TripRow]) -> List[TripRow]:
    """Rebuild trip rows after supplementing files while preserving user's manual rows & custom remarks."""
    if not old_rows:
        return new_rows

    old_by_id = {r.id: r for r in old_rows}
    old_by_key = {}
    for r in old_rows:
        key = (r.dep_month, r.dep_day, r.dep_place or "", r.arr_place or "")
        if key not in old_by_key:
            old_by_key[key] = r

    merged: List[TripRow] = []
    for nr in new_rows:
        prev = old_by_id.get(nr.id)
        if prev is None:
            key = (nr.dep_month, nr.dep_day, nr.dep_place or "", nr.arr_place or "")
            prev = old_by_key.get(key)
        if prev is not None:
            if prev.project_name and not nr.project_name:
                nr.project_name = prev.project_name
            if prev.other_amount and not nr.other_amount:
                nr.other_item = prev.other_item
                nr.other_amount = prev.other_amount
            if prev.remark:
                if set(prev.doc_ids) == set(nr.doc_ids):
                    nr.remark = prev.remark
                elif nr.remark:
                    stale_markers = ("（缺餐饮发票）", "（缺支付截图）", "（日期待补）")
                    old_parts = [
                        p.strip() for p in prev.remark.split("；")
                        if p.strip() and not any(m in p for m in stale_markers)
                    ]
                    new_parts = [p.strip() for p in nr.remark.split("；") if p.strip()]
                    combined = list(old_parts)
                    for part in new_parts:
                        if part not in combined:
                            combined.append(part)
                    nr.remark = "；".join(combined)
                else:
                    nr.remark = prev.remark
        merged.append(nr)

    # Preserve manually added rows
    existing_ids = {r.id for r in merged}
    for r in old_rows:
        if r.id.startswith("row_manual_") and r.id not in existing_ids:
            merged.append(r)

    return merged


def build_default_header(docs: List[ParsedDoc], trip_rows: List[TripRow]) -> HeaderConfig:
    cfg = load_local_config()
    months = sorted(set(r.dep_month for r in trip_rows if r.dep_month))
    if not months:
        m_str = "差旅"
    elif len(months) == 1:
        m_str = f"{months[0]}月"
    else:
        m_str = f"{months[0]}至{months[-1]}月"

    att_count = sum(1 for d in docs if d.included)
    prefix = cfg.get("excel_prefix") or "差旅费报销单"
    return HeaderConfig(
        title=cfg.get("title") or "差旅费报销单",
        department=cfg.get("department") or "",
        person_name=cfg.get("person_name") or "",
        reason=cfg.get("reason") or "差旅报销",
        excel_filename=f"{prefix}-{m_str}.xlsx",
        attachment_count=att_count,
    )
