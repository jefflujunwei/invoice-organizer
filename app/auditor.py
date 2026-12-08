from __future__ import annotations

from collections import Counter
from datetime import date, timedelta
from typing import Dict, List, Optional

from .excel_builder import compute_grand_total
from .grouper import get_standalone_unpaired_dining_payments
from .models import AuditCategory, AuditItem, AuditReport, HeaderConfig, ParsedDoc, TripRow
from .utils import fmt_amount, round2


def _parse_iso(d: str) -> Optional[date]:
    try:
        y, m, day = d.split("-")
        return date(int(y), int(m), int(day))
    except Exception:
        return None


def _cat_status(items: List[AuditItem]) -> str:
    levels = {it.level for it in items}
    if "error" in levels:
        return "error"
    if "warn" in levels:
        return "warn"
    if "info" in levels:
        return "info"
    return "pass"


def _infer_home_city(transits_by_date: Dict[str, List[ParsedDoc]]) -> str:
    """Infer primary base/home city (e.g. 上海) from outbound starts & return ends."""
    cands: List[str] = []
    dates = sorted(transits_by_date.keys())
    if dates:
        first_legs = sorted(transits_by_date[dates[0]], key=lambda x: x.time or "99:99")
        if first_legs and first_legs[0].from_city:
            cands.append(first_legs[0].from_city)
    for dt in dates:
        legs = sorted(transits_by_date[dt], key=lambda x: x.time or "99:99")
        if legs:
            if legs[0].from_city:
                cands.append(legs[0].from_city)
            if legs[-1].to_city:
                cands.append(legs[-1].to_city)
    if not cands:
        return "上海"
    # Prefer the city that appears as the very first departure if it is tied or frequent
    cnt = Counter(cands)
    if dates:
        first_c = sorted(transits_by_date[dates[0]], key=lambda x: x.time or "99:99")[0].from_city
        if first_c and cnt[first_c] >= max(2, cnt.most_common(1)[0][1] // 2):
            return first_c
    return cnt.most_common(1)[0][0]


def run_ai_audit(
    docs: List[ParsedDoc],
    trip_rows: List[TripRow],
    header: HeaderConfig,
    home_city: str = "",
) -> AuditReport:
    """Comprehensive intelligent compliance & missing-receipt audit across 5 dimensions:
    1. Rail/Flight round-trip & transfer continuity + ride-hailing cross-check
    2. Dining invoices & payment screenshots (single + split-payment verification)
    3. Hotel invoices, tax types, stay nights vs trip span
    4. Invoice header/tax ID, passenger name, duplicate detection, parse completeness
    5. Deductible scope & exact accounting reconciliation with Excel total
    """
    active = [d for d in docs if d.included]
    categories: List[AuditCategory] = []

    # =========================================================================
    # Category 1: 行程与交通闭环检查
    # =========================================================================
    c1_items: List[AuditItem] = []
    transits = [d for d in active if d.doc_type in ("rail", "flight")]
    t_by_date: Dict[str, List[ParsedDoc]] = {}
    for t in transits:
        if t.date:
            t_by_date.setdefault(t.date, []).append(t)

    sorted_dates = sorted(t_by_date.keys())
    base_city = home_city.strip() or _infer_home_city(t_by_date)

    # 1.1 Same-day transfer continuity
    same_day_gaps = 0
    for dt in sorted_dates:
        legs = sorted(t_by_date[dt], key=lambda x: (x.time or "99:99", x.doc_type != "flight"))
        for i in range(len(legs) - 1):
            a, b = legs[i], legs[i + 1]
            connected = (
                a.to_city == b.from_city
                or (a.doc_type == "flight" and a.to_city == "郑州" and b.from_city == "新郑")
                or (b.doc_type == "flight" and a.to_city == "新郑" and b.from_city == "郑州")
            )
            if not connected:
                same_day_gaps += 1
                c1_items.append(AuditItem(
                    level="error",
                    title=f"{dt} 当日中转衔接断层（{a.to_city} ≠ {b.from_city}）",
                    detail=f"前程到达「{a.to_city}」，后程从「{b.from_city}」出发，中间可能漏放一段接驳车票。",
                    suggestion=f"检查 {dt} 是否有「{a.to_city}→{b.from_city}」的高铁/城际票；若中间为搭车或网约车接驳，在备注中注明即可。",
                    dates=[dt],
                    doc_ids=[a.id, b.id],
                ))

    # 1.2 Cross-day location continuity & round-trip loop check
    cur_city = base_city
    cur_date = ""
    loop_issues = 0
    trip_windows: List[tuple[str, str, str]] = []  # (out_date, ret_date, dest_city)
    cur_out_date = ""
    cur_dest_city = ""

    for dt in sorted_dates:
        legs = sorted(t_by_date[dt], key=lambda x: (x.time or "99:99", x.doc_type != "flight"))
        start_c = legs[0].from_city
        end_c = legs[-1].to_city

        if cur_city and start_c and start_c != cur_city:
            loop_issues += 1
            if cur_city == base_city and start_c != base_city:
                c1_items.append(AuditItem(
                    level="error",
                    title=f"{dt} 缺少去程票（预期从「{base_city}」出发，实际从「{start_c}」出发）",
                    detail=f"上一趟已回到{base_city}，但 {dt} 直接出现「{start_c}→{end_c}」的车票，缺少「{base_city}→{start_c}」的去程或前半段。",
                    suggestion=f"请核对 {dt} 或前一日是否漏放「{base_city}→{start_c}」高铁/机票；如为搭车/另行报销请在备注注明。",
                    dates=[dt],
                    doc_ids=[l.id for l in legs],
                ))
            elif cur_city != base_city and start_c == base_city:
                c1_items.append(AuditItem(
                    level="warn",
                    title=f"{cur_date} 抵达「{cur_city}」后未见回程票，{dt} 又从「{base_city}」出发",
                    detail=f"{cur_date} 去程抵达「{cur_city}」，期间至 {dt} 之前无「{cur_city}→{base_city}」回程票。",
                    suggestion=f"若该趟回程已在其他出差单单独报销或自驾返回，则属正常；否则请补齐 {cur_date} 后的回程票。",
                    dates=[cur_date, dt],
                    doc_ids=[l.id for l in legs],
                ))
            else:
                c1_items.append(AuditItem(
                    level="warn",
                    title=f"{dt} 异地单向衔接提醒（上一程止于「{cur_city}」，本程起于「{start_c}」）",
                    detail=f"{cur_date} 到达「{cur_city}」，{dt} 出现「{start_c}→{end_c}」单程票，中间无「{cur_city}→{start_c}」车票。",
                    suggestion=f"若「{cur_city}→{start_c}」系同事搭车或自驾前往，建议在 Excel 备注栏补充说明；若坐了高铁请补票。",
                    dates=[cur_date, dt],
                    doc_ids=[l.id for l in legs],
                ))

        # Track outbound/return windows for hotel cross-check
        if start_c == base_city and end_c != base_city:
            cur_out_date = dt
            cur_dest_city = end_c
        elif end_c == base_city and cur_out_date:
            trip_windows.append((cur_out_date, dt, cur_dest_city or start_c))
            cur_out_date = ""
            cur_dest_city = ""

        cur_city = end_c
        cur_date = dt

    if cur_city and cur_city != base_city:
        loop_issues += 1
        c1_items.append(AuditItem(
            level="warn",
            title=f"末程止于「{cur_city}」（{cur_date}），未见返回「{base_city}」回程票",
            detail=f"所有交通票据的最后一程到达「{cur_city}」，尚未见到返回「{base_city}」的回程票。",
            suggestion="若尚未返程或回程归入下次报销则正常；否则请补齐回程票。",
            dates=[cur_date],
        ))

    # 1.3 Ride-hailing pairing & cross-check
    ride_invs = [d for d in active if d.doc_type == "ride_invoice"]
    ride_itis = [d for d in active if d.doc_type == "ride_itinerary"]
    unpaired_rides = [d for d in ride_invs + ride_itis if d.pair_status != "paired"]
    for ur in unpaired_rides:
        kind = "网约车发票缺行程单" if ur.doc_type == "ride_invoice" else "网约车行程单缺发票"
        c1_items.append(AuditItem(
            level="error",
            title=f"{kind}：{ur.source_name}",
            detail=f"日期 {ur.date or '未知'}，金额 ¥{fmt_amount(ur.amount)}，未找到对应配对文件。",
            suggestion="请补充成对的网约车电子发票与行程报销单。",
            dates=[ur.date] if ur.date else [],
            doc_ids=[ur.id],
        ))

    ride_dates = {d.date for d in ride_invs if d.date}
    transit_date_set = set(sorted_dates)
    orphan_ride_dates = []
    for rd in sorted(ride_dates - transit_date_set):
        rd_dt = _parse_iso(rd)
        in_window = any(
            (_parse_iso(o) <= rd_dt <= _parse_iso(r))
            for o, r, _ in trip_windows
            if rd_dt and _parse_iso(o) and _parse_iso(r)
        )
        if not in_window:
            orphan_ride_dates.append(rd)
    if orphan_ride_dates:
        c1_items.append(AuditItem(
            level="warn",
            title=f"非出差日期存在网约车票据：{', '.join(orphan_ride_dates)}",
            detail="这些日期既有网约车票据，但当天及前后往返窗口内均未检测到高铁/机票。",
            suggestion="请检查是否漏放了这些日期对应的高铁票或机票。",
            dates=orphan_ride_dates,
        ))

    no_ride_transit = sorted(d for d in sorted_dates if d not in ride_dates)
    if no_ride_transit and ride_invs:
        c1_items.append(AuditItem(
            level="info",
            title=f"有 {len(no_ride_transit)} 个出行日未见网约车票据",
            detail=f"日期：{', '.join(d[5:] for d in no_ride_transit)}（如为同事接送、地铁或未打车则属正常）。",
            suggestion="可顺手核对是否漏开这些日期的滴滴/高德发票与行程单。",
            dates=no_ride_transit,
        ))

    if same_day_gaps == 0 and loop_issues == 0 and not unpaired_rides:
        c1_items.insert(0, AuditItem(
            level="pass",
            title=f"全部 {len(transits)} 张高铁/机票与 {len(ride_invs)} 组网约车衔接完整",
            detail=f"常驻地「{base_city}」往返路线完全闭环，无中转断层，网约车发票与行程单 100% 配对。",
        ))
    elif same_day_gaps == 0 and not unpaired_rides:
        c1_items.append(AuditItem(
            level="pass",
            title=f"当日中转衔接与 {len(ride_invs)} 组网约车配对全部通过",
            detail="所有同日中转车票首尾相连，全部网约车发票与行程单均一一配对成功。",
        ))

    categories.append(AuditCategory(
        key="transit",
        name="行程与交通闭环检查",
        icon="🚄",
        status=_cat_status(c1_items),
        items=c1_items,
    ))

    # =========================================================================
    # Category 2: 餐饮合规与支付记录检查
    # =========================================================================
    c2_items: List[AuditItem] = []
    din_invs = [d for d in active if d.doc_type == "dining_invoice"]
    din_pays = [d for d in active if d.doc_type == "dining_payment"]

    missing_pay_invs = [d for d in din_invs if d.pair_status != "paired"]
    unmatched_pays = [d for d in din_pays if d.pair_status != "paired"]

    for inv in missing_pay_invs:
        c2_items.append(AuditItem(
            level="error",
            title=f"餐饮发票缺少支付记录截图：{inv.date} ¥{fmt_amount(inv.amount)}（{inv.merchant or inv.source_name}）",
            detail="财务报销餐饮费需附上对应付款记录截图，当前文件夹中未匹配到等额或拼单求和一致的截图。",
            suggestion="请将对应的微信/支付宝/银行付款截图或团购代金券截图放入源文件夹后重新扫描。",
            dates=[inv.date] if inv.date else [],
            doc_ids=[inv.id],
        ))

    for pay in unmatched_pays:
        c2_items.append(AuditItem(
            level="error",
            title=f"多余/未匹配的支付截图：{pay.source_name}（¥{fmt_amount(pay.amount)}）",
            detail=f"识别金额 ¥{fmt_amount(pay.amount)}，日期 {pay.date or '未识别'}，未匹配到对应的餐饮发票。",
            suggestion="请核对是否漏放了对应餐饮发票，或该截图金额识别有误需手动调整。",
            dates=[pay.date] if pay.date else [],
            doc_ids=[pay.id],
        ))

    for inv in din_invs:
        if inv.pair_status == "paired" and inv.is_split_payment:
            c2_items.append(AuditItem(
                level="pass",
                title=f"拼单支付自动验真通过：{inv.merchant or inv.source_name}（¥{fmt_amount(inv.amount)}）",
                detail=f"{inv.notes}，多张付款/代金券截图求和与发票金额精确一致。",
                dates=[inv.date] if inv.date else [],
                doc_ids=[inv.id] + inv.pair_group_ids,
            ))
        if inv.city == base_city and inv.date not in transit_date_set:
            c2_items.append(AuditItem(
                level="warn",
                title=f"本地非出差日餐饮提醒：{inv.date} {inv.city} ¥{fmt_amount(inv.amount)}",
                detail=f"「{inv.merchant or inv.source_name}」发生于常驻地「{base_city}」且非差旅当日。",
                suggestion="请确认该笔客户接待餐费是否纳入本次差旅报销单，并在 Excel 备注写明接待事由。",
                dates=[inv.date] if inv.date else [],
                doc_ids=[inv.id],
            ))
        elif inv.invoice_date and inv.date and inv.invoice_date != inv.date:
            c2_items.append(AuditItem(
                level="info",
                title=f"餐饮消费日与开票日跨天：{inv.merchant or inv.source_name}（¥{fmt_amount(inv.amount)}）",
                detail=f"实际消费/支付日为 {inv.date}，开票日为 {inv.invoice_date}，当前已统一按 {inv.date} 命名配对。",
                dates=[inv.date],
                doc_ids=[inv.id],
            ))

    if din_invs and not missing_pay_invs and not unmatched_pays:
        c2_items.insert(0, AuditItem(
            level="pass",
            title=f"全部 {len(din_invs)} 张餐饮发票均已配齐支付记录截图（共 {len(din_pays)} 张截图）",
            detail="所有餐饮发票均完成金额核验（含单笔支付与代金券+扫码拼单支付），截图将自动转为 PDF。",
        ))
    elif not din_invs and not din_pays:
        c2_items.append(AuditItem(
            level="pass",
            title="本批次无餐饮票据",
            detail="未检测到餐饮发票或支付记录。",
        ))

    categories.append(AuditCategory(
        key="dining",
        name="餐饮票据与支付记录检查",
        icon="🍽️",
        status=_cat_status(c2_items),
        items=c2_items,
    ))

    # =========================================================================
    # Category 3: 住宿票据与入住天数检查
    # =========================================================================
    c3_items: List[AuditItem] = []
    hotels = [d for d in active if d.doc_type == "hotel_invoice"]
    hotels_by_date: Dict[str, List[ParsedDoc]] = {}
    for h in hotels:
        hotels_by_date.setdefault(h.date or "", []).append(h)

    for hdate, hlist in sorted(hotels_by_date.items()):
        if len(hlist) > 1:
            desc = "、".join(f"{x.days}晚¥{fmt_amount(x.amount)}({x.tax_type})" for x in hlist)
            c3_items.append(AuditItem(
                level="warn",
                title=f"{hdate} 同日开具 {len(hlist)} 张住宿发票，请核对各自入住区间",
                detail=f"包含：{desc}。其中部分可能是补开前一次出差的住宿发票。",
                suggestion="请在「Excel 报销单预览」中确认是否需要把其中一张拆到前次出差回程行并写明入住起止日期。",
                dates=[hdate],
                doc_ids=[x.id for x in hlist],
            ))
        else:
            h = hlist[0]
            if h.stay_range:
                c3_items.append(AuditItem(
                    level="pass",
                    title=f"{h.city or ''}住宿入住日期已由订单截图核实：{h.stay_range}（{h.days}晚 ¥{fmt_amount(h.amount)}）",
                    detail=f"原开票日 {h.invoice_date or h.date}，已自动匹配真实入住区间并归属对应行程行。",
                    dates=[h.date] if h.date else [],
                    doc_ids=[h.id],
                ))
            else:
                h_dt = _parse_iso(h.date)
                if h_dt:
                    ci = h_dt - timedelta(days=h.days)
                    matched_win = next((w for w in trip_windows if w[1] == h.date), None)
                    if matched_win:
                        out_dt = _parse_iso(matched_win[0])
                        if out_dt and ci != out_dt:
                            span_nights = (h_dt - out_dt).days
                            c3_items.append(AuditItem(
                                level="warn",
                                title=f"{h.date} 住宿天数（{h.days}晚）与出差跨度（{span_nights}晚）不一致",
                                detail=f"出差窗口为 {matched_win[0]} 至 {matched_win[1]}（共 {span_nights} 晚），但住宿发票数量为 {h.days} 晚（¥{fmt_amount(h.amount)}）。",
                                suggestion="如部分晚上住公司宿舍/朋友处则属正常，请在 Excel 备注里填好实际入住起止日期。",
                                dates=[h.date],
                                doc_ids=[h.id],
                            ))

    # Cross-check hotel_order_ref stays that weren't matched to any hotel invoice
    ref_docs = [d for d in docs if d.doc_type == "hotel_order_ref" and d.hotel_stays]
    if ref_docs:
        matched_ranges = {h.stay_range for h in hotels if h.stay_range}
        seen_r = set()
        for rd in ref_docs:
            for st in rd.hotel_stays:
                if st.get("nights", 0) < 1:
                    continue
                key = (st["checkin"], st["checkout"])
                if key in seen_r:
                    continue
                seen_r.add(key)
                ci_s = st["checkin"][5:].replace("-", ".")
                co_s = st["checkout"][5:].replace("-", ".")
                # Check if covered by any matched stay_range (including merged consecutive stays)
                covered = any(
                    ci_s >= r.split("-")[0] and co_s <= r.split("-")[1]
                    for r in matched_ranges if "-" in r
                )
                if not covered:
                    c3_items.append(AuditItem(
                        level="warn",
                        title=f"住宿清单中的 {ci_s}-{co_s}（{st['nights']}晚）未单独匹配到对应发票",
                        detail=f"订单截图显示 {st.get('hotel', '')} {ci_s}-{co_s} 已离店（{st['nights']}晚），未找到同等天数的独立住宿发票。",
                        suggestion="请确认该晚是否已与其他住宿合并开在一张多晚发票中，或是否漏开了发票。",
                        dates=[st["checkout"]],
                    ))

    # Check overnight trips with no hotel invoice (informational)
    hotel_dates = set(hotels_by_date.keys())
    no_hotel_trips = []
    for o, r, dest in trip_windows:
        o_dt, r_dt = _parse_iso(o), _parse_iso(r)
        if o_dt and r_dt and (r_dt - o_dt).days >= 1:
            # Check if any hotel invoice falls within [o, r+2]
            has_h = any(
                _parse_iso(hd) and o_dt <= _parse_iso(hd) <= r_dt + timedelta(days=2)
                for hd in hotel_dates
                if hd
            )
            if not has_h:
                no_hotel_trips.append(f"{o[5:]}~{r[5:]}({dest})")
    if no_hotel_trips:
        c3_items.append(AuditItem(
            level="info",
            title=f"有 {len(no_hotel_trips)} 次过夜行程未见住宿发票",
            detail=f"涉及：{', '.join(no_hotel_trips)}（如住公司宿舍或另行报销则正常）。",
            suggestion="请确认这些过夜出差是否有遗漏未放的酒店电子发票。",
        ))

    if hotels:
        spec_cnt = sum(1 for h in hotels if h.tax_type == "专票")
        norm_cnt = len(hotels) - spec_cnt
        c3_items.insert(0, AuditItem(
            level="pass",
            title=f"共识别 {len(hotels)} 张住宿发票（专票 {spec_cnt} 张已入抵扣联，普票 {norm_cnt} 张）",
            detail="住宿城市均已自动识别，无需水单即可正常整理与填表。",
        ))

    categories.append(AuditCategory(
        key="hotel",
        name="住宿票据与入住天数检查",
        icon="🏨",
        status=_cat_status(c3_items),
        items=c3_items,
    ))

    # =========================================================================
    # Category 4: 发票抬头、税号、旅客姓名与防重检查
    # =========================================================================
    c4_items: List[AuditItem] = []

    # 4.1 Duplicate file hashes & duplicate invoice numbers
    hash_map: Dict[str, List[ParsedDoc]] = {}
    invno_map: Dict[str, List[ParsedDoc]] = {}
    for d in active:
        if d.file_hash:
            hash_map.setdefault(d.file_hash, []).append(d)
        if d.invoice_no:
            invno_map.setdefault(d.invoice_no, []).append(d)

    dup_found = False
    for hval, grp in hash_map.items():
        if len(grp) > 1:
            dup_found = True
            c4_items.append(AuditItem(
                level="error",
                title=f"发现完全重复的文件（{len(grp)} 份）",
                detail="相同文件：" + "、".join(x.source_name for x in grp),
                suggestion="请在「票据文件」列表中取消勾选重复项，避免重复报销。",
                doc_ids=[x.id for x in grp],
            ))

    for ino, grp in invno_map.items():
        if len(grp) > 1:
            dup_found = True
            c4_items.append(AuditItem(
                level="error",
                title=f"发现重复发票号码：{ino}（共 {len(grp)} 份）",
                detail="对应文件：" + "、".join(x.source_name for x in grp),
                suggestion="同一张发票不可重复报销，请取消勾选多余项。",
                doc_ids=[x.id for x in grp],
            ))

    # 4.2 Buyer tax ID consistency check
    tax_ids = [d.buyer_tax_id for d in active if d.buyer_tax_id]
    expected_tax_id = Counter(tax_ids).most_common(1)[0][0] if tax_ids else ""
    wrong_tax_docs = [d for d in active if d.buyer_tax_id and expected_tax_id and d.buyer_tax_id != expected_tax_id]
    for wd in wrong_tax_docs:
        c4_items.append(AuditItem(
            level="error",
            title=f"发票购买方税号不一致：{wd.source_name}",
            detail=f"该票税号为 {wd.buyer_tax_id}（抬头：{wd.buyer_name or '未知'}），与本批次主税号 {expected_tax_id} 不符。",
            suggestion="请核实该发票抬头是否开错公司，避免 OA 审核被财务退回。",
            doc_ids=[wd.id],
        ))

    # 4.3 Passenger name consistency check
    expected_pax = (header.person_name or "").strip()
    pax_docs = [d for d in active if d.passenger_name]
    if expected_pax and pax_docs:
        wrong_pax = [d for d in pax_docs if d.passenger_name != expected_pax and expected_pax[:2] not in d.passenger_name]
        for wp in wrong_pax:
            c4_items.append(AuditItem(
                level="warn",
                title=f"乘车/乘机人姓名与报销人不一致：{wp.source_name}",
                detail=f"票面姓名为「{wp.passenger_name}」，报销单姓名为「{expected_pax}」。",
                suggestion="如系代订同行人车票，请在报销单备注中说明；若误放则取消勾选。",
                doc_ids=[wp.id],
            ))

    # 4.4 Unrecognized / incomplete fields
    bad_docs = [d for d in active if d.doc_type == "other" or not d.date or d.amount <= 0]
    for bd in bad_docs:
        c4_items.append(AuditItem(
            level="error",
            title=f"票据信息不完整或未识别：{bd.source_name}",
            detail=f"类型={bd.doc_type}，日期={bd.date or '缺失'}，金额={bd.amount}",
            suggestion="请在「票据文件」列表点击「查看」核对原件并手动补全类型/日期/金额。",
            doc_ids=[bd.id],
        ))

    if not dup_found and not wrong_tax_docs and not bad_docs:
        c4_items.insert(0, AuditItem(
            level="pass",
            title="抬头税号、防重与识别完整性全部通过",
            detail=f"全部 {len(active)} 份文件无重复下载、无重复发票号；已校验 {len(tax_ids)} 张发票购买方税号完全一致（{expected_tax_id or '正常'}）。",
        ))

    categories.append(AuditCategory(
        key="compliance",
        name="抬头税号、防重与票面合规检查",
        icon="🧾",
        status=_cat_status(c4_items),
        items=c4_items,
    ))

    # =========================================================================
    # Category 5: 抵扣联与财务对账检查
    # =========================================================================
    c5_items: List[AuditItem] = []

    # 5.1 Deductible rule check
    should_ded = [d for d in active if d.doc_type in ("rail", "flight") or d.tax_type == "专票"]
    missed_ded = [d for d in should_ded if not d.deductible]
    extra_ded = [d for d in active if d.deductible and d not in should_ded]
    if missed_ded:
        c5_items.append(AuditItem(
            level="warn",
            title=f"有 {len(missed_ded)} 张可抵扣票据未勾选「抵扣联」",
            detail="涉及：" + "、".join(x.target_name for x in missed_ded[:5]),
            suggestion="高铁票、机票及增值税专票通常需进「多打一份」，请确认勾选。",
            doc_ids=[x.id for x in missed_ded],
        ))
    if extra_ded:
        c5_items.append(AuditItem(
            level="warn",
            title=f"有 {len(extra_ded)} 张非抵扣类文件被勾选入了「抵扣联」",
            detail="涉及：" + "、".join(x.target_name for x in extra_ded[:5]),
            suggestion="普票、网约车行程单及支付截图通常不进「多打一份」，请核对。",
            doc_ids=[x.id for x in extra_ded],
        ))
    if not missed_ded and not extra_ded:
        c5_items.append(AuditItem(
            level="pass",
            title=f"抵扣联范围准确（共 {len(should_ded)} 张：高铁 + 机票 + 专票）",
            detail="将自动合并生成 2 合 1 缩放打印版 多打一份\\多打一份.pdf。",
        ))

    # 5.2 Accounting reconciliation (include standalone unpaired dining payments synced to reimbursement rows)
    standalone_din_pays = get_standalone_unpaired_dining_payments(active)
    primary_sum = round2(
        sum(
            d.amount for d in active
            if d.doc_type in ("rail", "flight", "ride_invoice", "hotel_invoice", "dining_invoice", "other")
        )
        + sum(p.amount for p in standalone_din_pays)
    )
    excel_total = compute_grand_total(trip_rows)
    if abs(primary_sum - excel_total) >= 0.01:
        c5_items.append(AuditItem(
            level="error",
            title=f"票据总额（¥{primary_sum:.2f}）与 Excel 报销单总额（¥{excel_total:.2f}）不一致",
            detail=f"差额 ¥{excel_total - primary_sum:+.2f}，可能因手动编辑表格或删减行导致。",
            suggestion="请核对 Excel 预览表中各行金额，或点击「按票据清单重新汇总」。",
        ))
    else:
        c5_items.append(AuditItem(
            level="pass",
            title=f"账票金额精确一致：¥{excel_total:.2f}",
            detail="所有主票据金额之和与 Excel 报销单汇总金额完全吻合（精确到分）。",
        ))

    # 5.3 Image -> PDF conversion readiness
    img_docs = [d for d in active if d.is_image]
    if img_docs:
        c5_items.append(AuditItem(
            level="pass",
            title=f"检测到 {len(img_docs)} 张图片截图，生成时将全部自动转为 PDF 并合入总打印版",
            detail="图片文件：" + "、".join(x.source_name for x in img_docs[:6]),
        ))

    categories.append(AuditCategory(
        key="reconcile",
        name="抵扣联、图片转 PDF 与对账检查",
        icon="📑",
        status=_cat_status(c5_items),
        items=c5_items,
    ))

    # Compute overall counts & score
    all_items = [it for cat in categories for it in cat.items]
    err_cnt = sum(1 for it in all_items if it.level == "error")
    warn_cnt = sum(1 for it in all_items if it.level == "warn")
    info_cnt = sum(1 for it in all_items if it.level == "info")
    pass_cnt = sum(1 for it in all_items if it.level == "pass")

    score = max(0, 100 - err_cnt * 15 - warn_cnt * 4)
    overall = "error" if err_cnt > 0 else ("warn" if warn_cnt > 0 else "pass")
    if err_cnt == 0 and warn_cnt == 0:
        summary_text = f"全部 5 大维度体检通过！共 {len(active)} 份附件，金额 ¥{excel_total:.2f}，可直接一键生成。"
    elif err_cnt == 0:
        summary_text = f"未发现硬性遗漏（0 项错误），有 {warn_cnt} 项建议核对的小提醒，确认备注后即可一键生成。"
    else:
        summary_text = f"发现 {err_cnt} 项遗漏或异常、{warn_cnt} 项建议核对，建议先处理红色项目后再生成。"

    return AuditReport(
        score=score,
        status=overall,
        summary_text=summary_text,
        counts={"error": err_cnt, "warn": warn_cnt, "info": info_cnt, "pass": pass_cnt},
        categories=categories,
    )
