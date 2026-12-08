from __future__ import annotations

import hashlib
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import List, Tuple

import numpy as np
import pymupdf
from PIL import Image, ImageOps
from rapidocr_onnxruntime import RapidOCR

from .models import ParsedDoc
from .utils import extract_city_from_seller, normalize_station_city, round2, to_mmdd

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}
SUPPORTED_EXTS = IMAGE_EXTS | {".pdf", ".ofd"}

_OCR_ENGINE: RapidOCR | None = None


def get_ocr() -> RapidOCR:
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


def _ocr_image(pil_img: Image.Image) -> str:
    ocr = get_ocr()
    img_rgb = ImageOps.exif_transpose(pil_img).convert("RGB")
    res, _ = ocr(np.array(img_rgb))
    if not res:
        return ""
    return "\n".join(str(line[1]) for line in res if len(line) >= 2)


def _file_sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def _extract_pdf_text(path: str) -> Tuple[str, int, bool, List[dict]]:
    """Extract text from PDF, falling back to RapidOCR when embedded text is sparse."""
    doc = pymupdf.open(path)
    try:
        n_pages = len(doc)
        if n_pages == 0:
            return "", 0, False, []
        page = doc[0]
        txt = page.get_text("text").strip()
        blocks = []
        for b in page.get_text("blocks"):
            if len(b) >= 5 and isinstance(b[4], str) and b[4].strip():
                blocks.append({"x0": b[0], "y0": b[1], "x1": b[2], "y1": b[3], "text": b[4].strip()})
        used_ocr = False
        if len(re.sub(r"\s+", "", txt)) < 25:
            pix = page.get_pixmap(dpi=220)
            pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            txt = _ocr_image(pil_img)
            used_ocr = True
        elif n_pages > 1:
            extra = [doc[i].get_text("text").strip() for i in range(1, min(n_pages, 5))]
            txt = txt + "\n" + "\n".join(extra)
        return txt, n_pages, used_ocr, blocks
    finally:
        doc.close()


def _extract_ofd_text(path: str) -> str:
    texts = []
    try:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                if name.lower().endswith(".xml") and ("content" in name.lower() or "page" in name.lower()):
                    data = zf.read(name)
                    root = ET.fromstring(data)
                    for elem in root.iter():
                        if elem.text and elem.text.strip():
                            texts.append(elem.text.strip())
    except Exception:
        pass
    return "\n".join(texts)


def _parse_cn_date(text: str) -> str:
    m = re.search(r"(20\d{2})\s*[年/\-\.]\s*(\d{1,2})\s*[月/\-\.]\s*(\d{1,2})\s*日?", text)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return ""


def _parse_invoice_date(text: str) -> str:
    m = re.search(r"(?:开票日期|填开日期)[：:\s]*\n?\s*(20\d{2})\s*[年/\-\.]\s*(\d{1,2})\s*[月/\-\.]\s*(\d{1,2})", text)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m2 = re.search(r"(20\d{2})年(\d{2})月(\d{2})日", text)
    if m2:
        return f"{m2.group(1)}-{m2.group(2)}-{m2.group(3)}"
    return ""


def _parse_invoice_no(text: str) -> str:
    m = re.search(r"发票号码[：:\s]*\n?\s*(\d{18,22})", text)
    if m:
        return m.group(1)
    m2 = re.search(r"\b(2\d{19})\b", text)
    return m2.group(1) if m2 else ""


def _parse_xiaoxie_amount(text: str) -> float:
    patterns = [
        r"[（(]\s*小写\s*[）)]\s*[￥¥]?\s*([0-9]+(?:\.[0-9]{1,2})?)",
        r"[（(]\s*小写\s*[）)]\s*\n\s*[￥¥]?\s*([0-9]+(?:\.[0-9]{1,2})?)",
        r"价税合计[^\n]*?[￥¥]\s*([0-9]+(?:\.[0-9]{1,2})?)",
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            return round2(float(m.group(1)))

    m_cn = re.search(r"[零壹贰叁肆伍陆柒捌玖拾佰仟万]+[圆元][^\n]{0,20}\n?\s*[￥¥]\s*([0-9]+(?:\.[0-9]{1,2})?)", text)
    if m_cn:
        return round2(float(m_cn.group(1)))

    vals = [float(x) for x in re.findall(r"[￥¥]\s*([0-9]+\.[0-9]{2})", text)]
    if vals:
        return round2(max(vals))
    return 0.0


def _extract_buyer_and_seller(text: str) -> Tuple[str, str, str, str, str]:
    """Extract (buyer_name, buyer_tax_id, seller_name, seller_tax_id, seller_address)."""
    # Normalize common OCR O/0 confusion inside 18-char tax IDs
    raw_ids = re.findall(r"\b([0-9A-Z]{18})\b", text)
    credit_ids = []
    for t in raw_ids:
        t_norm = re.sub(r"^(9[123]|1[12]|5[123])([0-9O]{6})", lambda m: m.group(1) + m.group(2).replace("O", "0"), t)
        if re.match(r"^(?:9[123]|1[12]|5[123])\d{6}[0-9A-Z]{10}$", t_norm):
            credit_ids.append(t_norm)

    buyer_tax_id = ""
    seller_tax_id = ""
    if len(credit_ids) >= 2:
        buyer_tax_id = credit_ids[0]
        seller_tax_id = credit_ids[1]
    elif len(credit_ids) == 1:
        # On rail/flight tickets, only buyer tax ID appears
        if "购买方名称" in text or "铁路电子客票" in text or "民航发展基金" in text:
            buyer_tax_id = credit_ids[0]
        else:
            seller_tax_id = credit_ids[0]

    # Explicit 购买方名称:
    buyer_name = ""
    m_bn = re.search(r"购买方名称[：:]\s*([^\n\s]+)", text)
    if m_bn:
        buyer_name = m_bn.group(1).strip()

    names = []
    for m in re.finditer(r"名称[：:]\s*([^\n]+)", text):
        val = m.group(1).strip()
        if len(val) >= 4 and "统一社会信用" not in val:
            names.append(val)

    seller_name = ""
    if len(names) >= 2:
        if not buyer_name:
            buyer_name = names[0]
        seller_name = names[1]
    else:
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        comp_lines = [
            l for l in lines
            if re.search(r"(有限公司|酒店|宾馆|饭店|餐饮|餐馆|酒楼|酒场|烧烤|茶楼|客栈|旅馆|公寓|科技|商贸|个体工商户|店[）)]?$)", l)
            and "购买方" not in l and "开户银行" not in l and "地址" not in l and "填开单位" not in l
        ]
        if len(comp_lines) >= 2:
            if not buyer_name:
                buyer_name = comp_lines[0]
            seller_name = comp_lines[1]
        elif len(comp_lines) == 1:
            if not buyer_name and ("购买方" in text or "铁路电子客票" in text):
                buyer_name = comp_lines[0]
            else:
                seller_name = comp_lines[0]
        elif names:
            seller_name = names[-1]

    m_addr = re.search(r"销售方地址[：:]\s*([^;\n；]+)", text)
    seller_addr = m_addr.group(1).strip() if m_addr else ""
    return buyer_name, buyer_tax_id, seller_name, seller_tax_id, seller_addr


def _parse_rail(doc: ParsedDoc, txt: str, blocks: List[dict]) -> ParsedDoc:
    doc.doc_type = "rail"
    doc.tax_type = "客票"
    doc.deductible = True
    doc.invoice_no = _parse_invoice_no(txt)
    doc.invoice_date = _parse_invoice_date(txt)

    buyer_name, buyer_tax_id, _, _, _ = _extract_buyer_and_seller(txt)
    doc.buyer_name = buyer_name
    doc.buyer_tax_id = buyer_tax_id

    # Passenger name (appears right after masked ID number like 1101011990****1234)
    m_pax = re.search(r"\d{6,10}\*{4,8}\d{3,4}[\s\n]+([\u4e00-\u9fff]{2,4})", txt)
    if m_pax:
        doc.passenger_name = m_pax.group(1)

    m_dt = re.search(r"(20\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*\n?\s*(\d{2}:\d{2})", txt)
    if not m_dt:
        m_dt = re.search(r"(20\d{2})\s+(\d{2})\s+(\d{2}).*?(\d{2}:\d{2})", txt, re.S)
    if m_dt:
        doc.date = f"{int(m_dt.group(1)):04d}-{int(m_dt.group(2)):02d}-{int(m_dt.group(3)):02d}"
        doc.mmdd = to_mmdd(doc.date)
        doc.time = m_dt.group(4)

    m_tr = re.search(r"\b([GDZTKCLSY]\d{1,5})\b", txt)
    if m_tr:
        doc.merchant = m_tr.group(1)

    m_amt = re.search(r"[￥¥]\s*([0-9]+(?:\.[0-9]{1,2})?)", txt)
    if not m_amt:
        m_amt = re.search(r"票价[：:]\s*[￥¥]?\s*([0-9]+(?:\.[0-9]{1,2})?)", txt)
    if m_amt:
        doc.amount = round2(float(m_amt.group(1)))

    non_station = {
        "国家税务总局", "电子发票", "二等座", "一等座", "商务座", "特等座",
        "软卧", "硬卧", "硬座", "无座", "始发改签", "退票费", "中国铁路",
        "电子客票", "购买方名称", "开票日期", "发票号码", "票价",
    }
    station_hits = []
    if blocks:
        for b in blocks:
            for line in b["text"].splitlines():
                ls = line.strip()
                if not ls or ls in non_station:
                    continue
                if ls.endswith("站") and re.fullmatch(r"[\u4e00-\u9fff]{2,7}站", ls):
                    station_hits.append((b["x0"], b["y0"], ls))
        if len(station_hits) < 2:
            station_hits = []
            for b in blocks:
                if 50 <= b["y0"] <= 190:
                    for line in b["text"].splitlines():
                        ls = line.strip()
                        if re.fullmatch(r"[\u4e00-\u9fff]{2,6}", ls) and ls not in non_station and "税务" not in ls and "发票" not in ls:
                            station_hits.append((b["x0"], b["y0"], ls))
        if len(station_hits) >= 2:
            station_hits.sort(key=lambda item: item[0])
            doc.from_city = normalize_station_city(station_hits[0][2], is_flight=False)
            doc.to_city = normalize_station_city(station_hits[-1][2], is_flight=False)

    if not doc.from_city or not doc.to_city:
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        cands = [l for l in lines if re.fullmatch(r"[\u4e00-\u9fff]{2,7}站", l)]
        if len(cands) >= 2:
            doc.from_city = normalize_station_city(cands[0], is_flight=False)
            doc.to_city = normalize_station_city(cands[1], is_flight=False)

    notes = []
    if "退票费" in txt or "退票" in txt:
        notes.append("退票费")
    if "始发改签" in txt or "改签" in txt:
        notes.append("改签")
    doc.notes = "；".join(notes)
    if not doc.date or not doc.from_city or not doc.to_city or doc.amount <= 0:
        doc.warnings.append("高铁票部分字段待核对")
    return doc


def _parse_flight(doc: ParsedDoc, txt: str) -> ParsedDoc:
    doc.doc_type = "flight"
    doc.tax_type = "客票"
    doc.deductible = True
    doc.invoice_no = _parse_invoice_no(txt)
    doc.invoice_date = _parse_invoice_date(txt)

    buyer_name, buyer_tax_id, _, _, _ = _extract_buyer_and_seller(txt)
    doc.buyer_name = buyer_name
    doc.buyer_tax_id = buyer_tax_id

    # Passenger name (from filename or before masked ID)
    m_pax_fn = re.search(r"电子行程单-([\u4e00-\u9fff]{2,4})", doc.source_name)
    if m_pax_fn:
        doc.passenger_name = m_pax_fn.group(1)
    else:
        m_pax = re.search(r"([\u4e00-\u9fff]{2,4})[\s\n]+\d{6}\*{6,10}\d{3,4}", txt)
        if m_pax:
            doc.passenger_name = m_pax.group(1)

    lines = [l.strip() for l in txt.splitlines() if l.strip()]
    flight_date = ""
    flight_time = ""
    for line in lines:
        if "填开日期" in line or "开票日期" in line:
            continue
        m_d = re.search(r"(20\d{2})年(\d{2})月(\d{2})日", line)
        if m_d and not flight_date:
            flight_date = f"{m_d.group(1)}-{m_d.group(2)}-{m_d.group(3)}"
        m_t = re.search(r"\b(\d{2}:\d{2})\b", line)
        if m_t and not flight_time:
            flight_time = m_t.group(1)

    doc.date = flight_date or doc.invoice_date
    doc.mmdd = to_mmdd(doc.date)
    doc.time = flight_time

    m_fl = re.search(r"\b((?:[A-Z]{2}|[A-Z]\d|\d[A-Z])\d{3,4})\b", txt)
    if m_fl:
        doc.merchant = m_fl.group(1)

    m_from = re.search(r"自[：:]\s*([^\n]+)", txt)
    if m_from and len(m_from.group(1).strip()) >= 2:
        doc.from_city = normalize_station_city(m_from.group(1).strip(), is_flight=True)
    m_to_list = re.findall(r"至[：:]\s*([^\n]+)", txt)
    for cand in m_to_list:
        c = cand.strip()
        if len(c) >= 2 and "CNY" not in c and "票价" not in c:
            doc.to_city = normalize_station_city(c, is_flight=True)
            break

    if not doc.from_city or not doc.to_city:
        for line in lines:
            m_air = re.match(r"^([\u4e00-\u9fff]{2,4})\s+([\u4e00-\u9fff]{2,4})(?:\s|$)", line)
            if m_air and m_air.group(1) in ("上海", "北京", "郑州", "广州", "深圳", "杭州", "成都", "重庆", "南京", "西安", "武汉", "长沙", "青岛", "济南", "厦门", "福州", "合肥", "天津", "昆明", "贵阳", "沈阳", "大连"):
                if not doc.from_city:
                    doc.from_city = m_air.group(1)
                elif not doc.to_city:
                    doc.to_city = m_air.group(1)

    cny_vals = [round2(float(x)) for x in re.findall(r"CNY\s*([0-9]+(?:\.[0-9]{1,2})?)", txt, re.I)]
    if cny_vals:
        doc.amount = max(cny_vals)
        if len(cny_vals) >= 2 and abs(sum(cny_vals[:-1]) - cny_vals[-1]) < 0.05:
            doc.amount = cny_vals[-1]
    else:
        doc.amount = _parse_xiaoxie_amount(txt)

    if not doc.date or not doc.from_city or not doc.to_city or doc.amount <= 0:
        doc.warnings.append("机票行程单部分字段待核对")
    return doc


def _parse_ride_itinerary(doc: ParsedDoc, txt: str) -> ParsedDoc:
    doc.doc_type = "ride_itinerary"
    doc.tax_type = ""
    doc.deductible = False

    m_apply = re.search(r"(?:申请日期|申请时间)[：:]\s*(20\d{2}-\d{2}-\d{2})", txt)
    if m_apply:
        doc.invoice_date = m_apply.group(1)

    m_range = re.search(r"行程起止日期[：:]\s*(20\d{2}-\d{2}-\d{2})\s*至\s*(20\d{2}-\d{2}-\d{2})", txt)
    if m_range:
        doc.date = m_range.group(1)
        if m_range.group(1) != m_range.group(2):
            doc.notes = f"多日行程({m_range.group(1)[5:]}至{m_range.group(2)[5:]})"
    else:
        m_gaode = re.search(r"行程时间[：:]\s*(20\d{2}-\d{2}-\d{2})\s*(\d{2}:\d{2})?", txt)
        if m_gaode:
            doc.date = m_gaode.group(1)
            if m_gaode.group(2):
                doc.time = m_gaode.group(2)

    if not doc.date:
        dates = re.findall(r"(20\d{2}-\d{2}-\d{2})", txt)
        non_apply = [d for d in dates if d != doc.invoice_date]
        doc.date = non_apply[0] if non_apply else (dates[0] if dates else "")

    doc.mmdd = to_mmdd(doc.date)

    if not doc.time:
        m_t = re.search(r"\d{2}-\d{2}\s+(\d{2}:\d{2})", txt)
        if m_t:
            doc.time = m_t.group(1)

    m_amt = re.search(r"合计\s*[￥¥]?\s*([0-9]+(?:\.[0-9]{1,2})?)\s*元?", txt)
    if m_amt:
        doc.amount = round2(float(m_amt.group(1)))

    m_city = re.search(r"(?:省)?([\u4e00-\u9fff]{2,4})市", txt)
    if m_city:
        c = m_city.group(1)
        if "省" in c:
            c = c.split("省")[-1]
        doc.city = c
    doc.merchant = "高德打车" if ("高德" in txt or "AMAP" in txt) else "滴滴出行"
    if not doc.date or doc.amount <= 0:
        doc.warnings.append("网约车行程单字段待核对")
    return doc


def _parse_ride_invoice(doc: ParsedDoc, txt: str) -> ParsedDoc:
    doc.doc_type = "ride_invoice"
    is_special = "增值税专用发票" in txt or "专用发票" in txt
    doc.tax_type = "专票" if is_special else "普票"
    doc.deductible = is_special
    doc.invoice_no = _parse_invoice_no(txt)
    doc.invoice_date = _parse_invoice_date(txt)
    doc.date = doc.invoice_date
    doc.mmdd = to_mmdd(doc.date)
    doc.amount = _parse_xiaoxie_amount(txt)
    buyer_name, buyer_tax_id, seller_name, _, _ = _extract_buyer_and_seller(txt)
    doc.buyer_name = buyer_name
    doc.buyer_tax_id = buyer_tax_id
    doc.merchant = seller_name or ("滴滴出行" if "滴滴" in txt else "网约车")
    if doc.amount <= 0:
        doc.warnings.append("网约车发票金额待核对")
    return doc


def _parse_hotel_invoice(doc: ParsedDoc, txt: str) -> ParsedDoc:
    doc.doc_type = "hotel_invoice"
    is_special = "增值税专用发票" in txt or "专用发票" in txt
    doc.tax_type = "专票" if is_special else "普票"
    doc.deductible = is_special
    doc.invoice_no = _parse_invoice_no(txt)
    doc.invoice_date = _parse_invoice_date(txt)
    doc.date = doc.invoice_date
    doc.mmdd = to_mmdd(doc.date)
    doc.amount = _parse_xiaoxie_amount(txt)

    buyer_name, buyer_tax_id, seller_name, seller_tax_id, seller_addr = _extract_buyer_and_seller(txt)
    doc.buyer_name = buyer_name
    doc.buyer_tax_id = buyer_tax_id
    doc.merchant = seller_name
    doc.city = extract_city_from_seller(seller_name, seller_tax_id, seller_addr)

    m_days = re.search(r"住宿[^\n]*?\n(?:[^\n]*?\n){0,4}?\s*(?:天|晚|间夜|间)\s*\n?\s*(\d{1,2})\b", txt)
    if not m_days:
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        for i, l in enumerate(lines):
            if l in ("天", "晚", "间夜", "间"):
                for j in range(i + 1, min(i + 7, len(lines))):
                    if re.fullmatch(r"[1-9]\d?", lines[j]):
                        val = int(lines[j])
                        if 1 <= val <= 30:
                            doc.days = val
                            break
                break
    else:
        doc.days = int(m_days.group(1))

    if not doc.date or doc.amount <= 0:
        doc.warnings.append("住宿发票字段待核对")
    return doc


def _parse_hotel_folio(doc: ParsedDoc, txt: str) -> ParsedDoc:
    doc.doc_type = "hotel_folio"
    doc.tax_type = ""
    doc.deductible = False
    m_out = re.search(r"离店日期[：:\s]*(20\d{2}-\d{2}-\d{2})", txt)
    m_in = re.search(r"入住日期[：:\s]*(20\d{2}-\d{2}-\d{2})", txt)
    doc.date = m_out.group(1) if m_out else (m_in.group(1) if m_in else _parse_cn_date(txt))
    doc.mmdd = to_mmdd(doc.date)
    m_amt = re.search(r"(?:消费合计|付款合计|合计)[：:\s]*([0-9]+(?:\.[0-9]{1,2})?)", txt)
    if m_amt:
        doc.amount = round2(float(m_amt.group(1)))
    doc.city = extract_city_from_seller(txt)
    if m_in and m_out:
        doc.notes = f"水单 {m_in.group(1)[5:]}至{m_out.group(1)[5:]}"
    return doc


def _parse_dining_invoice(doc: ParsedDoc, txt: str) -> ParsedDoc:
    doc.doc_type = "dining_invoice"
    is_special = "增值税专用发票" in txt or "专用发票" in txt
    doc.tax_type = "专票" if is_special else "普票"
    doc.deductible = is_special
    doc.invoice_no = _parse_invoice_no(txt)
    doc.invoice_date = _parse_invoice_date(txt)
    doc.date = doc.invoice_date
    doc.mmdd = to_mmdd(doc.date)
    doc.amount = _parse_xiaoxie_amount(txt)

    buyer_name, buyer_tax_id, seller_name, seller_tax_id, seller_addr = _extract_buyer_and_seller(txt)
    doc.buyer_name = buyer_name
    doc.buyer_tax_id = buyer_tax_id
    doc.merchant = seller_name
    doc.city = extract_city_from_seller(seller_name, seller_tax_id, seller_addr)
    if not doc.date or doc.amount <= 0:
        doc.warnings.append("餐饮发票字段待核对")
    return doc


def _parse_hotel_order_ref(doc: ParsedDoc, txt: str) -> ParsedDoc:
    """Parse hotel mini-program '我的订单' order-history screenshots as reference-only stay dates
    (included=False so they are never counted or printed as reimbursement attachments)."""
    doc.doc_type = "hotel_order_ref"
    doc.included = False
    doc.tax_type = ""
    doc.deductible = False

    lines = [l.strip() for l in txt.splitlines() if l.strip()]
    date_pat = re.compile(r"(20\d{2})[.\-/](\d{2})[.\-/](\d{2})\s*[-—~至]\s*(20\d{2})[.\-/](\d{2})[.\-/](\d{2})")
    stays: List[dict] = []
    seen: set[tuple] = set()

    for i, line in enumerate(lines):
        m = date_pat.search(line)
        if not m:
            continue
        ci = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
        co = f"{m.group(4)}-{m.group(5)}-{m.group(6)}"
        hotel_name = lines[i - 1] if i > 0 else ""
        window = lines[i + 1 : min(len(lines), i + 7)]
        win_txt = " ".join(window)

        if "已取消" in win_txt:
            continue
        status = "已离店" if "已离店" in win_txt else ("已入住" if "已入住" in win_txt else "订单")
        m_n = re.search(r"(\d+)\s*晚", win_txt)
        nights = int(m_n.group(1)) if m_n else 1
        city = extract_city_from_seller(hotel_name, "", win_txt)

        key = (ci, co, nights, city)
        if key not in seen:
            seen.add(key)
            stays.append({
                "checkin": ci,
                "checkout": co,
                "nights": nights,
                "city": city,
                "hotel": hotel_name,
                "status": status,
            })

    doc.hotel_stays = stays
    valid_cnt = sum(1 for s in stays if s["nights"] >= 1)
    doc.notes = f"住宿订单参考图（识别 {valid_cnt} 条有效入住，不计入报销附件）"
    return doc


def _parse_dining_payment(doc: ParsedDoc, txt: str) -> ParsedDoc:
    doc.doc_type = "dining_payment"
    doc.tax_type = ""
    doc.deductible = False

    lines = [l.strip() for l in txt.splitlines() if l.strip()]
    is_voucher = any(k in txt for k in ("代金券", "团购券", "套餐券", "已使用"))

    # 1. Payment date & time (strictly ignore voucher 有效日期 / 到期 dates!)
    m_dt = re.search(
        r"(?:支付时间|付款时间|交易时间|下单时间|消费时间|结账时间)[：:\s\n]*(20\d{2})[年/\-.](\d{1,2})[月/\-.](\d{1,2})日?\s*(\d{2}:\d{2})?",
        txt,
    )
    if m_dt:
        doc.date = f"{int(m_dt.group(1)):04d}-{int(m_dt.group(2)):02d}-{int(m_dt.group(3)):02d}"
        doc.mmdd = to_mmdd(doc.date)
        if m_dt.group(4):
            doc.time = m_dt.group(4)
    elif not is_voucher:
        # Fallback: scan lines that are NOT expiry/validity lines
        for i, l in enumerate(lines):
            prev_l = lines[i - 1] if i > 0 else ""
            if any(bad in l or bad in prev_l for bad in ("有效日期", "有效期", "到期", "截止")):
                continue
            m_any = re.search(r"(20\d{2})[年/\-.](\d{1,2})[月/\-.](\d{1,2})日?\s*(\d{2}:\d{2})?", l)
            if m_any:
                doc.date = f"{int(m_any.group(1)):04d}-{int(m_any.group(2)):02d}-{int(m_any.group(3)):02d}"
                doc.mmdd = to_mmdd(doc.date)
                if m_any.group(4):
                    doc.time = m_any.group(4)
                break

    # 2. Amount priority: 实付￥285 (Dianping/Meituan voucher) > -525.00 (WeChat/Alipay) > 已付/应付/合计 > ￥xxx
    m_amt = re.search(r"实付(?:金额)?[：:\s]*[￥¥]\s*([0-9]+(?:\.[0-9]{1,2})?)", txt)
    if not m_amt:
        m_amt = re.search(r"[-－]\s*([0-9]+\.[0-9]{1,2})\b", txt)
    if not m_amt:
        m_amt = re.search(r"(?:已付金额|实付金额|应付金额|支付金额|合计)[：:\s]*[￥¥]?\s*([0-9]+(?:\.[0-9]{1,2})?)", txt)
    if not m_amt:
        m_amt = re.search(r"[￥¥]\s*([0-9]+(?:\.[0-9]{1,2})?)", txt)
    if m_amt:
        doc.amount = round2(float(m_amt.group(1)))

    # 3. Merchant extraction (prefer real restaurant/shop name over generic POS alias or phone status bar)
    merch_cands: List[str] = []
    m_full = re.search(r"商户全称[：:\s\n]*([^\n]+)", txt)
    m_prod = re.search(r"商品[：:\s\n]*([^\n]+)", txt)
    if m_full:
        val = m_full.group(1).strip()
        if not val.startswith("商户_"):
            merch_cands.append(val)
    if m_prod:
        val = m_prod.group(1).strip()
        if len(val) >= 3:
            merch_cands.append(val)

    # Scan for restaurant / store name lines (useful for Dianping/Meituan voucher screenshots)
    for l in lines:
        if any(k in l for k in ("餐饮", "酒馆", "酒店", "饭店", "餐厅", "烧鸟", "酒场", "火锅", "烧烤", "小厨", "面馆", "Bistro", "总店", "分店")) or re.search(r"店[）)]?$", l):
            if "本单发票" not in l and "收单机构" not in l and "适用范围" not in l:
                merch_cands.append(l)

    if not merch_cands:
        skip_words = {"当前状态", "支付成功", "已支付", "已使用", "账单详情", "全部账单", "知乎", "代金券"}
        for l in lines[:10]:
            if len(re.findall(r"[\u4e00-\u9fff]", l)) >= 3 and l not in skip_words and not re.search(r"代金券|全场通用|随时退", l):
                merch_cands.append(l)
                break

    if merch_cands:
        doc.merchant = merch_cands[0]

    if is_voucher:
        doc.notes = "代金券/团购实付记录"

    doc.city = extract_city_from_seller(" ".join(merch_cands), "", txt)
    if doc.amount <= 0:
        doc.warnings.append("支付截图金额待核对")
    elif not doc.date and not is_voucher:
        doc.warnings.append("支付截图日期待核对")
    return doc


def parse_single_file(file_path: str) -> ParsedDoc:
    fn = os.path.basename(file_path)
    ext = os.path.splitext(fn)[1].lower()
    is_image = ext in IMAGE_EXTS
    doc_id = hashlib.md5(file_path.encode("utf-8")).hexdigest()[:12]
    fhash = _file_sha256(file_path) if os.path.isfile(file_path) else ""

    txt = ""
    n_pages = 1
    used_ocr = False
    blocks: List[dict] = []

    try:
        if ext == ".pdf":
            txt, n_pages, used_ocr, blocks = _extract_pdf_text(file_path)
        elif is_image:
            with Image.open(file_path) as im:
                txt = _ocr_image(im)
            used_ocr = True
        elif ext == ".ofd":
            txt = _extract_ofd_text(file_path)
    except Exception as e:
        return ParsedDoc(
            id=doc_id,
            source_path=file_path,
            source_name=fn,
            ext=ext,
            is_image=is_image,
            file_hash=fhash,
            doc_type="other",
            warnings=[f"文件读取失败: {e}"],
        )

    doc = ParsedDoc(
        id=doc_id,
        source_path=file_path,
        source_name=fn,
        ext=ext,
        is_image=is_image,
        file_hash=fhash,
        used_ocr=used_ocr,
        page_count=n_pages,
        raw_snippet=re.sub(r"\s+", " ", txt)[:400],
    )

    has_invoice_header = any(k in txt for k in ("电子发票", "发票号码", "价税合计", "普通发票", "专用发票"))

    if "铁路电子客票" in txt or ("12306" in txt and ("电子客票号" in txt or "车" in txt)):
        return _parse_rail(doc, txt, blocks)

    if any(k in txt for k in ("民航发展基金", "燃油附加费", "航空运输", "杭空运输", "优空运输", "电子客票行程单", "电字客票行程单")) or (
        "承运人" in txt and "航班号" in txt
    ):
        return _parse_flight(doc, txt)

    if any(k in txt for k in ("滴滴出行-行程单", "DIDI TRAVEL", "行程起止日期", "高德地图", "AMAP ITINERARY", "打车——行程单")) or (
        ("行程单" in txt or "行程报销单" in fn) and "上车时间" in txt
    ):
        return _parse_ride_itinerary(doc, txt)

    if has_invoice_header and (
        any(k in txt for k in ("客运服务费", "客运服", "旅客运输服务", "滴滴出行", "网约车", "出行科技", "打车"))
        or "滴滴电子发票" in fn
        or "打车电子发票" in fn
    ):
        return _parse_ride_invoice(doc, txt)

    if has_invoice_header and any(k in txt for k in ("住宿服务", "住宿费")):
        return _parse_hotel_invoice(doc, txt)

    if has_invoice_header and (
        any(k in txt for k in (
            "餐饮服务", "餐饮费", "餐饮", "餐费", "饮食服务", "饮食",
            "非酒精饮料", "外卖", "饭店", "餐厅", "酒楼", "火锅", "烧烤", "小吃", "咖啡", "茶饮", "食堂",
        ))
        or any(k in fn for k in ("餐饮", "餐费"))
    ):
        return _parse_dining_invoice(doc, txt)

    if has_invoice_header and any(k in txt for k in ("酒店管理", "宾馆", "酒店")):
        return _parse_hotel_invoice(doc, txt)

    if not has_invoice_header and ("入住日期" in txt and "离店日期" in txt):
        return _parse_hotel_folio(doc, txt)

    if not has_invoice_header and (
        ("我的订单" in txt or "已离店" in txt or "再次预订" in txt)
        and re.search(r"20\d{2}[.\-/]\d{2}[.\-/]\d{2}\s*[-—~至]\s*20\d{2}[.\-/]\d{2}[.\-/]\d{2}", txt)
    ):
        return _parse_hotel_order_ref(doc, txt)

    if (not has_invoice_header) and (
        is_image
        or any(k in txt for k in ("支付成功", "交易单号", "商户全称", "支付时间", "已付金额", "付款方式", "收单机构", "微信支付", "支付宝", "代金券", "实付"))
    ):
        return _parse_dining_payment(doc, txt)

    doc.doc_type = "other"
    doc.invoice_no = _parse_invoice_no(txt)
    doc.invoice_date = _parse_invoice_date(txt)
    doc.date = doc.invoice_date or _parse_cn_date(txt)
    doc.mmdd = to_mmdd(doc.date)
    doc.amount = _parse_xiaoxie_amount(txt)
    buyer_name, buyer_tax_id, _, _, _ = _extract_buyer_and_seller(txt)
    doc.buyer_name = buyer_name
    doc.buyer_tax_id = buyer_tax_id
    is_special = "增值税专用发票" in txt
    doc.tax_type = "专票" if is_special else ("普票" if has_invoice_header else "")
    doc.deductible = is_special
    doc.warnings.append("未能自动确定票据类型，请手动确认")
    return doc


def scan_folder_files(source_dir: str, exclude_subfolders: set[str] | None = None) -> List[ParsedDoc]:
    """Scan top-level supported files in source_dir (never modifies any file)."""
    docs: List[ParsedDoc] = []
    if not os.path.isdir(source_dir):
        raise FileNotFoundError(f"文件夹不存在: {source_dir}")

    entries = sorted(os.listdir(source_dir))
    for name in entries:
        full = os.path.join(source_dir, name)
        if not os.path.isfile(full):
            continue
        if name.startswith("~$") or name.startswith("."):
            continue
        ext = os.path.splitext(name)[1].lower()
        if ext not in SUPPORTED_EXTS:
            continue
        docs.append(parse_single_file(full))
    return docs
