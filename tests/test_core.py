from __future__ import annotations

import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

import openpyxl
import pymupdf

from app.auditor import run_ai_audit
from app.excel_builder import build_reimbursement_excel
from app.grouper import assign_target_names_and_sort, build_default_header, build_trip_rows, pair_documents
from app.models import HeaderConfig, ParsedDoc
from app.pdf_builder import A4_H, A4_W, compose_print_pdf
from app.utils import extract_city_from_seller, normalize_station_city, rmb_uppercase


def test_rmb_uppercase():
    assert rmb_uppercase(0) == "零元整"
    assert rmb_uppercase(16091) == "壹万陆仟零玖拾壹元整"
    assert rmb_uppercase(1234.5) == "壹仟贰佰叁拾肆元伍角整"
    assert rmb_uppercase(1234.56) == "壹仟贰佰叁拾肆元伍角陆分"
    assert rmb_uppercase(1005.08) == "壹仟零伍元零捌分"
    assert rmb_uppercase(100000) == "壹拾万元整"
    assert rmb_uppercase(100050) == "壹拾万零伍拾元整"
    assert rmb_uppercase(20500.3) == "贰万零伍佰元叁角整"


def test_city_normalization():
    assert normalize_station_city("上海虹桥站") == "上海"
    assert normalize_station_city("新郑机场站") == "新郑"
    assert normalize_station_city("济南西站") == "济南"
    assert normalize_station_city("上海 虹桥", is_flight=True) == "上海"
    assert normalize_station_city("郑州新郑", is_flight=True) == "郑州"
    assert extract_city_from_seller("某省示范酒店管理有限公司", "91410700MA00000000") == "新乡"
    assert extract_city_from_seller("郑州示范酒店管理有限公司", "91410100MA00000000") == "郑州"


def test_split_payment_and_audit():
    docs = [
        ParsedDoc(
            id="r1", source_path="r1.pdf", source_name="r1.pdf", ext=".pdf",
            doc_type="rail", date="2026-09-10", mmdd="0910", time="08:55",
            from_city="上海", to_city="新乡", amount=500.0, tax_type="客票", deductible=True,
            buyer_tax_id="91000000MA00000001", passenger_name="张三",
        ),
        ParsedDoc(
            id="r2", source_path="r2.pdf", source_name="r2.pdf", ext=".pdf",
            doc_type="rail", date="2026-09-11", mmdd="0911", time="17:00",
            from_city="新乡", to_city="上海", amount=500.0, tax_type="客票", deductible=True,
            buyer_tax_id="91000000MA00000001", passenger_name="张三",
        ),
        ParsedDoc(
            id="d1", source_path="d1.pdf", source_name="d1.pdf", ext=".pdf",
            doc_type="dining_invoice", date="2026-09-12", invoice_date="2026-09-12", mmdd="0912",
            city="新乡", merchant="示例小酒馆餐饮有限公司", amount=493.0, tax_type="普票", deductible=False,
            buyer_tax_id="91000000MA00000001",
        ),
        ParsedDoc(
            id="p1", source_path="p1.jpg", source_name="p1.jpg", ext=".jpg", is_image=True,
            doc_type="dining_payment", date="2026-09-10", mmdd="0910",
            city="新乡", merchant="示例小酒馆", amount=208.0,
        ),
        ParsedDoc(
            id="p2", source_path="p2.jpg", source_name="p2.jpg", ext=".jpg", is_image=True,
            doc_type="dining_payment", date="", mmdd="",
            city="", merchant="示例小酒馆代金券", amount=285.0,
        ),
    ]

    docs, _ = pair_documents(docs, dining_date_mode="payment")
    docs = assign_target_names_and_sort(docs)
    rows, _ = build_trip_rows(docs)
    header = HeaderConfig(title="示例差旅费报销单", department="测试部", person_name="张三", reason="测试出差", excel_filename="test.xlsx")
    audit = run_ai_audit(docs, rows, header, home_city="上海")

    din = next(d for d in docs if d.id == "d1")
    assert din.pair_status == "paired" and din.is_split_payment is True
    assert din.target_name == "0910 餐饮 493.pdf"
    assert audit.counts["error"] == 0, audit

    with tempfile.TemporaryDirectory() as tmp:
        xlsx_path = os.path.join(tmp, "out.xlsx")
        gt, gt_cn = build_reimbursement_excel(rows, header, len(docs), xlsx_path)
        assert gt == 1493.0 and gt_cn == "壹仟肆佰玖拾叁元整"
        wb = openpyxl.load_workbook(xlsx_path)
        ws = wb.active
        assert "壹仟肆佰玖拾叁元整" in str(ws.cell(6 + len(rows), 1).value)

        # Test 2-up top-aligned PDF composition
        p_a = os.path.join(tmp, "a.pdf")
        p_b = os.path.join(tmp, "b.pdf")
        for p in (p_a, p_b):
            d = pymupdf.open()
            pg = d.new_page(width=595, height=397)
            pg.insert_text((50, 100), "TEST INVOICE")
            d.save(p)
            d.close()
        out_pdf = os.path.join(tmp, "merged.pdf")
        pages = compose_print_pdf([p_a, p_b], out_pdf, layout_mode="2up", scale_percent=75, cut_line=True, align_top=True)
        assert pages == 1
        d_out = pymupdf.open(out_pdf)
        assert abs(d_out[0].rect.width - A4_W) < 1 and abs(d_out[0].rect.height - A4_H) < 1
        d_out.close()


if __name__ == "__main__":
    test_rmb_uppercase()
    test_city_normalization()
    test_split_payment_and_audit()
    print("[ALL TESTS PASSED]")
