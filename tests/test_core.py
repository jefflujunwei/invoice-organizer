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
from app.drafts import delete_draft, list_drafts, load_draft, save_draft
from app.excel_builder import build_reimbursement_excel
from app.grouper import (
    assign_target_names_and_sort,
    build_default_header,
    build_trip_rows,
    collect_missing_requirements,
    merge_trip_rows_preserving_edits,
    pair_documents,
)
from app.models import DraftPayload, GenerateRequest, HeaderConfig, ParsedDoc, PrintSettings, TripRow
from app.pdf_builder import A4_H, A4_W, compose_print_pdf
from app.server import generate_all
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
        # Default Excel & PDF print setup is now A4 Portrait
        assert ws.page_setup.orientation == ws.ORIENTATION_PORTRAIT
        assert str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4)
        assert ws.page_setup.fitToWidth == 1

        # Optional landscape orientation remains supported
        xlsx_land = os.path.join(tmp, "out_land.xlsx")
        build_reimbursement_excel(rows, header, len(docs), xlsx_land, orientation="landscape")
        wb_l = openpyxl.load_workbook(xlsx_land)
        assert wb_l.active.page_setup.orientation == wb_l.active.ORIENTATION_LANDSCAPE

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


def test_missing_pair_gate_and_draft_stash():
    with tempfile.TemporaryDirectory() as tmp:
        src_dir = os.path.join(tmp, "trip_receipts")
        drafts_dir = os.path.join(tmp, "drafts")
        os.makedirs(src_dir, exist_ok=True)

        # Create real minimal PDFs in src_dir so generate_all & draft detection work on real files
        din_pdf = os.path.join(src_dir, "dining_493.pdf")
        pay1_pdf = os.path.join(src_dir, "pay_208.pdf")
        ride_pdf = os.path.join(src_dir, "ride_38.pdf")
        hotel_pdf = os.path.join(src_dir, "hotel_350.pdf")
        for p in (din_pdf, pay1_pdf, ride_pdf, hotel_pdf):
            doc = pymupdf.open()
            pg = doc.new_page(width=595, height=397)
            pg.insert_text((50, 100), os.path.basename(p))
            doc.save(p)
            doc.close()

        docs = [
            ParsedDoc(
                id="d1", source_path=din_pdf, source_name="dining_493.pdf", ext=".pdf",
                doc_type="dining_invoice", date="2026-09-10", invoice_date="2026-09-10", mmdd="0910",
                city="新乡", merchant="示例小酒馆餐饮有限公司", amount=493.0, tax_type="普票",
            ),
            # Partial split payment: only ¥208 present, missing ¥285 voucher
            ParsedDoc(
                id="p1", source_path=pay1_pdf, source_name="pay_208.pdf", ext=".pdf",
                doc_type="dining_payment", date="2026-09-10", mmdd="0910",
                city="新乡", merchant="示例小酒馆", amount=208.0,
            ),
            ParsedDoc(
                id="rd1", source_path=ride_pdf, source_name="ride_38.pdf", ext=".pdf",
                doc_type="ride_invoice", date="2026-09-10", mmdd="0910",
                city="新乡", amount=38.0,
            ),
            # Hotel invoice without folio should NOT block generation
            ParsedDoc(
                id="h1", source_path=hotel_pdf, source_name="hotel_350.pdf", ext=".pdf",
                doc_type="hotel_invoice", date="2026-09-10", mmdd="0910",
                city="新乡", amount=350.0, tax_type="专票", deductible=True,
            ),
        ]

        docs, _ = pair_documents(docs, dining_date_mode="payment")
        docs = assign_target_names_and_sort(docs)
        rows, _ = build_trip_rows(docs)
        rows[0].remark = "用户手工备注：接待张总"
        manual_row = TripRow(id="row_manual_1", dep_month=9, dep_day=10, other_item="停车费", other_amount=20.0, remark="手工行")
        rows.append(manual_row)

        missing = collect_missing_requirements(docs)
        labels = {m.category_label for m in missing}
        assert labels == {"餐饮缺支付截图", "支付截图缺餐饮发票", "网约车缺行程单"}, missing
        din_miss = next(m for m in missing if m.doc_id == "d1")
        assert "493" in din_miss.missing_what
        assert "285" in din_miss.candidate_hint  # Smart split-payment diff hint!

        header = HeaderConfig(title="差旅费报销单", department="测试部", person_name="张三", reason="出差", excel_filename="test.xlsx")
        settings = PrintSettings(export_excel_pdf=False, excel_pdf_orientation="portrait")

        # Non-blocking reminder: generate_all succeeds even with missing pairs, emitting explicit reminders in warnings
        res_partial = generate_all(GenerateRequest(source_dir=src_dir, docs=docs, trip_rows=rows, header=header, settings=settings))
        assert os.path.isfile(res_partial.excel_path)
        assert any("缺失配对提醒" in w and "餐饮缺支付截图" in w for w in res_partial.warnings)
        assert any("网约车缺行程单" in w for w in res_partial.warnings)

        # Save draft locally (must NOT touch src_dir!)
        before_src_files = sorted(os.listdir(src_dir))
        summary = save_draft(
            DraftPayload(
                name="9月新乡出差",
                note="等同事发285元代金券截图和滴滴行程单",
                source_dir=src_dir,
                docs=docs,
                trip_rows=rows,
                header=header,
                settings=settings,
                home_city="上海",
            ),
            drafts_dir=drafts_dir,
        )
        assert sorted(os.listdir(src_dir)) == before_src_files  # source_dir stays 100% read-only!
        assert summary.missing_count == 3
        assert len(list_drafts(drafts_dir=drafts_dir)) == 1

        # Simulate user dropping missing files into src_dir later
        pay2_pdf = os.path.join(src_dir, "pay_285.pdf")
        ride_iti_pdf = os.path.join(src_dir, "ride_38_iti.pdf")
        for p in (pay2_pdf, ride_iti_pdf):
            doc = pymupdf.open()
            pg = doc.new_page(width=595, height=397)
            pg.insert_text((50, 100), os.path.basename(p))
            doc.save(p)
            doc.close()

        # Reload draft -> detects newly added files automatically
        loaded = load_draft(summary.draft_id, drafts_dir=drafts_dir)
        assert set(loaded.new_files_in_source_dir) == {"pay_285.pdf", "ride_38_iti.pdf"}
        assert loaded.settings.excel_pdf_orientation == "portrait"

        # Supplement the two missing files & verify edit-preserving row merge + gate unlock
        docs.append(ParsedDoc(
            id="p2", source_path=pay2_pdf, source_name="pay_285.pdf", ext=".pdf",
            doc_type="dining_payment", date="", mmdd="", merchant="示例小酒馆代金券", amount=285.0,
        ))
        docs.append(ParsedDoc(
            id="ri1", source_path=ride_iti_pdf, source_name="ride_38_iti.pdf", ext=".pdf",
            doc_type="ride_itinerary", date="2026-09-10", mmdd="0910", city="新乡", amount=38.0,
        ))
        docs, _ = pair_documents(docs, dining_date_mode="payment")
        docs = assign_target_names_and_sort(docs)
        rebuilt, _ = build_trip_rows(docs)
        merged_rows = merge_trip_rows_preserving_edits(rows, rebuilt)
        assert any(r.id == "row_manual_1" for r in merged_rows)
        assert any("用户手工备注：接待张总" in r.remark for r in merged_rows)
        assert collect_missing_requirements(docs) == []

        # Now generate_all succeeds!
        res = generate_all(GenerateRequest(source_dir=src_dir, docs=docs, trip_rows=merged_rows, header=header, settings=settings))
        assert os.path.isfile(res.excel_path)
        assert res.renamed_count == 6

        # Delete draft cleanly
        assert delete_draft(summary.draft_id, drafts_dir=drafts_dir) is True
        assert list_drafts(drafts_dir=drafts_dir) == []


def test_all_dining_synced_to_reimbursement_rows():
    """Verify paired dining, unpaired dining invoice (even undated), and standalone dining payment
    screenshots all sync into the reimbursement table & Excel without double-counting split payments."""
    docs = [
        ParsedDoc(
            id="r1", source_path="r1.pdf", source_name="r1.pdf", ext=".pdf",
            doc_type="rail", date="2026-10-10", mmdd="1010", time="08:00",
            from_city="上海", to_city="郑州", amount=400.0, tax_type="客票", deductible=True,
        ),
        # Unpaired dining invoice WITH date
        ParsedDoc(
            id="d_inv1", source_path="d1.pdf", source_name="d1.pdf", ext=".pdf",
            doc_type="dining_invoice", date="2026-10-10", invoice_date="2026-10-10", mmdd="1010",
            city="郑州", merchant="老味道烩面馆", amount=120.0, tax_type="普票",
        ),
        # Unpaired dining invoice WITHOUT date (must NOT be dropped!)
        ParsedDoc(
            id="d_inv2", source_path="d2.pdf", source_name="d2.pdf", ext=".pdf",
            doc_type="dining_invoice", date="", invoice_date="", mmdd="",
            city="郑州", merchant="无日期餐厅", amount=80.0, tax_type="普票",
        ),
        # Standalone dining payment screenshot without matching invoice (must be synced to meal_amount!)
        ParsedDoc(
            id="d_pay_only", source_path="p_only.jpg", source_name="p_only.jpg", ext=".jpg", is_image=True,
            doc_type="dining_payment", date="2026-10-10", mmdd="1010",
            city="郑州", merchant="路边咖啡店", amount=35.5,
        ),
        # Partial split payment belonging to d_inv1 (same merchant, smaller amount -> must NOT double-count!)
        ParsedDoc(
            id="d_pay_part", source_path="p_part.jpg", source_name="p_part.jpg", ext=".jpg", is_image=True,
            doc_type="dining_payment", date="2026-10-10", mmdd="1010",
            city="郑州", merchant="老味道烩面馆", amount=50.0,
        ),
    ]

    docs, _ = pair_documents(docs, dining_date_mode="payment")
    rows, _ = build_trip_rows(docs)

    total_meal = round(sum((r.meal_amount or 0.0) for r in rows), 2)
    # Expected meal total: 120 (d_inv1) + 80 (d_inv2 undated) + 35.5 (standalone pay) = 235.5 (NOT +50 partial)
    assert total_meal == 235.5, f"Expected 235.5, got {total_meal}, rows={rows}"

    # Undated dining row must NOT get fake 12月31日
    undated_row = next(r for r in rows if r.id == "row_9999-12-31")
    assert undated_row.dep_month is None and undated_row.dep_day is None
    assert undated_row.meal_amount == 80.0

    # Accounting reconciliation in auditor must match exact Excel total (400 + 235.5 = 635.5)
    header = HeaderConfig(title="差旅费报销单", department="测试部", person_name="张三", reason="出差", excel_filename="test.xlsx")
    audit = run_ai_audit(docs, rows, header, home_city="上海")
    reconcile_cat = next(c for c in audit.categories if c.key == "reconcile")
    assert any("账票金额精确一致：¥635.50" in it.title for it in reconcile_cat.items), reconcile_cat.items

    # Verify Excel output contains the exact meal sum and grand total
    with tempfile.TemporaryDirectory() as tmp:
        out_xlsx = os.path.join(tmp, "dining_check.xlsx")
        gt, _ = build_reimbursement_excel(rows, header, len(docs), out_xlsx)
        assert gt == 635.5


if __name__ == "__main__":
    test_rmb_uppercase()
    test_city_normalization()
    test_split_payment_and_audit()
    test_missing_pair_gate_and_draft_stash()
    test_all_dining_synced_to_reimbursement_rows()
    print("[ALL TESTS PASSED]")
