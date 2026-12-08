from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from typing import List, Optional

from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import FileResponse, HTMLResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from .auditor import run_ai_audit
from .config import load_local_config
from .drafts import (
    compute_missing_on_copy,
    delete_draft,
    list_drafts,
    list_supported_source_files,
    load_draft,
    save_draft,
)
from .excel_builder import build_reimbursement_excel, compute_grand_total, export_excel_to_pdf
from .grouper import (
    assign_target_names_and_sort,
    build_default_header,
    build_trip_rows,
    collect_missing_requirements,
    merge_trip_rows_preserving_edits,
    pair_documents,
)
from .models import (
    AuditReport,
    AuditRequest,
    DraftPayload,
    DraftRecord,
    DraftSummary,
    GenerateRequest,
    GenerateResponse,
    HeaderConfig,
    ParsedDoc,
    PrintSettings,
    ScanResponse,
    TripRow,
)
from .parser import SUPPORTED_EXTS, parse_single_file, scan_folder_files
from .pdf_builder import compose_print_pdf, ensure_pdf_copy, render_2up_preview_png
from .utils import rmb_uppercase, round2, sanitize_filename

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATIC_DIR = os.path.join(BASE_DIR, "static")

app = FastAPI(title="差旅报销票据整理助手")
if os.path.isdir(STATIC_DIR):
    app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


class ScanRequest(BaseModel):
    source_dir: str
    dining_date_mode: str = "payment"


class RecomputeRequest(BaseModel):
    docs: List[ParsedDoc]
    dining_date_mode: str = "payment"
    rebuild_rows: bool = False
    preserve_edits: bool = False
    trip_rows: Optional[List[TripRow]] = None
    header: Optional[HeaderConfig] = None
    home_city: str = ""


class SupplementFilesRequest(BaseModel):
    file_paths: List[str]
    docs: List[ParsedDoc]
    trip_rows: List[TripRow]
    header: HeaderConfig
    dining_date_mode: str = "payment"
    home_city: str = ""


class SyncFolderRequest(BaseModel):
    source_dir: str
    docs: List[ParsedDoc]
    trip_rows: List[TripRow]
    header: HeaderConfig
    dining_date_mode: str = "payment"
    home_city: str = ""


class Preview2UpRequest(BaseModel):
    docs: List[ParsedDoc]
    settings: PrintSettings


class FolderPathRequest(BaseModel):
    path: str


def _compute_summary(docs: List[ParsedDoc], trip_rows: List[TripRow]) -> dict:
    included = [d for d in docs if d.included]
    counts = {
        "total_files": len(docs),
        "included_files": len(included),
        "rail": sum(1 for d in included if d.doc_type == "rail"),
        "flight": sum(1 for d in included if d.doc_type == "flight"),
        "ride_invoice": sum(1 for d in included if d.doc_type == "ride_invoice"),
        "ride_itinerary": sum(1 for d in included if d.doc_type == "ride_itinerary"),
        "hotel_invoice": sum(1 for d in included if d.doc_type == "hotel_invoice"),
        "hotel_special": sum(1 for d in included if d.doc_type == "hotel_invoice" and d.tax_type == "专票"),
        "dining_invoice": sum(1 for d in included if d.doc_type == "dining_invoice"),
        "dining_payment": sum(1 for d in included if d.doc_type == "dining_payment"),
        "other": sum(1 for d in included if d.doc_type == "other"),
        "deductible": sum(1 for d in included if d.deductible),
        "ocr_count": sum(1 for d in included if d.used_ocr),
        "image_count": sum(1 for d in included if d.is_image),
    }
    grand_total = compute_grand_total(trip_rows)
    counts["grand_total"] = grand_total
    counts["grand_total_cn"] = rmb_uppercase(grand_total)
    counts["trip_row_count"] = len(trip_rows)
    return counts


@app.get("/", response_class=HTMLResponse)
def index():
    html_path = os.path.join(STATIC_DIR, "index.html")
    with open(html_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


@app.get("/api/config")
def get_config():
    cfg = load_local_config()
    return {
        "home_city": cfg.get("home_city", "上海"),
        "demo_path": cfg.get("demo_path", ""),
    }


@app.post("/api/pick-folder")
def pick_folder(initial_dir: Optional[str] = None):
    """Open native Windows folder browser dialog."""
    init_escaped = (initial_dir or "").replace("'", "''")
    ps_script = f"""
Add-Type -AssemblyName System.Windows.Forms
$dlg = New-Object System.Windows.Forms.FolderBrowserDialog
$dlg.Description = '请选择存放原始报销票据的文件夹（不会修改原文件夹内任何文件）'
$dlg.ShowNewFolderButton = $false
if ('{init_escaped}' -and (Test-Path -LiteralPath '{init_escaped}')) {{
    $dlg.SelectedPath = '{init_escaped}'
}}
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$owner.StartPosition = 'CenterScreen'
$owner.Opacity = 0
$owner.ShowInTaskbar = $false
$res = $dlg.ShowDialog($owner)
$owner.Dispose()
if ($res -eq [System.Windows.Forms.DialogResult]::OK) {{
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    Write-Output $dlg.SelectedPath
}}
"""
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=180,
        )
        selected = (proc.stdout or "").strip()
        return {"path": selected}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"打开文件夹选择器失败: {e}")


@app.post("/api/pick-files")
def pick_files(initial_dir: Optional[str] = None):
    """Open native Windows multi-file picker dialog for supplementing missing receipts (read-only)."""
    init_escaped = (initial_dir or "").replace("'", "''")
    ps_script = f"""
Add-Type -AssemblyName System.Windows.Forms
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = '请选择要补充的发票或支付截图（可多选，不会修改原文件夹）'
$dlg.Multiselect = $true
$dlg.Filter = '报销票据与截图 (*.pdf;*.jpg;*.jpeg;*.png;*.bmp;*.webp;*.tif;*.tiff;*.ofd)|*.pdf;*.jpg;*.jpeg;*.png;*.bmp;*.webp;*.tif;*.tiff;*.ofd|所有文件 (*.*)|*.*'
if ('{init_escaped}' -and (Test-Path -LiteralPath '{init_escaped}')) {{
    $dlg.InitialDirectory = '{init_escaped}'
}}
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$owner.StartPosition = 'CenterScreen'
$owner.Opacity = 0
$owner.ShowInTaskbar = $false
$res = $dlg.ShowDialog($owner)
$owner.Dispose()
if ($res -eq [System.Windows.Forms.DialogResult]::OK) {{
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    foreach ($fn in $dlg.FileNames) {{
        Write-Output $fn
    }}
}}
"""
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=180,
        )
        paths = [line.strip() for line in (proc.stdout or "").splitlines() if line.strip()]
        return {"paths": paths}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"打开文件选择器失败: {e}")


@app.post("/api/open-folder")
def open_folder(req: FolderPathRequest):
    target = os.path.abspath(req.path)
    if not os.path.isdir(target):
        raise HTTPException(status_code=404, detail=f"目录不存在: {target}")
    subprocess.Popen(["explorer.exe", target])
    return {"ok": True}


@app.get("/api/preview-file")
def preview_file(path: str = Query(...)):
    abs_path = os.path.abspath(path)
    if not os.path.isfile(abs_path):
        raise HTTPException(status_code=404, detail="文件不存在")
    ext = os.path.splitext(abs_path)[1].lower()
    media_map = {
        ".pdf": "application/pdf",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".bmp": "image/bmp",
        ".webp": "image/webp",
    }
    if ext not in media_map:
        raise HTTPException(status_code=400, detail="不支持预览此文件类型")
    return FileResponse(abs_path, media_type=media_map[ext])


@app.post("/api/scan", response_model=ScanResponse)
def scan_folder(req: ScanRequest):
    src = req.source_dir.strip().strip('"').strip("'")
    if not src or not os.path.isdir(src):
        raise HTTPException(status_code=400, detail=f"文件夹路径不存在，请检查: {src}")

    docs = scan_folder_files(src)
    docs, pair_warns = pair_documents(docs, dining_date_mode=req.dining_date_mode)
    docs = assign_target_names_and_sort(docs)
    trip_rows, group_warns = build_trip_rows(docs)
    header = build_default_header(docs, trip_rows)

    all_warnings = pair_warns + group_warns
    summary = _compute_summary(docs, trip_rows)
    audit = run_ai_audit(docs, trip_rows, header)
    missing_requirements = collect_missing_requirements(docs)
    return ScanResponse(
        source_dir=os.path.abspath(src),
        docs=docs,
        trip_rows=trip_rows,
        header=header,
        warnings=all_warnings,
        summary=summary,
        audit=audit,
        missing_requirements=missing_requirements,
    )


@app.post("/api/audit", response_model=AuditReport)
def audit_reimbursement(req: AuditRequest):
    return run_ai_audit(req.docs, req.trip_rows, req.header, home_city=req.home_city)


@app.post("/api/recompute")
def recompute(req: RecomputeRequest):
    docs = [ParsedDoc(**d.model_dump()) for d in req.docs]
    docs, pair_warns = pair_documents(docs, dining_date_mode=req.dining_date_mode)
    docs = assign_target_names_and_sort(docs)
    trip_rows: List[TripRow] = []
    group_warns: List[str] = []
    if req.rebuild_rows:
        built_rows, group_warns = build_trip_rows(docs)
        if req.preserve_edits and req.trip_rows:
            trip_rows = merge_trip_rows_preserving_edits(req.trip_rows, built_rows)
        else:
            trip_rows = built_rows
    elif req.trip_rows is not None:
        trip_rows = req.trip_rows

    header = build_default_header(docs, trip_rows) if req.rebuild_rows else None
    missing_requirements = collect_missing_requirements(docs)
    audit = None
    if req.header is not None or header is not None:
        audit = run_ai_audit(docs, trip_rows, req.header or header, home_city=req.home_city)

    return {
        "docs": [d.model_dump() for d in docs],
        "trip_rows": [r.model_dump() for r in trip_rows] if req.rebuild_rows else None,
        "header": header.model_dump() if header else None,
        "warnings": pair_warns + group_warns,
        "missing_requirements": [m.model_dump() for m in missing_requirements],
        "audit": audit.model_dump() if audit else None,
    }


@app.post("/api/supplement-files")
def supplement_files(req: SupplementFilesRequest):
    """Parse newly selected supplemental files (without touching source_dir) and merge into current session."""
    docs = [ParsedDoc(**d.model_dump()) for d in req.docs]
    known_paths = {os.path.normcase(os.path.abspath(d.source_path)) for d in docs if d.source_path}
    added_files: List[str] = []
    skipped_files: List[str] = []

    for raw_p in req.file_paths:
        p = os.path.abspath(raw_p.strip().strip('"').strip("'"))
        if not os.path.isfile(p):
            skipped_files.append(f"{os.path.basename(p)}（文件不存在）")
            continue
        ext = os.path.splitext(p)[1].lower()
        if ext not in SUPPORTED_EXTS:
            skipped_files.append(f"{os.path.basename(p)}（不支持的格式）")
            continue
        norm_p = os.path.normcase(p)
        if norm_p in known_paths:
            skipped_files.append(f"{os.path.basename(p)}（已在清单中）")
            continue
        parsed = parse_single_file(p)
        docs.append(parsed)
        known_paths.add(norm_p)
        added_files.append(parsed.source_name)

    docs, pair_warns = pair_documents(docs, dining_date_mode=req.dining_date_mode)
    docs = assign_target_names_and_sort(docs)
    built_rows, group_warns = build_trip_rows(docs)
    merged_rows = merge_trip_rows_preserving_edits(req.trip_rows, built_rows)
    missing_requirements = collect_missing_requirements(docs)
    audit = run_ai_audit(docs, merged_rows, req.header, home_city=req.home_city)

    return {
        "docs": [d.model_dump() for d in docs],
        "trip_rows": [r.model_dump() for r in merged_rows],
        "warnings": pair_warns + group_warns,
        "missing_requirements": [m.model_dump() for m in missing_requirements],
        "audit": audit.model_dump(),
        "added_files": added_files,
        "skipped_files": skipped_files,
        "attachment_count": sum(1 for d in docs if d.included),
    }


@app.post("/api/sync-folder")
def sync_folder(req: SyncFolderRequest):
    """Incrementally scan source_dir for newly dropped files and merge while preserving manual edits."""
    src = os.path.abspath(req.source_dir.strip().strip('"').strip("'"))
    if not os.path.isdir(src):
        raise HTTPException(status_code=400, detail=f"源文件夹不存在: {src}")

    src_norm = os.path.normcase(src)
    docs: List[ParsedDoc] = []
    removed_files: List[str] = []
    for d in req.docs:
        d_copy = ParsedDoc(**d.model_dump())
        if d_copy.source_path:
            abs_p = os.path.abspath(d_copy.source_path)
            in_src = os.path.normcase(os.path.dirname(abs_p)) == src_norm
            if in_src and not os.path.isfile(abs_p):
                removed_files.append(d_copy.source_name)
                continue
        docs.append(d_copy)

    known_paths = {os.path.normcase(os.path.abspath(d.source_path)) for d in docs if d.source_path}
    disk_files = list_supported_source_files(src)
    added_files: List[str] = []
    for p in disk_files:
        if os.path.normcase(p) not in known_paths:
            parsed = parse_single_file(p)
            docs.append(parsed)
            known_paths.add(os.path.normcase(p))
            added_files.append(parsed.source_name)

    docs, pair_warns = pair_documents(docs, dining_date_mode=req.dining_date_mode)
    docs = assign_target_names_and_sort(docs)
    built_rows, group_warns = build_trip_rows(docs)
    merged_rows = merge_trip_rows_preserving_edits(req.trip_rows, built_rows)
    missing_requirements = collect_missing_requirements(docs)
    audit = run_ai_audit(docs, merged_rows, req.header, home_city=req.home_city)

    return {
        "docs": [d.model_dump() for d in docs],
        "trip_rows": [r.model_dump() for r in merged_rows],
        "warnings": pair_warns + group_warns,
        "missing_requirements": [m.model_dump() for m in missing_requirements],
        "audit": audit.model_dump(),
        "added_files": added_files,
        "removed_files": removed_files,
        "attachment_count": sum(1 for d in docs if d.included),
    }


@app.get("/api/drafts", response_model=List[DraftSummary])
def api_list_drafts():
    return list_drafts()


@app.post("/api/drafts", response_model=DraftSummary)
def api_save_draft(payload: DraftPayload):
    try:
        return save_draft(payload)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"暂存草稿失败: {e}")


@app.get("/api/drafts/{draft_id}", response_model=DraftRecord)
def api_load_draft(draft_id: str):
    try:
        return load_draft(draft_id)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))


@app.delete("/api/drafts/{draft_id}")
def api_delete_draft(draft_id: str):
    try:
        deleted = delete_draft(draft_id)
        return {"ok": True, "deleted": deleted}
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/api/preview-2up")
def preview_2up(req: Preview2UpRequest):
    included = [d for d in req.docs if d.included and os.path.isfile(d.source_path)]
    if not included:
        raise HTTPException(status_code=400, detail="没有可预览的票据文件")

    # Pick 2 varied representative docs (e.g. first rail/hotel/dining + first ride_itinerary/payment, else first 2)
    sample: List[ParsedDoc] = []
    landscape_first = next((d for d in included if d.doc_type in ("rail", "flight", "hotel_invoice", "dining_invoice", "ride_invoice")), None)
    portrait_second = next((d for d in included if d.doc_type in ("ride_itinerary", "dining_payment") and d != landscape_first), None)
    if landscape_first:
        sample.append(landscape_first)
    if portrait_second:
        sample.append(portrait_second)
    for d in included:
        if len(sample) >= 2:
            break
        if d not in sample:
            sample.append(d)

    with tempfile.TemporaryDirectory() as tmp:
        png_bytes = render_2up_preview_png(sample, req.settings, tmp)
    return Response(content=png_bytes, media_type="image/png")


@app.post("/api/generate", response_model=GenerateResponse)
def generate_all(req: GenerateRequest):
    src = os.path.abspath(req.source_dir.strip().strip('"').strip("'"))
    if not os.path.isdir(src):
        raise HTTPException(status_code=400, detail=f"源文件夹不存在: {src}")

    # Hard gate: block generation when required paired materials (e.g. dining payment screenshot, ride itinerary) are missing
    missing_reqs, _ = compute_missing_on_copy(req.docs, dining_date_mode=req.settings.dining_date_mode)
    if missing_reqs:
        raise HTTPException(
            status_code=400,
            detail={
                "code": "MISSING_REQUIRED_PAIRS",
                "message": f"还有 {len(missing_reqs)} 项票据缺少配对材料，请补充完整后再生成，或先点击「暂存进度」留待后续补齐。",
                "missing_requirements": [m.model_dump() for m in missing_reqs],
            },
        )

    sub = sanitize_filename(req.settings.output_subfolder or "已整理")
    if not sub or sub in (".", ".."):
        sub = "已整理"

    output_dir = os.path.abspath(os.path.join(src, sub))
    # Strict safety invariant: output_dir MUST be a strict child of src; never touch src files!
    if os.path.dirname(output_dir) != src or output_dir == src:
        raise HTTPException(status_code=400, detail="输出子文件夹名称不合法，不能覆盖源目录")

    os.makedirs(output_dir, exist_ok=True)
    warnings: List[str] = []

    included_docs = [d for d in req.docs if d.included]
    # Re-verify collision-free target names while respecting user's edits
    seen_names: set[str] = set()
    for d in included_docs:
        tname = sanitize_filename(d.target_name or "")
        if not tname.lower().endswith(".pdf"):
            tname = os.path.splitext(tname)[0] + ".pdf"
        base, ext = os.path.splitext(tname)
        cand = tname
        idx = 2
        while cand.lower() in seen_names:
            cand = f"{base}({idx}){ext}"
            idx += 1
        seen_names.add(cand.lower())
        d.target_name = cand

    # 1. Stage / copy renamed PDFs into output_dir (images automatically converted to PDF!)
    renamed_pdf_paths: List[str] = []
    deductible_pdf_paths: List[str] = []
    temp_stage_dir: Optional[str] = None
    if not req.settings.generate_renamed_files:
        temp_stage_dir = tempfile.mkdtemp(prefix="reimb_stage_")

    try:
        stage_root = output_dir if req.settings.generate_renamed_files else temp_stage_dir
        assert stage_root is not None

        for d in included_docs:
            if not os.path.isfile(d.source_path):
                warnings.append(f"原文件不存在，已跳过: {d.source_name}")
                continue
            dst_pdf = os.path.join(stage_root, d.target_name)
            try:
                ensure_pdf_copy(d, dst_pdf)
                renamed_pdf_paths.append(dst_pdf)
                if d.deductible:
                    deductible_pdf_paths.append(dst_pdf)
            except Exception as e:
                warnings.append(f"处理文件 [{d.source_name}] 失败: {e}")

        # 2. Generate Excel + optional Excel->PDF
        excel_path: Optional[str] = None
        excel_pdf_path: Optional[str] = None
        grand_total = compute_grand_total(req.trip_rows)
        grand_total_cn = rmb_uppercase(grand_total)

        if req.settings.generate_excel:
            xlsx_name = sanitize_filename(req.header.excel_filename or "差旅费报销单.xlsx")
            if not xlsx_name.lower().endswith(".xlsx"):
                xlsx_name += ".xlsx"
            excel_path = os.path.join(output_dir, xlsx_name)
            att_count = req.header.attachment_count if req.header.attachment_count is not None else len(renamed_pdf_paths)
            grand_total, grand_total_cn = build_reimbursement_excel(
                trip_rows=req.trip_rows,
                header=req.header,
                attachment_count=att_count,
                out_xlsx_path=excel_path,
                orientation=req.settings.excel_pdf_orientation,
            )
            if req.settings.export_excel_pdf:
                pdf_out = os.path.join(output_dir, "差旅报销单.pdf")
                ok, err = export_excel_to_pdf(
                    excel_path,
                    pdf_out,
                    orientation=req.settings.excel_pdf_orientation,
                )
                if ok:
                    excel_pdf_path = pdf_out
                else:
                    warnings.append(f"Excel 已生成，但自动导出差旅报销单.pdf 失败（可在 Excel 中手动另存为 PDF）: {err}")

        # 3. Compose Total Print PDF (2-up scaled to e.g. 75%)
        total_pdf_path: Optional[str] = None
        total_pdf_pages = 0
        if req.settings.generate_total_pdf and renamed_pdf_paths:
            tpdf_name = sanitize_filename(req.settings.total_pdf_name or "报销单_全部票据打印版.pdf")
            if not tpdf_name.lower().endswith(".pdf"):
                tpdf_name += ".pdf"
            total_pdf_path = os.path.join(output_dir, tpdf_name)
            total_pdf_pages = compose_print_pdf(
                renamed_pdf_paths,
                total_pdf_path,
                layout_mode=req.settings.layout_mode,
                scale_percent=req.settings.scale_percent,
                cut_line=req.settings.cut_line,
                portrait_mode=req.settings.portrait_mode,
                align_top=req.settings.align_top,
            )

        # 4. Compose Deductible Print PDF in 多打一份/多打一份.pdf
        deductible_pdf_path: Optional[str] = None
        deductible_pdf_pages = 0
        if req.settings.generate_deductible_pdf and deductible_pdf_paths:
            ded_dir = os.path.join(output_dir, "多打一份")
            os.makedirs(ded_dir, exist_ok=True)
            deductible_pdf_path = os.path.join(ded_dir, "多打一份.pdf")
            ded_layout = req.settings.layout_mode if req.settings.deductible_2up else "1up"
            deductible_pdf_pages = compose_print_pdf(
                deductible_pdf_paths,
                deductible_pdf_path,
                layout_mode=ded_layout,
                scale_percent=req.settings.scale_percent,
                cut_line=req.settings.cut_line,
                portrait_mode=req.settings.portrait_mode,
                align_top=req.settings.align_top,
            )
            if req.settings.deductible_keep_singles:
                for p in deductible_pdf_paths:
                    shutil.copy2(p, os.path.join(ded_dir, os.path.basename(p)))

        return GenerateResponse(
            output_dir=output_dir,
            renamed_count=len(renamed_pdf_paths) if req.settings.generate_renamed_files else 0,
            deductible_count=len(deductible_pdf_paths),
            excel_path=excel_path,
            excel_pdf_path=excel_pdf_path,
            total_pdf_path=total_pdf_path,
            total_pdf_pages=total_pdf_pages,
            deductible_pdf_path=deductible_pdf_path,
            deductible_pdf_pages=deductible_pdf_pages,
            grand_total=round2(grand_total),
            grand_total_cn=grand_total_cn,
            warnings=warnings,
        )
    finally:
        if temp_stage_dir and os.path.isdir(temp_stage_dir):
            shutil.rmtree(temp_stage_dir, ignore_errors=True)
