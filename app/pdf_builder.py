from __future__ import annotations

import os
import re
import shutil
from typing import List, Tuple

import pymupdf
from PIL import Image, ImageOps

from .models import ParsedDoc, PrintSettings

# Standard A4 portrait dimensions in PDF points (210mm x 297mm)
A4_W = 595.28
A4_H = 841.89


def ensure_pdf_copy(doc_item: ParsedDoc, dest_pdf_path: str) -> None:
    """Copy a PDF or convert an image into a crisp single-page PDF at dest_pdf_path."""
    os.makedirs(os.path.dirname(dest_pdf_path), exist_ok=True)
    src = doc_item.source_path

    if doc_item.ext == ".pdf":
        shutil.copy2(src, dest_pdf_path)
        return

    if doc_item.is_image:
        with Image.open(src) as im:
            im = ImageOps.exif_transpose(im).convert("RGB")
            w_px, h_px = im.size
            # Scale page coordinates to reasonable PDF points (fit within A4 width, keep crisp DPI)
            scale = min(A4_W / max(w_px, 1), A4_H / max(h_px, 1))
            page_w = w_px * scale
            page_h = h_px * scale

            import io
            buf = io.BytesIO()
            im.save(buf, format="JPEG", quality=92)
            img_bytes = buf.getvalue()

        pdf = pymupdf.open()
        page = pdf.new_page(width=page_w, height=page_h)
        page.insert_image(pymupdf.Rect(0, 0, page_w, page_h), stream=img_bytes)
        pdf.save(dest_pdf_path, garbage=3, deflate=True)
        pdf.close()
        return

    raise ValueError(f"暂不支持转换为 PDF 的文件格式: {doc_item.ext}")


def _detect_smart_clip(page: pymupdf.Page) -> pymupdf.Rect:
    """For sparse portrait PDFs (like Didi/Gaode itineraries where the bottom half is blank
    except a tiny page-number footer), crop excess bottom whitespace so 2-up printing stays large and crisp."""
    rect = page.rect
    w, h = rect.width, rect.height
    if h <= w * 1.15:
        return rect

    # Check if this is an image-dominated page (e.g. phone screenshot converted to PDF)
    images = page.get_images(full=True)
    blocks = page.get_text("blocks")
    if len(blocks) <= 2 and images:
        return rect

    # Find lowest meaningful content block (ignoring bottom-corner "页码：1/1")
    max_y = 0.0
    for b in blocks:
        if len(b) < 5:
            continue
        x0, y0, x1, y1, txt = b[0], b[1], b[2], b[3], str(b[4]).strip()
        if not txt:
            continue
        if y0 > h * 0.85 and re.fullmatch(r"页码[：:\s]*\d+\s*/\s*\d+", txt):
            continue
        if y1 > max_y:
            max_y = y1

    # Also include vector drawings (table borders) above footer area
    try:
        for d in page.get_drawings():
            r = d.get("rect")
            if r and r.y1 < h * 0.85 and r.y1 > max_y:
                max_y = r.y1
    except Exception:
        pass

    # If meaningful content ends in the upper 62% of the page, trim trailing blank space cleanly!
    if 120.0 < max_y < h * 0.65:
        crop_h = min(h, max_y + 28.0)
        return pymupdf.Rect(0, 0, w, crop_h)
    return rect


def _place_page_in_slot(
    out_page: pymupdf.Page,
    src_doc: pymupdf.Document,
    src_page_idx: int,
    slot_rect: pymupdf.Rect,
    scale_ratio: float,
    portrait_mode: str = "smart_crop",
    compact_slot: bool = False,
) -> None:
    src_page = src_doc[src_page_idx]
    clip = src_page.rect
    rotate = 0

    is_portrait = clip.height > clip.width * 1.15
    if is_portrait:
        if portrait_mode == "smart_crop":
            clip = _detect_smart_clip(src_page)
        elif portrait_mode == "rotate":
            rotate = 90

    src_w = clip.height if rotate in (90, 270) else clip.width
    src_h = clip.width if rotate in (90, 270) else clip.height
    if src_w <= 0 or src_h <= 0:
        return

    if compact_slot:
        # slot_rect height is already pre-scaled to (half_A4_H * scale_ratio);
        # keep a small printer-safe top/bottom padding (~4.2 mm) inside the cut strip
        pad_y = min(12.0, slot_rect.height * 0.04)
        max_w = slot_rect.width * scale_ratio
        max_h = max(20.0, slot_rect.height - 2.0 * pad_y)
    else:
        max_w = slot_rect.width * scale_ratio
        max_h = slot_rect.height * scale_ratio

    fit = min(max_w / src_w, max_h / src_h)
    draw_w = src_w * fit
    draw_h = src_h * fit

    x0 = slot_rect.x0 + (slot_rect.width - draw_w) / 2.0
    y0 = slot_rect.y0 + (slot_rect.height - draw_h) / 2.0
    target_rect = pymupdf.Rect(x0, y0, x0 + draw_w, y0 + draw_h)

    out_page.show_pdf_page(target_rect, src_doc, src_page_idx, clip=clip, rotate=rotate)


def _draw_cut_line(page: pymupdf.Page, y: float) -> None:
    page.draw_line(
        pymupdf.Point(16, y),
        pymupdf.Point(A4_W - 16, y),
        color=(0.68, 0.68, 0.68),
        width=0.65,
        dashes="[4 4] 0",
    )


def compose_print_pdf(
    pdf_paths: List[str],
    out_pdf_path: str,
    layout_mode: str = "2up",
    scale_percent: int = 75,
    cut_line: bool = True,
    portrait_mode: str = "smart_crop",
    align_top: bool = True,
) -> int:
    """Compose a vector-quality merged PDF for printing.

    In 2up + align_top mode: packs 2 scaled slots consecutively from the top of A4 portrait,
    each with height = (A4_H / 2) * scale (e.g. ~111.4mm at 75%), drawing a middle cut line
    and a bottom cut line so both cut slips are immediately ready for binding with no second trim.
    """
    os.makedirs(os.path.dirname(out_pdf_path), exist_ok=True)
    scale_ratio = max(0.40, min(1.00, scale_percent / 100.0))

    opened_docs: List[pymupdf.Document] = []
    page_refs: List[Tuple[pymupdf.Document, int]] = []
    try:
        for p in pdf_paths:
            if not os.path.isfile(p):
                continue
            d = pymupdf.open(p)
            # Bake PDF annotations (e.g. Chinese VAT red tax 'Stamp' seals on 数电票)
            # into page vector content in memory so show_pdf_page preserves every seal!
            if hasattr(d, "bake"):
                try:
                    d.bake(annots=True, widgets=True)
                except Exception:
                    pass
            opened_docs.append(d)
            for idx in range(len(d)):
                page_refs.append((d, idx))

        out_doc = pymupdf.open()
        if not page_refs:
            out_doc.new_page(width=A4_W, height=A4_H)
            out_doc.save(out_pdf_path)
            out_doc.close()
            return 0

        if layout_mode == "1up":
            for src_doc, p_idx in page_refs:
                src_rect = src_doc[p_idx].rect
                is_land = src_rect.width >= src_rect.height
                pw, ph = (A4_H, A4_W) if is_land else (A4_W, A4_H)
                out_p = out_doc.new_page(width=pw, height=ph)
                _place_page_in_slot(
                    out_p, src_doc, p_idx, pymupdf.Rect(0, 0, pw, ph),
                    scale_ratio=scale_ratio, portrait_mode="fit", compact_slot=False
                )
        else:
            if align_top and scale_ratio < 0.99:
                slot_h = (A4_H / 2.0) * scale_ratio
                top_slot = pymupdf.Rect(0, 0, A4_W, slot_h)
                bot_slot = pymupdf.Rect(0, slot_h, A4_W, 2.0 * slot_h)
                compact = True
            else:
                slot_h = A4_H / 2.0
                top_slot = pymupdf.Rect(0, 0, A4_W, slot_h)
                bot_slot = pymupdf.Rect(0, slot_h, A4_W, A4_H)
                compact = False

            for i in range(0, len(page_refs), 2):
                out_p = out_doc.new_page(width=A4_W, height=A4_H)
                doc1, idx1 = page_refs[i]
                _place_page_in_slot(out_p, doc1, idx1, top_slot, scale_ratio, portrait_mode, compact_slot=compact)

                has_second = (i + 1) < len(page_refs)
                if has_second:
                    doc2, idx2 = page_refs[i + 1]
                    _place_page_in_slot(out_p, doc2, idx2, bot_slot, scale_ratio, portrait_mode, compact_slot=compact)

                if cut_line:
                    # Middle cut line separating slip 1 and slip 2 (or trimming slip 1 on odd last page)
                    _draw_cut_line(out_p, slot_h)
                    # Bottom cut line separating slip 2 from the unused bottom whitespace
                    if compact and has_second and (2.0 * slot_h) < (A4_H - 6.0):
                        _draw_cut_line(out_p, 2.0 * slot_h)

        total_pages = len(out_doc)
        out_doc.save(out_pdf_path, garbage=3, deflate=True)
        out_doc.close()
        return total_pages
    finally:
        for d in opened_docs:
            try:
                d.close()
            except Exception:
                pass


def render_2up_preview_png(
    sample_docs: List[ParsedDoc],
    settings: PrintSettings,
    temp_dir: str,
) -> bytes:
    """Render a 1-page A4 PNG preview of the current 2-up print layout settings."""
    os.makedirs(temp_dir, exist_ok=True)
    tmp_pdfs: List[str] = []
    for idx, d in enumerate(sample_docs[:2]):
        p = os.path.join(temp_dir, f"prev_{idx}.pdf")
        ensure_pdf_copy(d, p)
        tmp_pdfs.append(p)

    out_pdf = os.path.join(temp_dir, "preview_sheet.pdf")
    compose_print_pdf(
        tmp_pdfs,
        out_pdf,
        layout_mode=settings.layout_mode,
        scale_percent=settings.scale_percent,
        cut_line=settings.cut_line,
        portrait_mode=settings.portrait_mode,
        align_top=settings.align_top,
    )
    doc = pymupdf.open(out_pdf)
    try:
        pix = doc[0].get_pixmap(dpi=130)
        return pix.tobytes("png")
    finally:
        doc.close()
