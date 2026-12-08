from __future__ import annotations

import json
import os
import re
import uuid
from datetime import datetime
from typing import List, Tuple

from .auditor import run_ai_audit
from .excel_builder import compute_grand_total
from .grouper import collect_missing_requirements, pair_documents
from .models import (
    DraftPayload,
    DraftRecord,
    DraftSummary,
    MissingRequirement,
    ParsedDoc,
)
from .parser import SUPPORTED_EXTS
from .utils import fmt_amount, round2

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_DRAFTS_DIR = os.path.join(BASE_DIR, "drafts")
_SAFE_ID_RE = re.compile(r"^[A-Za-z0-9_-]{4,80}$")


def _validate_draft_id(draft_id: str) -> str:
    if not draft_id or not _SAFE_ID_RE.match(draft_id):
        raise ValueError("无效的草稿 ID")
    return draft_id


def _draft_path(draft_id: str, drafts_dir: str = DEFAULT_DRAFTS_DIR) -> str:
    safe_id = _validate_draft_id(draft_id)
    return os.path.join(drafts_dir, f"{safe_id}.json")


def list_supported_source_files(source_dir: str) -> List[str]:
    """List top-level supported receipt files in source_dir (read-only)."""
    if not source_dir or not os.path.isdir(source_dir):
        return []
    out: List[str] = []
    for name in sorted(os.listdir(source_dir)):
        full = os.path.join(source_dir, name)
        if not os.path.isfile(full):
            continue
        if name.startswith("~$") or name.startswith("."):
            continue
        ext = os.path.splitext(name)[1].lower()
        if ext in SUPPORTED_EXTS:
            out.append(os.path.abspath(full))
    return out


def compute_missing_on_copy(docs: List[ParsedDoc], dining_date_mode: str = "payment") -> Tuple[List[MissingRequirement], List[str]]:
    """Run pairing on a copy of docs so validation is always fresh without mutating caller's docs."""
    copies = [ParsedDoc(**d.model_dump()) for d in docs]
    copies, pair_warns = pair_documents(copies, dining_date_mode=dining_date_mode)
    return collect_missing_requirements(copies), pair_warns


def _build_missing_briefs(missing: List[MissingRequirement]) -> List[str]:
    briefs: List[str] = []
    for m in missing:
        parts = [m.category_label]
        meta = " ".join(x for x in (m.date[5:] if len(m.date) == 10 else m.date, f"¥{fmt_amount(m.amount)}" if m.amount else "") if x)
        if meta:
            parts.append(f"({meta})")
        briefs.append("".join(parts))
    return briefs


def save_draft(payload: DraftPayload, drafts_dir: str = DEFAULT_DRAFTS_DIR) -> DraftSummary:
    """Persist a reimbursement work-in-progress draft under local drafts/ without modifying source_dir."""
    os.makedirs(drafts_dir, exist_ok=True)

    if payload.draft_id and _SAFE_ID_RE.match(payload.draft_id):
        draft_id = payload.draft_id
    else:
        draft_id = f"draft_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}"

    saved_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    src_abs = os.path.abspath(payload.source_dir) if payload.source_dir else ""
    default_name = os.path.basename(src_abs.rstrip("\\/")) or payload.header.excel_filename or "未命名报销草稿"
    name = (payload.name or "").strip() or default_name

    missing, pair_warns = compute_missing_on_copy(payload.docs, dining_date_mode=payload.settings.dining_date_mode)
    included_cnt = sum(1 for d in payload.docs if d.included)
    grand_total = round2(compute_grand_total(payload.trip_rows))
    briefs = _build_missing_briefs(missing)

    raw_data = {
        "draft_id": draft_id,
        "name": name,
        "note": (payload.note or "").strip(),
        "saved_at": saved_at,
        "source_dir": src_abs,
        "docs": [d.model_dump() for d in payload.docs],
        "trip_rows": [r.model_dump() for r in payload.trip_rows],
        "header": payload.header.model_dump(),
        "settings": payload.settings.model_dump(),
        "home_city": payload.home_city or "",
        "warnings": pair_warns,
        "summary": {
            "included_count": included_cnt,
            "total_files": len(payload.docs),
            "grand_total": grand_total,
            "missing_count": len(missing),
            "missing_briefs": briefs,
        },
    }

    target_path = _draft_path(draft_id, drafts_dir)
    tmp_path = target_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(raw_data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_path, target_path)

    return DraftSummary(
        draft_id=draft_id,
        name=name,
        source_dir=src_abs,
        saved_at=saved_at,
        note=raw_data["note"],
        included_count=included_cnt,
        total_files=len(payload.docs),
        grand_total=grand_total,
        missing_count=len(missing),
        missing_briefs=briefs,
        source_dir_exists=bool(src_abs and os.path.isdir(src_abs)),
    )


def list_drafts(drafts_dir: str = DEFAULT_DRAFTS_DIR) -> List[DraftSummary]:
    """List all locally saved drafts sorted newest first."""
    if not os.path.isdir(drafts_dir):
        return []
    summaries: List[DraftSummary] = []
    for fname in os.listdir(drafts_dir):
        if not fname.endswith(".json"):
            continue
        full = os.path.join(drafts_dir, fname)
        if not os.path.isfile(full):
            continue
        try:
            with open(full, "r", encoding="utf-8") as f:
                data = json.load(f)
            meta = data.get("summary") or {}
            src_dir = data.get("source_dir", "")
            summaries.append(DraftSummary(
                draft_id=data["draft_id"],
                name=data.get("name") or os.path.basename(src_dir.rstrip("\\/")) or data["draft_id"],
                source_dir=src_dir,
                saved_at=data.get("saved_at", ""),
                note=data.get("note", ""),
                included_count=int(meta.get("included_count", len([d for d in data.get("docs", []) if d.get("included", True)]))),
                total_files=int(meta.get("total_files", len(data.get("docs", [])))),
                grand_total=float(meta.get("grand_total", 0.0)),
                missing_count=int(meta.get("missing_count", 0)),
                missing_briefs=list(meta.get("missing_briefs", [])),
                source_dir_exists=bool(src_dir and os.path.isdir(src_dir)),
            ))
        except Exception:
            continue
    summaries.sort(key=lambda x: x.saved_at, reverse=True)
    return summaries


def load_draft(draft_id: str, drafts_dir: str = DEFAULT_DRAFTS_DIR) -> DraftRecord:
    """Load a saved draft, refreshing missing-pair diagnostics and detecting newly added source files."""
    path = _draft_path(draft_id, drafts_dir)
    if not os.path.isfile(path):
        raise FileNotFoundError(f"暂存草稿不存在: {draft_id}")

    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)

    record = DraftRecord(
        draft_id=data["draft_id"],
        name=data.get("name", ""),
        note=data.get("note", ""),
        saved_at=data.get("saved_at", ""),
        source_dir=data.get("source_dir", ""),
        docs=data.get("docs", []),
        trip_rows=data.get("trip_rows", []),
        header=data.get("header", {}),
        settings=data.get("settings", {}),
        home_city=data.get("home_city", ""),
        warnings=data.get("warnings", []),
    )

    missing, pair_warns = compute_missing_on_copy(record.docs, dining_date_mode=record.settings.dining_date_mode)
    record.missing_requirements = missing
    if pair_warns and not record.warnings:
        record.warnings = pair_warns

    known_paths = {os.path.normcase(os.path.abspath(d.source_path)) for d in record.docs if d.source_path}
    record.missing_source_files = [
        d.source_name for d in record.docs
        if d.included and d.source_path and not os.path.isfile(d.source_path)
    ]

    if record.source_dir and os.path.isdir(record.source_dir):
        disk_files = list_supported_source_files(record.source_dir)
        record.new_files_in_source_dir = [
            os.path.basename(p) for p in disk_files
            if os.path.normcase(p) not in known_paths
        ]

    record.audit = run_ai_audit(record.docs, record.trip_rows, record.header, home_city=record.home_city)
    return record


def delete_draft(draft_id: str, drafts_dir: str = DEFAULT_DRAFTS_DIR) -> bool:
    path = _draft_path(draft_id, drafts_dir)
    if os.path.isfile(path):
        os.remove(path)
        return True
    return False
