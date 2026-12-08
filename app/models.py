from __future__ import annotations

from typing import List, Optional
from pydantic import BaseModel, Field


class ParsedDoc(BaseModel):
    id: str
    source_path: str
    source_name: str
    ext: str
    is_image: bool = False
    doc_type: str = "other"  # rail, flight, ride_invoice, ride_itinerary, hotel_invoice, hotel_folio, dining_invoice, dining_payment, other
    included: bool = True
    date: str = ""  # YYYY-MM-DD (effective date used for naming & sorting)
    mmdd: str = ""  # MMDD
    invoice_date: str = ""  # YYYY-MM-DD (raw issue date)
    time: str = ""  # HH:MM
    amount: float = 0.0
    from_city: str = ""
    to_city: str = ""
    city: str = ""
    tax_type: str = ""  # 专票 / 普票 / 客票 / ""
    deductible: bool = False
    days: int = 1
    stay_range: str = ""  # e.g. "07.06-07.07" (actual check-in to check-out)
    stay_checkout: str = ""  # YYYY-MM-DD actual checkout date if matched from order list
    hotel_stays: List[dict] = Field(default_factory=list)  # parsed stays from hotel_order_ref screenshots
    merchant: str = ""
    invoice_no: str = ""
    buyer_name: str = ""
    buyer_tax_id: str = ""
    passenger_name: str = ""
    file_hash: str = ""
    pair_id: Optional[str] = None
    pair_group_ids: List[str] = Field(default_factory=list)
    pair_status: str = "na"  # paired / missing_partner / na
    is_split_payment: bool = False
    target_name: str = ""
    notes: str = ""
    warnings: List[str] = Field(default_factory=list)
    used_ocr: bool = False
    page_count: int = 1
    raw_snippet: str = ""


class TripRow(BaseModel):
    id: str
    dep_month: Optional[int] = None
    dep_day: Optional[int] = None
    dep_time: str = ""
    dep_place: str = ""
    arr_month: Optional[int] = None
    arr_day: Optional[int] = None
    arr_time: str = ""
    arr_place: str = ""
    transit_type: str = ""
    transit_amount: Optional[float] = None
    taxi_label: str = ""
    taxi_amount: Optional[float] = None
    bus_label: str = ""
    bus_amount: Optional[float] = None
    other_transit_label: str = ""
    other_transit_amount: Optional[float] = None
    hotel_type: str = ""
    hotel_amount: Optional[float] = None
    meal_days: Optional[int] = None
    meal_amount: Optional[float] = None
    other_item: str = ""
    other_amount: Optional[float] = None
    project_name: str = ""
    remark: str = ""
    doc_ids: List[str] = Field(default_factory=list)


class HeaderConfig(BaseModel):
    title: str = "差旅费报销单"
    department: str = ""
    report_date: str = ""
    person_name: str = ""
    reason: str = "差旅报销"
    excel_filename: str = ""
    attachment_count: Optional[int] = None


class PrintSettings(BaseModel):
    output_subfolder: str = "已整理"
    layout_mode: str = "2up"  # 2up / 1up
    scale_percent: int = 75
    align_top: bool = True  # Top-pack both 2-up slips so cut height == half_A4 * scale (no 2nd trim)
    cut_line: bool = True
    portrait_mode: str = "smart_crop"  # smart_crop / rotate / fit
    deductible_2up: bool = True
    deductible_keep_singles: bool = False
    export_excel_pdf: bool = True
    excel_pdf_orientation: str = "portrait"  # portrait / landscape
    generate_renamed_files: bool = True
    generate_excel: bool = True
    generate_total_pdf: bool = True
    generate_deductible_pdf: bool = True
    total_pdf_name: str = "报销单_全部票据打印版.pdf"
    dining_date_mode: str = "payment"  # payment / invoice


class AuditItem(BaseModel):
    level: str  # error / warn / info / pass
    title: str
    detail: str
    suggestion: str = ""
    dates: List[str] = Field(default_factory=list)
    doc_ids: List[str] = Field(default_factory=list)


class AuditCategory(BaseModel):
    key: str
    name: str
    icon: str
    status: str  # error / warn / info / pass
    items: List[AuditItem] = Field(default_factory=list)


class AuditReport(BaseModel):
    score: int
    status: str  # error / warn / pass
    summary_text: str
    counts: dict
    categories: List[AuditCategory] = Field(default_factory=list)


class MissingRequirement(BaseModel):
    doc_id: str
    doc_type: str
    source_name: str
    date: str = ""
    amount: float = 0.0
    merchant: str = ""
    category_label: str
    missing_what: str
    action_hint: str = ""
    candidate_hint: str = ""


class ScanResponse(BaseModel):
    source_dir: str
    docs: List[ParsedDoc]
    trip_rows: List[TripRow]
    header: HeaderConfig
    warnings: List[str]
    summary: dict
    audit: Optional[AuditReport] = None
    missing_requirements: List[MissingRequirement] = Field(default_factory=list)


class DraftSummary(BaseModel):
    draft_id: str
    name: str
    source_dir: str
    saved_at: str
    note: str = ""
    included_count: int = 0
    total_files: int = 0
    grand_total: float = 0.0
    missing_count: int = 0
    missing_briefs: List[str] = Field(default_factory=list)
    source_dir_exists: bool = True


class DraftPayload(BaseModel):
    draft_id: Optional[str] = None
    name: str = ""
    note: str = ""
    source_dir: str
    docs: List[ParsedDoc]
    trip_rows: List[TripRow]
    header: HeaderConfig
    settings: PrintSettings
    home_city: str = ""


class DraftRecord(BaseModel):
    draft_id: str
    name: str
    note: str = ""
    saved_at: str
    source_dir: str
    docs: List[ParsedDoc]
    trip_rows: List[TripRow]
    header: HeaderConfig
    settings: PrintSettings
    home_city: str = ""
    missing_requirements: List[MissingRequirement] = Field(default_factory=list)
    warnings: List[str] = Field(default_factory=list)
    audit: Optional[AuditReport] = None
    new_files_in_source_dir: List[str] = Field(default_factory=list)
    missing_source_files: List[str] = Field(default_factory=list)


class AuditRequest(BaseModel):
    docs: List[ParsedDoc]
    trip_rows: List[TripRow]
    header: HeaderConfig
    home_city: str = ""


class GenerateRequest(BaseModel):
    source_dir: str
    docs: List[ParsedDoc]
    trip_rows: List[TripRow]
    header: HeaderConfig
    settings: PrintSettings


class GenerateResponse(BaseModel):
    output_dir: str
    renamed_count: int
    deductible_count: int
    excel_path: Optional[str] = None
    excel_pdf_path: Optional[str] = None
    total_pdf_path: Optional[str] = None
    total_pdf_pages: int = 0
    deductible_pdf_path: Optional[str] = None
    deductible_pdf_pages: int = 0
    grand_total: float = 0.0
    grand_total_cn: str = ""
    warnings: List[str] = Field(default_factory=list)
