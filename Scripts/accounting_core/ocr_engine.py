"""Local PaddleOCR 3.8.0 integration (`PP-OCR` & `PaddleOCR-VL`) and structured receipt extraction.

Audit Round 1 updates (Sections 3, 4, 5, 10):
- Complete multi-page PDF support: NO silent 10-page truncation! Processes ALL pages by
  default (or explicit caller-chosen page batches) and reports `total_pages`,
  `processed_pages`, `skipped_pages`, and `is_complete`.
- Structured OCR-to-item extraction supporting Markdown tables (PaddleOCR-VL) and
  receipt text lines, expanding quantities into individual item proposals while keeping
  document extraction strictly separate from accounting validation.
- Independent extraction of receipt totals vs bank deductions (`extract_group_proposal`).
- Explicit timezone detection (`MYT`, `AST`, `PKT`, `+08:00`, etc.) so foreign bank
  timestamps are never blindly stamped as verified local transaction timestamps!
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from .constants import SUPPORTED_IMAGE_EXTENSIONS, SUPPORTED_PDF_EXTENSIONS
from .money import ZERO, quantize_money, to_decimal
from .paths import ProjectPaths


@dataclass
class OCRRawResult:
    engine: str  # "PP-OCR" or "PaddleOCR-VL"
    source_path: Path
    success: bool
    raw_text: str = ""
    lines: List[str] = field(default_factory=list)
    structured_markdown: Optional[str] = None
    structured_blocks: List[Dict[str, Any]] = field(default_factory=list)
    error: Optional[str] = None
    fallback_used: bool = False
    # Multi-page PDF completeness tracking (Audit #10)
    total_pages: int = 1
    processed_pages: List[int] = field(default_factory=lambda: [1])
    skipped_pages: List[int] = field(default_factory=list)
    is_complete: bool = True


@dataclass
class ParsedEvidenceInfo:
    evidence_type: Optional[str] = None
    confidence: str = "low"
    merchant: Optional[str] = None
    receipt_number: Optional[str] = None
    bank_reference: Optional[str] = None
    local_date: Optional[date] = None
    local_time: Optional[time] = None
    detected_timezone: Optional[str] = None
    detected_utc_offset: Optional[str] = None
    is_bank_origin_timestamp: bool = False
    timestamp_requires_local_verification: bool = False
    currency: Optional[str] = None
    total_amount: Optional[Decimal] = None
    subtotal_amount: Optional[Decimal] = None
    tax_amount: Optional[Decimal] = None
    tax_rate_percent: Optional[Decimal] = None
    tax_inclusive_hint: bool = False
    discount_amount: Optional[Decimal] = None
    service_charge_amount: Optional[Decimal] = None
    items: List[Dict[str, Any]] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "evidence_type": self.evidence_type,
            "confidence": self.confidence,
            "merchant": self.merchant,
            "receipt_number": self.receipt_number,
            "bank_reference": self.bank_reference,
            "local_date": self.local_date.isoformat() if self.local_date else None,
            "local_time": self.local_time.strftime("%H:%M:%S") if self.local_time else None,
            "detected_timezone": self.detected_timezone,
            "detected_utc_offset": self.detected_utc_offset,
            "is_bank_origin_timestamp": self.is_bank_origin_timestamp,
            "timestamp_requires_local_verification": self.timestamp_requires_local_verification,
            "currency": self.currency,
            "total_amount": str(self.total_amount) if self.total_amount is not None else None,
            "subtotal_amount": str(self.subtotal_amount) if self.subtotal_amount is not None else None,
            "tax_amount": str(self.tax_amount) if self.tax_amount is not None else None,
            "tax_rate_percent": str(self.tax_rate_percent) if self.tax_rate_percent is not None else None,
            "tax_inclusive_hint": self.tax_inclusive_hint,
            "discount_amount": str(self.discount_amount) if self.discount_amount is not None else None,
            "service_charge_amount": (
                str(self.service_charge_amount) if self.service_charge_amount is not None else None
            ),
            "items": self.items,
            "warnings": self.warnings,
        }


def _find_model_subdir(base_dir: Path, candidates: List[str]) -> Optional[Path]:
    if not base_dir.exists():
        return None
    for name in candidates:
        p = base_dir / name
        if p.exists() and p.is_dir():
            return p
    for child in base_dir.iterdir():
        if child.is_dir():
            for name in candidates:
                p = child / name
                if p.exists() and p.is_dir():
                    return p
    return None


def _rasterize_pdf_to_temp_images(
    pdf_path: Path,
    temp_dir: Path,
    start_page: int = 1,
    end_page: Optional[int] = None,
) -> Tuple[List[Tuple[int, Path]], int, List[int]]:
    """Rasterize ALL pages (or caller-chosen explicit page range) without silent truncation.

    Returns `(list_of_(page_num_1based, png_path), total_pages, skipped_page_nums)`.
    """
    import pymupdf as fitz

    out_dir = temp_dir / "ocr_pdf_pages"
    out_dir.mkdir(parents=True, exist_ok=True)
    rendered: List[Tuple[int, Path]] = []
    doc = fitz.open(str(pdf_path))
    try:
        total_pages = len(doc)
        eff_start = max(1, start_page)
        eff_end = total_pages if end_page is None else min(total_pages, end_page)
        selected = set(range(eff_start, eff_end + 1))
        skipped = [p for p in range(1, total_pages + 1) if p not in selected]
        for page_num in range(eff_start, eff_end + 1):
            pix = doc[page_num - 1].get_pixmap(dpi=160)
            img_path = out_dir / f"{pdf_path.stem}_p{page_num:04d}.png"
            pix.save(str(img_path))
            rendered.append((page_num, img_path))
        return rendered, total_pages, skipped
    finally:
        doc.close()


class LocalOCREngine:
    """Manages local offline PP-OCR and PaddleOCR-VL inference with complete multi-page PDF support."""

    def __init__(
        self,
        paths: ProjectPaths,
        mock_ppocr: Optional[Callable[[Path], OCRRawResult]] = None,
        mock_vl: Optional[Callable[[Path], OCRRawResult]] = None,
    ):
        self.paths = paths
        self._mock_ppocr = mock_ppocr
        self._mock_vl = mock_vl
        self._ppocr_pipeline: Any = None
        self._vl_pipeline: Any = None

    def _prepare_offline_env(self) -> None:
        os.environ.setdefault("PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK", "True")
        os.environ.setdefault("DISABLE_MODEL_SOURCE_CHECK", "True")
        os.environ.setdefault("PADDLE_PDX_CACHE_HOME", str(self.paths.models_dir))

    def get_ppocr_model_paths(self) -> Dict[str, Optional[Path]]:
        det = _find_model_subdir(
            self.paths.ppocr_models_dir,
            ["PP-OCRv5_mobile_det_infer", "PP-OCRv5_mobile_det", "PP-OCRv4_mobile_det_infer"],
        )
        rec = _find_model_subdir(
            self.paths.ppocr_models_dir,
            ["PP-OCRv5_mobile_rec_infer", "PP-OCRv5_mobile_rec", "PP-OCRv4_mobile_rec_infer"],
        )
        return {"det": det, "rec": rec}

    def get_vl_model_paths(self) -> Dict[str, Optional[Path]]:
        layout = _find_model_subdir(
            self.paths.paddleocr_vl_models_dir,
            ["PP-DocLayoutV4", "PP-DocLayoutV4_infer", "PP-DocLayoutV3", "PP-DocLayoutV3_infer"],
        )
        vl_rec = _find_model_subdir(
            self.paths.paddleocr_vl_models_dir,
            ["PaddleOCR-VL-1.8-0.9B", "PaddleOCR-VL-1.8_infer", "PaddleOCR-VL-1.8", "PaddleOCR-VL-1.6-0.9B"],
        )
        return {"layout": layout, "vl_rec": vl_rec}

    def _init_ppocr(self) -> Any:
        if self._ppocr_pipeline is not None:
            return self._ppocr_pipeline
        self._prepare_offline_env()
        models = self.get_ppocr_model_paths()
        if not models["det"] or not models["rec"]:
            raise FileNotFoundError(
                f"Local PP-OCR models not found in {self.paths.ppocr_models_dir}. "
                f"Found: det={models['det']}, rec={models['rec']}"
            )
        from paddleocr import PaddleOCR

        det_name = models["det"].name.replace("_infer", "")
        rec_name = models["rec"].name.replace("_infer", "")
        self._ppocr_pipeline = PaddleOCR(
            text_detection_model_name=det_name,
            text_detection_model_dir=str(models["det"]),
            text_recognition_model_name=rec_name,
            text_recognition_model_dir=str(models["rec"]),
            use_doc_orientation_classify=False,
            use_doc_unwarping=False,
            use_textline_orientation=False,
            enable_mkldnn=False,
            device="cpu",
        )
        return self._ppocr_pipeline

    def _init_paddleocr_vl(self) -> Any:
        if self._vl_pipeline is not None:
            return self._vl_pipeline
        self._prepare_offline_env()
        models = self.get_vl_model_paths()
        if not models["layout"] or not models["vl_rec"]:
            raise FileNotFoundError(
                f"Local PaddleOCR-VL models not found in {self.paths.paddleocr_vl_models_dir}. "
                f"Found: layout={models['layout']}, vl_rec={models['vl_rec']}"
            )
        from paddleocr import PaddleOCRVL

        layout_name = models["layout"].name.replace("_infer", "")
        vl_name = models["vl_rec"].name.replace("_infer", "")
        kwargs: Dict[str, Any] = {
            "pipeline_version": "v1.8",
            "layout_detection_model_name": layout_name,
            "layout_detection_model_dir": str(models["layout"]),
            "vl_rec_model_name": vl_name,
            "vl_rec_model_dir": str(models["vl_rec"]),
            "use_doc_orientation_classify": False,
            "use_doc_unwarping": False,
            "enable_mkldnn": False,
            "device": "cpu",
        }
        try:
            self._vl_pipeline = PaddleOCRVL(**kwargs)
        except TypeError:
            self._vl_pipeline = PaddleOCRVL(
                layout_detection_model_dir=str(models["layout"]),
                vl_rec_model_dir=str(models["vl_rec"]),
                device="cpu",
            )
        return self._vl_pipeline

    def _validate_file(self, file_path: Path) -> Tuple[Optional[str], int]:
        if not file_path.exists():
            return f"File does not exist: {file_path}", 0
        if file_path.stat().st_size == 0:
            return f"File is empty (0 bytes): {file_path}", 0
        ext = file_path.suffix.lower()
        if ext in SUPPORTED_IMAGE_EXTENSIONS:
            try:
                from PIL import Image

                with Image.open(file_path) as img:
                    img.verify()
            except Exception as exc:
                return f"Corrupted or unreadable image ({file_path.name}): {exc}", 0
            return None, 1
        if ext in SUPPORTED_PDF_EXTENSIONS:
            try:
                import pymupdf as fitz

                doc = fitz.open(str(file_path))
                pages = len(doc)
                doc.close()
                if pages == 0:
                    return f"PDF contains 0 pages: {file_path.name}", 0
                return None, pages
            except Exception as exc:
                return f"Corrupted or unreadable PDF ({file_path.name}): {exc}", 0
        return f"Unsupported file format '{ext}' for {file_path.name}", 0

    def run_ppocr(
        self,
        file_path: Path,
        start_page: int = 1,
        end_page: Optional[int] = None,
    ) -> OCRRawResult:
        """Run lightweight PP-OCR across ALL pages (or explicit page batch) without silent truncation."""
        err, total_pages = self._validate_file(file_path)
        if err:
            return OCRRawResult(
                engine="PP-OCR",
                source_path=file_path,
                success=False,
                error=err,
                total_pages=total_pages,
                processed_pages=[],
                skipped_pages=[],
                is_complete=False,
            )

        if self._mock_ppocr is not None:
            res = self._mock_ppocr(file_path)
            if total_pages > 1 and res.total_pages == 1:
                eff_start = max(1, start_page)
                eff_end = total_pages if end_page is None else min(total_pages, end_page)
                res.total_pages = total_pages
                res.processed_pages = list(range(eff_start, eff_end + 1))
                res.skipped_pages = [p for p in range(1, total_pages + 1) if p not in res.processed_pages]
                res.is_complete = len(res.skipped_pages) == 0
            return res

        temp_images: List[Tuple[int, Path]] = []
        processed_pages: List[int] = []
        skipped_pages: List[int] = []

        try:
            if file_path.suffix.lower() == ".pdf":
                temp_images, total_pages, skipped_pages = _rasterize_pdf_to_temp_images(
                    file_path, self.paths.temporary_dir, start_page=start_page, end_page=end_page
                )
                targets = temp_images
            else:
                targets = [(1, file_path)]
                total_pages = 1

            pipeline = self._init_ppocr()
            all_lines: List[str] = []
            blocks: List[Dict[str, Any]] = []

            for page_num, target in targets:
                outputs = pipeline.predict(str(target))
                processed_pages.append(page_num)
                for page_res in outputs:
                    rec_texts: List[str] = []
                    rec_scores: List[float] = []
                    if isinstance(page_res, dict):
                        rec_texts = list(page_res.get("rec_texts") or [])
                        rec_scores = list(page_res.get("rec_scores") or [])
                    elif hasattr(page_res, "get"):
                        rec_texts = list(page_res.get("rec_texts") or [])
                        rec_scores = list(page_res.get("rec_scores") or [])
                    elif hasattr(page_res, "json"):
                        res_data = page_res.json.get("res", {})
                        rec_texts = list(res_data.get("rec_texts") or [])
                        rec_scores = list(res_data.get("rec_scores") or [])
                    for idx, txt in enumerate(rec_texts):
                        score = float(rec_scores[idx]) if idx < len(rec_scores) else None
                        all_lines.append(str(txt))
                        blocks.append({"page": page_num, "text": str(txt), "score": score})

            return OCRRawResult(
                engine="PP-OCR",
                source_path=file_path,
                success=True,
                raw_text="\n".join(all_lines),
                lines=all_lines,
                structured_blocks=blocks,
                total_pages=total_pages,
                processed_pages=processed_pages,
                skipped_pages=skipped_pages,
                is_complete=(len(skipped_pages) == 0 and len(processed_pages) == total_pages),
            )
        except Exception as exc:
            return OCRRawResult(
                engine="PP-OCR",
                source_path=file_path,
                success=False,
                error=f"PP-OCR execution error: {exc}",
                total_pages=total_pages,
                processed_pages=processed_pages,
                skipped_pages=skipped_pages,
                is_complete=False,
            )
        finally:
            for _, tmp in temp_images:
                try:
                    tmp.unlink(missing_ok=True)
                except OSError:
                    pass

    def run_paddleocr_vl(
        self,
        file_path: Path,
        allow_ppocr_fallback: bool = True,
        start_page: int = 1,
        end_page: Optional[int] = None,
    ) -> OCRRawResult:
        """Run advanced PaddleOCR-VL-1.8 across ALL pages (or explicit page batch)."""
        err, total_pages = self._validate_file(file_path)
        if err:
            return OCRRawResult(
                engine="PaddleOCR-VL",
                source_path=file_path,
                success=False,
                error=err,
                total_pages=total_pages,
                processed_pages=[],
                skipped_pages=[],
                is_complete=False,
            )

        if self._mock_vl is not None:
            res = self._mock_vl(file_path)
            if total_pages > 1 and res.total_pages == 1:
                eff_start = max(1, start_page)
                eff_end = total_pages if end_page is None else min(total_pages, end_page)
                res.total_pages = total_pages
                res.processed_pages = list(range(eff_start, eff_end + 1))
                res.skipped_pages = [p for p in range(1, total_pages + 1) if p not in res.processed_pages]
                res.is_complete = len(res.skipped_pages) == 0
            return res

        temp_images: List[Tuple[int, Path]] = []
        processed_pages: List[int] = []
        skipped_pages: List[int] = []

        try:
            pipeline = self._init_paddleocr_vl()
            if file_path.suffix.lower() == ".pdf" and (start_page != 1 or end_page is not None):
                temp_images, total_pages, skipped_pages = _rasterize_pdf_to_temp_images(
                    file_path, self.paths.temporary_dir, start_page=start_page, end_page=end_page
                )
                targets = temp_images
            else:
                targets = [(1, file_path)]

            md_parts: List[str] = []
            lines: List[str] = []
            blocks: List[Dict[str, Any]] = []

            for page_seed, target in targets:
                pages = list(pipeline.predict(str(target)))
                for offset, page in enumerate(pages):
                    p_num = page_seed + offset
                    processed_pages.append(p_num)
                    if hasattr(page, "markdown") and isinstance(page.markdown, dict):
                        md_text = page.markdown.get("markdown_texts") or ""
                        if md_text:
                            md_parts.append(str(md_text))
                    if hasattr(page, "json") and isinstance(page.json, dict):
                        res_obj = page.json.get("res", page.json)
                        parsing_list = res_obj.get("parsing_res_list") or []
                        for blk in parsing_list:
                            content = str(blk.get("block_content") or "").strip()
                            if content:
                                lines.extend(content.splitlines())
                                blocks.append(
                                    {
                                        "page": p_num,
                                        "label": blk.get("block_label"),
                                        "content": content,
                                        "bbox": blk.get("block_bbox"),
                                    }
                                )
                    elif isinstance(page, dict):
                        parsing_list = page.get("parsing_res_list") or []
                        for blk in parsing_list:
                            content = str(blk.get("block_content") or "").strip()
                            if content:
                                lines.extend(content.splitlines())
                                blocks.append({"page": p_num, **blk})

            combined_md = "\n\n".join(md_parts) if md_parts else "\n".join(lines)
            if not lines and combined_md:
                lines = [ln for ln in combined_md.splitlines() if ln.strip()]

            all_expected = set(range(1, total_pages + 1))
            skipped_final = sorted(all_expected - set(processed_pages))
            return OCRRawResult(
                engine="PaddleOCR-VL",
                source_path=file_path,
                success=True,
                raw_text="\n".join(lines),
                lines=lines,
                structured_markdown=combined_md,
                structured_blocks=blocks,
                total_pages=total_pages,
                processed_pages=sorted(set(processed_pages)),
                skipped_pages=skipped_final,
                is_complete=(len(skipped_final) == 0 and len(set(processed_pages)) == total_pages),
            )
        except Exception as exc:
            if allow_ppocr_fallback:
                fb = self.run_ppocr(file_path, start_page=start_page, end_page=end_page)
                if fb.success:
                    fb.fallback_used = True
                    fb.error = f"PaddleOCR-VL unavailable/failed ({exc}); used PP-OCR fallback."
                    return fb
            return OCRRawResult(
                engine="PaddleOCR-VL",
                source_path=file_path,
                success=False,
                error=f"PaddleOCR-VL execution error: {exc}",
                total_pages=total_pages,
                processed_pages=processed_pages,
                skipped_pages=skipped_pages,
                is_complete=False,
            )
        finally:
            for _, tmp in temp_images:
                try:
                    tmp.unlink(missing_ok=True)
                except OSError:
                    pass


# --- Deterministic Evidence Classification & Structured Receipt Extraction ---

DATE_PATTERNS = [
    (re.compile(r"\b(20\d{2})[-/](0?[1-9]|1[0-2])[-/](0?[1-9]|[12]\d|3[01])\b"), "YMD"),
    (re.compile(r"\b(0?[1-9]|[12]\d|3[01])[-/](0?[1-9]|1[0-2])[-/](20\d{2})\b"), "DMY"),
    (
        re.compile(
            r"\b(0?[1-9]|[12]\d|3[01])\s+"
            r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[\s,]+(20\d{2})\b",
            re.IGNORECASE,
        ),
        "DMonY",
    ),
]

TIME_12H_RE = re.compile(r"\b(0?[1-9]|1[0-2]):([0-5]\d)(?::([0-5]\d))?\s*(AM|PM)\b", re.IGNORECASE)
TIME_24H_RE = re.compile(r"\b([01]?\d|2[0-3]):([0-5]\d)(?::([0-5]\d))?\b")

TZ_TOKEN_MAP = {
    "MYT": ("Asia/Kuala_Lumpur", "+08:00"),
    "SGT": ("Asia/Singapore", "+08:00"),
    "AST": ("Asia/Riyadh", "+03:00"),
    "KSA": ("Asia/Riyadh", "+03:00"),
    "PKT": ("Asia/Karachi", "+05:00"),
    "UTC": ("UTC", "+00:00"),
    "GMT": ("UTC", "+00:00"),
}
TZ_RE = re.compile(r"\b(MYT|SGT|AST|KSA|PKT|UTC|GMT)\b|(?:UTC|GMT)?([+-](?:0\d|1[0-4]):?[0-5]\d)\b")

CURRENCY_RE = re.compile(r"\b(MYR|SAR|PKR|USD|EUR|GBP|AED|SGD|RM)\b", re.IGNORECASE)
GRAND_TOTAL_RE = re.compile(
    r"\b(?:grand\s+total|final\s+total|total\s+amount|amount\s+paid|total\s+due|nett?\s+total)\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD|EUR|GBP)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
TOTAL_RE = re.compile(
    r"\b(?:amount|total)\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD|EUR|GBP)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
BANK_ACTION_AMOUNT_RE = re.compile(
    r"\b(?:spent|debited|charged|paid|deducted|transferred|withdrawn)\s+(?:of\s+)?(?:RM|MYR|SAR|PKR|USD|EUR|GBP)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
SUBTOTAL_LINE_RE = re.compile(r"\bsub\s*-?\s*total\b", re.IGNORECASE)
SUBTOTAL_RE = re.compile(
    r"(?:sub\s*-?\s*total|subtotal)\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
TAX_RE = re.compile(
    r"(?:vat|sst|gst|tax)(?:\s*(\d+(?:\.\d+)?)%)?\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
DISCOUNT_RE = re.compile(
    r"(?:discount|disc|savings)\s*[:\-]?\s*-?\s*(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
SERVICE_RE = re.compile(
    r"(?:service\s+charge|svc\s+chg)\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
RECEIPT_NO_RE = re.compile(
    r"(?:receipt\s*(?:no|#|number)|inv(?:oice)?\s*(?:no|#))\s*[:\-]?\s*([A-Za-z0-9\-/]+)",
    re.IGNORECASE,
)
BANK_REF_RE = re.compile(
    r"(?:ref(?:erence)?\s*(?:no|#|id)|transaction\s*(?:id|ref)|auth(?:orization)?\s*code)\s*[:\-]?\s*([A-Za-z0-9\-]{5,})",
    re.IGNORECASE,
)
# Matches: "2 x Dutch Lady Milk 1L @ 10.00  20.00" or "2x Milk 20.00" or "Faiza Rice 1kg 50.00"
ITEM_LINE_QTY_UNIT_RE = re.compile(
    r"^(\d+)\s*[xX]\s+([A-Za-z0-9][A-Za-z0-9\s,.\-'/&()]{2,}?)\s+(?:@\s*(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})\s+)?(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})$"
)
ITEM_LINE_SIMPLE_RE = re.compile(
    r"^([A-Za-z0-9][A-Za-z0-9\s,.\-'/&()]{2,}?)\s+(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})$"
)
MD_TABLE_ROW_RE = re.compile(r"^\|(.+)\|$")

MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}

SUMMARY_KEYWORDS = (
    "total", "subtotal", "sub-total", "tax", "sst", "vat", "gst", "change",
    "cash", "card", "rounding", "discount", "service", "balance", "amount",
    "paid", "due", "nett", "net total", "debited",
)


def _extract_items_from_html_tables(text: str) -> List[Dict[str, Any]]:
    """Parse HTML `<table>` rows produced by PaddleOCR-VL on tabular receipts/invoices."""
    items: List[Dict[str, Any]] = []
    if not text or "<tr" not in text.lower():
        return items
    for tr_m in re.finditer(r"<tr[^>]*>(.*?)</tr>", text, re.IGNORECASE | re.DOTALL):
        row_html = tr_m.group(1)
        cells = [
            re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", c)).strip()
            for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row_html, re.IGNORECASE | re.DOTALL)
        ]
        if len(cells) < 2:
            continue
        first_low = cells[0].lower()
        if any(h in first_low for h in ("item", "description", "product", "particulars")) or any(
            k in first_low for k in SUMMARY_KEYWORDS
        ):
            continue
        desc = cells[0]
        if not desc or re.fullmatch(r"[\d.,\s]+", desc):
            continue
        nums: List[Tuple[int, Decimal]] = []
        qty = 1
        for idx, c in enumerate(cells[1:], start=1):
            clean = re.sub(r"^(?:RM|MYR|SAR|PKR|USD)\s*", "", c, flags=re.IGNORECASE).replace(",", "").strip()
            if re.fullmatch(r"\d+", clean) and idx == 1 and len(cells) >= 3:
                qty = max(1, int(clean))
            elif re.fullmatch(r"\d+\.\d{2}", clean):
                nums.append((idx, quantize_money(clean)))
        if nums:
            line_total = nums[-1][1]
            unit_price = nums[-2][1] if len(nums) >= 2 else quantize_money(line_total / Decimal(qty))
            items.append(
                {
                    "quantity": qty,
                    "description": desc,
                    "unit_price": str(unit_price),
                    "line_price": str(line_total),
                }
            )
    return items


def _extract_items_from_markdown_tables(md_text: str) -> List[Dict[str, Any]]:
    """Parse PaddleOCR-VL Markdown item tables cleanly into item dicts."""
    items: List[Dict[str, Any]] = []
    if not md_text:
        return items
    for raw_ln in md_text.splitlines():
        ln = raw_ln.strip()
        m = MD_TABLE_ROW_RE.match(ln)
        if not m:
            continue
        cells = [c.strip() for c in m.group(1).split("|")]
        if len(cells) < 2:
            continue
        # Skip header/separator rows
        if all(set(c) <= {"-", ":", " "} for c in cells if c):
            continue
        first_low = cells[0].lower()
        if any(h in first_low for h in ("item", "description", "product", "particulars")) or any(
            k in first_low for k in SUMMARY_KEYWORDS
        ):
            continue

        desc = cells[0]
        if not desc or re.fullmatch(r"[\d.,\s]+", desc):
            continue

        # Locate trailing numeric monetary columns & optional qty column
        nums: List[Tuple[int, Decimal]] = []
        qty = 1
        for idx, c in enumerate(cells[1:], start=1):
            clean = re.sub(r"^(?:RM|MYR|SAR|PKR|USD)\s*", "", c, flags=re.IGNORECASE).replace(",", "").strip()
            if re.fullmatch(r"\d+", clean) and idx == 1 and len(cells) >= 3:
                qty = max(1, int(clean))
            elif re.fullmatch(r"\d+\.\d{2}", clean):
                nums.append((idx, quantize_money(clean)))
        if nums:
            line_total = nums[-1][1]
            unit_price = nums[-2][1] if len(nums) >= 2 else quantize_money(line_total / Decimal(qty))
            items.append(
                {
                    "quantity": qty,
                    "description": desc,
                    "unit_price": str(unit_price),
                    "line_price": str(line_total),
                }
            )
    return items


def parse_evidence_text(ocr_result: OCRRawResult) -> ParsedEvidenceInfo:
    """Deterministically extract classification, timestamps, totals, and itemized lines from OCR."""
    info = ParsedEvidenceInfo()
    text = ocr_result.raw_text or ""
    md = ocr_result.structured_markdown or ""
    lines = [ln.strip() for ln in (ocr_result.lines or text.splitlines()) if ln.strip()]
    lower = text.lower()

    if not text.strip():
        info.warnings.append("OCR produced no readable text.")
        return info

    # 1. Classify evidence type
    if any(k in lower for k in ("statement of account", "account statement", "opening balance", "closing balance", "statement period")):
        info.evidence_type = "BankStatement"
        info.confidence = "high"
    elif any(k in lower for k in ("sms", "alert:", "rm0.", "your card ending", "debited from your", "spent at", "otp")):
        info.evidence_type = "SMS"
        info.confidence = "high"
        info.is_bank_origin_timestamp = True
    elif any(k in lower for k in ("transfer successful", "payment successful", "transaction successful", "maybank2u", "mae", "d360", "stc bank", "touch 'n go", "tng ewallet", "wise", "duitnow")):
        if "confirmation" in lower or "order confirmed" in lower:
            info.evidence_type = "PaymentConfirmation"
        else:
            info.evidence_type = "BankScreenshot"
        info.confidence = "high"
        info.is_bank_origin_timestamp = True
    elif "tax invoice" in lower or ("invoice" in lower and "receipt" not in lower):
        info.evidence_type = "Invoice"
        info.confidence = "high"
    elif any(k in lower for k in ("receipt", "subtotal", "cashier", "thank you for shopping", "qty", "gst", "sst", "vat")):
        info.evidence_type = "Receipt"
        info.confidence = "high"
    elif "payment confirmation" in lower or "paid successfully" in lower:
        info.evidence_type = "PaymentConfirmation"
        info.confidence = "medium"
    else:
        info.evidence_type = "AdditionalProof"
        info.confidence = "low"
        info.warnings.append("Evidence type uncertain; owner verification required.")

    # 2. Extract Date (strictly from OCR text — NEVER current clock!)
    for pat, mode in DATE_PATTERNS:
        m = pat.search(text)
        if m:
            try:
                if mode == "YMD":
                    info.local_date = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                elif mode == "DMY":
                    info.local_date = date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
                elif mode == "DMonY":
                    mon = MONTH_MAP[m.group(2)[:3].lower()]
                    info.local_date = date(int(m.group(3)), mon, int(m.group(1)))
                break
            except ValueError:
                continue

    # 3. Extract Time
    m12 = TIME_12H_RE.search(text)
    if m12:
        hh = int(m12.group(1))
        mm = int(m12.group(2))
        ss = int(m12.group(3) or 0)
        ampm = m12.group(4).upper()
        if ampm == "PM" and hh != 12:
            hh += 12
        elif ampm == "AM" and hh == 12:
            hh = 0
        info.local_time = time(hh, mm, ss)
    else:
        m24 = TIME_24H_RE.search(text)
        if m24:
            info.local_time = time(int(m24.group(1)), int(m24.group(2)), int(m24.group(3) or 0))

    # 4. Extract explicit timezone / UTC offset if present on document
    tzm = TZ_RE.search(text)
    if tzm:
        if tzm.group(1):
            tok = tzm.group(1).upper()
            info.detected_timezone, info.detected_utc_offset = TZ_TOKEN_MAP[tok]
        elif tzm.group(2):
            off = tzm.group(2)
            if len(off) == 5:
                off = f"{off[:3]}:{off[3:]}"
            info.detected_utc_offset = off

    # 5. Currency
    cm = CURRENCY_RE.search(text)
    if cm:
        tok = cm.group(1).upper()
        info.currency = "MYR" if tok == "RM" else tok

    # 6. References & Merchant
    rm = RECEIPT_NO_RE.search(text)
    if rm:
        info.receipt_number = rm.group(1).strip()
    bm = BANK_REF_RE.search(text)
    if bm:
        info.bank_reference = bm.group(1).strip()

    skip_merchant = (
        "receipt", "tax invoice", "invoice", "date", "time", "sms", "alert",
        "transfer", "payment", "statement", "maybank2u", "d360", "wise", "stc bank",
        "amount", "total", "subtotal", "sub-total", "tax", "sst", "vat", "gst", "ref",
    )
    for ln in lines[:4]:
        low = ln.lower()
        if (
            len(ln) >= 3
            and not any(low.startswith(s) for s in skip_merchant)
            and not re.fullmatch(r"[\d\s:/\-.,]+(?:am|pm)?", low)
            and not any(pat.search(ln) for pat, _ in DATE_PATTERNS)
            and not TIME_12H_RE.search(ln)
            and not TIME_24H_RE.search(ln)
        ):
            info.merchant = ln
            break

    # 7. Totals, subtotal, tax (and tax rate / inclusive hint), discount, service charge
    # Strip subtotal matches first so multi-line OCR ("TOTAL MYR\n20.00") works cleanly without matching "Subtotal"
    sm = SUBTOTAL_RE.search(text)
    if sm:
        info.subtotal_amount = quantize_money(sm.group(1))
    text_for_total = SUBTOTAL_RE.sub(" ", text)
    text_for_total = SUBTOTAL_LINE_RE.sub(" ", text_for_total)
    tm = GRAND_TOTAL_RE.search(text_for_total) or TOTAL_RE.search(text_for_total) or BANK_ACTION_AMOUNT_RE.search(text_for_total)
    if tm:
        info.total_amount = quantize_money(tm.group(1))
    txm = TAX_RE.search(text)
    if txm:
        if txm.group(1):
            info.tax_rate_percent = to_decimal(txm.group(1))
        info.tax_amount = quantize_money(txm.group(2))
    if any(k in lower for k in ("tax incl", "incl. vat", "incl. sst", "inclusive of", "vat included")):
        info.tax_inclusive_hint = True
    dm = DISCOUNT_RE.search(text)
    if dm:
        info.discount_amount = quantize_money(dm.group(1))
    svm = SERVICE_RE.search(text)
    if svm:
        info.service_charge_amount = quantize_money(svm.group(1))

    # 8. Extract structured items (prefer Markdown/HTML tables from PaddleOCR-VL, else text line parser)
    md_items = _extract_items_from_markdown_tables(md) or _extract_items_from_html_tables(md or text)
    if md_items:
        info.items = md_items
    elif info.evidence_type in ("Receipt", "Invoice", "AdditionalProof"):
        for ln in lines:
            low = ln.lower()
            if any(w in low for w in SUMMARY_KEYWORDS):
                continue
            if DATE_PATTERNS[0][0].search(ln) or DATE_PATTERNS[1][0].search(ln):
                continue
            m_qty = ITEM_LINE_QTY_UNIT_RE.match(ln)
            if m_qty:
                qty = max(1, int(m_qty.group(1)))
                desc = m_qty.group(2).strip()
                line_total = quantize_money(m_qty.group(4))
                unit_p = (
                    quantize_money(m_qty.group(3))
                    if m_qty.group(3)
                    else quantize_money(line_total / Decimal(qty))
                )
                info.items.append(
                    {
                        "quantity": qty,
                        "description": desc,
                        "unit_price": str(unit_p),
                        "line_price": str(line_total),
                    }
                )
                continue
            m_cols = re.match(r"^(.+?)\s+(\d{1,3})\s+([0-9,]+\.\d{2})\s+([0-9,]+\.\d{2})$", ln)
            if m_cols:
                desc = m_cols.group(1).strip()
                qty = max(1, int(m_cols.group(2)))
                unit_p = quantize_money(m_cols.group(3))
                line_total = quantize_money(m_cols.group(4))
                if quantize_money(unit_p * Decimal(qty)) == line_total:
                    info.items.append(
                        {
                            "quantity": qty,
                            "description": desc,
                            "unit_price": str(unit_p),
                            "line_price": str(line_total),
                        }
                    )
                    continue
            m_simple = ITEM_LINE_SIMPLE_RE.match(ln)
            if m_simple:
                desc = m_simple.group(1).strip()
                price = quantize_money(m_simple.group(2))
                info.items.append(
                    {
                        "quantity": 1,
                        "description": desc,
                        "unit_price": str(price),
                        "line_price": str(price),
                    }
                )

    if info.local_date is None:
        info.warnings.append("Transaction date could not be reliably extracted from OCR.")
    if info.local_time is None:
        info.warnings.append("Transaction time could not be reliably extracted from OCR.")
    if not ocr_result.is_complete:
        info.warnings.append(
            f"INCOMPLETE DOCUMENT OCR: processed {len(ocr_result.processed_pages)} of "
            f"{ocr_result.total_pages} pages (skipped: {ocr_result.skipped_pages})."
        )
    if ocr_result.fallback_used:
        info.warnings.append(
            f"OCR FALLBACK USED ({ocr_result.engine}): {ocr_result.error or 'PaddleOCR-VL fell back to PP-OCR.'} "
            "Verify every extracted item and total carefully."
        )

    return info


def extract_group_proposal(
    evidence_entries: List[Tuple[str, ParsedEvidenceInfo, OCRRawResult]]
) -> Dict[str, Any]:
    """Combine OCR results across a single transaction's evidence group cleanly (Audit #3 & #4).

    STRICTLY separates:
    - Receipt/Invoice extracted items, subtotal, tax, discounts, and receipt_final_total
    - BankScreenshot/SMS/PaymentConfirmation independently extracted bank_deduction,
      bank_currency, bank_reference, bank_timestamp, and bank_timezone.
    NEVER fabricates missing fields or silently equates receipt total with bank deduction!
    """
    proposal: Dict[str, Any] = {
        "merchant": None,
        "receipt_number": None,
        "bank_reference": None,
        "local_date": None,
        "local_time": None,
        "local_timezone": None,
        "utc_offset": None,
        "bank_timestamp": None,
        "bank_timezone": None,
        "receipt_currency": None,
        "receipt_subtotal": None,
        "receipt_tax_total": None,
        "receipt_tax_rate_percent": None,
        "receipt_tax_inclusive": False,
        "receipt_discount_total": None,
        "receipt_service_charge": None,
        "receipt_final_total": None,
        "bank_currency": None,
        "bank_deduction": None,
        "expanded_items": [],
        "warnings": [],
        "raw_ocr_outputs": [],
        "fallback_used": False,
        "incomplete_evidence": False,
        "fully_recognized": True,
        "recognition_status": "COMPLETE",
        "fallback_files": [],
        "incomplete_files": [],
    }

    receipt_parsed: Optional[ParsedEvidenceInfo] = None
    bank_parsed: Optional[ParsedEvidenceInfo] = None

    for ev_type, parsed, raw in evidence_entries:
        proposal["raw_ocr_outputs"].append(
            {
                "filename": raw.source_path.name,
                "engine": raw.engine,
                "evidence_type": ev_type,
                "success": raw.success,
                "total_pages": raw.total_pages,
                "processed_pages": raw.processed_pages,
                "skipped_pages": raw.skipped_pages,
                "is_complete": raw.is_complete,
                "fallback_used": raw.fallback_used,
                "error": raw.error,
                "raw_text": raw.raw_text,
            }
        )
        for w in parsed.warnings:
            if w not in proposal["warnings"]:
                proposal["warnings"].append(w)
        if not raw.success:
            proposal["incomplete_evidence"] = True
            proposal["fully_recognized"] = False
            msg = f"OCR FAILED for '{raw.source_path.name}': {raw.error or 'unknown error'}"
            if msg not in proposal["warnings"]:
                proposal["warnings"].append(msg)
        if raw.fallback_used:
            proposal["fallback_used"] = True
            proposal["fully_recognized"] = False
            proposal["fallback_files"].append(
                {
                    "filename": raw.source_path.name,
                    "engine_used": raw.engine,
                    "reason": raw.error or "PaddleOCR-VL fell back to PP-OCR",
                }
            )
            fb_msg = (
                f"OCR FALLBACK USED for '{raw.source_path.name}': {raw.error or 'used PP-OCR fallback'}."
            )
            if fb_msg not in proposal["warnings"]:
                proposal["warnings"].append(fb_msg)
        if not raw.is_complete or raw.skipped_pages:
            proposal["incomplete_evidence"] = True
            proposal["fully_recognized"] = False
            proposal["incomplete_files"].append(
                {
                    "filename": raw.source_path.name,
                    "total_pages": raw.total_pages,
                    "processed_pages": list(raw.processed_pages),
                    "skipped_pages": list(raw.skipped_pages),
                }
            )
            inc_msg = (
                f"INCOMPLETE PAGE PROCESSING for '{raw.source_path.name}': processed "
                f"{len(raw.processed_pages)}/{raw.total_pages} pages (skipped: {raw.skipped_pages})."
            )
            if inc_msg not in proposal["warnings"]:
                proposal["warnings"].append(inc_msg)
        if ev_type in ("Receipt", "Invoice") and receipt_parsed is None:
            receipt_parsed = parsed
        elif ev_type in ("BankScreenshot", "SMS", "PaymentConfirmation") and bank_parsed is None:
            bank_parsed = parsed

    if not evidence_entries:
        proposal["fully_recognized"] = False
        proposal["recognition_status"] = "NO_OCR_INPUT"
    elif proposal["incomplete_evidence"] and proposal["fallback_used"]:
        proposal["recognition_status"] = "INCOMPLETE_AND_FALLBACK"
    elif proposal["incomplete_evidence"]:
        proposal["recognition_status"] = "INCOMPLETE_PAGES"
    elif proposal["fallback_used"]:
        proposal["recognition_status"] = "FALLBACK_USED"
    else:
        proposal["recognition_status"] = "COMPLETE"

    if receipt_parsed is not None:
        proposal["merchant"] = receipt_parsed.merchant
        proposal["receipt_number"] = receipt_parsed.receipt_number
        proposal["local_date"] = receipt_parsed.local_date
        proposal["local_time"] = receipt_parsed.local_time
        proposal["local_timezone"] = receipt_parsed.detected_timezone
        proposal["utc_offset"] = receipt_parsed.detected_utc_offset
        proposal["receipt_currency"] = receipt_parsed.currency
        proposal["receipt_subtotal"] = receipt_parsed.subtotal_amount
        proposal["receipt_tax_total"] = receipt_parsed.tax_amount
        proposal["receipt_tax_rate_percent"] = receipt_parsed.tax_rate_percent
        proposal["receipt_tax_inclusive"] = receipt_parsed.tax_inclusive_hint
        proposal["receipt_discount_total"] = receipt_parsed.discount_amount
        proposal["receipt_service_charge"] = receipt_parsed.service_charge_amount
        proposal["receipt_final_total"] = receipt_parsed.total_amount

        # Expand quantities into individual physical item proposals (Section 9 & Audit #3)
        for raw_item in receipt_parsed.items:
            qty = max(1, int(raw_item.get("quantity", 1)))
            unit_p = quantize_money(raw_item.get("unit_price") or raw_item.get("line_price") or ZERO)
            for _ in range(qty):
                proposal["expanded_items"].append(
                    {
                        "description": raw_item["description"],
                        "unit_price": unit_p,
                        "tax_amount": None,  # Unknown until explicitly allocated/confirmed!
                        "tax_rate_percent": receipt_parsed.tax_rate_percent,
                        "tax_mode": (
                            "inclusive"
                            if receipt_parsed.tax_inclusive_hint
                            else ("exclusive" if receipt_parsed.tax_rate_percent else "unknown")
                        ),
                    }
                )

    if bank_parsed is not None:
        proposal["bank_reference"] = bank_parsed.bank_reference or proposal["bank_reference"]
        proposal["bank_currency"] = bank_parsed.currency
        proposal["bank_deduction"] = bank_parsed.total_amount
        if bank_parsed.local_date and bank_parsed.local_time:
            proposal["bank_timestamp"] = (
                f"{bank_parsed.local_date.isoformat()}T{bank_parsed.local_time.strftime('%H:%M:%S')}"
                f"{bank_parsed.detected_utc_offset or ''}"
            )
            proposal["bank_timezone"] = bank_parsed.detected_timezone or bank_parsed.detected_utc_offset
        if proposal["merchant"] is None and bank_parsed.merchant:
            proposal["merchant"] = bank_parsed.merchant

    return proposal
