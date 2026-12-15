"""Local PaddleOCR 3.8.0 integration (`PP-OCR` & `PaddleOCR-VL`) and receipt evidence parser.

- `Raw.py` uses lightweight `PP-OCR` (`PP-OCRv5_mobile_det` + `PP-OCRv5_mobile_rec`) loaded
  exclusively from local `Scripts/PaddleOCR Dependencies/Models/PP-OCR/`.
- `Transaction.py` uses advanced `PaddleOCR-VL` (`PP-DocLayoutV4` + `PaddleOCR-VL-1.8`) loaded
  exclusively from local `Scripts/PaddleOCR Dependencies/Models/PaddleOCR-VL/`.
- Never invents missing receipt fields, timestamps, or amounts; uncertain fields stay None.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from .constants import EVIDENCE_TYPES, SUPPORTED_IMAGE_EXTENSIONS, SUPPORTED_PDF_EXTENSIONS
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


@dataclass
class ParsedEvidenceInfo:
    evidence_type: Optional[str] = None
    confidence: str = "low"  # high, medium, low
    merchant: Optional[str] = None
    receipt_number: Optional[str] = None
    bank_reference: Optional[str] = None
    local_date: Optional[date] = None
    local_time: Optional[time] = None
    currency: Optional[str] = None
    total_amount: Optional[Decimal] = None
    subtotal_amount: Optional[Decimal] = None
    tax_amount: Optional[Decimal] = None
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
            "currency": self.currency,
            "total_amount": str(self.total_amount) if self.total_amount is not None else None,
            "subtotal_amount": str(self.subtotal_amount) if self.subtotal_amount is not None else None,
            "tax_amount": str(self.tax_amount) if self.tax_amount is not None else None,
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
    # Also check one level deeper (e.g., official_models/<name>)
    for child in base_dir.iterdir():
        if child.is_dir():
            for name in candidates:
                p = child / name
                if p.exists() and p.is_dir():
                    return p
    return None


def _rasterize_pdf_to_temp_images(pdf_path: Path, temp_dir: Path, max_pages: int = 10) -> List[Path]:
    import pymupdf as fitz

    out_dir = temp_dir / "ocr_pdf_pages"
    out_dir.mkdir(parents=True, exist_ok=True)
    rendered: List[Path] = []
    doc = fitz.open(str(pdf_path))
    try:
        for i in range(min(len(doc), max_pages)):
            pix = doc[i].get_pixmap(dpi=180)
            img_path = out_dir / f"{pdf_path.stem}_p{i + 1}.png"
            pix.save(str(img_path))
            rendered.append(img_path)
    finally:
        doc.close()
    return rendered


class LocalOCREngine:
    """Manages local offline PP-OCR and PaddleOCR-VL inference with lazy initialization."""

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
        # Disable automatic online model source connectivity checks so offline execution never hangs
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
            [
                "PP-DocLayoutV4",
                "PP-DocLayoutV4_infer",
                "PP-DocLayoutV3",
                "PP-DocLayoutV3_infer",
                "PP-DocLayoutV2_infer",
            ],
        )
        vl_rec = _find_model_subdir(
            self.paths.paddleocr_vl_models_dir,
            [
                "PaddleOCR-VL-1.8-0.9B",
                "PaddleOCR-VL-1.8_infer",
                "PaddleOCR-VL-1.8",
                "PaddleOCR-VL-1.6-0.9B",
                "PaddleOCR-VL-0.9B_infer",
            ],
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
            # Handle minor signature differences across PaddleOCR 3.x releases gracefully
            self._vl_pipeline = PaddleOCRVL(
                layout_detection_model_dir=str(models["layout"]),
                vl_rec_model_dir=str(models["vl_rec"]),
                device="cpu",
            )
        return self._vl_pipeline

    def _validate_file(self, file_path: Path) -> Optional[str]:
        if not file_path.exists():
            return f"File does not exist: {file_path}"
        if file_path.stat().st_size == 0:
            return f"File is empty (0 bytes): {file_path}"
        ext = file_path.suffix.lower()
        if ext in SUPPORTED_IMAGE_EXTENSIONS:
            try:
                from PIL import Image

                with Image.open(file_path) as img:
                    img.verify()
            except Exception as exc:
                return f"Corrupted or unreadable image ({file_path.name}): {exc}"
            return None
        if ext in SUPPORTED_PDF_EXTENSIONS:
            try:
                import pymupdf as fitz

                doc = fitz.open(str(file_path))
                pages = len(doc)
                doc.close()
                if pages == 0:
                    return f"PDF contains 0 pages: {file_path.name}"
            except Exception as exc:
                return f"Corrupted or unreadable PDF ({file_path.name}): {exc}"
            return None
        return f"Unsupported file format '{ext}' for {file_path.name}"

    def run_ppocr(self, file_path: Path) -> OCRRawResult:
        """Run lightweight PP-OCR (used by Raw.py)."""
        if self._mock_ppocr is not None:
            err = self._validate_file(file_path)
            if err:
                return OCRRawResult(engine="PP-OCR", source_path=file_path, success=False, error=err)
            return self._mock_ppocr(file_path)

        err = self._validate_file(file_path)
        if err:
            return OCRRawResult(engine="PP-OCR", source_path=file_path, success=False, error=err)

        temp_images: List[Path] = []
        try:
            targets = [file_path]
            if file_path.suffix.lower() == ".pdf":
                temp_images = _rasterize_pdf_to_temp_images(file_path, self.paths.temporary_dir)
                targets = temp_images

            pipeline = self._init_ppocr()
            all_lines: List[str] = []
            blocks: List[Dict[str, Any]] = []

            for target in targets:
                outputs = pipeline.predict(str(target))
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
                        blocks.append({"text": str(txt), "score": score})

            return OCRRawResult(
                engine="PP-OCR",
                source_path=file_path,
                success=True,
                raw_text="\n".join(all_lines),
                lines=all_lines,
                structured_blocks=blocks,
            )
        except Exception as exc:
            return OCRRawResult(
                engine="PP-OCR",
                source_path=file_path,
                success=False,
                error=f"PP-OCR execution error: {exc}",
            )
        finally:
            for tmp in temp_images:
                try:
                    tmp.unlink(missing_ok=True)
                except OSError:
                    pass

    def run_paddleocr_vl(
        self, file_path: Path, allow_ppocr_fallback: bool = True
    ) -> OCRRawResult:
        """Run advanced PaddleOCR-VL-1.8 (used by Transaction.py).

        If PaddleOCR-VL fails on constrained CPU environments and `allow_ppocr_fallback=True`,
        transparently records the VL error and falls back to PP-OCR with `fallback_used=True`
        so the user is always informed honestly.
        """
        if self._mock_vl is not None:
            err = self._validate_file(file_path)
            if err:
                return OCRRawResult(
                    engine="PaddleOCR-VL", source_path=file_path, success=False, error=err
                )
            return self._mock_vl(file_path)

        err = self._validate_file(file_path)
        if err:
            return OCRRawResult(
                engine="PaddleOCR-VL", source_path=file_path, success=False, error=err
            )

        try:
            pipeline = self._init_paddleocr_vl()
            pages = list(pipeline.predict(str(file_path)))
            md_parts: List[str] = []
            lines: List[str] = []
            blocks: List[Dict[str, Any]] = []

            for page in pages:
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
                            blocks.append(blk)

            combined_md = "\n\n".join(md_parts) if md_parts else "\n".join(lines)
            if not lines and combined_md:
                lines = [ln for ln in combined_md.splitlines() if ln.strip()]

            return OCRRawResult(
                engine="PaddleOCR-VL",
                source_path=file_path,
                success=True,
                raw_text="\n".join(lines),
                lines=lines,
                structured_markdown=combined_md,
                structured_blocks=blocks,
            )
        except Exception as exc:
            if allow_ppocr_fallback:
                fb = self.run_ppocr(file_path)
                if fb.success:
                    fb.fallback_used = True
                    fb.error = f"PaddleOCR-VL unavailable/failed ({exc}); used PP-OCR fallback."
                    return fb
            return OCRRawResult(
                engine="PaddleOCR-VL",
                source_path=file_path,
                success=False,
                error=f"PaddleOCR-VL execution error: {exc}",
            )


# --- Deterministic Evidence Classification & Receipt Extraction ---

DATE_PATTERNS = [
    # YYYY-MM-DD or YYYY/MM/DD
    (re.compile(r"\b(20\d{2})[-/](0?[1-9]|1[0-2])[-/](0?[1-9]|[12]\d|3[01])\b"), "YMD"),
    # DD/MM/YYYY or DD-MM-YYYY
    (re.compile(r"\b(0?[1-9]|[12]\d|3[01])[-/](0?[1-9]|1[0-2])[-/](20\d{2})\b"), "DMY"),
    # DD Mon YYYY (e.g. 26 Dec 2026)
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

CURRENCY_RE = re.compile(r"\b(MYR|SAR|PKR|USD|EUR|GBP|AED|SGD|RM)\b", re.IGNORECASE)
TOTAL_RE = re.compile(
    r"(?:grand\s+total|final\s+total|total\s+amount|amount\s+paid|total\s+due|nett?\s+total|total)\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD|EUR|GBP)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
SUBTOTAL_RE = re.compile(
    r"(?:sub\s*-?\s*total|subtotal)\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})",
    re.IGNORECASE,
)
TAX_RE = re.compile(
    r"(?:vat|sst|gst|tax)(?:\s*\d+(?:\.\d+)?%)?\s*[:\-]?\s*(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})",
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
    r"(?:ref(?:erence)?\s*(?:no|#|id)|transaction\s*id|auth(?:orization)?\s*code)\s*[:\-]?\s*([A-Za-z0-9\-]{5,})",
    re.IGNORECASE,
)
ITEM_LINE_RE = re.compile(
    r"^(?:(\d+)\s*[xX]\s+)?([A-Za-z0-9][A-Za-z0-9\s,.\-'/&()]{2,}?)\s+(?:RM|MYR|SAR|PKR|USD)?\s*([0-9,]+\.\d{2})$"
)

MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def parse_evidence_text(ocr_result: OCRRawResult) -> ParsedEvidenceInfo:
    """Deterministically extract preliminary classification and fields from OCR text.

    Never invents missing date/time/amounts; returns None if not explicitly evidenced.
    """
    info = ParsedEvidenceInfo()
    text = ocr_result.raw_text or ""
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
    elif any(k in lower for k in ("transfer successful", "payment successful", "transaction successful", "maybank2u", "mae", "d360", "stc bank", "touch 'n go", "tng ewallet", "wise", "duitnow")):
        if "confirmation" in lower or "order confirmed" in lower:
            info.evidence_type = "PaymentConfirmation"
        else:
            info.evidence_type = "BankScreenshot"
        info.confidence = "high"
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

    # 2. Extract Date (strictly from OCR text — NEVER from file mtime or current clock)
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

    # 3. Extract Time (12-hour AM/PM preferred first, else 24-hour)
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

    # 4. Currency
    cm = CURRENCY_RE.search(text)
    if cm:
        tok = cm.group(1).upper()
        info.currency = "MYR" if tok == "RM" else tok

    # 5. References & Merchant
    rm = RECEIPT_NO_RE.search(text)
    if rm:
        info.receipt_number = rm.group(1).strip()
    bm = BANK_REF_RE.search(text)
    if bm:
        info.bank_reference = bm.group(1).strip()

    # Merchant heuristic: first clean header line without digits-only or generic keywords
    skip_merchant = ("receipt", "tax invoice", "invoice", "date", "time", "sms", "transfer", "payment")
    for ln in lines[:4]:
        low = ln.lower()
        if len(ln) >= 3 and not any(low.startswith(s) for s in skip_merchant) and not re.fullmatch(r"[\d\s:/\-.]+", ln):
            info.merchant = ln
            break

    # 6. Totals, subtotal, tax, discount, service charge
    tm = TOTAL_RE.search(text)
    if tm:
        info.total_amount = quantize_money(tm.group(1))
    sm = SUBTOTAL_RE.search(text)
    if sm:
        info.subtotal_amount = quantize_money(sm.group(1))
    txm = TAX_RE.search(text)
    if txm:
        info.tax_amount = quantize_money(txm.group(1))
    dm = DISCOUNT_RE.search(text)
    if dm:
        info.discount_amount = quantize_money(dm.group(1))
    svm = SERVICE_RE.search(text)
    if svm:
        info.service_charge_amount = quantize_money(svm.group(1))

    # 7. Itemized lines (excluding summary keywords)
    summary_words = ("total", "subtotal", "sub-total", "tax", "sst", "vat", "gst", "change", "cash", "card", "rounding", "discount", "service", "balance")
    for ln in lines:
        low = ln.lower()
        if any(w in low for w in summary_words):
            continue
        im = ITEM_LINE_RE.match(ln)
        if im:
            qty = int(im.group(1) or 1)
            desc = im.group(2).strip()
            price = quantize_money(im.group(3))
            info.items.append({"quantity": qty, "description": desc, "line_price": str(price)})

    if info.local_date is None:
        info.warnings.append("Transaction date could not be reliably extracted from OCR.")
    if info.local_time is None:
        info.warnings.append("Transaction time could not be reliably extracted from OCR.")

    return info
