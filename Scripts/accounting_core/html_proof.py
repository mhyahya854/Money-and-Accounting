"""Self-contained, offline, lossless, immutable HTML Transaction Proof generator & verifier.

Audit Round 1 updates (Sections 8 & 10):
- Complete multi-page PDF support: NEVER silently truncates PDF previews at 20 pages;
  renders ALL pages (or explicitly reports total_pages, previewed_pages, and completeness).
- Atomic file writes via sibling temp + `os.replace`.
- Strict immutability guard refusing overwrite of finalized proofs.
"""

from __future__ import annotations

import base64
import hashlib
import html
import json
import mimetypes
import os
import re
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .models import EvidenceItem, TransactionRecord
from .money import quantize_money
from .numbering import build_transaction_artifact_stem, evidence_sort_key

EXTERNAL_URL_RE = re.compile(r"""(?:src|href)\s*=\s*["']https?://""", re.IGNORECASE)
MANIFEST_SCRIPT_RE = re.compile(
    r'<script[^>]+id="evidence-manifest"[^>]*>(.*?)</script>', re.DOTALL | re.IGNORECASE
)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def guess_mime_type(path: Path) -> str:
    ext = path.suffix.lower()
    explicit = {
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".webp": "image/webp",
        ".bmp": "image/bmp",
        ".tif": "image/tiff",
        ".tiff": "image/tiff",
        ".pdf": "application/pdf",
    }
    if ext in explicit:
        return explicit[ext]
    guessed, _ = mimetypes.guess_type(str(path))
    return guessed or "application/octet-stream"


def _render_pdf_preview_pngs(
    pdf_bytes: bytes, max_pages: Optional[int] = None
) -> Tuple[List[str], int, int]:
    """Render offline lossless PNG previews of ALL PDF pages via PyMuPDF (`pymupdf`).

    Never silently truncates: returns `(previews_b64, total_pages, skipped_pages)`.
    """
    previews: List[str] = []
    try:
        import pymupdf as fitz
    except ImportError:
        return [], 0, 0

    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    except Exception as exc:
        raise ValueError(f"Corrupted or unreadable PDF cannot be packaged into HTML proof: {exc}") from exc

    try:
        total_pages = len(doc)
        if total_pages == 0:
            raise ValueError("PDF evidence contains 0 pages and cannot be packaged into HTML proof.")
        limit = total_pages if max_pages is None else min(total_pages, max_pages)
        for idx in range(limit):
            page = doc[idx]
            pix = page.get_pixmap(dpi=130)
            png_bytes = pix.tobytes("png")
            previews.append(base64.b64encode(png_bytes).decode("ascii"))
        skipped = max(0, total_pages - limit)
        return previews, total_pages, skipped
    finally:
        doc.close()


def _section_heading(evidence_type: str) -> str:
    mapping = {
        "Receipt": "RECEIPT",
        "Invoice": "INVOICE",
        "BankScreenshot": "BANK SCREENSHOT",
        "PaymentConfirmation": "PAYMENT CONFIRMATION",
        "SMS": "SMS PROOF",
        "AdditionalProof": "ADDITIONAL PROOF",
    }
    return mapping.get(evidence_type, evidence_type.upper())


def _atomic_write_html(target_path: Path, content: str) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target_path.name}.", suffix=".tmp", dir=str(target_path.parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(content)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_name, str(target_path))
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def create_html_proof_template(target_path: Path) -> Path:
    template_html = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>TRANSACTION [ID] — PROOF</title>
  <style>
    :root { --bg: #f6f8fa; --card: #ffffff; --ink: #102a43; --muted: #486581; --border: #d9e2ec; --accent: #1f3a5f; }
    * { box-sizing: border-box; }
    body { margin: 0; padding: 24px; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: var(--ink); line-height: 1.5; }
    .container { max-width: 980px; margin: 0 auto; }
    .header-card, .evidence-section { background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 20px 24px; margin-bottom: 20px; }
    h1 { margin: 0 0 12px 0; font-size: 1.5rem; color: var(--accent); border-bottom: 2px solid var(--border); padding-bottom: 10px; }
    h2 { margin: 0 0 12px 0; font-size: 1.1rem; color: var(--accent); letter-spacing: 0.04em; }
    .meta-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; }
    .meta-item { background: #f0f4f8; border-radius: 6px; padding: 10px 12px; }
    .meta-label { font-size: 0.75rem; text-transform: uppercase; color: var(--muted); font-weight: 700; }
    .meta-value { font-size: 1rem; font-weight: 600; margin-top: 2px; }
    footer { text-align: center; font-size: 0.8rem; color: var(--muted); margin-top: 24px; }
  </style>
</head>
<body>
  <div class="container">
    <div class="header-card">
      <h1>TRANSACTION [ID] — PROOF</h1>
      <div class="meta-grid">
        <div class="meta-item"><div class="meta-label">Date</div><div class="meta-value">[DD/MM/YYYY]</div></div>
        <div class="meta-item"><div class="meta-label">Time (Local)</div><div class="meta-value">[h:mm AM/PM]</div></div>
        <div class="meta-item"><div class="meta-label">Country</div><div class="meta-value">[Country]</div></div>
        <div class="meta-item"><div class="meta-label">Account</div><div class="meta-value">[Account]</div></div>
        <div class="meta-item"><div class="meta-label">Transaction Amount</div><div class="meta-value">[0.00 CURRENCY]</div></div>
      </div>
    </div>

    <section class="evidence-section">
      <h2>RECEIPT</h2>
      <p>[Original embedded receipt will appear here losslessly with byte-exact offline extraction.]</p>
    </section>

    <section class="evidence-section">
      <h2>BANK SCREENSHOT</h2>
      <p>[Original embedded bank screenshot or payment confirmation.]</p>
    </section>

    <section class="evidence-section">
      <h2>SMS PROOF</h2>
      <p>[Original embedded SMS proof.]</p>
    </section>

    <section class="evidence-section">
      <h2>ADDITIONAL PROOF</h2>
      <p>[Original embedded additional documents.]</p>
    </section>

    <footer>Self-contained offline immutable transaction evidence — Money and Accounting System.</footer>
  </div>
  <script type="application/json" id="evidence-manifest">{"schema_version":"1.0.0","transaction_id":"[ID]","files":[]}</script>
</body>
</html>
"""
    _atomic_write_html(target_path, template_html)
    return target_path


def html_proof_path(evidence_dir: Path, tx: TransactionRecord) -> Path:
    stem = build_transaction_artifact_stem(tx.transaction_id, tx.local_date, tx.local_time)
    return evidence_dir / f"{stem}_Proof.html"


def build_html_proof(
    tx: TransactionRecord,
    source_evidence_files: List[Tuple[EvidenceItem, Path]],
    target_path: Path,
    allow_staging_overwrite: bool = False,
) -> Tuple[Path, str, List[EvidenceItem]]:
    if target_path.exists() and not allow_staging_overwrite:
        raise FileExistsError(
            f"IMMUTABILITY VIOLATION: Finalized HTML proof already exists and must never be "
            f"overwritten or modified: {target_path}"
        )
    if not source_evidence_files:
        raise ValueError("Cannot generate HTML proof with zero evidence files.")

    ordered = sorted(
        source_evidence_files,
        key=lambda pair: evidence_sort_key(pair[0].evidence_type, pair[0].standardized_filename),
    )

    manifest_files: List[Dict[str, Any]] = []
    updated_items: List[EvidenceItem] = []
    sections_html: List[str] = []

    for seq_idx, (ev_item, src_path) in enumerate(ordered, start=1):
        if not src_path.exists():
            raise FileNotFoundError(f"Evidence source file missing: {src_path}")
        raw_bytes = src_path.read_bytes()
        if not raw_bytes:
            raise ValueError(f"Evidence source file is empty/corrupted: {src_path}")

        file_sha = sha256_bytes(raw_bytes)
        mime = guess_mime_type(src_path)
        b64_data = base64.b64encode(raw_bytes).decode("ascii")

        ev_item.sequence = seq_idx
        ev_item.sha256 = file_sha
        ev_item.size_bytes = len(raw_bytes)
        ev_item.mime_type = mime
        updated_items.append(ev_item)

        pdf_meta: Dict[str, Any] = {}
        heading = html.escape(_section_heading(ev_item.evidence_type))
        std_name = html.escape(ev_item.standardized_filename)
        orig_name = html.escape(ev_item.original_filename)
        data_uri = f"data:{mime};base64,{b64_data}"

        if mime.startswith("image/"):
            viewer_html = (
                f'<img class="evidence-img" src="{data_uri}" '
                f'alt="{heading} — {std_name}">'
            )
        elif mime == "application/pdf":
            previews, total_pages, skipped_pages = _render_pdf_preview_pngs(raw_bytes, max_pages=None)
            pdf_meta = {
                "total_pages": total_pages,
                "rendered_preview_pages": len(previews),
                "skipped_preview_pages": skipped_pages,
                "complete_preview": (total_pages > 0 and skipped_pages == 0),
            }
            preview_blocks = []
            for p_idx, p_b64 in enumerate(previews, start=1):
                preview_blocks.append(
                    f'<div class="pdf-page">'
                    f'<div class="meta-label">Offline Rendered Preview — Page {p_idx} of {total_pages}</div>'
                    f'<img class="evidence-img" src="data:image/png;base64,{p_b64}" '
                    f'alt="PDF Page {p_idx} of {std_name}">'
                    f"</div>"
                )
            preview_section = (
                '<div class="pdf-previews">' + "\n".join(preview_blocks) + "</div>"
                if preview_blocks
                else '<p class="hash">Original PDF embedded losslessly above; click "Extract Original File" to open externally.</p>'
            )
            viewer_html = (
                f'<object class="pdf-frame" data="{data_uri}" type="application/pdf">'
                f'<p>Inline PDF viewer unavailable in this browser. All {total_pages} offline rendered pages '
                f'are shown below, and the byte-exact original PDF can be extracted via the button above.</p>'
                f"</object>\n{preview_section}"
            )
        else:
            viewer_html = (
                f'<p>Binary evidence file embedded losslessly ({len(raw_bytes):,} bytes). '
                f'Use "Extract Original File" to save a byte-for-byte identical copy.</p>'
            )

        manifest_files.append(
            {
                "index": seq_idx - 1,
                "sequence": seq_idx,
                "evidence_type": ev_item.evidence_type,
                "display_label": ev_item.display_label,
                "original_filename": ev_item.original_filename,
                "standardized_filename": ev_item.standardized_filename,
                "mime_type": mime,
                "size_bytes": len(raw_bytes),
                "sha256": file_sha,
                "pdf_metadata": pdf_meta or None,
                "data_base64": b64_data,
            }
        )

        sections_html.append(
            f"""    <section class="evidence-section" data-evidence-index="{seq_idx - 1}">
      <h2>{heading}</h2>
      <div class="toolbar">
        <div>
          <span class="badge">{html.escape(ev_item.display_label)}</span>
          <strong>{std_name}</strong>
          <div class="hash">Original filename: {orig_name} | Size: {len(raw_bytes):,} bytes | SHA-256: {file_sha}</div>
        </div>
        <button type="button" class="btn" onclick="extractEvidence({seq_idx - 1})">Extract Original File</button>
      </div>
      {viewer_html}
    </section>"""
        )

    manifest_obj = {
        "schema_version": tx.schema_version,
        "transaction_id": tx.transaction_id,
        "account_id": tx.account_id,
        "account_display_name": tx.account_display_name,
        "local_date": tx.local_date.isoformat(),
        "local_time": tx.local_time.strftime("%H:%M:%S"),
        "country": tx.country,
        "currency": tx.currency,
        "verified_total": f"{quantize_money(tx.verified_total):.2f}",
        "files": manifest_files,
    }
    manifest_json = json.dumps(manifest_obj, ensure_ascii=False).replace("</", "<\\/")

    date_display = tx.local_date.strftime("%d/%m/%Y")
    time_display = tx.local_time.strftime("%I:%M %p").lstrip("0")
    amount_display = f"{quantize_money(tx.verified_total):,.2f} {tx.currency}"
    tx_id_esc = html.escape(tx.transaction_id)

    doc_html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>TRANSACTION {tx_id_esc} — PROOF</title>
  <style>
    :root {{ --bg: #f6f8fa; --card: #ffffff; --ink: #102a43; --muted: #486581; --border: #d9e2ec; --accent: #1f3a5f; }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; padding: 24px; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: var(--ink); line-height: 1.5; }}
    .container {{ max-width: 980px; margin: 0 auto; }}
    .header-card, .evidence-section {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 20px 24px; margin-bottom: 20px; }}
    h1 {{ margin: 0 0 12px 0; font-size: 1.45rem; color: var(--accent); border-bottom: 2px solid var(--border); padding-bottom: 10px; }}
    h2 {{ margin: 0 0 12px 0; font-size: 1.05rem; color: var(--accent); letter-spacing: 0.05em; }}
    .meta-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px; }}
    .meta-item {{ background: #f0f4f8; border-radius: 6px; padding: 10px 12px; }}
    .meta-label {{ font-size: 0.72rem; text-transform: uppercase; color: var(--muted); font-weight: 700; letter-spacing: 0.04em; }}
    .meta-value {{ font-size: 0.98rem; font-weight: 600; margin-top: 2px; }}
    .toolbar {{ display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between; margin-bottom: 12px; padding: 10px 12px; background: #f8fafc; border: 1px solid var(--border); border-radius: 6px; font-size: 0.85rem; }}
    .btn {{ background: var(--accent); color: #fff; border: none; border-radius: 6px; padding: 8px 14px; font-size: 0.85rem; font-weight: 600; cursor: pointer; }}
    .btn:hover {{ opacity: 0.92; }}
    .evidence-img {{ max-width: 100%; height: auto; display: block; border: 1px solid var(--border); border-radius: 6px; margin-top: 8px; }}
    .pdf-frame {{ width: 100%; height: 640px; border: 1px solid var(--border); border-radius: 6px; margin-top: 8px; }}
    .pdf-page {{ margin-top: 14px; }}
    .hash {{ font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 0.76rem; color: var(--muted); word-break: break-all; margin-top: 4px; }}
    .badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 0.75rem; background: #d9e2ec; color: var(--ink); font-weight: 600; margin-right: 6px; }}
    .actions-bar {{ margin-top: 14px; display: flex; gap: 10px; flex-wrap: wrap; }}
    footer {{ text-align: center; font-size: 0.8rem; color: var(--muted); margin-top: 24px; }}
  </style>
</head>
<body>
  <div class="container">
    <div class="header-card">
      <h1>TRANSACTION {tx_id_esc} — PROOF</h1>
      <div class="meta-grid">
        <div class="meta-item"><div class="meta-label">Date</div><div class="meta-value">{html.escape(date_display)}</div></div>
        <div class="meta-item"><div class="meta-label">Time (Local)</div><div class="meta-value">{html.escape(time_display)}</div></div>
        <div class="meta-item"><div class="meta-label">Country</div><div class="meta-value">{html.escape(tx.country)}</div></div>
        <div class="meta-item"><div class="meta-label">Account</div><div class="meta-value">{html.escape(tx.account_display_name)}</div></div>
        <div class="meta-item"><div class="meta-label">Transaction Amount</div><div class="meta-value">{html.escape(amount_display)}</div></div>
        <div class="meta-item"><div class="meta-label">Embedded Evidence Files</div><div class="meta-value">{len(manifest_files)}</div></div>
      </div>
      <div class="actions-bar">
        <button type="button" class="btn" onclick="extractAllEvidence()">Extract All Original Files</button>
      </div>
    </div>

{chr(10).join(sections_html)}

    <footer>Self-contained offline immutable transaction evidence — Money and Accounting System.</footer>
  </div>

  <script type="application/json" id="evidence-manifest">{manifest_json}</script>
  <script>
    function getManifest() {{
      const el = document.getElementById("evidence-manifest");
      return JSON.parse(el.textContent);
    }}
    function base64ToUint8Array(b64) {{
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) {{
        bytes[i] = bin.charCodeAt(i);
      }}
      return bytes;
    }}
    function extractEvidence(index) {{
      const manifest = getManifest();
      const entry = manifest.files[index];
      if (!entry) return;
      const bytes = base64ToUint8Array(entry.data_base64);
      const blob = new Blob([bytes], {{ type: entry.mime_type || "application/octet-stream" }});
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = entry.standardized_filename || entry.original_filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    }}
    function extractAllEvidence() {{
      const manifest = getManifest();
      for (let i = 0; i < manifest.files.length; i++) {{
        extractEvidence(i);
      }}
    }}
  </script>
</body>
</html>
"""
    _atomic_write_html(target_path, doc_html)
    return target_path, sha256_file(target_path), updated_items


def read_html_proof_manifest(html_path: Path) -> Dict[str, Any]:
    """Read the structured JSON manifest embedded inside a finalized HTML proof (read-only)."""
    content = html_path.read_text(encoding="utf-8")
    m = MANIFEST_SCRIPT_RE.search(content)
    if not m:
        raise ValueError(f"Evidence manifest missing in HTML proof: {html_path}")
    return json.loads(m.group(1))


def extract_embedded_files(html_path: Path) -> List[Dict[str, Any]]:
    manifest = read_html_proof_manifest(html_path)
    extracted: List[Dict[str, Any]] = []
    for entry in manifest.get("files") or []:
        raw_bytes = base64.b64decode(entry["data_base64"], validate=True)
        extracted.append(
            {
                "sequence": entry["sequence"],
                "evidence_type": entry["evidence_type"],
                "display_label": entry["display_label"],
                "original_filename": entry["original_filename"],
                "standardized_filename": entry["standardized_filename"],
                "mime_type": entry["mime_type"],
                "expected_size": entry["size_bytes"],
                "expected_sha256": entry["sha256"],
                "pdf_metadata": entry.get("pdf_metadata"),
                "bytes": raw_bytes,
                "actual_sha256": sha256_bytes(raw_bytes),
            }
        )
    return extracted


def verify_html_proof(
    html_path: Path,
    expected_source_hashes: Optional[Dict[str, str]] = None,
    expected_html_sha256: Optional[str] = None,
    expected_tx_id: Optional[str] = None,
    expected_account_ids: Optional[List[str]] = None,
) -> Dict[str, Any]:
    errors: List[str] = []
    if not html_path.exists():
        return {"ok": False, "errors": [f"HTML proof missing: {html_path}"], "file_count": 0}

    actual_html_sha = sha256_file(html_path)
    if expected_html_sha256 and actual_html_sha != expected_html_sha256:
        errors.append(
            f"Finalized HTML proof was modified! Expected SHA-256 {expected_html_sha256}, "
            f"actual {actual_html_sha}."
        )

    manifest: Optional[Dict[str, Any]] = None
    try:
        content = html_path.read_text(encoding="utf-8")
        if EXTERNAL_URL_RE.search(content):
            errors.append("HTML proof contains external HTTP/HTTPS resource links (violates offline rule).")
        manifest = read_html_proof_manifest(html_path)
        extracted = extract_embedded_files(html_path)
    except Exception as exc:
        return {
            "ok": False,
            "errors": errors + [f"Failed to read or extract embedded files from HTML proof: {exc}"],
            "html_sha256": actual_html_sha,
            "file_count": 0,
        }

    # Verify manifest ownership when expected tx/account IDs are provided (Audit Round 2 Sections 6 & 7)
    if expected_tx_id is not None:
        from .numbering import tx_ids_equivalent

        m_tid = str(manifest.get("transaction_id") or "").strip()
        if not tx_ids_equivalent(m_tid, expected_tx_id):
            errors.append(
                f"HTML proof belongs to Transaction '{m_tid}', NOT expected Transaction '{expected_tx_id}'."
            )
    if expected_account_ids:
        m_acc = str(manifest.get("account_id") or "").strip().upper()
        allowed = {a.strip().upper() for a in expected_account_ids if a}
        if m_acc not in allowed:
            errors.append(
                f"HTML proof belongs to Account '{m_acc}', NOT expected account(s) {sorted(allowed)}."
            )

    if not extracted:
        errors.append("HTML proof contains zero embedded evidence files.")

    verified_hashes: Dict[str, str] = {}
    for item in extracted:
        std_name = item["standardized_filename"]
        if len(item["bytes"]) != item["expected_size"]:
            errors.append(
                f"Extracted byte size mismatch for {std_name}: "
                f"{len(item['bytes'])} != {item['expected_size']}"
            )
        if item["actual_sha256"] != item["expected_sha256"]:
            errors.append(
                f"Extracted SHA-256 mismatch for {std_name}: "
                f"{item['actual_sha256']} != {item['expected_sha256']}"
            )
        verified_hashes[std_name] = item["actual_sha256"]

    if expected_source_hashes:
        if len(expected_source_hashes) != len(extracted):
            errors.append(
                f"Evidence count mismatch: expected {len(expected_source_hashes)}, embedded {len(extracted)}"
            )
        for name, exp_sha in expected_source_hashes.items():
            if name not in verified_hashes:
                errors.append(f"Expected evidence file '{name}' missing from HTML proof.")
            elif verified_hashes[name] != exp_sha:
                errors.append(
                    f"Source-to-HTML SHA-256 mismatch for '{name}': "
                    f"original={exp_sha}, embedded={verified_hashes[name]}"
                )

    return {
        "ok": len(errors) == 0,
        "errors": errors,
        "html_sha256": actual_html_sha,
        "file_count": len(extracted),
        "verified_files": verified_hashes,
        "manifest_transaction_id": manifest.get("transaction_id") if manifest else None,
        "manifest_account_id": manifest.get("account_id") if manifest else None,
    }
