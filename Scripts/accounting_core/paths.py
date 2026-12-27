"""Relative path resolution and cross-platform OS/venv discovery.

Zero hardcoded absolute paths. If Money and Accounting is relocated outside
Digital Brain / Journal-Data, all essential accounting functionality continues
working transparently.
"""

from __future__ import annotations

import json
import os
import platform
import re
import shutil
import stat
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, List, Optional, Tuple

_FILE_ATTRIBUTE_REPARSE_POINT = 0x0400
_SAFE_ID_TOKEN_RE = re.compile(r"^[A-Za-z0-9_-]+$")


def is_year_dir(path: Path) -> bool:
    """Return True iff `path` is a directory named with exactly 4 ASCII digits (e.g. `2025`, `2027`)."""
    return path.is_dir() and len(path.name) == 4 and path.name.isascii() and path.name.isdigit()


def validate_safe_id_token(label: str, raw: str) -> str:
    """Validate an identifier used inside a filename (strictly `[A-Za-z0-9_-]+`, zero traversal)."""
    token = str(raw or "").strip()
    if not token or not _SAFE_ID_TOKEN_RE.fullmatch(token):
        raise ValueError(
            f"Invalid {label} {raw!r}: must contain only ASCII letters, digits, '-' or '_'."
        )
    return token


def detect_os_family() -> str:
    """Return canonical OS family label ('Windows', 'CachyOS/Linux', or platform name)."""
    sys_name = platform.system()
    if sys_name == "Windows":
        return "Windows"
    if sys_name == "Linux":
        return "CachyOS/Linux"
    return sys_name


def is_symlink_or_junction(path: Path) -> bool:
    """Return True if `path` is a POSIX symlink or Windows NTFS reparse point/junction."""
    try:
        st = os.lstat(path)
    except FileNotFoundError:
        return False
    if stat.S_ISLNK(st.st_mode):
        return True
    return bool(getattr(st, "st_file_attributes", 0) & _FILE_ATTRIBUTE_REPARSE_POINT)


def _fsync_directory(dir_path: Path) -> None:
    """Flush parent directory metadata to durable storage on POSIX filesystems."""
    if os.name == "nt":
        return
    try:
        dir_fd = os.open(str(dir_path), os.O_RDONLY)
        try:
            os.fsync(dir_fd)
        finally:
            os.close(dir_fd)
    except OSError:
        pass


def atomic_replace_file(src_tmp: Path, target_path: Path) -> None:
    """Atomically replace `target_path` with `src_tmp` and fsync the parent directory on POSIX."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    os.replace(str(src_tmp), str(target_path))
    _fsync_directory(target_path.parent)


def atomic_write_text(target_path: Path, content: str) -> None:
    """Atomically write UTF-8 text via sibling temp file + fsync + durable `os.replace()`."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target_path.name}.", suffix=".tmp", dir=str(target_path.parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(content)
            f.flush()
            os.fsync(f.fileno())
        atomic_replace_file(Path(tmp_name), target_path)
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def atomic_copy_file(src: Path, dst: Path) -> None:
    """Atomically copy `src` to `dst` via sibling temp file + fsync + durable `os.replace()`."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".copy_{dst.name}_", suffix=".tmp", dir=str(dst.parent)
    )
    tmp_path = Path(tmp_name)
    try:
        with src.open("rb") as f_in, os.fdopen(fd, "wb") as f_out:
            shutil.copyfileobj(f_in, f_out, length=65536)
            f_out.flush()
            os.fsync(f_out.fileno())
        atomic_replace_file(tmp_path, dst)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


def atomic_write_json(target_path: Path, data: Any, *, ensure_ascii: bool = False) -> None:
    """Atomically serialize and write a pretty-printed UTF-8 JSON file."""
    atomic_write_text(
        target_path, json.dumps(data, indent=2, ensure_ascii=ensure_ascii) + "\n"
    )


def reexec_in_local_venv(script_file: str | Path) -> None:
    """Re-exec `script_file` inside the bundled OS-specific virtual environment if available."""
    if os.environ.get("MONEY_ACCOUNTING_NO_REEXEC") == "1":
        return
    script_path = Path(script_file).resolve()
    deps_dir = script_path.parent / "PaddleOCR Dependencies"
    if platform.system() == "Windows":
        venv_py = deps_dir / "Windows Dependencies" / ".venv" / "Scripts" / "python.exe"
    else:
        venv_py = deps_dir / "CachyOS Dependencies" / ".venv" / "bin" / "python"

    if venv_py.exists():
        try:
            if Path(sys.executable).resolve() != venv_py.resolve():
                env = dict(os.environ)
                env["MONEY_ACCOUNTING_NO_REEXEC"] = "1"
                rc = subprocess.call([str(venv_py), str(script_path), *sys.argv[1:]], env=env)
                sys.exit(rc)
        except Exception:
            pass


def discover_account_workbooks(
    paths: "ProjectPaths",
    accounts: Iterable[Any],
    *,
    ignore_missing_year_dirs: Optional[set[Path]] = None,
) -> Tuple[List[Tuple[Any, int, Path, Path]], List[str]]:
    """Discover all canonical yearly account workbooks AND report every missing account folder,
    missing yearly workbook, or account with zero canonical workbooks instead of silently skipping.
    `ignore_missing_year_dirs` is reserved for crash recovery of an in-flight checkpoint that created
    a new year directory before writing `<YYYY>.xlsx`.
    """
    found: List[Tuple[Any, int, Path, Path]] = []
    errors: List[str] = []
    ignored = {p.resolve() for p in ignore_missing_year_dirs} if ignore_missing_year_dirs else set()
    for acc in accounts:
        try:
            acc_dir = paths.account_folder(acc.relative_folder)
        except ValueError as exc:
            errors.append(
                f"Invalid account folder path '{acc.relative_folder}' for {acc.account_id} ({acc.display_name}): {exc}"
            )
            continue
        if not acc_dir.exists():
            errors.append(
                f"Missing canonical account folder '{acc.relative_folder}' for registered account "
                f"{acc.account_id} ({acc.display_name})."
            )
            continue
        year_dirs = sorted(
            (p for p in acc_dir.iterdir() if is_year_dir(p)),
            key=lambda p: (int(p.name), p.name),
        )
        if not year_dirs:
            errors.append(
                f"Missing canonical yearly directory/workbook for registered account "
                f"{acc.account_id} ({acc.display_name}) under '{acc.relative_folder}'."
            )
            continue
        for y_dir in year_dirs:
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if wb_path.exists():
                found.append((acc, int(y_dir.name), y_dir, wb_path))
            elif y_dir.resolve() in ignored:
                continue
            else:
                wb_rel = paths.to_relative_posix(wb_path)
                errors.append(
                    f"Missing canonical account workbook '{wb_rel}' "
                    f"({acc.account_id} {acc.display_name}, year {y_dir.name})."
                )
    return found, errors


def format_unreadable_wb_error(
    wb_rel: str, acc: Any, year_label: Any, exc: Exception
) -> str:
    """Format canonical unreadable/corrupted workbook error message consistently."""
    return (
        f"Unreadable/corrupted canonical workbook '{wb_rel}' "
        f"({acc.account_id} {acc.display_name}, year {year_label}): "
        f"{type(exc).__name__}: {exc}"
    )


@dataclass(frozen=True)
class ProjectPaths:
    """All resolved paths anchored strictly to a project root directory."""

    root: Path

    @classmethod
    def discover(cls, root_override: Optional[str | Path] = None) -> "ProjectPaths":
        if root_override is not None:
            return cls(root=Path(root_override).resolve())
        env_root = os.environ.get("MONEY_ACCOUNTING_ROOT")
        if env_root:
            return cls(root=Path(env_root).resolve())
        # accounting_core/paths.py -> Scripts -> Project Root
        return cls(root=Path(__file__).resolve().parent.parent.parent)

    @property
    def rules_md(self) -> Path:
        return self.root / "Money and Accounting - Rules.md"

    @property
    def categories_md(self) -> Path:
        return self.root / "Money and Accounting - Categories and Subcategories.md"

    @property
    def account_registry(self) -> Path:
        return self.root / "Account Registry.xlsx"

    @property
    def master_records_dir(self) -> Path:
        return self.root / "Master Records"

    def master_workbook(self, year: int) -> Path:
        return self.master_records_dir / str(year) / f"{year}.xlsx"

    @property
    def accounts_dir(self) -> Path:
        return self.root / "Accounts"

    @property
    def scripts_dir(self) -> Path:
        return self.root / "Scripts"

    @property
    def templates_dir(self) -> Path:
        return self.scripts_dir / "Templates"

    @property
    def template_account_registry(self) -> Path:
        return self.templates_dir / "Account Registry.xlsx"

    @property
    def template_transaction_xlsx(self) -> Path:
        return self.templates_dir / "Transaction.xlsx"

    @property
    def template_transaction_json(self) -> Path:
        return self.templates_dir / "Transaction.json"

    @property
    def template_transaction_proof_html(self) -> Path:
        return self.templates_dir / "Transaction Proof.html"

    @property
    def temporary_dir(self) -> Path:
        return self.scripts_dir / "Z-Temporary"

    @property
    def tests_dir(self) -> Path:
        return self.scripts_dir / "Tests"

    @property
    def ocr_deps_dir(self) -> Path:
        return self.scripts_dir / "PaddleOCR Dependencies"

    @property
    def windows_deps_dir(self) -> Path:
        return self.ocr_deps_dir / "Windows Dependencies"

    @property
    def cachyos_deps_dir(self) -> Path:
        return self.ocr_deps_dir / "CachyOS Dependencies"

    @property
    def models_dir(self) -> Path:
        return self.ocr_deps_dir / "Models"

    @property
    def ppocr_models_dir(self) -> Path:
        return self.models_dir / "PP-OCR"

    @property
    def paddleocr_vl_models_dir(self) -> Path:
        return self.models_dir / "PaddleOCR-VL"

    @property
    def os_venv_python(self) -> Path:
        if platform.system() == "Windows":
            return self.windows_deps_dir / ".venv" / "Scripts" / "python.exe"
        return self.cachyos_deps_dir / ".venv" / "bin" / "python"

    @property
    def journal_travel_timeline(self) -> Path:
        """Optional read-only relative path to Digital Brain Travel timeline."""
        return self.root.parent / "Travel" / "Location-Timeline.json"

    def resolve_relative(self, rel_path: str | Path) -> Path:
        """Resolve a project path strictly inside the authorized project root."""
        raw_str = str(rel_path)
        if "\x00" in raw_str:
            raise ValueError(f"Invalid NUL byte in path: {rel_path!r}")
        root_res = self.root.resolve()
        p = Path(raw_str.replace("\\", "/"))
        resolved = p.resolve() if p.is_absolute() else (root_res / p).resolve()
        if not resolved.is_relative_to(root_res):
            raise ValueError(
                f"Path containment violation: '{rel_path}' resolves outside authorized project root '{root_res}'."
            )
        return resolved

    def to_relative_posix(self, path: Path) -> str:
        """Convert a path inside the project root to a portable POSIX relative path."""
        root_res = self.root.resolve()
        resolved = path.resolve()
        if not resolved.is_relative_to(root_res):
            raise ValueError(
                f"Path containment violation: '{path}' lies outside authorized project root '{root_res}'."
            )
        return resolved.relative_to(root_res).as_posix()

    def relative_hyperlink(self, from_file: Path, target_file: Path) -> str:
        """Return a portable POSIX relative hyperlink from one file to another."""
        return Path(os.path.relpath(target_file.resolve(), from_file.resolve().parent)).as_posix()

    def account_folder(self, relative_folder: str) -> Path:
        return self.resolve_relative(relative_folder)

    def account_year_dir(self, relative_folder: str, year: int) -> Path:
        return self.account_folder(relative_folder) / str(year)

    def account_workbook(self, relative_folder: str, year: int) -> Path:
        return self.account_year_dir(relative_folder, year) / f"{year}.xlsx"

    def account_evidence_dir(self, relative_folder: str, year: int) -> Path:
        return self.account_year_dir(relative_folder, year) / "Transaction Evidence"

    def account_statements_dir(self, relative_folder: str, year: int) -> Path:
        return self.account_year_dir(relative_folder, year) / "Bank Statements"

    def account_raw_dir(self, relative_folder: str) -> Path:
        return self.account_folder(relative_folder) / "Z-Raw"
