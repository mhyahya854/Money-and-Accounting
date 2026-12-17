"""Relative path resolution and cross-platform OS/venv discovery.

Zero hardcoded absolute paths. If Money and Accounting is relocated outside
Digital Brain / Journal-Data, all essential accounting functionality continues
working transparently.
"""

from __future__ import annotations

import json
import os
import platform
import stat
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Iterator, Optional, Tuple

_FILE_ATTRIBUTE_REPARSE_POINT = 0x0400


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


def atomic_write_text(target_path: Path, content: str) -> None:
    """Atomically write UTF-8 text via sibling temp file + fsync + `os.replace()`."""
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


def iter_account_workbooks(
    paths: "ProjectPaths", accounts: Iterable[Any]
) -> Iterator[Tuple[Any, int, Path, Path]]:
    """Yield `(account, year, year_dir, workbook_path)` for every existing account yearly workbook."""
    for acc in accounts:
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        year_dirs = sorted(
            (p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()),
            key=lambda p: (int(p.name), p.name),
        )
        for y_dir in year_dirs:
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if wb_path.exists():
                yield acc, int(y_dir.name), y_dir, wb_path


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
        """Resolve a stored POSIX relative path safely inside the project root."""
        p = Path(str(rel_path).replace("\\", "/"))
        if p.is_absolute():
            return p
        return (self.root / p).resolve()

    def to_relative_posix(self, path: Path) -> str:
        """Convert a path inside the project root to a portable POSIX relative path."""
        return Path(os.path.relpath(path.resolve(), self.root.resolve())).as_posix()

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
