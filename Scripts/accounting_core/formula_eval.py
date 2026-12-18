"""Deterministic pure-Python Excel formula evaluator & optional LibreOffice verifier.

Because OpenPyXL writes Excel formulas without calculating them, this module:
1. Parses and evaluates every formula in an `.xlsx` workbook using exact `Decimal`
   arithmetic (supporting +, -, *, /, unary +/-, comparisons, SUM, ROUND, ABS,
   MIN, MAX, IF, SUMIF, COUNTIF, cell references, cell ranges, and cross-sheet refs).
2. Detects syntax errors, circular references, and Excel error tokens (#REF!, #DIV/0!,
   #VALUE!, #NAME?, #N/A).
3. Optionally invokes headless LibreOffice Calc (`soffice --headless --convert-to xlsx`)
   when installed on the host OS and cross-checks cached formula values against the
   deterministic Decimal evaluation.
"""

from __future__ import annotations

import atexit
import os
import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from decimal import Decimal, DivisionByZero, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

EXCEL_ERROR_TOKENS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
MAX_RANGE_CELLS = 100_000
MAX_ROUND_DIGITS = 28

TOKEN_SPEC = [
    ("SHEET_CELL", r"(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"),
    ("RANGE", r"\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+"),
    ("CELL", r"\$?[A-Za-z]{1,3}\$?\d+"),
    ("FUNC", r"[A-Za-z_][A-Za-z0-9_.]*(?=\()"),
    ("NUMBER", r"\d+(?:\.\d+)?"),
    ("STRING", r'"(?:[^"]|"")*"'),
    ("OP", r"<=|>=|<>|[+\-*/=<>]"),
    ("LPAREN", r"\("),
    ("RPAREN", r"\)"),
    ("COMMA", r","),
    ("WS", r"\s+"),
]
TOKEN_RE = re.compile("|".join(f"(?P<{name}>{pattern})" for name, pattern in TOKEN_SPEC))
CELL_COORD_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


@dataclass
class FormulaValidationResult:
    ok: bool = True
    formula_count: int = 0
    evaluated_values: Dict[Tuple[str, str], Any] = field(default_factory=dict)
    errors: List[str] = field(default_factory=list)
    libreoffice_checked: bool = False
    libreoffice_path: Optional[str] = None


def _parse_cell_coord(ref: str) -> Tuple[int, int]:
    m = CELL_COORD_RE.match(ref.strip())
    if not m:
        raise ValueError(f"Invalid cell reference: {ref!r}")
    col_idx = column_index_from_string(m.group(1).upper())
    row_idx = int(m.group(2))
    return col_idx, row_idx


def _expand_range(range_ref: str) -> List[str]:
    start_ref, end_ref = range_ref.split(":", 1)
    c1, r1 = _parse_cell_coord(start_ref)
    c2, r2 = _parse_cell_coord(end_ref)
    if c1 > c2:
        c1, c2 = c2, c1
    if r1 > r2:
        r1, r2 = r2, r1
    cell_count = (r2 - r1 + 1) * (c2 - c1 + 1)
    if cell_count > MAX_RANGE_CELLS:
        raise ValueError(
            f"#REF! range {range_ref!r} expands to {cell_count:,} cells (limit {MAX_RANGE_CELLS:,})"
        )
    coords: List[str] = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            coords.append(f"{get_column_letter(c)}{r}")
    return coords


def _split_sheet_ref(token: str) -> Tuple[str, str]:
    sheet_part, ref_part = token.split("!", 1)
    if sheet_part.startswith("'") and sheet_part.endswith("'"):
        sheet_part = sheet_part[1:-1].replace("''", "'")
    return sheet_part, ref_part.replace("$", "").upper()


def _to_dec(val: Any) -> Decimal:
    if val is None or val == "":
        return Decimal("0")
    if isinstance(val, Decimal):
        if not val.is_finite():
            raise ValueError(f"#NUM! non-finite value {val!r}")
        return val
    if isinstance(val, bool):
        return Decimal("1") if val else Decimal("0")
    if isinstance(val, (int, float)):
        dec = Decimal(str(val))
        if not dec.is_finite():
            raise ValueError(f"#NUM! non-finite value {val!r}")
        return dec
    try:
        dec = Decimal(str(val).strip())
    except InvalidOperation as exc:
        raise ValueError(f"#VALUE! cannot convert {val!r} to number") from exc
    if not dec.is_finite():
        raise ValueError(f"#NUM! non-finite value {val!r}")
    return dec


class WorkbookFormulaEvaluator:
    """Evaluates all native Excel formulas in an OpenPyXL workbook deterministically."""

    def __init__(self, wb: openpyxl.Workbook):
        self.wb = wb
        self.cache: Dict[Tuple[str, str], Any] = {}
        self.visiting: Set[Tuple[str, str]] = set()

    def get_cell_value(self, sheet_name: str, coord: str) -> Any:
        norm_coord = coord.replace("$", "").upper()
        key = (sheet_name, norm_coord)
        if key in self.cache:
            return self.cache[key]
        if sheet_name not in self.wb.sheetnames:
            raise ValueError(f"#REF! missing sheet {sheet_name!r}")
        if key in self.visiting:
            raise ValueError(f"Circular formula reference detected at {sheet_name}!{norm_coord}")

        ws = self.wb[sheet_name]
        cell = ws[norm_coord]
        raw = cell.value
        if cell.data_type == "f" and isinstance(raw, str) and raw.startswith("="):
            self.visiting.add(key)
            try:
                val = self.evaluate_formula(sheet_name, raw[1:])
            finally:
                self.visiting.discard(key)
            self.cache[key] = val
            return val

        if isinstance(raw, (int, float)) and not isinstance(raw, bool):
            val = Decimal(str(raw))
            if not val.is_finite():
                raise ValueError(f"#NUM! non-finite numeric literal {raw!r} at {sheet_name}!{norm_coord}")
        elif isinstance(raw, str) and raw.strip().upper() in EXCEL_ERROR_TOKENS:
            raise ValueError(f"Excel error literal {raw} at {sheet_name}!{norm_coord}")
        else:
            val = raw
        self.cache[key] = val
        return val

    def evaluate_formula(self, sheet_name: str, expr: str) -> Any:
        tokens = self._tokenize(expr)
        parser = _FormulaParser(tokens, sheet_name, self)
        result = parser.parse_comparison()
        if parser.pos != len(tokens):
            raise ValueError(f"Unexpected trailing token {tokens[parser.pos]} in formula '={expr}'")
        return result

    def _tokenize(self, expr: str) -> List[Tuple[str, str]]:
        tokens: List[Tuple[str, str]] = []
        pos = 0
        n = len(expr)
        while pos < n:
            m = TOKEN_RE.match(expr, pos)
            if not m:
                raise ValueError(f"Invalid formula syntax near {expr[pos:pos + 20]!r}")
            kind = m.lastgroup
            val = m.group()
            pos = m.end()
            if kind == "WS":
                continue
            tokens.append((kind, val))
        return tokens

    def evaluate_all(self) -> FormulaValidationResult:
        res = FormulaValidationResult()
        for sheet_name in self.wb.sheetnames:
            ws = self.wb[sheet_name]
            iter_pop = getattr(ws, "iter_populated_cells", None)
            cells_iter = (
                iter_pop()
                if callable(iter_pop)
                else (cell for row in ws.iter_rows() for cell in row)
            )
            for cell in cells_iter:
                if cell.data_type == "f" and isinstance(cell.value, str) and cell.value.startswith("="):
                    res.formula_count += 1
                    coord = cell.coordinate
                    try:
                        val = self.get_cell_value(sheet_name, coord)
                        res.evaluated_values[(sheet_name, coord)] = val
                    except Exception as exc:
                        res.ok = False
                        res.errors.append(f"{sheet_name}!{coord} ({cell.value}): {exc}")
        return res


class _FormulaParser:
    def __init__(
        self,
        tokens: List[Tuple[str, str]],
        sheet_name: str,
        evaluator: WorkbookFormulaEvaluator,
    ):
        self.tokens = tokens
        self.sheet_name = sheet_name
        self.evaluator = evaluator
        self.pos = 0

    def peek(self) -> Optional[Tuple[str, str]]:
        if self.pos < len(self.tokens):
            return self.tokens[self.pos]
        return None

    def consume(self, expected_kind: Optional[str] = None) -> Tuple[str, str]:
        tok = self.peek()
        if tok is None:
            raise ValueError("Unexpected end of formula")
        if expected_kind and tok[0] != expected_kind:
            raise ValueError(f"Expected {expected_kind}, got {tok}")
        self.pos += 1
        return tok

    def parse_comparison(self) -> Any:
        left = self.parse_additive()
        while True:
            tok = self.peek()
            if tok and tok[0] == "OP" and tok[1] in ("=", "<>", "<", ">", "<=", ">="):
                op = self.consume()[1]
                right = self.parse_additive()
                if op == "=":
                    left = left == right
                elif op == "<>":
                    left = left != right
                elif op == "<":
                    left = _to_dec(left) < _to_dec(right)
                elif op == ">":
                    left = _to_dec(left) > _to_dec(right)
                elif op == "<=":
                    left = _to_dec(left) <= _to_dec(right)
                elif op == ">=":
                    left = _to_dec(left) >= _to_dec(right)
            else:
                break
        return left

    def parse_additive(self) -> Any:
        left = self.parse_multiplicative()
        while True:
            tok = self.peek()
            if tok and tok[0] == "OP" and tok[1] in ("+", "-"):
                op = self.consume()[1]
                right = self.parse_multiplicative()
                if op == "+":
                    left = _to_dec(left) + _to_dec(right)
                else:
                    left = _to_dec(left) - _to_dec(right)
            else:
                break
        return left

    def parse_multiplicative(self) -> Any:
        left = self.parse_unary()
        while True:
            tok = self.peek()
            if tok and tok[0] == "OP" and tok[1] in ("*", "/"):
                op = self.consume()[1]
                right = self.parse_unary()
                if op == "*":
                    left = _to_dec(left) * _to_dec(right)
                else:
                    denom = _to_dec(right)
                    if denom == 0:
                        raise DivisionByZero("#DIV/0!")
                    left = _to_dec(left) / denom
            else:
                break
        return left

    def parse_unary(self) -> Any:
        tok = self.peek()
        if tok and tok[0] == "OP" and tok[1] in ("+", "-"):
            op = self.consume()[1]
            val = _to_dec(self.parse_unary())
            return -val if op == "-" else val
        return self.parse_primary()

    def parse_primary(self) -> Any:
        tok = self.peek()
        if tok is None:
            raise ValueError("Unexpected end of expression")
        kind, val = tok

        if kind == "NUMBER":
            self.consume()
            return Decimal(val)
        if kind == "STRING":
            self.consume()
            return val[1:-1].replace('""', '"')
        if kind == "LPAREN":
            self.consume("LPAREN")
            inner = self.parse_comparison()
            self.consume("RPAREN")
            return inner
        if kind == "CELL":
            self.consume()
            return self.evaluator.get_cell_value(self.sheet_name, val)
        if kind == "SHEET_CELL":
            self.consume()
            target_sheet, ref_part = _split_sheet_ref(val)
            if ":" in ref_part:
                return [
                    self.evaluator.get_cell_value(target_sheet, c)
                    for c in _expand_range(ref_part)
                ]
            return self.evaluator.get_cell_value(target_sheet, ref_part)
        if kind == "RANGE":
            self.consume()
            return [
                self.evaluator.get_cell_value(self.sheet_name, c)
                for c in _expand_range(val)
            ]
        if kind == "FUNC":
            return self.parse_function()
        raise ValueError(f"Unexpected token {tok}")

    def parse_function(self) -> Any:
        func_name = self.consume("FUNC")[1].upper()
        self.consume("LPAREN")
        args: List[Any] = []
        if self.peek() and self.peek()[0] != "RPAREN":
            while True:
                args.append(self.parse_comparison())
                if self.peek() and self.peek()[0] == "COMMA":
                    self.consume("COMMA")
                else:
                    break
        self.consume("RPAREN")

        def flatten(items: List[Any]) -> List[Any]:
            out: List[Any] = []
            for item in items:
                if isinstance(item, list):
                    out.extend(item)
                else:
                    out.append(item)
            return out

        def require_arity(min_args: int, max_args: Optional[int] = None) -> None:
            if len(args) < min_args or (max_args is not None and len(args) > max_args):
                bound = f"{min_args}" if max_args == min_args else (f"{min_args}..{max_args}" if max_args is not None else f">={min_args}")
                raise ValueError(
                    f"#VALUE! {func_name}() expects {bound} argument(s), got {len(args)}"
                )

        if func_name == "SUM":
            require_arity(1)
            total = Decimal("0")
            for v in flatten(args):
                if v is not None and v != "":
                    total += _to_dec(v)
            return total
        if func_name == "ABS":
            require_arity(1, 1)
            return abs(_to_dec(args[0]))
        if func_name == "MIN":
            require_arity(1)
            nums = [_to_dec(v) for v in flatten(args) if v is not None and v != ""]
            return min(nums) if nums else Decimal("0")
        if func_name == "MAX":
            require_arity(1)
            nums = [_to_dec(v) for v in flatten(args) if v is not None and v != ""]
            return max(nums) if nums else Decimal("0")
        if func_name == "ROUND":
            require_arity(2, 2)
            val = _to_dec(args[0])
            digits_dec = _to_dec(args[1])
            if digits_dec != digits_dec.to_integral_value() or abs(digits_dec) > MAX_ROUND_DIGITS:
                raise ValueError(
                    f"#NUM! invalid ROUND() digits argument {digits_dec} (must be integer within ±{MAX_ROUND_DIGITS})"
                )
            digits = int(digits_dec)
            try:
                q = Decimal("1").scaleb(-digits)
                return val.quantize(q, rounding=ROUND_HALF_UP)
            except InvalidOperation as exc:
                raise ValueError(f"#NUM! ROUND({val}, {digits}) overflow/invalid operation") from exc
        if func_name == "IF":
            require_arity(2, 3)
            cond = bool(args[0])
            if cond:
                return args[1]
            return args[2] if len(args) > 2 else False
        if func_name == "SUMIF":
            require_arity(2, 3)
            crit_range = args[0] if isinstance(args[0], list) else [args[0]]
            criteria = args[1]
            sum_range = (
                args[2] if len(args) > 2 and isinstance(args[2], list) else crit_range
            )
            total = Decimal("0")
            for c_val, s_val in zip(crit_range, sum_range):
                if str(c_val or "") == str(criteria or ""):
                    if s_val is not None and s_val != "":
                        total += _to_dec(s_val)
            return total
        if func_name == "COUNTIF":
            require_arity(2, 2)
            crit_range = args[0] if isinstance(args[0], list) else [args[0]]
            criteria = args[1]
            return Decimal(sum(1 for v in crit_range if str(v or "") == str(criteria or "")))

        raise ValueError(f"#NAME? unsupported Excel function {func_name!r}")


def find_libreoffice() -> Optional[str]:
    """Locate LibreOffice `soffice` binary if installed (Windows or CachyOS/Linux)."""
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    for win_path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(win_path).exists():
            return win_path
    return None


_LO_PROFILE_DIR: Optional[Path] = None


def _get_isolated_libreoffice_profile() -> Path:
    """Return a PID-isolated temporary LibreOffice profile reused within this process
    (avoids colliding with any open desktop LibreOffice instance while eliminating
    repeated cold profile initialization overhead across multi-workbook validations).
    """
    global _LO_PROFILE_DIR
    if _LO_PROFILE_DIR is None or not _LO_PROFILE_DIR.exists():
        prof = Path(tempfile.mkdtemp(prefix=f"ma_lo_profile_{os.getpid()}_"))
        _LO_PROFILE_DIR = prof

        def _cleanup_prof(p: Path = prof) -> None:
            shutil.rmtree(p, ignore_errors=True)

        atexit.register(_cleanup_prof)
    return _LO_PROFILE_DIR


def validate_workbook_formulas(
    workbook_path: Path,
    use_libreoffice_if_available: bool = True,
    *,
    pre_evaluated: Optional[FormulaValidationResult] = None,
) -> FormulaValidationResult:
    """Validate all formulas in an `.xlsx` file using deterministic Decimal evaluation,
    plus headless LibreOffice recalculation cross-check when `soffice` is available.
    """
    if pre_evaluated is not None:
        result = FormulaValidationResult(
            ok=pre_evaluated.ok,
            formula_count=pre_evaluated.formula_count,
            evaluated_values=dict(pre_evaluated.evaluated_values),
            errors=list(pre_evaluated.errors),
        )
    else:
        from .fast_xlsx import load_fast_canonical_workbook

        wb = load_fast_canonical_workbook(workbook_path, data_only=False)
        try:
            evaluator = WorkbookFormulaEvaluator(wb)
            result = evaluator.evaluate_all()
        finally:
            wb.close()

    soffice = find_libreoffice() if use_libreoffice_if_available else None
    result.libreoffice_path = soffice
    if soffice and result.ok and result.formula_count > 0:
        lo_profile = _get_isolated_libreoffice_profile()
        with tempfile.TemporaryDirectory() as tmpdir:
            cmd = [
                soffice,
                f"-env:UserInstallation={lo_profile.as_uri()}",
                "--headless",
                "--norestore",
                "--nodefault",
                "--convert-to",
                "xlsx",
                "--outdir",
                tmpdir,
                str(workbook_path),
            ]
            try:
                proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
            except (subprocess.TimeoutExpired, OSError) as exc:
                result.ok = False
                result.errors.append(
                    f"LibreOffice recalculation failed to execute for '{workbook_path.name}': "
                    f"{type(exc).__name__}: {exc}"
                )
                return result

            recalc_path = Path(tmpdir) / workbook_path.name
            if proc.returncode != 0 or not recalc_path.exists():
                stderr_excerpt = (proc.stderr or proc.stdout or "").strip()[:300]
                result.ok = False
                result.errors.append(
                    f"LibreOffice recalculation failed for '{workbook_path.name}' "
                    f"(exit code {proc.returncode}, output_exists={recalc_path.exists()})"
                    + (f": {stderr_excerpt}" if stderr_excerpt else ".")
                )
                return result

            result.libreoffice_checked = True
            from .fast_xlsx import load_fast_canonical_workbook

            wb_calc = load_fast_canonical_workbook(recalc_path, data_only=True)
            try:
                for (sheet_name, coord), expected in result.evaluated_values.items():
                    if sheet_name not in wb_calc.sheetnames:
                        result.ok = False
                        result.errors.append(
                            f"LibreOffice recalculated workbook missing sheet {sheet_name!r}."
                        )
                        continue
                    cached = wb_calc[sheet_name][coord].value
                    if isinstance(cached, str) and (
                        cached.strip().upper() in EXCEL_ERROR_TOKENS
                        or cached.strip().upper().startswith("ERR:")
                    ):
                        result.ok = False
                        result.errors.append(
                            f"LibreOffice evaluated {sheet_name}!{coord} to error {cached}"
                        )
                    elif isinstance(expected, Decimal):
                        if cached is None:
                            result.ok = False
                            result.errors.append(
                                f"LibreOffice returned empty/None cached value at "
                                f"{sheet_name}!{coord} (expected Decimal {expected})."
                            )
                            continue
                        try:
                            cached_dec = Decimal(str(cached))
                            if not cached_dec.is_finite():
                                raise InvalidOperation("non-finite")
                        except InvalidOperation:
                            result.ok = False
                            result.errors.append(
                                f"LibreOffice produced non-numeric value {cached!r} at "
                                f"{sheet_name}!{coord} (expected Decimal {expected})"
                            )
                        else:
                            if abs(cached_dec - expected) > Decimal("0.005"):
                                result.ok = False
                                result.errors.append(
                                    f"LibreOffice mismatch at {sheet_name}!{coord}: "
                                    f"LibreOffice={cached_dec}, Python={expected}"
                                )
            finally:
                wb_calc.close()
    return result
