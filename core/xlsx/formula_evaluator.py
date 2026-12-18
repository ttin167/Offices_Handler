# -*- coding: utf-8 -*-
"""
core.xlsx.formula_evaluator — High-Performance AST Offline Formula Engine (v6.0).

Decomposed into clean submodules with 100% backward-compatible exports:
- `core.xlsx.formula_lexer`: Tokenizer (A1, 3D sheet spans, Table[Col]), criteria & AST transformer
- `core.xlsx.formula_functions`: 60+ pure-Python Excel functions (`ExcelFunctions`)
- `core.xlsx.formula_xml_cache`: OpenXML `<v>` cached value archive injector

v6.0 Upgrades in `ASTFormulaEvaluator`:
1. Workbook & Sheet-Scoped **Named Ranges** (`wb.defined_names` + `define_name(...)`).
2. **Structured Table References** (`ws.tables` + `register_table(...)`: `Table[Col]`,
   `Table[@Col]`, `Table[[#Headers],[Col]]`, `Table[[#Totals],[Col]]`, `Table[[#All],[Col]]`).
3. **3D Sheet Ranges** (`Sheet1:Sheet3!A1`, `Sheet1:Sheet3!A1:B5`, `'Jan 26:Mar 26'!B2:B10`).
4. **Incremental Dependency Graph** (`_dependents` / `_precedents` with targeted downstream
   dirty propagation on `set_cell_value`).
"""

from __future__ import annotations

import ast
import functools
import os
import re
from collections import deque
from typing import Any, Callable, Dict, List, Optional, Set, Tuple, Union

try:
    import openpyxl
    from openpyxl.utils import coordinate_to_tuple, get_column_letter
    from openpyxl.worksheet.worksheet import Worksheet
except ImportError:
    openpyxl = None  # type: ignore
    coordinate_to_tuple = None  # type: ignore
    get_column_letter = None  # type: ignore

from .formula_functions import ExcelFunctions, _excel_truthy
from .formula_lexer import (
     SafeFormulaASTTransformer,
    _BoundVarSubstitutor,
    _EXCEL_EPOCH,
    _TOKEN_REGEX,
    _TOKEN_SPEC,
    _add_months,
    _broadcast_op,
    _cmp_scalar,
    _col_to_index,
    _compare_lookup_order,
    _concat_scalar_str,
    _flatten_values,
    _index_to_col,
    _is_error_val,
    _match_wildcard,
    _parse_weekend_set,
    _safe_add,
    _safe_add_scalar,
    _safe_cmp,
    _safe_concat,
    _safe_div,
    _safe_div_scalar,
    _safe_mult,
    _safe_mult_scalar,
    _safe_neg,
    _safe_pos,
    _safe_pow,
    _safe_pow_scalar,
    _safe_sub,
    _safe_sub_scalar,
    _scalar_value,
    _to_2d,
    _to_date,
    _to_num,
    _to_strict_num,
    matches_excel_criteria,
    tokenize_excel_formula,
)
from .formula_xml_cache import inject_xml_values, patch_workbook_xml_cached_values

__all__ = [
    "_EXCEL_EPOCH",
    "_TOKEN_SPEC",
    "_TOKEN_REGEX",
    "tokenize_excel_formula",
    "_match_wildcard",
    "matches_excel_criteria",
    "_flatten_values",
    "_to_num",
    "_to_strict_num",
    "_to_date",
    "_to_2d",
    "_scalar_value",
    "_is_error_val",
    "_compare_lookup_order",
    "_parse_weekend_set",
    "_add_months",
    "ExcelFunctions",
    "_broadcast_op",
    "_safe_add_scalar",
    "_safe_sub_scalar",
    "_safe_mult_scalar",
    "_safe_div_scalar",
    "_safe_add",
    "_safe_sub",
    "_safe_mult",
    "_safe_div",
    "_safe_pow",
    "_safe_pow_scalar",
    "_concat_scalar_str",
    "_safe_concat",
    "_safe_neg",
    "_safe_pos",
    "_cmp_scalar",
    "_safe_cmp",
    "_col_to_index",
    "_index_to_col",
    "_BoundVarSubstitutor",
    "SafeFormulaASTTransformer",
    "inject_xml_values",
    "patch_workbook_xml_cached_values",
    "ASTFormulaEvaluator",
    "populate_cached_values",
    "safe_populate_cached_values",
]


_MAX_RANGE_CELLS = 250_000


def _normalize_coord(coord: str) -> str:
    return coord.replace("$", "").strip().upper()


def _parse_a1_bounds(
    range_ref: str,
    *,
    max_row_bound: int = 1,
    max_col_bound: int = 1,
) -> Optional[Tuple[int, int, int, int]]:
    """
    Parse `'A1:D10'`, `'A1'`, full-column `'A:D'`, or full-row `'1:10'`
    into `(min_col, min_row, max_col, max_row)`.
    """
    clean = range_ref.replace("$", "").strip()
    if ":" in clean:
        start_c, end_c = [p.strip() for p in clean.split(":", 1)]
        m1 = re.match(r"^([A-Za-z]+)(\d+)$", start_c)
        m2 = re.match(r"^([A-Za-z]+)(\d+)$", end_c)
        if m1 and m2:
            c1, r1 = _col_to_index(m1.group(1)), int(m1.group(2))
            c2, r2 = _col_to_index(m2.group(1)), int(m2.group(2))
        else:
            mc1 = re.match(r"^([A-Za-z]{1,3})$", start_c)
            mc2 = re.match(r"^([A-Za-z]{1,3})$", end_c)
            if mc1 and mc2:
                c1, c2 = _col_to_index(mc1.group(1)), _col_to_index(mc2.group(1))
                r1, r2 = 1, max(1, int(max_row_bound))
            else:
                mr1 = re.match(r"^(\d+)$", start_c)
                mr2 = re.match(r"^(\d+)$", end_c)
                if not (mr1 and mr2):
                    return None
                r1, r2 = int(mr1.group(1)), int(mr2.group(1))
                c1, c2 = 1, max(1, int(max_col_bound))
    else:
        m = re.match(r"^([A-Za-z]+)(\d+)$", clean)
        if not m:
            return None
        c1 = c2 = _col_to_index(m.group(1))
        r1 = r2 = int(m.group(2))

    min_c, max_c = min(c1, c2), max(c1, c2)
    min_r, max_r = min(r1, r2), max(r1, r2)
    if min_c < 1 or max_c > 16384 or min_r < 1 or max_r > 1048576:
        return None
    return min_c, min_r, max_c, max_r


@functools.lru_cache(maxsize=8192)
def _compile_excel_formula_code(clean_f: str, current_sheet: str) -> Any:
    """Tokenize, AST-transform, and compile a single Excel formula string into a cached Python code object."""
    tokens = tokenize_excel_formula(clean_f)
    if not tokens:
        return None

    py_parts: List[str] = []
    for kind, val in tokens:
        if kind == "FUNC":
            fn = val.upper().replace("_XLFN.", "").replace("_XLWS.", "").replace(".", "_DOT_")
            py_parts.append(f"_XL_FUNC_{fn}")
        elif kind == "LPAREN":
            py_parts.append("(")
        elif kind == "RPAREN":
            py_parts.append(")")
        elif kind in ("COMMA", "SEMICOLON"):
            py_parts.append(", ")
        elif kind == "RANGE":
            if "!" in val:
                sh, rng = val.split("!", 1)
            else:
                sh, rng = current_sheet, val
            rng = rng.replace("$", "")
            py_parts.append(f"_XL_RANGE({sh!r}, {rng!r})")
        elif kind == "CELL":
            if "!" in val:
                sh, cell = val.split("!", 1)
            else:
                sh, cell = current_sheet, val
            cell = cell.replace("$", "")
            py_parts.append(f"_XL_CELL({sh!r}, {cell!r})")
        elif kind == "STRUCT_REF":
            py_parts.append(f"_XL_TABLE_REF({val!r})")
        elif kind == "STRING":
            inner = val[1:-1].replace('""', '"')
            py_parts.append(repr(inner))
        elif kind == "ERROR":
            py_parts.append(repr(val))
        elif kind == "NUMBER":
            py_parts.append(val)
        elif kind == "IDENT":
            if val.upper() == "TRUE":
                py_parts.append("True")
            elif val.upper() == "FALSE":
                py_parts.append("False")
            else:
                py_parts.append(f"_XL_VAR({val!r})")
        elif kind == "OP_COMP":
            if val == "=":
                py_parts.append(" == ")
            elif val == "<>":
                py_parts.append(" != ")
            else:
                py_parts.append(f" {val} ")
        elif kind == "OP_REL":
            py_parts.append(f" {val} ")
        elif kind == "OP_ARITH":
            if val == "^":
                py_parts.append(" ** ")
            elif val == "&":
                py_parts.append(" & ")
            elif val == "%":
                py_parts.append(" * 0.01")
            else:
                py_parts.append(f" {val} ")

    py_expr = "".join(py_parts).strip()
    tree = ast.parse(py_expr, mode="eval")
    tree = SafeFormulaASTTransformer().visit(tree)
    ast.fix_missing_locations(tree)
    return compile(tree, "<excel_formula>", "eval")


class ASTFormulaEvaluator:
    """
    Evaluates Excel formulas using Python AST and standard library data structures.
    Supports Named Ranges, Structured Tables, 3D Sheet Ranges, incremental dirty-graph
    recalculation, and OpenXML `<v>` cached value injection.
    """

    def __init__(self, workbook: Optional[Union[openpyxl.Workbook, str, os.PathLike]] = None) -> None:
        self.workbook: Optional[openpyxl.Workbook] = None
        self._sheet_order: List[str] = []
        self._sheet_max_bounds: Dict[str, Tuple[int, int]] = {}
        self._cell_cache: Dict[str, Dict[str, Any]] = {}
        self._raw_formulas: Dict[Tuple[str, str], str] = {}
        self._dependents: Dict[Tuple[str, str], Set[Tuple[str, str]]] = {}
        self._precedents: Dict[Tuple[str, str], Set[Tuple[str, str]]] = {}
        self._eval_stack: List[Tuple[str, str]] = []
        self._defined_names_global: Dict[str, str] = {}
        self._defined_names_local: Dict[Tuple[str, str], str] = {}
        self._tables: Dict[str, Dict[str, Any]] = {}
        self._func_registry: Dict[str, Callable] = {}
        self._visiting: Set[Tuple[str, str]] = set()
        self._visiting_names: Set[str] = set()
        self.evaluation_count: int = 0
        self._init_registry()

        if workbook is None:
            return
        if isinstance(workbook, (str, os.PathLike)):
            wb_path = os.fspath(workbook)
            if not os.path.isfile(wb_path):
                raise FileNotFoundError(f"Workbook not found: {wb_path}")
            if openpyxl is None:
                raise RuntimeError("openpyxl is required to load workbooks from path.")
            loaded_wb = openpyxl.load_workbook(wb_path, data_only=False)
            try:
                self._build_cache_from_workbook(loaded_wb)
            finally:
                loaded_wb.close()
            return

        self.workbook = workbook
        self._build_cache_from_workbook(workbook)

    def _init_registry(self) -> None:
        """Loads all functions from ExcelFunctions into evaluator scope."""
        for attr in dir(ExcelFunctions):
            if not attr.startswith("_"):
                func = getattr(ExcelFunctions, attr)
                if callable(func):
                    self._func_registry[f"_XL_FUNC_{attr.upper()}"] = func

        dotted_aliases = {
            "RANK.EQ": ExcelFunctions.RANK_EQ,
            "PERCENTILE.INC": ExcelFunctions.PERCENTILE_INC,
            "NETWORKDAYS.INTL": ExcelFunctions.NETWORKDAYS_INTL,
            "WORKDAY.INTL": ExcelFunctions.WORKDAY_INTL,
        }
        for name, fn in dotted_aliases.items():
            self._func_registry[f"_XL_FUNC_{name.replace('.', '_DOT_')}"] = fn

        self._func_registry["_XL_ADD"] = _safe_add
        self._func_registry["_XL_SUB"] = _safe_sub
        self._func_registry["_XL_MULT"] = _safe_mult
        self._func_registry["_XL_DIV"] = _safe_div
        self._func_registry["_XL_POW"] = _safe_pow
        self._func_registry["_XL_CONCAT"] = _safe_concat
        self._func_registry["_XL_NEG"] = _safe_neg
        self._func_registry["_XL_POS"] = _safe_pos
        self._func_registry["_XL_CMP"] = _safe_cmp
        self._func_registry["_XL_VAR"] = lambda _name: "#NAME?"
        self._func_registry["_XL_LAZY_IF"] = self._eval_lazy_if
        self._func_registry["_XL_LAZY_IFERROR"] = self._eval_lazy_iferror

    @staticmethod
    def _eval_lazy_if(cond: Any, t_fn: Callable[[], Any], f_fn: Callable[[], Any]) -> Any:
        if isinstance(cond, list):
            return ExcelFunctions.IF(cond, t_fn(), f_fn())
        b, err = _excel_truthy(cond)
        if err is not None:
            return err
        return t_fn() if b else f_fn()

    @staticmethod
    def _eval_lazy_iferror(val: Any, fallback_fn: Callable[[], Any]) -> Any:
        if _is_error_val(val):
            return fallback_fn()
        return val

    def _ensure_sheet_registered(self, sheet: str) -> None:
        if sheet not in self._cell_cache:
            self._cell_cache[sheet] = {}
        if sheet not in self._sheet_max_bounds:
            self._sheet_max_bounds[sheet] = (0, 0)
        if sheet not in self._sheet_order:
            self._sheet_order.append(sheet)

    def _update_sheet_bounds(self, sheet: str, coord: str) -> None:
        m = re.match(r"^([A-Za-z]+)(\d+)$", coord)
        if not m:
            return
        c_idx = _col_to_index(m.group(1))
        r_idx = int(m.group(2))
        prev_r, prev_c = self._sheet_max_bounds.get(sheet, (0, 0))
        if r_idx > prev_r or c_idx > prev_c:
            self._sheet_max_bounds[sheet] = (max(prev_r, r_idx), max(prev_c, c_idx))

    def _build_cache_from_workbook(self, wb: openpyxl.Workbook) -> None:
        """Loads cells, defined names, and worksheet tables into memory cache."""
        for sheet_name in wb.sheetnames:
            self._ensure_sheet_registered(sheet_name)
            ws = wb[sheet_name]
            self._sheet_max_bounds[sheet_name] = (
                int(getattr(ws, "max_row", 0) or 0),
                int(getattr(ws, "max_column", 0) or 0),
            )
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    coord = _normalize_coord(cell.coordinate)
                    val = cell.value
                    self._cell_cache[sheet_name][coord] = val
                    self._update_sheet_bounds(sheet_name, coord)
                    if isinstance(val, str) and val.startswith("="):
                        self._raw_formulas[(sheet_name, coord)] = val

            # Extract OpenPyXL Structured Tables (`ws.tables`)
            ws_tables = getattr(ws, "tables", None)
            if ws_tables:
                table_objs = ws_tables.values() if hasattr(ws_tables, "values") else []
                for tbl in table_objs:
                    t_name = getattr(tbl, "name", None) or getattr(tbl, "displayName", None)
                    t_ref = getattr(tbl, "ref", None)
                    totals_cnt = int(getattr(tbl, "totalsRowCount", 0) or 0)
                    if t_name and t_ref:
                        self.register_table(sheet_name, str(t_name), str(t_ref), totals_row_count=totals_cnt)

            # Extract Sheet-Scoped Defined Names (`ws.defined_names`)
            ws_dn = getattr(ws, "defined_names", None)
            if ws_dn is not None:
                dn_iter = ws_dn.values() if hasattr(ws_dn, "values") else []
                for dn in dn_iter:
                    dn_name = getattr(dn, "name", None)
                    attr_text = getattr(dn, "attr_text", None) or getattr(dn, "value", None)
                    if not dn_name or attr_text is None or str(dn_name).startswith("_xlnm."):
                        continue
                    self.define_name(str(dn_name), str(attr_text), scope_sheet=sheet_name)

        # Extract Workbook & Sheet-Scoped Defined Names (`wb.defined_names`)
        defined_names = getattr(wb, "defined_names", None)
        if defined_names is not None:
            dn_iter = defined_names.values() if hasattr(defined_names, "values") else []
            for dn in dn_iter:
                dn_name = getattr(dn, "name", None)
                attr_text = getattr(dn, "attr_text", None) or getattr(dn, "value", None)
                if not dn_name or attr_text is None:
                    continue
                if str(dn_name).startswith("_xlnm."):
                    continue
                local_id = getattr(dn, "localSheetId", None)
                scope_sheet: Optional[str] = None
                if isinstance(local_id, int) and 0 <= local_id < len(wb.sheetnames):
                    scope_sheet = wb.sheetnames[local_id]
                self.define_name(str(dn_name), str(attr_text), scope_sheet=scope_sheet)

    # ------------------------------------------------------------------
    # Named Ranges & Structured Tables Registration
    # ------------------------------------------------------------------

    def define_name(
        self,
        name: str,
        refers_to: str,
        scope_sheet: Optional[str] = None,
    ) -> None:
        """Register a global or sheet-scoped Excel Named Range / formula expression."""
        clean_name = name.strip().upper()
        expr = refers_to.strip()
        if scope_sheet:
            self._defined_names_local[(scope_sheet.strip().lower(), clean_name)] = expr
        else:
            self._defined_names_global[clean_name] = expr

    def register_table(
        self,
        sheet: str,
        table_name: str,
        ref: str,
        totals_row_count: int = 0,
    ) -> None:
        """Register an Excel ListObject / Structured Table (`TableName` over `A1:D20`)."""
        bounds = _parse_a1_bounds(ref)
        if bounds is None:
            return
        self._ensure_sheet_registered(sheet)
        min_col, min_row, max_col, max_row = bounds
        self._tables[table_name.strip().upper()] = {
            "name": table_name.strip(),
            "sheet": sheet,
            "min_col": min_col,
            "min_row": min_row,
            "max_col": max_col,
            "max_row": max_row,
            "totals_rows": max(0, int(totals_row_count)),
        }

    # ------------------------------------------------------------------
    # Incremental Dependency Graph & Cell Access
    # ------------------------------------------------------------------

    def _clear_precedents_for(self, target: Tuple[str, str]) -> None:
        old_preds = self._precedents.pop(target, set())
        for pred in old_preds:
            deps = self._dependents.get(pred)
            if deps is not None:
                deps.discard(target)

    def _record_dependency(self, upstream: Tuple[str, str]) -> None:
        if not self._eval_stack:
            return
        caller = self._eval_stack[-1]
        if caller == upstream:
            return
        self._dependents.setdefault(upstream, set()).add(caller)
        self._precedents.setdefault(caller, set()).add(upstream)

    def get_dependents(self, sheet: str, coord: str, *, transitive: bool = True) -> Set[Tuple[str, str]]:
        """Return direct or transitive formula cells that depend on `(sheet, coord)`."""
        root = (self._resolve_canonical_sheet(sheet), _normalize_coord(coord))
        if not transitive:
            return set(self._dependents.get(root, set()))

        visited: Set[Tuple[str, str]] = set()
        queue: deque[Tuple[str, str]] = deque(self._dependents.get(root, set()))
        while queue:
            curr = queue.popleft()
            if curr in visited:
                continue
            visited.add(curr)
            for nxt in self._dependents.get(curr, set()):
                if nxt not in visited:
                    queue.append(nxt)
        return visited

    def set_cell_value(self, sheet: str, coord: str, val: Any) -> None:
        """
        Update a cell value/formula in cache and incrementally invalidate ONLY
        downstream dependent formula cells so unchanged branches stay cached.
        """
        canon_sheet = self._resolve_canonical_sheet(sheet)
        self._ensure_sheet_registered(canon_sheet)
        clean_coord = _normalize_coord(coord)
        key = (canon_sheet, clean_coord)

        self._clear_precedents_for(key)
        if isinstance(val, str) and val.startswith("="):
            self._raw_formulas[key] = val
        else:
            self._raw_formulas.pop(key, None)

        self._cell_cache[canon_sheet][clean_coord] = val
        self._update_sheet_bounds(canon_sheet, clean_coord)

        # Propagate dirty state to transitive dependents
        for dep_sheet, dep_coord in self.get_dependents(canon_sheet, clean_coord, transitive=True):
            dep_key = (dep_sheet, dep_coord)
            raw_formula = self._raw_formulas.get(dep_key)
            if raw_formula is not None:
                self._clear_precedents_for(dep_key)
                self._cell_cache.setdefault(dep_sheet, {})[dep_coord] = raw_formula

    def _resolve_canonical_sheet(self, sheet: str) -> str:
        clean = sheet.strip().strip("'\"")
        if clean in self._cell_cache:
            return clean
        low = clean.lower()
        for existing in self._sheet_order:
            if existing.lower() == low:
                return existing
        return clean

    def _resolve_sheet_span(self, sheet_spec: str) -> List[str]:
        """Resolve single sheet `'Sheet1'` or 3D span `'Sheet1:Sheet3'` / `'Jan 26':'Mar 26'`."""
        raw = sheet_spec.strip()
        # Handle 'Sheet 1':'Sheet 3' -> Sheet 1:Sheet 3
        m_dual_quoted = re.match(r"^'([^']+)'\s*:\s*'([^']+)'$", raw)
        if m_dual_quoted:
            start_name, end_name = m_dual_quoted.group(1), m_dual_quoted.group(2)
        else:
            unquoted = raw.strip("'\"")
            if unquoted in self._cell_cache or ":" not in unquoted:
                return [self._resolve_canonical_sheet(unquoted)]
            start_name, end_name = [p.strip().strip("'\"") for p in unquoted.split(":", 1)]

        s_canon = self._resolve_canonical_sheet(start_name)
        e_canon = self._resolve_canonical_sheet(end_name)
        if s_canon in self._sheet_order and e_canon in self._sheet_order:
            idx1 = self._sheet_order.index(s_canon)
            idx2 = self._sheet_order.index(e_canon)
            lo, hi = min(idx1, idx2), max(idx1, idx2)
            return self._sheet_order[lo : hi + 1]
        return [s_canon]

    def get_cell_value(self, sheet: str, coord: str) -> Any:
        """Retrieve raw or evaluated cell value from cache with cycle protection & dependency tracking."""
        canon_sheet = self._resolve_canonical_sheet(sheet)
        clean_coord = _normalize_coord(coord)
        key = (canon_sheet, clean_coord)

        self._record_dependency(key)

        if key in self._visiting:
            return "#REF!"

        val = self._cell_cache.get(canon_sheet, {}).get(clean_coord)
        if isinstance(val, str) and val.startswith("="):
            self._raw_formulas.setdefault(key, val)
            self._clear_precedents_for(key)
            self._visiting.add(key)
            self._eval_stack.append(key)
            try:
                val = self.evaluate_formula(val, canon_sheet, current_coord=clean_coord)
            finally:
                self._eval_stack.pop()
                self._visiting.discard(key)
            self._ensure_sheet_registered(canon_sheet)
            self._cell_cache[canon_sheet][clean_coord] = val
        self._update_sheet_bounds(canon_sheet, clean_coord)
        return val

    def evaluate_cell(self, sheet: str, coord: str) -> Any:
        """Evaluate and return the cached or computed value for a single worksheet cell."""
        return self.get_cell_value(sheet, coord)

    def get_range_values(self, sheet: str, range_str: str) -> List[List[Any]]:
        """Resolve 2D matrix (or 3D list of 2D matrices for `Sheet1:Sheet3`) of cell values."""
        sheets = self._resolve_sheet_span(sheet)
        if len(sheets) > 1:
            return [self._get_single_sheet_range(sh, range_str) for sh in sheets]  # type: ignore[return-value]
        return self._get_single_sheet_range(sheets[0], range_str)

    def _get_single_sheet_range(self, sheet: str, range_str: str) -> List[List[Any]]:
        canon_sheet = self._resolve_canonical_sheet(sheet)
        used_r, used_c = self._sheet_max_bounds.get(canon_sheet, (1, 1))
        bounds = _parse_a1_bounds(
            range_str,
            max_row_bound=max(1, used_r),
            max_col_bound=max(1, used_c),
        )
        if bounds is None:
            return [[]]
        min_col, min_row, max_col, max_row = bounds
        total_cells = (max_row - min_row + 1) * (max_col - min_col + 1)
        if total_cells > _MAX_RANGE_CELLS:
            raise ValueError(f"Range {range_str!r} ({total_cells} cells) exceeds evaluator limit.")
        grid: List[List[Any]] = []
        for r in range(min_row, max_row + 1):
            row_vals = [
                self.get_cell_value(canon_sheet, f"{_index_to_col(c)}{r}")
                for c in range(min_col, max_col + 1)
            ]
            grid.append(row_vals)
        return grid

    def _get_cell_or_3d(self, sheet_spec: str, coord: str) -> Any:
        sheets = self._resolve_sheet_span(sheet_spec)
        if len(sheets) > 1:
            return [self.get_cell_value(sh, coord) for sh in sheets]
        return self.get_cell_value(sheets[0], coord)

    # ------------------------------------------------------------------
    # Named Range & Structured Table Resolution
    # ------------------------------------------------------------------

    def _resolve_table_grid(
        self,
        tbl: Dict[str, Any],
        section: str,
        col_idx: Optional[int],
        current_coord: Optional[str],
    ) -> Any:
        sheet = tbl["sheet"]
        min_c, min_r = tbl["min_col"], tbl["min_row"]
        max_c, max_r = tbl["max_col"], tbl["max_row"]
        totals_rows = tbl["totals_rows"]
        data_start_r = min_r + 1
        data_end_r = max(data_start_r - 1, max_r - totals_rows)

        sec = section.upper()
        c_lo = col_idx if col_idx is not None else min_c
        c_hi = col_idx if col_idx is not None else max_c

        if sec == "#HEADERS":
            if col_idx is not None:
                return self.get_cell_value(sheet, f"{_index_to_col(col_idx)}{min_r}")
            return [[self.get_cell_value(sheet, f"{_index_to_col(c)}{min_r}") for c in range(c_lo, c_hi + 1)]]

        if sec == "#TOTALS":
            if totals_rows < 1:
                return "#REF!"
            tot_r = max_r
            if col_idx is not None:
                return self.get_cell_value(sheet, f"{_index_to_col(col_idx)}{tot_r}")
            return [[self.get_cell_value(sheet, f"{_index_to_col(c)}{tot_r}") for c in range(c_lo, c_hi + 1)]]

        if sec == "#THIS ROW":
            if not current_coord:
                return "#VALUE!"
            m_row = re.match(r"^[A-Za-z]+(\d+)$", _normalize_coord(current_coord))
            if not m_row:
                return "#VALUE!"
            cur_r = int(m_row.group(1))
            if cur_r < data_start_r or cur_r > max_r:
                return "#VALUE!"
            if col_idx is not None:
                return self.get_cell_value(sheet, f"{_index_to_col(col_idx)}{cur_r}")
            return [[self.get_cell_value(sheet, f"{_index_to_col(c)}{cur_r}") for c in range(c_lo, c_hi + 1)]]

        r_lo = min_r if sec == "#ALL" else data_start_r
        r_hi = max_r if sec == "#ALL" else data_end_r
        if r_hi < r_lo:
            return [[]]
        return [
            [self.get_cell_value(sheet, f"{_index_to_col(c)}{r}") for c in range(c_lo, c_hi + 1)]
            for r in range(r_lo, r_hi + 1)
        ]

    def _eval_structured_ref(
        self,
        struct_expr: str,
        current_sheet: str,
        current_coord: Optional[str] = None,
    ) -> Any:
        """Evaluate `Table[Column]`, `Table[@Column]`, `Table[[#Totals],[Column]]`, `Table[#All]`."""
        m = re.match(r"^([A-Za-z_][A-Za-z0-9_.]*)\[(.*)\]$", struct_expr.strip())
        if not m:
            return "#REF!"
        tbl_name = m.group(1).upper()
        inner = m.group(2).strip()
        tbl = self._tables.get(tbl_name)
        if tbl is None:
            return "#NAME?"

        # Build header lookup {header_lower: col_index}
        sheet = tbl["sheet"]
        hdr_r = tbl["min_row"]
        col_map: Dict[str, int] = {}
        for c in range(tbl["min_col"], tbl["max_col"] + 1):
            h_val = self.get_cell_value(sheet, f"{_index_to_col(c)}{hdr_r}")
            if h_val is not None:
                col_map[str(h_val).strip().lower()] = c

        section = "#DATA"
        col_name: Optional[str] = None

        if inner.startswith("[") and inner.endswith("]"):
            # Compound specifier e.g. [#Totals],[Amount] or [#This Row],[Unit Price]
            parts = [p.strip().strip("[]") for p in re.split(r"\]\s*,\s*\[", inner[1:-1])]
            for p in parts:
                p_up = p.upper()
                if p_up in ("#ALL", "#DATA", "#HEADERS", "#TOTALS", "#THIS ROW"):
                    section = p_up
                else:
                    col_name = p.lstrip("@").strip()
                    if p.startswith("@"):
                        section = "#THIS ROW"
        elif inner.upper() in ("#ALL", "#DATA", "#HEADERS", "#TOTALS", "#THIS ROW"):
            section = inner.upper()
        elif inner.startswith("@"):
            section = "#THIS ROW"
            col_name = inner[1:].strip().strip("[]")
        else:
            col_name = inner.strip().strip("[]")

        col_idx: Optional[int] = None
        if col_name:
            col_idx = col_map.get(col_name.lower())
            if col_idx is None:
                return "#REF!"

        return self._resolve_table_grid(tbl, section, col_idx, current_coord)

    def _resolve_ident(
        self,
        ident_name: str,
        current_sheet: str,
        current_coord: Optional[str] = None,
    ) -> Any:
        """Resolve Named Range (sheet-local -> workbook-global) or bare Table name."""
        key_upper = ident_name.strip().upper()
        local_key = (current_sheet.strip().lower(), key_upper)
        expr = self._defined_names_local.get(local_key)
        if expr is None:
            expr = self._defined_names_global.get(key_upper)

        if expr is not None:
            visit_token = f"{current_sheet.lower()}::{key_upper}"
            if visit_token in self._visiting_names:
                return "#REF!"
            self._visiting_names.add(visit_token)
            try:
                formula_expr = expr if expr.startswith("=") else f"={expr}"
                return self.evaluate_formula(
                    formula_expr,
                    current_sheet=current_sheet,
                    current_coord=current_coord,
                )
            finally:
                self._visiting_names.discard(visit_token)

        # Bare Excel Table identifier -> entire #DATA grid
        tbl = self._tables.get(key_upper)
        if tbl is not None:
            return self._resolve_table_grid(tbl, "#DATA", None, current_coord)

        return "#NAME?"

    # ------------------------------------------------------------------
    # Dynamic Reference Functions (INDIRECT / OFFSET) & Formula Eval
    # ------------------------------------------------------------------

    def _eval_indirect(
        self,
        ref_text: Any,
        current_sheet: str,
        current_coord: Optional[str] = None,
    ) -> Any:
        """Evaluates INDIRECT('Sheet2!A1'), INDIRECT('A1:B5'), Named Range, or Table[Col]."""
        raw = str(ref_text or "").strip()
        if not raw:
            return "#REF!"
        if "[" in raw and raw.endswith("]"):
            return self._eval_structured_ref(raw, current_sheet, current_coord=current_coord)
        if "!" in raw:
            sh, ref = raw.split("!", 1)
            sh = sh.strip()
        else:
            sh, ref = current_sheet, raw
        ref_clean = ref.replace("$", "").strip()
        if ":" in ref_clean and _parse_a1_bounds(ref_clean) is not None:
            return self.get_range_values(sh, ref_clean)
        if re.match(r"^[A-Za-z]+\d+$", ref_clean):
            return self._get_cell_or_3d(sh, ref_clean)
        resolved = self._resolve_ident(raw, current_sheet, current_coord=current_coord)
        return "#REF!" if resolved == "#NAME?" else resolved

    def _eval_offset(
        self,
        ref_spec: Any,
        rows: Any,
        cols: Any,
        height: Any = None,
        width: Any = None,
    ) -> Any:
        """Evaluates OFFSET(base_ref, row_offset, col_offset, [height], [width])."""
        if not (isinstance(ref_spec, tuple) and len(ref_spec) == 2):
            return "#VALUE!"
        sheet, ref = ref_spec
        parts = ref.replace("$", "").split(":", 1)
        m1 = re.match(r"([A-Za-z]+)(\d+)", parts[0])
        if not m1:
            return "#REF!"
        c1 = _col_to_index(m1.group(1))
        r1 = int(m1.group(2))
        if len(parts) == 2:
            m2 = re.match(r"([A-Za-z]+)(\d+)", parts[1])
            if not m2:
                return "#REF!"
            c2 = _col_to_index(m2.group(1))
            r2 = int(m2.group(2))
            base_h = abs(r2 - r1) + 1
            base_w = abs(c2 - c1) + 1
            r1 = min(r1, r2)
            c1 = min(c1, c2)
        else:
            base_h, base_w = 1, 1

        dr = int(_to_num(rows) or 0)
        dc = int(_to_num(cols) or 0)
        h = int(_to_num(height)) if height is not None else base_h
        w = int(_to_num(width)) if width is not None else base_w
        if h < 1 or w < 1:
            return "#REF!"

        start_r = r1 + dr
        start_c = c1 + dc
        if start_r < 1 or start_c < 1:
            return "#REF!"
        end_r = start_r + h - 1
        end_c = start_c + w - 1
        if h == 1 and w == 1:
            return self.get_cell_value(sheet, f"{_index_to_col(start_c)}{start_r}")
        rng = f"{_index_to_col(start_c)}{start_r}:{_index_to_col(end_c)}{end_r}"
        return self.get_range_values(sheet, rng)

    def evaluate_formula(
        self,
        formula_str: str,
        current_sheet: str = "Sheet1",
        *,
        current_coord: Optional[str] = None,
    ) -> Any:
        """Parses an Excel formula into Python AST and evaluates safely."""
        clean_f = formula_str.strip()
        if not clean_f.startswith("="):
            return clean_f

        try:
            code = _compile_excel_formula_code(clean_f, current_sheet)
        except Exception:
            return "#VALUE!"

        if code is None:
            return 0

        self.evaluation_count += 1
        scope = dict(self._func_registry)
        scope["_XL_CELL"] = lambda s, c: self._get_cell_or_3d(s, c)
        scope["_XL_RANGE"] = lambda s, r: self.get_range_values(s, r)
        scope["_XL_VAR"] = lambda name: self._resolve_ident(name, current_sheet, current_coord=current_coord)
        scope["_XL_TABLE_REF"] = lambda expr: self._eval_structured_ref(
            expr, current_sheet, current_coord=current_coord
        )
        scope["_XL_FUNC_INDIRECT"] = lambda ref, a1=True: self._eval_indirect(
            ref, current_sheet, current_coord=current_coord
        )
        scope["_XL_FUNC_OFFSET"] = self._eval_offset
        scope["__builtins__"] = {}

        try:
            return eval(code, scope)
        except ZeroDivisionError:
            return "#DIV/0!"
        except Exception:
            return "#VALUE!"

    def evaluate_all(self) -> Dict[str, Dict[str, Any]]:
        """Evaluates all formulas in all sheets and returns a dictionary of results."""
        results: Dict[str, Dict[str, Any]] = {}
        for sheet_name in list(self._sheet_order):
            cells = self._cell_cache.get(sheet_name, {})
            results[sheet_name] = {}
            for coord in list(cells.keys()):
                if (sheet_name, coord) in self._raw_formulas or (
                    isinstance(cells.get(coord), str) and str(cells.get(coord)).startswith("=")
                ):
                    results[sheet_name][coord] = self.get_cell_value(sheet_name, coord)
        return results

    evaluate_workbook = evaluate_all

    @staticmethod
    def _inject_xml_values(sheet_xml: str, cell_values: Dict[str, Any]) -> str:
        """Backward-compatible static helper delegating to `formula_xml_cache.inject_xml_values`."""
        return inject_xml_values(sheet_xml, cell_values)

    @classmethod
    def populate_cached_values(cls, workbook_path: str, output_path: Optional[str] = None) -> str:
        """
        Evaluates all formulas in a `.xlsx` file and injects calculated values into OpenXML `<v>` tags.
        """
        if not os.path.isfile(workbook_path):
            raise FileNotFoundError(f"Workbook not found: {workbook_path}")

        dest_path = os.path.abspath(output_path or workbook_path)
        wb = openpyxl.load_workbook(workbook_path, data_only=False)
        try:
            evaluator = cls(wb)
            evaluated_results = evaluator.evaluate_all()
        finally:
            wb.close()

        return patch_workbook_xml_cached_values(workbook_path, evaluated_results, dest_path)


def populate_cached_values(workbook_path: str, output_path: Optional[str] = None) -> str:
    """Module-level convenience alias for `ASTFormulaEvaluator.populate_cached_values`."""
    return ASTFormulaEvaluator.populate_cached_values(workbook_path, output_path=output_path)


def safe_populate_cached_values(workbook_path: str) -> str:
    """Best-effort wrapper invoking `ASTFormulaEvaluator.populate_cached_values` on a saved `.xlsx`."""
    try:
        return ASTFormulaEvaluator.populate_cached_values(workbook_path)
    except Exception:
        return workbook_path
