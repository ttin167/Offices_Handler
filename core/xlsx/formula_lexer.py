# -*- coding: utf-8 -*-
"""
core.xlsx.formula_lexer — Excel Formula Tokenizer, Coercion Helpers & Safe AST Transformer.

Supports:
- Standard A1 cells & ranges (`A1`, `$B$2:$D$10`, `'Sheet 1'!A1:B5`)
- 3D Sheet Ranges (`Sheet1:Sheet3!A1:B5`, `'Jan 26:Mar 26'!B2:B10`, `'Jan 26':'Mar 26'!B2`)
- Structured Table References (`SalesTable[Amount]`, `SalesTable[@Amount]`, `SalesTable[[#Totals],[Amount]]`)
- `LET`, `LAMBDA`, `OFFSET`, array broadcasting, and criteria/wildcard matching.
"""

from __future__ import annotations

import ast
import calendar
import datetime
import math
import re
from typing import Any, Callable, Dict, List, Optional, Set, Tuple, Union

_EXCEL_EPOCH = datetime.date(1899, 12, 30)

_SHEET_PREFIX_PATTERN = r"(?:(?:'[^']+'(?::'[^']+')?|[A-Za-z0-9_.]+(?::[A-Za-z0-9_.]+)?)!)?"

_TOKEN_SPEC = [
    ('STRING',     r'"(?:[^"]|"")*"'),
    ('ERROR',      r'#(?:DIV/0!|N/A|VALUE!|REF!|NAME\?|NUM!|NULL!)'),
    ('RANGE',      _SHEET_PREFIX_PATTERN + r"(?:\$?[A-Za-z]{1,3}\$?[0-9]+:\$?[A-Za-z]{1,3}\$?[0-9]+|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|(?<![\w.])\$?[0-9]+:\$?[0-9]+)\b(?!\s*!)"),
    ('NUMBER',     r'\d+(?:\.\d+)?(?:[eE][+-]?\d+)?'),
    ('CELL',       _SHEET_PREFIX_PATTERN + r"\$?[A-Za-z]+\$?[0-9]+\b"),
    ('STRUCT_REF', r'[A-Za-z_][A-Za-z0-9_.]*\[(?:[^\[\]]|\[[^\[\]]*\])*\]'),
    ('FUNC',       r'(?:_xlfn\.|_xlws\.)?[A-Za-z_][A-Za-z0-9_.]*(?=\s*\()'),
    ('OP_COMP',    r'<=|>=|<>|='),
    ('OP_ARITH',   r'\+|\-|\*|\/|\^|\%|\&'),
    ('OP_REL',     r'<|>'),
    ('LPAREN',     r'\('),
    ('RPAREN',     r'\)'),
    ('COMMA',      r','),
    ('SEMICOLON',  r';'),
    ('IDENT',      r'[A-Za-z_][A-Za-z0-9_.]*'),
    ('WS',         r'\s+'),
]

_TOKEN_REGEX = '|'.join(f'(?P<{name}>{pattern})' for name, pattern in _TOKEN_SPEC)


def tokenize_excel_formula(formula: str) -> List[Tuple[str, str]]:
    """Tokenize Excel formula string into typed token stream."""
    clean_f = formula.strip()
    if clean_f.startswith('='):
        clean_f = clean_f[1:].strip()

    tokens: List[Tuple[str, str]] = []
    for mo in re.finditer(_TOKEN_REGEX, clean_f):
        kind = mo.lastgroup
        value = mo.group()
        if kind and kind != 'WS':
            tokens.append((kind, value))
    return tokens


# ---------------------------------------------------------------------------
# 2. CRITERIA & WILDCARD MATCHING
# ---------------------------------------------------------------------------

def _match_wildcard(text: str, pattern: str) -> bool:
    """Matches Excel wildcard pattern where * is any string, ? is single char."""
    regex_parts = ["^"]
    i = 0
    n = len(pattern)
    while i < n:
        c = pattern[i]
        if c == '~' and i + 1 < n:
            regex_parts.append(re.escape(pattern[i + 1]))
            i += 2
            continue
        elif c == '*':
            regex_parts.append('.*')
        elif c == '?':
            regex_parts.append('.')
        else:
            regex_parts.append(re.escape(c))
        i += 1
    regex_parts.append('$')
    try:
        return bool(re.match(''.join(regex_parts), text, flags=re.IGNORECASE))
    except re.error:
        return text.lower() == pattern.lower()


def _parse_date_literal_only(val: Any) -> Optional[datetime.date]:
    """Parse explicit date objects or formatted date strings without treating plain numbers as dates."""
    if isinstance(val, bool) or val is None or val == "":
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, str):
        s = val.strip()
        if not any(sep in s for sep in ("-", "/")):
            return None
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None


def _compare_pair(left: Any, right: Any, op: str) -> bool:
    if op == "<=":
        return left <= right
    if op == ">=":
        return left >= right
    if op == "<":
        return left < right
    if op == ">":
        return left > right
    if op == "=":
        return left == right
    if op == "<>":
        return left != right
    return False


def matches_excel_criteria(val: Any, criteria: Any) -> bool:
    """Evaluates Excel criteria condition (numbers, booleans, dates, strings, comparisons, wildcards)."""
    if criteria is None:
        return val is None or val == ""

    if isinstance(criteria, bool):
        return isinstance(val, bool) and val is criteria

    if isinstance(criteria, (datetime.date, datetime.datetime)):
        c_date = _to_date(criteria)
        v_date = _to_date(val)
        return v_date is not None and c_date is not None and v_date == c_date

    if isinstance(criteria, (int, float)):
        if isinstance(val, bool):
            return False
        v_num = float((val.date() - _EXCEL_EPOCH).days) if isinstance(val, (datetime.date, datetime.datetime)) else _to_strict_num(val)
        return v_num is not None and v_num == float(criteria)

    crit_str = str(criteria).strip()
    m = re.match(r"^(<=|>=|<>|<|>|=)(.*)$", crit_str)
    if m:
        op = m.group(1)
        target = m.group(2).strip()
        up_target = target.upper()

        if up_target in ("TRUE", "FALSE") and op in ("=", "<>"):
            t_bool = (up_target == "TRUE")
            is_match = isinstance(val, bool) and (val is t_bool)
            return is_match if op == "=" else (not is_match)

        # Strict numeric comparison (exclude Python bool subclassing int)
        try:
            target_num = float(target)
        except (ValueError, TypeError):
            target_num = None

        if target_num is not None:
            if val is None or val == "":
                return op == "<>"
            if isinstance(val, bool):
                return op == "<>"
            val_num = (
                float((val.date() - _EXCEL_EPOCH).days)
                if isinstance(val, (datetime.date, datetime.datetime))
                else _to_strict_num(val)
            )
            if val_num is None:
                return op == "<>"
            return _compare_pair(val_num, target_num, op)

        # Non-ISO and ISO date criteria comparison
        target_date = _parse_date_literal_only(target)
        if target_date is not None:
            if val is None or val == "" or isinstance(val, bool):
                return op == "<>"
            val_date = _to_date(val)
            if val_date is None:
                return op == "<>"
            return _compare_pair(val_date, target_date, op)

        v_str = str(val if val is not None else "")
        if op == "=":
            return _match_wildcard(v_str, target)
        if op == "<>":
            return not _match_wildcard(v_str, target)
        if op == "<":
            return v_str.lower() < target.lower()
        if op == ">":
            return v_str.lower() > target.lower()
        if op == "<=":
            return v_str.lower() <= target.lower()
        if op == ">=":
            return v_str.lower() >= target.lower()

    if isinstance(val, bool):
        up_crit = crit_str.upper()
        if up_crit in ("TRUE", "FALSE"):
            return val is (up_crit == "TRUE")
        return False

    crit_up = crit_str.upper()
    if crit_up in ("TRUE", "FALSE"):
        return False

    if not any(ch in crit_str for ch in ("*", "?")):
        c_date = _parse_date_literal_only(crit_str)
        if c_date is not None:
            v_date = _to_date(val)
            return v_date is not None and v_date == c_date

    v_str = str(val if val is not None else "")
    crit_num = _to_strict_num(crit_str)
    val_num = _to_strict_num(val) if not isinstance(val, bool) else None
    if crit_num is not None and val_num is not None:
        return val_num == crit_num

    return _match_wildcard(v_str, crit_str)


# ---------------------------------------------------------------------------
# 3. CORE EXCEL FUNCTION REGISTRY (30+ FUNCTIONS)
# ---------------------------------------------------------------------------

def _flatten_values(args: Any) -> List[Any]:
    """Recursively flattens nested lists/tuples/ranges into a single 1D list."""
    res = []
    if isinstance(args, (list, tuple)):
        for item in args:
            res.extend(_flatten_values(item))
    else:
        res.append(args)
    return res


def _to_num(val: Any) -> Optional[float]:
    """Coerces a scalar value (or 1x1 cell) to float if possible; otherwise returns None."""
    if isinstance(val, list):
        val = val[0][0] if val and isinstance(val[0], list) and val[0] else (val[0] if val else None)
    if val is None or val == "":
        return None
    if isinstance(val, bool):
        return 1.0 if val else 0.0
    if isinstance(val, (datetime.datetime, datetime.date)):
        d = val.date() if isinstance(val, datetime.datetime) else val
        return float((d - _EXCEL_EPOCH).days)
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        if val.startswith("#"):
            return None
        try:
            cleaned = val.strip().replace(" ", "").replace(",", "")
            return float(cleaned)
        except ValueError:
            return None
    return None


def _to_strict_num(val: Any) -> Optional[float]:
    """Coerces strictly numeric types / pure numeric strings (no boolean coercion)."""
    if isinstance(val, bool):
        return None
    if isinstance(val, (datetime.datetime, datetime.date)):
        d = val.date() if isinstance(val, datetime.datetime) else val
        return float((d - _EXCEL_EPOCH).days)
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.strip().replace(" ", "")
        if not s or s.startswith("#"):
            return None
        try:
            return float(s.replace(",", ""))
        except ValueError:
            return None
    return None


def _to_date(val: Any) -> Optional[datetime.date]:
    """Coerces datetime/date, Excel serial number, ISO YYYY-MM-DD, or VN DD/MM/YYYY to datetime.date."""
    if isinstance(val, list):
        val = val[0][0] if val and isinstance(val[0], list) and val[0] else (val[0] if val else None)
    if val is None or val == "" or isinstance(val, bool):
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, (int, float)):
        try:
            return _EXCEL_EPOCH + datetime.timedelta(days=int(math.floor(float(val))))
        except OverflowError:
            return None
    if isinstance(val, str):
        s = val.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                continue
        n = _to_strict_num(s)
        if n is not None:
            return _EXCEL_EPOCH + datetime.timedelta(days=int(math.floor(n)))
    return None


def _to_2d(array: Any) -> List[List[Any]]:
    """Normalizes scalars, 1D lists, and 2D lists into a rectangular 2D matrix."""
    if not isinstance(array, list):
        return [[array]]
    if not array:
        return []
    if any(isinstance(row, list) for row in array):
        rows = [row if isinstance(row, list) else [row] for row in array]
        width = max((len(r) for r in rows), default=0)
        return [list(r) + [None] * (width - len(r)) for r in rows]
    return [list(array)]


def _scalar_value(val: Any) -> Any:
    """Extracts the top-left scalar from a 1D/2D dynamic array for scalar contexts/XML cache."""
    while isinstance(val, list):
        if not val:
            return ""
        val = val[0]
    return val


def _is_error_val(val: Any) -> bool:
    return isinstance(val, str) and val.startswith("#")


def _compare_lookup_order(candidate: Any, target: Any) -> Optional[int]:
    """Returns -1 if candidate < target, 0 if equal, 1 if candidate > target, None if incomparable."""
    c_num = _to_strict_num(candidate)
    t_num = _to_strict_num(target)
    if c_num is not None and t_num is not None:
        if c_num < t_num:
            return -1
        if c_num > t_num:
            return 1
        return 0
    if isinstance(candidate, str) and isinstance(target, str):
        cs = candidate.strip().lower()
        ts = target.strip().lower()
        if cs < ts:
            return -1
        if cs > ts:
            return 1
        return 0
    return None


def _parse_weekend_set(weekend: Any = 1) -> Set[int]:
    """Maps Excel weekend code (1..7, 11..17, or 7-char bitstring) to Python weekday set (0=Mon..6=Sun)."""
    if isinstance(weekend, str) and len(weekend.strip()) == 7 and set(weekend.strip()) <= {"0", "1"}:
        bits = weekend.strip()
        return {idx for idx, ch in enumerate(bits) if ch == "1"}
    try:
        code = int(_to_num(weekend) or 1)
    except Exception:
        code = 1
    mapping = {
        1: {5, 6}, 2: {6, 0}, 3: {0, 1}, 4: {1, 2}, 5: {2, 3}, 6: {3, 4}, 7: {4, 5},
        11: {6}, 12: {0}, 13: {1}, 14: {2}, 15: {3}, 16: {4}, 17: {5},
    }
    return mapping.get(code, {5, 6})


def _add_months(start: datetime.date, months: int) -> datetime.date:
    month_idx = (start.year * 12 + (start.month - 1)) + months
    year, rem = divmod(month_idx, 12)
    month = rem + 1
    max_day = calendar.monthrange(year, month)[1]
    return datetime.date(year, month, min(start.day, max_day))


def _broadcast_op(a: Any, b: Any, scalar_fn: Callable[[Any, Any], Any]) -> Any:
    """Applies scalar_fn across scalars, 1D vectors, or 2D matrices elementwise."""
    a_is_list = isinstance(a, list)
    b_is_list = isinstance(b, list)
    if not a_is_list and not b_is_list:
        return scalar_fn(a, b)

    a_mat = _to_2d(a) if a_is_list else None
    b_mat = _to_2d(b) if b_is_list else None
    if a_mat is not None and b_mat is not None:
        rows = max(len(a_mat), len(b_mat))
        cols = max(max((len(r) for r in a_mat), default=0), max((len(r) for r in b_mat), default=0))
        out: List[List[Any]] = []
        for r in range(rows):
            ra = a_mat[r] if r < len(a_mat) else a_mat[-1]
            rb = b_mat[r] if r < len(b_mat) else b_mat[-1]
            out_row: List[Any] = []
            for c in range(cols):
                va = ra[c] if c < len(ra) else (ra[-1] if ra else None)
                vb = rb[c] if c < len(rb) else (rb[-1] if rb else None)
                out_row.append(scalar_fn(va, vb))
            out.append(out_row)
        return out

    mat = a_mat if a_mat is not None else b_mat
    assert mat is not None
    if a_is_list:
        return [[scalar_fn(cell, b) for cell in row] for row in mat]
    return [[scalar_fn(a, cell) for cell in row] for row in mat]


def _safe_add_scalar(a: Any, b: Any) -> Any:
    if isinstance(a, str) and a.startswith('#'):
        return a
    if isinstance(b, str) and b.startswith('#'):
        return b
    an, bn = _to_num(a), _to_num(b)
    if an is not None and bn is not None:
        return an + bn
    return str(a if a is not None else '') + str(b if b is not None else '')


def _safe_sub_scalar(a: Any, b: Any) -> Any:
    if isinstance(a, str) and a.startswith('#'):
        return a
    if isinstance(b, str) and b.startswith('#'):
        return b
    an, bn = _to_num(a), _to_num(b)
    return (an - bn) if (an is not None and bn is not None) else "#VALUE!"


def _safe_mult_scalar(a: Any, b: Any) -> Any:
    if isinstance(a, str) and a.startswith('#'):
        return a
    if isinstance(b, str) and b.startswith('#'):
        return b
    an, bn = _to_num(a), _to_num(b)
    return (an * bn) if (an is not None and bn is not None) else "#VALUE!"


def _safe_div_scalar(a: Any, b: Any) -> Any:
    if isinstance(a, str) and a.startswith('#'):
        return a
    if isinstance(b, str) and b.startswith('#'):
        return b
    an, bn = _to_num(a), _to_num(b)
    if an is None or bn is None:
        return "#VALUE!"
    if bn == 0:
        return "#DIV/0!"
    return an / bn


def _safe_pow_scalar(a: Any, b: Any) -> Any:
    """Bounded IEEE-754 exponentiation protecting against CPU/memory DoS (xlsx-1-12)."""
    if isinstance(a, str) and a.startswith('#'):
        return a
    if isinstance(b, str) and b.startswith('#'):
        return b
    an, bn = _to_num(a), _to_num(b)
    if an is None or bn is None:
        return "#VALUE!"
    base = float(an)
    exp = float(bn)
    if base == 0.0 and exp < 0.0:
        return "#DIV/0!"
    if base < 0.0 and not exp.is_integer():
        return "#NUM!"
    if abs(exp) > 10_000_000.0:
        return "#NUM!"
    if abs(base) > 1.0 and exp > 0.0:
        try:
            if exp * math.log10(abs(base)) > 308.5:
                return "#NUM!"
        except (ValueError, OverflowError):
            return "#NUM!"
    try:
        res = math.pow(base, exp)
    except (ValueError, OverflowError):
        return "#NUM!"
    if not math.isfinite(res):
        return "#NUM!"
    return res


def _safe_add(a: Any, b: Any) -> Any:
    return _broadcast_op(a, b, _safe_add_scalar)


def _safe_sub(a: Any, b: Any) -> Any:
    return _broadcast_op(a, b, _safe_sub_scalar)


def _safe_mult(a: Any, b: Any) -> Any:
    return _broadcast_op(a, b, _safe_mult_scalar)


def _safe_div(a: Any, b: Any) -> Any:
    return _broadcast_op(a, b, _safe_div_scalar)


def _safe_pow(a: Any, b: Any) -> Any:
    return _broadcast_op(a, b, _safe_pow_scalar)


def _concat_scalar_str(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _safe_concat(a: Any, b: Any) -> Any:
    return _broadcast_op(a, b, lambda x, y: _concat_scalar_str(x) + _concat_scalar_str(y))


def _safe_neg(a: Any) -> Any:
    """Safely evaluates unary negation (`-X`) in Excel formulas."""
    if isinstance(a, list):
        return [[_safe_neg(cell) for cell in row] for row in _to_2d(a)]
    if isinstance(a, str) and a.startswith('#'):
        return a
    if a is None or a == "":
        return 0.0
    an = _to_num(a)
    return (-an) if an is not None else "#VALUE!"


def _safe_pos(a: Any) -> Any:
    """Safely evaluates unary positive (`+X`) in Excel formulas."""
    if isinstance(a, list):
        return [[_safe_pos(cell) for cell in row] for row in _to_2d(a)]
    if isinstance(a, str) and a.startswith('#'):
        return a
    if a is None or a == "":
        return 0.0
    an = _to_num(a)
    return an if an is not None else "#VALUE!"


def _cmp_scalar(a: Any, b: Any, op: str) -> Union[bool, str]:
    if _is_error_val(a):
        return a
    if _is_error_val(b):
        return b
    # Coerce None/empty consistently in Excel comparisons
    an = _to_strict_num(a)
    bn = _to_strict_num(b)
    if an is not None and bn is not None:
        left, right = an, bn
    elif isinstance(a, bool) and isinstance(b, bool):
        left, right = int(a), int(b)
    else:
        left = str(a if a is not None else "").lower()
        right = str(b if b is not None else "").lower()

    if op == "Eq":
        return left == right
    if op == "NotEq":
        return left != right
    if op == "Lt":
        return left < right
    if op == "LtE":
        return left <= right
    if op == "Gt":
        return left > right
    if op == "GtE":
        return left >= right
    return False


def _safe_cmp(a: Any, b: Any, op: str) -> Any:
    return _broadcast_op(a, b, lambda x, y: _cmp_scalar(x, y, op))


def _col_to_index(col_str: str) -> int:
    num = 0
    for ch in col_str.upper():
        num = num * 26 + (ord(ch) - ord('A') + 1)
    return num


def _index_to_col(col_num: int) -> str:
    col_str = ""
    while col_num > 0:
        col_num, rem = divmod(col_num - 1, 26)
        col_str = chr(65 + rem) + col_str
    return col_str


class _BoundVarSubstitutor(ast.NodeTransformer):
    """Substitutes free _XL_VAR('name') and bound _XL_FUNC_<NAME>() calls inside LET/LAMBDA scopes."""

    def __init__(self, bound_map: Dict[str, str]) -> None:
        self.bound_map = bound_map  # UPPER_VAR -> python_param_name

    def visit_Lambda(self, node: ast.Lambda) -> ast.AST:
        inner_bound = {arg.arg for arg in node.args.args}
        sub_map = {k: v for k, v in self.bound_map.items() if v not in inner_bound}
        if not sub_map:
            return node
        node.body = _BoundVarSubstitutor(sub_map).visit(node.body)
        return node

    def visit_Call(self, node: ast.Call) -> ast.AST:
        if isinstance(node.func, ast.Name):
            if (
                node.func.id == "_XL_VAR"
                and len(node.args) == 1
                and isinstance(node.args[0], ast.Constant)
                and isinstance(node.args[0].value, str)
            ):
                key = node.args[0].value.upper()
                if key in self.bound_map:
                    return ast.Name(id=self.bound_map[key], ctx=ast.Load())
            elif node.func.id.startswith("_XL_FUNC_"):
                fn_key = node.func.id[len("_XL_FUNC_"):]
                if fn_key in self.bound_map:
                    self.generic_visit(node)
                    node.func = ast.Name(id=self.bound_map[fn_key], ctx=ast.Load())
                    return node
        return self.generic_visit(node)


class SafeFormulaASTTransformer(ast.NodeTransformer):
    """Transforms binary, unary, comparison, LET, LAMBDA, and OFFSET nodes into safe Excel ASTs."""

    @staticmethod
    def _extract_var_name(arg_node: ast.AST) -> Optional[str]:
        if (
            isinstance(arg_node, ast.Call)
            and isinstance(arg_node.func, ast.Name)
            and arg_node.func.id == "_XL_VAR"
            and len(arg_node.args) == 1
            and isinstance(arg_node.args[0], ast.Constant)
            and isinstance(arg_node.args[0].value, str)
        ):
            return arg_node.args[0].value.upper()
        if isinstance(arg_node, ast.Name):
            return arg_node.id.upper()
        return None

    def visit_Call(self, node: ast.Call) -> ast.AST:
        if isinstance(node.func, ast.Name):
            if node.func.id == "_XL_FUNC_OFFSET" and node.args:
                first = node.args[0]
                if (
                    isinstance(first, ast.Call)
                    and isinstance(first.func, ast.Name)
                    and first.func.id in ("_XL_CELL", "_XL_RANGE")
                    and len(first.args) == 2
                ):
                    node.args[0] = ast.Tuple(elts=[first.args[0], first.args[1]], ctx=ast.Load())
            elif node.func.id == "_XL_FUNC_LET" and len(node.args) >= 3 and len(node.args) % 2 == 1:
                self.generic_visit(node)
                expr_node: ast.AST = node.args[-1]
                for idx in range(len(node.args) - 3, -1, -2):
                    var_name = self._extract_var_name(node.args[idx])
                    val_expr = node.args[idx + 1]
                    if not var_name:
                        continue
                    py_param = f"_xlv_{re.sub(r'[^A-Za-z0-9_]', '_', var_name)}"
                    bound_body = _BoundVarSubstitutor({var_name: py_param}).visit(expr_node)
                    lam = ast.Lambda(
                        args=ast.arguments(
                            posonlyargs=[],
                            args=[ast.arg(arg=py_param)],
                            kwonlyargs=[],
                            kw_defaults=[],
                            defaults=[],
                        ),
                        body=bound_body,
                    )
                    expr_node = ast.Call(func=lam, args=[val_expr], keywords=[])
                return expr_node
            elif node.func.id == "_XL_FUNC_LAMBDA" and len(node.args) >= 1:
                self.generic_visit(node)
                param_nodes = node.args[:-1]
                body_node = node.args[-1]
                py_args: List[ast.arg] = []
                bound_map: Dict[str, str] = {}
                for pn in param_nodes:
                    vname = self._extract_var_name(pn)
                    if vname:
                        py_param = f"_xlv_{re.sub(r'[^A-Za-z0-9_]', '_', vname)}"
                        py_args.append(ast.arg(arg=py_param))
                        bound_map[vname] = py_param
                bound_body = _BoundVarSubstitutor(bound_map).visit(body_node)
                return ast.Lambda(
                    args=ast.arguments(
                        posonlyargs=[],
                        args=py_args,
                        kwonlyargs=[],
                        kw_defaults=[],
                        defaults=[],
                    ),
                    body=bound_body,
                )

        self.generic_visit(node)
        if isinstance(node.func, ast.Name) and not node.keywords:
            if node.func.id == "_XL_FUNC_IF" and len(node.args) in (2, 3):
                zero_args = ast.arguments(
                    posonlyargs=[],
                    args=[],
                    kwonlyargs=[],
                    kw_defaults=[],
                    defaults=[],
                )
                t_lam = ast.Lambda(args=zero_args, body=node.args[1])
                f_body = node.args[2] if len(node.args) == 3 else ast.Constant(value=False)
                f_lam = ast.Lambda(args=zero_args, body=f_body)
                return ast.Call(
                    func=ast.Name(id="_XL_LAZY_IF", ctx=ast.Load()),
                    args=[node.args[0], t_lam, f_lam],
                    keywords=[],
                )
            if node.func.id == "_XL_FUNC_IFERROR" and len(node.args) == 2:
                zero_args = ast.arguments(
                    posonlyargs=[],
                    args=[],
                    kwonlyargs=[],
                    kw_defaults=[],
                    defaults=[],
                )
                fb_lam = ast.Lambda(args=zero_args, body=node.args[1])
                return ast.Call(
                    func=ast.Name(id="_XL_LAZY_IFERROR", ctx=ast.Load()),
                    args=[node.args[0], fb_lam],
                    keywords=[],
                )
        return node

    def visit_BinOp(self, node: ast.BinOp) -> ast.AST:
        self.generic_visit(node)
        func_name = None
        if isinstance(node.op, ast.Div):
            func_name = "_XL_DIV"
        elif isinstance(node.op, ast.Add):
            func_name = "_XL_ADD"
        elif isinstance(node.op, ast.Sub):
            func_name = "_XL_SUB"
        elif isinstance(node.op, ast.Mult):
            func_name = "_XL_MULT"
        elif isinstance(node.op, ast.Pow):
            func_name = "_XL_POW"
        elif isinstance(node.op, ast.BitAnd):
            func_name = "_XL_CONCAT"

        if func_name:
            return ast.Call(
                func=ast.Name(id=func_name, ctx=ast.Load()),
                args=[node.left, node.right],
                keywords=[]
            )
        return node

    def visit_UnaryOp(self, node: ast.UnaryOp) -> ast.AST:
        self.generic_visit(node)
        func_name = None
        if isinstance(node.op, ast.USub):
            func_name = "_XL_NEG"
        elif isinstance(node.op, ast.UAdd):
            func_name = "_XL_POS"

        if func_name:
            return ast.Call(
                func=ast.Name(id=func_name, ctx=ast.Load()),
                args=[node.operand],
                keywords=[]
            )
        return node

    def visit_Compare(self, node: ast.Compare) -> ast.AST:
        self.generic_visit(node)
        if len(node.ops) == 1 and len(node.comparators) == 1:
            op_name = type(node.ops[0]).__name__
            if op_name in ("Eq", "NotEq", "Lt", "LtE", "Gt", "GtE"):
                return ast.Call(
                    func=ast.Name(id="_XL_CMP", ctx=ast.Load()),
                    args=[node.left, node.comparators[0], ast.Constant(value=op_name)],
                    keywords=[],
                )
        return node
