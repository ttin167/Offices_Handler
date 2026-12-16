# -*- coding: utf-8 -*-
"""core.xlsx.formula_functions — Pure-Python Catalog of 60+ Excel Functions."""

from __future__ import annotations

import calendar
import datetime
import math
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any, Callable, Dict, List, Optional, Set, Tuple, Union

_MAX_SEQUENCE_CELLS = 100_000


def _math_num(val: Any) -> Tuple[Optional[float], Optional[str]]:
    """Coerce argument for scalar math functions, propagating errors and rejecting non-numeric text."""
    v = _scalar_value(val) if isinstance(val, list) else val
    if _is_error_val(v):
        return None, str(v)
    if v is None:
        return 0.0, None
    if v == "":
        return None, "#VALUE!"
    n = _to_num(v)
    if n is None:
        return None, "#VALUE!"
    return n, None


def _excel_truthy(val: Any) -> Tuple[Optional[bool], Optional[str]]:
    """Evaluate Excel scalar logical condition, propagating errors and rejecting ambiguous text."""
    v = _scalar_value(val) if isinstance(val, list) else val
    if _is_error_val(v):
        return None, str(v)
    if isinstance(v, bool):
        return v, None
    if v is None or v == "":
        return False, None
    if isinstance(v, (int, float)):
        return v != 0, None
    if isinstance(v, str):
        up = v.strip().upper()
        if up == "TRUE":
            return True, None
        if up == "FALSE":
            return False, None
        n = _to_strict_num(v)
        if n is not None:
            return n != 0, None
        return None, "#VALUE!"
    return bool(v), None

from .formula_lexer import (
    _EXCEL_EPOCH,
    _add_months,
    _compare_lookup_order,
    _flatten_values,
    _is_error_val,
    _match_wildcard,
    _parse_weekend_set,
    _scalar_value,
    _to_2d,
    _to_date,
    _to_num,
    _to_strict_num,
    matches_excel_criteria,
)

class ExcelFunctions:
    """Standard library implementations of 60+ Excel functions matching the Playbook Catalog."""

    @staticmethod
    def SUM(*args: Any) -> float:
        total = 0.0
        for x in _flatten_values(args):
            n = _to_num(x)
            if n is not None:
                total += n
        return total

    @staticmethod
    def PRODUCT(*args: Any) -> float:
        nums = [n for x in _flatten_values(args) if (n := _to_num(x)) is not None]
        if not nums:
            return 0.0
        res = 1.0
        for n in nums:
            res *= n
        return res

    @staticmethod
    def SUMPRODUCT(*arrays: Any) -> Union[float, str]:
        if not arrays:
            return 0.0
        flat_arrays = [_flatten_values(a) for a in arrays]
        lengths = {len(arr) for arr in flat_arrays}
        if len(lengths) != 1:
            return "#VALUE!"
        n_items = next(iter(lengths))
        total = 0.0
        for i in range(n_items):
            row_prod = 1.0
            for arr in flat_arrays:
                v = arr[i]
                if isinstance(v, bool):
                    num = 1.0 if v else 0.0
                else:
                    n = _to_strict_num(v)
                    num = n if n is not None else 0.0
                row_prod *= num
            total += row_prod
        return total

    @staticmethod
    def AVERAGE(*args: Any) -> Union[float, str]:
        total = 0.0
        count = 0
        for x in _flatten_values(args):
            n = _to_num(x)
            if n is not None:
                total += n
                count += 1
        return (total / count) if count > 0 else "#DIV/0!"

    @staticmethod
    def COUNT(*args: Any) -> int:
        return sum(1 for x in _flatten_values(args) if _to_strict_num(x) is not None)

    @staticmethod
    def COUNTA(*args: Any) -> int:
        return sum(1 for x in _flatten_values(args) if x is not None and x != "")

    @staticmethod
    def COUNTBLANK(range_data: Any) -> int:
        return sum(1 for x in _flatten_values(range_data) if x is None or x == "")

    @staticmethod
    def MIN(*args: Any) -> Union[float, str]:
        nums = [n for x in _flatten_values(args) if (n := _to_num(x)) is not None]
        return min(nums) if nums else 0.0

    @staticmethod
    def MAX(*args: Any) -> Union[float, str]:
        nums = [n for x in _flatten_values(args) if (n := _to_num(x)) is not None]
        return max(nums) if nums else 0.0

    @staticmethod
    def LARGE(array: Any, k: Any) -> Union[float, str]:
        k_int = int(_to_num(k) or 0)
        nums = sorted((n for x in _flatten_values(array) if (n := _to_strict_num(x)) is not None), reverse=True)
        if k_int < 1 or k_int > len(nums):
            return "#NUM!"
        return nums[k_int - 1]

    @staticmethod
    def SMALL(array: Any, k: Any) -> Union[float, str]:
        k_int = int(_to_num(k) or 0)
        nums = sorted(n for x in _flatten_values(array) if (n := _to_strict_num(x)) is not None)
        if k_int < 1 or k_int > len(nums):
            return "#NUM!"
        return nums[k_int - 1]

    @staticmethod
    def RANK_EQ(number: Any, ref: Any, order: Any = 0) -> Union[int, str]:
        target = _to_strict_num(number)
        if target is None:
            return "#VALUE!"
        nums = [n for x in _flatten_values(ref) if (n := _to_strict_num(x)) is not None]
        if target not in nums:
            return "#N/A"
        ord_val = int(_to_num(order) or 0)
        ordered = sorted(nums, reverse=(ord_val == 0))
        return ordered.index(target) + 1

    RANK = RANK_EQ

    @staticmethod
    def PERCENTILE_INC(array: Any, k: Any) -> Union[float, str]:
        kv = _to_strict_num(k)
        if kv is None or kv < 0 or kv > 1:
            return "#NUM!"
        nums = sorted(n for x in _flatten_values(array) if (n := _to_strict_num(x)) is not None)
        if not nums:
            return "#NUM!"
        if len(nums) == 1:
            return nums[0]
        pos = kv * (len(nums) - 1)
        lo = int(math.floor(pos))
        hi = int(math.ceil(pos))
        if lo == hi:
            return nums[lo]
        return nums[lo] + (pos - lo) * (nums[hi] - nums[lo])

    PERCENTILE = PERCENTILE_INC

    @staticmethod
    def ROUND(number: Any, num_digits: Any = 0) -> Union[float, str]:
        n, err = _math_num(number)
        if err is not None:
            return err
        d_val, derr = _math_num(num_digits)
        if derr is not None:
            return derr
        assert n is not None and d_val is not None
        d = int(d_val)
        if abs(d) > 300:
            return "#NUM!"
        try:
            q = Decimal((0, (1,), -d))
            rounded = float(Decimal(str(n)).quantize(q, rounding=ROUND_HALF_UP))
            return 0.0 if rounded == 0.0 else rounded
        except (InvalidOperation, ValueError, OverflowError):
            return "#NUM!"

    @staticmethod
    def ROUNDUP(number: Any, num_digits: Any = 0) -> Union[float, str]:
        v = _scalar_value(number) if isinstance(number, list) else number
        if _is_error_val(v):
            return str(v)
        n = _to_strict_num(v)
        if n is None:
            return "#VALUE!"
        d_val, derr = _math_num(num_digits)
        if derr is not None:
            return derr
        assert d_val is not None
        d = int(d_val)
        factor = 10.0 ** d
        scaled = abs(n) * factor
        res = math.ceil(scaled - 1e-12) / factor
        return -res if n < 0 else res

    @staticmethod
    def ROUNDDOWN(number: Any, num_digits: Any = 0) -> Union[float, str]:
        v = _scalar_value(number) if isinstance(number, list) else number
        if _is_error_val(v):
            return str(v)
        n = _to_strict_num(v)
        if n is None:
            return "#VALUE!"
        d_val, derr = _math_num(num_digits)
        if derr is not None:
            return derr
        assert d_val is not None
        d = int(d_val)
        factor = 10.0 ** d
        scaled = abs(n) * factor
        res = math.floor(scaled + 1e-12) / factor
        return -res if n < 0 else res

    @staticmethod
    def INT(number: Any) -> Union[int, str]:
        n, err = _math_num(number)
        if err is not None:
            return err
        assert n is not None
        return math.floor(n)

    @staticmethod
    def ABS(number: Any) -> Union[float, str]:
        n, err = _math_num(number)
        if err is not None:
            return err
        assert n is not None
        return abs(n)

    @staticmethod
    def MOD(number: Any, divisor: Any) -> Union[float, str]:
        n, err = _math_num(number)
        if err is not None:
            return err
        d, derr = _math_num(divisor)
        if derr is not None:
            return derr
        assert n is not None and d is not None
        if d == 0:
            return "#DIV/0!"
        return n % d

    @staticmethod
    def SUBTOTAL(function_num: Any, *refs: Any) -> Union[float, int, str]:
        fn = int(_to_num(function_num) or 0)
        base = fn - 100 if fn > 100 else fn
        flat = _flatten_values(refs)
        if base == 1:
            return ExcelFunctions.AVERAGE(flat)
        if base == 2:
            return ExcelFunctions.COUNT(flat)
        if base == 3:
            return ExcelFunctions.COUNTA(flat)
        if base == 4:
            return ExcelFunctions.MAX(flat)
        if base == 5:
            return ExcelFunctions.MIN(flat)
        if base == 6:
            return ExcelFunctions.PRODUCT(flat)
        if base == 9:
            return ExcelFunctions.SUM(flat)
        return "#VALUE!"

    @staticmethod
    def AGGREGATE(function_num: Any, options: Any, *refs: Any) -> Union[float, int, str]:
        fn = int(_to_num(function_num) or 0)
        opt = int(_to_num(options) or 0)
        flat = _flatten_values(refs)
        ignore_errors = opt in (2, 3, 6, 7)
        if ignore_errors:
            flat = [x for x in flat if not _is_error_val(x)]
        else:
            for x in flat:
                if _is_error_val(x):
                    return x
        if fn in (1, 2, 3, 4, 5, 6, 9):
            return ExcelFunctions.SUBTOTAL(fn, flat)
        if fn == 14 and len(refs) >= 2:
            return ExcelFunctions.LARGE(refs[0], refs[1])
        if fn == 15 and len(refs) >= 2:
            return ExcelFunctions.SMALL(refs[0], refs[1])
        return "#VALUE!"

    @staticmethod
    def SUMIF(criteria_range: Any, criteria: Any, sum_range: Any = None) -> float:
        c_vals = _flatten_values(criteria_range)
        s_vals = _flatten_values(sum_range) if sum_range is not None else c_vals
        total = 0.0
        for c, s in zip(c_vals, s_vals):
            if matches_excel_criteria(c, criteria):
                n = _to_num(s)
                if n is not None:
                    total += n
        return total

    @staticmethod
    def SUMIFS(sum_range: Any, *criteria_pairs: Any) -> float:
        s_vals = _flatten_values(sum_range)
        if len(criteria_pairs) % 2 != 0:
            return 0.0
        total = 0.0
        num_pairs = len(criteria_pairs) // 2
        crit_ranges = [_flatten_values(criteria_pairs[i * 2]) for i in range(num_pairs)]
        crit_vals = [criteria_pairs[i * 2 + 1] for i in range(num_pairs)]

        for row_idx in range(len(s_vals)):
            match = True
            for r_idx in range(num_pairs):
                c_range = crit_ranges[r_idx]
                c_val = c_range[row_idx] if row_idx < len(c_range) else None
                if not matches_excel_criteria(c_val, crit_vals[r_idx]):
                    match = False
                    break
            if match:
                n = _to_num(s_vals[row_idx])
                if n is not None:
                    total += n
        return total

    @staticmethod
    def COUNTIF(criteria_range: Any, criteria: Any) -> int:
        c_vals = _flatten_values(criteria_range)
        return sum(1 for c in c_vals if matches_excel_criteria(c, criteria))

    @staticmethod
    def COUNTIFS(*criteria_pairs: Any) -> int:
        if len(criteria_pairs) % 2 != 0:
            return 0
        num_pairs = len(criteria_pairs) // 2
        crit_ranges = [_flatten_values(criteria_pairs[i * 2]) for i in range(num_pairs)]
        crit_vals = [criteria_pairs[i * 2 + 1] for i in range(num_pairs)]
        if not crit_ranges:
            return 0

        min_len = min(len(r) for r in crit_ranges)
        count = 0
        for row_idx in range(min_len):
            if all(matches_excel_criteria(crit_ranges[i][row_idx], crit_vals[i]) for i in range(num_pairs)):
                count += 1
        return count

    @staticmethod
    def AVERAGEIF(criteria_range: Any, criteria: Any, average_range: Any = None) -> Union[float, str]:
        c_vals = _flatten_values(criteria_range)
        a_vals = _flatten_values(average_range) if average_range is not None else c_vals
        total = 0.0
        count = 0
        for c, a in zip(c_vals, a_vals):
            if matches_excel_criteria(c, criteria):
                n = _to_num(a)
                if n is not None:
                    total += n
                    count += 1
        return (total / count) if count > 0 else "#DIV/0!"

    @staticmethod
    def AVERAGEIFS(average_range: Any, *criteria_pairs: Any) -> Union[float, str]:
        a_vals = _flatten_values(average_range)
        if len(criteria_pairs) % 2 != 0:
            return "#VALUE!"
        total = 0.0
        count = 0
        num_pairs = len(criteria_pairs) // 2
        crit_ranges = [_flatten_values(criteria_pairs[i * 2]) for i in range(num_pairs)]
        crit_vals = [criteria_pairs[i * 2 + 1] for i in range(num_pairs)]

        for row_idx in range(len(a_vals)):
            if all(
                row_idx < len(crit_ranges[i]) and matches_excel_criteria(crit_ranges[i][row_idx], crit_vals[i])
                for i in range(num_pairs)
            ):
                n = _to_num(a_vals[row_idx])
                if n is not None:
                    total += n
                    count += 1
        return (total / count) if count > 0 else "#DIV/0!"

    @staticmethod
    def MAXIFS(max_range: Any, *criteria_pairs: Any) -> float:
        m_vals = _flatten_values(max_range)
        if len(criteria_pairs) % 2 != 0:
            return 0.0
        num_pairs = len(criteria_pairs) // 2
        crit_ranges = [_flatten_values(criteria_pairs[i * 2]) for i in range(num_pairs)]
        crit_vals = [criteria_pairs[i * 2 + 1] for i in range(num_pairs)]
        best: Optional[float] = None
        for row_idx in range(len(m_vals)):
            if all(
                row_idx < len(crit_ranges[i]) and matches_excel_criteria(crit_ranges[i][row_idx], crit_vals[i])
                for i in range(num_pairs)
            ):
                n = _to_num(m_vals[row_idx])
                if n is not None and (best is None or n > best):
                    best = n
        return best if best is not None else 0.0

    @staticmethod
    def MINIFS(min_range: Any, *criteria_pairs: Any) -> float:
        m_vals = _flatten_values(min_range)
        if len(criteria_pairs) % 2 != 0:
            return 0.0
        num_pairs = len(criteria_pairs) // 2
        crit_ranges = [_flatten_values(criteria_pairs[i * 2]) for i in range(num_pairs)]
        crit_vals = [criteria_pairs[i * 2 + 1] for i in range(num_pairs)]
        best: Optional[float] = None
        for row_idx in range(len(m_vals)):
            if all(
                row_idx < len(crit_ranges[i]) and matches_excel_criteria(crit_ranges[i][row_idx], crit_vals[i])
                for i in range(num_pairs)
            ):
                n = _to_num(m_vals[row_idx])
                if n is not None and (best is None or n < best):
                    best = n
        return best if best is not None else 0.0

    @staticmethod
    def IF(condition: Any, value_if_true: Any, value_if_false: Any = False) -> Any:
        if isinstance(condition, list):
            c_mat = _to_2d(condition)
            if not c_mat:
                return []
            t_mat = _to_2d(value_if_true) if isinstance(value_if_true, list) else [[value_if_true]]
            f_mat = _to_2d(value_if_false) if isinstance(value_if_false, list) else [[value_if_false]]
            rows = max(len(c_mat), len(t_mat), len(f_mat))
            cols = max(
                max((len(r) for r in c_mat), default=0),
                max((len(r) for r in t_mat), default=0),
                max((len(r) for r in f_mat), default=0),
            )
            out: List[List[Any]] = []
            for r in range(rows):
                rc = c_mat[r] if r < len(c_mat) else c_mat[-1]
                rt = t_mat[r] if r < len(t_mat) else (t_mat[-1] if t_mat else [None])
                rf = f_mat[r] if r < len(f_mat) else (f_mat[-1] if f_mat else [None])
                out_row: List[Any] = []
                for c in range(cols):
                    vc = rc[c] if c < len(rc) else (rc[-1] if rc else None)
                    vt = rt[c] if c < len(rt) else (rt[-1] if rt else None)
                    vf = rf[c] if c < len(rf) else (rf[-1] if rf else None)
                    b, err = _excel_truthy(vc)
                    out_row.append(err if err is not None else (vt if b else vf))
                out.append(out_row)
            return out

        b, err = _excel_truthy(condition)
        if err is not None:
            return err
        return value_if_true if b else value_if_false

    @staticmethod
    def IFS(*pairs: Any) -> Any:
        if len(pairs) % 2 != 0:
            return "#N/A"
        for i in range(0, len(pairs), 2):
            b, err = _excel_truthy(pairs[i])
            if err is not None:
                return err
            if b:
                return pairs[i + 1]
        return "#N/A"

    @staticmethod
    def SWITCH(expression: Any, *args: Any) -> Any:
        if len(args) < 2:
            return "#VALUE!"
        has_default = (len(args) % 2 == 1)
        limit = len(args) - 1 if has_default else len(args)
        for i in range(0, limit, 2):
            cmp_res = _compare_lookup_order(expression, args[i])
            if cmp_res == 0 or expression == args[i]:
                return args[i + 1]
        return args[-1] if has_default else "#N/A"

    @staticmethod
    def CHOOSE(index_num: Any, *values: Any) -> Any:
        idx_num = _to_strict_num(index_num)
        if idx_num is None:
            return "#VALUE!"
        idx = int(math.floor(idx_num))
        if idx < 1 or idx > len(values):
            return "#VALUE!"
        return values[idx - 1]

    @staticmethod
    def _collect_logical_values(args: Tuple[Any, ...]) -> Union[List[bool], str]:
        vals: List[bool] = []
        for arg in args:
            if isinstance(arg, list):
                for item in _flatten_values(arg):
                    if _is_error_val(item):
                        return str(item)
                    if item is None or item == "":
                        continue
                    if isinstance(item, bool):
                        vals.append(item)
                    elif isinstance(item, (int, float)):
                        vals.append(item != 0)
                    # Non-boolean text strings inside ranges are ignored by Excel AND/OR
            else:
                b, err = _excel_truthy(arg)
                if err is not None:
                    return err
                assert b is not None
                vals.append(b)
        if not vals:
            return "#VALUE!"
        return vals

    @staticmethod
    def AND(*args: Any) -> Union[bool, str]:
        collected = ExcelFunctions._collect_logical_values(args)
        if isinstance(collected, str):
            return collected
        return all(collected)

    @staticmethod
    def OR(*args: Any) -> Union[bool, str]:
        collected = ExcelFunctions._collect_logical_values(args)
        if isinstance(collected, str):
            return collected
        return any(collected)

    @staticmethod
    def NOT(logical: Any) -> Union[bool, str]:
        b, err = _excel_truthy(logical)
        if err is not None:
            return err
        assert b is not None
        return not b

    @staticmethod
    def IFERROR(value: Any, value_if_error: Any) -> Any:
        if _is_error_val(value):
            return value_if_error
        return value

    @staticmethod
    def IFNA(value: Any, value_if_na: Any) -> Any:
        if value == "#N/A":
            return value_if_na
        return value

    @staticmethod
    def ISBLANK(value: Any) -> bool:
        v = _scalar_value(value) if isinstance(value, list) else value
        return v is None or v == ""

    @staticmethod
    def ISNUMBER(value: Any) -> bool:
        v = _scalar_value(value) if isinstance(value, list) else value
        return isinstance(v, (int, float, datetime.date, datetime.datetime)) and not isinstance(v, bool)

    @staticmethod
    def ISTEXT(value: Any) -> bool:
        v = _scalar_value(value) if isinstance(value, list) else value
        return isinstance(v, str) and not v.startswith("#")

    @staticmethod
    def ISERROR(value: Any) -> bool:
        v = _scalar_value(value) if isinstance(value, list) else value
        return _is_error_val(v)

    @staticmethod
    def ISNA(value: Any) -> bool:
        v = _scalar_value(value) if isinstance(value, list) else value
        return v == "#N/A"

    @staticmethod
    def _match_index(
        lookup_value: Any,
        l_vals: List[Any],
        match_mode: int = 0,
        search_mode: int = 1,
    ) -> Optional[int]:
        indices = list(range(len(l_vals)))
        if search_mode == -1:
            indices.reverse()

        for idx in indices:
            candidate = l_vals[idx]
            if match_mode == 2:
                if _match_wildcard(str(candidate if candidate is not None else ""), str(lookup_value)):
                    return idx
            else:
                cmp_res = _compare_lookup_order(candidate, lookup_value)
                if cmp_res == 0:
                    return idx

        if match_mode == -1:
            best_idx: Optional[int] = None
            best_val: Any = None
            for idx in indices:
                cand = l_vals[idx]
                cmp_res = _compare_lookup_order(cand, lookup_value)
                if cmp_res is not None and cmp_res <= 0:
                    if best_idx is None or _compare_lookup_order(cand, best_val) == 1:
                        best_idx = idx
                        best_val = cand
            return best_idx

        if match_mode == 1:
            best_idx = None
            best_val = None
            for idx in indices:
                cand = l_vals[idx]
                cmp_res = _compare_lookup_order(cand, lookup_value)
                if cmp_res is not None and cmp_res >= 0:
                    if best_idx is None or _compare_lookup_order(cand, best_val) == -1:
                        best_idx = idx
                        best_val = cand
            return best_idx

        return None

    @staticmethod
    def XLOOKUP(
        lookup_value: Any,
        lookup_array: Any,
        return_array: Any,
        if_not_found: Any = "#N/A",
        match_mode: int = 0,
        search_mode: int = 1,
    ) -> Any:
        l_vals = _flatten_values(lookup_array)
        idx = ExcelFunctions._match_index(
            lookup_value, l_vals, match_mode=int(_to_num(match_mode) or 0), search_mode=int(_to_num(search_mode) or 1)
        )
        if idx is None:
            return if_not_found

        r_mat = _to_2d(return_array)
        if len(r_mat) == len(l_vals):
            row = r_mat[idx]
            return row[0] if len(row) == 1 else row
        r_vals = _flatten_values(return_array)
        return r_vals[idx] if idx < len(r_vals) else None

    @staticmethod
    def XMATCH(
        lookup_value: Any,
        lookup_array: Any,
        match_mode: int = 0,
        search_mode: int = 1,
    ) -> Union[int, str]:
        l_vals = _flatten_values(lookup_array)
        idx = ExcelFunctions._match_index(
            lookup_value, l_vals, match_mode=int(_to_num(match_mode) or 0), search_mode=int(_to_num(search_mode) or 1)
        )
        return (idx + 1) if idx is not None else "#N/A"

    @staticmethod
    def VLOOKUP(lookup_value: Any, table_array: Any, col_index: int, range_lookup: bool = True) -> Any:
        mat = _to_2d(table_array)
        if not mat:
            return "#N/A"
        col_idx = int(_to_num(col_index) or 0) - 1
        if col_idx < 0:
            return "#VALUE!"
        mode = -1 if bool(range_lookup) else 2
        first_col = [row[0] if row else None for row in mat]
        if not bool(range_lookup):
            idx = ExcelFunctions._match_index(lookup_value, first_col, match_mode=0)
            if idx is None and isinstance(lookup_value, str) and any(ch in lookup_value for ch in ("*", "?")):
                idx = ExcelFunctions._match_index(lookup_value, first_col, match_mode=2)
        else:
            idx = ExcelFunctions._match_index(lookup_value, first_col, match_mode=mode)
        if idx is None:
            return "#N/A"
        row = mat[idx]
        return row[col_idx] if col_idx < len(row) else "#REF!"

    @staticmethod
    def HLOOKUP(lookup_value: Any, table_array: Any, row_index: int, range_lookup: bool = True) -> Any:
        mat = _to_2d(table_array)
        if not mat or not mat[0]:
            return "#N/A"
        r_idx = int(_to_num(row_index) or 0) - 1
        if r_idx < 0:
            return "#VALUE!"
        if r_idx >= len(mat):
            return "#REF!"
        header_row = mat[0]
        if not bool(range_lookup):
            idx = ExcelFunctions._match_index(lookup_value, header_row, match_mode=0)
            if idx is None and isinstance(lookup_value, str) and any(ch in lookup_value for ch in ("*", "?")):
                idx = ExcelFunctions._match_index(lookup_value, header_row, match_mode=2)
        else:
            idx = ExcelFunctions._match_index(lookup_value, header_row, match_mode=-1)
        if idx is None:
            return "#N/A"
        return mat[r_idx][idx] if idx < len(mat[r_idx]) else "#REF!"

    @staticmethod
    def INDEX(array: Any, row_num: Any, col_num: Any = 1) -> Any:
        mat = _to_2d(array)
        if not mat:
            return "#REF!"
        if _is_error_val(row_num):
            return str(row_num)
        if _is_error_val(col_num):
            return str(col_num)
        r_num = _to_num(row_num)
        c_num = _to_num(col_num)
        if r_num is None or c_num is None:
            return "#VALUE!"
        rn, cn = int(r_num), int(c_num)
        if rn < 0 or cn < 0:
            return "#VALUE!"
        if rn == 0 and cn == 0:
            return mat
        if rn == 0:
            c = cn - 1
            if c < 0 or c >= len(mat[0]):
                return "#REF!"
            return [[row[c]] for row in mat]
        if cn == 0:
            r = rn - 1
            if r < 0 or r >= len(mat):
                return "#REF!"
            return [list(mat[r])]
        r = rn - 1
        c = cn - 1
        # Handle 1D row vector passed as single row e.g. INDEX(A1:E1, 3)
        if len(mat) == 1 and c == 0 and 1 <= r < len(mat[0]):
            return mat[0][r]
        if 0 <= r < len(mat) and 0 <= c < len(mat[r]):
            return mat[r][c]
        return "#REF!"

    @staticmethod
    def MATCH(lookup_value: Any, lookup_array: Any, match_type: int = 0) -> Union[int, str]:
        l_vals = _flatten_values(lookup_array)
        mt = int(_to_num(match_type) or 0)
        if mt == 0:
            idx = ExcelFunctions._match_index(lookup_value, l_vals, match_mode=0)
            if idx is None and isinstance(lookup_value, str) and any(ch in lookup_value for ch in ("*", "?")):
                idx = ExcelFunctions._match_index(lookup_value, l_vals, match_mode=2)
            return (idx + 1) if idx is not None else "#N/A"
        if mt == 1:
            idx = ExcelFunctions._match_index(lookup_value, l_vals, match_mode=-1)
            return (idx + 1) if idx is not None else "#N/A"
        if mt == -1:
            idx = ExcelFunctions._match_index(lookup_value, l_vals, match_mode=1)
            return (idx + 1) if idx is not None else "#N/A"
        return "#N/A"

    @staticmethod
    def HYPERLINK(link_location: Any, friendly_name: Any = None) -> str:
        if friendly_name is not None and str(friendly_name) != "":
            return str(friendly_name)
        return str(link_location if link_location is not None else "")

    @staticmethod
    def TEXTJOIN(delimiter: str, ignore_empty: bool, *text_args: Any) -> str:
        delim = str(delimiter)
        flat = _flatten_values(text_args)
        items = []
        for x in flat:
            s = str(x) if x is not None else ""
            if ignore_empty and not s:
                continue
            items.append(s)
        return delim.join(items)

    @staticmethod
    def CONCATENATE(*args: Any) -> str:
        return "".join(str(x) if x is not None else "" for x in _flatten_values(args))

    @staticmethod
    def CONCAT(*args: Any) -> str:
        return ExcelFunctions.CONCATENATE(*args)

    @staticmethod
    def TRIM(text: Any) -> str:
        return " ".join(str(text if text is not None else "").split())

    @staticmethod
    def CLEAN(text: Any) -> str:
        return "".join(ch for ch in str(text if text is not None else "") if ord(ch) >= 32)

    @staticmethod
    def UPPER(text: Any) -> str:
        return str(text if text is not None else "").upper()

    @staticmethod
    def LOWER(text: Any) -> str:
        return str(text if text is not None else "").lower()

    @staticmethod
    def PROPER(text: Any) -> str:
        return str(text if text is not None else "").title()

    @staticmethod
    def EXACT(text1: Any, text2: Any) -> bool:
        return str(text1 if text1 is not None else "") == str(text2 if text2 is not None else "")

    @staticmethod
    def CHAR(number: Any) -> str:
        """Return single character corresponding to ASCII/ANSI code 1..255."""
        if _is_error_val(number):
            return str(number)
        n = _to_num(number)
        if n is None:
            return "#VALUE!"
        code = int(n)
        if code < 1 or code > 255:
            return "#VALUE!"
        return chr(code)

    @staticmethod
    def LEN(text: Any) -> int:
        return len(str(text if text is not None else ""))

    @staticmethod
    def LEFT(text: Any, num_chars: Any = 1) -> str:
        n = max(0, int(_to_num(num_chars) or 0))
        return str(text if text is not None else "")[:n]

    @staticmethod
    def RIGHT(text: Any, num_chars: Any = 1) -> str:
        n = max(0, int(_to_num(num_chars) or 0))
        if n == 0:
            return ""
        return str(text if text is not None else "")[-n:]

    @staticmethod
    def MID(text: Any, start_num: Any, num_chars: Any) -> Union[str, str]:
        start = int(_to_num(start_num) or 0)
        count = int(_to_num(num_chars) or 0)
        if start < 1 or count < 0:
            return "#VALUE!"
        s = str(text if text is not None else "")
        return s[start - 1 : start - 1 + count]

    @staticmethod
    def SUBSTITUTE(text: Any, old_text: Any, new_text: Any, instance_num: Any = None) -> str:
        s = str(text if text is not None else "")
        old = str(old_text if old_text is not None else "")
        new = str(new_text if new_text is not None else "")
        if not old:
            return s
        if instance_num is None:
            return s.replace(old, new)
        target_idx = int(_to_num(instance_num) or 0)
        if target_idx < 1:
            return "#VALUE!"
        parts = s.split(old)
        if len(parts) <= target_idx:
            return s
        return old.join(parts[:target_idx]) + new + old.join(parts[target_idx:])

    @staticmethod
    def TEXTBEFORE(text: Any, delimiter: Any, instance_num: Any = 1, match_mode: Any = 0) -> str:
        s = str(text if text is not None else "")
        d = str(delimiter if delimiter is not None else "")
        inst_num = _to_num(instance_num)
        if inst_num is None:
            return "#VALUE!"
        inst = int(inst_num)
        if inst == 0:
            return "#VALUE!"
        if not d:
            return "" if inst > 0 else s
        mm_num = _to_num(match_mode)
        mm = int(mm_num) if mm_num is not None else 0
        cmp_s = s.lower() if mm == 1 else s
        cmp_d = d.lower() if mm == 1 else d
        positions: List[int] = []
        start = 0
        while True:
            idx = cmp_s.find(cmp_d, start)
            if idx == -1:
                break
            positions.append(idx)
            start = idx + max(1, len(d))
        if not positions:
            return "#N/A"
        target = positions[inst - 1] if inst > 0 and inst <= len(positions) else (positions[inst] if inst < 0 and abs(inst) <= len(positions) else None)
        return s[:target] if target is not None else "#N/A"

    @staticmethod
    def TEXTAFTER(text: Any, delimiter: Any, instance_num: Any = 1, match_mode: Any = 0) -> str:
        s = str(text if text is not None else "")
        d = str(delimiter if delimiter is not None else "")
        inst_num = _to_num(instance_num)
        if inst_num is None:
            return "#VALUE!"
        inst = int(inst_num)
        if inst == 0:
            return "#VALUE!"
        if not d:
            return s if inst > 0 else ""
        mm_num = _to_num(match_mode)
        mm = int(mm_num) if mm_num is not None else 0
        cmp_s = s.lower() if mm == 1 else s
        cmp_d = d.lower() if mm == 1 else d
        positions: List[int] = []
        start = 0
        while True:
            idx = cmp_s.find(cmp_d, start)
            if idx == -1:
                break
            positions.append(idx)
            start = idx + max(1, len(d))
        if not positions:
            return "#N/A"
        target = positions[inst - 1] if inst > 0 and inst <= len(positions) else (positions[inst] if inst < 0 and abs(inst) <= len(positions) else None)
        return s[target + len(d):] if target is not None else "#N/A"

    @staticmethod
    def TEXTSPLIT(text: Any, col_delimiter: Any = None, row_delimiter: Any = None, ignore_empty: bool = False) -> List[List[str]]:
        s = str(text if text is not None else "")
        rows_raw = s.split(str(row_delimiter)) if row_delimiter else [s]
        matrix: List[List[str]] = []
        for r_raw in rows_raw:
            if ignore_empty and not r_raw:
                continue
            cols = r_raw.split(str(col_delimiter)) if col_delimiter else [r_raw]
            if ignore_empty:
                cols = [c for c in cols if c]
            matrix.append(cols)
        return _to_2d(matrix) if matrix else [[""]]

    @staticmethod
    def TEXT(value: Any, format_text: Any) -> str:
        fmt = str(format_text or "").strip()
        dt = _to_date(value)
        if isinstance(value, (datetime.date, datetime.datetime)) or (
            dt is not None and any(tok in fmt.lower() for tok in ("yyyy", "mm", "dd", "yy"))
        ):
            assert dt is not None
            out = fmt
            out = re.sub("yyyy", f"{dt.year:04d}", out, flags=re.IGNORECASE)
            out = re.sub("yy", f"{dt.year % 100:02d}", out, flags=re.IGNORECASE)
            out = re.sub("mm", f"{dt.month:02d}", out, flags=re.IGNORECASE)
            out = re.sub("dd", f"{dt.day:02d}", out, flags=re.IGNORECASE)
            return out
        n = _to_strict_num(value)
        if n is None:
            return str(value if value is not None else "")
        if "%" in fmt:
            dec = len(fmt.split(".")[1].rstrip("%")) if "." in fmt else 0
            return f"{n * 100:.{dec}f}%"
        dec = len(fmt.split(".")[1]) if "." in fmt else 0
        if "," in fmt:
            return f"{n:,.{dec}f}"
        if "0" in fmt:
            return f"{n:.{dec}f}"
        return str(n)

    @staticmethod
    def NUMBERVALUE(text: Any, decimal_separator: str = ".", group_separator: str = ",") -> Union[float, str]:
        if isinstance(text, (int, float)) and not isinstance(text, bool):
            return float(text)
        s = str(text if text is not None else "").strip()
        if not s:
            return "#VALUE!"
        if group_separator:
            s = s.replace(str(group_separator), "")
        if decimal_separator and decimal_separator != ".":
            s = s.replace(str(decimal_separator), ".")
        pct = 0
        while s.endswith("%"):
            pct += 1
            s = s[:-1]
        try:
            val = float(s.replace(" ", ""))
            for _ in range(pct):
                val /= 100.0
            return val
        except ValueError:
            return "#VALUE!"

    @staticmethod
    def FILTER(array: Any, include: Any, if_empty: Any = "#CALC!") -> Any:
        mat = _to_2d(array)
        inc_vals = _flatten_values(include)
        if not mat:
            return if_empty
        if len(mat) == 1 and len(inc_vals) == len(mat[0]) and len(inc_vals) > 1:
            filtered_cols = [cell for cell, flag in zip(mat[0], inc_vals) if bool(flag)]
            return [filtered_cols] if filtered_cols else if_empty
        filtered = [row for row, flag in zip(mat, inc_vals) if bool(flag)]
        return filtered if filtered else if_empty

    @staticmethod
    def UNIQUE(array: Any, by_col: bool = False, exactly_once: bool = False) -> Any:
        mat = _to_2d(array)
        if not mat:
            return []
        if by_col:
            cols = list(zip(*mat))
            counts: Dict[Tuple[Any, ...], int] = {}
            for col in cols:
                key = tuple(col)
                counts[key] = counts.get(key, 0) + 1
            kept = [
                col for i, col in enumerate(cols)
                if (counts[tuple(col)] == 1 if exactly_once else tuple(col) not in [tuple(c) for c in cols[:i]])
            ]
            return [list(r) for r in zip(*kept)] if kept else []
        seen: Dict[Tuple[Any, ...], int] = {}
        for row in mat:
            key = tuple(row)
            seen[key] = seen.get(key, 0) + 1
        out: List[List[Any]] = []
        emitted: Set[Tuple[Any, ...]] = set()
        for row in mat:
            key = tuple(row)
            if exactly_once:
                if seen[key] == 1:
                    out.append(list(row))
            elif key not in emitted:
                emitted.add(key)
                out.append(list(row))
        return out

    @staticmethod
    def _sort_key_val(v: Any) -> Tuple[int, Any]:
        if v is None or v == "":
            return (3, "")
        n = _to_strict_num(v)
        if n is not None:
            return (0, n)
        if isinstance(v, bool):
            return (2, int(v))
        return (1, str(v).lower())

    @staticmethod
    def SORT(array: Any, sort_index: Any = 1, sort_order: Any = 1, by_col: bool = False) -> Any:
        mat = _to_2d(array)
        if not mat:
            return []
        si_num = _to_num(sort_index)
        so_num = _to_num(sort_order)
        if si_num is None or so_num is None:
            return "#VALUE!"
        si = int(si_num)
        so = int(so_num)
        if si < 1 or so == 0:
            return "#VALUE!"
        idx = si - 1
        reverse = so < 0
        if by_col:
            cols = [list(c) for c in zip(*mat)]
            cols.sort(key=lambda c: ExcelFunctions._sort_key_val(c[idx] if idx < len(c) else None), reverse=reverse)
            return [list(r) for r in zip(*cols)]
        return sorted(mat, key=lambda r: ExcelFunctions._sort_key_val(r[idx] if idx < len(r) else None), reverse=reverse)

    @staticmethod
    def SORTBY(array: Any, *by_pairs: Any) -> Any:
        mat = _to_2d(array)
        if not mat or not by_pairs:
            return mat
        rows_idx = list(range(len(mat)))
        pairs: List[Tuple[List[Any], int]] = []
        i = 0
        while i < len(by_pairs):
            by_arr = _flatten_values(by_pairs[i])
            order = int(_to_num(by_pairs[i + 1]) or 1) if i + 1 < len(by_pairs) else 1
            pairs.append((by_arr, order))
            i += 2

        for by_arr, order in reversed(pairs):
            rows_idx.sort(
                key=lambda r_i: ExcelFunctions._sort_key_val(by_arr[r_i] if r_i < len(by_arr) else None),
                reverse=(order < 0),
            )
        return [mat[r_i] for r_i in rows_idx]

    @staticmethod
    def SEQUENCE(rows: Any, columns: Any = 1, start: Any = 1, step: Any = 1) -> Union[List[List[float]], str]:
        r_num = _to_num(rows)
        c_num = _to_num(columns)
        st = _to_num(start)
        sp = _to_num(step)
        if r_num is None or c_num is None or st is None or sp is None:
            return "#VALUE!"
        r_cnt = int(r_num)
        c_cnt = int(c_num)
        if r_cnt < 0 or c_cnt < 0:
            return "#VALUE!"
        if r_cnt == 0 or c_cnt == 0:
            return "#CALC!"
        if r_cnt * c_cnt > _MAX_SEQUENCE_CELLS:
            return "#NUM!"
        out: List[List[float]] = []
        cur = float(st)
        for _ in range(r_cnt):
            row: List[float] = []
            for _ in range(c_cnt):
                row.append(int(cur) if cur.is_integer() else cur)
                cur += float(sp)
            out.append(row)
        return out

    @staticmethod
    def CHOOSECOLS(array: Any, *col_nums: Any) -> Union[List[List[Any]], str]:
        mat = _to_2d(array)
        if not mat or not col_nums:
            return "#VALUE!"
        ncols = len(mat[0])
        indices: List[int] = []
        for cn in col_nums:
            ci = int(_to_num(cn) or 0)
            if ci == 0 or abs(ci) > ncols:
                return "#VALUE!"
            indices.append(ci - 1 if ci > 0 else ncols + ci)
        return [[row[i] for i in indices] for row in mat]

    @staticmethod
    def CHOOSEROWS(array: Any, *row_nums: Any) -> Union[List[List[Any]], str]:
        mat = _to_2d(array)
        if not mat or not row_nums:
            return "#VALUE!"
        nrows = len(mat)
        indices: List[int] = []
        for rn in row_nums:
            ri = int(_to_num(rn) or 0)
            if ri == 0 or abs(ri) > nrows:
                return "#VALUE!"
            indices.append(ri - 1 if ri > 0 else nrows + ri)
        return [list(mat[i]) for i in indices]

    @staticmethod
    def TOCOL(array: Any, ignore: Any = 0) -> List[List[Any]]:
        ig = int(_to_num(ignore) or 0)
        vals = _flatten_values(array)
        kept = []
        for v in vals:
            if ig in (1, 3) and (v is None or v == ""):
                continue
            if ig in (2, 3) and _is_error_val(v):
                continue
            kept.append([v])
        return kept

    @staticmethod
    def TOROW(array: Any, ignore: Any = 0) -> List[List[Any]]:
        col = ExcelFunctions.TOCOL(array, ignore)
        return [[row[0] for row in col]]

    @staticmethod
    def VSTACK(*arrays: Any) -> List[List[Any]]:
        mats = [_to_2d(a) for a in arrays]
        width = max((len(r) for m in mats for r in m), default=0)
        out: List[List[Any]] = []
        for m in mats:
            for r in m:
                out.append(list(r) + ["#N/A"] * (width - len(r)))
        return out

    @staticmethod
    def HSTACK(*arrays: Any) -> List[List[Any]]:
        mats = [_to_2d(a) for a in arrays]
        height = max((len(m) for m in mats), default=0)
        widths = [max((len(r) for r in m), default=0) for m in mats]
        out: List[List[Any]] = []
        for r_idx in range(height):
            row: List[Any] = []
            for m, w in zip(mats, widths):
                if r_idx < len(m):
                    row.extend(list(m[r_idx]) + ["#N/A"] * (w - len(m[r_idx])))
                else:
                    row.extend(["#N/A"] * w)
            out.append(row)
        return out

    @staticmethod
    def WRAPROWS(vector: Any, wrap_count: Any, pad_with: Any = "#N/A") -> Union[List[List[Any]], str]:
        wc = int(_to_num(wrap_count) or 0)
        if wc < 1:
            return "#VALUE!"
        vals = _flatten_values(vector)
        out: List[List[Any]] = []
        for i in range(0, len(vals), wc):
            chunk = list(vals[i : i + wc])
            if len(chunk) < wc:
                chunk.extend([pad_with] * (wc - len(chunk)))
            out.append(chunk)
        return out

    @staticmethod
    def WRAPCOLS(vector: Any, wrap_count: Any, pad_with: Any = "#N/A") -> Union[List[List[Any]], str]:
        rows_mat = ExcelFunctions.WRAPROWS(vector, wrap_count, pad_with=pad_with)
        if not isinstance(rows_mat, list):
            return rows_mat
        return [list(r) for r in zip(*rows_mat)] if rows_mat else []

    @staticmethod
    def TAKE(array: Any, rows: Any = None, columns: Any = None) -> Any:
        mat = _to_2d(array)
        if not mat:
            return []
        if rows is not None:
            r = int(_to_num(rows) or 0)
            mat = mat[:r] if r >= 0 else mat[r:]
        if columns is not None and mat:
            c = int(_to_num(columns) or 0)
            mat = [row[:c] if c >= 0 else row[c:] for row in mat]
        return mat

    @staticmethod
    def DROP(array: Any, rows: Any = None, columns: Any = None) -> Any:
        mat = _to_2d(array)
        if not mat:
            return []
        if rows is not None:
            r = int(_to_num(rows) or 0)
            mat = mat[r:] if r >= 0 else mat[: len(mat) + r]
        if columns is not None and mat:
            c = int(_to_num(columns) or 0)
            mat = [row[c:] if c >= 0 else row[: len(row) + c] for row in mat]
        return mat

    @staticmethod
    def DATE(year: Any, month: Any, day: Any) -> Union[datetime.date, str]:
        try:
            y_n = _to_num(year)
            m_n = _to_num(month)
            d_n = _to_num(day)
            if y_n is None or m_n is None or d_n is None:
                return "#VALUE!"
            y, m, d = int(y_n), int(m_n), int(d_n)
            base = _add_months(datetime.date(y, 1, 1), m - 1)
            return base + datetime.timedelta(days=d - 1)
        except Exception:
            return "#VALUE!"

    @staticmethod
    def YEAR(val: Any) -> Union[int, str]:
        d = _to_date(val)
        return d.year if d else "#VALUE!"

    @staticmethod
    def MONTH(val: Any) -> Union[int, str]:
        d = _to_date(val)
        return d.month if d else "#VALUE!"

    @staticmethod
    def DAY(val: Any) -> Union[int, str]:
        d = _to_date(val)
        return d.day if d else "#VALUE!"

    @staticmethod
    def TODAY() -> datetime.date:
        return datetime.date.today()

    @staticmethod
    def NOW() -> datetime.datetime:
        return datetime.datetime.now()

    @staticmethod
    def EOMONTH(start_date: Any, months: Any) -> Union[datetime.date, str]:
        sd = _to_date(start_date)
        if sd is None:
            return "#VALUE!"
        m = int(_to_num(months) or 0)
        shifted = _add_months(sd, m)
        last_day = calendar.monthrange(shifted.year, shifted.month)[1]
        return datetime.date(shifted.year, shifted.month, last_day)

    @staticmethod
    def EDATE(start_date: Any, months: Any) -> Union[datetime.date, str]:
        sd = _to_date(start_date)
        if sd is None:
            return "#VALUE!"
        m = int(_to_num(months) or 0)
        return _add_months(sd, m)

    @staticmethod
    def DATEDIF(start_date: Any, end_date: Any, unit: Any) -> Union[int, str]:
        d1 = _to_date(start_date)
        d2 = _to_date(end_date)
        if d1 is None or d2 is None:
            return "#VALUE!"
        if d1 > d2:
            return "#NUM!"
        u = str(unit or "").strip().upper()
        if u == "D":
            return (d2 - d1).days
        if u == "Y":
            return (d2.year - d1.year) - (1 if (d2.month, d2.day) < (d1.month, d1.day) else 0)
        if u == "M":
            return (d2.year - d1.year) * 12 + (d2.month - d1.month) - (1 if d2.day < d1.day else 0)
        if u == "YM":
            months = (d2.year - d1.year) * 12 + (d2.month - d1.month) - (1 if d2.day < d1.day else 0)
            return months % 12
        if u == "MD":
            if d2.day >= d1.day:
                return d2.day - d1.day
            prev_m = _add_months(d2.replace(day=1), -1)
            prev_len = calendar.monthrange(prev_m.year, prev_m.month)[1]
            return (prev_len - d1.day) + d2.day
        if u == "YD":
            anniv_year = d2.year if (d2.month, d2.day) >= (d1.month, d1.day) else d2.year - 1
            max_day = calendar.monthrange(anniv_year, d1.month)[1]
            return (d2 - datetime.date(anniv_year, d1.month, min(d1.day, max_day))).days
        return "#NUM!"

    @staticmethod
    def NETWORKDAYS_INTL(
        start_date: Any, end_date: Any, weekend: Any = 1, holidays: Any = None
    ) -> Union[int, str]:
        d1 = _to_date(start_date)
        d2 = _to_date(end_date)
        if d1 is None or d2 is None:
            return "#VALUE!"
        wk_set = _parse_weekend_set(weekend)
        hol_set: Set[datetime.date] = set()
        if holidays is not None:
            for h in _flatten_values(holidays):
                hd = _to_date(h)
                if hd is not None:
                    hol_set.add(hd)
        sign = 1 if d1 <= d2 else -1
        lo, hi = (d1, d2) if d1 <= d2 else (d2, d1)
        cur = lo
        days = 0
        while cur <= hi:
            if cur.weekday() not in wk_set and cur not in hol_set:
                days += 1
            cur += datetime.timedelta(days=1)
        return days * sign

    NETWORKDAYS = NETWORKDAYS_INTL

    @staticmethod
    def WORKDAY_INTL(
        start_date: Any, days: Any, weekend: Any = 1, holidays: Any = None
    ) -> Union[datetime.date, str]:
        d1 = _to_date(start_date)
        n_days = _to_strict_num(days)
        if d1 is None or n_days is None:
            return "#VALUE!"
        target = int(n_days)
        if target == 0:
            return d1
        wk_set = _parse_weekend_set(weekend)
        if len(wk_set) >= 7:
            return "#VALUE!"
        hol_set: Set[datetime.date] = set()
        if holidays is not None:
            for h in _flatten_values(holidays):
                hd = _to_date(h)
                if hd is not None:
                    hol_set.add(hd)
        step = 1 if target > 0 else -1
        rem = abs(target)
        cur = d1
        try:
            while rem > 0:
                cur += datetime.timedelta(days=step)
                if cur.weekday() not in wk_set and cur not in hol_set:
                    rem -= 1
        except OverflowError:
            return "#NUM!"
        return cur

    WORKDAY = WORKDAY_INTL

    @staticmethod
    def PMT(rate: Any, nper: Any, pv: Any, fv: Any = 0.0, ptype: Any = 0) -> Union[float, str]:
        r = _to_strict_num(rate)
        n = _to_strict_num(nper)
        p = _to_strict_num(pv)
        f = _to_strict_num(fv) or 0.0
        t = int(_to_num(ptype) or 0)
        if r is None or n is None or p is None or n == 0:
            return "#VALUE!" if (r is None or n is None or p is None) else "#DIV/0!"
        if r == 0:
            return -(p + f) / n
        factor = (1.0 + r) ** n
        return -((p * factor + f) * r) / ((1.0 + r * t) * (factor - 1.0))

    @staticmethod
    def FV(rate: Any, nper: Any, pmt: Any, pv: Any = 0.0, ptype: Any = 0) -> Union[float, str]:
        r = _to_strict_num(rate)
        n = _to_strict_num(nper)
        pm = _to_strict_num(pmt)
        p = _to_strict_num(pv) or 0.0
        t = int(_to_num(ptype) or 0)
        if r is None or n is None or pm is None:
            return "#VALUE!"
        if r == 0:
            return -(p + pm * n)
        factor = (1.0 + r) ** n
        return -(p * factor + pm * (1.0 + r * t) * (factor - 1.0) / r)

    @staticmethod
    def PV(rate: Any, nper: Any, pmt: Any, fv: Any = 0.0, ptype: Any = 0) -> Union[float, str]:
        r = _to_strict_num(rate)
        n = _to_strict_num(nper)
        pm = _to_strict_num(pmt)
        f = _to_strict_num(fv) or 0.0
        t = int(_to_num(ptype) or 0)
        if r is None or n is None or pm is None:
            return "#VALUE!"
        if r == 0:
            return -(f + pm * n)
        factor = (1.0 + r) ** n
        return -(f + pm * (1.0 + r * t) * (factor - 1.0) / r) / factor

    @staticmethod
    def NPV(rate: Any, *values: Any) -> Union[float, str]:
        r = _to_strict_num(rate)
        if r is None or r <= -1.0:
            return "#VALUE!"
        cfs = [n for x in _flatten_values(values) if (n := _to_strict_num(x)) is not None]
        return sum(cf / ((1.0 + r) ** idx) for idx, cf in enumerate(cfs, start=1))

    @staticmethod
    def IRR(values: Any, guess: Any = 0.1) -> Union[float, str]:
        cfs = [n for x in _flatten_values(values) if (n := _to_strict_num(x)) is not None]
        if not cfs or not (any(c > 0 for c in cfs) and any(c < 0 for c in cfs)):
            return "#NUM!"
        r = _to_strict_num(guess) or 0.1
        for _ in range(100):
            if r <= -0.999999:
                break
            f_val = sum(cf / ((1.0 + r) ** i) for i, cf in enumerate(cfs))
            df_val = sum(-i * cf / ((1.0 + r) ** (i + 1)) for i, cf in enumerate(cfs) if i > 0)
            if abs(f_val) < 1e-10:
                return r
            if abs(df_val) < 1e-12:
                break
            r = r - f_val / df_val

        # Bisection fallback
        lo, hi = -0.99, 5.0
        f_lo = sum(cf / ((1.0 + lo) ** i) for i, cf in enumerate(cfs))
        f_hi = sum(cf / ((1.0 + hi) ** i) for i, cf in enumerate(cfs))
        if f_lo * f_hi > 0:
            return "#NUM!"
        for _ in range(120):
            mid = 0.5 * (lo + hi)
            f_mid = sum(cf / ((1.0 + mid) ** i) for i, cf in enumerate(cfs))
            if abs(f_mid) < 1e-10:
                return mid
            if f_lo * f_mid <= 0:
                hi = mid
            else:
                lo, f_lo = mid, f_mid
        return 0.5 * (lo + hi)

    @staticmethod
    def XIRR(values: Any, dates: Any, guess: Any = 0.1) -> Union[float, str]:
        raw_v = _flatten_values(values)
        raw_d = _flatten_values(dates)
        if len(raw_v) != len(raw_d) or not raw_v:
            return "#VALUE!"
        pairs: List[Tuple[float, float]] = []
        d0: Optional[datetime.date] = None
        for v, d in zip(raw_v, raw_d):
            vn = _to_strict_num(v)
            dd = _to_date(d)
            if vn is None or dd is None:
                return "#VALUE!"
            if d0 is None:
                d0 = dd
            pairs.append((vn, (dd - d0).days / 365.0))
        if not (any(v > 0 for v, _ in pairs) and any(v < 0 for v, _ in pairs)):
            return "#NUM!"

        def _xnpv(rate: float) -> float:
            return sum(v / ((1.0 + rate) ** t) for v, t in pairs)

        r = _to_strict_num(guess) or 0.1
        for _ in range(100):
            if r <= -0.999999:
                break
            fv = _xnpv(r)
            if abs(fv) < 1e-10:
                return r
            df = sum(-t * v / ((1.0 + r) ** (t + 1.0)) for v, t in pairs if t != 0)
            if abs(df) < 1e-12:
                break
            r = r - fv / df

        lo, hi = -0.99, 5.0
        f_lo, f_hi = _xnpv(lo), _xnpv(hi)
        if f_lo * f_hi > 0:
            return "#NUM!"
        for _ in range(120):
            mid = 0.5 * (lo + hi)
            fm = _xnpv(mid)
            if abs(fm) < 1e-10:
                return mid
            if f_lo * fm <= 0:
                hi = mid
            else:
                lo, f_lo = mid, fm
        return 0.5 * (lo + hi)
