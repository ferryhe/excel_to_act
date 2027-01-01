"""Certify selector coordinates using exact binary64 affine expressions."""
from fractions import Fraction
from functools import cache
import math
import operator

_COMPARE = {"==": operator.eq, "=": operator.eq, "!=": operator.ne, "<>": operator.ne,
            "<": operator.lt, ">": operator.gt, "<=": operator.le, ">=": operator.ge}
_ARITHMETIC = {"+": operator.add, "-": operator.sub, "*": operator.mul, "/": operator.truediv,
               "MIN": min, "MAX": max}


def quotient_proof(lower, upper, sizes, minor, tables, steps):
    major = "S" if minor == "P" else "P"
    stride = sizes[minor]
    ends = (min(stride - 1, upper - lower), (upper - lower) // stride)
    digits = {minor: (1, 1, 0), major: (1, 0, 1), None: (1, 0, 0)}

    def extrema(form):
        base, *coefficients = form
        delta = [n * abs(coefficient) for n, coefficient in zip(ends, coefficients, strict=True)]
        return (base - sum(d for d, c in zip(delta, coefficients, strict=True) if c < 0),
                base + sum(d for d, c in zip(delta, coefficients, strict=True) if c > 0))

    def exact(form):
        denominators = tuple(Fraction(item).denominator for item in form)
        if any(d & (d - 1) for d in denominators):
            return None
        denominator = max(denominators)
        # All values at this scale, including intermediate negative offsets, must be exact.
        if max(map(abs, extrema(form))) * denominator > 2**53 or denominator > 2**1074:
            return None
        return form

    @cache
    def affine(node):
        op, *args = node
        if op == "input":
            return (lower, 1, stride)
        if op == "literal":
            if type(args[0]) in (int, float) and math.isfinite(args[0]):
                return (Fraction(args[0]), 0, 0)
            return None
        if op == "slot":
            return affine(steps[args[0]][1])
        if op == "INDEX":
            return affine_index(node)
        if op == "negate":
            if (value := affine(args[0])) is not None:
                return exact(tuple(-entry for entry in value))
            return None
        if op not in {"+", "-", "*", "/", "checked_div", "MOD", "checked_mod"}:
            return None
        left, right = map(affine, args[:2])
        if left is None or right is None:
            return None
        if op in {"+", "-"}:
            combine = operator.add if op == "+" else operator.sub
            return exact(tuple(map(combine, left, right)))
        if op == "*" and left[1:] == (0, 0):
            left, right = right, left
        if right[1:] != (0, 0):
            return None
        factor = right[0]
        if op == "*":
            return exact(tuple(entry * factor for entry in left))
        if op in {"/", "checked_div"} and factor:
            return exact(tuple(Fraction(entry) / factor for entry in left))
        if (op in {"MOD", "checked_mod"} and factor > 0 and all(Fraction(x).denominator == 1 for x in (*left, factor))
                and left[2] % factor == 0):
            base = left[0] % factor
            form = (base, left[1], 0)
            low, high = extrema(form)
            if low >= 0 and high < factor:
                return exact(form)
        return None

    def affine_index(node):
        _, name, row, *column = node
        table = tables[name]
        if len(table[0]) == 1 and not column:
            subscript, value, length = affine(row), lambda i: table[i][0], len(table)
        elif len(table) == 1 and column and affine(row) == (1, 0, 0):
            subscript, value, length = affine(column[0]), lambda i: table[0][i], len(table[0])
        else:
            return None
        if subscript is None:
            return None
        low, high = extrema(subscript)
        if not 1 <= low <= high < length + 1:
            return None
        base, r, q = subscript
        first = int(base) - 1
        if (r, q) == (0, 0):
            return Fraction(value(first)), 0, 0
        if (r, q) == (1, stride):
            count = upper - lower + 1
        elif (r, q) == (1, 0):
            count = ends[0] + 1
        elif (r, q) == (0, 1):
            count = ends[1] + 1
        else:
            return None
        minor_match = major_match = True
        quotient_divisor = stride if r else 1
        for j in range(count):
            actual = value(first + j)
            minor_match &= actual == (j % stride + 1 if r else 1)
            major_match &= actual == (j // quotient_divisor + 1 if q else 1)
            if not (minor_match or major_match):
                return None
        if minor_match and (r == 1 or ends[0] == 0):
            return digits[minor]
        if major_match and (q != 0 or ends[1] == 0):
            return digits[major]
        return None

    @cache
    def table_bounds(name):
        table = tables[name]
        return min(map(min, table)), max(map(max, table))

    @cache
    def bounds(node):
        if (form := affine(node)) is not None:
            return tuple(map(float, extrema(form)))
        op, *args = node
        if op == "slot":
            return bounds(steps[args[0]][1])
        if op == "INDEX" and bounded_index(node):
            return table_bounds(args[0])
        if op == "IF":
            condition = condition_value(args[0])
            if condition is not None:
                return bounds(args[1] if condition else args[2])
            left, right = map(bounds, args[1:3])
            if left is not None and right is not None:
                return min(left[0], right[0]), max(left[1], right[1])
        if op == "negate" and (value := bounds(args[0])) is not None:
            return -value[1], -value[0]
        if op == "checked_div":
            op = "/"
        if op in _ARITHMETIC or op in {"MOD", "checked_mod"}:
            left, right = map(bounds, args[:2])
            if left is None or right is None or op == "/" and right[0] <= 0 <= right[1]:
                return None
            if op in {"MOD", "checked_mod"}:
                if right[0] == right[1] and right[0] > 0 and left[0] >= 0:
                    if left[0] == left[1]:
                        return (left[0] % right[0],) * 2
                    return 0.0, right[0]
                return None
            values = [_ARITHMETIC[op](a, b) for a in left for b in right]
            if all(map(math.isfinite, values)):
                return min(values), max(values)
        return None

    def condition_value(node):
        if node[0] != "compare":
            return None
        _, sign, a, b = node
        left, right = bounds(a), bounds(b)
        if left is None or right is None:
            return None
        same = left[0] == left[1] == right[0] == right[1]
        disjoint = left[1] < right[0] or right[1] < left[0]
        if sign in {"=", "==", "!=", "<>"}:
            if same or disjoint:
                return same if sign in {"=", "=="} else disjoint
            return None
        values = {_COMPARE[sign](x, y) for x in left for y in right}
        return values.pop() if len(values) == 1 else None

    def index_operands(node):
        _, name, row, *col = node
        table = tables[name]
        return (row, len(table)), (col[0] if col else ("literal", 1), len(table[0]))

    def bounded_index(node):
        for value, size in index_operands(node):
            interval = bounds(value)
            if interval is None or not 1 <= interval[0] <= interval[1] < size + 1:
                return False
        return True

    def matches(node, axis, *, index=False):
        form, expected = affine(node), digits[axis]
        if form is None:
            return None
        coefficients_match = all(not extent or a == b for a, b, extent in zip(
            form[1:], expected[1:], ends, strict=True))
        if index:
            return coefficients_match and 0 <= form[0] - expected[0] < 1
        return coefficients_match and form[0] == expected[0]

    return matches, condition_value, bounded_index, index_operands
