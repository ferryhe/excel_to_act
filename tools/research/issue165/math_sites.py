"""Classify individual bound CPU operations before rendering any Rust expressions."""

from functools import reduce
from math import ceil, frexp, inf, isfinite, ldexp, nextafter
from operator import add, mul
from sys import float_info

from excel_to_act.steps.step4.rust_project import mod_source
from excel_to_act.steps.step4.selector_model import _RUST_MOD, rust_power_source


SYMBOLS = {"^": "pow", "power_positive_exponent": "pow", "MOD": "fmod", "checked_mod": "fmod"}


def _magnitude(op, args, sizes):
    """Upper envelope for finite arithmetic consumers. Unproved ranges stop substitution."""
    if op == "compare":
        return 1.0
    if op == "IF":
        return max(sizes[1:])
    if op in ("MOD", "checked_mod"):
        return sizes[1] if isfinite(sizes[0]) else inf
    if op == "negate":
        return sizes[0]
    if op in ("MIN", "MAX"):
        return max(sizes)
    if op in ("+", "-", "SUM", "SUMPRODUCT"):
        return reduce(add, sizes, 0.0)
    if op in ("*", "product"):
        return reduce(mul, sizes, 1.0)
    if op == "/" and args[1][0] == "literal" and sizes[1]:
        return sizes[0] / sizes[1]
    if op == "ROUND" and 0 <= args[1] <= float_info.max_10_exp:
        if sizes[0] < float_info.max / 10.0 ** args[1]:
            return 2.0 * (sizes[0] + 1.0)
    if op == "power_positive_exponent" and isfinite(sizes[0]):
        # Round the upper magnitude up to a power of two before exponentiation.
        exponent = frexp(max(1.0, sizes[0]))[1] * sizes[1]
        try:
            return ldexp(1.0, ceil(nextafter(exponent, inf)))
        except OverflowError:
            pass
    return inf


def classify(plan, upper, identities=()):
    tables, steps, outputs = plan
    table_bounds = {
        name: max(abs(v) for row in table for v in row) for name, table in tables.items()
    }
    bounds, dynamic, unsafe = [], set(), {}
    sites, selected = [], set()
    protected = {outputs[i][1]: "identifier" for i in identities if outputs[i][0] == "slot"}

    def measure(node):
        op, *args = node
        if op == "literal":
            return abs(args[0]), False
        if op == "input":
            return float(upper), True
        if op == "slot":
            return bounds[args[0]], args[0] in dynamic
        children = [measure(child) for child in args if isinstance(child, tuple)]
        varies = any(change for _, change in children)
        if op == "INDEX":
            return table_bounds[args[0]], varies
        size = _magnitude(op, args, [value for value, _ in children])
        if not isfinite(size):
            size = inf
            unsafe[id(node)] = "unproved finite arithmetic"
        if op in SYMBOLS and not varies:
            unsafe[id(node)] = "constant operands"
        return size, varies

    for slot, (_, node) in enumerate(steps):
        size, varies = measure(node)
        bounds.append(size)
        if varies:
            dynamic.add(slot)

    def visit(node, reason):
        op, *args = node
        if op == "slot" and reason:
            protected.setdefault(args[0], reason)
        if op in SYMBOLS:
            if unsafe.get(id(node)) == "constant operands":
                reason = "constant operands"
            sites.append({"slot": slot, "operation": op, "retained": reason})
            if not reason:
                selected.add(id(node))
        # Arithmetic consumers need a finite range. Decisions always retain their original inputs.
        for i, child in enumerate(args):
            if not isinstance(child, tuple):
                continue
            blocked = op in SYMBOLS or op in (
                "INDEX",
                "ROUND",
                "compare",
                "MIN",
                "MAX",
                "checked_div",
            )
            guard = op if blocked or (op == "IF" and i == 0) else unsafe.get(id(node))
            visit(child, reason or guard)

    # Every consumer is later in this ordering, including aliases and guarded inline nodes.
    for slot in reversed(range(len(steps))):
        visit(steps[slot][1], protected.get(slot))
    return selected, {"schema_version": "selector.cpu_math.v1", "modes": ["cpu"], "sites": sites}


def trial_source(checked_mod):
    helpers = [
        "#[cfg(not(selector_math_trial))] use crate as trial_math;",
        "#[cfg(selector_math_trial)] mod trial_math {",
        "use super::*;",
        rust_power_source("selector_math::pow(base, exponent)", "pub(super) "),
        "pub(super) " + mod_source("selector_math::fmod(left, right)"),
    ]
    if checked_mod:
        helpers.append("pub(super) " + _RUST_MOD.strip())
    helpers.append("}\nmod selector_math;\n")
    return "\n".join(helpers)
