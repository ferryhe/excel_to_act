"""Data-only proposals for one verifier-authorized generated expression."""

from copy import deepcopy

from excel_to_act.steps.step5.workflow import _address_key

_BINARY = {"+", "-", "*", "/", "=", "<>", "<", "<=", ">", ">="}
_DRAFT = {
    "bindings",
    "address",
    "original",
    "candidate",
    "rationale",
    "outputs",
    "dependencies",
    "counterexample",
    "falsification",
}
_DECISIONS = {"IF", "IFERROR", "IFNA", "INDEX", "MATCH", "VLOOKUP", "MIN", "MAX", "ROUND"}


def project(location):
    """Allowlist a development diagnostic before handing it to a proposal author."""
    if location.get("status") != "located" or location.get("audience") != "development":
        raise ValueError("only an authorized development location can be projected")
    return deepcopy(
        {name: location[name] for name in ("address", "source_formula", "outputs", "dependencies")}
    )


def _children(tree):
    if tree[0] == "binary":
        return tree[2:4]
    if tree[0] == "unary":
        return tree[2:3]
    if tree[0] == "call":
        return tree[2]
    return ()


def expression(spec, approved):
    """Build compiler nodes from checked operators and subtrees of the approved formula."""
    remaining = 48

    def select(path):
        if not isinstance(path, list) or len(path) > 12:
            raise ValueError("invalid approved operand path")
        node = approved
        for index in path:
            children = _children(node)
            if type(index) is not int or not 0 <= index < len(children):
                raise ValueError("invalid approved operand path")
            node = children[index]
        return node

    def lower(node, depth=0):
        nonlocal remaining
        remaining -= 1
        if remaining < 0 or depth > 12 or not isinstance(node, dict):
            raise ValueError("invalid or oversized candidate expression")
        op = node.get("op")
        if not isinstance(op, str):
            raise ValueError("invalid candidate operation")
        if op == "source" and node.keys() == {"op"}:
            return approved
        if op == "operand" and node.keys() == {"op", "path"}:
            return select(node["path"])
        if op == "unit" and node.keys() == {"op"}:
            return ("literal", 1.0)
        args = node.get("args")
        if (
            op in _BINARY
            and node.keys() == {"op", "args"}
            and isinstance(args, list)
            and len(args) == 2
        ):
            return ("binary", op, lower(args[0], depth + 1), lower(args[1], depth + 1))
        if op == "with_args" and node.keys() == {"op", "path", "args"} and isinstance(args, list):
            template = select(node["path"])
            if (
                template[0] == "call"
                and template[1] in _DECISIONS
                and len(args) == len(template[2])
            ):
                return (*template[:2], [lower(arg, depth + 1) for arg in args], *template[3:])
        raise ValueError("unsupported candidate operation")

    return lower(spec)


def _references(node):
    if node[0] in {"reference", "columns", "name"}:
        return {(node[0], node[1])}
    if node[0] == "array":
        return set().union(*(_references(item) for row in node[1] for item in row))
    if node[0] == "range":
        return _references(node[1]) | _references(node[2])
    return set().union(*(_references(child) for child in _children(node)))


def checked_expression(spec, approved):
    candidate = expression(spec, approved)
    if not _references(candidate) or not _references(candidate) <= _references(approved):
        raise ValueError("candidate requires approved source dependencies")
    return candidate


def draft(proposal, location, approved, current):
    if not isinstance(proposal, dict) or proposal.keys() != _DRAFT:
        raise ValueError("invalid structured candidate fields")
    if proposal["bindings"] != location["bindings"]:
        raise ValueError("stale proposal bindings")
    if location["status"] != "located" or _address_key(proposal["address"]) != _address_key(
        location["address"]
    ):
        raise ValueError("candidate address is not authorized")
    for key in ("outputs", "dependencies"):
        if proposal[key] != location[key]:
            raise ValueError("candidate changes the approved observation or dependency scope")
    for key in ("rationale", "counterexample", "falsification"):
        value = proposal[key]
        if not isinstance(value, str) or not value.strip() or len(value) > 600:
            raise ValueError("candidate needs bounded review notes")
    if expression(proposal["original"], approved) != current:
        raise ValueError("stale original generated expression")
    candidate = expression(proposal["candidate"], approved)
    if candidate == current:
        raise ValueError("candidate makes no progress")
    return checked_expression(proposal["candidate"], approved)


def fixed_rule(approved, current):
    """Frozen control restores a changed outer arithmetic operator on unchanged operands."""
    if (
        approved[0] == current[0] == "binary"
        and approved[1] in _BINARY
        and current[1] in _BINARY
        and approved[1] != current[1]
        and approved[2:] == current[2:]
    ):
        return {"op": "source"}
    return None
