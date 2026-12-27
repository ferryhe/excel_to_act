"""Read-only Studio component contracts for captured MCP responses."""

import json
import re

from excel_to_act.views.studio_changes import EXCEL_CHANGES, PROJECT_TOOL


_ECONOMY = "excel_to_act/"
_EXCEL_COMPONENTS = {
    "read_scenarios": "scenarios", "trace_dependencies": "dependencies", "inspect_workbook": "cells",
    "read_reconciliation": "reconciliation", "read_stage_report": "report", "display_artifact": "artifact",
}


def validate_result(result, schema):
    """Apply the listed MCP output schema before any result is published as evidence."""
    if result.get("isError") or schema is None:
        return result
    from jsonschema import SchemaError, ValidationError
    from jsonschema.validators import Draft202012Validator, validator_for
    from referencing import Registry
    from referencing.exceptions import Unresolvable

    try:
        validator = (validator_for(schema, default=None) if "$schema" in schema else Draft202012Validator)
        if validator is None:
            raise SchemaError("MCP tool outputSchema declares an unsupported JSON Schema dialect.")
        validator.check_schema(schema)
        validator(schema, registry=Registry()).validate(result.get("structuredContent"))
        if not isinstance(result.get("structuredContent"), dict):
            raise ValidationError("MCP outputSchema requires structuredContent.")
    except (SchemaError, ValidationError, Unresolvable) as exc:
        reason = "invalidOutput" if isinstance(exc, ValidationError) else "invalidSchema"
        return {"isError": True, "reason": reason,
                "content": [{"type": "text", "text": str(getattr(exc, "message", exc))[:800]}]}
    return result


def result_payload(output):
    """Normalize a local FastMCP call like the SDK's stdio result."""
    content, structured = output if isinstance(output, tuple) else (output, None)
    if isinstance(content, dict):
        content, structured = [], content
    payload = {"content": [item.model_dump(mode="json", by_alias=True, exclude_none=True) for item in content]}
    if structured is not None:
        payload["structuredContent"] = structured
    return payload


def tool_error(message):
    return {"isError": True, "content": [{"type": "text", "text": message}]}


def _text(result):
    return "\n".join(item["text"] for item in result.get("content", []) if item.get("type") == "text")


def _scalar(value):
    return value is None or type(value) in (bool, int, float, str)


def _key(value):
    return type(value) is int or isinstance(value, str) and bool(value)


def _records(rows, field, check=lambda _: True):
    if not isinstance(rows, list) or not all(isinstance(row, dict) and _key(row.get(field)) and check(row) for row in rows):
        return False
    return len({row[field] for row in rows}) == len(rows)


def _page(offset, total, size):
    return type(offset) is int and type(total) is int and 0 <= offset and 0 <= total and (
        not size or offset + size <= total)


def _address(value):
    return isinstance(value, str) and re.fullmatch(r".+![A-Za-z]{1,3}[1-9][0-9]*", value) is not None


def _object(row):
    return (isinstance(row, dict) and isinstance(row.get("key"), str)
            and re.fullmatch(r"(?:input|calc|output):.+", row["key"]) is not None
            and isinstance(row.get("sources"), list) and all(isinstance(item, str) for item in row["sources"]))


def _slice(data, field, check):
    return isinstance(data, dict) and check(data.get(field)) and _page(data.get("offset"), data.get("total"), len(data[field]))


def _excel_fields(component, data):
    if component == "scenarios":
        if (data.get("source") not in ("draft", "submitted") or not _key(data.get("revision"))
                or not _records(data.get("inputs"), "address", lambda row: _address(row["address"])
                                and "base" in row and _scalar(row["base"]))):
            return False
        addresses = {row["address"] for row in data["inputs"]}
        return _slice(data, "cases", lambda cases: _records(cases, "id", lambda row:
                      isinstance(row.get("values"), dict) and row["values"].keys() <= addresses
                      and all(_scalar(value) for value in row["values"].values())))
    if component == "dependencies":
        return _object(data.get("object")) and all(_slice(data.get(side), "items", lambda rows: _records(
            rows, "key", lambda row: _object(row) and isinstance(row.get("offsets"), list)
            and all(type(offset) is int for offset in row["offsets"]))) for side in ("upstream", "downstream"))
    if component == "cells":
        return (isinstance(data.get("sheet"), str) and data.get("recalculated") is False
                and _records(data.get("cells"), "address", lambda row: _address(row["address"])
                             and row["address"].rsplit("!", 1)[0] == data["sheet"]
                             and isinstance(row.get("formula"), str) and _scalar(row.get("value"))))
    if component == "report":
        return (_key(data.get("sha256")) and data.get("kind") in ("md", "json")
                and isinstance(data.get("text"), str) and _page(data.get("offset"), data.get("total"), len(data["text"])))
    if component == "reconciliation":
        if data.get("scope") == "input_verification":
            return (all(_key(data.get(key)) for key in ("run", "sourceSha256", "workbookSha256", "target"))
                    and _address(data.get("targetAddress"))
                    and all(type(data.get(key)) in (int, float) for key in ("baseline", "restored"))
                    and _slice(data, "rows", lambda rows: _records(rows, "case", lambda row:
                        _address(row.get("address")) and all(key in row and _scalar(row[key])
                            for key in ("base", "value", "excel"))
                        and all(type(row.get(key)) is bool for key in ("valid", "changed")))))
        if data.get("scope") == "case_selection":
            return (_key(data.get("report_sha")) and isinstance(data.get("caseIds"), list)
                    and all(isinstance(key, str) for key in data["caseIds"]) and type(data.get("caseTotal")) is int)
        return (_key(data.get("report_sha")) and _slice(data, "rows", lambda value: isinstance(value, list))
                and all(isinstance(row, dict) and _key(row.get("target")) for row in data["rows"])
                and data.get("scope") in ("exact_cases", "baseline_only", "saved_scenario"))
    return isinstance(data.get("url"), str) and isinstance(data.get("view"), str)


def _table(data, rule):
    rows_path = rule.get("rows")
    if rows_path is None:
        lists = [name for name, value in data.items() if isinstance(value, list)]
        rows_path = lists[0] if len(lists) == 1 else None
    rows = data.get(rows_path)
    if not isinstance(rows, list) or any(not isinstance(row, dict) for row in rows):
        return None
    columns = rule.get("columns", list(rows[0]) if rows else [])
    if any(any(column not in row or not _scalar(row[column]) for column in columns) for row in rows):
        return None
    key = rule.get("key")
    if key is not None and not _records(rows, key):
        return None
    if ("offset" in data or "total" in data) and not _page(data.get("offset"), data.get("total"), len(rows)):
        return {"component": "json", "reason": "invalidRange", "data": data}
    return {"component": "table", "rows": rows_path, "columns": columns, "key": key, "data": data}


def result_view(ref, result, views, *, native=False):
    if result.get("isError"):
        return {"component": "error", "reason": result.get("reason", "toolError"), "text": _text(result)}
    data = result.get("structuredContent")
    if not isinstance(data, dict):
        return {"component": "text", "text": _text(result),
                **({} if _text(result) else {"reason": "missingPayload"})}
    if ref in (EXCEL_CHANGES, PROJECT_TOOL):
        return {"component": "changes", "data": data}
    fallback = {"component": "json", "data": data}
    if ref in views:
        rule = views[ref]
        if rule["component"] != "table":
            return {**fallback, "reason": "unknownComponent"}
        return _table(data, rule) or {**fallback, "reason": "invalidFields"}
    if native and (component := _EXCEL_COMPONENTS.get(ref.removeprefix(_ECONOMY))) and ref.startswith(_ECONOMY):
        return {"component": component, "data": data} if _excel_fields(component, data) else {
            **fallback, "reason": "invalidFields"}
    return _table(data, {}) or fallback


def evidence_view(turn, ref, result, views, links, *, native=False):
    view = result_view(ref, result, views, native=native)
    data = view.get("data", {})
    binding = data.get("binding")
    binding = binding if isinstance(binding, dict) else {}
    scope = turn["scope"]
    if native:
        expected = {"project": turn["project"], **{key: scope.get(key) for key in ("manifest", "fingerprint", "version")}}
        if (any(key in binding and binding[key] != value for key, value in expected.items())
                or any(key in data and data[key] != expected[key] for key in ("manifest", "project"))
                or data.get("source") == "draft" and data.get("revision") != scope.get("matrixRevision")):
            return {"component": "error", "reason": "versionMismatch", "text": ""}
    artifact = data.get("artifact")
    digest = artifact.get("digest") if isinstance(artifact, dict) else None
    version = next((data[key] for key in ("sourceSha256", "workbookSha256", "sha256", "report_sha", "revision")
                    if _key(data.get(key))), digest if _key(digest) else None)
    if view["component"] == "changes":
        version = data.get("snapshot")
    return {**view, "version": version, "links": links}


def plan_views(choices, rows):
    """The model may order existing components and select an exact object key."""
    by_id = {row["resultId"]: row for row in rows if "view" in row}
    plan = []
    if isinstance(choices, list):
        for choice in choices[:40]:
            if not isinstance(choice, dict) or type(choice.get("result")) is not str:
                continue
            row = by_id.get(choice["result"])
            if row is None or any(item["result"] == row["resultId"] for item in plan):
                continue
            component = choice.get("component")
            if component and component != row["view"]["component"]:
                plan.append({"result": row["resultId"], "reason": "incompatibleComponent"})
            else:
                key = choice.get("key")
                plan.append({"result": row["resultId"], **({"key": key} if _covers_key(row, key) else {})})
    return plan


def _covers_key(row, key):
    if not _key(key):
        return False
    view = row["view"]
    component = view["component"]
    data = row.get("result", {}).get("structuredContent")
    if component == "table" and view.get("key"):
        return any(entry[view["key"]] == key for entry in data[view["rows"]])
    if component == "scenarios":
        return any(entry["address"] == key for entry in data["inputs"])
    if component == "dependencies":
        return any(entry["key"] == key for side in ("upstream", "downstream") for entry in data[side]["items"])
    return False


def page_group(ref, arguments, view):
    """Compare ranges only when the captured query and source version agree."""
    data = view.get("data", {})
    component = view["component"]
    paged = (component == "dependencies" or component in ("scenarios", "report", "table", "reconciliation")
             and type(data.get("offset")) is int and type(data.get("total")) is int)
    if not paged:
        return None
    if component == "scenarios" and view.get("version") is not None:
        return json.dumps([ref, data["source"], view["version"]], ensure_ascii=False, separators=(",", ":"))
    scope = {key: value for key, value in arguments.items() if key not in ("offset", "limit")}
    return json.dumps([ref, scope], sort_keys=True, ensure_ascii=False, separators=(",", ":"))


def page_ranges(view, data):
    component = view["component"]
    if component == "dependencies":
        return [(data[side]["offset"], data[side]["total"], data[side]["items"])
                for side in ("upstream", "downstream")]
    field = {"scenarios": "cases", "report": "text", "table": view.get("rows"), "reconciliation": "rows"}.get(component)
    if field and _page(data.get("offset"), data.get("total"), len(data[field])):
        return [(data["offset"], data["total"], data[field])]
    return []


def next_page(rows):
    pages = [page_ranges(row["view"], row["result"]["structuredContent"]) for row in rows]
    remaining = []
    for side in zip(*pages, strict=True):
        first = 0
        total = side[0][1]
        for start, _, items in sorted(side, key=lambda item: item[0]):
            if start > first:
                break
            first = max(first, start + len(items))
        if first < total:
            remaining.append(first)
    return min(remaining, default=None)


def same_pages(old, candidate):
    old_data, data = old["result"]["structuredContent"], candidate["result"]["structuredContent"]
    if (old["view"]["version"] != candidate["view"]["version"] or old["view"]["component"] != candidate["view"]["component"]
            or old_data.get("case_id") != data.get("case_id") or old_data.get("source") != data.get("source")):
        return False
    if old["view"]["component"] == "scenarios":
        inputs = [{row["address"]: (row.get("name"), type(row["base"]), row["base"]) for row in value["inputs"]}
                  for value in (old_data, data)]
        if inputs[0] != inputs[1]:
            return False
    previous, current = page_ranges(old["view"], old_data), page_ranges(candidate["view"], data)
    if len(previous) != len(current):
        return False
    for (left, total, first), (right, other_total, second) in zip(previous, current, strict=True):
        if total != other_total:
            return False
        start, end = max(left, right), min(left + len(first), right + len(second))
        if start < end and first[start-left:end-left] != second[start-right:end-right]:
            return False
        if old["view"].get("key"):
            key = old["view"]["key"]
            existing = {row[key]: left + index for index, row in enumerate(first)}
            if any(row[key] in existing and existing[row[key]] != right + index for index, row in enumerate(second)):
                return False
    return bool(current)
