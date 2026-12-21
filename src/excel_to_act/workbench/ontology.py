"""Project ontology records shared by Studio and MCP."""

import json

BATCH_SIZE = 8
_BUCKETS = {"input": "inputs", "calc": "calculations", "output": "outputs"}


def _design_rows(data):
    draft = data.get("designDraft") or {}
    return ({row["target_id"]: row for row in draft.get("targets", [])},
            draft.get("object_model", {}).get("objects", {}))


def _label_of(name, default, row, sources, names, *, browse=False):
    label = row.get("label") or default or name
    if not row.get("label") and (label == name or label in sources):
        hint = names.get("|".join(sources))
        if hint:
            return hint[0]
        if not browse:
            return name
    return label


def object_records(data: dict, keys: list[str], mode: str) -> list[dict]:
    ontology = data.get("ontology") or {}
    targets, variables = _design_rows(data)
    names = data.get("cellNames", {})
    pending = {s["key"] for s in ((data.get("live") or {}).get("draft") or {}).get("suggestions", [])}

    def neighbor(ref, obj):
        value = obj.get("output") or obj.get("value") or {}
        label = _label_of(ref, value.get("name") or value.get("selector"), variables.get(ref, {}),
                          value.get("sources") or value.get("start_cells") or [], names)
        return {"label": label if label != ref else "", "sources": value.get("sources", [])[:2],
                "formula": next((f["expression"][:300] for f in obj.get("formulas", []) if f.get("expression")), "")}

    if not keys and mode in {"discover", "review"}:
        keys = [
            f"{kind}:{name}" for kind, bucket in reversed(_BUCKETS.items()) for name in ontology.get(bucket, {})
            if mode == "review" or not (targets if kind == "output" else variables).get(name, {}).get("definition")
        ][:BATCH_SIZE]
    result = []
    for key in dict.fromkeys(keys):
        kind, _, name = key.partition(":")
        raw = ontology.get(_BUCKETS.get(kind), {}).get(name)
        if raw is None:
            raise ValueError("所选对象不属于当前本体，请刷新后重选。")
        value = raw.get("value") or raw.get("output") or raw
        row = (targets if kind == "output" else variables).get(name, {})
        sources = value.get("sources") or raw.get("start_cells") or []
        naming_sources = sources if mode == "browse" else value.get("sources") or value.get("start_cells") or []
        default = value.get("name") or (raw if mode == "browse" else value).get("selector")
        current = {
            "label": _label_of(name, default, row, naming_sources, names, browse=mode == "browse"),
            "module": row.get("module") or raw.get("module", ""),
            "definition": row.get("definition", ""),
            "unit": row.get("units" if kind == "output" else "unit", value.get("unit") or ""),
        }
        if kind == "calc":
            current["business_formula"] = row.get("business_formula", raw.get("business_formula", ""))
        record = {
            "key": key, "fields": current, "sources": sources,
            "value_type": value.get("value_type"), "shape": value.get("shape"),
            "formulas": [
                {field: formula[field] for field in ("origin", "expression") if field in formula}
                for formula in raw.get("formulas", [])[:4]
            ],
        }
        if kind == "calc" and raw.get("classification") and mode == "browse":
            record["classification"] = raw["classification"]
        if mode != "browse":
            record["depends_on"] = ([entry["ref"] for entry in raw.get("inputs", [])[:24]]
                                    or raw.get("refs", [])[:24])
        if mode == "discover":
            if current["definition"] or key in pending or not sources:
                continue
            record["missing"] = ["definition"]
            if len(sources) == 1 and (header := data.get("headers", {}).get(sources[0])):
                record["header"] = header
            record["upstream"] = []
            for ref in record.pop("depends_on"):
                dep = ontology.get("calculations", {}).get(ref) or ontology.get("inputs", {}).get(ref)
                if dep and not (kind == "calc" and ref == name):
                    record["upstream"].append(neighbor(ref, dep))
        result.append(record)
    if mode == "discover" and result:
        selected = {r["key"].partition(":")[2]: r for r in result if not r["key"].startswith("output:")}
        for key, calc in ontology.get("calculations", {}).items():
            for dep in calc.get("inputs", []):
                ref = dep["ref"]
                if ref == key or ref not in selected:
                    continue
                uses = selected[ref].setdefault("used_by", [])
                if len(uses) < 4:
                    uses.append(neighbor(key, calc))
    return result


def remaining_objects(data: dict) -> list[dict]:
    """Select the full business scope on the server, independent of browser filters."""
    handled = set()
    for raw in (data["live"]["draft"] or {}).get("handled", []):
        try:
            item = json.loads(raw)
        except ValueError:
            continue
        if isinstance(item, dict) and isinstance(item.get("key"), str):
            handled.add(item["key"])
    keys = [f"{kind}:{key}" for kind, bucket in _BUCKETS.items()
            for key, obj in data["ontology"].get(bucket, {}).items()
            if obj.get("binding") != "fixed_source" and f"{kind}:{key}" not in handled]
    records = object_records(data, keys, "discover") if keys else []
    return sorted(records, key=lambda item: item["sources"][0].casefold())


def _page(items: list, offset: int, limit: int) -> dict:
    return {"items": items[offset:offset + limit], "total": len(items), "offset": offset, "limit": limit}


def search_ontology(data: dict, query: str, kind: str, offset: int, limit: int) -> dict:
    """Find current objects by key, business label, Excel name or source address."""
    if kind != "all" and kind not in _BUCKETS:
        raise ValueError("请选择有效的本体对象类型。")
    ontology = data.get("ontology") or {}
    names = data.get("cellNames", {})
    targets, variables = _design_rows(data)
    term = query.strip().casefold()
    exact, partial = [], []
    for object_kind, bucket in _BUCKETS.items():
        if kind not in ("all", object_kind):
            continue
        rows = targets if object_kind == "output" else variables
        for name, raw in ontology.get(bucket, {}).items():
            key = f"{object_kind}:{name}"
            value = raw.get("value") or raw.get("output") or raw
            sources = value.get("sources") or raw.get("start_cells") or []
            excel_names = names.get("|".join(sources)) or []
            default = value.get("name") or raw.get("selector")
            label = _label_of(name, default, rows.get(name, {}), sources, names, browse=True)
            fields = (name, key, label, value.get("name"), raw.get("selector"), *sources, *excel_names[:1])
            if classification := raw.get("classification"):
                fields += (classification["method"], classification["axes"], classification.get("optimization"))
            terms = [field.casefold() for field in fields if field]
            if term in terms:
                exact.append(key)
            elif not term or any(term in field for field in terms):
                partial.append(key)
    page = _page(exact + partial, offset, limit)
    page["items"] = object_records(data, page["items"], "browse")
    return page


def trace_dependencies(data: dict, key: str, offset: int, limit: int) -> dict:
    """Return direct neighbors with Excel row offsets, including temporal self-references."""
    obj, = object_records(data, [key], "browse")
    ontology = data["ontology"]
    kind, _, name = key.partition(":")
    own = ontology[_BUCKETS[kind]][name]

    def dependencies(raw):
        return raw.get("inputs", [{"ref": ref, "offsets": []} for ref in raw.get("refs", [])])

    def variable_key(ref):
        if ref in ontology.get("calculations", {}):
            return "calc:" + ref
        if ref in ontology.get("inputs", {}):
            return "input:" + ref
        raise ValueError("当前本体引用了不存在的变量。")

    def neighbors(edges):
        page = _page(edges, offset, limit)
        records = object_records(data, [neighbor for neighbor, _ in page["items"]], "browse")
        by_key = {record["key"]: record for record in records}
        page["items"] = [{**by_key[neighbor], "offsets": offsets} for neighbor, offsets in page["items"]]
        return page

    upstream = [(variable_key(dep["ref"]), dep.get("offsets", [])) for dep in dependencies(own)]
    downstream = []
    if kind != "output" and key == variable_key(name):
        for object_kind, bucket in _BUCKETS.items():
            for object_id, raw in ontology.get(bucket, {}).items():
                downstream.extend((f"{object_kind}:{object_id}", dep.get("offsets", []))
                                  for dep in dependencies(raw) if dep["ref"] == name)
    return {"object": obj, "upstream": neighbors(upstream), "downstream": neighbors(downstream)}
