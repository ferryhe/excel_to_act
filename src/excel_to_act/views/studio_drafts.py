"""Versioned annotations keyed to a specific workflow design, separate from approval evidence."""

from __future__ import annotations

from contextlib import closing
from copy import deepcopy
import json
from pathlib import Path
import sqlite3

from excel_to_act.steps import conversion_workflow as conversion


def identity(data: dict) -> str:
    stage = data["stages"][2]
    binding = [data["source"], stage["revision"], stage["jsonSha256"], stage["mdSha256"],
               (data["ontologyProvenance"] or {}).get("sha256")]
    return conversion.hash_bytes(conversion.json_bytes(binding))


def _database(root: Path):
    db = sqlite3.connect(root.parent / ".studio.sqlite3")
    db.execute("CREATE TABLE IF NOT EXISTS drafts (binding TEXT, version INTEGER, packet TEXT, "
               "PRIMARY KEY(binding, version))")
    db.execute("CREATE TABLE IF NOT EXISTS messages (role TEXT, content TEXT)")
    return db


def translated_feedback(root, language, texts):
    """Keep display translations separate from draft text, chat history and sign-offs."""
    from excel_to_act.views import studio_codex as codex

    if (language not in ("zh-CN", "en") or not isinstance(texts, list) or not 1 <= len(texts) <= 16
            or not all(_nonempty(x) for x in texts) or sum(map(len, texts)) > 24000):
        raise ValueError("翻译内容超出范围。")
    keys = [language + ":" + conversion.hash_bytes(x.encode()) for x in texts]
    with closing(_database(root)) as db:
        db.execute("CREATE TABLE IF NOT EXISTS feedback_translations (key TEXT PRIMARY KEY, translation TEXT)")
        cache = dict(db.execute("SELECT key, translation FROM feedback_translations WHERE key IN ("
                                + ",".join("?" for _ in keys) + ")", keys))
        missing = {k: x for k, x in zip(keys, texts) if k not in cache}
        if missing:
            task = {"language": language, "task": (
                "将每条已有的 AI 反馈忠实翻译到指定语言。仅翻译自然语言，不解答问题、不增删事实或改变复核结论。"
                "保留 Markdown、数字、工作表名、单元格地址、公式、业务名称和代码。按原顺序每条返回一个字符串。"
            ), "texts": list(missing.values())}
            result = codex._invoke(task, response_schema=codex._schema(
                translations={"type": "array", "items": {"type": "string"}}))
            rows = result.get("translations") if isinstance(result, dict) else None
            if not isinstance(rows, list) or len(rows) != len(missing) or not all(map(_nonempty, rows)):
                raise ValueError("未能翻译这组反馈。")
            updates = dict(zip(missing, rows))
            with db:
                db.executemany("INSERT OR IGNORE INTO feedback_translations VALUES (?,?)", updates.items())
            cache.update(updates)
        return {"translations": [cache[k] for k in keys]}


def record_display(root: Path, message: str, answer: str):
    with closing(_database(root)) as db, db:
        db.executemany("INSERT INTO messages VALUES (?,?)", [("user", message), ("assistant", answer)])


def message_history(root: Path, offset: int):
    if type(offset) is not int or offset < 0:
        raise ValueError("无效的历史记录位置")
    with closing(_database(root)) as db:
        rows = db.execute("SELECT role,content FROM messages ORDER BY rowid DESC LIMIT 100 OFFSET ?",
                          (offset,)).fetchall()
    return [{"role": role, "content": content} for role, content in reversed(rows)]


def read_state(root: Path, binding: str, target: int | None = None) -> tuple[int, dict | None, list]:
    if not (root.parent / ".studio.sqlite3").exists():
        if target:
            raise ValueError("找不到指定版本")
        return 0, None, []
    with closing(_database(root)) as db:
        row = db.execute("SELECT version,packet FROM drafts WHERE binding=? AND (? IS NULL OR version=?) "
                         "ORDER BY version DESC LIMIT 1", (binding, target, target)).fetchone()
        if target and not row:
            raise ValueError("找不到指定版本")
        chat = db.execute("SELECT role,content FROM messages ORDER BY rowid DESC LIMIT 100").fetchall()
    messages = [{"role": role, "content": content} for role, content in reversed(chat)]
    return (row[0], json.loads(row[1]), messages) if row else (0, None, messages)


def current_version(root: Path, binding: str) -> int:
    with closing(_database(root)) as db:
        return db.execute("SELECT coalesce(max(version),0) FROM drafts WHERE binding=?", (binding,)).fetchone()[0]


def empty_packet(data: dict) -> dict:
    return {"schema_version": "studio.draft.v1", "fingerprint": data["fingerprint"],
            "log": [], "handled": [], "suggestions": []}


def _nonempty(value):
    return isinstance(value, str) and bool(value.strip())


def _metadata(raw, row, kind, name):
    value = raw.get("value") or raw.get("output") or raw
    base = {"label": row.get("label") or value.get("name") or raw.get("selector") or name,
            "module": row.get("module") or raw.get("module") or "",
            "unit": value.get("unit") or "", "definition": row.get("definition") or ""}
    if kind == "calc":
        base["business_formula"] = raw.get("business_formula") or ""
    return value, base


def metadata_value(data, design, key, field):
    kind, _, name = key.partition(":")
    collection = {"input": "inputs", "calc": "calculations", "output": "outputs"}.get(kind)
    raw = (data.get("ontology") or {}).get(collection, {}).get(name)
    if not raw:
        raise ValueError("请选择当前本体对象。")
    row = (next(item for item in design["targets"] if item["target_id"] == name) if kind == "output"
           else design.get("object_model", {}).get("objects", {}).get(name, {}))
    _, base = _metadata(raw, row, kind, name)
    if field not in base:
        raise ValueError("只允许修改本体的业务说明")
    return row.get("units" if kind == "output" and field == "unit" else field) or base[field]


def edited_design(data: dict, packet: dict | None) -> dict | None:
    if packet is None:
        return data["designDraft"]
    if (not isinstance(packet, dict) or packet.get("schema_version") != "studio.draft.v1"
            or packet.get("fingerprint") != data["fingerprint"] or not data["ontology"]
            or not all(isinstance(packet.get(k), list) for k in ("log", "suggestions", "handled"))
            or not all(isinstance(s, str) for s in packet["handled"])):
        raise ValueError("草稿与当前本体不匹配")
    design = deepcopy(data["designDraft"])
    targets = {t["target_id"]: t for t in design["targets"]}
    objects = design.get("object_model", {}).get("objects", {})
    patches = {}
    for group in ("log", "suggestions"):
        for item in packet[group]:
            if not isinstance(item, dict) or not _nonempty(item.get("key")):
                raise ValueError("需要本体对象")
            key = item["key"]
            kind, _, name = key.partition(":")
            collection = {"input": "inputs", "calc": "calculations", "output": "outputs"}.get(kind)
            raw = data["ontology"].get(collection, {}).get(name)
            changes = item.get("changes")
            if not raw or not isinstance(changes, dict) or not changes or not _nonempty(item.get("reason")):
                raise ValueError("对象、变更字段或理由无效")
            output = kind == "output"
            row = targets[name] if output else objects.get(name, {})
            value, base = _metadata(raw, row, kind, name)
            ai = group == "suggestions"
            if ai and item.get("source") not in (value.get("sources") or raw.get("start_cells") or []):
                raise ValueError("建议未引用当前对象的来源")
            if not ai and not _nonempty(item.get("time")):
                raise ValueError("缺少修订时间")
            for field, text in changes.items():
                if field not in base or not (_nonempty(text) or (not ai and text == base[field])):
                    raise ValueError("只允许修改本体的业务说明")
                if not ai:
                    patch = patches.setdefault(key, {})
                    if text == base[field]:
                        patch.pop("units" if output and field == "unit" else field, None)
                    else:
                        patch["units" if output and field == "unit" else field] = text
    for key, patch in patches.items():
        if not patch:
            continue
        kind, _, name = key.partition(":")
        if kind == "output":
            targets[name].update(patch)
        else:
            design.setdefault("object_model", {}).setdefault("objects", {}).setdefault(name, {}).update(patch)
    return design


def persist(root: Path, data: dict, version: int, packet: dict | None, messages=()) -> int:
    binding = data["fingerprint"]
    if packet is not None:
        edited_design(data, packet)
    with closing(_database(root)) as db, db:
        db.execute("BEGIN IMMEDIATE")
        current = db.execute("SELECT coalesce(max(version),0) FROM drafts WHERE binding=?", (binding,)).fetchone()[0]
        # An external proposal can advance the draft while a formal report is being reviewed.
        if packet is not None:
            if current != version:
                raise ValueError("草稿版本冲突，请刷新后重试")
            current += 1
            db.execute("INSERT INTO drafts VALUES (?,?,?)",
                       (binding, current, json.dumps(packet, ensure_ascii=False, allow_nan=False)))
        db.executemany("INSERT INTO messages VALUES (?,?)", messages)
    return current
