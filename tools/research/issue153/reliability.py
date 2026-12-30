"""Freeze the published 24-formula observations without changing the original probe."""

import argparse
from ast import literal_eval
from contextlib import closing
from hashlib import sha256
import importlib.util
import json
import math
from pathlib import Path
import re

from openpyxl import Workbook, load_workbook

from tools.research.issue153.protocol import file_sha, json_line

BASELINE = "eac9a797411efc39236ace1651ae4bf8344eb188"
ROOT = Path(__file__).resolve().parents[3]
PROBE = ROOT / "tools/research/actuarial-series/reliability.py"
FROZEN_PROBE_SHA = "b8f25125497e08b77f43ab833a23492895be8a2eb207cb89df5f9a8eabf21c02"
STARTING_ARCHIVE = Path(__file__).with_name("starting-probe.json")
STARTING_ARCHIVE_SHA = "f5feea13f9d047a8f6c0de3bbfcb23c950cdc94df0b4dc130e95f12f14c0a659"
TABLE = ((100, 1, 1), (120, 0.5, 2), (80, 0.25, 4))
SELECTOR, TARGET = "M!A1", "M!B1"


def _lf_sha(path):
    return sha256(path.read_bytes().replace(b"\r\n", b"\n")).hexdigest()


def _load_probe():
    if _lf_sha(PROBE) != FROZEN_PROBE_SHA:
        raise ValueError("Published probe source differs from the starting revision")
    loader = importlib.util.spec_from_file_location("issue153_archived_probe", PROBE)
    module = importlib.util.module_from_spec(loader)
    loader.loader.exec_module(module)
    return module


def _observations(log, cases):
    current = None
    result = {}
    for line in log.read_text(encoding="utf-8-sig").splitlines():
        heading = re.fullmatch(r"([A-F][1-4]) (=.*) expected (.*)", line)
        if heading:
            current, formula, expected = heading.groups()
            if current in result or (formula[1:], literal_eval(expected)) != cases[current]:
                raise ValueError(f"Different input or repeated probe in {log}: {current}")
            result[current] = {}
        elif current and line.strip().startswith("bind rejection "):
            result[current]["bind_rejection"] = line.strip().removeprefix("bind rejection ")
        elif current and (run := re.fullmatch(r"\s+case\.(py|exe) (\[.*\]) (\[.*\])", line)):
            backend, values, states = run.groups()
            observed = [dict(raw=value, classification=state) for value, state in zip(
                literal_eval(values), literal_eval(states), strict=True)]
            if len(observed) != 3 or backend in result[current]:
                raise ValueError(f"Missing or repeated request observations in {log}: {current}")
            result[current][backend] = observed
        elif line.startswith("total "):
            break
    if set(result) != set(cases) or any(
            not ("bind_rejection" in value or "py" in value) for value in result.values()):
        raise ValueError(f"Expected all 24 published cases in {log}")
    return result


def _workbook(output, name, formula):
    workbook = output / "workbooks" / f"{name}.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "M"
        sheet["A1"], sheet["B1"], sheet["H1"] = 1, "=" + formula, 2
        for row, values in enumerate(TABLE, 1):
            for column, value in zip("DEF", values, strict=True):
                sheet[f"{column}{row}"] = value
        book.save(workbook)
    return {"recreated_workbook_path": workbook.relative_to(output).as_posix(),
            "recreated_workbook_sha256": file_sha(workbook)}


def _match(raw, hand):
    if type(raw) in (int, float) and type(hand) in (int, float):
        return math.isclose(raw, hand, rel_tol=1e-9, abs_tol=1e-9)
    return type(raw) is type(hand) and raw == hand


def _native(native, name, formula, hand):
    source = native / f"{name}.xlsx"
    source_sha = file_sha(source)
    with closing(load_workbook(source, read_only=True, keep_links=False)) as book:
        sheet = book["M"]
        if sheet["B1"].value != "=" + formula or sheet["A1"].value != 1 or sheet["H1"].value != 2 or (
                tuple(tuple(cell.value for cell in row) for row in sheet["D1:F3"]) != TABLE):
            raise ValueError(f"Native workbook source differs from the published probe: {name}")
    result = []
    for selector, expected in enumerate(hand, 1):
        path = native / name / f"n{selector}.json"
        row = json.loads(path.read_bytes())
        if (row["source_sha256"] != source_sha or row["inputs"] != {SELECTOR: selector}
                or row["calculation_state"] != 0 or row["macros_executed"] is not False
                or row["engine_settings"]["events_enabled"] is not False
                or row["engine_settings"]["automation_security"] != 3
                or row["cells"] != {TARGET: row["targets"]["value"]}):
            raise ValueError(f"Unbound native Excel receipt: {name}, request {selector}")
        raw = row["cells"][TARGET]
        result.append({"raw": raw, "classification": "match" if _match(raw, expected) else "mismatch",
                       "receipt_sha256": file_sha(path)})
    return {"level": "fresh_native_excel_recalculation", "source_sha256": source_sha,
            "requests": result}


def _starting_observations(cases, probe_log):
    if _lf_sha(STARTING_ARCHIVE) != STARTING_ARCHIVE_SHA:
        raise ValueError("Published observations differ from the pinned starting archive")
    archive = json.loads(STARTING_ARCHIVE.read_bytes())
    if (archive["starting_revision"], archive["probe_sha256"]) != (BASELINE, FROZEN_PROBE_SHA):
        raise ValueError("Starting archive does not bind the published source and revision")
    if probe_log is not None and _lf_sha(probe_log) != archive["original_log_lf_sha256"]:
        raise ValueError("Supplied log does not match the archived starting observations")
    declared = [{"case": name, "formula": formula, "hand": hand}
                for name, (formula, hand) in cases.items()]
    recorded = [{key: case[key] for key in ("case", "formula", "hand")} for case in archive["cases"]]
    if json_line(declared) != json_line(recorded):
        raise ValueError("Starting archive does not cover the 24 published formulas and references in order")
    return archive


def freeze(output, probe_log=None, rust_log=None, native_root=None):
    module = _load_probe()
    cases = {f"{family}{i}": case for family, group in module.CASES.items()
             for i, case in enumerate(group, 1)}
    archive = _starting_observations(cases, probe_log)
    compiled = _observations(rust_log, cases) if rust_log else {}
    output.mkdir()
    (output / "workbooks").mkdir()
    rows = []
    for original in archive["cases"]:
        name, formula, hand = original["case"], original["formula"], original["hand"]
        rejection = original.get("bind_rejection")
        rust = compiled.get(name, {})
        if rust and (rust.get("bind_rejection") != rejection or rust.get("py") != original.get("python")):
            raise ValueError(f"Rust log does not reproduce the starting Python observations: {name}")
        observed_excel = _native(native_root, name, formula, hand) if native_root else {
            "level": "unverified", "reason": "No native Excel receipt supplied."}
        rows.append({
            "case": name, "formula": "=" + formula, "source_target": TARGET, "input_cell": SELECTOR,
            "source_setup": {"initial_selector": 1, "M!H1": 2, "M!D1:F3": TABLE},
            "requested_values": [1, 2, 3],
            "assets": _workbook(output, name, formula),
            "starting_generated_sources": original.get("generated_sources", {}),
            "published_reference": {"level": "independent_hand_calculation", "raw": hand,
                                    "native_excel_at_publication": "unverified"},
            "original_python": ({"entry": "python -I -S case.py", "requests": original["python"]}
                                if not rejection else {
                                    "classification": "bind_rejection", "raw": rejection,
                                    "requests": [{"input": n, "classification": "not_generated"}
                                                 for n in (1, 2, 3)]}),
            "rust": ({"entry": "rustc --edition=2021 -O case.rs -o case.exe; case.exe",
                      "level": "separate_compiled_rust_observation", "requests": rust["exe"]} if "exe" in rust else {
                          "classification": "not_generated" if rejection else "unverified",
                          "reason": rejection or "No compiled Rust observations supplied."}),
            "excel": observed_excel,
        })
    historical = json.loads(module.DATA.read_bytes())
    payload = {
        "starting_revision": BASELINE,
        "probe": {"path": PROBE.relative_to(ROOT).as_posix(), "sha256": FROZEN_PROBE_SHA,
                  "source_hash_format": "SHA-256 of repository text with LF line endings",
                  "input_domain": [1, 2, 3], "scope": "24 synthetic formulas",
                  "published_entry": "python tools/research/actuarial-series/reliability.py --probe",
                  "starting_archive_path": "tools/research/issue153/starting-probe.json",
                  "starting_archive_sha256": STARTING_ARCHIVE_SHA,
                  "excel_to_act_source_tree_git_oid": archive["excel_to_act_source_tree_git_oid"],
                  "generated_source_hash_format": archive["source_hash_format"],
                  "python_observation_log_sha256": archive["original_log_sha256"],
                  "python_observation_log_lf_sha256": archive["original_log_lf_sha256"],
                  "rust_observation_log_sha256": file_sha(rust_log) if rust_log else None},
        "historical_142": {"commit": historical["commit"], "ledger_sha256": _lf_sha(module.DATA),
                           "level": "historical_public_summary", "cell_observations": "unverified",
                           "workbooks": len(historical["workbooks"]),
                           "targets": sum(row["targets"] for row in historical["workbooks"])},
        "targets": rows,
    }
    (output / "probe.json").write_bytes(json_line(payload))
    return payload


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--probe-log", type=Path)
    parser.add_argument("--rust-log", type=Path)
    parser.add_argument("--native-root", type=Path)
    freeze(**vars(parser.parse_args()))
