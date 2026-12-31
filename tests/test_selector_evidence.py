"""OPT-12 selector generation through the public exporters."""

from copy import deepcopy
from hashlib import sha256
import json
import os
import re
import shutil
import subprocess
import sys

from openpyxl import Workbook, load_workbook
import pytest

from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
from excel_to_act.steps.step4.selector_model import write_selector_model


def _workbook(path, *, shifted=False):
    book = Workbook()
    sheet = book.active
    if shifted:
        sheet.title = "Shipping"
        low, high = 7, 10
        sheet["K4"] = low
        sheet["G3"], sheet["H3"] = "=INDEX(M8:M11,K4-6)", "=INDEX(N8:N11,K4-6)"
        sheet["I3"] = "=INDEX(P8:P10,G3)"
        sheet["J3"] = "=IF(K4=7,0,12/(K4-7))+INDEX(Q8:R10,G3,H3)"
        rows = [(1, 2), (3, 1), (3, 2), (2, 2)]
        for row, (p, s) in enumerate(rows, 8):
            sheet.cell(row, 13, p)
            sheet.cell(row, 14, s)
        for row, (key, west, east) in enumerate([(31, 11, 12), (31, 21, 22), (51, 31, 32)], 8):
            for col, value in enumerate((key, west, east), 16):
                sheet.cell(row, col, value)
        mapping = {"explicit": [[n, p, s] for n, (p, s) in enumerate(rows, low)]}
        selector, targets = "Shipping!K4", ["Shipping!" + col + "3" for col in "GHIJ"]
        declaration = {
            "source": "Synthetic shipping request roster",
            "axes": {"P": {"position": targets[0], "size": 3,
                           "keys": "Shipping!P8:P10", "identity": targets[2]},
                     "S": {"position": targets[1], "size": 2}},
            "mapping": mapping, "lookups": {"Shipping!Q8:R10": ["P", "S"]},
        }
        expected = [[1, 2, 31, 12], [3, 1, 51, 43], [3, 2, 51, 38], [2, 2, 31, 26]]
    else:
        sheet.title = "Calc"
        low, high = 2, 7
        sheet["A1"] = low
        sheet["C2"], sheet["D2"] = "=MOD(A1-2,2)+1", "=(A1-C2-1)/2+1"
        sheet["E2"] = "=IF(A1=2,0,12/(A1-2))+INDEX(H4:J5,C2,D2)"
        for row, numbers in enumerate(((10, 20, 30), (40, 50, 60)), 4):
            for col, number in enumerate(numbers, 8):
                sheet.cell(row, col, number)
        selector, targets = "Calc!A1", ["Calc!C2", "Calc!D2", "Calc!E2"]
        declaration = {
            "source": "Synthetic request numbering",
            "axes": {"P": {"position": targets[0], "size": 2},
                     "S": {"position": targets[1], "size": 3}},
            "mapping": {"quotient_remainder": "P"},
            "lookups": {"Calc!H4:J5": ["P", "S"]},
        }
        expected = [[1, 1, 10], [2, 1, 52], [1, 2, 26], [2, 2, 54], [1, 3, 33], [2, 3, 62.4]]
    book.save(path)
    return (selector, targets, low, high), declaration, expected


def _constraints(source, marker):
    prefix = marker + " EXECUTION_CONSTRAINTS "
    return json.loads(next(line.removeprefix(prefix) for line in source.read_text("utf-8").splitlines()
                           if line.startswith(prefix)))


def _effective_reuse(python, rust, hybrid, evidence):
    effective_prefix = "EFFECTIVE_REUSE "

    def read(path, comment):
        prefix = f"{comment} {effective_prefix}"
        return json.loads(next(line.removeprefix(prefix) for line in path.read_text("utf-8").splitlines()
                               if line.startswith(prefix)))

    constraints = _constraints(python, "#")
    hybrid_model = hybrid / "model.py"
    hybrid_plan = json.loads((hybrid / "plan.json").read_bytes())
    effective = read(python, "#")
    assert effective == read(rust, "//") == read(hybrid_model, "#") == hybrid_plan["effective_reuse"]
    assert effective["binding"] == constraints["binding"]
    assert effective["coordinate_evidence_sha256"] == evidence["sha256"]
    assert effective["coordinate_constraints_sha256"] == evidence["constraints_sha256"] == _digest(constraints)
    assert effective["sha256"] == _digest({key: val for key, val in effective.items() if key != "sha256"})
    assert effective["grid"]["bounds"] == constraints["scope"]["bounds"]
    assert effective["grid"]["sizes"] == constraints["scope"]["coordinate_map"]["sizes"]
    variant = hybrid_plan["generated_variant"]
    assert variant["effective_reuse_sha256"] == effective["sha256"]
    host = set(variant[variant["effective_reuse_members"]])
    allowed = {
        (str(member), tag)
        for tag, axis in enumerate(("fixed", "P", "S"))
        for address in effective["groups_by_axis"][axis]
        for member in constraints["groups"][address]["members"]
    }
    for path, keyword, signature, members in (
        (python, "def", "calculate_batch", allowed),
        (rust, "fn", "calculate_batch", allowed),
        (hybrid_model, "def", "route_batch", {(slot, tag) for slot, tag in allowed if int(slot) in host}),
    ):
        body = path.read_text("utf-8").split(f"{keyword} {signature}(", 1)[1].split(f"\n{keyword} ", 1)[0]
        assert set(re.findall(r"scope\.group\((\d+), (\d+),", body)) == {(slot, str(tag)) for slot, tag in members}
        for name, table in effective["physical_indexes"].items():
            if signature == "route_batch" and not host.intersection(table["members"]):
                continue
            access = f"&{name}" if keyword == "fn" else name
            if table["mode"] == "checked_immutable_cell":
                assert f"scope.indexed({name[1:]}, {access}," in body
            else:
                assert f"scope.index_unproved({access}," in body
    return effective, constraints


@pytest.mark.parametrize("shifted", [False, True])
def test_verified_selector_exports_the_same_constraints_and_preserves_requests(tmp_path, shifted):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source = tmp_path / "source.xlsx"
    args, declaration, rows = _workbook(source, shifted=shifted)
    lower, upper = args[-2:]
    evidence = prepare_selector_evidence(source, *args, declaration)
    standalone, rust, hybrid = [tmp_path / name for name in ("model.py", "model.rs", "cuda")]
    for writer, output in ((write_selector_model, standalone), (write_selector_model, rust),
                           (write_selector_hybrid, hybrid)):
        writer(source, output, *args, evidence=evidence)
    plan = json.loads((hybrid / "plan.json").read_bytes())
    constraints = _constraints(standalone, "#")
    assert constraints == _constraints(rust, "//") == plan["execution_constraints"]
    effective, _ = _effective_reuse(standalone, rust, hybrid, evidence)
    assert effective["grid"]["projections"]["P"]["output"] == declaration["axes"]["P"]["position"].casefold()
    assert constraints["scope"]["bounds"] == [lower, upper]
    if shifted:
        scope = constraints["scope"]
        assert scope["coordinate_map"]["explicit"] == declaration["mapping"]["explicit"]
        assert scope["identities"]["P"] == {
            "position_output": "shipping!g3", "identity_output": "shipping!i3", "key_source": "shipping!p8:p10"}
        assert {tuple(row[1:]) for row in scope["coordinate_map"]["explicit"]} == {
            (1, 2), (3, 1), (3, 2), (2, 2)}
    assert list(constraints["candidates"]) == ["reorder", "reuse", "terminate"]
    assert constraints["candidates"]["terminate"]["eligible"] == []
    assert constraints["schedule"]["ordered_members"]
    assert any(row["ordered_barriers"] for row in constraints["groups"].values())
    assert constraints["targets"][-1]["address"].casefold() == args[1][-1].casefold()
    assert plan["device_targets"]
    assert all((hybrid / file).is_file() for file in plan["files"])

    source.rename(tmp_path / "removed.xlsx")
    ordered = [upper, lower, lower + 1, upper, lower]
    request = "".join(f"{n}\n" for n in ordered)
    for command in ([str(standalone)], [str(hybrid / "batch.py"), "cpu"]):
        result = subprocess.run([sys.executable, "-E", "-S", *command], cwd=hybrid, text=True,
                                input=request, capture_output=True, check=True)
        assert [json.loads(line) for line in result.stdout.splitlines()] == [rows[n-lower] for n in ordered]
        for n in (lower - 1, upper + 1):
            failure = subprocess.run([sys.executable, "-S", *command], cwd=hybrid, text=True,
                                     input=f"{n}\n", capture_output=True)
            assert failure.returncode and "invalid selector" in failure.stderr


def _digest(value):
    raw = json.dumps(value, allow_nan=False, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return sha256(raw.encode()).hexdigest()


@pytest.mark.parametrize("fault", ["swap", "roles", "offset", "omit", "identity"])
def test_selector_preflight_rejects_wrong_coordinates_even_if_evidence_is_resigned(tmp_path, fault):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source = tmp_path / "source.xlsx"
    args, declaration, _ = _workbook(source, shifted=True)
    proof = prepare_selector_evidence(source, *args, declaration)
    bad = deepcopy(proof)
    declaration = bad["declaration"]
    rows = declaration["mapping"]["explicit"]
    if fault == "swap":
        rows[0][1:] = reversed(rows[0][1:])
    elif fault == "roles":
        declaration["lookups"]["Shipping!Q8:R10"] = ["S", "P"]
    elif fault == "offset":
        rows[0][1] += 1
    elif fault == "identity":
        declaration["axes"]["P"]["keys"] = "Shipping!M8:M10"
    else:
        rows.pop(1)
    bad["sha256"] = _digest({key: val for key, val in bad.items() if key != "sha256"})
    with pytest.raises(ValueError, match="coordinate|INDEX|coverage|identity"):
        write_selector_model(source, tmp_path / "bad.py", *args, evidence=bad)
    assert not (tmp_path / "bad.py").exists()
    with pytest.raises(ValueError, match="coordinate|INDEX|coverage|identity"):
        write_selector_hybrid(source, tmp_path / "bad", *args, evidence=bad)
    assert not (tmp_path / "bad").exists()


@pytest.mark.parametrize("fault", ["format", "table", "binding", "operation", "version", "range", "declaration"])
def test_selector_evidence_binds_source_operators_and_range(tmp_path, fault):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source = tmp_path / "source.xlsx"
    args, declaration, _ = _workbook(source)
    proof = prepare_selector_evidence(source, *args, declaration)
    old = tmp_path / "old.py"
    write_selector_model(source, old, *args, evidence=proof)
    if fault in {"format", "table", "binding", "operation"}:
        book = load_workbook(source)
        if fault == "format":
            book.active["H4"].number_format = "$0.00"
            book.active["E2"] = "=IF( A1 = 2, 0, 12 / (A1-2) )+INDEX(H4:J5,C2,D2)"
        elif fault == "table":
            book.active["H4"] = 100
        elif fault == "binding":
            book.active["E2"] = book.active["E2"].value.replace("H4:J5", "H4:I5")
        else:
            book.active["E2"] = book.active["E2"].value.replace("12/", "24/")
        book.save(source)
        book.close()
    elif fault == "range":
        args = (*args[:-1], args[-1] - 1)
    elif fault == "version":
        proof["binding"]["operator_semantics_version"] -= 1
        proof["sha256"] = _digest({key: val for key, val in proof.items() if key != "sha256"})
    else:
        proof["declaration"]["source"] = "changed"
    output = tmp_path / "new.py"
    with pytest.raises(ValueError, match="stale|evidence|INDEX"):
        write_selector_model(source, output, *args, evidence=proof)
    if fault == "format":
        proof = prepare_selector_evidence(source, *args, declaration)
        write_selector_model(source, output, *args, evidence=proof)
        before, after = (_constraints(path, "#") for path in (old, output))
        for key in ("groups", "targets", "schedule", "scope", "candidates"):
            assert before[key] == after[key]


@pytest.mark.parametrize("provable", [True, False])
def test_guarded_index_remains_lazy_when_coordinate_proof_is_unavailable(tmp_path, provable):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source = tmp_path / "guarded.xlsx"
    args, declaration, rows = _workbook(source)
    book = load_workbook(source)
    sheet = book.active
    formula = sheet["E2"].value.removeprefix("=")
    condition = "A1=0" if provable else "ROUND(A1,0)=0"
    sheet["E2"] = f"=IF({condition},INDEX(H4:J5,C2,D2+99),{formula})"
    book.save(source)
    book.close()
    evidence = prepare_selector_evidence(source, *args, declaration)
    output = tmp_path / "guarded.py"
    write_selector_model(source, output, *args, evidence=evidence)
    scope = _constraints(output, "#")["scope"]
    assert ("calc!h4:j5" in scope["lookup_roles"]) is provable
    assert ("calc!h4:j5" in scope["unproved_lookup_roles"]) is not provable
    result = subprocess.run([sys.executable, "-E", "-S", str(output)], text=True, input="2\n3\n",
                            capture_output=True, check=True)
    assert list(map(json.loads, result.stdout.splitlines())) == rows[:2]


def test_selector_inlined_formula_exposes_its_guarded_lookup_and_fault(tmp_path):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    book = Workbook()
    sheet = book.active
    sheet.title = "M"
    for address, value in {"A1": 1, "C2": "=MOD(A1-1,2)+1", "D2": "=(A1-C2)/2+1",
                           "E2": "=IF(C2=1,9,F2)", "F2": "=INDEX(H4:H5,C2)+2/(C2-1)",
                           "H4": 10, "H5": 20}.items():
        sheet[address] = value
    source = tmp_path / "conditional.xlsx"
    book.save(source)
    book.close()
    args = ("M!A1", ["M!C2", "M!D2", "M!E2"], 1, 4)
    declaration = {"source": "synthetic guarded lookup", "mapping": {"quotient_remainder": "P"},
                   "axes": {"P": {"position": "M!C2", "size": 2}, "S": {"position": "M!D2", "size": 2}},
                   "lookups": {"M!H4:H5": ["P", None]}}
    evidence = prepare_selector_evidence(source, *args, declaration)
    output = tmp_path / "conditional.py"
    write_selector_model(source, output, *args, evidence=evidence)
    result = subprocess.run([sys.executable, "-E", "-S", str(output)], text=True, input="1\n2\n3\n4\n",
                            capture_output=True, check=True)
    assert [json.loads(row)[-1] for row in result.stdout.splitlines()] == [9, 22, 9, 22]
    proof = _constraints(output, "#")
    rust, hybrid = tmp_path / "conditional.rs", tmp_path / "hybrid"
    write_selector_model(source, rust, *args, evidence=evidence)
    write_selector_hybrid(source, hybrid, *args, evidence=evidence)
    assert proof == _constraints(rust, "//") == json.loads((hybrid / "plan.json").read_bytes())["execution_constraints"]
    group = proof["groups"]["m!e2"]
    assert group["ordered_barriers"] == ["dynamic_read", "possible_error", "short_circuit"]
    assert {"address": "m!h4:h5", "guard": ["IF.false"], "origin": "m!f2"} in group["reads"]
    assert group["inline_formulas"][0]["address"] == "m!f2"
    assert group["inline_formulas"][0]["conditions"][0]["address"] == "m!e2"
    assert "m!e2" not in proof["candidates"]["reuse"]["eligible"]
    assert "m!f2" not in proof["schedule"]["ordered_members"]


@pytest.mark.parametrize("nested", [False, True])
def test_selector_index_proof_uses_bound_fractional_row_and_column(tmp_path, nested):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    book = Workbook()
    sheet = book.active
    sheet.title = "M"
    row = "INDEX(K3:K6,A1+0.25)" if nested else "B1"
    column = "INDEX(L3:L4,C1+0.75)" if nested else "C1"
    for address, value in {"A1": 1, "B1": "=MOD(A1-1,2)+1", "C1": "=(A1-B1)/2+1",
                           "D1": f"=INDEX(G3:H4,{row}+0.25,{column}+0.75)+0",
                           "G3": 11, "H3": 12, "G4": 21, "H4": 22,
                           "K3": 1, "K4": 2, "K5": 1, "K6": 2, "L3": 1, "L4": 2}.items():
        sheet[address] = value
    source = tmp_path / "fractional.xlsx"
    book.save(source)
    args = ("M!A1", ["M!B1", "M!C1", "M!D1"], 1, 4)
    declaration = {"source": "fractional INDEX fixture", "mapping": {"quotient_remainder": "P"},
                   "axes": {"P": {"position": "M!B1", "size": 2}, "S": {"position": "M!C1", "size": 2}},
                   "lookups": {"M!G3:H4": ["P", "S"]}}
    reference = [[1, 1, 11], [2, 1, 21], [1, 2, 12], [2, 2, 22]]

    def run(model, *options):
        result = subprocess.run([sys.executable, "-E", "-S", str(model), *options], text=True,
                                input="1\n2\n3\n4\n", capture_output=True, check=True)
        return list(map(json.loads, result.stdout.splitlines()))

    baseline, python, rust, cuda = [tmp_path / name for name in ("legacy.py", "model.py", "model.rs", "cuda")]
    write_selector_model(source, baseline, *args)
    assert run(baseline) == reference
    receipt = prepare_selector_evidence(source, *args, declaration)
    for writer, path in ((write_selector_model, python), (write_selector_model, rust), (write_selector_hybrid, cuda)):
        writer(source, path, *args, evidence=receipt)
    assert run(python) == run(cuda / "batch.py", "cpu") == reference
    constraints = _constraints(python, "#")
    device_plan = json.loads((cuda / "plan.json").read_bytes())
    assert constraints == _constraints(rust, "//") == device_plan["execution_constraints"]
    assert 2 in device_plan["device_targets"]
    assert constraints["scope"]["lookup_roles"]["m!g3:h4"] == ["P", "S"]

    sheet["D1"] = f"=INDEX(G3:H4,{row}+1.25,{column}+0.75)"
    book.save(source)
    receipt["binding"]["source_sha256"] = sha256(source.read_bytes()).hexdigest()
    receipt["sha256"] = _digest({key: value for key, value in receipt.items() if key != "sha256"})
    with pytest.raises(ValueError, match="INDEX row or column differs"):
        write_selector_model(source, tmp_path / "wrong.py", *args, evidence=receipt)

    sheet["B1"] = "=MOD(A1-1,2)+1.25"
    book.save(source)
    book.close()
    with pytest.raises(ValueError, match="coordinate differs from the bound P output"):
        prepare_selector_evidence(source, *args, declaration)


def _partition_workbook(path, *, faults=False):
    book = Workbook()
    sheet = book.active
    sheet.title = "M"
    for address, value in {"A1": 1, "B1": "=MOD(A1-1,2)+1", "C1": "=(A1-B1)/2+1",
                           "E1": "=IF(B1=1,10,20)", "D1": "=INDEX(G3:H4,B1,C1)",
                           "G3": 11, "H3": 12, "G4": 21, "H4": 22}.items():
        sheet[address] = value
    if faults:
        sheet["E1"] = "=IF(B1=1,10,20/(C1-2))"
        sheet["D1"] = "=ROUND(INDEX(G3:H4,B1,C1)/(A1-3),2)"
    book.save(path)
    book.close()
    args = ("M!A1", ["M!B1", "M!C1", "M!E1", "M!D1"], 1, 4)
    declaration = {"source": "synthetic partition order", "mapping": {"quotient_remainder": "P"},
                   "axes": {"P": {"position": "M!B1", "size": 2}, "S": {"position": "M!C1", "size": 2}},
                   "lookups": {"M!G3:H4": ["P", "S"]}}
    return args, declaration


@pytest.mark.parametrize("faults", [False, True])
def test_selector_hybrid_reports_partition_and_serial_replay(tmp_path, faults):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
    from test_selector_hybrid import _isolated

    source = tmp_path / "partition.xlsx"
    args, declaration = _partition_workbook(source, faults=faults)
    evidence = prepare_selector_evidence(source, *args, declaration)
    python, rust, hybrid = [tmp_path / name for name in ("model.py", "model.rs", "hybrid")]
    write_selector_model(source, python, *args, evidence=evidence)
    write_selector_model(source, rust, *args, evidence=evidence)
    write_selector_hybrid(source, hybrid, *args, evidence=evidence)
    plan = json.loads((hybrid / "plan.json").read_bytes())
    constraints = _constraints(python, "#")
    assert constraints == _constraints(rust, "//") == plan["execution_constraints"]
    members = constraints["schedule"]["ordered_members"]
    assert members == ["m!b1", "m!c1", "m!e1", "m!d1"]
    variant = plan["generated_variant"]
    assert variant["execution_phases"] == ["host_route", "device_kernel", "writeback"]
    assert [members[i] for i in variant["host_step_ordinals"]] == ["m!b1", "m!c1", "m!d1"]
    assert [members[i] for i in variant["device_step_ordinals"]] == ["m!e1"]
    assert variant["host_target_ordinals"] == [0, 1, 3]
    assert variant["target_ordinals"] == [2]
    assert variant["device_error_flag_ordinal"] == 1
    assert variant["serial_replay"] == {"entrypoint": "model.calculate",
                                       "order": "execution_constraints.schedule.ordered_members",
                                       "host_routing_error": "shard_prefix_through_failed_request",
                                       "device_error_flag": "first_flagged_request_in_original_order"}

    if not faults:
        legacy = tmp_path / "legacy"
        write_selector_hybrid(source, legacy, *args)
        legacy_plan = json.loads((legacy / "plan.json").read_bytes())
        assert "execution_constraints" not in legacy_plan and "generated_variant" not in legacy_plan
        assert all(legacy_plan[key] == plan[key] for key in legacy_plan.keys() - {"files"})
        assert set(legacy_plan["files"]) == set(plan["files"])
        for name in legacy_plan["files"].keys() - {"model.py"}:
            assert legacy_plan["files"][name] == plan["files"][name]
        _isolated(legacy, """
with batch.SelectorModel() as runner:
    assert runner.run([4, 1, 4], "cpu") == [[2, 2, 20, 22], [1, 1, 10, 11], [2, 2, 20, 22]]
""")
    source.unlink()
    _isolated(hybrid, f"""
faults = {faults!r}
launches = []
replayed = []
calculate = batch.model.calculate

def trace_serial(n):
    replayed.append(n)
    return calculate(n)

class Device:
    def close(self):
        pass

    def execute(self, group, packed, stats):
        launches.append(group["lanes"])
        stats["synchronized_round_trips"] += 1
        stats["kernel_count"] += 1
        offset = group["cached"] + 1
        width = (group["input_bytes"] // 8 - offset) // group["id"]
        output = [0.] * group["members"]
        for lane in range(group["lanes"]):
            n, p, *_ = packed[offset + lane*width:offset + (lane+1)*width]
            output[2*lane:2*lane+2] = [10 if p == 1 else 20, int(faults and n == 4)]
        return output

batch.model.calculate = trace_serial
batch._Device = Device
with batch.SelectorModel() as runner:
    if faults:
        for requests, dispatched in (([4, 3], []), ([1, 4], [2])):
            launches.clear()
            replayed.clear()
            try:
                runner.run(requests, "require-device")
            except (ArithmeticError, ValueError) as exc:
                assert "M!E1: / #DIV/0!" in str(exc), str(exc)
                assert launches == dispatched and replayed == [4]
            else:
                raise AssertionError("expected the original first error")
    else:
        assert batch.model.route(4) == ([2, 2, None, 22], [4, 2])
        rows = {{1: [1, 1, 10, 11], 2: [2, 1, 20, 21], 3: [1, 2, 10, 12], 4: [2, 2, 20, 22]}}
        tile = runner.plan["generated_variant"]["shard_capacity"]
        requests = [4, 1, 2, 3] * (tile // 4) + [2, 1]
        assert runner.run(requests, "require-device") == [rows[n] for n in requests]
        assert launches == [tile, 2] and not replayed
""")


@pytest.mark.parametrize("unknown, forged_roles", [("row", ["P", "P"]), ("column", ["S", "S"])])
@pytest.mark.parametrize(("writer", "name"), [
    pytest.param(write_selector_model, "model.py", id="standalone"),
    pytest.param(write_selector_hybrid, "hybrid", id="hybrid"),
])
def test_selector_checks_known_index_dimension_when_other_is_unproved(tmp_path, unknown, forged_roles, writer, name):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source = tmp_path / "partial-coordinate.xlsx"
    _, declaration = _partition_workbook(source)
    args = ("M!A1", ["M!B1", "M!C1", "M!D1"], 1, 4)
    book = load_workbook(source)
    row = "ROUND(B1,0)" if unknown == "row" else "B1"
    column = "ROUND(C1,0)" if unknown == "column" else "C1"
    book.active["D1"] = f"=INDEX(G3:H4,{row},{column})"
    book.save(source)
    book.close()

    receipt = prepare_selector_evidence(source, *args, declaration)
    output = tmp_path / name
    writer(source, output, *args, evidence=receipt)
    if output.is_dir():
        proof = json.loads((output / "plan.json").read_bytes())["execution_constraints"]
        command = [str(output / "batch.py"), "cpu"]
    else:
        proof = _constraints(output, "#")
        command = [str(output)]
    assert "m!g3:h4" not in proof["scope"]["lookup_roles"]
    assert proof["scope"]["unproved_lookup_roles"]["m!g3:h4"] == "INDEX coordinate could not be verified"
    assert "m!d1" not in proof["candidates"]["reuse"]["eligible"]
    result = subprocess.run([sys.executable, "-E", "-S", *command], text=True, input="1\n2\n3\n4\n",
                            capture_output=True, check=True)
    assert list(map(json.loads, result.stdout.splitlines())) == [
        [1, 1, 11], [2, 1, 21], [1, 2, 12], [2, 2, 22]]

    forged = deepcopy(receipt)
    forged["declaration"]["lookups"]["M!G3:H4"] = forged_roles
    forged["sha256"] = _digest({key: value for key, value in forged.items() if key != "sha256"})
    rejected = tmp_path / ("wrong-" + name)
    with pytest.raises(ValueError, match="INDEX row or column differs from its bound coordinate"):
        writer(source, rejected, *args, evidence=forged)
    assert not rejected.exists()


@pytest.mark.parametrize("shock", [False, True])
def test_batch_reuses_only_proved_premium_and_real_rate_positions(tmp_path, shock):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source = tmp_path / "staircase.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Rates"
    # Policies 1 and 2 share a rate interval whose boundary is not a projection anniversary.
    sheet["A1"], sheet["B2"], sheet["C2"] = 1, "=MOD(A1-1,3)+1", "=(A1-B2)/3+1"
    sheet["D2"] = "=IF(45000+B2*15<45034,1,2)"
    sheet["E2"] = "=INDEX(H4:H5,D2)"
    sheet["F2"] = "=ROUND(E2*B2" + ("*C2" if shock else "") + ",2)"
    sheet["G2"], sheet["H2"] = "=ROUND(F2+2*C2,2)", "=F2+G2"
    sheet["H4"], sheet["H5"] = 1.125, 2.125
    book.save(source)
    book.close()
    args = ("Rates!A1", ["Rates!" + col + "2" for col in "BCDFGH"], 1, 6)
    declaration = {"source": "staircase outside the policy anniversary",
                   "mapping": {"quotient_remainder": "P"}, "lookups": {},
                   "axes": {"P": {"position": args[1][0], "size": 3},
                            "S": {"position": args[1][1], "size": 2}}}
    proof = prepare_selector_evidence(source, *args, declaration)
    output = tmp_path / "model.py"
    write_selector_model(source, output, *args, evidence=proof)
    rust, hybrid = tmp_path / "model.rs", tmp_path / "cuda"
    write_selector_model(source, rust, *args, evidence=proof)
    write_selector_hybrid(source, hybrid, *args, evidence=proof)
    effective, constraints = _effective_reuse(output, rust, hybrid, proof)
    assert "rates!e2" in constraints["candidates"]["reuse"]["rejections"]
    assert "rates!e2" in effective["groups_by_axis"]["P"]
    assert effective["physical_indexes"]["T0"] == {
        "source": "rates!h4:h5", "shape": [2, 1], "mode": "checked_immutable_cell",
        "coordinate_role": None, "members": constraints["groups"]["rates!e2"]["members"],
    }
    if shock:
        assert "rates!f2" in effective["per_request_groups"]["varies_on_both_axes"]
    else:
        assert "rates!f2" in effective["groups_by_axis"]["P"]
    if not shock and shutil.which("rustc"):
        book = load_workbook(source)
        sheet = book.active
        sheet["G2"] = f"=IF(A1=6,1/(A1-6),{sheet['G2'].value[1:]})"
        book.save(source)
        book.close()
        guarded = prepare_selector_evidence(source, *args, declaration)
        write_selector_model(source, tmp_path / "guarded.rs", *args, evidence=guarded)
    source.unlink()
    code = """
from decimal import Decimal, ROUND_HALF_UP
import model

shock = %r
order = [5, 1, 3, 4, 2, 6]
expected = []
for n in order:
    p, s = (n - 1) %% 3 + 1, (n - 1) // 3 + 1
    row = 1 if 45000 + 15 * p < 45034 else 2
    raw = (Decimal('1.125') if row == 1 else Decimal('2.125')) * p * (s if shock else 1)
    premium = raw.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    scenario = float(premium + 2 * s)
    expected.append([p, s, row, float(premium), scenario, float(premium) + scenario])
assert [model.calculate(n) for n in order] == expected
with model.batch() as scope:
    assert scope.run(order[:3]) + scope.run(order[3:]) == expected
    assert scope.stats["rounds"] == (6 if shock else 3)
    assert scope.stats["index_reads"] == 0
    assert scope.stats["formula_evaluations_by_axes"]["PS"] > 0
    try:
        scope.run([1, False])
    except ValueError:
        pass
    else:
        raise AssertionError('invalid input warmed the batch')
    assert scope.run(order) == expected
    assert scope.stats["rounds"] == (12 if shock else 9)
    assert scope.stats["index_reads"] == 2 and scope.stats["interval_updates"] == 2
    assert scope.stats["formula_reuses_by_axes"]["P"] > 0
assert not scope.entries
with model.batch(cache_entries=0) as scope:
    assert scope.run(order) == expected
    assert scope.stats["rounds"] == 12 and scope.stats["index_reads"] == 6
if hasattr(model, "route_batch"):
    for budget, rounds, reads in ((0, 12, 6), (64, 12 if shock else 9, 2)):
        with model.batch(cache_entries=budget) as scope:
            scope.start()
            assert [model.route_batch(n, scope) for n in order] == [model.route(n) for n in order]
            scope.finish()
            assert scope.stats["rounds"] == rounds and scope.stats["index_reads"] == reads
""" % shock
    for folder in (tmp_path, hybrid):
        subprocess.run([sys.executable, "-B", "-S", "-c", code], cwd=folder, check=True, timeout=30)
    if os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"):
        subprocess.run([sys.executable, "-B", "-c", code + """
from batch import SelectorModel
with SelectorModel() as runner:
    for budget, rounds, reads in ((0, 12, 6), (64, 12 if shock else 9, 2)):
        with runner.batch(cache_entries=budget, columns=False) as scope:
            assert scope.run(order, "require-device") == expected
            assert runner.stats["device_targets"] == [5]
            assert runner.stats["rounds"] == rounds and runner.stats["index_reads"] == reads
"""], cwd=hybrid, check=True, timeout=30)
    if shutil.which("rustc"):
        binary = tmp_path / "model.exe"
        subprocess.run(["rustc", "--edition=2021", str(rust), "-o", str(binary)], check=True, timeout=30)
        order = "5\n1\n3\n4\n2\n6\n"
        prior = subprocess.run([str(binary)], input=order, text=True, capture_output=True, check=True)
        for limit, rounds, index_reads in ((0, 12, 6), (64, 12 if shock else 9, 2)):
            result = subprocess.run([str(binary), "--batch", str(limit)], input=order, text=True,
                                    capture_output=True, check=True, timeout=30)
            assert result.stdout == prior.stdout
            stats = json.loads(result.stderr)
            assert stats["rounds"] == rounds and stats["index_reads"] == index_reads
            assert stats["cache_peak_entries"] <= limit
        if not shock:
            harness = tmp_path / "chunk.rs"
            harness.write_text("""
#[path = "model.rs"] mod model;
#[path = "guarded.rs"] mod guarded;

fn main() {
    let scope = model::SelectorBatch::new(64);
    let first = scope.run(&[5, 1, 3]).unwrap();
    assert_eq!(first.iter().map(|row| row[0]).collect::<Vec<_>>(), [2.0, 1.0, 3.0]);
    assert_eq!(scope.formula_reuses_by_axis()[1], 0);
    let next = scope.run(&[4, 2, 6]).unwrap();
    assert_eq!(next.iter().map(|row| row[0]).collect::<Vec<_>>(), [1.0, 2.0, 3.0]);
    assert!(scope.formula_reuses_by_axis()[1] > 0);
    assert_eq!(scope.run(&[1, 0]).unwrap_err(), "invalid selector batch");
    assert_eq!(scope.run(&[4]).unwrap(), [next[0]]);
    assert_eq!(scope.formula_reuses_by_axis(), [0; 4]);

    let scope = guarded::SelectorBatch::new(64);
    let first = scope.run(&[5]).unwrap();
    let failed = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| scope.run(&[4, 6])));
    assert!(failed.is_err());
    assert_eq!(scope.run(&[5]).unwrap(), first);
    assert_eq!(scope.formula_reuses_by_axis(), [0; 4]);
}
""", encoding="utf-8")
            subprocess.run(["rustc", "--edition=2021", str(harness), "-o", str(binary)], check=True, timeout=30)
            subprocess.run([str(binary)], check=True, timeout=30)


def test_unproved_index_and_its_dependents_run_for_every_selector(tmp_path):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source = tmp_path / "unproved-index.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "M"
    sheet["A1"], sheet["B1"], sheet["C1"] = 1, "=MOD(A1-1,2)+1", "=(A1-B1)/2+1"
    sheet["D1"], sheet["E1"] = "=INDEX(G3:G4,ROUND(B1,0))", "=D1*2"
    sheet["G3"], sheet["G4"] = 1.125, 2.125
    book.save(source)
    book.close()

    args = ("M!A1", ["M!B1", "M!C1", "M!D1", "M!E1"], 1, 4)
    declaration = {"source": "UNPROVED INDEX coordinate fixture",
                   "mapping": {"quotient_remainder": "P"}, "lookups": {"M!G3:G4": ["P", None]},
                   "axes": {"P": {"position": "M!B1", "size": 2}, "S": {"position": "M!C1", "size": 2}}}
    evidence = prepare_selector_evidence(source, *args, declaration)
    python, rust, hybrid = [tmp_path / name for name in ("model.py", "model.rs", "cuda")]
    write_selector_model(source, python, *args, evidence=evidence)
    write_selector_model(source, rust, *args, evidence=evidence)
    write_selector_hybrid(source, hybrid, *args, evidence=evidence)
    effective, proof = _effective_reuse(python, rust, hybrid, evidence)
    assert proof["scope"]["unproved_lookup_roles"] == {"m!g3:g4": "INDEX coordinate could not be verified"}
    assert {"m!d1", "m!e1"}.isdisjoint(proof["candidates"]["reuse"]["eligible"])
    assert {"m!d1", "m!e1"} <= set(effective["per_request_groups"]["unproved_lookup"])
    assert effective["physical_indexes"]["T0"]["mode"] == "per_request"
    assert effective["physical_indexes"]["T0"]["reason"] == proof["scope"]["unproved_lookup_roles"]["m!g3:g4"]

    code = """
import model
order = [1, 4, 2, 3]
reference = [[1,1,1.125,2.25], [2,2,2.125,4.25], [2,1,2.125,4.25], [1,2,1.125,2.25]]
assert [model.calculate(n) for n in order] == reference
for enabled in (False, True):
    with model.batch(reuse=enabled) as scope:
        assert scope.run(order) == reference
        assert scope.stats['index_reads'] == scope.stats['rounds'] == 4
        assert scope.stats['interval_updates'] == 0
        assert scope.stats['formula_evaluations_by_axes']['PS'] == 8
    if hasattr(model, 'route_batch'):
        with model.batch(reuse=enabled) as scope:
            scope.start()
            assert [model.route_batch(n, scope) for n in order] == [model.route(n) for n in order]
            scope.finish()
            assert scope.stats['index_reads'] == scope.stats['rounds'] == 4
            assert scope.stats['interval_updates'] == 0
"""
    for folder in (tmp_path, hybrid):
        subprocess.run([sys.executable, "-B", "-S", "-c", code], cwd=folder, check=True, timeout=30)
    if shutil.which("rustc"):
        binary = tmp_path / "model.exe"
        subprocess.run(["rustc", "--edition=2021", str(rust), "-o", str(binary)], check=True, timeout=30)
        plain = subprocess.check_output([str(binary)], input="1\n4\n2\n3\n", text=True)
        for budget in ("0", "64"):
            result = subprocess.run([str(binary), "--batch", budget], input="1\n4\n2\n3\n", text=True,
                                    capture_output=True, check=True, timeout=30)
            assert result.stdout == plain
            stats = json.loads(result.stderr)
            assert stats["index_reads"] == stats["rounds"] == 4
            assert stats["interval_updates"] == 0 and stats["formula_evaluations_fixed_p_s_ps"][3] == 8
