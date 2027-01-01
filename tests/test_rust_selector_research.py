import json
import os
from pathlib import Path
import runpy
import shutil
import signal
import subprocess
import sys

from openpyxl import Workbook, load_workbook
import pytest
from test_selector_evidence import _workbook

from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from excel_to_act.steps.step4.selector_hybrid import _partition
from tools.research.issue153.fixtures import (
    B_COLUMNS, B_INPUT, B_TARGETS, C_COLUMNS, C_INPUT, C_TARGETS,
    _b_workbook, _c_workbook, b_reference, c_reference,
)
from tools.research.issue153.protocol import Difference, compare_selector, read_rows, write_rows
from tools.research.issue157.fixtures import TERMS, fixture
from tools.research.issue165.generate import generate
from tools.research.issue165.replay import _identifier_projection, check_contract, compile_bundle, verify_attempt


TRACE = Path(__file__).parents[1] / "tools/research/actuarial-series/trace_formula.py"


def compile_selector(root, bundle, *, tests=False):
    rustc = shutil.which("rustc")
    if rustc is None:
        pytest.skip("native selector tests require rustc")
    name = "test-selector" if tests else "selector"
    if os.name == "nt":
        name += ".exe"
    program = root / name
    flags = ["--test"] if tests else ["-O"]
    process = subprocess.run(
        [rustc, "--edition=2021", "-Awarnings", *flags, bundle / "selector.rs", "-o", program],
        capture_output=True, text=True,
    )
    assert process.returncode == 0, process.stderr
    return program


def run(program, name, requests, *, mode="cpu", variant="full", repeats=1, budget=2**20):
    path = program.with_name(name)
    inputs = path.with_suffix(".txt")
    inputs.write_text("".join(f"{selector}\n" for selector in requests), encoding="ascii")
    result = subprocess.run(
        [program, mode, variant, path, str(repeats), str(budget), inputs], cwd=program.parent,
        env={"PATH": ""}, text=True, capture_output=True,
    )
    return path, result


def attempt(path, iteration=1, *, state="complete"):
    return path / str(iteration) / state


def test_compile_isolated_two_period_trace_and_target_partition(tmp_path):
    trace = runpy.run_path(str(TRACE))
    workbook = tmp_path / "source.xlsx"
    trace["workbook"](workbook)
    original_bytes = workbook.read_bytes()
    original = tmp_path / "original"
    full = generate(workbook, original, *trace["ARGS"])
    assert full["device_targets"] == list(range(5, 13))
    single = generate(workbook, tmp_path / "single", "M!A1", ["M!D3"], 1, 3)
    assert (single["host_steps"], single["device_steps"]) == (4, 3)
    trace["workbook"](workbook, round_last=True)
    rounded = generate(workbook, tmp_path / "rounded", "M!A1", ["M!D3"], 1, 3)
    assert (rounded["host_steps"], rounded["device_steps"]) == (7, 0)
    workbook.unlink()
    rounded_binary = compile_selector(tmp_path, tmp_path / "rounded")
    refused, forced = run(rounded_binary, "forced-no-target", [1], mode="require-device")
    assert forced.returncode
    assert not attempt(refused).exists()
    failure = json.loads((refused / "1/failure.json").read_bytes())
    assert failure["device_rows"] == 0
    assert "no_device_targets" in failure["error"]
    amount_order = [3, 1, 2, 1]
    amounts, process = run(rounded_binary, "rounded-amounts", amount_order)
    assert process.returncode == 0, process.stderr
    reference = tmp_path / "amount-reference.jsonl"
    write_rows(reference, ([trace["REF"][n][-1]] for n in amount_order))
    contract = {"targets": ["M!D3"], "columns": ["amount"], "id_columns": 0, "tolerance": 1e-6}
    report = verify_attempt(tmp_path / "rounded", amounts / "1", amounts.with_suffix(".txt"),
                            contract, {"independent": reference})
    assert report["checks"]["independent"]["checked"] == len(amount_order)
    assert report["execution"]["period_group_members_per_row"] is None
    isolated = tmp_path / "isolated"
    isolated.mkdir()
    program = compile_selector(isolated, original)
    shutil.rmtree(original)
    ordered = [3, 2, 1, 2]
    path, process = run(program, "two-month", ordered, repeats=2, mode="auto")
    assert process.returncode == 0, process.stderr
    for iteration in (1, 2):
        result = attempt(path, iteration)
        assert list(read_rows(result / "rows.jsonl")) == [trace["REF"][n] for n in ordered]
        stats = json.loads((result / "stats.json").read_bytes())
        assert stats["actual"] == "cpu"
        assert stats["device_rows"] == 0
        assert stats["reason"] == "auto_requires_qualified_evidence"
        assert stats["processes"] == 1
    workbook.write_bytes(original_bytes)
    book = load_workbook(workbook)
    book["M"]["M1"] = -1.125
    book.save(workbook)
    book.close()
    changed = tmp_path / "changed"
    changed_plan = generate(workbook, changed, *trace["ARGS"])
    assert changed_plan["tables_sha256"] != full["tables_sha256"]
    changed_program = compile_selector(changed, changed)
    path, process = run(changed_program, "changed", [1])
    assert process.returncode == 0, process.stderr
    row = next(read_rows(attempt(path) / "rows.jsonl"))
    assert (row[4], row[-1]) == (-1.13, -67.8)
    workbook.write_bytes(original_bytes)
    restored = generate(workbook, tmp_path / "restored", *trace["ARGS"])
    assert restored["ordered_sha256"] == full["ordered_sha256"]
    path, process = run(program, "restored", [1])
    assert process.returncode == 0, process.stderr
    assert list(read_rows(attempt(path) / "rows.jsonl")) == [trace["REF"][1]]

    path, process = run(program, "invalid", [1, 2, 0])
    assert process.returncode
    assert not attempt(path).exists()
    assert json.loads((path / "1/failure.json").read_bytes())["position"] == 3
    path, process = run(program, "too-small", [1, 2], budget=8)
    assert process.returncode
    assert not attempt(path).exists()


def test_noninsurance_order_and_independent_first_difference(tmp_path):
    book = Workbook()
    _c_workbook(book)
    names = list(C_COLUMNS)
    path = tmp_path / "loan.xlsx"
    book.save(path)
    book.close()
    bundle = tmp_path / "loan"
    generate(path, bundle, C_INPUT, list(C_TARGETS), 1, 4)
    program = compile_selector(tmp_path, bundle)
    expected = [4, 1, 3, 4]
    path, process = run(program, "loan-run", expected)
    assert process.returncode == 0, process.stderr
    actual = list(read_rows(attempt(path) / "rows.jsonl"))
    reference = [c_reference(n) for n in expected]
    contract = {"columns": names, "id_columns": 1, "tolerance": 1e-6}
    check = compare_selector(actual, reference, expected, contract, names)
    assert check["checked"] == len(expected) * (len(names) - 1)
    first, second = actual[0][1:], actual[1][1:]
    actual[0][1:], actual[1][1:] = second, first
    with pytest.raises(Difference) as caught:
        compare_selector(actual, reference, expected, contract, names)
    assert caught.value.detail["position"] == 1


def test_verified_reuse_and_period_bounds_in_one_program(tmp_path):
    source = tmp_path / "loan.xlsx"
    args, declaration = fixture(source, loan=True)
    evidence = prepare_selector_evidence(source, *args, declaration)
    bundle = tmp_path / "bundle"
    plan = generate(source, bundle, *args, evidence=evidence)
    assert {"full", "reuse", "bounded", "reuse-bounded"} <= set(plan["variants"]["cpu"])
    assert "bounded" not in plan["variants"]["require-device"]
    fixture(source, loan=True, all_long=True)
    with pytest.raises(ValueError, match="stale selector evidence"):
        generate(source, tmp_path / "stale", *args, evidence=evidence)
    rustc = shutil.which("rustc")
    if rustc is None:
        pytest.skip("native selector tests require rustc")
    program = tmp_path / ("selector.exe" if os.name == "nt" else "selector")
    compile_bundle(bundle, program, rustc)
    ids = [*reversed(range(args[-2], args[-1] + 1)), args[-2] + 2]
    outputs, stats = {}, {}
    for variant in plan["variants"]["cpu"]:
        path, process = run(program, variant, ids, variant=variant)
        assert process.returncode == 0, process.stderr
        outputs[variant] = list(read_rows(attempt(path) / "rows.jsonl"))
        stats[variant] = json.loads((attempt(path) / "stats.json").read_bytes())
    assert all(rows == outputs["full"] for rows in outputs.values())
    assert stats["reuse"]["formula_reuses_fixed_p_s_ps"][1] > 0
    assert stats["bounded"]["omitted_group_periods"] > 0
    assert stats["bounded"]["formula_reuses_fixed_p_s_ps"] == [0] * 4
    per_row = sum(len(group["members"]) for group in plan["period_bounds"]["groups"])
    assert per_row == 720
    for variant, receipt in stats.items():
        assert receipt["period_group_members_per_row"] == per_row
        retained, omitted = receipt["processed_group_periods"], receipt["omitted_group_periods"]
        assert retained + omitted == per_row * len(ids)
        if variant in ("full", "reuse"):
            assert omitted == 0

    expected = []
    for selector, row in zip(ids, outputs["full"], strict=True):
        policy, scenario = (selector - args[-2]) % len(TERMS), (selector - args[-2]) // len(TERMS)
        term = TERMS[policy]
        months = max(0, min(240, term))
        delay = (2 * scenario) if term > 0 else 0
        has_fee = 1 <= term + delay <= 240
        balances = [6000 - 20 * month for month in range(1, months + 1)]
        expected.append([policy + 1, scenario + 1, sum(balances),
                         sum(20 + balance / 100 for balance in balances) + 3 * has_fee,
                         3 * has_fee, balances[-1] if months == 240 else 0])
        assert row == pytest.approx(expected[-1], abs=1e-6)
    reference = tmp_path / "loan-reference.jsonl"
    write_rows(reference, expected)
    contract = {"targets": args[1], "columns": args[1], "id_columns": 2, "tolerance": 1e-6}
    report = verify_attempt(bundle, tmp_path / "bounded/1", tmp_path / "bounded.txt",
                            contract, {"independent": reference})
    assert report["checks"]["independent"]["checked"] == len(ids) * 4

    if hasattr(os, "sched_getaffinity"):
        from tools.research.issue165.measure import run_pairs

        directory = tmp_path / "paired"
        paired = run_pairs(
            bundle, program, directory, tmp_path / "full.txt", contract, {"independent": reference},
            cpu_ids=[min(os.sched_getaffinity(0))], memory_bytes=2**30, temp_bytes=2**20,
            rounds=3, resident_rounds=11, resident_sessions=3,
            candidate_mode="cpu", candidate_variant="bounded",
        )
        assert paired["all_reconciled_within_budget"]
        rounds = list(read_rows(directory / "rounds.jsonl"))
        for arm, summary in paired["timings"]["resident"].items():
            first = [record for record in rounds
                     if record["arm"] == arm and record["scope"] == "resident" and record["round"] == 1]
            assert [record["session"] for record in first] == [1, 2, 3]
            assert len({record["execution"]["pid"] for record in first}) == 3
            assert summary["session_first_ns"] == [record["execution"]["api_ns"] for record in first]
            assert summary["following_count"] == 30


def test_native_error_and_collect_guards(tmp_path):
    file = tmp_path / "arithmetic.xlsx"
    book = Workbook()
    book.active.title = "Sheet"
    book.active["A1"] = 1
    book.active["B1"] = "=IF(A1=2,1/(A1-2),A1*3)"
    book.active["C1"] = "=ROUND((A1-2)*1.5,0)"
    book.active["D1"] = "=IF(C1<0,7,IF(C1=0,9,11))"
    book.save(file)
    book.close()
    bundle = tmp_path / "arith"
    generate(file, bundle, "Sheet!A1", ["Sheet!A1", "Sheet!B1", "Sheet!C1", "Sheet!D1"], 1, 4)
    program = compile_selector(tmp_path, bundle)
    path, process = run(program, "threshold", [1, 3])
    assert process.returncode == 0, process.stderr
    assert list(read_rows(attempt(path) / "rows.jsonl")) == [[1, 3, -2, 7], [3, 9, 2, 11]]
    path, process = run(program, "error", [1, 2])
    assert process.returncode
    assert not attempt(path).exists()
    failure = json.loads((path / "1/failure.json").read_bytes())
    assert failure["position"] == 2
    assert "#DIV/0!" in failure["error"]
    tester = compile_selector(tmp_path, bundle, tests=True)
    process = subprocess.run([tester], check=True, capture_output=True, text=True)
    assert "collect_checks_transport_and_valid_lanes" in process.stdout


def test_partition_keeps_proven_cross_period_group_together():
    steps = [
        ("M!A2", ("+", ("input",), ("literal", 1.0))),
        ("M!A3", ("+", ("slot", 0), ("literal", 1.0))),
        ("M!B1", ("ROUND", ("slot", 0), 2)),
    ]
    outputs = [("slot", 1), ("slot", 2)]
    assert _partition(steps, outputs)[3] == [0]
    host, _, _, direct, _ = _partition(steps, outputs, period_groups=[{0, 1}])
    assert host == {0, 1, 2}
    assert direct == []


def test_amount_swap_preserves_identifiers_and_total_but_is_quarantined(tmp_path):
    workbook = tmp_path / "source.xlsx"
    book = Workbook()
    _b_workbook(book)
    book.save(workbook)
    book.close()
    bundle = tmp_path / "bundle"
    generate(workbook, bundle, B_INPUT, list(B_TARGETS), 1, 9)
    program = compile_selector(tmp_path, bundle)
    requests = [2, 7, 2]
    run_dir, process = run(program, "corrupted", requests)
    assert process.returncode == 0, process.stderr
    output = attempt(run_dir) / "rows.jsonl"
    rows = list(read_rows(output))
    identifiers = [row[:2] for row in rows]
    total = sum(row[-1] for row in rows)
    rows[0][2], rows[1][2] = rows[1][2], rows[0][2]
    assert [row[:2] for row in rows] == identifiers
    assert sum(row[-1] for row in rows) == total
    output.unlink()
    write_rows(output, rows)
    receipt_path = output.with_name("stats.json")
    receipt = json.loads(receipt_path.read_bytes())
    receipt["output_bytes"] = output.stat().st_size
    receipt_path.write_text(json.dumps(receipt), encoding="ascii")
    reference = tmp_path / "reference.jsonl"
    write_rows(reference, (b_reference(n) for n in requests))
    contract = {"targets": list(B_TARGETS), "columns": list(B_COLUMNS), "id_columns": 2,
                "policies": 3, "scenarios": 3, "tolerance": 1e-6}
    with pytest.raises(Difference, match="position 1, metric net_year_1"):
        verify_attempt(bundle, run_dir / "1", run_dir.with_suffix(".txt"), contract,
                       {"synthetic_independent": reference})
    assert not attempt(run_dir).exists()
    assert (attempt(run_dir, state="quarantine") / "rows.jsonl").exists()
    saved = json.loads((run_dir / "1/reconciliation.json").read_bytes())
    assert saved["first_difference"]["position"] == 1


@pytest.mark.skipif(not hasattr(os, "sched_getaffinity"), reason="the pair runner uses Linux process affinity")
def test_cold_wait_still_enforces_a_real_timeout(tmp_path):
    from tools.research.issue165.measure import _wait_for_process

    with (tmp_path / "child.log").open("wb") as stream:
        command = [sys.executable, "-c", "import time; print('child', flush=True); time.sleep(5)"]
        code, wall_ns, expired = _wait_for_process(command, stream, 0.25)
    assert expired and code == -signal.SIGKILL
    assert 150_000_000 <= wall_ns < 3_000_000_000
    assert (tmp_path / "child.log").read_bytes() == b"child\n"


def test_verified_identifier_projection_checks_declared_order_and_explicit_map():
    targets = ["Loan!C1", "Loan!B1", "Loan!D1"]
    contract = {"targets": targets, "columns": ["scenario", "policy", "amount"], "id_columns": 2,
                "tolerance": 1e-6}
    scope = {
        "bounds": [7, 9],
        "identities": {"P": {"position_output": "loan!b1"}, "S": {"position_output": "loan!c1"}},
        "coordinate_map": {"sizes": {"P": 2, "S": 2}, "explicit": [[7, 2, 1], [8, 1, 2], [9, 2, 2]]},
    }
    plan = {"targets": targets, "selector": "Loan!A1", "execution_constraints": {"scope": scope}}
    project_ids = _identifier_projection(contract, plan)
    requests, reference = [8, 7, 8], [[2, 1, 44], [1, 2, 33], [2, 1, 44]]
    assert compare_selector(reference, reference, requests, contract, contract["columns"],
                            project_ids=project_ids)["checked"] == 3
    with pytest.raises(Difference, match="position 1, scenario"):
        compare_selector([[1, 2, 44], *reference[1:]], reference, requests, contract, contract["columns"],
                         project_ids=project_ids)
    with pytest.raises(Difference, match="position 1, reference identifiers"):
        compare_selector(reference, [[1, 2, 44], *reference[1:]], requests, contract, contract["columns"],
                         project_ids=project_ids)
    wrong = [targets[0], targets[2], targets[1]]
    with pytest.raises(Difference, match="identifier target order"):
        _identifier_projection({**contract, "targets": wrong}, {**plan, "targets": wrong})


@pytest.fixture
def rounded_amount_selector(tmp_path):
    trace = runpy.run_path(str(TRACE))
    workbook = tmp_path / "rounded.xlsx"
    trace["workbook"](workbook, round_last=True)
    bundle = tmp_path / "rounded-amount-bundle"
    targets = ["M!D3"]
    generate(workbook, bundle, "M!A1", targets, 1, 3)
    contract = {"targets": targets, "columns": ["amount"], "id_columns": 0, "tolerance": 1e-6}
    return bundle, compile_selector(tmp_path, bundle), contract


def test_verify_binds_equal_amounts_to_the_executed_selectors(tmp_path, rounded_amount_selector):
    bundle, program, contract = rounded_amount_selector
    run_dir, process = run(program, "executed", [2])
    assert process.returncode == 0, process.stderr
    supplied, reference = tmp_path / "other-request.jsonl", tmp_path / "amounts.jsonl"
    write_rows(supplied, [3])
    write_rows(reference, [[0]])
    with pytest.raises(Difference, match="position 1, executed selector") as failed:
        verify_attempt(bundle, run_dir / "1", supplied, contract, {"independent": reference})
    assert failed.value.detail == {"position": 1, "field": "executed selector", "expected": 2, "actual": 3}
    assert (attempt(run_dir, state="quarantine") / "requests.bin").read_bytes() == (2).to_bytes(8, "little")
    assert not attempt(run_dir).exists()

    same_run, process = run(program, "normalized", ["  +0002  ", 3, 2])
    assert process.returncode == 0, process.stderr
    same_order, reference = tmp_path / "same-order.txt", tmp_path / "same-amounts.jsonl"
    same_order.write_bytes("\u00a0002\u00a0\r\n+0003\n 2".encode())
    write_rows(reference, [[0], [0], [0]])
    references = {"independent": reference}
    result = verify_attempt(bundle, same_run / "1", same_order, contract, references)
    assert result["checks"]["independent"]["checked"] == 3
    assert verify_attempt(bundle, same_run / "1", same_run.with_suffix(".txt"), contract, references) == result
    published = attempt(same_run)
    stats = result["execution"]
    assert stats["input_spool_bytes"] == (published / "requests.bin").stat().st_size == 24
    stored_bytes = sum((published / filename).stat().st_size
                       for filename in ("requests.bin", "rows.jsonl", "stats.json"))
    assert stored_bytes <= stats["temp_peak_bytes"] <= stats["temp_limit_bytes"]


@pytest.mark.parametrize("scenario_key", [False, True])
def test_verify_distinguishes_verified_keys_from_axis_positions(tmp_path, scenario_key):
    source = tmp_path / "shipping.xlsx"
    (selector, original, lower, upper), declaration, expected = _workbook(source, shifted=True)
    scenario_target = original[1]
    if scenario_key:
        book = load_workbook(source)
        sheet = book["Shipping"]
        sheet["L3"] = "=INDEX(V8:W8,1,H3)"
        sheet["V8"], sheet["W8"] = 43, 77
        book.save(source)
        book.close()
        scenario_target = "Shipping!L3"
        declaration["axes"]["S"].update(keys="Shipping!V8:W8", identity=scenario_target)
    targets = [original[2], scenario_target, original[0], original[3]]
    if scenario_key:
        targets.append(original[1])
    contract_targets = targets
    if not scenario_key:
        targets = ["'Shipping'!$I$3", "'Shipping'!$H$3", "'Shipping'!$G$3", "'Shipping'!$J$3"]
    evidence = prepare_selector_evidence(source, selector, targets, lower, upper, declaration)
    bundle = tmp_path / "shipping"
    generate(source, bundle, selector, targets, lower, upper, evidence=evidence)
    program = compile_selector(tmp_path, bundle)
    ids = [10, 7, 9, 7, 8]
    rows = []
    for selector in ids:
        p, s, key, amount = expected[selector - lower]
        rows.append([key, [43, 77][s - 1] if scenario_key else s, p, amount])
        if scenario_key:
            rows[-1].append(s)
    reference = tmp_path / "shipping-reference.jsonl"
    write_rows(reference, rows)
    columns = ["key", "scenario", "policy_position", "amount"]
    if scenario_key:
        columns.append("scenario_position")
    contract = {"targets": contract_targets, "columns": columns, "id_columns": 2, "tolerance": 1e-6}
    output, process = run(program, "keys", ids)
    assert process.returncode == 0, process.stderr
    assert rows[0][0] == rows[1][0] and rows[0][2] != rows[1][2]
    result = verify_attempt(bundle, output / "1", output.with_suffix(".txt"),
                            contract, {"independent": reference})
    assert result["checks"]["independent"]["checked"] == (len(targets) - 2) * len(ids)

    output, process = run(program, "wrong-key", ids)
    assert process.returncode == 0, process.stderr
    wrong = tmp_path / "wrong-key-reference.jsonl"
    rows[0][0] = rows[0][2]
    write_rows(wrong, rows)
    with pytest.raises(Difference, match="position 1, reference identifiers"):
        verify_attempt(bundle, output / "1", output.with_suffix(".txt"), contract, {"independent": wrong})


def test_later_references_preserve_earlier_receipts(tmp_path, rounded_amount_selector):
    bundle, program, contract = rounded_amount_selector
    run_dir, process = run(program, "reference-history", [2])
    assert process.returncode == 0, process.stderr
    requests = run_dir.with_suffix(".txt")
    target = run_dir / "1"
    independent, excel, wrong = (tmp_path / name for name in ("independent.jsonl", "excel.jsonl", "wrong.jsonl"))
    write_rows(independent, [[0]])
    write_rows(excel, [[0.0]])
    write_rows(wrong, [[10]])
    first_refs = {"independent": independent}
    first = verify_attempt(bundle, target, requests, contract, first_refs)
    original = (target / "reconciliation.json").read_bytes()
    assert verify_attempt(bundle, target, requests, contract, first_refs) == first
    full_refs = {"independent": independent, "native_excel": excel}
    added = verify_attempt(bundle, target, requests, contract, full_refs)
    assert added["checks"]["native_excel"]["checked"] == 1
    assert verify_attempt(bundle, target, requests, contract, full_refs) == added
    supplemental = list((target / "reconciliations").glob("*.json"))
    assert len(supplemental) == 1
    additional = supplemental[0].read_bytes()
    with pytest.raises(Difference, match="position 1, metric amount"):
        verify_attempt(bundle, target, requests, contract, {"independent": independent, "native_excel": wrong})
    failure = json.loads((target / "reconciliation_failure.json").read_bytes())
    assert failure["first_difference"]["actual"] == 0
    assert failure["first_difference"]["expected"] == 10
    assert (target / "reconciliation.json").read_bytes() == original
    assert supplemental[0].read_bytes() == additional
    assert not attempt(run_dir).exists()
    assert attempt(run_dir, state="quarantine").exists()


def test_retry_rechecks_a_changed_output_and_keeps_the_original_receipt(tmp_path, rounded_amount_selector):
    bundle, program, contract = rounded_amount_selector
    run_dir, process = run(program, "changed-output", [2])
    assert process.returncode == 0, process.stderr
    target = run_dir / "1"
    independent = tmp_path / "expected.jsonl"
    write_rows(independent, [[0]])
    requests, references = run_dir.with_suffix(".txt"), {"independent": independent}
    verify_attempt(bundle, target, requests, contract, references)
    original = (target / "reconciliation.json").read_bytes()
    output = attempt(run_dir) / "rows.jsonl"
    before = output.read_bytes()
    output.write_bytes(before.replace(b"0.0", b"1.0"))
    assert output.read_bytes() != before and output.stat().st_size == len(before)
    with pytest.raises(Difference, match="position 1, metric amount"):
        verify_attempt(bundle, target, requests, contract, references)
    assert (target / "reconciliation.json").read_bytes() == original
    assert (target / "reconciliation_failure.json").is_file()
    assert (attempt(run_dir, state="quarantine") / "rows.jsonl").is_file()


def test_b_tolerance_bound_rejects_point_zero_zero_five_error_in_native_output(tmp_path):
    book = Workbook()
    _b_workbook(book)
    cell = book.active["E12"]
    cell.value = cell.value + "+0.005"
    source = tmp_path / "source.xlsx"
    book.save(source)
    book.close()
    bundle = tmp_path / "b"
    generate(source, bundle, B_INPUT, list(B_TARGETS), 1, 9)
    rustc = shutil.which("rustc")
    if rustc is None:
        pytest.skip("native selector tests require rustc")
    program = tmp_path / ("selector.exe" if os.name == "nt" else "selector")
    compile_bundle(bundle, program, rustc)
    reference = tmp_path / "reference.jsonl"
    write_rows(reference, [b_reference(1)])
    contract = {"targets": list(B_TARGETS), "columns": list(B_COLUMNS), "id_columns": 2,
                "policies": 3, "scenarios": 3, "tolerance": 1e-6}

    labels = list(B_COLUMNS)
    labels[2] = "Net Year 1"
    relabeled = {**contract, "columns": labels, "tolerance": .01}
    for name, declared, first_difference in (
        ("within-cap", contract, "position 1, metric net_year_1"),
        ("loosened", {**contract, "tolerance": .01}, "position 0, B absolute tolerance"),
        ("relabeled", relabeled, "position 0, B columns"),
    ):
        root, process = run(program, name, [1])
        assert process.returncode == 0, process.stderr
        assert next(read_rows(attempt(root) / "rows.jsonl"))[2] == pytest.approx(2.005)
        with pytest.raises(Difference, match=first_difference):
            verify_attempt(bundle, root / "1", root.with_suffix(".txt"), declared,
                           {"independent": reference})
        assert not attempt(root).exists()
        assert (attempt(root, state="quarantine") / "rows.jsonl").is_file()
        assert json.loads((root / "1/reconciliation.json").read_bytes())["status"] == "reconciliation_failed"

    matching = tmp_path / "matching-reference.jsonl"
    expected = b_reference(1)
    for column in ("net_year_1", "pv_premiums", "pv_net"):
        expected[B_COLUMNS.index(column)] += .005
    write_rows(matching, [expected])
    valid, process = run(program, "matching", [1])
    assert process.returncode == 0, process.stderr
    report = verify_attempt(bundle, valid / "1", valid.with_suffix(".txt"), contract,
                            {"independent": matching})
    assert report["checks"]["independent"]["checked"] == 25

    targets = list(B_TARGETS)
    targets[2], targets[3] = targets[3], targets[2]
    reordered = tmp_path / "reordered-package"
    generate(source, reordered, B_INPUT, targets, 1, 9)
    alternate = compile_selector(reordered, reordered)
    output, process = run(alternate, "reordered", [1])
    assert process.returncode == 0, process.stderr
    with pytest.raises(Difference, match="position 0, B target order"):
        verify_attempt(reordered, output / "1", output.with_suffix(".txt"),
                       {**relabeled, "targets": targets}, {"independent": reference})

    subset = tmp_path / "subset-package"
    generate(source, subset, B_INPUT, [B_TARGETS[2]], 1, 9)
    small = compile_selector(subset, subset)
    output, process = run(small, "subset", [1])
    assert process.returncode == 0, process.stderr
    subset_reference = tmp_path / "subset-reference.jsonl"
    write_rows(subset_reference, [[b_reference(1)[2]]])
    subset_contract = {"targets": [B_TARGETS[2]], "columns": ["amount"], "id_columns": 0, "tolerance": .01}
    compared = verify_attempt(subset, output / "1", output.with_suffix(".txt"),
                              subset_contract, {"independent": subset_reference})
    assert compared["checks"]["independent"]["maximum_absolute_error"] == pytest.approx(.005)

    if hasattr(os, "sched_getaffinity"):
        from tools.research.issue165.measure import run_pairs

        options = dict(cpu_ids=[min(os.sched_getaffinity(0))], memory_bytes=2**30, temp_bytes=2**20,
                       candidate_mode="cpu", rounds=1, resident_rounds=1)
        paired = tmp_path / "bad-contract-pair"
        with pytest.raises(Difference, match="B columns"):
            run_pairs(bundle, program, paired, valid.with_suffix(".txt"), relabeled,
                      {"independent": reference}, **options)
        assert not paired.exists()
        good = tmp_path / "valid-pairs"
        report = run_pairs(bundle, program, good, valid.with_suffix(".txt"), contract,
                           {"independent": matching}, **options)
        assert report["all_reconciled_within_budget"] and len(list(read_rows(good / "rounds.jsonl"))) == 4


def test_tolerance_guard_accepts_b_boundary_and_preserves_other_contracts():
    standard = {"targets": list(B_TARGETS), "columns": list(B_COLUMNS), "id_columns": 2}
    b_plan = {"selector": B_INPUT, "targets": list(B_TARGETS)}
    for tolerance in (0, 1e-9, 1e-6):
        check_contract({**standard, "tolerance": tolerance}, b_plan)
    with pytest.raises(Difference, match="B identifier columns"):
        check_contract({**standard, "id_columns": 0, "tolerance": 1e-6}, b_plan)
    with pytest.raises(Difference, match="B target order"):
        check_contract({**standard, "targets": list(reversed(B_TARGETS)), "tolerance": 1e-6}, b_plan)

    other = {"targets": list(C_TARGETS), "columns": list(C_COLUMNS), "id_columns": 1}
    c_plan = {"selector": C_INPUT, "targets": list(C_TARGETS)}
    for tolerance in (None, False, "0.01", -1, float("inf"), float("-inf"), float("nan")):
        with pytest.raises(Difference, match="finite nonnegative number"):
            check_contract({**other, "tolerance": tolerance}, c_plan)
    check_contract({**other, "tolerance": .01}, c_plan)


@pytest.mark.skipif(not hasattr(os, "sched_getaffinity"), reason="the pair runner uses Linux process affinity")
def test_pair_records_finished_processes_when_a_frozen_reference_disappears(
        tmp_path, monkeypatch, rounded_amount_selector):
    from tools.research.issue165 import measure

    bundle, _, contract = rounded_amount_selector
    binary = tmp_path / "paired-selector"
    compile_bundle(bundle, binary, shutil.which("rustc"))
    requests, reference = tmp_path / "selectors.jsonl", tmp_path / "reference.jsonl"
    write_rows(requests, [2])
    write_rows(reference, [[0]])
    moved = reference.with_suffix(".absent")
    original_wait = measure._wait_for_process

    def move_after_real_process(command, log, timeout):
        result = original_wait(command, log, timeout)
        if not moved.exists():
            assert result[0] == 0
            reference.rename(moved)
        return result

    monkeypatch.setattr(measure, "_wait_for_process", move_after_real_process)
    output = tmp_path / "trial"
    report = measure.run_pairs(
        bundle, binary, output, requests, contract, {"independent": reference},
        cpu_ids=[min(os.sched_getaffinity(0))], memory_bytes=2**30, temp_bytes=2**20,
        candidate_mode="cpu", rounds=1, resident_rounds=1,
    )
    assert moved.is_file() and not reference.exists()
    assert not report["all_reconciled_within_budget"] and report["timings"] is None
    assert report["failed_attempts"] == 4
    rounds = list(read_rows(output / "rounds.jsonl"))
    assert len(rounds) == 4 and rounds[0]["wall_ns"] > 0
    for record in rounds:
        assert record["status"] == "failed"
        assert record["exit_status"] == 0 and record["session_wall_ns"] > 0
        assert record["execution"]["api_ns"] > 0
        assert record["failure"]["reason"] == "requests_or_reference_changed"
        assert record["failure"]["read_errors"][str(reference)]["error"] == "FileNotFoundError"
        trial = output / record["attempt"]
        assert not (trial / "complete").exists()
        assert (trial / "quarantine/rows.jsonl").is_file()
        assert (output / record["log"]).is_file()


def test_non_b_native_contract_keeps_its_valid_independent_tolerance(tmp_path, rounded_amount_selector):
    bundle, program, contract = rounded_amount_selector
    output, process = run(program, "custom-tolerance", [2])
    assert process.returncode == 0, process.stderr
    reference = tmp_path / "different-within-allowance.jsonl"
    write_rows(reference, [[.005]])
    result = verify_attempt(bundle, output / "1", output.with_suffix(".txt"),
                            {**contract, "tolerance": .01}, {"independent": reference})
    assert result["checks"]["independent"]["maximum_absolute_error"] == .005


@pytest.fixture
def loan_evidence_attempt(tmp_path):
    rustc = shutil.which("rustc")
    if rustc is None:
        pytest.skip("native selector tests require rustc")
    book = Workbook()
    loan = book.active
    loan.title = "Loan"
    loan["A1"], loan["B1"] = 1, "=A1*2"
    source = tmp_path / "loan.xlsx"
    book.save(source)
    book.close()
    bundle = tmp_path / "loan-package"
    targets = ["Loan!A1", "Loan!B1"]
    generate(source, bundle, targets[0], targets, 1, 4)
    binary = tmp_path / ("loan-selector.exe" if os.name == "nt" else "loan-selector")
    compile_bundle(bundle, binary, rustc)
    contract = {"targets": targets, "columns": ["loan_id", "principal"], "id_columns": 1, "tolerance": 1e-6}
    return bundle, binary, contract


def _pair_options():
    return {"cpu_ids": [min(os.sched_getaffinity(0))], "memory_bytes": 2**30, "temp_bytes": 2**20,
            "candidate_mode": "cpu", "rounds": 1, "resident_rounds": 1}


def test_verify_requires_at_least_one_reference(loan_evidence_attempt):
    bundle, binary, contract = loan_evidence_attempt
    output, process = run(binary, "empty-verification", [4, 1, 4])
    assert process.returncode == 0, process.stderr
    trial = output / "1"
    with pytest.raises(ValueError, match="at least one reference"):
        verify_attempt(bundle, trial, output.with_suffix(".txt"), contract, {})
    assert not (trial / "reconciliation.json").exists()


@pytest.mark.skipif(not hasattr(os, "sched_getaffinity"), reason="the pair runner uses Linux process affinity")
def test_pair_requires_peer_evidence_before_launch(tmp_path, loan_evidence_attempt):
    from tools.research.issue165.measure import run_pairs

    bundle, binary, contract = loan_evidence_attempt
    requests, output = tmp_path / "requests.jsonl", tmp_path / "missing-evidence"
    write_rows(requests, [4, 1, 4])
    with pytest.raises(ValueError, match="at least one reference"):
        run_pairs(bundle, binary, output, requests, contract, {}, **_pair_options())
    assert not output.exists()


@pytest.mark.parametrize("kind", ["direct", "pair"])
def test_nonfinite_reference_identifier_keeps_first_difference_and_native_attempt(
        tmp_path, loan_evidence_attempt, kind):
    bundle, binary, contract = loan_evidence_attempt
    reference = tmp_path / "nonfinite-reference.jsonl"
    reference.write_text("[NaN,8]\n[1,2]\n[4,8]\n", encoding="ascii")
    references = {"hand_calculation": reference}
    expected = {"position": 1, "field": "loan_id", "expected": 4, "actual": "nan"}
    if kind == "direct":
        output, process = run(binary, "nonfinite-direct", [4, 1, 4])
        assert process.returncode == 0, process.stderr
        with pytest.raises(Difference, match="position 1, loan_id") as error:
            verify_attempt(bundle, output / "1", output.with_suffix(".txt"), contract, references)
        assert error.value.detail == expected
        attempts = [output / "1"]
    else:
        if not hasattr(os, "sched_getaffinity"):
            pytest.skip("the pair runner uses Linux process affinity")
        from tools.research.issue165.measure import run_pairs

        requests, output = tmp_path / "requests.jsonl", tmp_path / "nonfinite-pair"
        write_rows(requests, [4, 1, 4])
        report = run_pairs(bundle, binary, output, requests, contract, references, **_pair_options())
        assert not report["all_reconciled_within_budget"] and report["timings"] is None
        records = list(read_rows(output / "rounds.jsonl"))
        assert report["failed_attempts"] == len(records) == 4
        for row in records:
            assert row["failure"] == {"reason": "first_difference", **expected}
            assert row["exit_status"] == 0 and row["execution"]["api_ns"] > 0
        attempts = [output / row["attempt"] for row in records]

    for trial in attempts:
        receipt = json.loads((trial / "reconciliation.json").read_bytes())
        assert receipt["first_difference"] == expected
        assert receipt["status"] == "reconciliation_failed"
        assert (trial / "quarantine/rows.jsonl").is_file() and not (trial / "complete").exists()


@pytest.mark.skipif(not hasattr(os, "sched_getaffinity"), reason="the pair runner uses Linux process affinity")
@pytest.mark.parametrize("kind", ["reference", "requests"])
def test_resident_pair_keeps_the_frozen_evidence_for_every_batch(tmp_path, monkeypatch, loan_evidence_attempt, kind):
    from tools.research.issue153.protocol import file_sha
    from tools.research.issue165 import measure

    bundle, binary, contract = loan_evidence_attempt
    requests, reference = tmp_path / "requests.jsonl", tmp_path / "reference.jsonl"
    write_rows(requests, [4, 1, 4])
    write_rows(reference, [[4, 8], [1, 2], [4, 8]])
    path = reference if kind == "reference" else requests
    frozen_sha = file_sha(path)
    verify = measure.verify_attempt

    def rewrite_after_first_resident_batch(bundle, attempt, requests, contract, references, **options):
        result = verify(bundle, attempt, requests, contract, references, **options)
        if (attempt.parent.name, attempt.name) == ("resident-1-candidate", "1"):
            if kind == "reference":
                values = list(read_rows(reference))
                reference.write_text("".join(json.dumps(list(map(float, row))) + "\n" for row in values))
                assert list(read_rows(reference)) == values
            else:
                requests.write_text("  4\n  1\n  4\n")
                assert list(read_rows(requests)) == [4, 1, 4]
            assert file_sha(path) != frozen_sha
        return result

    monkeypatch.setattr(measure, "verify_attempt", rewrite_after_first_resident_batch)
    output = tmp_path / "frozen-pair"
    options = {**_pair_options(), "resident_rounds": 2}
    report = measure.run_pairs(bundle, binary, output, requests, contract, {"hand_calculation": reference}, **options)
    assert not report["all_reconciled_within_budget"] and report["timings"] is None
    records = list(read_rows(output / "rounds.jsonl"))
    assert len(records) == 6 and report["failed_attempts"] == 1
    assert len({row["execution"]["pid"] for row in records}) == 4
    assert all(row["status"] == "reconciled" for row in records[:-1])
    last = records[-1]
    assert last["exit_status"] == 0 and last["execution"]["api_ns"] > 0
    assert last["failure"]["expected"] == frozen_sha
    assert last["failure"]["actual"] == file_sha(path)
    trial = output / last["attempt"]
    assert (trial / "quarantine/rows.jsonl").is_file() and not (trial / "complete").exists()
    assert json.loads((trial / "reconciliation.json").read_bytes())["status"] == "reconciliation_failed"


@pytest.mark.skipif(not hasattr(os, "sched_getaffinity"), reason="the pair runner uses Linux process affinity")
def test_pair_auto_budget_requires_versioned_native_decision(tmp_path, monkeypatch, loan_evidence_attempt):
    from tools.research.issue165 import measure

    bundle, binary, contract = loan_evidence_attempt
    requests, reference = tmp_path / "requests.jsonl", tmp_path / "reference.jsonl"
    write_rows(requests, [4, 1, 4])
    write_rows(reference, [[4, 8], [1, 2], [4, 8]])
    options = {**_pair_options(), "memory_bytes": None}
    references = {"independent": reference}
    valid = measure.run_pairs(bundle, binary, tmp_path / "auto", requests, contract, references, **options)
    assert valid["all_reconciled"] and valid["all_reconciled_within_budget"] is None
    verify = measure.verify_attempt

    def legacy_receipt(*args, **kwargs):
        result = verify(*args, **kwargs)
        result["execution"].pop("resource_budget")
        return result

    monkeypatch.setattr(measure, "verify_attempt", legacy_receipt)
    output = tmp_path / "legacy-without-auto-budget"
    invalid = measure.run_pairs(bundle, binary, output, requests, contract, references, **options)
    assert not invalid["all_reconciled"] and invalid["all_reconciled_within_budget"] is None
    assert {row["failure"]["reason"] for row in read_rows(output / "rounds.jsonl")} == {
        "automatic_memory_budget_unverified"}


@pytest.mark.skipif(not hasattr(os, "sched_getaffinity"), reason="requires Linux process affinity")
def test_pair_auto_forecast_reports_same_scope_peak_without_hard_qualification(tmp_path, monkeypatch, loan_evidence_attempt):
    from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION, memory_budget
    from tools.research.issue165 import measure

    bundle, binary, contract = loan_evidence_attempt
    requests, reference = tmp_path / "requests.jsonl", tmp_path / "reference.jsonl"
    write_rows(requests, [4, 1, 4])
    write_rows(reference, [[4, 8], [1, 2], [4, 8]])
    references = {"independent": reference}
    mib = 2**20
    budget = memory_budget({"version": BUDGET_VERSION, "unit": "bytes", "accounting": "process_address_space",
                            "accounted_bytes": 10 * mib, "available_bytes": 4 * mib + 4096,
                            "granularity_bytes": 4096, "background_drop_bytes": 0, "limits": {}},
                           minimum_bytes=mib)
    verify = measure.verify_attempt

    def replay(*args, **kwargs):
        result = verify(*args, **kwargs)
        result["execution"].update(resource_budget=budget, peak_address_space_bytes=20 * mib, peak_rss_bytes=5 * mib)
        return result

    monkeypatch.setattr(measure, "verify_attempt", replay)
    auto = tmp_path / "auto-forecast"
    report = measure.run_pairs(bundle, binary, auto, requests, contract, references,
                               **{**_pair_options(), "memory_bytes": None})
    assert report["all_reconciled_within_budget"] is None
    assert report["all_reconciled"] and report["timings"]
    for row in read_rows(auto / "rounds.jsonl"):
        assert row["memory_assessment"] == {
            "kind": "controlled_work_forecast", "accounting": "process_address_space",
            "effective_bytes": 14 * mib, "observed_peak_bytes": 20 * mib,
            "peak_minus_effective_bytes": 6 * mib,
        }
    legacy = measure.run_pairs(bundle, binary, tmp_path / "legacy-rss", requests, contract, references,
                               **{**_pair_options(), "memory_bytes": 6 * mib})
    assert legacy["all_reconciled_within_budget"] and legacy["timings"]
    over = measure.run_pairs(bundle, binary, tmp_path / "legacy-rss-over", requests, contract, references,
                             **{**_pair_options(), "memory_bytes": 4 * mib})
    assert not over["all_reconciled_within_budget"] and over["timings"] is None

    def missing_peaks(*args, **kwargs):
        result = replay(*args, **kwargs)
        result["execution"].update(peak_rss_bytes=None, peak_address_space_bytes=None)
        return result

    monkeypatch.setattr(measure, "verify_attempt", missing_peaks)
    unobserved = tmp_path / "missing-peaks"
    report = measure.run_pairs(bundle, binary, unobserved, requests, contract, references,
                               **{**_pair_options(), "memory_bytes": None})
    assert report["all_reconciled"] and report["timings"]
    for row in read_rows(unobserved / "rounds.jsonl"):
        assert row["memory_assessment"]["peak_minus_effective_bytes"] is None


@pytest.mark.skipif(sys.platform != "linux", reason="requires Linux address-space enforcement")
def test_native_explicit_memory_installs_address_space_limit(tmp_path, loan_evidence_attempt):
    import resource

    _, binary, _ = loan_evidence_attempt
    requests = tmp_path / "limits.jsonl"
    write_rows(requests, [4, 1, 4])
    for name, user, inherited in (("user", 64 * 2**20, None), ("inherited", 96 * 2**20, 48 * 2**20)):
        output = tmp_path / name
        limit = None
        if inherited is not None:
            def limit():
                _, hard = resource.getrlimit(resource.RLIMIT_AS)
                resource.setrlimit(resource.RLIMIT_AS, (inherited, hard))
        completion = subprocess.run([binary, "cpu", "full", output, "1", str(2**20),
                                     "--memory-bytes", str(user), requests], capture_output=True, text=True,
                                    preexec_fn=limit, check=True)
        assert completion.returncode == 0
        stats = json.loads((output / "1" / "complete" / "stats.json").read_bytes())
        assert stats["address_space_limit_bytes"] == (inherited or user)
        assert 0 < stats["peak_address_space_bytes"] <= stats["address_space_limit_bytes"]
        assert stats["rows"] == 3
        print(f"{name} address space cap={stats['address_space_limit_bytes']} "
              f"peak={stats['peak_address_space_bytes']} peak_rss={stats['peak_rss_bytes']}")
    refused = tmp_path / "one-byte"
    process = subprocess.run([binary, "cpu", "full", refused, "1", str(2**20),
                              "--memory-bytes", "1", requests], capture_output=True, text=True)
    assert process.returncode and "memory budget rejected" in process.stderr
    assert not (refused / "1" / "unverified").exists() and not (refused / "1" / "complete").exists()
