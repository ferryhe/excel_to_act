from hashlib import sha256
import json
from math import copysign
import os
import re
import runpy
import subprocess

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import pytest
from test_rust_selector_research import attempt, compile_selector

from excel_to_act.steps.step4.period_bounds import selector_period_segments
from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from excel_to_act.steps.step4.selector_model import write_selector_model
from tools.research.issue153.protocol import read_rows, write_rows
from tools.research.issue165.generate import generate
from tools.research.issue165.replay import checked_plan, verify_attempt
from tools.research.issue177.fixtures import (
    ARGS,
    COLUMNS,
    LOWER,
    PERIODS,
    REMAINING,
    SHEET,
    TARGETS,
    endpoint,
    fixture,
)
from tools.research.issue177.fixtures import reference, requests


def test_segment_proof_uses_bound_slots_and_retains_faults_and_observations():
    start, scale = ("slot", 0), ("*", ("slot", 1), ("literal", 2.0))
    steps = [
        ("Grid!A1", ("input",)),
        ("Grid!B1", ("literal", 2.0)),
        ("Grid!C1", ("literal", -7.0)),
    ]
    starts = []
    for period in range(5):
        row = period + 3
        coordinate = len(steps)
        root = coordinate + 1
        starts.append(root)
        check = ("compare", "<", ("slot", coordinate), scale)
        fault = ("checked_div", ("literal", 1.0), ("slot", 1), f"Grid!D{row}")
        active = ("+", ("slot", starts[-2]), fault) if period else fault
        steps.extend(
            [
                (f"Grid!D{row}", ("+", start, ("literal", float(period)))),
                (f"Grid!E{row}", ("IF", check, active, ("literal", 0.0))),
                (f"Grid!F{row}", ("*", ("slot", root), ("slot", 2))),
                (f"Grid!G{row}", ("INDEX", "T0", ("slot", root))),
            ]
        )
    outputs = [("slot", starts[-1] + 1), ("slot", starts[-1] + 2)]
    plan = ({"T0": [[0.0]]}, steps, outputs)
    schedule = [address.casefold() for address, _ in steps]
    constraints = {
        "binding": {"ordered_sha256": "bound"},
        "schedule": {"ordered_members": schedule},
        "groups": {address: {"members": [i]} for i, address in enumerate(schedule)},
    }
    proof = selector_period_segments(plan, constraints, {0, 1, 2})
    (group,) = proof["groups"]
    assert group["origin"] == start and group["endpoint"] == scale
    assert group["comparison"] == "<"
    assert [(run["period"], *run["span"]) for run in group["segments"]] == [
        (period, slot, slot + 2) for period, slot in enumerate(starts)
    ]
    for start_slot, run in zip(starts, group["segments"], strict=True):
        zero, product = run["fill"]
        assert copysign(1, zero[1]) == 1
        assert product == ("*", ("slot", start_slot), ("slot", 2))
        assert run["finite_slots"] == [2]
        assert start_slot + 2 in run["retained_readers"]
    assert proof["always_retained_formula_slots"] == len(steps) - 2 * len(starts)
    assert proof["target_ordinals"] == [0, 1]
    assert selector_period_segments(plan, None, set())["groups"] == []
    with pytest.raises(ValueError, match="verified schedule"):
        selector_period_segments(plan, {**constraints, "schedule": {"ordered_members": []}}, set())


def public_bundle(root, *, shift=0, faults=(), proved=True):
    source = root / "reservoir.xlsx"
    declaration = fixture(source, shift=shift, faults=faults)
    evidence = prepare_selector_evidence(source, *ARGS, declaration) if proved else None
    bundle = root / "bundle"
    plan = generate(source, bundle, *ARGS, evidence=evidence, period_segments=True)
    return source, evidence, bundle, plan


def run(program, root, selectors, variant, mode="cpu", repeats=1):
    requests_path = root.with_suffix(".txt")
    requests_path.write_text("".join(f"{selector}\n" for selector in selectors), encoding="ascii")
    completed = subprocess.run(
        [program, mode, variant, root, str(repeats), str(2**20), requests_path],
        text=True,
        capture_output=True,
        check=False,
    )
    return requests_path, completed


NATIVE_MODES = [
    "cpu",
    pytest.param(
        "require-device",
        marks=pytest.mark.skipif(
            not os.environ.get("EXCEL_TO_ACT_TEST_NATIVE_CUDA"), reason="requires native Rust CUDA"
        ),
    ),
]


@pytest.mark.parametrize("mode", NATIVE_MODES)
def test_segment_replay_matches_independent_inventory_and_python(tmp_path, mode):
    source, evidence, bundle, plan = public_bundle(tmp_path)
    assert plan["period_segments"]["group_periods_per_row"] == PERIODS
    assert plan["period_segments"]["skippable_slots_per_row"] == 2 * PERIODS
    assert "segmented" not in plan["variants"]["auto"]
    program = compile_selector(tmp_path, bundle)
    selectors = requests()
    tile = plan["tile"]
    # The same CUDA lane sees short, long and short work across three launches.
    selectors.extend([LOWER] * (tile - len(selectors)))
    selectors.extend([LOWER + 6] * tile)
    selectors.extend([LOWER] * tile)
    expected = [reference(n) for n in selectors]
    reference_path = tmp_path / "reference.jsonl"
    write_rows(reference_path, expected)
    standalone = tmp_path / "reference_model.py"
    write_selector_model(source, standalone, *ARGS, evidence=evidence)
    original_python = runpy.run_path(str(standalone))["calculate"]
    assert [original_python(n) for n in selectors] == expected

    def omitted(n):
        profile, facility = divmod(n - LOWER, len(REMAINING))
        _, _, remaining = endpoint(facility, profile)
        return 0 if facility >= len(REMAINING) - 2 else PERIODS - min(PERIODS, max(0, remaining))

    contract = {"targets": TARGETS, "columns": COLUMNS, "id_columns": 2, "tolerance": 1e-6}
    all_omitted = sum(map(omitted, selectors))
    assert all_omitted > 0
    for variant in ("full", "segment-full", "segmented"):
        path = tmp_path / variant
        ordered, result = run(program, path, selectors, variant, mode, repeats=2)
        assert result.returncode == 0, result.stderr
        for repeat in (1, 2):
            rows = list(read_rows(attempt(path, repeat) / "rows.jsonl"))
            assert rows == expected
            assert [copysign(1, row[8]) for row in rows] == [
                copysign(1, row[8]) for row in expected
            ]
            verified = verify_attempt(
                bundle, path / str(repeat), ordered, contract, {"independent": reference_path}
            )
            work = verified["execution"]
            if variant == "full":
                assert "segment_sha256" not in work
                continue
            cut = all_omitted if variant == "segmented" else 0
            assert work["omitted_segment_periods"] == cut
            assert work["processed_segment_periods"] == PERIODS * len(selectors) - cut
            assert work["skipped_formula_instructions"] == cut * 2
            if mode == "require-device":
                assert (
                    work["device_dispatched_formula_instructions"]
                    == plan["device_steps"] * len(selectors) - cut * 2
                )
                assert work["device_rows"] == len(selectors)
                assert work["shards"] == 3
            else:
                assert work["device_dispatched_formula_instructions"] == 0

    for n in (LOWER - 1, ARGS[-1] + 1, str(LOWER) + ".5"):
        path = tmp_path / f"invalid-{n}"
        _, result = run(program, path, [LOWER, n], "segmented", mode)
        assert result.returncode
        failure = json.loads((path / "1/failure.json").read_bytes())
        assert failure["position"] == 2
        assert "invalid integer selector" in failure["error"]


@pytest.mark.parametrize("key", ["schema_version", "ordered_sha256"])
def test_wrong_segment_binding_is_rejected_before_compile(tmp_path, key):
    _, _, bundle, _ = public_bundle(tmp_path)
    proof_path = bundle / "period-segments.json"
    plan_path = bundle / "plan.json"
    proof = json.loads(proof_path.read_bytes())
    proof[key] = "wrong"
    proof_path.write_text(json.dumps(proof), encoding="utf-8")
    digest = sha256(proof_path.read_bytes()).hexdigest()
    plan = json.loads(plan_path.read_bytes())
    plan["period_segments"]["sha256"] = plan["files"][proof_path.name] = digest
    plan_path.write_text(json.dumps(plan), encoding="utf-8")
    with pytest.raises(ValueError, match="do not match the verified plan or version"):
        checked_plan(bundle)


@pytest.mark.parametrize("mode", NATIVE_MODES)
def test_literal_integer_endpoint_compiles_and_runs(tmp_path, mode):
    source = tmp_path / "reservoir.xlsx"
    declaration = fixture(source)
    workbook = load_workbook(source)
    for period in range(PERIODS):
        stock = workbook[SHEET].cell(5, period + 2)
        stock.value = stock.value.replace("<$E$1*2", "<6*2")
    workbook.save(source)
    workbook.close()

    evidence = prepare_selector_evidence(source, *ARGS, declaration)
    bundle = tmp_path / "bundle"
    plan = generate(source, bundle, *ARGS, evidence=evidence, period_segments=True)
    assert plan["period_segments"]["group_periods_per_row"] == PERIODS
    program = compile_selector(tmp_path, bundle)
    selectors = requests()
    expected_omitted = 0
    for selector in selectors:
        profile, facility = divmod(selector - LOWER, len(REMAINING))
        origin, _, _ = endpoint(facility, profile)
        expected_omitted += PERIODS - (12 - origin)
    assert expected_omitted > 0

    outputs = []
    for variant in ("full", "segment-full", "segmented"):
        path = tmp_path / variant
        _, result = run(program, path, selectors, variant, mode)
        assert result.returncode == 0, result.stderr
        outputs.append((attempt(path) / "rows.jsonl").read_bytes())
        if variant != "full":
            work = json.loads((attempt(path) / "stats.json").read_bytes())
            omitted = expected_omitted if variant == "segmented" else 0
            assert work["omitted_segment_periods"] == omitted
            assert work["processed_segment_periods"] == PERIODS * len(selectors) - omitted
            assert work["skipped_formula_instructions"] == omitted * 2
    assert outputs[0] == outputs[1] == outputs[2]


@pytest.mark.parametrize("mode", NATIVE_MODES)
def test_unproved_scope_keeps_full_schedule(tmp_path, mode):
    _, _, bundle, plan = public_bundle(tmp_path, proved=False)
    assert not json.loads((bundle / "period-segments.json").read_bytes())["groups"]
    program = compile_selector(tmp_path, bundle)
    path = tmp_path / "unknown"
    selectors = [LOWER, LOWER + 6, LOWER]
    _, result = run(program, path, selectors, "segmented", mode)
    assert result.returncode == 0, result.stderr
    assert list(read_rows(attempt(path) / "rows.jsonl")) == [reference(n) for n in selectors]
    work = json.loads((attempt(path) / "stats.json").read_bytes())
    assert work["skipped_formula_instructions"] == 0
    assert work["retained_formula_instructions"] == len(selectors) * (
        plan["host_steps"] + plan["device_steps"]
    )


@pytest.mark.parametrize("mode", NATIVE_MODES)
@pytest.mark.parametrize(
    "faults, first",
    [
        (((1, "guarded", "division"),), (1, "guarded", "division")),
        (((2, "guarded", "division"),), (2, "guarded", "division")),
        (((3, "guarded", "division"),), None),
        (((1, "guarded", "lookup"),), (1, "guarded", "lookup")),
        (((2, "guarded", "lookup"),), (2, "guarded", "lookup")),
        (((3, "guarded", "lookup"),), None),
        (((3, "audit", "division"),), (3, "audit", "division")),
        (((3, "audit", "lookup"),), (3, "audit", "lookup")),
        (((2, "guarded", "power"),), (2, "guarded", "power")),
        (((3, "guarded", "power"),), None),
        (((3, "audit", "power"),), (3, "audit", "power")),
        (((1, "guarded", "division"), (3, "audit", "lookup")), (1, "guarded", "division")),
        (((1, "guarded", "lookup"), (3, "audit", "division")), (1, "guarded", "lookup")),
        pytest.param(
            ((2, "guarded", "lookup"), (3, "audit", "division")),
            (2, "guarded", "lookup"),
            id="first-of-two-at-cutoff",
        ),
        pytest.param(
            ((3, "audit", "lookup"), (4, "audit", "division")),
            (3, "audit", "lookup"),
            id="first-of-two-after-cutoff",
        ),
    ],
)
def test_faults_before_at_and_after_cutoff(tmp_path, mode, faults, first):
    source, _, bundle, _ = public_bundle(tmp_path, faults=faults)
    program = compile_selector(tmp_path, bundle)
    probe = LOWER + len(REMAINING) + 1  # The second profile's last active period is 2.
    selectors = [LOWER + 1, probe, LOWER + 1]
    standalone = tmp_path / "model.py"
    write_selector_model(source, standalone, *ARGS)
    original_python = runpy.run_path(str(standalone))["calculate"]
    seen = []
    for variant in ("full", "segment-full", "segmented"):
        path = tmp_path / variant
        _, result = run(program, path, selectors, variant, mode)
        if first is None:
            assert result.returncode == 0, result.stderr
            assert list(read_rows(attempt(path) / "rows.jsonl")) == [
                reference(n) for n in selectors
            ]
            continue
        period, site, kind = first
        message = {"division": "#DIV/0!", "lookup": "INDEX outside source table", "power": "#NUM!"}[
            kind
        ]
        assert result.returncode and not attempt(path).exists()
        record = json.loads((path / "1/failure.json").read_bytes())
        assert (record["position"], record["selector"]) == (2, probe)
        legacy_index = variant == "full" and kind == "lookup"
        assert ("value >= 1.0" if legacy_index else message) in record["error"]
        if variant != "full":
            address = get_column_letter(period + 2) + ("5" if site == "guarded" else "12")
            assert f"Reservoir!{address}:" in record["error"]
            if kind == "lookup":
                assert "row 6, size 3" in record["error"]
            seen.append(record["error"])
        with pytest.raises((ValueError, ZeroDivisionError), match=re.escape(message)):
            original_python(probe)
    assert not seen or seen[0] == seen[1]
    restored = tmp_path / "guard-restored"
    _, result = run(program, restored, [selectors[0], selectors[0]], "segmented", mode)
    assert result.returncode == 0, result.stderr
    assert list(read_rows(attempt(restored) / "rows.jsonl")) == [reference(selectors[0])] * 2


@pytest.mark.parametrize("mode", ["python", *NATIVE_MODES])
def test_changed_source_requires_fresh_segments_and_restores(tmp_path, mode):
    source, evidence, original_bundle, original = public_bundle(tmp_path)
    original_bytes = source.read_bytes()
    declaration = fixture(source, shift=2)
    with pytest.raises(ValueError, match="stale selector evidence"):
        generate(source, tmp_path / "stale", *ARGS, evidence=evidence, period_segments=True)
    refreshed = prepare_selector_evidence(source, *ARGS, declaration)
    changed_bundle = tmp_path / "changed"
    changed = generate(source, changed_bundle, *ARGS, evidence=refreshed, period_segments=True)
    assert changed["period_segments"]["sha256"] != original["period_segments"]["sha256"]
    changed_python = tmp_path / "changed.py"
    write_selector_model(source, changed_python, *ARGS, evidence=refreshed)
    assert runpy.run_path(str(changed_python))["calculate"](LOWER) == reference(LOWER, shift=2)
    assert reference(LOWER, shift=2) != reference(LOWER)
    source.write_bytes(original_bytes)
    restored_bundle = tmp_path / "restored"
    restored = generate(source, restored_bundle, *ARGS, evidence=evidence, period_segments=True)
    assert restored["period_segments"] == original["period_segments"]
    restored_python = tmp_path / "restored.py"
    write_selector_model(source, restored_python, *ARGS, evidence=evidence)
    assert runpy.run_path(str(restored_python))["calculate"](LOWER) == reference(LOWER)
    if mode == "python":
        return

    for bundle, shift, omitted in (
        (original_bundle, 0, PERIODS),
        (changed_bundle, 2, PERIODS - 2),
        (restored_bundle, 0, PERIODS),
    ):
        replay = tmp_path / f"replay-{bundle.name}"
        replay.mkdir()
        program = compile_selector(replay, bundle)
        path = replay / "segmented"
        _, result = run(program, path, [LOWER], "segmented", mode)
        assert result.returncode == 0, result.stderr
        assert list(read_rows(attempt(path) / "rows.jsonl")) == [reference(LOWER, shift=shift)]
        work = json.loads((attempt(path) / "stats.json").read_bytes())
        assert work["processed_segment_periods"] == PERIODS - omitted
        assert work["omitted_segment_periods"] == omitted
        assert work["skipped_formula_instructions"] == 2 * omitted
        assert work["device_rows"] == (1 if mode == "require-device" else 0)
