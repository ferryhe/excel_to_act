from copy import deepcopy
from excel_to_act.steps.step3.calculation import _Parser

import pytest

from tools.research.issue166.candidate import draft, expression, project
from tools.research.issue166.experiment import score, seal, stage_arms


SOURCE = _Parser("=(A1-B1)*C1", "Main", keep_anchors=True).parse()
DIAGNOSIS = {
    "status": "located",
    "audience": "development",
    "address": "Main!D1",
    "source_formula": "=(A1-B1)*C1",
    "outputs": ["Main!D1"],
    "dependencies": ["Main!A1", "Main!B1", "Main!C1"],
    "bindings": {"reference": "private-marker-sealed"},
    "excel": "private-marker-native",
    "model": "private-marker-model",
    "path": "private-marker-absolute",
}
SOURCE_RESTORE = {"op": "source"}


def test_projection_and_candidate_guard():
    diagnostic = project(DIAGNOSIS)
    assert "private-marker" not in repr(diagnostic)
    proposal = {
        "bindings": DIAGNOSIS["bindings"],
        "address": "Main!D1",
        "original": SOURCE_RESTORE,
        "candidate": {
            "op": "+",
            "args": [{"op": "operand", "path": [0]}, {"op": "operand", "path": [1]}],
        },
        "outputs": DIAGNOSIS["outputs"],
        "dependencies": DIAGNOSIS["dependencies"],
        "rationale": "Review arithmetic.",
        "counterexample": "Check nonzero operands.",
        "falsification": "Check the intermediate and final amounts.",
    }
    changed = draft(proposal, DIAGNOSIS, SOURCE, SOURCE)
    assert changed == ("binary", "+", SOURCE[2], SOURCE[3])
    with pytest.raises(ValueError, match="stale"):
        draft(proposal | {"bindings": {}}, DIAGNOSIS, SOURCE, SOURCE)
    with pytest.raises(ValueError):
        draft(proposal | {"candidate": {"op": "literal", "value": 60}}, DIAGNOSIS, SOURCE, SOURCE)
    with pytest.raises(ValueError):
        expression({"op": "operand", "path": [2]}, SOURCE)
    with pytest.raises(ValueError):
        expression({"op": "source", "file": "private.xlsx"}, SOURCE)
    with pytest.raises(ValueError, match="progress"):
        draft(proposal | {"candidate": SOURCE_RESTORE}, DIAGNOSIS, SOURCE, SOURCE)


def test_frozen_fallback_is_set_before_scoring():
    initial, rule, proposal = "a" * 64, "b" * 64, "c" * 64
    arms = stage_arms(initial, rule, proposal, adopt_rule=True, adopt_candidate=False)
    assert arms["C"] == {"first": rule, "proposal": proposal, "final": rule}
    assert stage_arms(initial, rule, proposal, adopt_rule=False, adopt_candidate=True)["C"] == {
        "first": rule,
        "proposal": proposal,
        "final": proposal,
    }


@pytest.mark.parametrize("weighted", [False, True], ids=["unweighted", "eligible-pair-weights"])
def test_one_unblind_and_paired_costs(tmp_path, weighted):
    initial, rule, proposal = "a" * 64, "b" * 64, "c" * 64
    registration = {
        "mode": "synthetic",
        "registration_sha256": "d" * 64,
        "source_limit": 3,
        "scoring_directory": str(tmp_path / "once"),
        "policy": {
            "converter": "e" * 64,
            "rules": "c" * 64,
            "projection": "a" * 64,
            "offline_proposer": "f" * 64,
            "fallback": "B-to-A,C-to-B",
            "budget": {"rounds": 2, "seconds": 120, "memory_bytes": 1_610_612_736, "paid_calls": 0},
        },
        "rows": [
            {"id": "one", "cluster": "one", "order": ["B", "C", "A"]},
            {"id": "two", "cluster": "two", "order": ["C", "A", "B"]},
            {"id": "gap", "cluster": "gap", "order": ["A", "B", "C"]},
        ],
    }
    if weighted:
        for row, weight in zip(registration["rows"], (3, 1, 2), strict=True):
            row["weight"] = weight
    arms = {
        row["id"]: stage_arms(initial, rule, proposal, adopt_rule=True, adopt_candidate=True)
        for row in registration["rows"]
    }
    freeze = seal(registration, arms)

    def workbook(key, statuses):
        outcomes = {}
        for arm, phases in arms[key].items():
            seen = set()
            outcomes[arm] = {}
            for phase, artifact in phases.items():
                if artifact is not None:
                    outcomes[arm][phase] = {
                        "artifact": artifact,
                        "status": statuses[artifact],
                        "major": False,
                        "cost": 0 if artifact in seen else 1,
                    }
                    seen.add(artifact)
        return {"reference": "complete", "outcomes": outcomes}

    gap = "missing" if weighted else "conflict"
    results = {
        "one": workbook("one", {initial: "silent_error", rule: "silent_error", proposal: "pass"}),
        "two": workbook(
            "two",
            {initial: "pass", rule: "pass", proposal: "regression" if weighted else "timeout"},
        ),
        "gap": {"reference": gap, "outcomes": {}, "costs": {"A": 1, "B": 2, "C": 3}},
    }
    report = score(registration, freeze, results, tmp_path / "once")
    paired = report["comparisons"]["C_vs_B"]
    assert paired["cells"] == {"pass_pass": 0, "pass_fail": 1, "fail_pass": 1, "fail_fail": 0}
    assert paired["net_percentage_points"] == 0
    assert paired["cost_per_net_repair"] is None
    assert report["reference"] == {"complete": 2, gap: 1}
    for comparison in report["comparisons"].values():
        assert comparison["paired"] == 2 and comparison["unpaired"] == 1
        assert comparison["weighted_net_percentage_points"] == (50 if weighted else None)
        if weighted:
            assert comparison["paired_weight"] == 4
            assert comparison["weighted_scope"] == "eligible_complete_pairs"
    assert report["total_arm_costs"] == {"A": 3, "B": 6, "C": 7}
    assert report["signoff"]["C"] == {"passed": 1, "registered": 3}
    with pytest.raises(ValueError, match="already"):
        score(registration, freeze, results, tmp_path / "once")
    invalid = deepcopy(freeze)
    invalid["arms"]["one"]["C"]["final"] = initial
    with pytest.raises(ValueError, match="seal"):
        score(registration, invalid, results, tmp_path / "second")
    with pytest.raises(ValueError, match="registered scoring directory"):
        score(registration, freeze, results, tmp_path / "alternate")
    invalid = score(registration, freeze, results, tmp_path / "once", leakage=True)
    assert invalid["status"] == "invalidated"
    with pytest.raises(ValueError, match="invalidated"):
        score(registration, freeze, results, tmp_path / "once")
    with pytest.raises(ValueError, match="registered scoring directory"):
        score(registration, freeze, results, tmp_path / "alternate")


def _generated_comparisons(
    tmp_path, formulas, inputs, references, fault_address, fault, *, fault_detected=True
):
    from contextlib import closing
    from pathlib import Path

    from excel_parity_support import build_plan, generate_standalone, read_source, source_programs
    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step5 import workflow as step5
    from tools.research.issue166.candidate import checked_expression
    from tools.research.issue166.observations import compare, localize, normalized
    from tools.research.issue166.regeneration import replace_program, run_bundle
    from tools.research.issue166.trial import _environment

    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        for address, value in (inputs | formulas).items():
            sheet[address.split("!")[1]] = value
        book.save(source)
    _, trace = read_source(source, list(formulas))
    with closing(FormulaEvaluator(source)) as evaluator:
        for address in formulas:
            evaluator.evaluate_cell("Main", int(address[-1]), 4)
        trace.update(evaluator.execution_path_evidence())
    input_extents = {"input_" + str(index): address for index, address in enumerate(inputs)}
    if "Main!B2" in inputs:
        input_extents = {
            key: address
            for key, address in input_extents.items()
            if address not in {"Main!B1", "Main!B2"}
        } | {"lookup_table": "Main!B1:B2"}
    plan, _ = build_plan(
        trace,
        input_extents,
        {"formula_" + str(index): address for index, address in enumerate(formulas)},
    )
    programs = source_programs(trace)

    def evaluate(name, spec):
        folder = tmp_path / name
        folder.mkdir()
        overlay = replace_program(
            plan,
            trace,
            programs,
            fault_address,
            lambda approved: checked_expression(spec, approved),
        )
        built = generate_standalone(
            source, plan, trace, overlay, inputs, list(formulas), name, folder
        )
        model = run_bundle(built, folder / "isolated", 30, _environment(folder))
        assert Path(built["bundle"]) != folder / "isolated"
        oracle = {
            "ranges": {
                address: {
                    "qualified_address": address,
                    "values": [[value]],
                    "formulas": [[formulas[address]]],
                }
                for address, value in references.items()
            },
            "named_targets": {address: {"value": value} for address, value in references.items()},
        }
        result = compare(
            built["manifest"],
            trace,
            model,
            oracle,
            list(formulas),
            normalized(formulas),
            set(formulas),
            {},
            {"absolute": 1e-8, "relative": 0},
        )
        return model, result

    faulty, before = evaluate("fault", fault)
    restored, after = evaluate("restored", SOURCE_RESTORE)
    assert before["status"] == ("fail" if fault_detected else "pass")
    assert after["status"] == "pass"
    targets = {key: step5._address_key(key) for key in formulas}
    if before["coverage"]:
        location = localize(before, trace, targets, fault_address)
        if fault_detected:
            assert location["address"].casefold() == fault_address.casefold()
        else:
            assert location is None
    else:
        with pytest.raises(ValueError, match="coverage"):
            localize(before, trace, targets, fault_address)
        assert before["first_divergence"]["address"].casefold() == fault_address.casefold()
    return faulty, before, restored


@pytest.mark.parametrize(
    "rate,expected",
    [(0.25, (20, 60)), (0, (0, 80)), (0.25, (20, 60))],
    ids=["original", "changed", "restored"],
)
def test_generated_survivor_lapse_and_end_are_both_required(tmp_path, rate, expected):
    from tools.research.issue166.trial import _decision

    lapse, ending = "Main!D1", "Main!D2"
    fault = {"op": "*", "args": [{"op": "operand", "path": [0, 0]}, {"op": "operand", "path": [1]}]}
    reference = dict(zip((lapse, ending), expected, strict=True))
    faulty, result, restored = _generated_comparisons(
        tmp_path,
        {lapse: "=(A1-B1)*C1", ending: "=(A1-B1)*(1-C1)"},
        {"Main!A1": 100, "Main!B1": 20, "Main!C1": rate},
        reference,
        lapse,
        fault,
        fault_detected=bool(rate),
    )
    assert faulty["targets"][ending] == expected[1]
    assert restored["targets"] == reference
    if rate:
        assert result["first_divergence"]["address"].casefold() == lapse.casefold()
        assert _decision({"coverage": True, "mismatches": []}, result) == "regression"
        assert _decision(result, result) == "no_progress"
    else:
        assert result["first_divergence"] is None


@pytest.mark.parametrize("lookup", [False, True], ids=["same-value-branch", "same-value-lookup"])
def test_same_value_still_requires_executed_branch_and_lookup_identity(tmp_path, lookup):
    output = "Main!D1"

    def get(*path):
        return {"op": "operand", "path": list(path)}

    if lookup:
        formula = "=INDEX(B1:B2,1)"
        inputs = {"Main!B1": 7, "Main!B2": 7}
        arguments = [get(0), {"op": "+", "args": [get(1), {"op": "unit"}]}]
    else:
        formula = "=IF(A1>0,B1,C1)"
        inputs = {"Main!A1": 1, "Main!B1": 7, "Main!C1": 7}
        arguments = [{"op": "<", "args": [get(0, 0), get(0, 1)]}, get(1), get(2)]
    fault = {"op": "with_args", "path": [], "args": arguments}
    faulty, before, restored = _generated_comparisons(
        tmp_path, {output: formula}, inputs, {output: 7}, output, fault
    )
    assert faulty["targets"] == restored["targets"] == {output: 7}
    assert all(item["kind"].startswith("execution_") for item in before["mismatches"])


def test_research_trial_reads_current_reconcile_without_changing_workflow(tmp_path, monkeypatch):
    import os
    from pathlib import Path

    from test_saved_scenario_cli import (
        cli,
        ref,
        test_named_saved_scenario_from_workbook_to_python,
        write,
    )

    from excel_to_act.steps import conversion_workflow as wf
    from tools.research.issue166.trial import Stop, run

    formula = '=Amounts!B2*(1+IF("Annually"="annually",费率!A1,0))'
    native = os.environ.get("ISSUE166_TEST_NATIVE") == "1"
    monkeypatch.delenv("EXCEL_TO_ACT_TEST_NATIVE", raising=False)
    test_named_saved_scenario_from_workbook_to_python(tmp_path, monkeypatch, formula, False)
    root = tmp_path / "workflow"
    workflow = wf.read_json(root / "workflow.json")
    generation_artifact = wf.current_revision(workflow, 4)["artifact"]
    generation = wf.read_json(root / generation_artifact["json"])
    trace = wf.read_json(Path(generation["active_trace"]["path"]))
    bundle = Path(generation["bundle"]["path"])
    model = wf.read_json(bundle / "model_manifest.json")
    validation = cli("step5", "validate", "--workflow", root)
    if native:
        oracle_path = Path(cli("step5", "oracle", "--workflow", root)["artifact"])
    else:
        oracle_path = write(
            root / "stage5" / "test-oracle.json",
            {
                "schema_version": "gp.excel_oracle.v1",
                "tool": "step5.oracle",
                "status": "pass",
                "engine": "Microsoft Excel",
                "calculation_state": 0,
                "input_overrides": [],
                "macros_executed": False,
                "stage4_artifact_sha256": generation_artifact["json_sha256"],
                "source_sha256": model["source_sha256"],
                "source_copy_sha256": model["source_sha256"],
                "engine_settings": {
                    "xlm_preflight": "clear",
                    "automation_security": 3,
                    "events_enabled": False,
                },
                "primary_inputs": {
                    "Amounts!B2": {"value": 125, "has_formula": False},
                    "费率!A1": {"value": 0.08, "has_formula": False},
                },
                "named_targets": {"TotalCost": {"value": 135}},
                "ranges": {
                    "Summary!D4": {
                        "qualified_address": "Summary!D4",
                        "values": [[135]],
                        "formulas": [[formula]],
                    }
                },
            },
        )
    reconciled = cli(
        "step5",
        "reconcile",
        "--workflow",
        root,
        "--validation",
        validation["validation"],
        "--oracle",
        oracle_path,
    )
    assert reconciled["status"] == "pass"
    official = root / reconciled["artifact"]["json"]
    independent = {
        "schema_version": "issue166.independent_reference.v1",
        "status": "complete",
        "binding": {
            "source": model["source_sha256"],
            "design": model["design_sha256"],
            "trace": model["trace_sha256"],
            "scenario": model["scenario_guard_sha256"],
        },
        "cells": {"Summary!D4": 135},
        "targets": {"TotalCost": 135},
        "paths": trace["execution_paths"],
    }
    independent_path = write(tmp_path / "independent.json", independent)
    permit = {
        "schema_version": "issue166.authorization.v1",
        "audience": "development",
        "disposition": "candidate_expression",
        "address": "Summary!D4",
        "report": ref(official),
        "reference": ref(independent_path),
        "inject": False,
        "budget": {"rounds": 2, "seconds": 120, "memory_bytes": 1_610_612_736, "paid_calls": 0},
    }
    permit_path = write(tmp_path / "authorization.json", permit)
    scratch = tmp_path / "scratch"
    scratch.mkdir()
    original_files = {file: wf.hash_file(file) for file in root.rglob("*") if file.is_file()}

    def attempt(label, *, changed_permit=None, **options):
        payload = permit if changed_permit is None else changed_permit
        write(permit_path, payload)
        request = {"workflow": str(root), "authorization": ref(permit_path), "arm": "C"} | options
        return run(request, tmp_path / (label + ".json"), scratch)

    result = attempt("correct")
    assert result["status"] == "original_pass", result
    inject = {
        "op": "*",
        "args": [
            {"op": "operand", "path": [0]},
            {
                "op": "-",
                "args": [{"op": "operand", "path": [1, 0]}, {"op": "operand", "path": [1, 1]}],
            },
        ],
    }
    injection_permit = permit | {
        "inject": True,
        "injection_sha256": wf.hash_bytes(wf.json_bytes(inject)),
    }
    located = attempt("located", changed_permit=injection_permit, injection=inject)
    assert located["status"] == "awaiting_proposal", located
    proposal = located["diagnostic"] | {
        "bindings": located["bindings"],
        "original": inject,
        "candidate": SOURCE_RESTORE,
        "rationale": "Restore conditional source calculation.",
        "counterexample": "Check full amount.",
        "falsification": "Check the amount and the execution path.",
    }
    proposal.pop("source_formula")
    repaired = attempt(
        "trial", changed_permit=injection_permit, injection=inject, proposal=proposal
    )
    assert repaired["status"] == "development_pass", repaired
    assert repaired["initial"] != repaired["final"] == repaired["proposal"]
    if native and os.name == "nt":
        assert 0 < repaired["peak_memory_bytes"] <= repaired["memory_limit_bytes"] == 1_610_612_736
    assert repaired["proposal_outcome"] == {
        "coverage": True,
        "difference_count": 0,
        "paths": "verified",
        "status": "pass",
    }

    with pytest.raises(Stop, match="unfrozen_development_injection"):
        attempt(
            "substituted-fault", changed_permit=injection_permit, injection=inject | {"op": "/"}
        )
    assert not (tmp_path / "substituted-fault.json").exists()

    wrong_address = attempt(
        "outside", changed_permit=injection_permit | {"address": "Amounts!B2"}, injection=inject
    )
    assert wrong_address["status"] == "invalid_or_blocked_evidence"
    stale = attempt(
        "stale",
        changed_permit=injection_permit,
        injection=inject,
        proposal=proposal | {"bindings": {}},
    )
    assert stale["status"] == "stale_proposal"
    unauthorized = permit | {"disposition": "return_to_design"}
    with pytest.raises(Stop, match="return_to_design"):
        attempt("wrong-disposition", changed_permit=unauthorized)
    conflict = write(
        tmp_path / "conflicting-reference.json", independent | {"cells": {"Summary!D4": 999}}
    )
    conflicting = attempt("conflict", changed_permit=permit | {"reference": ref(conflict)})
    assert conflicting["status"] == "reference_conflict"
    with pytest.raises(Stop, match="invalid_budget"):
        attempt("paid", changed_permit=permit | {"budget": permit["budget"] | {"paid_calls": 1}})
    with pytest.raises(Stop, match="unauthorized"):
        attempt(
            "untrusted-code", changed_permit=permit | {"audience": "verifier"}, proposal=proposal
        )

    no_progress = attempt(
        "no-progress",
        changed_permit=injection_permit,
        injection=inject,
        proposal=proposal | {"candidate": inject},
    )
    assert no_progress["status"] == "no_progress"
    assert no_progress["final"] == no_progress["initial"]
    with pytest.raises(Stop, match="invalid_budget"):
        attempt(
            "too-many-rounds", changed_permit=permit | {"budget": permit["budget"] | {"rounds": 3}}
        )

    marker = "SYNTHETIC_166_PRIVATE_TEST_MARKER"
    private_path = write(tmp_path / (marker + ".json"), independent | {"private_note": marker})
    verifier = injection_permit | {
        "audience": "verifier",
        "reference": ref(private_path),
        "replay": {
            "arm": "C",
            "overlay_sha256": wf.hash_bytes(wf.json_bytes(SOURCE_RESTORE)),
            "injection_sha256": wf.hash_bytes(wf.json_bytes(inject)),
        },
    }
    heldout = attempt("verifier", changed_permit=verifier, injection=inject, overlay=SOURCE_RESTORE)
    assert heldout["status"] == "verifier_replay"
    assert heldout["proposal_outcome"]["status"] == "pass"
    assert "diagnostic" not in heldout and "bindings" not in heldout
    assert marker not in (tmp_path / "verifier.json").read_text(encoding="utf-8")
    with pytest.raises(ValueError, match="authorized development"):
        project(DIAGNOSIS | {"audience": "verifier", "source_formula": marker})
    with pytest.raises(Stop, match="unfrozen_verifier_replay"):
        attempt(
            "deny-file",
            changed_permit=verifier,
            injection=inject,
            overlay={"op": "source", "path": str(private_path)},
        )
    assert not (tmp_path / "deny-file.json").exists()

    with pytest.raises(Stop, match="outside_workflow"):
        run(
            {
                "workflow": str(root),
                "authorization": ref(permit_path),
                "arm": "C",
                "injection": inject,
                "overlay": SOURCE_RESTORE,
            },
            root / "not-allowed.json",
            scratch,
        )
    assert original_files == {
        file: wf.hash_file(file) for file in root.rglob("*") if file.is_file()
    }
    assert not list(scratch.iterdir())


def test_verifier_rejects_refrozen_overlay_before_reading_workflow(tmp_path):
    from test_saved_scenario_cli import ref, write

    from excel_to_act.steps import conversion_workflow as wf
    from tools.research.issue166.trial import Stop, run

    original_overlay = SOURCE_RESTORE
    changed_overlay = {"op": "operand", "path": [0]}
    injection = {"op": "operand", "path": [1]}
    permit = {
        "schema_version": "issue166.authorization.v1",
        "audience": "verifier",
        "disposition": "candidate_expression",
        "address": "Main!D1",
        "inject": True,
        "budget": {"rounds": 2, "seconds": 120, "memory_bytes": 1_610_612_736, "paid_calls": 0},
        "replay": {
            "arm": "C",
            "overlay_sha256": wf.hash_bytes(wf.json_bytes(original_overlay)),
            "injection_sha256": wf.hash_bytes(wf.json_bytes(injection)),
        },
    }
    permit_file = write(tmp_path / "permit.json", permit)
    request = {
        "workflow": str(tmp_path / "would-read-private-workflow"),
        "authorization": ref(permit_file),
        "arm": "C",
        "overlay": changed_overlay,
        "injection": injection,
    }
    from tools.research.issue166.trial import _permit

    recomputed = wf.hash_bytes(
        wf.json_bytes(
            {
                "arm": "C",
                "overlay": changed_overlay,
                "scope": "Main!D1",
            }
        )
    )
    with pytest.raises(Stop, match="unfrozen_verifier_replay"):
        _permit(request | {"overlay_freeze": recomputed})
    for change in (
        {"overlay": changed_overlay},
        {"arm": "B", "overlay": original_overlay},
        {"injection": original_overlay, "overlay": original_overlay},
    ):
        with pytest.raises(Stop, match="unfrozen_verifier_replay"):
            run(request | change, tmp_path / "output.json", tmp_path)


def test_shared_fallback_artifact_keeps_independent_arm_failure(tmp_path):
    initial, fallback = "a" * 64, "b" * 64
    registration = {
        "mode": "synthetic",
        "registration_sha256": "d" * 64,
        "source_limit": 1,
        "scoring_directory": str(tmp_path / "once"),
        "policy": {
            "converter": "e" * 64,
            "rules": "c" * 64,
            "projection": "a" * 64,
            "offline_proposer": "f" * 64,
            "fallback": "B-to-A,C-to-B",
            "budget": {"rounds": 2, "seconds": 120, "memory_bytes": 1_610_612_736, "paid_calls": 0},
        },
        "rows": [{"id": "one", "cluster": "one", "order": ["B", "C", "A"]}],
    }
    arms = stage_arms(initial, fallback, None, adopt_rule=True, adopt_candidate=False)
    frozen = seal(registration, {"one": arms})

    def observation(artifact, status, cost):
        return {"artifact": artifact, "status": status, "major": False, "cost": cost}

    outcome = {
        "reference": "complete",
        "outcomes": {
            "A": {
                "first": observation(initial, "pass", 1),
                "final": observation(initial, "pass", 0),
            },
            "B": {
                "first": observation(initial, "pass", 0.2),
                "proposal": observation(fallback, "pass", 0.8),
                "final": observation(fallback, "pass", 0),
            },
            "C": {
                "first": observation(fallback, "timeout", None),
                "final": observation(fallback, "timeout", 0),
            },
        },
    }
    without_total = deepcopy(outcome)
    with pytest.raises(ValueError, match="unmeasured arm cost"):
        score(registration, frozen, {"one": without_total}, tmp_path / "once")
    outcome["costs"] = {"A": 1, "B": 1, "C": 120}
    unbound = deepcopy(outcome)
    unbound["outcomes"]["C"]["final"]["artifact"] = initial
    with pytest.raises(ValueError, match="sealed arm artifact"):
        score(registration, frozen, {"one": unbound}, tmp_path / "once")
    report = score(registration, frozen, {"one": outcome}, tmp_path / "once")
    assert report["comparisons"]["C_vs_B"]["cells"]["pass_fail"] == 1
    assert report["comparisons"]["C_vs_B"]["net_percentage_points"] == -100
    assert report["signoff"]["C"]["passed"] == 0
    assert report["outcomes"]["C"]["final"] == {"timeout": 1}
    assert report["total_arm_costs"] == {"A": 1, "B": 1, "C": 120}


@pytest.mark.parametrize(
    ("native", "native_error", "business", "cell", "target", "bad"),
    [
        (20.000000009, None, 20, 20.000000018, 20.000000018, {"formula_value", "target_value"}),
        (20.000000009, None, 20, 20.000000018, 20.000000006, {"formula_value"}),
        (20.000000009, None, 20, 20.000000006, 20.000000018, {"target_value"}),
        (20.000000009, None, 20, 20.000000006, 20.000000006, set()),
        (
            None,
            "#DIV/0!",
            {"excel_error": "#DIV/0!"},
            {"excel_error": "#DIV/0!"},
            {"excel_error": "#DIV/0!"},
            set(),
        ),
    ],
    ids=["double-tolerance", "cell", "target", "within-both", "typed-error"],
)
def test_trial_values_must_match_each_required_reference(
    native, native_error, business, cell, target, bad
):
    from tools.research.issue166.evidence import check_trial
    from tools.research.issue166.observations import check_references, compare
    from tools.research.issue166.trial import _decision, _public_outcome

    address, formula = "Main!D1", "=(A1-B1)*C1"
    paths = {address: [["SOURCE_READS", ["Main!A1", "Main!B1", "Main!C1"]]]}
    trace = {"execution_path_source": "independent-v4", "execution_paths": paths}
    oracle = {
        "ranges": {
            address: {
                "qualified_address": address,
                "values": [[native]],
                "formulas": [[formula]],
                "excel_errors": [[native_error]],
            }
        },
        "named_targets": {"lapse": {"value": native, "excel_error": native_error}},
    }
    independent = {"cells": {address: business}, "targets": {"lapse": business}, "paths": paths}
    manifest = {
        "source_sha256": "source",
        "design_sha256": "design",
        "trace_sha256": "trace",
        "scenario_guard_sha256": "scenario",
        "operator_semantics_version": 4,
        "implementation_plan_sha256": "implementation",
        "execution_path_evidence": 1,
    }
    case = {
        "bindings": {
            "source": "source",
            "design": "design",
            "trace": "trace",
            "scenario": "scenario",
            "semantics": 4,
            "implementation": "implementation",
        },
        "trace": trace,
        "oracle": oracle,
        "addresses": [address],
        "formulas": {"main!D1": formula},
        "names": {"lapse"},
        "specs": {},
        "tolerances": {"absolute": 1e-8, "relative": 0},
        "implementation": [],
        "independent": check_references(oracle, trace, [address], {"lapse"}, independent, 1e-8, 0),
    }
    model = {
        "execution_mode": "saved_scenario",
        "cells": {address: cell},
        "targets": {"lapse": target},
        "execution_paths": paths,
    }
    excel_only = compare(
        manifest,
        trace,
        model,
        oracle,
        [address],
        case["formulas"],
        case["names"],
        {},
        case["tolerances"],
    )
    assert excel_only["status"] == "pass"
    assert excel_only["first_divergence"] is None
    trial = check_trial(case, manifest, model)
    assert trial["status"] == ("fail" if bad else "pass")
    assert trial["coverage"] is True
    assert trial["first_divergence"] == excel_only["first_divergence"]
    assert {item["kind"] for item in trial.get("independent_mismatches", [])} == bad
    assert _public_outcome(trial)["difference_count"] == len(bad)
    assert _decision(excel_only, trial) == ("regression" if bad else "adopted")


def _single_workbook_registration(tmp_path):
    return {
        "mode": "synthetic",
        "registration_sha256": "d" * 64,
        "source_limit": 1,
        "scoring_directory": str(tmp_path / "once"),
        "policy": {
            "converter": "e" * 64,
            "rules": "c" * 64,
            "projection": "a" * 64,
            "offline_proposer": "f" * 64,
            "fallback": "B-to-A,C-to-B",
            "budget": {"rounds": 2, "seconds": 120, "memory_bytes": 1_610_612_736, "paid_calls": 0},
        },
        "rows": [{"id": "one", "cluster": "one", "order": ["B", "C", "A"]}],
    }


@pytest.mark.parametrize("reuse_cost", [0, None], ids=["zero-cost", "unmeasured"])
def test_phase_reuse_cannot_erase_selected_major_regression(tmp_path, reuse_cost):
    initial, candidate = "a" * 64, "b" * 64
    registration = _single_workbook_registration(tmp_path)
    arms = stage_arms(initial, None, candidate, adopt_rule=False, adopt_candidate=True)
    frozen = seal(registration, {"one": arms})

    def record(artifact, status, cost, major=False):
        return {"artifact": artifact, "status": status, "major": major, "cost": cost}

    outcome = {
        "reference": "complete",
        "outcomes": {
            "A": {"first": record(initial, "pass", 1), "final": record(initial, "pass", 0)},
            "B": {"first": record(initial, "pass", 1), "final": record(initial, "pass", 0)},
            "C": {
                "first": record(initial, "pass", 1),
                "proposal": record(candidate, "regression", 1, major=True),
                "final": record(candidate, "pass", reuse_cost),
            },
        },
    }
    if reuse_cost is None:
        outcome["costs"] = {"A": 1, "B": 1, "C": 2}
    with pytest.raises(ValueError, match="reused phase outcome"):
        score(registration, frozen, {"one": outcome}, tmp_path / "once")

    outcome["outcomes"]["C"]["final"] = record(candidate, "regression", reuse_cost, major=False)
    with pytest.raises(ValueError, match="reused phase outcome"):
        score(registration, frozen, {"one": outcome}, tmp_path / "once")

    rerun = deepcopy(outcome)
    rerun.pop("costs", None)
    rerun["outcomes"]["C"]["proposal"] = record(candidate, "timeout", 2)
    rerun["outcomes"]["C"]["final"] = record(candidate, "pass", 1)
    from tools.research.issue166.experiment import _score_rows

    execution = next(
        _score_rows(
            {"one": registration["rows"][0]},
            {"one": arms},
            {"one": rerun},
            registration["policy"]["budget"]["seconds"],
        )
    )
    assert execution["phases"]["C"] == {"first": "pass", "proposal": "timeout", "final": "pass"}
    assert execution["costs"]["C"] == 4

    outcome["outcomes"]["C"]["final"] = record(candidate, "regression", reuse_cost, major=True)
    report = score(registration, frozen, {"one": outcome}, tmp_path / "once")
    assert report["signoff"]["C"]["passed"] == 0
    assert report["proposal_rejections"] == {"regression": 1, "major_error": 1}
    assert report["comparisons"]["C_vs_B"]["cells"]["pass_fail"] == 1


@pytest.mark.parametrize(
    ("prior_status", "major", "selected", "decision"),
    [
        ("silent_error", True, True, "major_error"),
        ("regression", False, True, "regression"),
        ("silent_error", False, True, "regression"),
        ("timeout", False, True, "pass"),
        ("regression", True, False, "pass"),
    ],
    ids=["major", "explicit-regression", "original-correct", "timeout-recovery", "safe-fallback"],
)
def test_measured_rerun_keeps_disqualifying_evidence_for_selected_product(
    tmp_path,
    prior_status,
    major,
    selected,
    decision,
):
    initial, rule, candidate = "a" * 64, "b" * 64, "c" * 64
    registration = _single_workbook_registration(tmp_path)
    arms = stage_arms(initial, rule, candidate, adopt_rule=True, adopt_candidate=selected)
    frozen = seal(registration, {"one": arms})

    def record(artifact, status, cost, marked=False):
        return {"artifact": artifact, "status": status, "major": marked, "cost": cost}

    outcome = {
        "reference": "complete",
        "outcomes": {
            "A": {"first": record(initial, "pass", 1), "final": record(initial, "pass", 0)},
            "B": {
                "first": record(initial, "pass", 1),
                "proposal": record(rule, "pass", 1),
                "final": record(rule, "pass", 0),
            },
            "C": {
                "first": record(rule, "pass", 1),
                "proposal": record(candidate, prior_status, 1, major),
                "final": record(arms["C"]["final"], "pass", 1),
            },
        },
    }
    report = score(registration, frozen, {"one": outcome}, tmp_path / "once")
    assert report["signoff"]["B"]["passed"] == 1
    assert report["signoff"]["C"]["passed"] == int(decision == "pass")
    assert report["outcomes"]["C"]["proposal"] == {prior_status: 1}
    assert report["outcomes"]["C"]["final"] == {"pass": 1}
    assert report["total_arm_costs"]["C"] == 3
    assert report["final_decisions"]["C"] == {decision: 1}
    for comparison in report["comparisons"].values():
        assert comparison["cells"]["pass_pass" if decision == "pass" else "pass_fail"] == 1


@pytest.mark.parametrize("explicit", [False, True], ids=["inferred-phases", "measured-total"])
@pytest.mark.parametrize("elapsed", [120, 130], ids=["exact-cap", "over-cap"])
def test_whole_arm_budget_limits_paired_credit_and_keeps_real_cost(tmp_path, explicit, elapsed):
    initial, rule, candidate = "a" * 64, "b" * 64, "c" * 64
    registration = _single_workbook_registration(tmp_path)
    arms = stage_arms(initial, rule, candidate, adopt_rule=True, adopt_candidate=True)
    frozen = seal(registration, {"one": arms})

    def record(artifact, status, cost):
        return {"artifact": artifact, "status": status, "major": False, "cost": cost}

    # The explicit total can include work beyond the recorded phase charges.
    phase_cost = 60 if explicit else elapsed // 2
    workbook = {
        "reference": "complete",
        "outcomes": {
            "A": {"first": record(initial, "pass", 2), "final": record(initial, "pass", 0)},
            "B": {
                "first": record(initial, "pass", 1),
                "proposal": record(rule, "silent_error", 2),
                "final": record(rule, "silent_error", 0),
            },
            "C": {
                "first": record(rule, "silent_error", phase_cost),
                "proposal": record(candidate, "pass", phase_cost),
                "final": record(candidate, "pass", 0),
            },
        },
    }
    if explicit:
        workbook["costs"] = {"A": 2, "B": 3, "C": elapsed}
    report = score(registration, frozen, {"one": workbook}, tmp_path / "once")
    over_budget = elapsed > 120
    assert report["signoff"]["C"]["passed"] == int(not over_budget)
    primary = report["comparisons"]["C_vs_B"]
    assert primary["paired"] == 1 and primary["unpaired"] == 0
    assert primary["cells"]["fail_fail" if over_budget else "fail_pass"] == 1
    assert primary["net_percentage_points"] == (0 if over_budget else 100)
    assert (
        report["attempt_comparisons"]["proposal"]["C_vs_B"]["cells"][
            "fail_fail" if over_budget else "fail_pass"
        ]
        == 1
    )
    assert (
        report["comparisons"]["C_vs_A"]["cells"]["pass_fail" if over_budget else "pass_pass"] == 1
    )
    assert report["final_decisions"]["C"] == ({"timeout": 1} if over_budget else {"pass": 1})
    assert report["outcomes"]["C"]["final"] == {"pass": 1}
    assert report["total_arm_costs"] == {"A": 2, "B": 3, "C": elapsed}
    assert report["arm_budget_seconds"] == 120
    assert report["over_budget"] == {"A": 0, "B": 0, "C": int(over_budget)}


def test_development_injection_is_pinned_before_workflow_lookup(tmp_path):
    from test_saved_scenario_cli import ref, write

    from excel_to_act.steps import conversion_workflow as wf
    from tools.research.issue166.trial import Stop, _permit, run

    addition = {"op": "+", "args": [{"op": "operand", "path": [0]}, {"op": "operand", "path": [1]}]}
    division = addition | {"op": "/"}
    permit = {
        "schema_version": "issue166.authorization.v1",
        "audience": "development",
        "disposition": "candidate_expression",
        "address": "Main!D1",
        "inject": True,
        "injection_sha256": wf.hash_bytes(wf.json_bytes(addition)),
        "budget": {"rounds": 2, "seconds": 120, "memory_bytes": 1_610_612_736, "paid_calls": 0},
    }
    file = write(tmp_path / "permit.json", permit)
    request = {
        "workflow": str(tmp_path / "unopened-workflow"),
        "authorization": ref(file),
        "arm": "B",
        "injection": addition,
    }
    assert _permit(request) == permit
    with pytest.raises(Stop, match="unfrozen_development_injection"):
        run(request | {"injection": division}, tmp_path / "substitution.json", tmp_path)
    with pytest.raises(Stop, match="unauthorized"):
        _permit({name: value for name, value in request.items() if name != "injection"})
    for digest in (None, "a" * 64):
        altered = permit | {"injection_sha256": digest}
        if digest is None:
            altered.pop("injection_sha256")
        bad_permit = write(tmp_path / f"wrong-{digest}.json", altered)
        with pytest.raises(Stop, match="unfrozen_development_injection"):
            run(request | {"authorization": ref(bad_permit)}, tmp_path / "rejected.json", tmp_path)
    assert not (tmp_path / "substitution.json").exists()
    assert not (tmp_path / "rejected.json").exists()


@pytest.mark.parametrize("duplicate", ["initial", "rule"])
@pytest.mark.parametrize("adopt", [False, True], ids=["not-adopted", "adopted"])
def test_distinct_c_candidate_is_required_at_staging_and_sealing(tmp_path, duplicate, adopt):
    initial, rule, candidate = "a" * 64, "b" * 64, "c" * 64
    repeat = initial if duplicate == "initial" else rule
    registration = _single_workbook_registration(tmp_path)
    staged = stage_arms(initial, rule, candidate, adopt_rule=True, adopt_candidate=adopt)
    manipulated = deepcopy(staged)
    manipulated["C"]["proposal"] = repeat
    manipulated["C"]["final"] = repeat if adopt else rule
    with pytest.raises(ValueError, match="duplicate C proposal"):
        stage_arms(initial, rule, repeat, adopt_rule=True, adopt_candidate=adopt)
    with pytest.raises(ValueError, match="duplicate C proposal"):
        seal(registration, {"one": manipulated})


@pytest.mark.parametrize(
    ("original_status", "proposal_status", "major", "expected_regressions"),
    [
        ("pass", "outside_domain_refusal", False, 0),
        ("pass", "timeout", False, 0),
        ("pass", "refusal", False, 0),
        ("pass", "missing", False, 0),
        ("pass", "abandoned", False, 0),
        ("pass", "exception", False, 0),
        ("pass", "major_error", False, 0),
        ("pass", "pass", True, 0),
        ("pass", "regression", True, 1),
        ("pass", "silent_error", False, 1),
        ("silent_error", "regression", False, 1),
        ("silent_error", "silent_error", False, 0),
    ],
)
def test_proposal_regression_counter_preserves_other_failure_categories(
    tmp_path,
    original_status,
    proposal_status,
    major,
    expected_regressions,
):
    initial, rule, candidate = "a" * 64, "b" * 64, "c" * 64
    registration = _single_workbook_registration(tmp_path)
    arms = stage_arms(initial, rule, candidate, adopt_rule=True, adopt_candidate=False)
    frozen = seal(registration, {"one": arms})

    def result(artifact, status, cost, severe=False):
        return {"artifact": artifact, "status": status, "cost": cost, "major": severe}

    distinct_status = "major_error" if proposal_status == "pass" and major else proposal_status
    row = {
        "reference": "complete",
        "outcomes": {
            "A": {
                "first": result(initial, original_status, 1),
                "final": result(initial, original_status, 0),
            },
            "B": {
                "first": result(initial, original_status, 1),
                "proposal": result(rule, "pass", 1),
                "final": result(rule, "pass", 0),
            },
            "C": {
                "first": result(rule, "pass", 1),
                "proposal": result(candidate, proposal_status, 2, major),
                "final": result(rule, "pass", 0),
            },
        },
    }
    report = score(registration, frozen, {"one": row}, tmp_path / "once")
    assert report["proposal_rejections"] == {
        "regression": expected_regressions,
        "major_error": int(major or proposal_status == "major_error"),
    }
    assert report["outcomes"]["C"]["proposal"] == {distinct_status: 1}
    assert report["total_arm_costs"] == {"A": 1, "B": 2, "C": 3}
    attempt = report["attempt_comparisons"]["proposal"]["C_vs_B"]
    if proposal_status == "outside_domain_refusal":
        assert attempt["paired"] == 0 and attempt["unpaired"] == 1
    else:
        assert attempt["cells"]["pass_fail"] == 1
    assert report["comparisons"]["C_vs_B"]["cells"]["pass_pass"] == 1
