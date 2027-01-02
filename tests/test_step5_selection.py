"""Deterministic Step 5 selection for already checked observations."""

from dataclasses import replace

import pytest

from excel_to_act.steps.step4.selection import Candidate, SelectionRequest, Timing, select_execution


PACKAGE = "a" * 64
BINDING = {
    "source": "b" * 64,
    "plan": "c" * 64,
    "package": PACKAGE,
    "binary": "d" * 64,
    "build": "e" * 64,
    "math": "rust-default",
}
CPU = Candidate("cpu/full", PACKAGE, "cpu", "full", "original")
REUSE = Candidate("cpu/reuse", PACKAGE, "cpu", "reuse", "original")
CUDA = Candidate("device/segmented", PACKAGE, "require-device", "reuse-segmented", "combined")


def request(**changes):
    fields = dict(
        request_set_digest="f" * 64,
        binding=BINDING,
        evidence="finite_numeric",
        output={"mode": "complete", "width": 27},
        objective="typical_session",
        batches=1,
        build_state="prebuilt",
        cache_state="cold",
        mode="auto",
        requested_variant=None,
        constraints={"memory_bytes": None},
        features={},
    )
    return SelectionRequest(**(fields | changes))


def candidate(value, **changes):
    return replace(
        value, **({"verification": "verified", "resource": {"reason": "admitted"}} | changes)
    )


@pytest.mark.parametrize(
    "features,exc",
    [
        ({"rows": 8, "device_available": False}, "device_unavailable"),
        ({"rows": 32, "batches": 6}, "comparison_unavailable"),
        ({"request_density": "sparse"}, "comparison_unavailable"),
        ({"changed_axis": "discount"}, "comparison_unavailable"),
        ({"changed_axis": "state"}, "comparison_unavailable"),
        ({"length_distribution": "mixed"}, "comparison_unavailable"),
        ({"length_distribution": "uniform"}, "comparison_unavailable"),
        ({"cross_policy_feedback": True}, "comparison_unavailable"),
        ({"output_width": 507}, "comparison_unavailable"),
        ({"memory": "low"}, "minimum_working_set_exceeds_budget"),
        ({"detail": "complete"}, "comparison_unavailable"),
    ],
)
def test_conservative_decision_is_reproducible(features, exc):
    task = request(features=features)
    gpu = candidate(
        CUDA,
        resource={"reason": exc} if exc != "comparison_unavailable" else {"reason": "admitted"},
    )
    candidates = [candidate(CPU), gpu]
    result = select_execution(task, candidates, incumbent=CPU.id)
    assert result == select_execution(task, list(reversed(candidates)), incumbent=CPU.id)
    assert result["selected"] == CPU.id
    assert result["candidates"][CUDA.id]["basis_reason"] == exc


def test_explicit_device_or_cpu_constraint_precedes_cost():
    cpu, gpu = candidate(CPU), candidate(CUDA)
    forced = select_execution(request(mode="require-device"), [cpu, gpu], incumbent=CPU.id)
    assert forced["selected"] == CUDA.id
    assert forced["fallback"] is None
    rejected = select_execution(
        request(mode="cpu", requested_variant=CUDA.id), [cpu, gpu], incumbent=CPU.id
    )
    assert rejected["status"] == "blocked"
    assert rejected["candidates"][CUDA.id]["reasons"] == ["mode_conflict"]


def test_unverified_cross_bundle_or_unknown_admission_are_ineligible():
    result = select_execution(
        request(),
        [
            candidate(CPU, resource=None),
            candidate(CUDA, verification=None),
            candidate(REUSE, package="0" * 64),
        ],
        incumbent=CPU.id,
    )
    assert result["selected"] is None
    assert result["candidates"][CPU.id]["reasons"] == ["working_set_unknown"]
    assert result["candidates"][CUDA.id]["reasons"] == ["unverified_variant"]
    assert result["candidates"][REUSE.id]["reasons"] == ["different_package"]


def test_complete_session_objective_can_reject_faster_typical_median():
    timings = (
        Timing(
            CPU.id,
            CUDA.id,
            (100,) * 30,
            (80,) * 20 + (200,) * 10,
            "confirmation",
            "paired_advantage",
        ),
    )
    paths = [candidate(CPU), candidate(CUDA)]
    typical = select_execution(request(), paths, incumbent=CPU.id, timings=timings)
    cumulative = select_execution(
        request(objective="cumulative", frequencies={"confirmation": 1}),
        paths,
        incumbent=CPU.id,
        timings=timings,
    )
    assert typical["selected"] == CUDA.id
    assert typical["fallback"] == {"candidate": CPU.id, "phase": "preflight"}
    assert cumulative["selected"] == CPU.id
    assert cumulative["candidates"][CUDA.id]["estimated_cost_ns"] == 120


def test_tie_cannot_replace_incumbent():
    timings = (Timing(CPU.id, REUSE.id, (120,), (120,), "baseline", "comparable"),)
    result = select_execution(
        request(), [candidate(REUSE), candidate(CPU)], incumbent=CPU.id, timings=timings
    )
    assert result["selected"] == CPU.id


def test_same_frozen_comparison_does_not_fill_two_frequency_classes():
    duplicated = (
        Timing(CPU.id, CUDA.id, (100,) * 30, (80,) * 30, "short", "paired_advantage", "one-log"),
        Timing(CPU.id, CUDA.id, (100,) * 30, (80,) * 30, "long", "paired_advantage", "one-log"),
    )
    result = select_execution(
        request(objective="cumulative", frequencies={"short": 2, "long": 3}),
        [candidate(CPU), candidate(CUDA)],
        incumbent=CPU.id,
        timings=duplicated,
    )
    assert result["selected"] == CPU.id
    assert result["candidates"][CUDA.id]["basis_reason"] == "duplicate_workload_evidence"


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=ROUND(A1,0)", "no_device_targets"),
        ("=A1*3", None),
    ],
)
def test_checked_cuda_generation_matches_the_real_native_partition(
    tmp_path, monkeypatch, formula, expected
):
    from hashlib import sha256

    from openpyxl import Workbook
    from excel_to_act.steps.step4 import implementation
    from excel_to_act.steps.step4.selection import generation_selection

    source = tmp_path / "lab.xlsx"
    book = Workbook()
    book.active.title = "Lab"
    book.active["A1"], book.active["B1"] = 1, formula
    book.save(source)
    book.close()
    digest = sha256(source.read_bytes()).hexdigest()
    outputs = [{"start_cells": ["Lab!B1"]}]
    confirmed = {
        "target_selection": {"targets": outputs},
        "variables": [
            {
                "variable_id": "selector",
                "role": "source_raw",
                "kind": "scalar",
                "selector_values": [1, 2, 3],
                "source_extents": [{"sheet": "Lab", "range": "A1"}],
            },
        ],
    }
    checked = {
        "source_path": source,
        "stage3": {"design": {"targets": outputs}},
        "context": {"catalog": confirmed},
    }
    monkeypatch.setattr(
        implementation,
        "load_current_implementation_plan",
        lambda _: ({"source_sha256": digest}, None, "approved-plan", checked),
    )
    advice = generation_selection(
        tmp_path,
        targets=["Lab!B1"],
        workflow="research_hybrid",
        evidence="research",
        backends=["cuda"],
        permitted_dependencies=["cuda"],
        selector="Lab!A1",
        bounds=(1, 3),
    )["candidates"]["research_native_cuda"]
    assert advice["reasons"] == ([expected] if expected else [])
    assert advice["status"] == ("blocked" if expected else "allow_generation")


@pytest.mark.parametrize("device", ["cpu", "gpu"])
def test_formal_rust_advice_matches_trial_partition_intent(tmp_path, monkeypatch, device):
    from hashlib import sha256

    from openpyxl import Workbook
    from excel_to_act.steps.step4 import implementation
    from excel_to_act.steps.step4.selection import generation_selection
    from excel_to_act.steps.step5 import exact_case_trial

    source = tmp_path / "model.xlsx"
    book = Workbook()
    book.active.title = "Model"
    book.active["A1"], book.active["B1"] = 1, "=A1*3"
    book.save(source)
    book.close()
    digest = sha256(source.read_bytes()).hexdigest()
    outputs = [
        {"target_id": "T_result", "selector": "Model!B1", "shape": [], "start_cells": ["Model!B1"]}
    ]
    plan = {
        "schema_version": "step3.execution_plan.v1",
        "partitions": [{"id": "trial", "device": device, "objects": ["result"]}],
    }
    report = {
        "execution_plan": plan,
        "design": {
            "targets": outputs,
            "execution_plan": {},
            "tool_interface": {"support_domain": {"status": "exact_cases"}},
        },
    }
    checked = {
        "source_path": source,
        "stage3": report,
        "context": {"catalog": {"target_selection": {"targets": outputs}}},
    }
    monkeypatch.setattr(
        implementation,
        "load_current_implementation_plan",
        lambda _: ({"source_sha256": digest}, None, "approved-plan", checked),
    )
    monkeypatch.setattr(exact_case_trial.workflow, "workflow_origin", lambda _: "native")
    monkeypatch.setattr(exact_case_trial.workflow, "require_stage_approved", lambda *_: (None, {}))
    monkeypatch.setattr(exact_case_trial, "_artifact", lambda *_: report)
    monkeypatch.setattr(exact_case_trial, "execution_context", lambda _: {})
    monkeypatch.setattr(exact_case_trial, "validate_execution_plan", lambda *_: plan)

    def continue_after_partition(*_):
        raise RuntimeError("continued after the Rust partition gate")

    monkeypatch.setattr(exact_case_trial.calculation_plan, "plan_status", continue_after_partition)
    advice = generation_selection(tmp_path, targets=["Model!B1"], backends=["rust"])
    rust = advice["candidates"]["formal_rust_scalar"]
    if device == "cpu":
        assert rust["status"] == "allow_generation"
        with pytest.raises(RuntimeError, match="continued after the Rust partition gate"):
            exact_case_trial.bound_cases(tmp_path, {}, {}, "Rust", None)
    else:
        with pytest.raises(ValueError, match=r"Partition trial has GPU intent for: result\."):
            exact_case_trial.bound_cases(tmp_path, {}, {}, "Rust", None)
        assert rust["status"] == "blocked"
        assert rust["reasons"] == ["formal_rust_requires_cpu_plan"]


@pytest.mark.parametrize(
    ("contract_kind", "code", "detail"),
    [
        ("scalar", None, None),
        (
            "external",
            "formal_rust_external_producers_unsupported",
            "Rust does not yet support external producers: rate",
        ),
        (
            "vector",
            "formal_rust_requires_scalar_output",
            "T_amount (amount): Rust requires an approved scalar output.",
        ),
    ],
)
def test_formal_rust_advice_respects_the_complete_checked_contract(
    tmp_path, monkeypatch, contract_kind, code, detail
):
    from hashlib import sha256

    from openpyxl import Workbook
    from excel_to_act.steps.step4 import implementation
    from excel_to_act.steps.step4.selection import generation_selection

    source = tmp_path / "model.xlsx"
    book = Workbook()
    book.active.title = "Model"
    book.active["A1"], book.active["B1"] = 1, "=A1*3"
    book.active["C1"], book.active["C2"] = "=B1+1", "=B1+2"
    book.save(source)
    book.close()
    digest = sha256(source.read_bytes()).hexdigest()
    outputs = [
        {"target_id": "T_result", "selector": "Model!B1", "shape": [], "start_cells": ["Model!B1"]}
    ]
    domain = {"status": "exact_cases"}
    if contract_kind == "external":
        domain["external_policy"] = {
            "rate": {"mode": "same_request", "source_sha256": digest, "version": "v1"}
        }
    if contract_kind == "vector":
        outputs.append(
            {
                "target_id": "T_amount",
                "selector": "amount",
                "shape": [2],
                "start_cells": ["Model!C1", "Model!C2"],
            }
        )
    plan = {
        "schema_version": "step3.execution_plan.v1",
        "partitions": [{"id": "trial", "device": "cpu", "objects": ["result"]}],
    }
    report = {
        "execution_plan": plan,
        "design": {
            "targets": outputs,
            "tool_interface": {"support_domain": domain},
        },
    }
    checked = {
        "source_path": source,
        "stage3": report,
        "context": {"catalog": {"target_selection": {"targets": outputs}}},
    }
    monkeypatch.setattr(
        implementation,
        "load_current_implementation_plan",
        lambda _: ({"source_sha256": digest}, None, "approved-plan", checked),
    )

    result = generation_selection(tmp_path, targets=["Model!B1"])
    rust = result["candidates"]["formal_rust_scalar"]
    assert rust["status"] == ("blocked" if code else "allow_generation")
    assert rust["reasons"] == ([code] if code else [])
    assert rust.get("detail") == detail
    assert result["candidates"]["modular_python"]["status"] == "allow_generation"
