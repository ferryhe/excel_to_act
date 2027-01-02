from hashlib import sha256
import json
import os
from pathlib import Path
import shutil
import sys

from openpyxl import Workbook
import pytest

from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION, memory_budget
from tools.research.issue153 import fixtures
from tools.research.issue153.protocol import file_sha, write_rows
from tools.research.issue165 import selection
from tools.research.issue165.generate import generate
from tools.research.issue165.replay import compile_bundle


@pytest.fixture(scope="module", params=["B", "C"])
def package_case(tmp_path_factory, request):
    rustc = shutil.which("rustc")
    if rustc is None or sys.platform not in {"win32", "linux"}:
        pytest.skip("requires the native Windows or Linux Rust selector")
    root = tmp_path_factory.mktemp("selector-selection")
    source, bundle = root / "source.xlsx", root / "bundle"
    book = Workbook()
    if request.param == "B":
        layout = fixtures._b_workbook
        selector, targets, columns = fixtures.B_INPUT, fixtures.B_TARGETS, fixtures.B_COLUMNS
        upper, count, expected = 9, 2, fixtures.b_reference
    else:
        layout = fixtures._c_workbook
        selector, targets, columns = fixtures.C_INPUT, fixtures.C_TARGETS, fixtures.C_COLUMNS
        upper, count, expected = 5, 1, fixtures.c_reference
    layout(book)
    book.save(source)
    book.close()
    generate(source, bundle, selector, targets, 1, upper)
    binary = root / ("selector.exe" if os.name == "nt" else "selector")
    build = compile_bundle(bundle, binary, rustc)
    contract = {
        "selector": selector,
        "columns": list(columns),
        "targets": list(targets),
        "id_columns": count,
        "tolerance": 1e-6,
    }
    if request.param == "B":
        contract.update(policies=fixtures.B_POLICIES, scenarios=fixtures.B_SCENARIOS)
    package = selection.NativePackage(
        source, bundle, binary, expected_binary=build["binary_sha256"], contract=contract
    )
    requests = root / "requests.jsonl"
    refs = {"independent": root / "reference.jsonl"}
    order = [upper, 1, 2, 1]
    write_rows(requests, order)
    write_rows(refs["independent"], (expected(value) for value in order))
    limits = {"memory_bytes": 1024**3, "temp_bytes": 8 * 1024**2, "cpu_workers": 1}
    entry = selection.verify_candidate(
        package,
        {"mode": "cpu", "variant": "full", "options": {"pipeline": True}},
        requests,
        refs,
        root / "proof",
        constraints=limits,
    )
    incumbent = package.candidate(entry["variant"]).id
    ledger = root / "verification.json"
    ledger.write_text(
        json.dumps(
            {
                "schema_version": selection.VERIFICATION,
                "evidence_kind": "independent_reconciliation",
                "variants": [entry],
                "upstream_order": "policy_first",
                "incumbent": incumbent,
            }
        ),
        encoding="utf-8",
    )
    policy = selection.ResearchSelection(package, ledger, file_sha(ledger))
    return policy, root, requests, refs, limits, incumbent, order


def test_verified_cpu_uses_the_same_native_memory_rule_and_exposes_actual_work(package_case):
    policy, root, requests, refs, limits, incumbent, order = package_case
    unknown = policy.suggest(requests, refs, constraints=limits)
    assert unknown["selected"] is None
    assert unknown["candidates"][incumbent]["reasons"] == ["working_set_unknown"]

    run = policy.run(requests, refs, root / "run", constraints=limits, batches=2)
    assert run["status"] == "executed", run
    assert run["fallback"] is None
    assert run["actual_candidate"] == run["decision"]["selected"] == incumbent
    decision = run["live_decision"]
    assert decision["task"]["features"]["upstream_order"] == "policy_first"
    assert decision["candidates"][incumbent]["layout"] == "original"
    assert decision["task"]["constraints"] == {
        **limits,
        "device_bytes": None,
        "device_ordinal": None,
    }
    observation = decision["candidates"][incumbent]["resource"]
    policy = selection.ResearchSelection(
        policy.package,
        policy.verification,
        policy.expected_verification,
        observation_digests=[observation["observation_digest"]],
    )
    assert observation["launch_options"] == {"workers": 1, "pipeline": True}
    assert decision == policy.suggest(
        requests,
        refs,
        constraints=limits,
        batches=2,
        observations={incumbent: observation},
    )
    tightened = policy.suggest(
        requests,
        refs,
        constraints=limits | {"memory_bytes": 1},
        batches=2,
        observations={incumbent: observation},
    )
    assert tightened["selected"] is None
    assert tightened["candidates"][incumbent]["reasons"] == ["working_set_unknown"]
    for stale in (
        {"constraints": limits | {"cpu_workers": 2}},
        {"constraints": limits | {"temp_bytes": 1}},
        {"batches": 1},
        {"cache_state": "warm"},
    ):
        replay = policy.suggest(
            requests,
            refs,
            **(
                {"constraints": limits, "batches": 2, "observations": {incumbent: observation}}
                | stale
            ),
        )
        assert replay["candidates"][incumbent]["reasons"] == ["working_set_unknown"]
    unbound = {key: value for key, value in observation.items() if key != "observation_binding"}
    edited = observation | {"resource_budget": {"reason": "admitted", "effective_bytes": 1}}
    for invalid in (unbound, edited):
        replay = policy.suggest(
            requests,
            refs,
            constraints=limits,
            batches=2,
            observations={incumbent: invalid},
        )
        assert replay["candidates"][incumbent]["reasons"] == ["working_set_unknown"]
    for index, stat in enumerate(run["native"], 1):
        assert stat["actual"] == "cpu" and stat["device_rows"] == stat["initialization_ns"] == 0
        assert stat["worker_limit"] == 1 and stat["device"] is None
        assert (
            stat["resource_budget"]["effective_bytes"]
            == observation["resource_budget"]["effective_bytes"]
        )
        assert (
            stat["resource_budget"]["minimum_bytes"]
            == observation["resource_budget"]["minimum_bytes"]
        )
        assert stat["resource_budget"]["reason"] == observation["resource_budget"]["reason"]
        raw = (root / "run" / str(index) / "complete" / "requests.bin").read_bytes()
        assert [int.from_bytes(raw[i : i + 8], "little") for i in range(0, len(raw), 8)] == order

    with pytest.raises(ValueError, match="forced CPU mode"):
        policy.run(
            requests,
            refs,
            root / "conflict",
            constraints=limits | {"device_ordinal": 1},
            mode="cpu",
        )
    for key, value, reason in (
        ("memory_bytes", 1, "existing_usage_exceeds_limit"),
        ("temp_bytes", 1, "temporary_budget"),
    ):
        result = policy.run(requests, refs, root / key, constraints=limits | {key: value})
        assert result["status"] == "blocked"
        assert result["decision"]["candidates"][incumbent]["basis_reason"] == reason
        assert not (root / key).exists()


def test_device_and_modified_request_cannot_use_cpu_proof(package_case, tmp_path):
    policy, _, requests, refs, limits, incumbent, order = package_case
    forced = policy.run(
        requests, refs, tmp_path / "device", constraints=limits, mode="require-device"
    )
    assert forced["status"] == "blocked"
    assert forced["decision"]["candidates"][incumbent]["reasons"] == ["mode_conflict"]
    unknown = policy.run(
        requests, refs, tmp_path / "other", constraints=limits, requested_variant="not-generated"
    )
    assert unknown["decision"]["reason"] == "variant_not_in_current_package"
    changed = tmp_path / "changed"
    write_rows(changed, reversed(order))
    unverified = policy.run(changed, refs, tmp_path / "refused", constraints=limits)
    assert unverified["decision"]["candidates"][incumbent]["reasons"] == ["unverified_variant"]
    assert not list(tmp_path.glob("*/1/complete"))


def test_synthetic_calibrated_memory_envelope_is_inclusive_and_no_gib_ceiling():
    # Synthetic observations test the resource rule only. They do not enroll any device.
    key = "cpu"
    memory = {
        "version": BUDGET_VERSION,
        "unit": "bytes",
        "accounting": "synthetic",
        "available_bytes": 4 * 1024**3,
        "accounted_bytes": 8192,
        "granularity_bytes": 4096,
        "background_drop_bytes": 128,
        "limits": {},
    }
    required = 2 * 1024**3
    automatic = memory_budget(memory, minimum_bytes=required)
    tightened = memory_budget(memory, memory_bytes=1024**3, minimum_bytes=required)
    assert automatic["reason"] == "admitted" and automatic["effective_bytes"] > 1024**3
    assert tightened["reason"] == "minimum_working_set_exceeds_budget"
    config = {"block_rows": 128, "workers": 4, "in_flight": 2, "cache_growth_bytes": 512}
    reports = [
        {
            "resource_budget": automatic | {"effective_bytes": allowance},
            "initial_budget": automatic | {"effective_bytes": allowance},
            "initial_config": config,
            "capacity": 4096,
        }
        for allowance in (required - 1024, required + 1024)
    ]
    data = {
        "registration": {"spec": {"arms": {key: {"mode": "cpu"}}}},
        "runtime_scope": {key: {"block_rows": [128, 128]}},
        "report": {"pairs": [{"attempt": 1}, {"attempt": 2}]},
        "attempts": [{"sessions": [{"arm": key, "native": [report]}]} for report in reports],
    }
    probe_budget = automatic | {"effective_bytes": required}
    observed = {
        "initial_config": config,
        "capacity": 4096,
        "reason": "admitted",
        "resource_budget": probe_budget,
        "initial_budget": probe_budget,
    }
    assert selection._calibrated_resources(data, key, observed)
    assert not selection._calibrated_resources(data, key, observed | {"initial_budget": automatic})
    assert not selection._calibrated_resources(data, key, observed | {"initial_budget": tightened})
    assert not selection._calibrated_resources(
        data,
        key,
        observed | {"initial_config": config | {"block_rows": 256}},
    )
    data["report"]["pairs"].pop()
    assert not selection._calibrated_resources(data, key, observed)
    reports[1]["initial_config"] = config | {"workers": 2, "block_rows": 256}
    data["report"]["pairs"].append({"attempt": 2})
    unmeasured = observed | {"initial_config": config | {"block_rows": 256}}
    assert not selection._calibrated_resources(data, key, unmeasured)
    measured = observed | {
        "initial_config": reports[1]["initial_config"],
        "resource_budget": reports[1]["resource_budget"],
        "initial_budget": reports[1]["initial_budget"],
    }
    assert not selection._calibrated_resources(data, key, measured)


def test_changed_verification_file_never_authorizes_launch(tmp_path):
    ledger = tmp_path / "verification.json"
    raw = json.dumps(
        {
            "schema_version": selection.VERIFICATION,
            "evidence_kind": "independent_reconciliation",
            "variants": [],
        }
    ).encode()
    ledger.write_bytes(raw)
    digest = sha256(raw).hexdigest()
    ledger.write_bytes(raw + b"\n")
    with pytest.raises(ValueError, match="changed"):
        selection._read_verified(Path(ledger), digest)


def test_native_reuse_preflight_reports_the_effective_cache(tmp_path):
    rustc = shutil.which("rustc")
    if not rustc or sys.platform not in {"win32", "linux"}:
        pytest.skip("requires the native Windows or Linux Rust selector")
    from test_selector_evidence import _workbook
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence

    source, bundle = tmp_path / "source.xlsx", tmp_path / "bundle"
    args, declaration, expected = _workbook(source)
    proof = prepare_selector_evidence(source, *args, declaration)
    generate(source, bundle, *args, evidence=proof)
    binary = tmp_path / ("selector.exe" if os.name == "nt" else "selector")
    build = compile_bundle(bundle, binary, rustc)
    selector, targets, lower, upper = args
    contract = {
        "selector": selector,
        "columns": ["p", "s", "amount"],
        "targets": targets,
        "id_columns": 2,
        "tolerance": 1e-6,
    }
    pkg = selection.NativePackage(
        source, bundle, binary, expected_binary=build["binary_sha256"], contract=contract
    )
    candidate = pkg.candidate({"mode": "cpu", "variant": "reuse", "options": {}})
    requests = tmp_path / "ids.txt"
    references = {"independent": tmp_path / "reference.jsonl"}
    rows = list(range(lower, upper + 1)) * 4
    write_rows(requests, rows)
    write_rows(references["independent"], expected * 4)
    limits = selection._constraints({"memory_bytes": 1024**3, "temp_bytes": 8 * 1024**2})
    root = tmp_path / "native"
    facts = selection._request_summary(requests, lower, upper, paths=references)
    probe = pkg.preflight(candidate, requests, facts, root, 1, limits, timeout=30)
    assert probe["reason"] == "admitted"
    output, failure, _ = pkg._launch(
        candidate, requests, facts, root, references, 1, limits, timeout=30
    )
    assert failure is None
    runtime = output[0]["execution"]
    assert probe["initial_config"] == runtime["initial_config"]
    assert probe["initial_config"]["cache_growth_bytes"] > 0
    frozen = {
        "registration": {"spec": {"arms": {"cpu": {"mode": "cpu"}}}},
        "report": {"pairs": [{"attempt": 1}]},
        "attempts": [{"sessions": [{"arm": "cpu", "native": [runtime]}]}],
    }
    assert selection._calibrated_resources(frozen, "cpu", probe)


def test_same_native_schedule_blocks_out_of_range_budget_before_work(package_case, tmp_path):
    policy, _, requests, refs, original, incumbent, _ = package_case
    pkg = policy.package
    ledger = selection.read_json(policy.verification)
    candidate = pkg.candidate(ledger["variants"][0]["variant"])
    assert candidate.id == incumbent
    limits = selection._constraints(original)
    facts = selection._request_summary(requests, *pkg.plan["bounds"], paths=refs)
    root = tmp_path / "guarded"
    probe = pkg.preflight(candidate, requests, facts, root, 1, limits, timeout=30)
    admitted = probe["initial_budget"]["effective_bytes"]
    snapshot = {
        "config": list(selection._window(probe)[:4]),
        "cache": [probe["initial_config"]["cache_growth_bytes"]] * 2,
        "launch_host": [probe["resource_budget"]["effective_bytes"]] * 2,
        "initial_host": [admitted] * 2,
        "live_host": [admitted] * 2,
        "device": [0, 0],
        "live_device": [0, 0],
    }
    reports, failure, _ = pkg._launch(
        candidate, requests, facts, root, refs, 1, limits, 30, calibration=snapshot
    )
    assert failure is None and reports
    rejected = snapshot | {"initial_host": [admitted + 8192] * 2}
    refused = tmp_path / "refused"
    reports, failure, _ = pkg._launch(
        candidate,
        requests,
        facts,
        refused,
        refs,
        1,
        limits,
        30,
        calibration=rejected,
    )
    assert not reports and failure["phase"] == "selection_preflight"
    assert failure["native"]["written_rows"] == failure["native"]["kernel_count"] == 0
    assert not (refused / "1/complete").exists()


def _comparison_fixture(policy, requests, refs, limits, incumbent, *, batches=1, cache="warm"):
    pkg = policy.package
    facts, inventory, _, task = policy._prepare(
        requests,
        refs,
        "auto",
        None,
        "typical_session",
        batches,
        cache,
        limits,
        None,
        [0],
    )
    cpu = inventory[incumbent][0]
    cuda = pkg.candidate({"mode": "require-device", "variant": "full", "options": {}})
    cuda = selection.replace(cuda, verification="synthetic-test")
    profile = {
        "id": "synthetic-test",
        "requests": facts["sha256"],
        "reference": facts["reference_sha256"]["independent"],
        "rows": facts["count"],
        "selector_window": facts["selector_window"],
    }
    arms = {
        side: {
            "mode": route.mode,
            "variant": route.variant,
            "options": selection._effective_candidate(route, task.constraints).options,
            "binary": task.binding["binary"],
            "build": task.binding["build"],
            "plan": task.binding["package"],
            "math": task.binding["math"],
            "combined": False,
        }
        for side, route in (("cpu", cpu), ("candidate", cuda))
    }
    spec = {
        "limits": limits | {"cpu_ids": [0]},
        "arms": arms,
        "profiles": {"confirmation": profile},
        "purpose": "confirmation",
        "cache_state": "warm",
        "synthetic": False,
        "batches": batches,
        "contract": task.output["contract"],
        "environment": {"synthetic_test": True},
    }
    calibration = {
        "incumbent": incumbent,
        "candidate": cuda.id,
        "status": "qualified",
        "registration": {"spec": spec},
    }
    inventory[cuda.id] = (cuda, {"device": "synthetic-only"})
    return facts, inventory, task, cpu, cuda, calibration


def test_math_scope_precedes_resource_calibration_and_probe(package_case):
    policy, _, requests, refs, limits, incumbent, _ = package_case
    _, _, task, cpu, cuda, calibration = _comparison_fixture(
        policy, requests, refs, limits, incumbent
    )
    assert selection._comparison_scope(calibration, cuda, cpu, task) is None
    changed = selection.replace(task, binding=task.binding | {"math": "different-current-math"})
    assert selection._comparison_scope(calibration, cuda, cpu, changed) == "comparison_math_changed"
    del calibration["registration"]["spec"]["arms"]["candidate"]["math"]
    assert selection._comparison_scope(calibration, cuda, cpu, task) == "comparison_math_unverified"


def test_cold_auto_with_warm_device_calibration_never_probes_cuda(
    package_case, tmp_path, monkeypatch
):
    policy, _, requests, refs, limits, incumbent, _ = package_case
    facts, inventory, task, _, _, calibration = _comparison_fixture(
        policy,
        requests,
        refs,
        limits,
        incumbent,
        cache="cold",
    )
    monkeypatch.setattr(policy, "_prepare", lambda *_: (facts, inventory, incumbent, task))
    monkeypatch.setattr(policy, "calibrations", (calibration,))
    probe = policy.package.preflight
    probed = []

    def watch(candidate, *args, **kwargs):
        probed.append(candidate.mode)
        if candidate.mode == "require-device":
            pytest.fail("out-of-scope calibration initialized CUDA")
        return probe(candidate, *args, **kwargs)

    monkeypatch.setattr(policy.package, "preflight", watch)
    result = policy.run(requests, refs, tmp_path / "cpu", constraints=limits)
    assert result["status"] == "executed" and result["actual_candidate"] == incumbent
    assert probed == ["cpu"]


def test_pair_capture_binds_provider_at_capture_and_rechecks_launch(package_case, monkeypatch):
    from tools.research.issue153.protocol import Difference
    from tools.research.issue179 import measure

    policy, root, _, _, _, _, _ = package_case
    pkg = policy.package
    arm = {"binary": pkg.binary, "bundle": pkg.bundle, "mode": "cpu", "variant": "full"}
    manifest = {"source": {"sha256": pkg.binding["source"]}, "contract": pkg.contract}
    _, _, _, _, verify_launch, binding = measure._artifacts(arm, root, manifest)
    assert binding["math"] == pkg.binding["math"]
    verify_launch(None)
    monkeypatch.setattr(measure, "math_implementation", lambda *args: ("changed-provider", None))
    with pytest.raises(Difference, match="frozen math provider"):
        verify_launch(None)


@pytest.mark.parametrize("phase", ["selection_preflight", "transfer_from_device"])
def test_only_pre_work_calibration_failure_can_fall_back(
    package_case, tmp_path, monkeypatch, phase
):
    from tools.research.issue179 import measure

    policy, _, requests, refs, limits, incumbent, _ = package_case
    facts, inventory, task, _, cuda, calibration = _comparison_fixture(
        policy, requests, refs, limits, incumbent
    )
    monkeypatch.setattr(policy, "_prepare", lambda *_: (facts, inventory, incumbent, task))
    monkeypatch.setattr(policy, "calibrations", (calibration,))
    monkeypatch.setattr(
        measure, "environment", lambda _: calibration["registration"]["spec"]["environment"]
    )
    monkeypatch.setattr(measure, "current_cpu_ids", lambda: [0])
    monkeypatch.setattr(
        selection,
        "_candidate_timing",
        lambda *args: (
            selection.Timing(
                incumbent, cuda.id, (100,) * 30, (80,) * 30, "case", "paired_advantage"
            ),
            None,
        ),
    )
    make_probe = policy.package.preflight
    launch = policy.package._launch
    launched = []

    def probe(candidate, *args, **kwargs):
        if candidate.mode == "require-device":
            return {
                "reason": "admitted",
                "device": "synthetic-only",
                "temporary": {"effective_bytes": limits["temp_bytes"]},
            }
        return make_probe(candidate, *args, **kwargs)

    def exercise(candidate, reqs, summary, root, *args, **kwargs):
        launched.append(candidate.mode)
        if candidate.mode == "require-device":
            root.mkdir()
            (root / "retained-native.bin").write_bytes(b"x" * 1024)
            return (
                [],
                {
                    "phase": phase,
                    "native": {
                        "written_rows": 0,
                        "kernel_count": 0 if phase == "selection_preflight" else 1,
                    },
                },
                100,
            )
        return launch(candidate, reqs, summary, root, *args, **kwargs)

    monkeypatch.setattr(policy.package, "preflight", probe)
    monkeypatch.setattr(policy.package, "_launch", exercise)
    outcome = policy.run(
        requests, refs, tmp_path / "experiment", constraints=limits, cache_state="warm"
    )
    if phase == "selection_preflight":
        assert launched == ["require-device", "cpu"]
        assert outcome["status"] == "executed" and outcome["fallback"]["to"] == incumbent
        assert (tmp_path / "experiment/fallback/1/complete").is_dir()
        assert outcome["native"][0]["temp_limit_bytes"] == limits["temp_bytes"] - 1024
        assert outcome["temporary"]["retained_bytes"] >= 1024
        assert outcome["temporary"]["observed_peak_bytes"] <= limits["temp_bytes"]
    else:
        assert launched == ["require-device"]
        assert outcome["status"] == "failed" and outcome["fallback"] is None
        assert outcome["failure"]["phase"] == phase


@pytest.mark.parametrize("incumbent_fails", [True, False], ids=["blocked", "admitted"])
def test_preflight_fallback_returns_a_receipt(package_case, tmp_path, monkeypatch, incumbent_fails):
    from tools.research.issue179 import measure

    policy, _, requests, refs, limits, incumbent, _ = package_case
    facts, inventory, task, _, cuda, calibration = _comparison_fixture(
        policy, requests, refs, limits, incumbent
    )
    monkeypatch.setattr(policy, "_prepare", lambda *_: (facts, inventory, incumbent, task))
    monkeypatch.setattr(policy, "calibrations", (calibration,))
    monkeypatch.setattr(
        measure, "environment", lambda _: calibration["registration"]["spec"]["environment"]
    )
    monkeypatch.setattr(measure, "current_cpu_ids", lambda: [0])
    monkeypatch.setattr(
        selection,
        "_candidate_timing",
        lambda *args: (
            selection.Timing(
                incumbent, cuda.id, (100,) * 30, (80,) * 30, "case", "paired_advantage"
            ),
            None,
        ),
    )
    original_probe = policy.package.preflight
    errors = {
        cuda.id: "selected route timed out",
        incumbent: "incumbent preflight exited with an error",
    }
    probed = []

    def probe(candidate, *args, **kwargs):
        repeated = candidate.id in probed
        probed.append(candidate.id)
        if repeated and (candidate.mode == "require-device" or incumbent_fails):
            return {"reason": "preflight_failed", "error": errors[candidate.id]}
        if candidate.mode == "require-device":
            return {
                "reason": "admitted",
                "device": "synthetic-only",
                "temporary": {"effective_bytes": limits["temp_bytes"]},
            }
        return original_probe(candidate, *args, **kwargs)

    monkeypatch.setattr(policy.package, "preflight", probe)
    if incumbent_fails:
        monkeypatch.setattr(
            policy.package,
            "_launch",
            lambda *_args, **_kwargs: pytest.fail("unexpected native launch"),
        )
    root = tmp_path / "research"
    result = policy.run(requests, refs, root, constraints=limits, cache_state="warm")
    assert probed == [incumbent, cuda.id, cuda.id, incumbent]
    assert result["schema_version"] == selection.RECEIPT
    assert result["decision"]["selected"] == cuda.id
    assert result["temporary"]["original_limit_bytes"] == limits["temp_bytes"]
    if not incumbent_fails:
        assert result["status"] == "executed" and result["actual_candidate"] == incumbent
        assert result["fallback"]["to"] == incumbent and result["failure"] is None
        assert result["native"][0]["temp_limit_bytes"] == limits["temp_bytes"]
        assert result["fallback"]["basis"]["resource"]["error"] == errors[cuda.id]
        return
    assert result["status"] == "blocked" and result["live_decision"]["selected"] is None
    assert result["failure"] == {
        "phase": "preflight",
        "reason": "preflight_failed",
        "message": errors[incumbent],
    }
    for ident, error in errors.items():
        assert result["live_decision"]["candidates"][ident]["resource"]["error"] == error
    assert result["fallback"] is result["actual_candidate"] is result["execution_wall_ns"] is None
    assert result["native"] == []
    assert result["temporary"]["retained_bytes"] == 0 and not root.exists()


def test_complete_timing_cohort_requires_each_accepted_pair_to_match(package_case):
    policy, _, requests, refs, limits, incumbent, _ = package_case
    _, _, task, cpu, cuda, calibration = _comparison_fixture(
        policy, requests, refs, limits, incumbent
    )
    # These isolated synthetic times and resource samples are not device evidence.
    sample = {
        "initial_config": {"block_rows": 4, "workers": 2, "in_flight": 1, "cache_growth_bytes": 0},
        "capacity": 64,
        "layout": "original",
        "reason": "admitted",
        "resource_budget": {"effective_bytes": 1024**3},
        "initial_budget": {"effective_bytes": 1024**3},
        "temporary": {"effective_bytes": limits["temp_bytes"]},
        "temp_limit_bytes": limits["temp_bytes"],
    }
    gpu = sample | {
        "device": "simulated",
        "device_verification": "test-only",
        "device_budget": {"effective_bytes": 2048},
        "device_live_effective_bytes": [1024, 1024],
    }
    other_window = gpu | {"initial_config": gpu["initial_config"] | {"block_rows": 8}}
    wrong = [other_window] * 29 + [gpu]
    calibration.update(
        workload="case",
        evidence="test-log",
        sessions=(),
        report={
            "pairs": [
                {"attempt": i, "cpu_ns": 100, "candidate_ns": 60 if i < 30 else 120}
                for i in range(1, 31)
            ],
            "reason": "paired_advantage",
        },
        attempts=[
            {
                "sessions": [
                    {"arm": "cpu", "native": [sample]},
                    {"arm": "candidate", "native": [arm]},
                ]
            }
            for arm in wrong
        ],
    )
    probes = {cpu.id: sample, cuda.id: gpu}
    env = calibration["registration"]["spec"]["environment"]
    result, why = selection._candidate_timing(calibration, cuda, cpu, task, probes, env)
    assert result is None and why == "comparison_resource_out_of_range"

    # A separate complete cohort can measure the live point. Slight changes
    # between observed headroom endpoints do not change its discrete schedule.
    low, high = 1024**3 - 64, 1024**3 + 64
    native_samples = [
        gpu | {"initial_budget": {"effective_bytes": low if i % 2 else high}} for i in range(30)
    ]
    calibration["attempts"] = [
        {
            "sessions": [
                {"arm": "cpu", "native": [sample]},
                {"arm": "candidate", "native": [arm]},
            ]
        }
        for arm in native_samples
    ]
    calibration["report"]["pairs"] = [
        {"attempt": i, "cpu_ns": 100, "candidate_ns": 80} for i in range(1, 31)
    ]
    result, why = selection._candidate_timing(calibration, cuda, cpu, task, probes, env)
    assert why is None and result.launch_limits["initial_host"] == [low, high]


def test_public_portfolio_weights_distinct_verified_workloads_and_gates_actual_run(
    package_case,
    tmp_path,
    monkeypatch,
):
    from tools.research.issue179 import measure

    if sys.platform == "linux":
        monkeypatch.setattr(measure, "psutil", None)
    policy, _, requests, refs, limits, incumbent, order = package_case
    pkg = policy.package
    env = {"kind": "synthetic timings, real native preflights and execution"}
    monkeypatch.setattr(measure, "environment", lambda _: env)
    long_requests = tmp_path / "long.txt"
    long_refs = {"independent": tmp_path / "long-ref.jsonl"}
    write_rows(long_requests, order * 3)
    long_refs["independent"].write_bytes(refs["independent"].read_bytes() * 3)
    submitted = {"short": (requests, refs, 80), "long": (long_requests, long_refs, 120)}
    original = selection.read_json(policy.verification)
    primary_spec = original["variants"][0]["variant"]
    alternative_spec = {"mode": "cpu", "variant": "full", "options": {"workers": 1}}
    alternative = pkg.candidate(alternative_spec)
    entries = original["variants"] + [
        selection.verify_candidate(
            pkg, spec, input_path, oracle, tmp_path / f"verify-{label}-{index}", constraints=limits
        )
        for label, (input_path, oracle, _) in submitted.items()
        for index, spec in enumerate((primary_spec, alternative_spec))
        if label != "short" or index != 0
    ]
    ledger = tmp_path / "portfolio-ledger.json"
    ledger.write_text(json.dumps(original | {"variants": entries}), encoding="utf-8")
    reader = selection.ResearchSelection(pkg, ledger, file_sha(ledger))
    portfolio, calibrations, pins = {}, [], []
    for label, (input_path, oracle, alternative_ns) in submitted.items():
        batches = 1 if label == "short" else 2
        probes = {}
        for ident in (incumbent, alternative.id):
            issued = reader.observe(
                input_path, oracle, tmp_path, variant=ident, constraints=limits, batches=batches
            )
            probes[ident] = issued["observation"]
            pins.append(issued["observation"]["observation_digest"])
        cpu_ids = issued["cpu_ids"]
        portfolio[label] = selection.Workload(
            input_path,
            oracle,
            limits,
            probes,
            env,
            cpu_ids=cpu_ids,
            batches=batches,
        )
        _, inventory, _, task = reader._prepare(
            input_path,
            oracle,
            "auto",
            None,
            "typical_session",
            batches,
            "warm",
            limits,
            None,
            cpu_ids,
        )
        profile = {
            "id": f"test-profile-{label}",
            "requests": task.request_set_digest,
            "reference": task.features["reference_sha256"]["independent"],
            "rows": task.features["rows"],
            "selector_window": task.features["selector_window"],
        }
        arms = {
            side: {
                "mode": route.mode,
                "variant": route.variant,
                "combined": False,
                "options": selection._effective_candidate(route, task.constraints).options,
                "binary": task.binding["binary"],
                "build": task.binding["build"],
                "plan": task.binding["package"],
                "math": task.binding["math"],
            }
            for side, route in (("cpu", inventory[incumbent][0]), ("candidate", alternative))
        }
        per_attempt = limits["temp_bytes"] // batches
        samples = {
            side: {
                "arm": side,
                "native": [probes[ident] | {"temp_limit_bytes": per_attempt}] * batches,
            }
            for side, ident in (("cpu", incumbent), ("candidate", alternative.id))
        }
        # Timings are test values. The real public API still reads the request,
        # verifies the variant scope and binds live native resource observations.
        calibrations.append(
            {
                "candidate": alternative.id,
                "incumbent": incumbent,
                "status": "qualified",
                "workload": label,
                "evidence": f"test-log-{label}",
                "sessions": tuple(f"test-{label}-{side}-{i}" for side in arms for i in range(6)),
                "registration": {
                    "spec": {
                        "purpose": "development",
                        "synthetic": False,
                        "environment": env,
                        "cache_state": "warm",
                        "profiles": {"development": profile},
                        "limits": limits | {"cpu_ids": cpu_ids, "temp_bytes": per_attempt},
                        "arms": arms,
                        "batches": batches,
                        "contract": task.output["contract"],
                    }
                },
                "report": {
                    "reason": "development_only",
                    "pairs": [
                        {"attempt": i, "cpu_ns": 100, "candidate_ns": alternative_ns}
                        for i in range(1, 7)
                    ],
                },
                "attempts": [{"sessions": list(samples.values())} for _ in range(6)],
            }
        )
    policy = selection.ResearchSelection(
        pkg,
        ledger,
        file_sha(ledger),
        calibrations=calibrations,
        observation_digests=pins,
    )
    for label, (input_path, oracle, _) in submitted.items():
        scope = portfolio[label]
        opts = dict(
            constraints=limits,
            observations=scope.observations,
            cpu_ids=scope.cpu_ids,
            environment=env,
            cache_state="warm",
            objective="cumulative",
            workloads=portfolio,
            batches=scope.batches,
        )
        selected = policy.suggest(input_path, oracle, frequencies={"short": 20, "long": 10}, **opts)
        assert selected["selected"] == alternative.id, selected
        assert selected["candidates"][alternative.id]["estimated_cost_ns"] == 2800
        assert selected["task"]["portfolio"][label]["request_set_digest"] == file_sha(input_path)
        assert (
            policy.suggest(input_path, oracle, frequencies={"short": 10, "long": 20}, **opts)[
                "selected"
            ]
            == incumbent
        )
        without_local = opts | {"observations": {incumbent: scope.observations[incumbent]}}
        assert (
            policy.suggest(
                input_path,
                oracle,
                frequencies={"short": 20, "long": 10},
                **without_local,
            )["selected"]
            == incumbent
        )
    run = policy.run(
        long_requests,
        long_refs,
        tmp_path / "weighted-run",
        constraints=limits,
        cache_state="warm",
        objective="cumulative",
        frequencies={"short": 20, "long": 10},
        workloads=portfolio,
        batches=2,
    )
    assert run["status"] == "executed" and run["actual_candidate"] == alternative.id, run
    assert len(run["native"]) == 2
    assert all(item["temp_limit_bytes"] == limits["temp_bytes"] // 2 for item in run["native"])


def test_native_resident_session_reserves_all_retained_storage(package_case, tmp_path):
    original, _, _, _, limits, _, _ = package_case
    pkg = original.package
    if pkg.contract["selector"] != fixtures.B_INPUT:
        pytest.skip("the B financial fixture reproduces the 16-batch cap")
    requests = tmp_path / "session-input.txt"
    references = {"independent": tmp_path / "reference.jsonl"}
    order = [1 + i % 9 for i in range(1000)]
    write_rows(requests, order)
    write_rows(references["independent"], (fixtures.b_reference(row) for row in order))
    spec = {"mode": "cpu", "variant": "full", "options": {}}
    variant = pkg.candidate(spec).id
    verified = selection.verify_candidate(
        pkg,
        spec,
        requests,
        references,
        tmp_path / "verify",
        constraints=limits,
    )
    ledger = tmp_path / "session-ledger.json"
    ledger.write_text(
        json.dumps(
            {
                "schema_version": selection.VERIFICATION,
                "evidence_kind": "independent_reconciliation",
                "variants": [verified],
                "incumbent": variant,
            }
        ),
        encoding="utf-8",
    )
    policy = selection.ResearchSelection(pkg, ledger, file_sha(ledger))
    insufficient = tmp_path / "insufficient"
    blocked = policy.run(
        requests,
        references,
        insufficient,
        constraints=limits | {"temp_bytes": 2_100_000},
        batches=16,
    )
    assert blocked["status"] == "blocked" and not insufficient.exists()
    assert blocked["decision"]["candidates"][variant]["basis_reason"] == "temporary_budget"

    sufficient = tmp_path / "sufficient"
    cap = 128 * 1024**2
    executed = policy.run(
        requests,
        references,
        sufficient,
        constraints=limits | {"temp_bytes": cap},
        batches=16,
    )
    assert executed["status"] == "executed", executed
    assert len(executed["native"]) == 16
    actual = sum(path.stat().st_size for path in sufficient.rglob("*") if path.is_file())
    temporary = executed["decision"]["candidates"][variant]["resource"]["temporary"]
    assert temporary["effective_bytes"] == cap // 16
    assert all(stat["temp_limit_bytes"] == cap // 16 for stat in executed["native"])
    assert executed["decision"]["task"]["constraints"]["temp_bytes"] == cap
    assert (
        executed["temporary"]["observed_peak_bytes"]
        == executed["temporary"]["retained_bytes"]
        == actual
        <= cap
    )


def test_bounded_native_failure_keeps_receipt_visible_without_overspending(package_case, tmp_path):
    policy, _, requests, refs, limits, incumbent, _ = package_case
    pkg = policy.package
    _, inventory, _, _ = policy._prepare(
        requests,
        refs,
        "cpu",
        None,
        "typical_session",
        1,
        "cold",
        limits,
        None,
        None,
    )
    facts = selection._request_summary(requests, *pkg.plan["bounds"], paths=refs)
    root = tmp_path / "failed"
    storage = selection._SessionStorage(root, 10)
    runs, failure, _ = pkg._launch(
        inventory[incumbent][0],
        requests,
        facts,
        root,
        refs,
        1,
        limits | {"temp_bytes": 10},
        30,
        storage=storage,
    )
    assert not runs and failure["phase"] == "preflight"
    assert "request spool exceeds" in failure["message"]
    assert not (root / "1" / "failure.json").exists()
    assert storage.record()["observed_peak_bytes"] <= 10


@pytest.mark.skipif(
    sys.platform != "linux", reason="requires native Linux affinity and mount observations"
)
def test_linux_observation_replays_without_psutil(package_case, tmp_path, monkeypatch):
    from tools.research.issue165.measure import _expand_cpus
    from tools.research.issue179 import measure

    monkeypatch.setattr(measure, "psutil", None)
    policy, _, requests, refs, limits, incumbent, _ = package_case
    issued = policy.observe(requests, refs, tmp_path, variant=incumbent, constraints=limits)
    observation = issued["observation"]
    assert issued["cpu_ids"] == sorted(os.sched_getaffinity(0))
    assert _expand_cpus(observation["cpu_affinity"]) == issued["cpu_ids"]
    assert observation["reason"] == "admitted" and issued["environment"]["filesystem"]
    policy = selection.ResearchSelection(
        policy.package,
        policy.verification,
        policy.expected_verification,
        observation_digests=[observation["observation_digest"]],
    )
    kwargs = {
        "constraints": limits,
        "cache_state": "warm",
        "environment": issued["environment"],
        "observations": {incumbent: observation},
    }
    assert (
        policy.suggest(requests, refs, **kwargs, cpu_ids=issued["cpu_ids"])["selected"] == incumbent
    )
    assert policy.suggest(requests, refs, **kwargs, cpu_ids=[])["selected"] is None


def test_unobservable_affinity_retains_cpu_without_a_device_probe(
    package_case, tmp_path, monkeypatch
):
    from tools.research.issue179 import measure

    policy, _, requests, refs, limits, incumbent, _ = package_case
    facts, inventory, task, _, _, calibration = _comparison_fixture(
        policy, requests, refs, limits, incumbent
    )
    monkeypatch.setattr(policy, "_prepare", lambda *_: (facts, inventory, incumbent, task))
    monkeypatch.setattr(policy, "calibrations", (calibration,))

    def unavailable():
        raise OSError("affinity permission denied")

    monkeypatch.setattr(measure, "_affinity", unavailable)
    monkeypatch.setattr(
        measure, "environment", lambda _: pytest.fail("environment probe without affinity")
    )
    with pytest.raises(ValueError, match="CPU affinity is unavailable"):
        policy.observe(requests, refs, tmp_path, variant=incumbent, constraints=limits)
    result = policy.run(
        requests, refs, tmp_path / "cpu-fallback", constraints=limits, cache_state="warm"
    )
    assert result["status"] == "executed" and result["actual_candidate"] == incumbent
    assert result["native"][0]["initialization_ns"] == result["native"][0]["device_rows"] == 0
