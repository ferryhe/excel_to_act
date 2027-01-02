from copy import deepcopy
import sys

import pytest

from tools.research.issue153.protocol import Difference, file_sha, read_rows, write_rows
from tools.research.issue179 import measure, pairs, study
from tools.research.issue179.fixture import synthetic


@pytest.fixture
def comparison(tmp_path):
    root = tmp_path / "synthetic"
    synthetic(root)
    return measure.load(root / "registration.json"), list(read_rows(root / "pairs.jsonl"))


def test_replay_reuses_placement_with_whole_pair_replacement(comparison):
    registered, rows = comparison
    result = pairs.replay(registered, rows)
    assert result == pairs.replay(registered, rows)
    assert result["valid_pairs"] == result["required_pairs"] == 30
    assert result["ratios"] == [0.8] * 30
    assert [(row["attempt"], row["replaces"]) for row in result["pairs"][:2]] == [(31, 1), (32, 2)]
    assert result["excluded"][0]["arms"] == ["candidate"]
    assert set(result["excluded"][1]["arms"]) == {"cpu", "candidate"}
    assert (
        result["pairs"][2]["attempt"] == 3
    )  # The implementation's own adjustment remains charged.
    raw_pairs = tuple((item["cpu_ns"], item["candidate_ns"]) for item in result["pairs"])
    assert (result["recommendation"], result["reason"]) == pairs.RULE["recommend"](
        pairs.RULE["Evidence"](True, True, True, True, True, raw_pairs)
    )
    assert result["median"] == result["upper_95"] == 0.8
    assert result["hardware_recommendation"] is None
    assert result["charged_ns"] == sum(
        session["wall_ns"] for pair in rows for session in pair["sessions"]
    )


@pytest.mark.parametrize(
    ("change", "reason"),
    [
        ("interruption", "process_exit"),
        ("duplicate", "duplicate_session"),
        ("cache", "cache_state_mismatch"),
        ("digest", "summary_mismatch"),
        ("identity", "frozen_identity_mismatch"),
        ("unknown", "adjustment_cause_unknown"),
        ("misattributed", "external_adjustment_without_observation"),
        ("resource", "resource_budget"),
        ("overlap", "overlapping_or_out_of_order_session"),
    ],
)
def test_replay_rejects_invalid_evidence(comparison, change, reason):
    registered, rows = comparison
    side = rows[2]["sessions"][0]
    if change == "interruption":
        side.update(status="failed", failure="process_exit")
    elif change == "duplicate":
        side["session_id"] = rows[1]["sessions"][0]["session_id"]
    elif change == "cache":
        side["observation"]["cache_state"] = "first-observed"
    elif change == "digest":
        side["output_digest"] = pairs.fingerprint("different valid SHA-256")
    elif change == "identity":
        side["binding"] = pairs.fingerprint("a different binary")
    elif change in ("unknown", "misattributed"):
        side["execution"]["adjustments"] = [
            {"cause": "unknown" if change == "unknown" else "external"}
        ]
    elif change == "resource":
        side["within_budget"] = False
    elif change == "overlap":
        side["start_ns"] = rows[1]["sessions"][1]["start_ns"]
        side["end_ns"] = side["start_ns"] + side["wall_ns"]
    checked = pairs.replay(registered, rows)
    assert checked["reason"] == "invalid_evidence"
    assert checked["recommendation"] is None
    assert checked["valid_pairs"] == 29
    assert reason == checked["failures"][0]["reasons"][0].split(":", 1)[-1]
    assert len(checked["excluded"]) == 2


@pytest.mark.parametrize("field", ["binary", "requests", "contract", "memory_bytes", "id"])
def test_alias_reuse_needs_both_arms_and_all_frozen_fields(comparison, field):
    registered, rows = comparison
    assert pairs.aliases({"same-host": (registered, rows), "fastest": (registered, rows)})[0][
        "aliases"
    ] == ["same-host", "fastest"]
    spec = deepcopy(registered["spec"])
    if field == "binary":
        mapping = spec["arms"]["cpu"]
    elif field in ("requests", "id"):
        mapping = spec["profiles"]["confirmation"]
    elif field == "memory_bytes":
        mapping = spec["limits"]
    else:
        mapping = spec
    mapping[field] = 101 if field == "memory_bytes" else pairs.fingerprint("changed")
    changed = pairs.freeze(spec)
    assert registered["registration_id"] != changed["registration_id"]
    with pytest.raises(ValueError, match="frozen order"):
        pairs.replay(changed, rows)
    relabeled = deepcopy(rows)
    for row in relabeled:
        row["registration_id"] = changed["registration_id"]
    with pytest.raises(ValueError, match="reused"):
        pairs.aliases({"same-host": (registered, rows), "other": (changed, relabeled)})


def test_incomplete_pair_replacement_cannot_pass(comparison):
    registered, rows = comparison
    result = pairs.replay(registered, rows[:-1])
    assert result["valid_pairs"] == 29
    assert result["required_pairs"] == 30
    assert result["reason"] == "incomplete"
    assert result["recommendation"] is None
    assert result["pending"] == [(2, 2)]


def test_shards_preserve_requested_positions_and_reject_changed_source(tmp_path):
    request = tmp_path / "request.jsonl"
    positions = [1, 5, 2, 2, 7, *range(30, 15, -1)]
    write_rows(request, positions)
    shards, size = measure.prepare_shards(request, tmp_path, len(positions), file_sha(request))
    assert len(shards) == 12
    assert [item for shard in shards for item in read_rows(shard)] == positions
    output = tmp_path / "ordered.jsonl"
    measure._merge(shards, output, 1024, size)
    assert list(read_rows(output)) == positions
    with pytest.raises(ValueError, match="temporary budget"):
        measure._merge(shards, tmp_path / "too-small", 1, size)
    other = tmp_path / "mutated"
    other.mkdir()
    with pytest.raises(Difference, match="prepared input digest"):
        measure.prepare_shards(request, other, len(positions), "0" * 64)


def test_reuse_reference_and_locate_first_changed_position(tmp_path):
    requests, reference, output, changed, invalid = (
        tmp_path / f"{name}.jsonl" for name in ("requests", "ref", "rows", "changed", "invalid")
    )
    write_rows(requests, [2, 1, 2])
    rows = [[2, 4.0], [1, 3.0], [2, 4.0]]
    write_rows(reference, rows)
    write_rows(output, rows)
    write_rows(changed, [rows[0], [1, 3.0000001], rows[2]])
    write_rows(invalid, [rows[0], [1, 3.01], rows[2]])
    profile = {"requests": file_sha(requests), "reference": file_sha(reference)}
    manifest = {
        "requests": {"rows": 3},
        "contract": {"columns": ["id", "amount"], "id_columns": 1, "tolerance": 1e-6},
    }
    frozen = (
        tmp_path,
        manifest,
        requests,
        [{"path": reference.name, "sha256": file_sha(reference)}],
        profile,
    )
    cache = {}
    first = measure.verify_output(output, frozen, "arm", cache)
    assert first["checked"] == 3 and first["method"] == "independent_full"
    assert measure.verify_output(output, frozen, "arm", cache)["method"] == "verified_shard_digest"
    with pytest.raises(Difference, match="digest drift") as problem:
        measure.verify_output(changed, frozen, "arm", cache)
    assert problem.value.detail["position"] == 2
    with pytest.raises(Difference, match="metric amount") as problem:
        measure.verify_output(invalid, frozen, "arm", cache)
    assert problem.value.detail["position"] == 2


@pytest.mark.parametrize("campaign", [False, True])
def test_short_real_process_is_interrupted(tmp_path, campaign):
    if measure.psutil is None:
        pytest.skip("the optional native environment provides psutil")
    cpus = measure._affinity()[0]
    pid = tmp_path / "pid.txt"
    command = [
        sys.executable,
        "-c",
        "import pathlib, psutil, sys, time; p = psutil.Process(); "
        "pathlib.Path(sys.argv[1]).write_text(f'{p.pid} {p.create_time()}'); time.sleep(10)",
        str(pid),
    ]
    code, expired, peak = measure._process(
        command,
        tmp_path / "process.log",
        {"cpu_ids": cpus, "memory_bytes": 1024**3},
        60 if campaign else 0.4,
        deadline_ns=measure.perf_counter_ns() + 400_000_000 if campaign else None,
    )
    assert code != 0 and expired and peak["simultaneous_processes"] >= 1
    assert peak["observation_error"] is None
    child_pid, created_at = pid.read_text().split()
    try:
        writer = measure.psutil.Process(int(child_pid))
        if writer.create_time() == float(created_at):
            writer.wait(timeout=0)
    except measure.psutil.NoSuchProcess:
        pass


@pytest.mark.parametrize("child_exits", [True, False])
def test_cancellation_waits_for_the_interrupted_descendant(tmp_path, monkeypatch, child_exits):
    if measure.psutil is None:
        pytest.skip("the optional native environment provides psutil")
    events = []

    class Launcher:
        pid = 123
        returncode = None

        def __enter__(self):
            return self

        def __exit__(self, *_):
            return None

        def poll(self):
            return self.returncode

        def kill(self):
            events.append("launcher kill")
            self.returncode = 1

        def wait(self):
            events.append("launcher wait")
            return self.returncode

    class Descendant:
        def kill(self):
            events.append("descendant kill")

    descendant = Descendant()

    class ProcessTree:
        def children(self, recursive):
            assert recursive
            return [descendant]

    def wait_for_descendants(processes, timeout):
        assert processes == [descendant] and 0 < timeout <= 1
        events.append("descendant wait")
        return ([descendant], []) if child_exits else ([], [descendant])

    monkeypatch.setattr(measure, "_sample", lambda *_: None)
    monkeypatch.setattr(measure.subprocess, "Popen", lambda *_, **__: Launcher())
    monkeypatch.setattr(measure.psutil, "Process", lambda _: ProcessTree())
    monkeypatch.setattr(measure.psutil, "wait_procs", wait_for_descendants)

    code, expired, observation = measure._process([], tmp_path / "process.log", {}, 0)

    assert code == 1 and expired
    assert events == ["descendant kill", "launcher kill", "launcher wait", "descendant wait"]
    if child_exits:
        assert observation["observation_error"] is None
    else:
        assert "had not exited" in observation["observation_error"]


def test_scoring_identity_can_be_reserved_without_exposing_the_future_dataset(comparison):
    registered, _ = comparison
    spec = deepcopy(registered["spec"])
    spec["profiles"]["scoring"] = None
    assert pairs.freeze(spec)["spec"]["profiles"]["scoring"] is None
    spec["profiles"]["scoring"] = spec["profiles"]["confirmation"]
    with pytest.raises(ValueError, match="distinct"):
        pairs.freeze(spec)


def test_failed_group_cannot_rank_its_successful_observations():
    rows = [{"name": "cpu", "status": "reconciled", "wall_ns": elapsed} for elapsed in range(1, 7)]
    rows[4]["status"] = "failed"
    summary = measure._summary(rows)["cpu"]
    assert summary["reconciled"] == 5
    assert summary["later_median_ns"] is None
    assert summary["later_range_ns"] is None
    assert summary["diagnostic_later_ns"] == [2, 3, 4, 6]


def test_live_registration_cannot_relabel_an_overlapping_cohort(comparison):
    registered, _ = comparison
    spec = _live_spec(registered)
    spec["profiles"]["confirmation"]["selector_window"] = [2, 10]
    with pytest.raises(ValueError, match="independently held out"):
        pairs.freeze(spec)
    spec["profiles"]["confirmation"]["selector_window"] = [11, 20]
    assert pairs.freeze(spec)["spec"]["profiles"]["confirmation"]["selector_window"] == [11, 20]


def test_explicit_child_memory_is_not_reduced_by_the_coordinator(monkeypatch):
    monkeypatch.setattr(
        measure,
        "memory_snapshot",
        lambda: {
            "version": "selector.resource_budget.v1",
            "unit": "bytes",
            "accounting": "process_address_space",
            "available_bytes": 16 * 1024**3,
            "accounted_bytes": 1024**3,
            "granularity_bytes": 4096,
            "background_drop_bytes": 0,
            "limits": {},
            "unknown": [],
        },
    )
    requested = 4 * 1024**3
    _, limits = measure._limits(
        {"memory_bytes": requested, "cpu_ids": [0], "temp_bytes": requested}, {}
    )
    assert limits["memory_bytes"] == limits["requested_memory_bytes"] == requested


def _resource_sample(size=10):
    return {
        "accounted_bytes": size,
        "rss_bytes": size,
        "affinity_matches": True,
        "observation_error": None,
    }


@pytest.mark.parametrize(
    ("actual", "position", "field"),
    [
        ([[1, 4.0], [3, 6.0]], 2, "id"),
        ([[1, 4.0], [9, 99.0], [2, 5.0], [3, 6.0]], 2, "id"),
        ([[1, 4.0], [2, 5.0]], 3, "rows"),
        ([[1, 4.0], [2, 5.0], [3, 6.0], [4, 7.0]], 4, "rows"),
    ],
)
def test_first_position_of_missing_or_extra_output(tmp_path, actual, position, field):
    requests, reference, output = (tmp_path / name for name in ("requests", "reference", "output"))
    write_rows(requests, [1, 2, 3])
    write_rows(reference, [[1, 4.0], [2, 5.0], [3, 6.0]])
    write_rows(output, actual)
    manifest = {
        "requests": {"rows": 3},
        "contract": {"columns": ["id", "amount"], "id_columns": 1, "tolerance": 1e-6},
    }
    frozen = (
        tmp_path,
        manifest,
        requests,
        [{"path": reference.name, "sha256": file_sha(reference)}],
        {"requests": file_sha(requests), "reference": file_sha(reference)},
    )
    with pytest.raises(Difference) as error:
        measure.verify_output(output, frozen, "arm", {})
    assert (error.value.detail["position"], error.value.detail["field"]) == (position, field)


@pytest.fixture
def development_runs(tmp_path, monkeypatch):
    requests = tmp_path / "requests"
    write_rows(requests, [1])
    manifest = {
        "requests": {"rows": 1},
        "contract": {"columns": ["id", "amount"], "id_columns": 1, "tolerance": 1e-6},
    }
    frozen = (
        tmp_path,
        manifest,
        requests,
        [],
        {
            "id": pairs.fingerprint("input"),
            "requests": file_sha(requests),
            "reference": pairs.fingerprint("reference"),
        },
    )
    legacy = {
        "binary": pairs.fingerprint("binary"),
        "build": pairs.fingerprint("build"),
        "plan": pairs.fingerprint("plan"),
        "mode": "legacy",
        "variant": "full",
        "options": {},
        "combined": False,
    }
    machine = {"host": "host A", "system": "system A", "filesystem": "filesystem A"}
    limits = {"cpu_ids": [6], "memory_bytes": 100, "temp_bytes": 100}
    recipe = tmp_path / "recipe.json"
    write_rows(recipe, ({"arms": {"legacy12": legacy}, "cpu_ids": [6], "timeout": 10},))
    monkeypatch.setattr(measure, "psutil", object())
    monkeypatch.setattr(measure, "_affinity", lambda: ([6], lambda _: None))
    monkeypatch.setattr(measure, "environment", lambda _: machine)
    monkeypatch.setattr(measure, "_limits", lambda *_: ({}, limits))
    monkeypatch.setattr(measure, "_probe", dict)
    monkeypatch.setattr(measure, "frozen_input", lambda *_: frozen)
    monkeypatch.setattr(measure, "_artifacts", lambda arm, *_: (None, None, None, {}, None, arm))
    count = iter(range(1, 7))

    def run_session(name, *args, **kwargs):
        number = next(count)
        shard_details = {
            "rows": 1,
            "bytes": 16,
            "shards": [{"rows": 1, "sha256": pairs.fingerprint("result")}],
        }
        return {
            "name": name,
            "session_id": f"session-{number}",
            "status": "reconciled",
            "wall_ns": 100,
            "processes_spawned": 12,
            "native": [],
            "checks": [
                {
                    **shard_details,
                    "digest": pairs.fingerprint(shard_details),
                    "canonical_sha256": pairs.fingerprint("ordered result"),
                    "checked": 1,
                    "method": "independent_full" if number == 1 else "verified_shard_digest",
                    "identifiers_checked": 1,
                    "maximum_absolute_error": 0.0,
                }
            ],
            "execution": {"mode": "legacy", "variant": "full"},
            "resources": _resource_sample(),
            "session_process_tree": _resource_sample(15),
        }

    monkeypatch.setattr(measure, "run_session", run_session)
    matrix = tmp_path / "matrix"
    measure.run(recipe, matrix)
    return tmp_path, matrix


@pytest.mark.parametrize(
    "changed", ["arm", "environment", "limit", "requests", "contract", "run", "unbound"]
)
def test_development_rejects_transplanted_rounds(development_runs, changed):
    root, original = development_runs
    assert study.screen(original)["fastest_eligible_cpu"] == "legacy12"
    other = root / "other"
    other.mkdir()
    config = measure.load(original / "configuration.json")
    rounds = list(read_rows(original / "rounds.jsonl"))
    if changed == "arm":
        config["arms"]["legacy12"]["binary"] = pairs.fingerprint("another binary")
        config["arms"]["legacy12"]["build"] = pairs.fingerprint("another build")
    elif changed == "environment":
        config["environment"]["filesystem"] = "another filesystem"
    elif changed == "limit":
        config["limits"]["memory_bytes"] = 200
    elif changed == "requests":
        config["input"]["requests"] = pairs.fingerprint("another input")
    elif changed == "contract":
        config["contract"] = pairs.fingerprint("another contract")
    elif changed == "run":
        config["matrix_id"] = "another matrix"
    else:
        for row in rounds:
            row.pop("context", None)
            row.pop("binding", None)
    write_rows(other / "configuration.json", (config,))
    write_rows(other / "rounds.jsonl", rounds)
    report = study.screen(other)
    assert report["fastest_eligible_cpu"] is None
    arm = report["arms"]["legacy12"]
    assert not arm["eligible"] and arm["exclusion"] == "frozen_identity_mismatch"
    assert arm["summary"]["later_median_ns"] is None


def _live_spec(registration):
    spec = deepcopy(registration["spec"])
    spec["synthetic"] = False
    spec["environment"].update(system="Windows", filesystem="NTFS")
    spec["limits"]["memory_accounting"] = "sampled_process_tree_private_commit"
    spec["profiles"]["development"]["selector_window"] = [1, 10]
    spec["profiles"]["confirmation"]["selector_window"] = [11, 20]
    spec["profiles"]["scoring"] = None
    spec["budget_plan"] = {
        "cpu_session_seconds": 0.1,
        "candidate_session_seconds": 0.08,
        "pair_reset_and_check_seconds": 0.01,
        "build_and_stage_seconds": 1.0,
    }
    spec["runtime_scope"] = {
        side: {
            "workers": [1, 4],
            "block_rows": [16, 16],
            "in_flight": [1, 2],
            "cache_growth_bytes": [0, 1000],
        }
        for side in pairs.ARMS
    }
    spec["arms"]["candidate"].update(
        {key: spec["arms"]["cpu"][key] for key in ("binary", "build", "plan")}
    )
    spec["arms"]["candidate"]["options"] = {"layout": "combined", "pipeline": True}
    spec["selection"]["candidate"] = pairs.fingerprint(spec["arms"]["candidate"])
    return spec


def test_live_confirmation_registration_rejects_plain_cuda(comparison):
    spec = _live_spec(comparison[0])
    control = spec["arms"]["candidate"]
    control.update(variant="full", combined=False, options={})
    spec["selection"]["candidate"] = pairs.fingerprint(control)
    with pytest.raises(ValueError, match="combined"):
        pairs.freeze(spec)


def _live_attempts(comparison, spec, topology):
    registration = pairs.freeze(spec)
    rows = deepcopy(comparison[1])
    for attempt in rows:
        attempt["registration_id"] = registration["registration_id"]
        for row in attempt["sessions"]:
            side = row["arm"]
            binding = pairs.fingerprint(spec["arms"][side])
            context = pairs.fingerprint(
                {
                    "profile": spec["profiles"]["confirmation"],
                    "environment": spec["environment"],
                    "limits": spec["limits"],
                    "contract": spec["contract"],
                }
            )
            row["binding"], row["context"] = binding, context
            row["output_proof"] = pairs.output_proof(
                row["output_proof"]["checks"], binding, context
            )
            arm = spec["arms"][side]
            row["native"] = [_native_stats(arm["mode"], arm["variant"], 2, topology)]
            row["execution"]["device_verified"] = arm["mode"] == "require-device"
            row["resources"] = _resource_sample()
            row["session_process_tree"] = _resource_sample(15)
            if spec["limits"]["memory_accounting"] != "sampled_process_tree_rss":
                row["observation"]["before"]["process_memory"] = _launch_budget(8 * 1024**3)
    return registration, rows


@pytest.mark.parametrize(
    "change", ["sampler_error", "child_over_budget", "missing_executed_memory", "session_peak_only"]
)
def test_confirmation_replays_measured_resource_evidence(comparison, change):
    spec = _live_spec(comparison[0])
    topology = {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100}
    registration, rows = _live_attempts(comparison, spec, topology)
    assert pairs.replay(registration, rows)["valid_pairs"] == 30
    arm = next(row for row in rows[2]["sessions"] if row["arm"] == "candidate")
    if change == "sampler_error":
        arm["session_process_tree"]["observation_error"] = "could not sample a descendant"
    elif change == "child_over_budget":
        arm["resources"]["accounted_bytes"] = spec["limits"]["memory_bytes"] + 1
    elif change == "missing_executed_memory":
        del arm["resources"]["accounted_bytes"]
    else:
        arm["session_process_tree"]["accounted_bytes"] = spec["limits"]["memory_bytes"] + 1
    result = pairs.replay(registration, rows)
    if change == "session_peak_only":
        assert result["valid_pairs"] == 30
    else:
        assert result["valid_pairs"] == 29 and result["recommendation"] is None
        assert result["failures"][0]["reasons"] == ["candidate:resource_budget"]


@pytest.mark.parametrize(
    "change", ["repeat_method", "shard_digest", "missing_peak", "whole_session_peak"]
)
def test_screen_replays_ordered_checks_and_correct_memory_scope(development_runs, change):
    _, directory = development_runs
    rounds = directory / "rounds.jsonl"
    rows = list(read_rows(rounds))
    assert study.screen(directory)["fastest_eligible_cpu"] == "legacy12"
    row = rows[2]
    if change == "repeat_method":
        row["checks"][0]["method"] = "independent_full"
    elif change == "shard_digest":
        row["checks"][0]["shards"][0]["sha256"] = pairs.fingerprint("different bytes")
    elif change == "missing_peak":
        del row["session_process_tree"]["accounted_bytes"]
    else:
        row["session_process_tree"]["accounted_bytes"] = 101
    rounds.write_bytes(b"".join(map(measure.json_line, rows)))
    result = study.screen(directory)["arms"]["legacy12"]
    if change == "whole_session_peak":
        assert result["eligible"]
    else:
        expected = (
            "resource_evidence_missing_or_over_budget"
            if change == "missing_peak"
            else "ordered_result_not_proved"
        )
        assert result["exclusion"] == expected
        assert not result["summary"]["qualified_for_ranking"]


@pytest.mark.parametrize(
    "change", ["scope", "reading", "missing", "no_start_headroom", "compact", "scoped"]
)
def test_screen_checks_development_cgroup_observations(development_runs, change):
    _, directory = development_runs
    configuration = directory / "configuration.json"
    config = measure.load(configuration)
    levels = [{"path": "/scope", "cpu_max": "1200000 100000", "memory_max": "200"}]
    config["environment"].update(
        system="Linux-WSL2", cgroup_levels=levels, cgroup_observation_error=None
    )
    config["limits"].update(memory_accounting="sampled_process_tree_rss", cgroup_memory_max=200)
    if change != "compact":
        config["cgroup_observation"] = "scoped"
    configuration.write_bytes(measure.json_line(config))
    source = directory / "rounds.jsonl"
    rows = list(read_rows(source))
    for row in rows:
        row["context"] = pairs.fingerprint(config)
        for mark in ("before", "after"):
            probe = row["observation"][mark]
            probe.update(
                cgroup_observation_error=None, cgroup_used_bytes=10, cgroup_member_used_bytes=10
            )
            if change != "compact":
                probe.update(cgroup_levels=deepcopy(levels), cgroup_memory_usage={"/scope": 10})
    observed = rows[2]["observation"]["before"]
    if change == "scope":
        observed["cgroup_levels"][0]["memory_max"] = "300"
    elif change == "reading":
        observed["cgroup_observation_error"] = "memory.current unavailable"
    elif change == "missing":
        del observed["cgroup_memory_usage"]
    elif change == "no_start_headroom":
        observed.update(
            cgroup_used_bytes=120, cgroup_member_used_bytes=120, cgroup_memory_usage={"/scope": 120}
        )
    source.write_bytes(b"".join(map(measure.json_line, rows)))
    arm = study.screen(directory)["arms"]["legacy12"]
    assert (
        arm["exclusion"]
        == {
            "scope": "cgroup_scope_mismatch",
            "reading": "cgroup_observation_missing",
            "missing": "cgroup_observation_missing",
            "no_start_headroom": "cgroup_headroom_below_floor",
            "compact": None,
            "scoped": None,
        }[change]
    )


def _launch_budget(
    available, *, accounting="process_private_commit", commit_limit=None, unknown=()
):
    return measure.memory_budget(
        {
            "version": "selector.resource_budget.v1",
            "unit": "bytes",
            "accounting": accounting,
            "available_bytes": available,
            "accounted_bytes": 0,
            "granularity_bytes": 0,
            "background_drop_bytes": 0,
            "limits": {} if commit_limit is None else {"process_commit": (0, commit_limit)},
            "unknown": unknown,
        }
    )


@pytest.mark.parametrize(
    ("change", "reason"),
    [
        ("less_ram", "process_memory_below_frozen_allowance"),
        ("commit_ceiling", "process_memory_below_frozen_allowance"),
        ("missing", "process_memory_observation_missing"),
        ("unavailable", "process_memory_budget_unavailable"),
        ("wrong_accounting", "process_memory_scope_mismatch"),
        ("adjusted_headroom", "process_memory_observation_invalid"),
    ],
)
def test_windows_confirmation_checks_launch_headroom(comparison, change, reason):
    gib = 1024**3
    spec = _live_spec(comparison[0])
    spec["limits"]["memory_bytes"] = 4 * gib
    spec["disturbances"]["min_available_bytes"] = gib
    topology = {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100}
    registration, rows = _live_attempts(comparison, spec, topology)
    for attempt in rows:
        for row in attempt["sessions"]:
            for mark in ("before", "after"):
                row["observation"][mark]["available_bytes"] = 8 * gib
    assert pairs.replay(registration, rows)["valid_pairs"] == 30
    candidate = next(row for row in rows[2]["sessions"] if row["arm"] == "candidate")
    start = candidate["observation"]["before"]
    if change == "less_ram":
        start.update(available_bytes=2 * gib, process_memory=_launch_budget(2 * gib))
    elif change == "commit_ceiling":
        start["process_memory"] = _launch_budget(8 * gib, commit_limit=2 * gib)
    elif change == "missing":
        del start["process_memory"]
    elif change == "unavailable":
        start["process_memory"] = _launch_budget(8 * gib, unknown=("windows_job_memory_limit",))
    elif change == "wrong_accounting":
        start["process_memory"] = _launch_budget(8 * gib, accounting="process_address_space")
    else:
        start["process_memory"]["additional_bytes"] += gib
    result = pairs.replay(registration, rows)
    assert result["valid_pairs"] == 29 and result["recommendation"] is None
    assert result["failures"][0]["reasons"] == [f"candidate:{reason}"]
    assert all(pair["attempt"] != 3 for pair in result["excluded"])


def test_post_run_host_memory_drop_needs_independent_evidence(comparison):
    registration, rows = comparison
    attempt = rows[0]
    candidate = next(row for row in attempt["sessions"] if row["arm"] == "candidate")
    before, after = (candidate["observation"][mark] for mark in ("before", "after"))
    before.update(background_cpu_pct=5, available_bytes=1000)
    after.update(background_cpu_pct=5, available_bytes=80)
    candidate["execution"]["adjustments"] = [{"cause": "implementation"}]
    unknown = pairs.replay(registration, rows[:30])
    assert unknown["recommendation"] is None and unknown["valid_pairs"] == 28
    assert unknown["failures"][0]["reasons"] == ["candidate:host_memory_cause_unverified"]
    assert [item["attempt"] for item in unknown["excluded"]] == [2]
    assert unknown["pending"] == [(2, 2)]
    assert unknown["charged_ns"] == sum(
        row["wall_ns"] for run in rows[:30] for row in run["sessions"]
    )
    with pytest.raises(ValueError, match="replacement slot"):
        pairs.replay(registration, rows)

    after["background_cpu_pct"] = 80
    independent_cpu = pairs.replay(registration, rows)
    assert independent_cpu["valid_pairs"] == 30 and not independent_cpu["failures"]
    assert independent_cpu["excluded"][0]["attempt"] == 1
    assert independent_cpu["charged_ns"] == unknown["charged_ns"] + 360

    before["available_bytes"] = 80
    after["background_cpu_pct"] = 5
    preexisting_pressure = pairs.replay(registration, rows)
    assert preexisting_pressure["valid_pairs"] == 30 and not preexisting_pressure["failures"]
    assert preexisting_pressure["excluded"][0]["attempt"] == 1
    assert preexisting_pressure["charged_ns"] == unknown["charged_ns"] + 360


def test_live_confirmation_rechecks_each_sessions_combined_work(comparison):
    spec = _live_spec(comparison[0])
    topology = {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100}
    registration, rows = _live_attempts(comparison, spec, topology)
    assert pairs.replay(registration, rows)["recommendation"] == "rust_cuda"
    candidate = next(row for row in rows[2]["sessions"] if row["arm"] == "candidate")
    candidate["native"][0]["omitted_segment_periods"] = 0
    report = pairs.replay(registration, rows)
    assert report["hardware_recommendation"] is None
    assert report["failures"][0]["reasons"] == ["candidate:combined_contribution"]


@pytest.mark.parametrize(
    ("available", "exhaust", "failure"),
    [
        (12000, False, None),
        (8000, False, None),
        (12000, True, None),
        (12000, False, "disk_space"),
        (12000, False, "ordered_requests"),
        (12000, False, "frozen_artifacts"),
        (12000, False, "launch_memory"),
    ],
)
def test_live_execute_preflight_records_started_arms(
    comparison, tmp_path, monkeypatch, available, exhaust, failure
):
    spec = _live_spec(comparison[0])
    requests = tmp_path / "holdout-requests"
    write_rows(requests, [11, 20])
    identity = {
        "id": pairs.fingerprint("holdout"),
        "requests": file_sha(requests),
        "reference": pairs.fingerprint("holdout reference"),
    }
    contract = {"id_columns": 1, "columns": ["id", "value"], "tolerance": 1e-6}
    manifest = {"requests": {"rows": 2}, "contract": contract}
    spec["profiles"]["confirmation"] = study.profile(
        identity, {"rows": 2, "contract": contract}, requests
    )
    spec["contract"] = pairs.fingerprint(contract)
    recipe = {"arms": spec["arms"], "cpu_ids": [0], "temp_bytes": 100, "timeout": 60}
    host = spec["environment"]
    budget = {
        "version": "selector.resource_budget.v1",
        "unit": "bytes",
        "accounting": "process_private_commit"
        if sys.platform == "win32"
        else "process_address_space",
        "available_bytes": 10000,
        "accounted_bytes": 0,
        "granularity_bytes": 0,
        "background_drop_bytes": 0,
        "limits": {},
        "unknown": [],
    }

    def memory_snapshot():
        return (
            {**budget, "available_bytes": 2000} if failure == "launch_memory" and actual else budget
        )

    actual = []
    monkeypatch.setattr(measure, "memory_snapshot", memory_snapshot)
    spec["limits"] = measure._limits(recipe, host)[1]
    config = {
        "schema": study.SCREEN_SCHEMA,
        "profile": spec["profiles"]["development"],
        "environment": host,
        "limits": spec["limits"],
        "contract": spec["contract"],
        "fastest_eligible_cpu": "cpu",
        "arms": {
            "cpu": {"identity": spec["arms"]["cpu"], "runtime_scope": spec["runtime_scope"]["cpu"]},
            "candidate": {
                "identity": spec["arms"]["candidate"],
                "ready_for_confirmation": True,
                "comparisons": {"cpu": {}},
                "runtime_scope": spec["runtime_scope"]["candidate"],
            },
        },
    }
    screen, registration, recipe_path = (
        tmp_path / name for name in ("screen", "registration", "recipe")
    )
    write_rows(screen, (config,))
    spec["selection"]["screen"] = file_sha(screen)
    write_rows(registration, (pairs.freeze(spec),))
    write_rows(recipe_path, (recipe,))
    monkeypatch.setattr(measure, "psutil", object())
    monkeypatch.setattr(measure, "_affinity", lambda: ([0], lambda _: None))
    monkeypatch.setattr(measure, "environment", lambda _: host)
    monkeypatch.setattr(
        measure,
        "_probe",
        lambda *args: {
            "background_cpu_pct": 5,
            "background_cpu_ids": [0],
            "available_bytes": 1000,
        },
    )
    monkeypatch.setattr(
        measure, "frozen_input", lambda *_: (tmp_path, manifest, requests, [], identity)
    )

    def launch_check(checkpoint):
        if failure == "frozen_artifacts" and actual:
            raise Difference(0, "frozen artifact binary", "registered bytes", "replaced bytes")
        return None, lambda: None

    monkeypatch.setattr(
        measure, "_artifacts", lambda arm, *_: (None, None, None, {}, launch_check, arm)
    )
    if failure:
        from types import SimpleNamespace

        disk = iter([100000, 0 if failure == "disk_space" else 100000])
        monkeypatch.setattr(study, "disk_usage", lambda _: SimpleNamespace(free=next(disk, 0)))
        if failure == "ordered_requests":
            hashes = iter([identity["requests"], pairs.fingerprint("changed request")])
            monkeypatch.setattr(measure, "measured_file_sha", lambda *_: next(hashes))
    else:
        monkeypatch.setattr(
            study, "replay", lambda _, attempts: {"pending": [] if attempts else [(1, None)]}
        )
    now = [0]
    monkeypatch.setattr(study, "perf_counter_ns", lambda: now[0])

    def run_session(
        name,
        artifacts,
        frozen,
        directory,
        limits,
        verified,
        timeout,
        *,
        batches,
        deadline_ns=None,
        launch=None,
    ):
        actual.append((name, limits.copy(), timeout, deadline_ns))
        directory.mkdir()
        elapsed = 11_000_000_000 if exhaust else 10
        began = now[0]
        now[0] += elapsed
        if failure:
            sample = next(row for row in comparison[1][0]["sessions"] if row["arm"] == name)
            check = {**sample["output_proof"]["checks"][0], "checked": 2, "identifiers_checked": 2}
            arm = spec["arms"][name]
            return {
                "status": "reconciled",
                "session_id": name,
                "start_ns": began,
                "end_ns": now[0],
                "checks": [check],
                "wall_ns": elapsed,
                "resources": _resource_sample(),
                "session_process_tree": _resource_sample(15),
                "execution": {**sample["execution"], "device_verified": name == "candidate"},
                "native": [
                    _native_stats(
                        arm["mode"],
                        arm["variant"],
                        2,
                        {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100},
                    )
                ],
            }
        return {"status": "reconciled", "checks": [], "wall_ns": elapsed}

    monkeypatch.setattr(measure, "run_session", run_session)
    budget["available_bytes"] = available
    output = tmp_path / "out"
    if available < spec["limits"]["memory_bytes"]:
        with pytest.raises(ValueError, match="below the frozen"):
            study.execute(recipe_path, registration, screen, output)
        assert not actual
    else:
        report = study.execute(recipe_path, registration, screen, output)
        if failure:
            assert len(actual) == 1
            [attempt] = list(read_rows(output / "pairs.jsonl"))
            assert attempt["interruption"] == "arm_preflight_failed"
            assert attempt["preflight_failure"]["stage"] == (
                "environment_observation" if failure == "launch_memory" else failure
            )
            assert report["valid_pairs"] == 0 and report["charged_ns"] == 10
            assert report["failures"][0]["reasons"] == ["arm_preflight_failed"]
            assert report["failures"][0]["executed_arms"] == [actual[0][0]]
            if failure == "launch_memory":
                stopped = attempt["preflight_failure"]
                assert stopped["reason"] == "process_memory_below_frozen_allowance"
                assert stopped["observation"]["process_memory"]["additional_bytes"] == 2000
                (finished,) = attempt["sessions"]
                assert (
                    finished["observation"]["before"]["process_memory"]["additional_bytes"] == 12000
                )
                assert finished["wall_ns"] == 10
        elif exhaust:
            assert len(actual) == 1
            assert actual[0][2:] == (10, 10_000_000_000)
            [attempt] = list(read_rows(output / "pairs.jsonl"))
            assert attempt["interruption"] == "machine_budget_exhausted"
            assert attempt["sessions"][0]["wall_ns"] == 11_000_000_000
        else:
            assert len(actual) == 2 and {entry[0] for entry in actual} == {"cpu", "candidate"}
        assert all(
            limits == spec["limits"] and limits["requested_memory_bytes"] is None
            for _, limits, _, _ in actual
        )
    observation = measure.load(output / "memory-preflight.json")
    assert observation["additional_bytes"] == available
    assert observation["frozen_limits"] == spec["limits"]


def test_development_screen_rejects_old_schema(development_runs):
    root, original = development_runs
    other = root / "v1"
    other.mkdir()
    config = measure.load(original / "configuration.json")
    config["schema"] = "issue179.measurement.v1"
    write_rows(other / "configuration.json", (config,))
    with pytest.raises(ValueError, match="version 2 per-round bindings"):
        study.screen(other)


def test_single_control_replay_has_no_hardware_recommendation(comparison):
    topology = {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100}
    registration, rows = _live_attempts(comparison, _live_spec(comparison[0]), topology)
    result = pairs.replay(registration, rows)
    assert result["valid_pairs"] == 30
    assert result["recommendation"] == "rust_cuda"
    assert result["hardware_recommendation"] is None


@pytest.mark.parametrize(
    ("field", "value", "reason"),
    [
        ("cache_hits", 0, "cpu:reuse_not_observed"),
        ("omitted_segment_periods", 0, "cpu:truncation_not_observed"),
        ("cache_hits", None, "cpu:reuse_evidence_missing"),
    ],
)
def test_live_cpu_optimizations_need_per_batch_evidence(comparison, field, value, reason):
    spec = _live_spec(comparison[0])
    spec["arms"]["cpu"]["variant"] = "reuse-segmented"
    topology = {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100}
    registration, rows = _live_attempts(comparison, spec, topology)
    for attempt in rows:
        cpu = next(row for row in attempt["sessions"] if row["arm"] == "cpu")
        cpu["execution"]["variant"] = "reuse-segmented"
        cpu["native"][0].update(cache_hits=2, omitted_segment_periods=1)
    assert pairs.replay(registration, rows)["valid_pairs"] == 30
    cpu = next(row for row in rows[2]["sessions"] if row["arm"] == "cpu")
    cpu["native"][0][field] = value
    result = pairs.replay(registration, rows)
    assert result["valid_pairs"] == 29
    assert result["failures"][0]["reasons"] == [reason]


def test_linux_environment_uses_member_and_ancestor_limits(tmp_path, monkeypatch):
    from pathlib import Path
    from types import SimpleNamespace

    mount = tmp_path / "cgroup mount"
    member = mount / "jobs" / "slot"
    member.mkdir(parents=True)
    proc = tmp_path / "proc"
    (proc / "self").mkdir(parents=True)
    (proc / "self/cgroup").write_text("0::/slice/jobs/slot\n")
    escaped = str(mount).replace(" ", r"\040")
    (proc / "self/mountinfo").write_text(f"31 23 0:28 /slice {escaped} rw - cgroup2 cgroup rw\n")
    for group, quota, memory, usage in [
        (mount, "max 100000", "max", 400),
        (member.parent, "100000 50000", str(8 * 1024**3), 250),
        (member, "300000 100000", str(12 * 1024**3), 150),
    ]:
        (group / "cgroup.procs").touch()
        (group / "cpu.max").write_text(quota)
        (group / "memory.max").write_text(memory)
        (group / "memory.current").write_text(str(usage))
    (member.parent / "memory.peak").write_text("500")

    def system_path(value):
        value = str(value)
        if value == "/proc":
            return proc
        prefix = "/sys/fs/cgroup/"
        return mount / value.removeprefix(prefix) if value.startswith(prefix) else Path(value)

    monkeypatch.setattr(measure, "Path", system_path)
    monkeypatch.setattr(measure.sys, "platform", "linux")
    monkeypatch.setattr(measure.platform, "platform", lambda: "linux-spoof")
    monkeypatch.setattr(measure, "_capture", lambda _: None)
    monkeypatch.setattr(
        measure,
        "psutil",
        SimpleNamespace(
            disk_partitions=lambda **_: [
                SimpleNamespace(mountpoint=str(tmp_path), fstype="ext4", opts="rw")
            ],
            cpu_freq=lambda: None,
            cpu_percent=lambda **_: 5,
            virtual_memory=lambda: SimpleNamespace(available=1000),
        ),
    )
    out = tmp_path / "output"
    out.mkdir()
    environment = measure.environment(out)
    assert environment["cpu_quota"] == "100000 50000"
    assert environment["cgroup_memory_max"] == str(8 * 1024**3)
    assert environment["cgroup_peak_supported"] is True
    observation = measure._probe()
    assert observation["cgroup_used_bytes"] == 250
    assert observation["cgroup_member_used_bytes"] == 150
    development = measure._probe(cgroup_details=True)
    assert development["background_cpu_pct"] == observation["background_cpu_pct"] == 5
    monkeypatch.setattr(measure, "_cpu_sample_ids", lambda: [0, 1])
    monkeypatch.setattr(measure.psutil, "cpu_percent", lambda **_: [0.0, 5.0])
    confirm = measure._probe([0, 1])
    assert confirm["cgroup_levels"] == environment["cgroup_levels"]
    assert confirm["cgroup_memory_usage"] == {str(member): 150, str(member.parent): 250}
    assert development["cgroup_levels"] == confirm["cgroup_levels"]
    assert development["cgroup_memory_usage"] == confirm["cgroup_memory_usage"]
    assert "cgroup_memory_usage" not in observation
    monkeypatch.setattr(
        measure,
        "memory_snapshot",
        lambda: {
            "version": "selector.resource_budget.v1",
            "unit": "bytes",
            "accounting": "process_address_space",
            "available_bytes": 16 * 1024**3,
            "accounted_bytes": 0,
            "granularity_bytes": 0,
            "background_drop_bytes": 0,
            "limits": {"container_memory_1": (250, 8 * 1024**3)},
            "unknown": [],
        },
    )
    _, limits = measure._limits(
        {"cpu_ids": [0, 1], "temp_bytes": 100, "memory_mode": "cgroup"}, environment
    )
    assert limits["cgroup_memory_max"] == 8 * 1024**3
    assert limits["memory_bytes"] == 8 * 1024**3 - 250


def test_qualify_needs_all_controls_and_counts_equivalent_labels_once(comparison, tmp_path):
    topology = {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100}
    base = _live_spec(comparison[0])
    parallel = base["arms"]["cpu"]
    parallel["options"] = {"workers": 4}
    legacy = {
        **parallel,
        "mode": "legacy",
        "options": {},
        "binary": pairs.fingerprint("legacy exe"),
    }
    combined = base["arms"]["candidate"]
    controls = {
        "legacy12": pairs.fingerprint(legacy),
        "same_host": pairs.fingerprint(parallel),
        "fastest_cpu": pairs.fingerprint(parallel),
    }
    screen = tmp_path / "screen"
    write_rows(
        screen,
        (
            {
                "schema": study.SCREEN_SCHEMA,
                "environment": base["environment"],
                "limits": base["limits"],
                "contract": base["contract"],
                "profile": base["profiles"]["development"],
                "fastest_eligible_cpu": "parallel",
                "arms": {
                    "legacy12": {"identity": legacy, "runtime_scope": {"processes": [12, 12]}},
                    "parallel": {
                        "identity": parallel,
                        "runtime_scope": base["runtime_scope"]["cpu"],
                    },
                    "combined": {
                        "identity": combined,
                        "runtime_scope": base["runtime_scope"]["candidate"],
                        "comparisons": {"legacy12": {}, "parallel": {}},
                        "required_controls": controls,
                        "ready_for_confirmation": True,
                    },
                },
            },
        ),
    )
    base["selection"]["screen"] = file_sha(screen)
    base["selection"]["fastest_cpu"] = pairs.fingerprint(parallel)
    native_log = _live_attempts(comparison, base, topology)

    missing = study.qualify(screen, "combined", {"parallel": native_log})
    assert missing["hardware_recommendation"] is None
    assert missing["controls"]["legacy12"]["status"] == "missing"

    legacy_spec = deepcopy(base)
    legacy_spec["arms"]["cpu"] = legacy
    legacy_spec["runtime_scope"]["cpu"] = {"processes": [12, 12]}
    legacy_registration, legacy_rounds = _live_attempts(comparison, legacy_spec, topology)
    for attempt in legacy_rounds:
        for row in attempt["sessions"]:
            row["session_id"] = "legacy-" + row["session_id"]
            row["start_ns"] += 1_000_000
            row["end_ns"] += 1_000_000
            if row["arm"] == "cpu":
                row["execution"].update(mode="legacy", adjustments="not_applicable")
                row["native"] = []
                row["processes_spawned"] = 12
    evidence = {
        "parallel": native_log,
        "fastest": native_log,
        "legacy": (legacy_registration, legacy_rounds),
    }
    result = study.qualify(screen, "combined", evidence)
    assert result["hardware_recommendation"] == "rust_cuda"
    assert result["valid_pairs"] == 60 and len(result["comparisons"]) == 2
    assert result["comparisons"][0]["aliases"] == ["parallel", "fastest"]

    different_envelope = deepcopy(base)
    different_envelope["runtime_scope"]["cpu"]["workers"] = [2, 4]
    alternate_registration, alternate_rows = _live_attempts(
        comparison, different_envelope, topology
    )
    for attempt in alternate_rows:
        for row in attempt["sessions"]:
            row["session_id"] = "alternate-" + row["session_id"]
            row["start_ns"] += 2_000_000
            row["end_ns"] += 2_000_000
    with pytest.raises(
        ValueError, match="one independent confirmation log per distinct required control"
    ):
        study.qualify(
            screen,
            "combined",
            {"parallel": native_log, "fastest": (alternate_registration, alternate_rows)},
        )

    wrong_scope = deepcopy(legacy_spec)
    wrong_scope["profiles"]["confirmation"]["requests"] = pairs.fingerprint("another holdout")
    other = _live_attempts(comparison, wrong_scope, topology)
    with pytest.raises(ValueError, match="different candidate applicability scopes"):
        study.qualify(screen, "combined", {"parallel": native_log, "legacy": other})
    evidence["legacy"] = (legacy_registration, legacy_rounds[:-1])
    assert study.qualify(screen, "combined", evidence)["hardware_recommendation"] is None


def test_replay_charges_the_last_partial_attempt_without_replacement(comparison):
    registration, rows = comparison
    partial = rows[0]
    partial["sessions"] = partial["sessions"][:1]
    partial["interruption"] = "machine_budget_exhausted"
    partial["overhead_ns"] = 10_000_000_000
    report = pairs.replay(registration, [partial])
    assert report["reason"] == "invalid_evidence" and report["valid_pairs"] == 0
    assert report["charged_ns"] == partial["overhead_ns"] + partial["sessions"][0]["wall_ns"]
    assert report["failures"][0]["executed_arms"] == [partial["sessions"][0]["arm"]]
    assert "machine_budget_exhausted" in report["failures"][0]["reasons"]
    with pytest.raises(ValueError, match="unregistered attempts"):
        pairs.replay(registration, [partial, rows[1]])


def test_output_readback_checks_the_shared_deadline(tmp_path):
    requests, reference, output = (tmp_path / name for name in ("requests", "reference", "output"))
    write_rows(requests, range(1, measure.SHARD + 3))
    rows = [[i, float(i)] for i in range(1, measure.SHARD + 3)]
    write_rows(reference, rows)
    write_rows(output, rows)
    frozen = (
        tmp_path,
        {
            "requests": {"rows": len(rows)},
            "contract": {"columns": ["id", "amount"], "id_columns": 1, "tolerance": 1e-6},
        },
        requests,
        [{"path": reference.name, "sha256": file_sha(reference)}],
        {"requests": file_sha(requests), "reference": file_sha(reference)},
    )
    cache = {}
    checkpoints = iter([None, None])

    def stop_during_independent_read():
        if next(checkpoints, False) is False:
            raise TimeoutError("machine_budget_exhausted")

    with pytest.raises(TimeoutError, match="machine_budget_exhausted"):
        measure.verify_output(output, frozen, "arm", cache, checkpoint=stop_during_independent_read)
    assert not cache
    assert measure.verify_output(output, frozen, "arm", cache)["checked"] == len(rows)


def _native_stats(mode, variant, rows, topology):
    device = mode == "require-device"
    launches = int(device)
    result = {
        "requested": mode,
        "actual": "hybrid" if device else "cpu",
        "variant": variant,
        "processes": 1,
        "failures": 0,
        "fallbacks": 0,
        "rows": rows,
        "written_rows": rows,
        "initial_config": topology,
        "adjustments": [],
        "device": "test CUDA" if device else None,
        "device_targets": ["amount"] if device else [],
        "device_rows": rows if device else 0,
        "writeback_rows": rows if device else 0,
        "writeback_cells": rows if device else 0,
        "kernel_count": launches,
        "synchronized_round_trips": launches,
        "shards": launches,
        "device_to_host_calls": launches,
        "host_to_device_calls": launches,
        "device_to_host_bytes": launches,
        "host_to_device_bytes": launches,
        "cache_hits": 2,
        "omitted_segment_periods": 1,
    }
    if variant == "reuse-segmented" and device:
        result.update(
            layout="combined", reordered_rows=rows, pipeline_requested=True, peak_in_flight=2
        )
    return result


@pytest.mark.parametrize("mixed", [False, True])
def test_screen_requires_one_native_build_for_same_host_arms(development_runs, mixed):
    root, original = development_runs
    config = measure.load(original / "configuration.json")
    source = list(read_rows(original / "rounds.jsonl"))
    identity = config["arms"]["legacy12"]
    rows = list(source)
    for name, mode, variant, workers in [
        ("single", "cpu", "full", 1),
        ("parallel", "cpu", "full", 4),
        ("reuse", "cpu", "reuse", 4),
        ("segmented", "cpu", "segmented", 4),
        ("both", "cpu", "reuse-segmented", 4),
        ("cuda-full", "require-device", "full", 2),
        ("combo", "require-device", "reuse-segmented", 2),
    ]:
        combined = name == "combo"
        options = {"workers": workers}
        if combined:
            options.update(layout="combined", pipeline=True)
        fields = (
            {field: pairs.fingerprint(field + "-other") for field in ("binary", "build", "plan")}
            if (mixed and mode == "require-device")
            else {}
        )
        arm = {
            **identity,
            **fields,
            "mode": mode,
            "variant": variant,
            "combined": combined,
            "options": options,
        }
        config["arms"][name] = arm
        for row in source:
            job = {
                **row,
                "name": name,
                "session_id": name + row["session_id"],
                "binding": pairs.fingerprint(arm),
                "wall_ns": 80 if combined else 100,
                "execution": {
                    "mode": mode,
                    "variant": variant,
                    "device_verified": mode == "require-device",
                    "combined_verified": combined,
                },
                "native": [_native_stats(mode, variant, 1, {"workers": workers})],
            }
            rows.append(job)
    config["arm_order"] = list(config["arms"])
    context = pairs.fingerprint(config)
    rows = [{**row, "context": context} for row in rows]
    target = root / "portfolio"
    target.mkdir()
    write_rows(target / "configuration.json", (config,))
    write_rows(target / "rounds.jsonl", rows)
    report = study.screen(target)
    assert report["arms"]["combo"]["ready_for_confirmation"] is not mixed
    assert report["cpu_matrix_complete"] is not mixed
    if mixed:
        assert report["native_host_status"] == "mixed_native_builds"


@pytest.mark.parametrize(
    ("arm", "change", "reason"),
    [
        (
            "candidate",
            {"actual": "cpu", "device_rows": 0, "kernel_count": 0, "fallbacks": 1},
            "candidate:device_contribution",
        ),
        ("candidate", {"device_rows": 0}, "candidate:device_contribution"),
        ("candidate", {"kernel_count": 0}, "candidate:device_contribution"),
        ("candidate", {"fallbacks": 1}, "candidate:device_contribution"),
        ("cpu", {"actual": "hybrid", "device_rows": 2}, "cpu:native_execution_mismatch"),
    ],
)
def test_replay_requires_actual_native_execution_receipts(comparison, arm, change, reason):
    spec = _live_spec(comparison[0])
    registration, rows = _live_attempts(
        comparison,
        spec,
        {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100},
    )
    assert pairs.replay(registration, rows)["valid_pairs"] == 30
    side = next(row for row in rows[2]["sessions"] if row["arm"] == arm)
    side["native"][0].update(change)
    result = pairs.replay(registration, rows)
    assert result["valid_pairs"] == 29 and result["recommendation"] is None
    assert result["failures"][0]["reasons"] == [reason]


def test_confirmation_background_cpu_is_scoped(comparison, monkeypatch):
    from types import SimpleNamespace

    cpu_ids = [6, 8, 10, 12]
    samples = [100.0 if cpu not in cpu_ids else 0.0 for cpu in range(16)]
    calls = []

    def cpu_percent(*, interval, percpu=False):
        calls.append(percpu)
        return samples if percpu else 75

    monkeypatch.setattr(
        measure,
        "psutil",
        SimpleNamespace(
            cpu_freq=lambda: None,
            cpu_percent=cpu_percent,
            virtual_memory=lambda: SimpleNamespace(available=1000),
        ),
    )
    monkeypatch.setattr(measure.sys, "platform", "win32")
    monkeypatch.setattr(measure, "_cpu_sample_ids", lambda: list(range(16)))
    descriptive = measure._probe()
    assert descriptive["background_cpu_pct"] == 75 and "background_cpu_ids" not in descriptive
    probe = measure._probe(cpu_ids)
    assert calls == [False, True]
    assert probe["background_cpu_ids"] == cpu_ids
    assert probe["background_cpu_pct"] == 0 and probe["whole_machine_cpu_pct"] == 75
    registration, rows = comparison
    spec = {
        **registration["spec"],
        "limits": {**registration["spec"]["limits"], "cpu_ids": cpu_ids},
    }
    observation = {"cache_state": "warm", "before": probe, "after": probe}
    assert pairs._observation({"observation": observation}, spec) is None
    assert pairs._observation({"observation": {**observation, "after": descriptive}}, spec) == (
        "cpu_observation_scope_mismatch"
    )
    samples[cpu_ids[0]] = samples[cpu_ids[1]] = 100.0
    busy = measure._probe(cpu_ids)
    assert busy["background_cpu_pct"] == 50
    assert pairs._observation({"observation": {**observation, "after": busy}}, spec) == (
        "external_disturbance"
    )


def test_registration_rejects_another_native_build_for_cpu_control(comparison):
    spec = _live_spec(comparison[0])
    spec["arms"]["cpu"]["build"] = pairs.fingerprint("another receipt")
    with pytest.raises(ValueError, match="same native binary, build and plan"):
        pairs.freeze(spec)


def test_linux_cpu_samples_follow_logical_ids_and_reject_changed_scope(monkeypatch):
    from types import SimpleNamespace

    stat_lines = "cpu 30 0\ncpu0 5 0\ncpu6 10 0\ncpu8 15 0\nintr 40\n"
    monkeypatch.setattr(measure.sys, "platform", "linux")
    monkeypatch.setattr(
        measure, "_linux_cgroup", lambda: ({"cgroup_observation_error": None}, None, None)
    )
    monkeypatch.setattr(measure, "Path", lambda _: SimpleNamespace(read_text=lambda: stat_lines))
    monkeypatch.setattr(
        measure,
        "psutil",
        SimpleNamespace(
            cpu_freq=lambda: None,
            cpu_percent=lambda **_: [100.0, 0.0, 40.0],
            virtual_memory=lambda: SimpleNamespace(available=1000),
        ),
    )
    observed = measure._probe([6, 8])
    assert observed["background_cpu_ids"] == [6, 8]
    assert observed["background_cpu_pct"] == 20
    unsupported = measure._probe([2])
    assert unsupported["background_cpu_ids"] is None and unsupported["background_cpu_pct"] is None


@pytest.mark.parametrize("changed", ["binary", "receipt", "source"])
def test_replaced_frozen_build_cannot_start_the_next_session(tmp_path, monkeypatch, changed):
    binary, source, receipt = (
        tmp_path / filename for filename in ("legacy.exe", "legacy.rs", "build.json")
    )
    binary.write_bytes(b"original executable bytes")
    source.write_bytes(b"frozen source")
    write_rows(receipt, ({"binary_sha256": file_sha(binary), "source_sha256": file_sha(source)},))
    arm = {
        "mode": "legacy",
        "variant": "full",
        "binary": str(binary),
        "source": str(source),
        "receipt": str(receipt),
    }
    requests, reference = (tmp_path / filename for filename in ("requests", "reference"))
    write_rows(requests, [1])
    write_rows(reference, [[1, 4.0]])
    manifest = {
        "requests": {"rows": 1},
        "contract": {"columns": ["id", "amount"], "id_columns": 1, "tolerance": 1e-6},
    }
    frozen = (
        tmp_path,
        manifest,
        requests,
        [{"path": reference.name, "sha256": file_sha(reference)}],
        {"requests": file_sha(requests), "reference": file_sha(reference)},
    )
    artifacts = measure._artifacts(arm, tmp_path, manifest)
    launches = []

    def legacy(executable, sources, root, limits, timeout, **kwargs):
        launches.append(executable.read_bytes())
        shard = root / "result"
        write_rows(shard, [[1, 4.0]])
        return (
            [shard],
            {
                "rss_bytes": 1,
                "accounted_bytes": 1,
                "affinity_matches": True,
                "observation_error": None,
            },
            None,
            [0] * 12,
        )

    monkeypatch.setattr(measure, "_legacy_compute", legacy)
    if measure.psutil is None:
        from types import SimpleNamespace

        monkeypatch.setattr(measure, "psutil", SimpleNamespace(Error=OSError))
    limits = {"temp_bytes": 1000, "memory_bytes": 1000}
    verified = {}
    first = measure._run_session(
        "legacy",
        artifacts,
        frozen,
        tmp_path / "first",
        limits,
        verified,
        10,
        batches=1,
        deadline_ns=None,
    )
    assert first["status"] == "reconciled"
    {"binary": binary, "receipt": receipt, "source": source}[changed].write_bytes(
        b"replacement bytes"
    )
    second = measure._run_session(
        "legacy",
        artifacts,
        frozen,
        tmp_path / "second",
        limits,
        verified,
        10,
        batches=1,
        deadline_ns=None,
    )
    assert second["status"] == "failed" and second["wall_ns"] > 0
    assert second["failure"]["field"] == f"frozen artifact {changed}"
    assert launches == [b"original executable bytes"]


def _cgroup_comparison(comparison):
    gib = 1024**3
    spec = _live_spec(comparison[0])
    levels = [
        {"path": "/job", "cpu_max": "1200000 100000", "memory_max": str(8 * gib)},
        {"path": "/parent", "cpu_max": "max 100000", "memory_max": str(12 * gib)},
    ]
    spec["environment"].update(system="Linux-WSL2", filesystem="9p", cgroup_levels=levels)
    spec["limits"].update(
        memory_accounting="sampled_process_tree_rss",
        memory_bytes=4 * gib,
        cgroup_memory_max=8 * gib,
    )
    spec["disturbances"]["min_available_bytes"] = 4 * gib
    registration, rows = _live_attempts(
        comparison,
        spec,
        {"workers": 2, "block_rows": 16, "in_flight": 2, "cache_growth_bytes": 100},
    )
    for attempt in rows:
        for row in attempt["sessions"]:
            for mark in ("before", "after"):
                observation = row["observation"][mark]
                row["observation"][mark] = {
                    **observation,
                    "available_bytes": 16 * gib,
                    "cgroup_observation_error": None,
                    "cgroup_used_bytes": 2 * gib,
                    "cgroup_member_used_bytes": 2 * gib,
                    "cgroup_levels": deepcopy(levels),
                    "cgroup_memory_usage": {"/job": 2 * gib, "/parent": 3 * gib},
                }
    return registration, rows


@pytest.mark.parametrize(
    ("change", "reason"),
    [
        ("unavailable", "cgroup_observation_missing"),
        ("capacity", "cgroup_scope_mismatch"),
        ("aggregate", "cgroup_headroom_below_floor"),
        ("ancestor", "cgroup_headroom_below_floor"),
    ],
)
def test_cgroup_confirmation_checks_real_scope_and_headroom(comparison, change, reason):
    registration, rows = _cgroup_comparison(comparison)
    assert pairs.replay(registration, rows)["valid_pairs"] == 30
    candidate = next(row for row in rows[2]["sessions"] if row["arm"] == "candidate")
    observed = candidate["observation"]["after"]
    if change == "unavailable":
        observed.update(
            cgroup_observation_error="memory.current unavailable", cgroup_used_bytes=None
        )
    elif change == "capacity":
        observed["cgroup_levels"][0]["memory_max"] = str(7 * 1024**3)
    elif change == "aggregate":
        observed["cgroup_used_bytes"] = observed["cgroup_member_used_bytes"] = 31 * 1024**3 // 4
        observed["cgroup_memory_usage"]["/job"] = observed["cgroup_used_bytes"]
    else:
        observed["cgroup_memory_usage"]["/parent"] = 11 * 1024**3
    result = pairs.replay(registration, rows)
    assert result["recommendation"] is None
    assert result["valid_pairs"] == 29
    assert result["failures"][0]["reasons"] == [f"candidate:{reason}"]
    assert all(pair["attempt"] != 3 for pair in result["excluded"])


def test_artifact_launch_rechecks_explicit_math_provider(tmp_path, monkeypatch):
    base = tmp_path / "bundle"
    base.mkdir()
    binary = tmp_path / "selector.exe"
    binary.write_bytes(b"selector")
    plan = {"source_sha256": "source", "variants": {"cpu": ["full"]}, "cpu_math": {}}
    write_rows(base / "plan.json", (plan,))
    write_rows(base / "binding.json", ({},))
    receipt = binary.with_suffix(".build.json")
    write_rows(
        receipt, ({"binary_sha256": file_sha(binary), "plan_sha256": file_sha(base / "plan.json")},)
    )
    provider = tmp_path / "lib-math"
    provider.write_bytes(b"provider")
    expected = file_sha(provider)

    def checked_environment(bundle, executable):
        assert (bundle, executable) == (base.resolve(), binary.resolve())
        if file_sha(provider) != expected:
            raise ValueError("stale CPU math binary, plan or library evidence")
        return {"SELECTOR_MATH_RECEIPT": file_sha(receipt)}

    monkeypatch.setattr(measure, "checked_plan", lambda _: plan)
    monkeypatch.setattr(measure, "math_environment", checked_environment)
    monkeypatch.setattr(measure, "check_contract", lambda *_: None)
    monkeypatch.setattr(measure, "_identifier_projection", lambda *_: None)
    arm = {"mode": "cpu", "variant": "full", "binary": str(binary), "bundle": str(base)}
    artifacts = measure._artifacts(arm, tmp_path, {"source": {"sha256": "source"}, "contract": {}})
    launch = artifacts[4]
    env, guard = launch(None)
    assert env["SELECTOR_MATH_RECEIPT"] == artifacts[-1]["build"]
    guard()
    provider.write_bytes(b"updated provider")
    with pytest.raises(ValueError, match="stale CPU math"):
        launch(None)


def test_cgroup_low_room_needs_independent_external_evidence_to_replace(comparison):
    registration, rows = _cgroup_comparison(comparison)
    candidate = next(row for row in rows[2]["sessions"] if row["arm"] == "candidate")
    observed = candidate["observation"]["after"]
    observed["cgroup_memory_usage"]["/parent"] = 11 * 1024**3
    # Global and group memory may both change due to this run. Only the scoped CPU observation
    # independently reaches the pre-registered external threshold in this example.
    observed["available_bytes"] = 1024**3
    too_low = pairs.replay(registration, rows)
    assert "candidate:cgroup_headroom_below_floor" in too_low["failures"][0]["reasons"]
    assert [pair["attempt"] for pair in too_low["excluded"]] == [1, 2]
    observed["background_cpu_pct"] = 80
    independently_disturbed = pairs.replay(registration, rows)
    assert not independently_disturbed["failures"]
    assert [pair["attempt"] for pair in independently_disturbed["excluded"]] == [1, 2, 3]
    assert independently_disturbed["charged_ns"] == too_low["charged_ns"]


def test_confirmation_cgroup_start_requires_frozen_allowance(comparison):
    registration, rows = _cgroup_comparison(comparison)
    spec = deepcopy(registration["spec"])
    spec["disturbances"]["min_available_bytes"] = 1024**3
    ready = rows[2]["sessions"][0]["observation"]["before"]
    ready["cgroup_memory_usage"]["/parent"] = 10 * 1024**3
    assert pairs.cgroup_observation_problem(ready, spec) is None
    assert (
        pairs.cgroup_observation_problem(ready, spec, starting=True)
        == "cgroup_headroom_below_floor"
    )


@pytest.mark.parametrize(
    ("windows", "target", "expected"),
    [
        (False, "/runs", ("/runs", "9p")),
        (False, "/runs/rounds", ("/runs", "9p")),
        (False, "/runs/cache/output", ("/runs/cache", "tmpfs")),
        (False, "/runs-other/output", ("/", "overlay")),
        (True, r"d:\assigned\rounds", ("D:\\", "NTFS")),
    ],
)
def test_environment_resolves_the_most_specific_mount(monkeypatch, windows, target, expected):
    from pathlib import PurePosixPath, PureWindowsPath
    from types import SimpleNamespace
    import ntpath
    import posixpath

    path_type = PureWindowsPath if windows else PurePosixPath
    mounts = (
        [("D:\\", "NTFS"), ("D:\\assigned-cache", "ReFS")]
        if windows
        else [("/", "overlay"), ("/runs", "9p"), ("/runs/cache", "tmpfs")]
    )
    monkeypatch.setattr(
        measure,
        "os",
        SimpleNamespace(sep="\\" if windows else "/", path=ntpath if windows else posixpath),
    )
    monkeypatch.setattr(measure, "_capture", lambda _: None)
    monkeypatch.setattr(
        measure,
        "_linux_cgroup",
        lambda: (
            {
                "cpu_quota": None,
                "cgroup_memory_max": None,
                "cgroup_peak_supported": False,
            },
            None,
            None,
        ),
    )
    monkeypatch.setattr(
        measure,
        "psutil",
        SimpleNamespace(
            disk_partitions=lambda **_: [
                SimpleNamespace(mountpoint=point, fstype=kind, opts="rw") for point, kind in mounts
            ]
        ),
    )
    host = measure.environment(SimpleNamespace(resolve=lambda: path_type(target)))
    assert (host["mount"], host["filesystem"]) == expected
