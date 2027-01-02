"""Exercises the standalone #165 process. No Python or device is needed by a CPU run."""

import json
import os
import subprocess
import sys
from time import monotonic, sleep

import pytest
from openpyxl import Workbook
from test_rust_selector_research import compile_selector
from test_selector_segments import public_bundle
from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from tools.research.issue157.fixtures import fixture

from tools.research.issue153.protocol import Difference, write_rows
from tools.research.issue165.generate import generate
from tools.research.issue165.replay import _check_execution, verify_attempt
from tools.research.issue177.fixtures import COLUMNS, LOWER, TARGETS, reference, requests


@pytest.fixture(scope="module")
def model(tmp_path_factory):
    root = tmp_path_factory.mktemp("native")
    _, _, bundle, plan = public_bundle(root)
    return bundle, compile_selector(root, bundle), plan


def execute(
    program, root, selectors, *flags, mode="cpu", variant="reuse-segmented", temp=2**26, error=None
):
    source = root.with_suffix(".txt")
    source.write_text("".join(f"{n}\n" for n in selectors), encoding="ascii")
    result = subprocess.run(
        [program, mode, variant, root, "1", str(temp), *map(str, flags), source],
        capture_output=True,
        text=True,
        timeout=120,
    )
    assert not result.stdout
    attempt = root / "1"
    if error:
        assert result.returncode, result.stderr
        assert not (attempt / "complete").exists()
        assert not (attempt / "unverified/stats.json").exists()
        failure = json.loads((attempt / "failure.json").read_bytes())
        assert error in failure["error"], failure
        return failure
    assert result.returncode == 0, result.stderr
    ref = root.with_suffix(".jsonl")
    write_rows(ref, (reference(n) for n in selectors))
    contract = {"targets": TARGETS, "columns": COLUMNS, "id_columns": 2, "tolerance": 1e-6}
    return verify_attempt(
        program.parent / "bundle", attempt, source, contract, {"independent": ref}
    )


def test_cpu_permutations_combined_and_ordered(model, tmp_path):
    _, program, plan = model
    assert "reuse-segmented" in plan["variants"]["cpu"]
    assert "reuse-segmented" not in plan["variants"]["auto"]
    selectors = requests() * 67 + [LOWER + 1, LOWER]
    baseline = execute(program, tmp_path / "full", selectors, variant="full")
    serial = baseline["execution"]
    assert serial["compute_rows"] == [len(selectors)] and serial["worker_threads_peak"] == 1
    if sys.platform == "win32":
        assert serial["threads"] is None and "threads" in serial["unobserved"]
        assert "not sampled" in serial["observation_error"]
    for variant, workers, pipeline in [
        ("reuse", 3, False),
        ("segmented", 3, True),
        ("reuse-segmented", 1, False),
        ("reuse-segmented", 4, True),
        ("full", 4, True),
    ]:
        root = tmp_path / f"{variant}-{workers}"
        run = execute(
            program,
            root,
            selectors,
            "--workers",
            workers,
            "--block-rows",
            43,
            "--in-flight",
            6,
            "--cache-entries",
            99,
            *(["--pipeline"] if pipeline else []),
            variant=variant,
        )
        for key in ("file_sha256", "output_sha256", "executed_requests_sha256"):
            assert run[key] == baseline[key]
        stats = run["execution"]
        assert stats["cache_capacity"] <= 99
        assert stats["peak_in_flight"] <= 6
        assert stats["worker_limit"] <= workers
        assert stats["threads"] >= stats["worker_threads_peak"]
        assert sum(stats["compute_rows"]) == len(selectors)
        assert stats["cache_hits"] > 0 if "reuse" in variant else stats["cache_hits"] == 0
        if "segmented" in variant:
            assert stats["skipped_formula_instructions"] > 0
        timeline = list(
            map(json.loads, (root / "1/complete/timeline.jsonl").read_bytes().splitlines())
        )
        assert sum(event["rows"] for event in timeline) == len(selectors)
        assert [event["first"] for event in timeline] == list(range(1, len(selectors) + 1, 43))
        if stats["worker_limit"] >= 3:
            assert sum(bool(n) for n in stats["compute_rows"]) >= 2


def _windows_job_api():
    import ctypes as c
    from ctypes import wintypes as w

    class Basic(c.Structure):
        _fields_ = [
            ("times", c.c_longlong * 2),
            ("flags", w.DWORD),
            ("min", c.c_size_t),
            ("max", c.c_size_t),
            ("active", w.DWORD),
            ("affinity", c.c_size_t),
            ("priority", w.DWORD),
            ("schedule", w.DWORD),
        ]

    class Limits(c.Structure):
        _fields_ = [
            ("basic", Basic),
            ("io", c.c_ulonglong * 6),
            ("process", c.c_size_t),
            ("job", c.c_size_t),
            ("peak_process", c.c_size_t),
            ("peak_job", c.c_size_t),
        ]

    api = c.WinDLL("kernel32", use_last_error=True)
    api.CreateJobObjectW.restype = w.HANDLE
    api.SetInformationJobObject.argtypes = w.HANDLE, c.c_int, c.c_void_p, w.DWORD
    api.AssignProcessToJobObject.argtypes = w.HANDLE, w.HANDLE
    api.CloseHandle.argtypes = (w.HANDLE,)
    return api, Limits


@pytest.mark.skipif(sys.platform != "win32", reason="requires Windows Job Objects")
def test_windows_outer_job_survives_explicit_budget(model, tmp_path):
    import ctypes as c
    from ctypes import wintypes as w

    api, Limits = _windows_job_api()
    _, program, _ = model
    orders = tmp_path / "reservoir.txt"
    orders.write_text("".join(f"{n}\n" for n in requests()), encoding="ascii")
    expected = None
    for name, outer, user in [
        ("outer", 64, None),
        ("loose", 64, 1024),
        ("tight", 128, 32),
        ("cpu", 0, 1024),
    ]:
        root = tmp_path / name
        job = api.CreateJobObjectW(None, None)
        assert job
        try:
            rate = (w.DWORD * 2)(5, 10_000 // (os.cpu_count() or 1))
            assert api.SetInformationJobObject(job, 15, c.byref(rate), c.sizeof(rate))
            if outer:
                limits = Limits()
                limits.basic.flags = 0x200
                limits.job = outer * 2**20
                assert api.SetInformationJobObject(job, 9, c.byref(limits), c.sizeof(limits))
            flags = ["--memory-bytes", str(user * 2**20)] if user else []
            # Gate the launcher until it belongs to the caller's Job. Never constrain pytest.
            launcher = (
                "import subprocess,sys;sys.exit(subprocess.call(sys.argv[1:]) if input() else 1)"
            )
            with subprocess.Popen(
                [
                    sys.executable,
                    "-ISc",
                    launcher,
                    program,
                    "cpu",
                    "full",
                    root,
                    "2",
                    str(2**24),
                    "--workers",
                    "4",
                    "--pipeline",
                    "--block-rows",
                    "2",
                    *flags,
                    orders,
                ],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            ) as child:
                assert api.AssignProcessToJobObject(job, int(child._handle))
                stdout, stderr = child.communicate(b"go\n", timeout=30)
                assert child.returncode == 0 and not stdout, stderr
        finally:
            api.CloseHandle(job)

        for batch in ("1", "2"):
            complete = root / batch / "complete"
            stats = json.loads((complete / "stats.json").read_bytes())
            rows = (complete / "rows.jsonl").read_bytes()
            expected = expected or rows
            assert rows == expected
            assert stats["effective_cpus"] == stats["worker_limit"] == 1
            assert stats["worker_threads_peak"] == stats["peak_in_flight"] == 1
            assert stats["compute_rows"] == stats["encode_rows"] == [25]
            assert stats["resource_checks"] == 13
            assert stats["initial_config"]["workers"] == 1
            for key in ("resource_budget", "initial_budget"):
                budget = stats[key]
                assert budget["effective_bytes"] <= min(n for n in (user, outer) if n) * 2**20
                if user:
                    assert budget["scope_limits"]["user"][1] == user * 2**20
                if outer == 64:
                    assert budget["scope_limits"]["job_private_commit"][1] == outer * 2**20
            if user:
                assert stats["job_commit_limit_bytes"] == min(user, outer or user) * 2**20
            if name in ("tight", "cpu"):
                assert stats["adjustment_status"] == "observation_missing"
                assert "outer_job_cpu_rate" in stats["unobserved"]
                if outer:
                    assert "outer_job_private_commit" in stats["unobserved"]
                    assert stats["outer_job_at_start"]["job_private_commit"][1] == outer * 2**20
            else:
                assert stats["adjustment_status"] == "unchanged"


@pytest.mark.skipif(sys.platform != "win32", reason="requires Windows Job Objects")
def test_windows_job_changes_after_receipt_sync(tmp_path):
    import ctypes as c

    # Pause only this disposable build before admission and after the receipt is closed.
    # The parent controls the actual Job without racing a short final window.
    _, _, bundle, _ = public_bundle(tmp_path)
    runtime = bundle / "selector_runtime.rs"
    source = runtime.read_text(encoding="utf-8")
    wait = "io::stdin().read_line(&mut String::new())?;"
    for point, signal in [
        ('stats.failure_phase = "preflight";\n    options.validate_variant()?;', ""),
        ("drop(file);", 'fs::write(options.root.join("ready"), b"")?;'),
    ]:
        assert source.count(point) == 1
        source = source.replace(point, point + signal + wait)
    runtime.write_text(source, encoding="utf-8")
    program = compile_selector(tmp_path, bundle)
    orders = tmp_path / "reservoir.txt"
    orders.write_text("".join(f"{n}\n" for n in requests()), encoding="ascii")
    api, Limits = _windows_job_api()
    for new_limit in (32, 128, 0):
        root = tmp_path / f"job-{new_limit}"
        attempt = root / "1"
        job = api.CreateJobObjectW(None, None)
        assert job
        limits = Limits()
        limits.basic.flags = 0x200
        limits.job = 64 * 2**20
        command = [
            program,
            "cpu",
            "full",
            root,
            "1",
            str(2**20),
            "--memory-bytes",
            str(limits.job),
            orders,
        ]
        try:
            assert api.SetInformationJobObject(job, 9, c.byref(limits), c.sizeof(limits))
            with subprocess.Popen(
                command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE
            ) as child:
                try:
                    assert api.AssignProcessToJobObject(job, int(child._handle))
                    child.stdin.write(b"go\n")
                    child.stdin.flush()
                    deadline = monotonic() + 15
                    while not (root / "ready").exists() and child.poll() is None:
                        assert monotonic() < deadline
                        sleep(0.001)
                    first = json.loads((attempt / "unverified/stats.json").read_bytes())
                    assert first["job_commit_limit_bytes"] == limits.job
                    limits.basic.flags = 0x200 if new_limit else 0
                    limits.job = new_limit * 2**20
                    assert api.SetInformationJobObject(job, 9, c.byref(limits), c.sizeof(limits))
                    stdout, stderr = child.communicate(b"go\n", timeout=15)
                finally:
                    if child.poll() is None:
                        child.kill()
        finally:
            api.CloseHandle(job)
        assert not stdout
        assert not (attempt / "unverified/stats.json").exists()
        if new_limit == 32:
            assert child.returncode == 0, stderr
            receipt = json.loads((attempt / "complete/stats.json").read_bytes())
            assert receipt["job_commit_limit_bytes"] == limits.job
            assert receipt["resource_checks"] == 1
        else:
            assert child.returncode and not (attempt / "complete").exists()
            failure = json.loads((attempt / "failure.json").read_bytes())
            assert "windows_job_hard_limit" in failure["error"]
            assert failure["job_commit_limit_bytes"] == (limits.job or None)


@pytest.mark.skipif(sys.platform != "win32", reason="requires Windows working set counters")
def test_windows_explicit_budget_limits_resident_memory(model, tmp_path):
    _, program, _ = model
    flags = ["--workers", "4", "--pipeline", "--memory-bytes"]
    wide = execute(program, tmp_path / "wide", requests() * 8, *flags, 2**30, temp=2**20)
    root = tmp_path / "tight"
    tight = 4 * 2**20
    result = subprocess.run(
        [
            program,
            "cpu",
            "reuse-segmented",
            root,
            "1",
            str(2**20),
            *flags,
            str(tight),
            tmp_path / "wide.txt",
        ],
        capture_output=True,
        timeout=30,
    )
    assert not result.stdout
    attempts = [(wide["execution"], 2**30)]
    if result.returncode:
        # On some hosts process startup alone has already exceeded this budget.
        assert not (root / "1/complete").exists()
        assert not (root / "1/unverified/stats.json").exists()
        failure = json.loads((root / "1/failure.json").read_bytes())
        assert "working set" in failure["error"]
    else:
        tight_result = root / "1/complete"
        assert (tight_result / "rows.jsonl").read_bytes() == (
            tmp_path / "wide/1/complete/rows.jsonl"
        ).read_bytes()
        attempts.insert(0, (json.loads((tight_result / "stats.json").read_bytes()), tight))
    for stats, limit in attempts:
        assert 0 < stats["peak_rss_bytes"] <= limit
        assert 0 < stats["current_rss_bytes"] <= stats["peak_rss_bytes"]
        assert 0 < stats["working_set_limit_bytes"] <= limit
        assert 0 < stats["peak_private_commit_bytes"] <= stats["job_commit_limit_bytes"] <= limit


def test_cpu_transaction_bounds_and_cancel(model, tmp_path):
    _, program, _ = model
    cancel = tmp_path / "cancel"
    cancel.touch()
    selectors = requests() * 8
    for name, flags, reason in [
        ("memory", ["--memory-bytes", 1], "memory budget"),
        ("cancelled", ["--cancel-file", cancel], "cancelled"),
        ("cache", ["--memory-bytes", 2**30, "--cache-entries", 2**30], "memory budget"),
    ]:
        execute(
            program, tmp_path / name, selectors, "--workers", 4, "--pipeline", *flags, error=reason
        )
    execute(
        program,
        tmp_path / "disk",
        selectors,
        "--workers",
        4,
        "--pipeline",
        temp=len(selectors) * 8 + 1,
        error="temporary byte budget",
    )
    last = execute(
        program,
        tmp_path / "invalid",
        [*selectors, "x"],
        "--workers",
        3,
        "--pipeline",
        error="invalid integer",
    )
    assert last["position"] == len(selectors) + 1 and last["written_rows"] == 0
    execute(
        program,
        tmp_path / "cpu-layout",
        selectors,
        "--layout",
        "combined",
        error="not available for this mode or plan",
    )
    run = execute(
        program,
        tmp_path / "restricted",
        selectors,
        "--workers",
        5,
        "--pipeline",
        "--memory-bytes",
        2**30,
    )
    assert run["execution"]["resource_budget"]["effective_bytes"] <= 2**30


@pytest.mark.parametrize(
    "mode",
    [
        "cpu",
        pytest.param(
            "require-device",
            marks=pytest.mark.skipif(
                not os.environ.get("EXCEL_TO_ACT_TEST_NATIVE_CUDA"), reason="requires native CUDA"
            ),
        ),
    ],
)
def test_first_calculation_error_by_request(tmp_path, mode):
    _, _, bundle, _ = public_bundle(tmp_path, faults=[(12, "audit", "division")])
    program = compile_selector(tmp_path, bundle)
    selectors = [LOWER] * 13 + [LOWER + 11, LOWER + 12] + [LOWER + 6] * 199
    failure = execute(
        program,
        tmp_path / "error",
        selectors,
        "--workers",
        4,
        "--pipeline",
        "--block-rows",
        107,
        *(["--layout", "combined"] if mode == "require-device" else []),
        mode=mode,
        error="#DIV/0!",
    )
    assert (failure["position"], failure["selector"]) == (14, LOWER + 11)


def test_native_thread_math_preserves_full_bytes(tmp_path):
    # On MinGW the same powf can round differently on a new Windows thread.
    book = Workbook()
    source = tmp_path / "power.xlsx"
    book.active["A1"] = 1
    book.active["B1"] = "=(1-A1/1000000)^(1/12)"
    book.save(source)
    book.close()
    bundle = tmp_path / "bundle"
    generate(source, bundle, "Sheet!A1", ["Sheet!B1"], 1, 10000)
    program = compile_selector(tmp_path, bundle)
    requests_path = tmp_path / "power.txt"
    requests_path.write_text("".join(f"{n}\n" for n in range(1, 10001)), encoding="ascii")
    results = []
    for name, flags in [("one", []), ("pool", ["--workers", "3", "--pipeline"])]:
        root = tmp_path / name
        subprocess.run(
            [program, "cpu", "full", root, "1", str(2**22), *flags, requests_path], check=True
        )
        results.append((root / "1/complete/rows.jsonl").read_bytes())
    assert results[0] == results[1]


@pytest.mark.skipif(
    not os.environ.get("EXCEL_TO_ACT_TEST_NATIVE_CUDA"), reason="requires native CUDA"
)
def test_real_device_layouts_shrinking_workspace_and_pipeline(model, tmp_path):
    _, program, plan = model
    selectors = requests() * 95 + [LOWER, LOWER + 6, LOWER]
    base = execute(program, tmp_path / "base", selectors, variant="full", mode="require-device")
    plain = execute(
        program, tmp_path / "plain", selectors, variant="segmented", mode="require-device"
    )
    assert plain["file_sha256"] == base["file_sha256"]
    for direct in (base, plain):
        assert direct["execution"]["scatter_ns"] == 0
        assert direct["execution"]["padded_rows"] > 0
    options = ["--workers", 6, "--pipeline", "--in-flight", 8]
    layouts = ["original", "sorted", "bounded", "sorted-bounded", "policy", "combined"]
    assert plan["device_layouts"]["names"] == layouts
    for layout in layouts:
        test = execute(
            program,
            tmp_path / layout,
            selectors,
            "--layout",
            layout,
            *options,
            variant="full",
            mode="require-device",
        )
        stats = test["execution"]
        assert stats["layout"] == layout and stats["device_rows"] == len(selectors)
        with pytest.raises(Difference, match="host-to-device bytes"):
            _check_execution(
                {**stats, "host_to_device_bytes": 0}, plan, tmp_path / layout / "1/complete"
            )
        assert test["file_sha256"] == base["file_sha256"]
        if layout in ("sorted", "policy", "combined", "sorted-bounded"):
            assert stats["cross_shard_rows"] > 0 and stats["saved_warp_periods"] > 0
    full = execute(
        program,
        tmp_path / "combo",
        selectors,
        "--layout",
        "combined",
        *options,
        mode="require-device",
    )
    stats = full["execution"]
    assert (
        stats["skipped_formula_instructions"] and stats["cache_hits"] and stats["cross_shard_rows"]
    )
    reduced = stats["reserved_peak_bytes"] - stats["device_workspace_bytes"] // 2
    low = execute(
        program,
        tmp_path / "reduced",
        selectors,
        "--layout",
        "combined",
        "--device-bytes",
        reduced,
        "--in-flight",
        1,
        "--pipeline",
        mode="require-device",
    )
    assert low["execution"]["device_workspace_bytes"] < stats["device_workspace_bytes"]
    for execution, capacity, saved, adjacent in [
        (stats, 128, 712, 1158),
        (low["execution"], 75, 981, 936),
    ]:
        assert execution["capacity"] == capacity
        assert execution["saved_warp_periods"] == saved
        assert execution["adjacent_same_policy"] == adjacent
    with pytest.raises(Difference, match="host-to-device bytes"):
        _check_execution({**stats, "host_to_device_bytes": 0}, plan, tmp_path / "combo/1/complete")
    assert (
        low["execution"]["reserved_peak_bytes"] <= reduced
        and low["execution"]["peak_in_flight"] == 1
    )
    assert low["file_sha256"] == full["file_sha256"] == base["file_sha256"]
    execute(
        program,
        tmp_path / "tiny",
        selectors,
        "--device-bytes",
        1,
        mode="require-device",
        error="minimum workspace",
    )
    execute(
        program,
        tmp_path / "ordinal",
        selectors,
        "--device-ordinal",
        2147483647,
        mode="require-device",
        error="cuDeviceGet",
    )


@pytest.mark.skipif(
    not os.environ.get("EXCEL_TO_ACT_TEST_NATIVE_CUDA"), reason="requires native CUDA"
)
def test_cuda_layout_applies_proved_group_cut_and_host_reuse(tmp_path):
    source = tmp_path / "source.xlsx"
    args, declaration = fixture(source, loan=True)
    proof = prepare_selector_evidence(source, *args, declaration)
    bundle = tmp_path / "bundle"
    plan = generate(source, bundle, *args, evidence=proof)
    program = compile_selector(tmp_path, bundle)
    selectors = [14, 17, 8, 7] * 84 + [17, 8, 8, 24]
    path = tmp_path / "requests.txt"
    path.write_text("".join(f"{n}\n" for n in selectors), encoding="ascii")
    assert plan["device_layouts"]["groups"]
    for mode in ["cpu", "require-device"]:
        root = tmp_path / mode
        flags = ["--layout", "combined", "--workers", "5", "--pipeline"] if mode != "cpu" else []
        subprocess.run([program, mode, "reuse", root, "1", str(2**24), *flags, path], check=True)
    native = tmp_path / "require-device/1/complete"
    stats = json.loads((native / "stats.json").read_bytes())
    assert stats["omitted_group_periods"] > 0
    assert stats["cache_hits"] > 0 and stats["cross_shard_rows"] > 0
    assert stats["device_rows"] == len(selectors) and stats["device_targets"]
    assert (native / "rows.jsonl").read_bytes() == (
        tmp_path / "cpu/1/complete/rows.jsonl"
    ).read_bytes()


def test_reuse_growth_rechecks_native_headroom(tmp_path):
    from test_selector_scale_proof import _inputs

    source, args, declaration = _inputs(tmp_path, 30_000, 2, 60_000)
    evidence = prepare_selector_evidence(source, *args, declaration)
    bundle = tmp_path / "bundle"
    generate(source, bundle, *args, evidence=evidence)
    program = compile_selector(tmp_path, bundle)
    requests_file = tmp_path / "shipping.txt"
    requests_file.write_text("".join(f"{n}\n" for n in range(31, 60_031)), encoding="ascii")
    cases = [("wide", []), ("small", ["--memory-bytes", str(12 * 2**20)])]
    if sys.platform == "win32":
        cases.append(("explicit", ["--memory-bytes", "9961472", "--cache-entries", "30000"]))
    for name, flags in cases:
        root = tmp_path / name
        subprocess.run(
            [
                program,
                "cpu",
                "reuse",
                root,
                "1",
                str(2**24),
                "--workers",
                "1",
                "--block-rows",
                "512",
                *flags,
                requests_file,
            ],
            check=True,
        )
        complete = root / "1/complete"
        stats = json.loads((complete / "stats.json").read_bytes())
        assert stats["resource_checks"] > 10
        assert stats["written_rows"] == 60_000 and stats["cache_hits"]
        if name == "explicit":
            assert stats["cache_entries"] == stats["cache_capacity"] == 30000
            assert stats["peak_private_commit_bytes"] <= stats["job_commit_limit_bytes"] == 9961472
            assert stats["peak_rss_bytes"] <= stats["working_set_limit_bytes"] <= 9961472
            assert stats["initial_config"]["cache_growth_bytes"] == 7920000
        if name == "small":
            assert stats["adjustment_status"] == "adjusted"
            assert (
                stats["adjustments"][0]["after"]["cache_growth_bytes"]
                < stats["initial_config"]["cache_growth_bytes"]
            )
        if name != "wide":
            assert (complete / "rows.jsonl").read_bytes() == (
                tmp_path / "wide/1/complete/rows.jsonl"
            ).read_bytes()


def test_cancel_during_ordered_write_does_not_publish(model, tmp_path):
    _, program, _ = model
    requests_file = tmp_path / "orders"
    requests_file.write_text((f"{LOWER}\n" * 100_000), encoding="ascii")
    root = tmp_path / "cancelled"
    stop = tmp_path / "stop"
    partial = root / "1/unverified/rows.jsonl"
    command = [
        program,
        "cpu",
        "reuse-segmented",
        root,
        "1",
        str(2**27),
        "--workers",
        "3",
        "--pipeline",
        "--block-rows",
        "32",
        "--cancel-file",
        stop,
        requests_file,
    ]
    with subprocess.Popen(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE) as process:
        deadline = monotonic() + 30
        while process.poll() is None and monotonic() < deadline:
            if partial.exists() and partial.stat().st_size > 0:
                break
            sleep(0.001)
        stop.touch()
        stdout, stderr = process.communicate(timeout=30)
    assert not stdout and b"cancelled" in stderr and process.returncode
    failure = json.loads((root / "1/failure.json").read_bytes())
    assert 0 < failure["written_rows"] < failure["rows"]
    assert not (root / "1/complete").exists()


def _public_device_receipt():
    # Public 5,000-row run. The host admitted 953 rows, then 30 per block.
    # The device allocation stayed at 4,096 lanes throughout.
    targets = list(range(1, 64))
    plan = {
        "native_contract_sha256": "contract",
        "kernel_sha256": "kernel",
        "variants": {"require-device": ["full"]},
        "device_targets": targets,
        "tile": 4096,
        "input_width": 1,
        "workspace_bytes": 2064384,
    }
    stats = {
        "native_contract_sha256": "contract",
        "requested": "require-device",
        "actual": "hybrid",
        "variant": "full",
        "active_kernel_sha256": "kernel",
        "device": "CUDA",
        "device_targets": targets,
        "processes": 1,
        "failures": 0,
        "fallbacks": 0,
        "rows": 5000,
        "written_rows": 5000,
        "device_rows": 5000,
        "writeback_rows": 5000,
        "writeback_cells": 315000,
        "compute_rows": [],
        "prepare_rows": 5000,
        "encode_rows": [5000],
        "worker_limit": 1,
        "worker_threads_peak": 1,
        "peak_in_flight": 1,
        "initial_config": {"block_rows": 953, "in_flight": 1},
        "timeline_bytes": 0,
        "capacity": 4096,
        "device_workspace_bytes": 2064384,
        "device_limit_bytes": None,
        "reserved_peak_bytes": 4195824,
        "padded_rows": 552056,
        "resource_checks": 136,
        "shards": 136,
        "kernel_count": 136,
        "synchronized_round_trips": 136,
        "host_to_device_calls": 136,
        "host_to_device_bytes": 4459048,
        "device_to_host_calls": 136,
        "device_to_host_bytes": 285212672,
    }
    return stats, plan


def test_cuda_replay_without_timeline_uses_observed_launches():
    stats, plan = _public_device_receipt()
    _check_execution(stats, plan)
    # A resident call reuses the device constants from the previous attempt.
    _check_execution({**stats, "host_to_device_bytes": 4459048 - 189 * 8}, plan)
    for field in (
        "shards",
        "padded_rows",
        "resource_checks",
        "kernel_count",
        "synchronized_round_trips",
        "host_to_device_calls",
        "device_to_host_calls",
        "device_to_host_bytes",
        "host_to_device_bytes",
    ):
        with pytest.raises(
            Difference, match="device|shards|kernel_count|synchronized|resource_checks"
        ):
            _check_execution({**stats, field: stats[field] - 1}, plan)

    # Older programs did not contract the default host block during execution.
    del plan["native_contract_sha256"]
    with pytest.raises(Difference, match="shards"):
        _check_execution(stats, plan)
    legacy = {**stats, "device_to_host_bytes": 4194304}
    for field in (
        "shards",
        "kernel_count",
        "synchronized_round_trips",
        "host_to_device_calls",
        "device_to_host_calls",
    ):
        legacy[field] = 2
    _check_execution(legacy, plan)


def test_cuda_replay_checks_adjusted_launches():
    stats, plan = _public_device_receipt()
    plan["cuda"] = {"threads_per_block": 128, "serial_full_tile_sm_widths": [64, 32]}
    stats.update(
        warp_width=32,
        device_multiprocessors=84,
        adjustments=[],
        adjusted_launches=0,
        adjusted_threads_per_block=None,
    )
    _check_execution(stats, plan)  # No complete host block reached the device.
    stats["initial_config"]["block_rows"] = 4096
    stats.update(
        adjustments=[
            {"after_rows": 4096, "after": {"block_rows": 7}},
            {"after_rows": 4754, "after": {"block_rows": 6}},
        ],
        adjusted_launches=1,
        adjusted_threads_per_block=32,
    )
    _check_execution(stats, plan)
    for change in (
        {"adjusted_launches": 2},
        {"adjusted_threads_per_block": 64},
        {"device_multiprocessors": None},
    ):
        with pytest.raises(Difference, match="CUDA launch width"):
            _check_execution({**stats, **change}, plan)


def test_cuda_timeline_checks_group_input_width_and_uploads(tmp_path):
    stats, plan = _public_device_receipt()
    plan["device_layouts"] = {
        "names": ["combined"],
        "group_cut": ["combined"],
        "inputs": 3,
        "kernels": {"kernel-layout.cu": "layout"},
    }
    event = {
        "first": 1,
        "rows": 5000,
        "encoder": 0,
        "prepare": [1, 2],
        "device": [2, 4],
        "cuda_launches": [[2, 3, 1], [3, 4, 1]],
        "encode": [4, 5],
        "write": [5, 6],
    }
    trace = (json.dumps(event) + "\n").encode()
    (tmp_path / "timeline.jsonl").write_bytes(trace)
    # Two launches, each with a lane count, ticket, one input and two group endpoints.
    sent = 8 * (2 + 4096 * 3)
    returned = 8 * 4096 * 66
    constants = 189 * 8
    stats.update(
        layout="combined",
        active_kernel_sha256="layout",
        group_cut=True,
        api_ns=6,
        cuda_event_ns=2,
        timeline_bytes=len(trace),
        block_rows=5000,
        resource_checks=1,
        padded_rows=3192,
        shards=2,
        kernel_count=2,
        synchronized_round_trips=2,
        host_to_device_calls=2,
        device_to_host_calls=2,
        device_to_host_bytes=2 * returned,
        reserved_peak_bytes=plan["workspace_bytes"] + sent + returned + constants,
    )
    for extra in (0, constants):
        _check_execution({**stats, "host_to_device_bytes": 2 * sent + extra}, plan, tmp_path)
    for invalid in (0, 2 * sent - 8, 2 * sent + 2 * constants):
        with pytest.raises(Difference, match="host-to-device bytes"):
            _check_execution({**stats, "host_to_device_bytes": invalid}, plan, tmp_path)


def test_timeline_mismatch_quarantines_an_otherwise_correct_attempt(model, tmp_path):
    bundle, program, _ = model
    root = tmp_path / "review"
    execute(program, root, requests(), "--workers", 3, "--pipeline", "--block-rows", 3)
    timeline = root / "1/complete/timeline.jsonl"
    records = timeline.read_bytes()
    timeline.write_bytes(records.replace(b'"first":1,', b'"first":2,', 1))
    contract = {"targets": TARGETS, "columns": COLUMNS, "id_columns": 2, "tolerance": 1e-6}
    with pytest.raises(Difference, match="timeline position"):
        verify_attempt(
            bundle,
            root / "1",
            root.with_suffix(".txt"),
            contract,
            {"independent": root.with_suffix(".jsonl")},
        )
    assert (root / "1/quarantine").is_dir()


@pytest.mark.skipif(sys.platform != "linux", reason="Linux process file-size ceiling")
def test_disk_write_failure_after_first_block(model, tmp_path):
    import resource
    import signal

    _, program, _ = model
    root = tmp_path / "failed"
    orders = tmp_path / "requests"
    orders.write_text(f"{LOWER}\n" * 500, encoding="ascii")

    def limit():
        signal.signal(signal.SIGXFSZ, signal.SIG_IGN)
        resource.setrlimit(resource.RLIMIT_FSIZE, (16 * 1024, 16 * 1024))

    run = subprocess.run(
        [
            program,
            "cpu",
            "reuse-segmented",
            root,
            "1",
            str(2**23),
            "--workers",
            "3",
            "--pipeline",
            "--block-rows",
            "24",
            orders,
        ],
        preexec_fn=limit,
        capture_output=True,
        check=False,
    )
    assert run.returncode and not run.stdout and not (root / "1/complete").exists()
    assert (root / "1/unverified/rows.jsonl").stat().st_size == 16 * 1024
    failure = json.loads((root / "1/failure.json").read_bytes())
    assert 0 < failure["written_rows"] < failure["rows"] and failure["actual"] == "failed"
