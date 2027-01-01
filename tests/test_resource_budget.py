import json
import os
import shutil
import subprocess
import sys

import pytest

from excel_to_act.steps.step4.resource_budget import (
    BUDGET_VERSION, memory_budget, require_memory, rust_memory_source,
)


SNAPSHOT = {
    "version": BUDGET_VERSION, "unit": "bytes", "accounting": "process_address_space",
    "available_bytes": 4_000_000_000, "accounted_bytes": 8_000, "granularity_bytes": 4096,
    "background_drop_bytes": 404, "limits": {},
}
CASES = (
    ("automatic_wide", {}, {}, 3_999_995_500, ["system"], "admitted"),
    ("exact", {}, {"memory_bytes": 10_003, "pending_bytes": 3, "minimum_bytes": 2000},
     2000, ["user"], "admitted"),
    ("one_byte_short", {}, {"memory_bytes": 10_002, "pending_bytes": 3, "minimum_bytes": 2000},
     1999, ["user"], "minimum_working_set_exceeds_budget"),
    ("overlapping_committed_occupancy", {"limits": {"container": (9000, 11_000)}},
     {"memory_bytes": 10_000, "minimum_bytes": 2000}, 2000, ["container", "user"], "admitted"),
    ("container", {"limits": {"container": (9000, 10_000)}}, {"memory_bytes": 10_000},
     1000, ["container"], "admitted"),
    ("process", {"limits": {"process": (8000, 8500), "container": (9000, 10_000)}}, {},
     500, ["process"], "admitted"),
    ("probe_missing", {"available_bytes": None}, {"memory_bytes": 10_000, "minimum_bytes": 1},
     0, ["system"], "measurement_unavailable"),
    ("restriction_unknown", {"unknown": ["container_memory_limit"]}, {"minimum_bytes": 1},
     0, ["system"], "measurement_unavailable"),
    ("background_unknown", {"background_drop_bytes": None}, {"memory_bytes": 10_000},
     2000, ["user"], "admitted"),
    ("reserve_larger_than_available", {"available_bytes": 4500}, {"minimum_bytes": 1, "overhead_bytes": 1},
     0, ["system"], "minimum_working_set_exceeds_budget"),
    ("work_over_budget", {}, {"memory_bytes": 9000, "pending_bytes": 1001},
     0, ["user"], "simultaneous_work_exceeds_budget"),
    ("occupied_above_limit", {}, {"memory_bytes": 7999},
     0, ["user"], "existing_usage_exceeds_limit"),
    ("released", {}, {"memory_bytes": 10_000}, 2000, ["user"], "admitted"),
)


@pytest.mark.parametrize("name,changes,arguments,additional,basis,reason", CASES, ids=[case[0] for case in CASES])
def test_replay(name, changes, arguments, additional, basis, reason):
    decision = memory_budget({**SNAPSHOT, **changes}, **arguments)
    assert decision["additional_bytes"] == additional and decision["basis"] == basis
    assert decision["reason"] == reason
    assert decision["effective_bytes"] == SNAPSHOT["accounted_bytes"] + additional
    assert decision["shortfall_bytes"] == max(0, arguments.get("minimum_bytes", 0) - additional)
    if reason != "admitted":
        with pytest.raises(ValueError, match=reason):
            require_memory(decision, name)


def _option(value):
    return "None" if value is None else f"Some({value})"


@pytest.mark.skipif(not shutil.which("rustc"), reason="requires rustc")
@pytest.mark.parametrize("generated", [False, True], ids=["module", "native-selector"])
def test_native_replays_the_same_snapshots(tmp_path, generated):
    program = tmp_path / "replay"
    source = tmp_path / "replay.rs"
    calls, expected = [], []
    for _, changes, arguments, *_ in CASES:
        snapshot = {**SNAPSHOT, **changes}
        limits = ','.join(f'("{name}".into(), ({used}, {limit}))'
                          for name, (used, limit) in snapshot["limits"].items())
        unknown = ", ".join(map(json.dumps, snapshot.get("unknown", ())))
        calls.append(f'''
    let input = resource_budget::Snapshot {{
        accounting: "{snapshot['accounting']}", available: {_option(snapshot["available_bytes"])},
        accounted: {_option(snapshot["accounted_bytes"])}, granularity: {_option(snapshot["granularity_bytes"])},
        background_drop: {_option(snapshot["background_drop_bytes"])},
        limits: std::collections::BTreeMap::from([{limits}]), unknown: vec![{unknown}],
    }};
    let budget = resource_budget::decide(&input, {_option(arguments.get("memory_bytes"))},
        {arguments.get("pending_bytes", 0)}, {arguments.get("minimum_bytes", 0)},
        {arguments.get("overhead_bytes", 0)});
    println!("{{}}", budget.json);
''')
        expected.append(memory_budget(snapshot, **arguments))
    prelude = "mod resource_budget {\n" + rust_memory_source() + "}\n"
    if generated:
        from test_selector_segments import public_bundle

        _, _, bundle, _ = public_bundle(tmp_path)
        source = bundle / "replay.rs"
        prelude = (
            (bundle / "selector.rs")
            .read_text(encoding="utf-8")
            .replace(
                "fn main() -> std::process::ExitCode", "fn run_selector() -> std::process::ExitCode"
            )
        )
    source.write_text(prelude + "\nfn main() {\n" + "".join(calls) + "\n}", encoding="utf-8")
    subprocess.run(["rustc", "--edition=2021", "-Awarnings", source, "-o", program], check=True)
    output = subprocess.check_output([program.with_suffix(".exe") if os.name == "nt" else program], text=True)
    assert [json.loads(line) for line in output.splitlines()] == expected


def _linux_mount_replay(tmp_path, mode):
    proc = tmp_path / mode / "proc"
    process = proc / "self"
    process.mkdir(parents=True)
    unified, legacy = tmp_path / mode / "unified", tmp_path / mode / "legacy"
    for hierarchy in (unified, legacy):
        (hierarchy / "service").mkdir(parents=True)
        (hierarchy / "service/cgroup.procs").write_text("22\n")
    (legacy / "service/memory.limit_in_bytes").write_text("134217728\n")
    (legacy / "service/memory.usage_in_bytes").write_text("132120576\n")
    if mode == "v2":
        (unified / "service/memory.max").write_text("8388608\n")
        (unified / "service/memory.current").write_text("2097152\n")
    membership = {"v2": "0::/service\n", "v1": "2:memory:/service\n",
                  "hybrid": "2:memory:/service\n0::/service\n"}
    mounts = (f"28 23 0:26 / {unified} rw - cgroup2 cgroup rw\n"
              f"27 23 0:25 / {legacy} rw - cgroup memory rw,memory\n")
    (process / "cgroup").write_text(membership[mode])
    (process / "mountinfo").write_text(mounts)
    (process / "limits").write_text("Max address space        unlimited            unlimited            bytes\n")
    (process / "statm").write_text("1000 200\n")
    (proc / "meminfo").write_text("MemAvailable: 1048576 kB\n")
    return proc


@pytest.mark.skipif(sys.platform != "linux", reason="requires Linux page-size probing")
@pytest.mark.parametrize("mode", ["v1", "hybrid", "v2"])
def test_linux_python_budget_probe_on_replayed_mounts(tmp_path, mode):
    from excel_to_act.steps.step4.resource_budget import _linux_memory_at

    probe = _linux_memory_at(_linux_mount_replay(tmp_path, mode), -1, -1)
    snapshot = {**probe, "version": BUDGET_VERSION, "unit": "bytes", "background_drop_bytes": 0}
    decision = memory_budget(snapshot, minimum_bytes=8 * 2**20)
    if mode == "v2":
        assert probe["unknown"] == []
        assert probe["limits"] == {"container_memory_0": (2 * 2**20, 8 * 2**20)}
        assert decision["additional_bytes"] == 6 * 2**20
        assert decision["reason"] == "minimum_working_set_exceeds_budget"
    else:
        assert decision["unknown"] == ["container_memory_limit"]
        assert decision["additional_bytes"] == 0 and decision["reason"] == "measurement_unavailable"


@pytest.mark.skipif(sys.platform != "linux" or not shutil.which("rustc"), reason="requires Linux and rustc")
def test_linux_native_budget_probe_on_same_replayed_mounts(tmp_path):
    from excel_to_act.steps.step4.resource_budget import _linux_memory_at

    paths = [_linux_mount_replay(tmp_path, mode) for mode in ("v1", "hybrid", "v2")]
    source = tmp_path / "native_probe.rs"
    source.write_text("mod budget {\n" + rust_memory_source() + """
pub fn check(path: &std::path::Path) -> String {
    let mut result = probe_linux(path).unwrap();
    result.background_drop = Some(0);
    decide(&result, None, 0, 8 * 1024 * 1024, 0).json
}
}
fn main() {
    for path in std::env::args_os().skip(1) {
        println!("{}", budget::check(std::path::Path::new(&path)));
    }
}
""", encoding="utf-8")
    binary = tmp_path / "native_probe"
    subprocess.run(["rustc", "-Awarnings", "--edition=2021", source, "-o", binary], check=True)
    decisions = [json.loads(line) for line in subprocess.check_output([binary, *paths], text=True).splitlines()]
    expected = []
    for path in paths:
        probe = _linux_memory_at(path, -1, -1)
        expected.append(memory_budget({**probe, "version": BUDGET_VERSION, "unit": "bytes",
                                       "background_drop_bytes": 0}, minimum_bytes=8 * 2**20))
    assert decisions == expected
    assert [row["reason"] for row in decisions] == [
        "measurement_unavailable", "measurement_unavailable", "minimum_working_set_exceeds_budget"]


@pytest.mark.skipif(sys.platform != "linux" or not shutil.which("rustc"), reason="requires Linux and rustc")
def test_native_process_address_space_limit_reaches_kernel(tmp_path):
    source = tmp_path / "address_space.rs"
    source.write_text("mod budget {\n" + rust_memory_source() + """
}

fn main() {
    let bytes = 32 * 1024 * 1024;
    assert_eq!(budget::enforce_address_space(bytes).unwrap(), bytes);
    let limits = std::fs::read_to_string("/proc/self/limits").unwrap();
    let actual = limits.lines()
        .find_map(|line| line.strip_prefix("Max address space")).unwrap()
        .split_whitespace().next().unwrap().parse::<u64>().unwrap();
    assert_eq!(actual, bytes);
    let mut buffer = Vec::<u8>::new();
    assert!(buffer.try_reserve_exact(2 * bytes as usize).is_err());
}
""", encoding="utf-8")
    binary = tmp_path / "address_space"
    subprocess.run(["rustc", "-Awarnings", "--edition=2021", source, "-o", binary], check=True)
    subprocess.run([binary], check=True)
