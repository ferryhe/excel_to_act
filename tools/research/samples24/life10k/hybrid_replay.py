"""Reproduce or validate the approved, independent 30,000-row selector comparison."""

from contextlib import ExitStack, chdir
from datetime import date
from hashlib import sha256
from importlib.metadata import version
import json
import math
import os
from pathlib import Path
import platform
from statistics import median
import subprocess
import sys
from tempfile import TemporaryFile

HERE = Path(__file__).resolve().parent
FULL = range(1, 30001)
SWITCH = (1, 30000, 10001, 1)
WARM = range(30000, 1, -1)
ENGINES = {"project": 12, "rust": 12, "hybrid": 1}
# Frozen original and stress captures from native Excel and the independent, pinned lifelib upstream.
EXCEL = "a98a104782dca06bab3aaa6c3fc02f0d18a6e88bed67672c515d1a533b0bdf35"
CHANGED_EXCEL = "760e97953a6a28d081bfc0876e6fe50b4453b0f3da12325540516063777c3eb1"
CHANGED_REFERENCE = "0d4dde9d56716043f13ca1ee6005e1c47ad2c051ea0ba42be22bd7da196fb4df"
ORIGINAL_GENERATOR = "a18e93be4d080d0b2aebc9a944da93889158ead28a33b09fa39f487e31797b32"
ENV = {"PATH": os.defpath}
PYTHON = [sys.executable, "-B"]


def _require(condition, message):
    if not condition:
        raise ValueError(message)


def _read(path):
    return json.loads(path.read_bytes())


def _hash(path):
    return sha256(path.read_bytes()).hexdigest()


def _digest(value):
    return sha256(json.dumps(value, allow_nan=False).encode()).hexdigest()


def _generator():
    steps = HERE.parents[3] / "src/excel_to_act/steps"
    return _digest([(steps / name).read_text(encoding="utf-8") for name in (
        "step3/calculation.py", "step3/operators.py", "scalar_arithmetic.py",
        "step4/selector_model.py", "step4/selector_hybrid.py", "step4/selector_runtime.py", "step4/hybrid_runtime.py",
    )])


def _check(actual, order, reference, excel, *, execution=None):
    import numpy as np

    ids = np.asarray(order) - 1
    _require(actual.shape == (len(ids), 27) and np.isfinite(actual).all(), "invalid selector rows")
    _require(np.array_equal(actual[:, 0], ids % 10000 + 1) and np.array_equal(actual[:, 1], ids // 10000 + 1)
             and np.array_equal(actual[:, :2], excel[ids, :2]), "policy or scenario order")
    err = float(np.abs(actual[:, 2:] - reference[ids]).max())
    native = float(np.abs(actual[:, 2:] - excel[ids, 2:]).max())
    _require(0 <= err <= 1e-6 and 0 <= native <= 1e-6, "different selector values")
    row = dict(rows=len(ids), checked=25*len(ids), maximum=err, excel_maximum=native,
               order_sha256=_digest(list(order)), output_sha256=sha256(actual.tobytes()).hexdigest())
    if execution is not None:
        row["execution"] = execution
        _validate_output(row, order)
    return row


def _oracles(home, changed):
    import numpy as np

    reference = home / ("changed-reference.npy" if changed else "expected.npy")
    native = home / ("changed-excel.npy" if changed else "base-excel.npy")
    frozen = _read(HERE / "results.json")
    ref_hash = CHANGED_REFERENCE if changed else frozen["method"]["reference_sha256"]
    excel_hash = CHANGED_EXCEL if changed else EXCEL
    _require(_hash(reference) == ref_hash and _hash(native) == excel_hash, "unapproved oracle")
    expected, excel = np.load(reference), np.load(native)
    _require(expected.shape == (3, 10000, 25) and np.isfinite(expected).all(), "invalid reference")
    expected = expected.reshape(30000, 25)
    _check(excel, FULL, expected, excel)
    if not changed:
        _require(_hash(home / "restored-excel.npy") == excel_hash, "native restoration differs")
    return expected, excel


def _generate(source, name):
    from trial import INPUT, TARGETS
    from excel_to_act.steps.step4.selector_model import write_selector_model

    if name in ("project", "rust"):
        write_selector_model(source, "model.py" if name == "project" else "model.rs", INPUT, TARGETS, 1, 30000)
    else:
        from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
        write_selector_hybrid(source, "bundle", INPUT, TARGETS, 1, 30000)


def _build(folder, source, name):
    from standalone import timed

    folder.mkdir()
    with chdir(folder), TemporaryFile() as src, TemporaryFile() as out:
        convert, peak = timed([*PYTHON, __file__, "generate", str(source), name], [(src, out)], os.environ)
        result = dict(convert_s=convert, convert_peak_mib=peak)
        if name == "rust":
            cmd = ["rustc", "--edition=2021", "-Aunused_parens", "-O", "model.rs"]
            result["compile_s"], result["compile_peak_mib"] = timed(cmd, [(src, out)], os.environ)
            result["binary_sha256"] = _hash(Path("model"))
        artifact = {"project": "model.py", "rust": "model.rs"}.get(name, "bundle/plan.json")
        result["generated_sha256"] = _hash(Path(artifact))
        return result


def _rows(lines):
    import numpy as np

    rows = [json.loads(line) for line in lines]
    _require(all(type(row) is list and len(row) == 27 and all(type(n) in (float, int) for n in row)
                 for row in rows), "expected 27 numeric outputs")
    return np.asarray(rows, dtype=float)


def _artifact(name, result):
    source = result["generated_sha256"]
    return _digest([source, result["binary_sha256"]]) if name == "rust" else source


def _trial(dest, command, workers, order, oracles, binding, artifact, trial=1):
    from standalone import timed

    dest.mkdir()
    hybrid = workers == 1
    with ExitStack() as stack:
        files = []
        for i in range(workers):
            src = stack.enter_context(TemporaryFile())
            block = order[i*len(order)//workers:(i+1)*len(order)//workers]
            src.write("".join(f"{n}\n" for n in block).encode())
            files.append((src, stack.enter_context((dest / f"{i:02}.jsonl").open("w+b"))))
        if hybrid:
            command = [*command, str(dest / "device.json")]
        elapsed, peak = timed(command, files, ENV)
        for _, out in files:
            out.seek(0)
        values = _rows(line for _, out in files for line in out)
    row = _check(values, order, *oracles, execution=_read(dest / "device.json") if hybrid else None)
    row.update(trial=trial, workers=len(files), elapsed_s=elapsed, peak_mib=peak,
               binding_sha256=_digest([binding, artifact]))
    (dest / "trial.json").write_text(json.dumps(row, indent=2) + "\n")
    print(dest.parent.name, dest.name, elapsed, peak, row["maximum"], flush=True)
    return row


def _switch(command, oracles):
    switch = subprocess.check_output(command, input=b"1\n30000\n10001\n1\n", env=ENV, timeout=180)
    _check(_rows(switch.splitlines()), SWITCH, *oracles)
    for bad in (b"0\n", b"30001\n", b"2.5\n"):
        run = subprocess.run(command, input=bad, capture_output=True, env=ENV, timeout=180)
        _require(run.returncode and not run.stdout, "invalid selector accepted")


_REUSE = """
from batch import SelectorModel, write_rows
from device import _ok
from pathlib import Path
import json, sys
from time import perf_counter
with SelectorModel() as runner:
    for name, ids in [('cold',range(1,30001)), ('warm',range(30000,1,-1))]:
        start = perf_counter()
        rows = runner.run(ids, 'require-device')
        stats = dict(runner.stats, call_s=perf_counter()-start)
        device = runner.device
        cu = device.cu
        _ok(cu.cuCtxPushCurrent(device.context))
        try:
            module, fn = device.modules[runner.kernel]
            stats['workspace_bytes'] = _ok(cu.cuModuleGetGlobal(module, b'workspace'))[1]
            attr = cu.CUfunction_attribute.CU_FUNC_ATTRIBUTE_LOCAL_SIZE_BYTES
            stats['local_bytes_per_thread'] = _ok(cu.cuFuncGetAttribute(attr, fn))
        finally:
            _ok(cu.cuCtxPopCurrent())
        out = Path(sys.argv[1]) / name
        with out.with_suffix('.jsonl').open('w') as f:
            stats['output_sha256'] = write_rows(rows, f)
        out.with_suffix('.json').write_text(json.dumps(stats))
"""


def _reuse(dest, oracles):
    subprocess.run([*PYTHON, "-c", _REUSE, str(dest)], check=True, env=ENV, timeout=180)
    result = []
    for name, ids in (("cold", FULL), ("warm", WARM)):
        with (dest / f"{name}.jsonl").open("rb") as stream:
            sample = _check(_rows(stream), ids, *oracles, execution=_read(dest / f"{name}.json"))
        result.append(sample)
    return result


def _binding(original, reference, native, bundle):
    return dict(source_sha256=_hash(original), reference_sha256=_hash(reference), excel_sha256=_hash(native),
                plan_sha256=_hash(bundle / "plan.json"), plan=_read(bundle / "plan.json"))


def replay(home, out):
    from trial import INPUT, TARGETS, stage, strip_cache
    from tools.research.issue94.assets import external
    from excel_to_act.steps.step4.selector_model import _bind, _source

    frozen = _read(HERE / "results.json")
    _require(__debug__ and len(os.sched_getaffinity(0)) == 12, "enable assertions and pin 12 CPUs")
    _require(_hash(home / "model.xlsx") == frozen["excel"]["source_sha256"] and
             _read(home / "excel.json")["batch_sha256"] == frozen["excel"]["batch_sha256"], "wrong source")
    original, variant = _oracles(home, False), _oracles(home, True)
    external(out).mkdir()
    with chdir(out):
        stage(home)
        strip_cache(home / "changed-template.xlsx", "changed.xlsx")
    source = out / "model.xlsx"
    engines = {name: _build(out / name, source, name) for name in ENGINES}
    base = _binding(home / "model.xlsx", home / "expected.npy", home / "base-excel.npy", out / "hybrid/bundle")
    plan = _bind(source, INPUT, TARGETS, 1, 30000)
    _require(_digest(plan) == base["plan"]["ordered_sha256"], "mismatched bound selector")
    for name, suffix in (("project", "py"), ("rust", "rs")):
        text = _source(plan, INPUT, TARGETS, 1, 30000, name == "rust")
        _require((out / name / f"model.{suffix}").read_text() == text, "CPU export used another plan")
    commands = {"project": [*PYTHON, "-I", "-S", "model.py"], "rust": ["./model"],
                "hybrid": [*PYTHON, "batch.py", "auto"]}
    for name, row in engines.items():
        folder = out / name
        with chdir(folder / "bundle" if name == "hybrid" else folder):
            artifact = _artifact(name, row)
            rounds = [_trial(folder / str(i), commands[name], ENGINES[name], FULL, original, base, artifact, i)
                      for i in range(1, 7)]
            _switch(commands[name], original)
            row.update(rounds=rounds, **_summary(rounds))
    probes = {}
    with chdir(out / "hybrid/bundle"):
        for label, mode, ids in (("small", "auto", SWITCH), ("small_cpu", "cpu", SWITCH),
                                 ("small_gpu", "require-device", SWITCH), ("full_cpu", "cpu", FULL),
                                 ("no_cuda", "auto", FULL)):
            opts = ["-S"] if label == "no_cuda" else []
            probes[label] = _trial(out / label, [*PYTHON, *opts, "batch.py", mode], 1, ids, original, base,
                                   base["plan_sha256"])
        missing = subprocess.run([*PYTHON, "-S", "batch.py", "require-device"], env=ENV, input=b"1\n",
                                 capture_output=True, timeout=180)
        _require(missing.returncode and b"cuda_unavailable" in missing.stderr, "missing GPU was not rejected")
        probes["reuse"] = _reuse(out, original)
    for name, template, oracles in (("changed", out / "changed.xlsx", variant), ("restored", source, original)):
        folder = out / name
        build = _build(folder, template, name)
        with chdir(folder / "bundle"):
            if name == "changed":
                changed = _binding(home / "changed-template.xlsx", home / "changed-reference.npy",
                                   home / "changed-excel.npy", folder / "bundle")
            binding = changed if name == "changed" else base
            _require(build["generated_sha256"] == binding["plan_sha256"], "changed or restored plan mismatch")
            probes[name] = _trial(folder / "run", commands["hybrid"], 1, FULL, oracles, binding, binding["plan_sha256"])
    cpu = next(line.split(":", 1)[1].strip() for line in Path("/proc/cpuinfo").read_text().splitlines()
               if line.startswith("model name"))
    environment = dict(cpu=cpu, python=platform.python_version(), system=platform.platform(),
                       numpy=version("numpy"), psutil=version("psutil"), openpyxl=version("openpyxl"),
                       logical_cpu_affinity=sorted(os.sched_getaffinity(0)), cuda_bindings=version("cuda-bindings"),
                       rust=subprocess.check_output(["rustc", "--version"], text=True).strip(),
                       nvrtc=version("nvidia-cuda-nvrtc"), device=subprocess.check_output(
                           ["nvidia-smi", "-i", "0", "--query-gpu=name,driver_version,compute_cap",
                            "--format=csv,noheader"], text=True).strip())
    data = dict(schema_version="issue144.v1", date=date.today().isoformat(), method=frozen["method"],
                environment=environment, generator_sha256=_generator(), batch_sha256=frozen["excel"]["batch_sha256"],
                memory_scope="CUDA global workspace and I/O buffers including constants, excluding context and code",
                base=base, changed=changed, engines=engines, probes=probes)
    validate(data, require_current=True)
    (out / "summary.json").write_text(json.dumps(data, indent=2, allow_nan=False) + "\n")


def _summary(rounds):
    return dict(workers=rounds[0]["workers"], checked=rounds[0]["checked"], first_s=rounds[0]["elapsed_s"],
                seconds=median(r["elapsed_s"] for r in rounds[1:]),
                peak_mib=max(r["peak_mib"] for r in rounds),
                reserved_peak_bytes=max(r.get("execution", {}).get("reserved_peak_bytes", 0) for r in rounds),
                maximum=max(r["maximum"] for r in rounds), excel_maximum=max(r["excel_maximum"] for r in rounds))


def _validate_output(row, order):
    _require(row["rows"] == len(order) and row["checked"] == 25*len(order)
             and row["order_sha256"] == _digest(list(order)) and len(row["output_sha256"]) == 64
             and 0 <= row["maximum"] <= 1e-6 and 0 <= row["excel_maximum"] <= 1e-6,
             "incomplete, misordered or inaccurate output")
    if "execution" in row:
        _require(row["execution"].get("output_sha256") == row["output_sha256"], "execution output mismatch")


def _execution(stats, binding, mode, reason, rows, warm=False):
    plan = binding["plan"]
    cuda = reason == "parallel_numeric"
    _require(stats["plan_sha256"] == binding["plan_sha256"] and stats["mode"] == mode and stats["rows"] == rows
             and stats["reason"] == reason and stats["device"] == ("cuda" if cuda else "cpu")
             and stats["device_targets"] == (plan["device_targets"] if cuda else []), "wrong device contribution")
    capacity = min(plan["tile"], 1 << (rows-1).bit_length()) if cuda else 0
    batches = math.ceil(rows / capacity) if cuda else 0
    _require(stats["kernel_count"] == stats["synchronized_round_trips"] == stats["host_to_device_calls"] ==
             stats["device_to_host_calls"] == batches, "unsynchronized or per-row transfer")
    dynamic = 8*(1 + capacity*plan["inputs"]) if cuda else 0
    fixed = 8*plan["cached"] if cuda else 0
    download = 8*capacity*(len(plan["device_targets"])+1)
    workspace = plan["workspace_bytes"] if cuda else 0
    _require(stats.get("capacity", 0) == capacity and stats["reserved_peak_bytes"] == workspace + fixed + dynamic + download
             and stats["host_to_device_bytes"] == batches*dynamic + (0 if warm else fixed)
             and stats["device_to_host_bytes"] == batches*download, "wrong transfer or device memory")
    for field in ("initialization_ns", "compile_ns", "module_load_ns", "pack_ns", "writeback_ns",
                  "host_to_device_ns", "device_to_host_ns", "kernel_sync_ns"):
        required = cuda and not (warm and field in ("initialization_ns", "compile_ns", "module_load_ns"))
        if field == "initialization_ns" and reason == "cuda_unavailable":
            required = True
        _require(type(stats[field]) is int and (stats[field] > 0 if required else stats[field] == 0),
                 "missing or inconsistent device timing")


def _validate_trial(row, order, trial, workers, binding, artifact, mode="auto", reason="parallel_numeric"):
    _validate_output(row, order)
    _require(row["trial"] == trial and row["workers"] == workers and 0 < row["elapsed_s"] <= 180
             and 0 < row["peak_mib"] < math.inf and row["binding_sha256"] == _digest([binding, artifact]),
             "wrong round, timing or model binding")
    if workers == 1:
        _execution(row["execution"], binding, mode, reason, len(order))
    else:
        _require("execution" not in row, "CPU result labeled as CUDA")


def validate(data, *, require_current=False):
    """Check every scored round, retaining the pinned generator for historical evidence."""
    previous = _read(HERE / "results.json")
    historical = not require_current and data["generator_sha256"] == ORIGINAL_GENERATOR
    generator = ORIGINAL_GENERATOR if historical else _generator()
    base, changed = data["base"], data["changed"]
    env = data["environment"]
    _require(data["schema_version"] == "issue144.v1" and data["method"] == previous["method"]
             and data["generator_sha256"] == generator and set(data["engines"]) == set(ENGINES)
             and env["logical_cpu_affinity"] == [0, 1, 2, 3, 4, 5, 7, 9, 11, 13, 14, 15]
             and all(env[k] for k in ("system", "cpu", "python", "rust", "device", "cuda_bindings", "nvrtc",
                                      "numpy", "psutil", "openpyxl")),
             "wrong workload, generator or environment")
    _require(data["batch_sha256"] == previous["excel"]["batch_sha256"]
             and base["source_sha256"] == previous["excel"]["source_sha256"]
             and base["reference_sha256"] == previous["method"]["reference_sha256"] and base["excel_sha256"] == EXCEL
             and changed["reference_sha256"] == CHANGED_REFERENCE and changed["excel_sha256"] == CHANGED_EXCEL
             and changed["source_sha256"] != base["source_sha256"], "wrong source or oracle")
    targets = [f"Results!{c}12" for c in [*"CDEFGHIJKLMNOPQRSTUVWXYZ", "AA", "AB", "AC"]]
    for binding, ordered in (
        (base, "d374c478b0412c4b31e3cc865d0fe26608fd78605ac0fe2fa8d7bcc6addce1fe"),
        (changed, "73342b0c8f57f2e6dbaaa2fe2f8212b81b3739d029133ba6d1b48c87aef9095e"),
    ):
        plan = binding["plan"]
        digest = sha256((json.dumps(plan, indent=2) + "\n").encode()).hexdigest()
        if historical:
            _require(plan["ordered_sha256"] == ordered, "wrong archived binding")
        else:
            _require(type(plan.get("operator_semantics_version")) is int
                     and len(plan["ordered_sha256"]) == 64, "missing current operator binding")
        _require(binding["plan_sha256"] == digest
                 and plan["selector"] == "Results!B5" and plan["bounds"] == [1, 30000] and plan["targets"] == targets
                 and 512 <= plan["tile"] <= 30000 and plan["workspace_bytes"] == 8*plan["tile"]*(
                     plan["cpu_steps"] + plan["device_steps"])
                 and plan["device_targets"] == list(range(2, 27)) and len(plan["dependencies"]) == len(targets)
                 and all((link["device_steps"] > 0) == (i >= 2) and link["cpu_steps"] > 0
                         for i, link in enumerate(plan["dependencies"])), "stale plan or wrong device dependencies")
    for name, workers in ENGINES.items():
        result = data["engines"][name]
        rounds = result["rounds"]
        artifact = _artifact(name, result)
        _require(len(rounds) == 6 and 0 < result["convert_s"] <= 180 and 0 < result["convert_peak_mib"] < math.inf
                 and len(artifact) == len(result["generated_sha256"]) == 64, "missing conversion or round")
        if name == "rust":
            _require(len(result["binary_sha256"]) == 64 and 0 < result["compile_s"] <= 180
                     and 0 < result["compile_peak_mib"] < math.inf, "missing rustc")
        if name == "hybrid":
            _require(artifact == base["plan_sha256"], "wrong generated package")
        for i, row in enumerate(rounds, 1):
            _validate_trial(row, FULL, i, workers, base, artifact)
        _require(all(result[k] == value for k, value in _summary(rounds).items()), "inconsistent six-round summary")
    probes = data["probes"]
    for name, order, mode, reason in (
        ("small", SWITCH, "auto", "small_batch"), ("small_cpu", SWITCH, "cpu", "forced_cpu"),
        ("small_gpu", SWITCH, "require-device", "parallel_numeric"), ("full_cpu", FULL, "cpu", "forced_cpu"),
        ("no_cuda", FULL, "auto", "cuda_unavailable"), ("changed", FULL, "auto", "parallel_numeric"),
        ("restored", FULL, "auto", "parallel_numeric"),
    ):
        binding = changed if name == "changed" else base
        _validate_trial(probes[name], order, 1, 1, binding, binding["plan_sha256"], mode, reason)
    for i, (row, ids) in enumerate(zip(probes["reuse"], (FULL, WARM), strict=True)):
        _validate_output(row, ids)
        _execution(row["execution"], base, "require-device", "parallel_numeric", len(ids), warm=bool(i))
        observed = row["execution"]
        _require(0 < observed["call_s"] <= 180 and observed["workspace_bytes"] == base["plan"]["workspace_bytes"]
                 and observed["local_bytes_per_thread"] == 0, "unverified reuse or workspace")


if __name__ == "__main__":
    action, *args = sys.argv[1:]
    if action == "generate":
        _generate(*args)
    elif action == "run":
        replay(*(Path(p).resolve() for p in args))
    elif action == "validate":
        validate(_read(Path(args[0])))
    else:
        raise SystemExit("expected run INPUT NEW_DIRECTORY or validate SUMMARY")
