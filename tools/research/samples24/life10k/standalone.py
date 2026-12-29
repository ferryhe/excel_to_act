"""Export from the stripped template, then run the selector program without Excel or project imports."""

from contextlib import ExitStack
from hashlib import sha256
import json
import os
from pathlib import Path
from statistics import median
import subprocess
import sys
from tempfile import TemporaryDirectory, TemporaryFile
from time import perf_counter, sleep

import psutil

from trial import INPUT, TARGETS, stage


def export(name):
    from excel_to_act.steps.step4.selector_model import write_selector_model

    suffix = "rs" if name == "rust" else "py"
    write_selector_model("model.xlsx", f"model.{suffix}", INPUT, TARGETS, 1, 30000)
    if name == "rust":
        subprocess.run(["rustc", "--edition=2021", "-Aunused_parens", "-O", "model.rs"], check=True)


def timed(cmd, files, env, excel_pid=None):
    excel = None
    if excel_pid is not None:
        excel_pid.unlink(missing_ok=True)
    procs = []
    start = perf_counter()
    peak = 0
    try:
        for src, dest in files:
            src.seek(0)
            dest.seek(0)
            dest.truncate()
            procs.append(psutil.Popen(cmd, stdin=src, stdout=dest, env=env))
        while any(p.poll() is None for p in procs):
            rss = 0
            for p in procs:
                if p.returncode is None:
                    try:
                        rss += p.memory_info().rss
                        if len(files) == 1 and excel_pid is None:
                            rss += sum(child.memory_info().rss for child in p.children(recursive=True))
                    except psutil.NoSuchProcess:
                        pass
            # Excel is a COM server and may not be the launcher's child.
            if excel_pid is not None:
                if excel is None:
                    try:
                        pid = excel_pid.read_text()
                    except (FileNotFoundError, PermissionError):
                        pass  # Windows can still hold the file during the atomic rename.
                    else:
                        excel = psutil.Process(int(pid))
                if excel is not None:
                    try:
                        rss += excel.memory_info().rss
                    except psutil.NoSuchProcess:
                        pass
            peak = max(peak, rss)
            sleep(0.001)
            if perf_counter() - start > 180:
                raise TimeoutError(f"{cmd} exceeded 180 s, observed peak {peak / 2**20:.2f} MiB")
        elapsed = perf_counter() - start
        for p in procs:
            if p.returncode:
                raise subprocess.CalledProcessError(p.returncode, cmd)
        assert excel_pid is None or excel is not None
        return elapsed, peak / 2**20
    finally:
        for p in procs:
            if p.poll() is None:
                p.kill()
                p.wait()


def measure(home, name):
    target = home / name
    target.mkdir(exist_ok=True)
    with TemporaryDirectory(dir=target) as folder, ExitStack() as stack:
        previous = Path.cwd()
        os.chdir(folder)
        stack.callback(os.chdir, previous)
        stage(home)

        with TemporaryFile() as src, TemporaryFile() as out:
            conversion, build_peak = timed([sys.executable, __file__, name], [(src, out)], os.environ)
        Path("model.xlsx").unlink()
        cmd = ["./model"] if name == "rust" else [sys.executable, "-I", "-S", "-B", "model.py"]
        env = {"PATH": os.defpath}
        row = benchmark(cmd, env, home / "expected.npy", name)
        generated = Path("model.rs" if name == "rust" else "model.py")
        row.update(generated_sha256=sha256(generated.read_bytes()).hexdigest(),
                   convert_s=conversion, convert_peak_mib=build_peak)
        for file in ("model", "model.rs") if name == "rust" else ("model.py",):
            Path(file).replace(target / file)
        (target / "standalone.json").write_text(json.dumps(row, indent=2) + "\n")


def benchmark(cmd, env, reference, name, excel_pid=None):
    import numpy as np

    native = name in ("lifelib", "excel")
    expected = np.load(reference).reshape(30000, 25)
    with ExitStack() as stack:
        files = []
        for rows in np.split(np.arange(1, 30001), 1 if native else 12):
            src = stack.enter_context(TemporaryFile())
            dest = stack.enter_context(TemporaryFile())
            src.write("".join(f"{n}\n" for n in rows).encode())
            files.append((src, dest))

        trials, peaks = [], []
        maximum = 0
        for trial in range(6):
            elapsed, peak = timed(cmd, files, env, excel_pid)
            values = []
            for _, out in files:
                out.seek(0)
                values.extend(json.loads(line) for line in out)
            actual = np.asarray(values, dtype=float)
            assert actual.shape == (30000, 27) and np.isfinite(actual).all()
            assert (actual[:, 0] == np.arange(30000) % 10000 + 1).all()
            assert (actual[:, 1] == np.arange(30000) // 10000 + 1).all()
            error = float(np.abs(actual[:, 2:] - expected).max())
            assert error <= 1e-6 and peak > 0, error
            maximum = max(maximum, error)
            trials.append(elapsed)
            peaks.append(peak)
            print(name, trial, elapsed, peak, error, flush=True)
    if not native:
        check_switch(cmd, env, expected)
    return summary(trials, peaks, maximum, len(files), native)


def check_switch(cmd, env, expected):
    import numpy as np

    switch = subprocess.check_output(cmd, input=b"1\n30000\n10001\n1\n", env=env, timeout=180)
    # Codcel emits decimal strings, just as in the full batch.
    actual = np.asarray([json.loads(line) for line in switch.splitlines()], dtype=float)
    assert actual.shape == (4, 27)
    assert np.array_equal(actual[:, :2], [[1, 1], [10000, 3], [1, 2], [1, 1]])
    np.testing.assert_allclose(actual[:, 2:], expected[[0, -1, 10000, 0]], rtol=0, atol=1e-6)


def summary(trials, peaks, maximum, workers, native):
    return dict(seconds=median(trials[1:]), samples_s=trials, peak_mib=max(peaks), peaks_mib=peaks,
                workers=workers, checked=750000, maximum=maximum, standalone=not native)


def other(name):
    assert not Path("model.xlsx").exists()
    env = dict(os.environ)
    if name == "codcel":
        env.update(CODCEL_TABLE_PATH=str(Path("out/sampley/tables").resolve()) + "/", TOKIO_WORKER_THREADS="1")
        cmd = [Path(env["CARGO_TARGET_DIR"]) / "release/sampley-calculation"]
        expected = Path("../../expected.npy")
    else:
        cmd = [sys.executable, __file__, "worker", name]
        expected = Path("../expected.npy")
    try:
        row = benchmark(cmd, env, expected, name)
    except TimeoutError as exc:
        print(exc, flush=True)
        row = {"failure": "run_timeout", "timeout_s": 180, "workers": 12}
    Path("standalone.json").write_text(json.dumps(row, indent=2) + "\n")


if __name__ == "__main__":
    if sys.argv[1] == "worker":
        from batch import adapter

        sys.setrecursionlimit(20000)
        calculate = adapter(sys.argv[2])
        for line in sys.stdin:
            print(json.dumps(list(map(float, calculate(int(line)))), allow_nan=False))
    elif sys.argv[1] in ("project", "rust"):
        export(sys.argv[1])
    else:
        other(sys.argv[1])
