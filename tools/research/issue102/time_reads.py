"""Run six rotated, serial Linux measurements on the frozen #93 workload."""
import argparse
import json
import os
from pathlib import Path
from statistics import median
import subprocess
import sys
from time import perf_counter


def run(directory, binary, repeat):
    here = Path(__file__).resolve().parent
    compare = [sys.executable, str(here / "compare_reads.py"), str(directory)]
    source = directory / "issue93"
    rust = [str(binary), str(source / "input.xlsx"), str(source / "spec.json")]
    commands = {"python": [*compare, "python", "issue93"], "wheel": [*compare, "wheel", "issue93"],
                "double": [*compare, "combined", "issue93"], "rust_plain": [*rust, "plain"],
                "rust_direct_reads": [*rust, "read"],
                "standalone": [sys.executable, "-I", "-S", str(here / "standalone.py"),
                               str(directory / "standalone")]}
    environment = os.environ | {key: "1" for key in (
        "OMP_NUM_THREADS", "OPENBLAS_NUM_THREADS", "MKL_NUM_THREADS", "RAYON_NUM_THREADS")}
    runs = {name: [] for name in commands}
    for iteration in range(repeat):
        names = list(commands)
        shift = iteration % len(names)
        for name in names[shift:] + names[:shift]:
            started = perf_counter()
            sample = subprocess.run(["/usr/bin/time", "-f", "%M", *commands[name]],
                                    check=True, capture_output=True, text=True, env=environment, timeout=60)
            wall = perf_counter() - started
            data = json.loads(sample.stdout)
            rows = data["scenarios"] if isinstance(data, dict) else data
            first = rows[0]["complete_call_seconds"]
            rest = [row["complete_call_seconds"] for row in rows[1:]]
            runs[name].append({"first_seconds": first, "repeat_seconds": rest, "wall_seconds": wall,
                               "setup_seconds": data.get("load_seconds") if isinstance(data, dict) else None,
                               "peak_rss_kib": int(sample.stderr.strip().splitlines()[-1]),
                               "scenarios": [{"scenario": row["scenario"], "values": row["values"]} for row in rows]})
    return runs


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument("binary", type=Path)
    parser.add_argument("--repeat", type=int, default=6)
    args = parser.parse_args()
    runs = run(args.directory, args.binary, args.repeat)
    summary = {mode: {"first_ms": median(run["first_seconds"] for run in rows) * 1000,
                      "repeat_ms": median(t for run in rows for t in run["repeat_seconds"]) * 1000,
                      "wall_ms": median(run["wall_seconds"] for run in rows) * 1000,
                      "peak_mib": median(run["peak_rss_kib"] for run in rows) / 1024}
               for mode, rows in runs.items()}
    print(json.dumps({"runs": runs, "median": summary}, indent=2))
