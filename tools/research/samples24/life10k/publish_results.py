"""Export aggregate counts and proven full-batch timings only. No workbook or policy values."""

from datetime import date
import json
import re
from pathlib import Path
from hashlib import sha256


def read(path):
    return json.loads(path.read_bytes())


def collect(root):
    excel = read(root / "excel.json")
    assert excel["checked"] == 750000
    assert excel["source_sha256"] == sha256((root / "model.xlsx").read_bytes()).hexdigest()
    engines = {}
    for name in ("project", "rust", "formualizer", "pycel", "codcel", "formulas"):
        folder = "check-code/blank" if name == "codcel" else name
        engines[name] = read(root / folder / "standalone.json")
    if engines["formulas"].get("failure") == "run_timeout":
        log = (root / "fair-formulas.log").read_text()
        match = re.search(r"exceeded 180 s, observed peak ([0-9.]+) MiB", log)
        assert match, "missing timeout measurement"
        engines["formulas"]["partial_peak_mib"] = float(match[1])
    for name in ("lifelib", "excel"):
        engines[name] = read(root / f"{name}-native.json")
    evidence = {
        "excel_grapher": ("direct.log", "Excel function not implemented: MOD", "MOD"),
        "excel_to_code": ("build.log", ":INDEX", "INDEX"),
        "xl_translator": ("replay.log", "KeyError: 'G7'", "KeyError · Monthly!G7"),
        "modelwright": ("build.log", "unsupported_formula", "unsupported_formula"),
        "excel2py": ("build.log", "win32com", "inputs"),
        "afc": ("stats.json", "timeout", "build_timeout"),
    }
    assert "has no attribute 'inputs'" in (root / "excel2py.log").read_text()
    for name, (log, match, reason) in evidence.items():
        assert match in (root / name / log).read_text(errors="replace"), name
        engines[name] = {"failure": reason}
    engines["excel_grapher"]["direct"] = True
    method = dict(rounds=6, skip_first=1, timeout_s=180, timing="startup_to_output",
                  memory="peak_sum_rss_mib", cpu_set="0-5,7,9,11,13-15",
                  reference_sha256=sha256((root / "expected.npy").read_bytes()).hexdigest())
    return dict(excel=excel, engines=engines, method=method, policies=10000, scenarios=3, fields=25, tolerance=1e-6,
                date=date.fromtimestamp((root / "project/standalone.json").stat().st_mtime).isoformat())


if __name__ == "__main__":
    result = collect(Path.cwd())
    Path("results.json").write_text(json.dumps(result, indent=2, allow_nan=False) + "\n")
