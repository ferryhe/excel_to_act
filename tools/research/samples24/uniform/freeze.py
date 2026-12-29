"""Combine isolated measurements with the repeat pass over completed conversions."""
import json
from pathlib import Path
import re

from measure import read_books


def reason(name, i, run):
    failure = run["failure"]
    if failure == "win32com":
        return "win32com / ExcelToPy.inputs"
    if failure.endswith("_timeout"):
        return "180 s timeout"
    if failure == "no_artifact":
        return "Unsupported function"
    text = Path(f"logs/{name}-{i}-{failure}.log").read_text(errors="replace")
    if name == "afc":
        return text.splitlines()[0].split('"main" ')[1].split(":")[0].split("$")[-1].split(".")[-1]
    if name == "excel_to_code":
        return "NoMethodError" if "NoMethodError" in text else "No Ruby model"
    if name == "codcel":
        match = re.search(r"error\[(\w+)\]", text)
        return match[1] if match else "Cargo build error"
    if name in ("rust", "project"):
        return text.splitlines()[-1].split(": ", 1)[-1].split(";")[0]
    if name == "pycel" and "not implemented." in text:
        return "Unsupported: " + re.findall(r"Function (\w+) is not implemented", text)[-1]
    last = text.splitlines()[-1]
    if last == "ValueError: No formulas":
        return "NoFormulas"
    if name == "modelwright" and last.startswith("NotImplementedError: "):
        return last.split()[-1]
    return last.split(":")[0].split(".")[-1]


def freeze():
    samples = []
    for i, book in enumerate(read_books(), 1):
        if not book["checked"]:
            continue
        runs = {}
        for name in [*book["engines"], "rust"]:
            file = f"{name}-{i}.json"
            initial = json.loads((Path("runs") / file).read_bytes())
            checked = Path("verified") / file
            if "correct" in initial:
                assert checked.exists(), file
            run = json.loads(checked.read_bytes()) if checked.exists() else initial
            if "correct" in initial:
                assert initial["correct"] == run["correct"], file
            if "failure" in run:
                run["reason"] = reason(name, i, run)
            runs[name] = run
        samples.append({"input_sha256": book["input_sha256"], "engines": runs})
    return {"environment": "Intel Core Ultra 7 265KF · WSL Ubuntu 24.04 · Python 3.12.3 · Rust 1.101.0 · Java 8 · Ruby 3.2.3",
            "samples": samples}


if __name__ == "__main__":
    Path("results.json").write_text(json.dumps(freeze(), indent=2, allow_nan=False) + "\n")
