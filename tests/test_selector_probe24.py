"""Execute current generated targets against the published references rechecked in #164."""

from collections import Counter
import json
import math
import os
import shutil
import subprocess
import sys

import pytest

from excel_to_act.steps.step4.selector_model import ROUND_PLACES_ERROR, write_selector_model
from tools.research.issue153.reliability import SELECTOR, TARGET, freeze
from tools.research.issue165.generate import generate
from tools.research.issue165.replay import compile_bundle


@pytest.mark.parametrize("suffix", ["py", "rs", "native"])
def test_current_24_programs(tmp_path, suffix):
    if suffix != "py" and shutil.which("rustc") is None:
        if os.environ.get("CI"):
            pytest.fail("the native 24-formula regression requires rustc in CI")
        pytest.skip("the native 24-formula regression requires rustc")
    root = tmp_path / "frozen"
    cases = freeze(root)["targets"]
    emit = generate if suffix == "native" else write_selector_model
    counts = Counter()
    for case in cases:
        name = case["case"]
        source = root / case["assets"]["recreated_workbook_path"]
        model = tmp_path / f"{name}.{suffix}"
        history = case["original_python"]
        expected = case["published_reference"]["raw"]
        if name == "B4":
            # Desktop Excel (#164) confirmed the hand result, not the old generated B3 alias.
            assert expected == [1, 64, 729]
            assert [row["raw"] for row in history["requests"]] == [1, 256, 6561]
        if history.get("classification") == "bind_rejection":
            with pytest.raises(ValueError) as failure:
                emit(source, model, SELECTOR, [TARGET], 1, 3)
            reason = ROUND_PLACES_ERROR if name == "F3" else history["raw"]
            assert str(failure.value) == f"{TARGET}: {reason}", name
            assert not model.exists()
            counts["rejected"] += 1
            continue
        emit(source, model, SELECTOR, [TARGET], 1, 3)
        command = [sys.executable, "-I", "-S", model]
        if suffix == "rs":
            binary = model.with_suffix(".exe")
            subprocess.run(
                ["rustc", "--edition=2021", "-Awarnings", "-O", model, "-o", binary], check=True
            )
            command = [binary]
        elif suffix == "native":
            binary = model.with_suffix(".exe")
            compile_bundle(model, binary, "rustc")
        for n, value in enumerate(expected, 1):
            if suffix == "native":
                request = tmp_path / f"{name}-{n}.txt"
                request.write_text(f"{n}\n", encoding="ascii")
                root_run = request.with_suffix("")
                command = [binary, "cpu", "full", root_run, "1", str(2**20), request]
            proc = subprocess.run(
                command, input=f"{n}\n", text=True, capture_output=True, timeout=10
            )
            if isinstance(value, dict):
                assert proc.returncode and not proc.stdout, (name, n)
                if suffix == "native":
                    assert (root_run / "1/failure.json").is_file()
                    assert not (root_run / "1/complete").exists()
                if name == "C2":
                    assert "#DIV/0!" in proc.stderr
                else:
                    assert name == "D3" and (
                        "INDEX" in proc.stderr or "assertion failed" in proc.stderr
                    )
                counts["error"] += 1
                continue
            assert not proc.returncode, (name, n, proc.stderr)
            output = (
                (root_run / "1/complete/rows.jsonl").read_bytes()
                if suffix == "native"
                else proc.stdout
            )
            (result,) = json.loads(output)
            assert type(result) in (int, float) and math.isclose(
                result, value, rel_tol=1e-9, abs_tol=1e-9
            ), (name, n, result, value)
            counts["match"] += 1
    assert counts == {"rejected": 8, "match": 46, "error": 2}
