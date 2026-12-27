"""Check the research-only replay in an isolated Windows-compatible process."""

from copy import deepcopy
import json
from math import isclose
from pathlib import Path
import subprocess
import sys


HERE = Path(__file__).resolve().parents[1] / "tools/research/issue71_cpu"


def test_period_batch_stays_within_the_synthetic_contract(tmp_path, monkeypatch):
    monkeypatch.syspath_prepend(str(HERE))
    from prepare import prepare

    root = tmp_path / "synthetic"
    prepare(root, with_excel=False)
    result = subprocess.run([sys.executable, "-I", "-B", "-S", str(Path(__file__).resolve()), str(root)],
                            capture_output=True, text=True, check=False, timeout=120)
    assert result.returncode == 0, result.stdout + result.stderr
    evidence = json.loads(result.stdout)
    assert evidence["mixed"]["period_cases"] == 1
    assert evidence["mixed"]["baseline_cases"] == 3
    assert evidence["numeric"]["period_cases"] == evidence["numeric"]["baseline_cases"] == 1
    assert evidence["numeric"]["fallback_error_code"] == "#DIV/0!"
    print(json.dumps(evidence, sort_keys=True))


def _probe(root):
    sys.path[:0] = [str(HERE), str(root / "generated/bundle")]
    import model
    from design import TOLERANCE, VERSION, canonical, digest
    from period_batch import _mapping, run_experiment
    from replay import requests

    def blocked(function, reason):
        try:
            function()
        except (ValueError, model.runtime.CalculationBlocked) as exc:
            assert reason in str(exc), exc
        else:
            raise AssertionError(f"Expected rejection: {reason}")

    def assert_evidence(actual, expected, path=()):
        if isinstance(expected, dict):
            assert isinstance(actual, dict) and list(actual) == list(expected), path
            for key in expected:
                assert_evidence(actual[key], expected[key], (*path, key))
        elif isinstance(expected, list):
            assert isinstance(actual, list) and len(actual) == len(expected), path
            for index, (left, right) in enumerate(zip(actual, expected, strict=True)):
                assert_evidence(left, right, (*path, index))
        else:
            # Python 3.12+ built-in sum can round differently from period-by-period addition.
            output_value = (len(path) == 3 and path[1] in {"cells", "targets"}) or (
                len(path) == 6 and path[1] == "calculated_variables" and path[3] == "demanded_values"
                and path[5] == "value"
            )
            if output_value and type(actual) in (int, float) and type(expected) in (int, float):
                assert isclose(actual, expected, abs_tol=TOLERANCE, rel_tol=TOLERANCE), (path, actual, expected)
            else:
                assert type(actual) is type(expected) and actual == expected, (path, actual, expected)

    path = root / "small.json"
    freeze = {"version": VERSION, "inputs": {"small.json": digest(path)}}
    inputs = requests(root, "small", freeze)
    baseline = model.run_batch(inputs, workers=1)
    assert baseline == [{"case_id": row["case_id"], **model.run_model(row["inputs"], row["external_data"])}
                        for row in inputs]
    evidence = {"workers": {}, "state_sequences": ["A-B-A", "reverse", "repeat"]}
    alternate = [inputs[0], inputs[1], {**inputs[0], "case_id": "repeat-A"}]
    for workers in (1, 2, 4):
        stats = {}
        assert_evidence(run_experiment(inputs, workers=workers, stats=stats), baseline)
        assert stats["period_cases"] == len(inputs) and not stats["fallback_reasons"]
        evidence["workers"][workers] = stats
        assert_evidence(run_experiment(alternate, workers=workers, stats={}), model.run_batch(alternate, workers=workers))
        assert_evidence(run_experiment(inputs[::-1], workers=workers, stats={}), baseline[::-1])
        assert_evidence(run_experiment(inputs, workers=workers, stats={}), baseline)

    # The original path receives resolved requests when an injected schedule cannot be used.
    first, second, third, fourth = (row["case_id"] for row in inputs)
    valid = {"axes": "PST", "operations": "static_numeric"}
    requirements = {first: {**valid, "case_dependencies": [fourth]}, second: {**valid, "axes": None},
                    third: {**valid, "operations": "dynamic_reference"}}
    stats = {}
    assert_evidence(run_experiment(inputs, workers=2, stats=stats, requirements=requirements), baseline)
    assert stats["fallback_reasons"] == {"cross_case_dependency": 1, "unconfirmed_axes": 1,
                                         "unsupported_operations": 1}
    evidence["mixed"] = stats

    errors = deepcopy(inputs[:2])
    errors[0]["inputs"]["discount_rate"]["values"][0] = -1
    stats = {}
    compared = run_experiment(errors, workers=1, stats=stats)
    assert_evidence(compared, model.run_batch(errors))
    assert compared[0]["cells"]["main!L12"] == {"excel_error": "#DIV/0!"}
    assert stats["fallback_reasons"] == {"unsupported_numeric_domain:discount_rate": 1}
    evidence["numeric"] = {**stats, "fallback_error_code": compared[0]["cells"]["main!L12"]["excel_error"]}

    invalid = deepcopy(inputs[:1])
    invalid[0]["inputs"]["term"]["values"] = 0
    for run in (lambda: model.run_batch(invalid), lambda: run_experiment(invalid, workers=1, stats={})):
        blocked(run, "outside its approved range")
    blocked(lambda: run_experiment(inputs[:1] * 2, workers=1, stats={}), "duplicate batch case ID")
    path.write_bytes(canonical({"version": "wrong", "requests": inputs}))
    blocked(lambda: requests(root, "small", freeze), "version differs")
    path.write_bytes(canonical({"version": VERSION, "requests": invalid}))
    blocked(lambda: requests(root, "small", freeze), "differs from the frozen synthetic requests")
    altered_freeze = {"version": VERSION, "inputs": {"small.json": digest(path)}}
    blocked(lambda: requests(root, "small", altered_freeze), "differs from the frozen synthetic requests")
    layout_path = root / "generated/bundle/input_layout.json"
    layout = json.loads(layout_path.read_bytes())
    layout["formula_cells"].pop(0)
    blocked(lambda: _mapping(layout), "formula mapping differs")
    layout_path.write_bytes(canonical(layout))
    for run in (lambda: model.run_batch(inputs), lambda: run_experiment(inputs, workers=1, stats={})):
        blocked(run, "bundle asset changed: input_layout.json")
    evidence["rejected"] = ["out of range", "duplicate case", "wrong replay version", "altered replay requests",
                            "missing formula mapping in both generated and experimental routes"]
    print(json.dumps(evidence))


if __name__ == "__main__":
    _probe(Path(sys.argv[1]))
