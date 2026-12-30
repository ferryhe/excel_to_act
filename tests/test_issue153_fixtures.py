from copy import deepcopy
import json

import pytest

from tools.research.issue153.fixtures import (
    B_COLUMNS, B_TARGETS, C_TARGETS, b_reference, c_reference, prepare,
)
from tools.research.issue153.protocol import Difference, compare_selector, select_policies


def test_cross_scenario_sample_keeps_same_policies():
    assert list(select_policies(10_000, 3, 1_000)) == [
        scenario * 10_000 + policy
        for scenario in range(3)
        for policy in range(1, 1001)
    ]


def test_public_inputs_and_expected_results(tmp_path):
    root = tmp_path / "data"
    manifest = prepare(root)
    assert [manifest[case]["contract"]["kind"] for case in ("A", "B", "C")] == [
        "modular", "selector", "selector",
    ]
    assert manifest["B"]["contract"]["columns"] == list(B_COLUMNS)
    assert manifest["B"]["contract"]["targets"] == list(B_TARGETS)
    assert manifest["C"]["contract"]["targets"] == list(C_TARGETS)
    assert len(b_reference(1)) == 27 and list(b_reference(7)[:2]) == [1, 3]
    assert c_reference(4) == [4, 64, 48, 168, 8, 176]
    rows = [json.loads(line) for line in (root / "A/reference.jsonl").read_bytes().splitlines()]
    assert len(rows[0]["cells"]) == 1566 and rows[0]["branch_hits"]
    assert rows[0]["cells"] == rows[-1]["cells"]
    assert any(row["cells"]["main!L12"] == {"excel_error": "#DIV/0!"} for row in rows)


@pytest.mark.parametrize(("fault", "expected"), [
    ("order", "policy_id"), ("repeat", "policy_id"), ("short", "rows"),
    ("columns", "columns"), ("missing_column", "metric"), ("nonfinite", "metric"),
    ("writeback", "metric"),
])
def test_selector_first_difference(fault, expected):
    contract = {"columns": list(B_COLUMNS), "targets": list(B_TARGETS), "kind": "selector",
                "id_columns": 2, "policies": 3, "scenarios": 3, "tolerance": 1e-6}
    order = [1, 3, 1, 7]
    reference = [list(b_reference(n)) for n in order]
    actual = deepcopy(reference)
    columns = list(B_COLUMNS)
    if fault == "order":
        actual[0], actual[1] = actual[1], actual[0]
    elif fault == "repeat":
        actual[1] = actual[0]
    elif fault == "short":
        actual.pop()
    elif fault == "columns":
        columns[0:2] = columns[1::-1]
    elif fault == "missing_column":
        actual[0].pop()
    elif fault == "nonfinite":
        actual[2][4] = float("inf")
    elif fault == "writeback":
        actual[1][3] = actual[-1][3]
    with pytest.raises(Difference, match=expected) as failure:
        compare_selector(actual, reference, order, contract, columns)
    assert failure.value.detail["position"] >= 0


def test_selector_allows_requested_duplicate_and_uses_absolute_error():
    contract = {"columns": list(B_COLUMNS), "targets": list(B_TARGETS), "kind": "selector",
                "id_columns": 2, "policies": 3, "scenarios": 3, "tolerance": 1e-6}
    order = [1, 3, 1, 7]
    reference = [list(b_reference(n)) for n in order]
    actual = deepcopy(reference)
    actual[1][5] += 0.99e-6
    assert compare_selector(actual, reference, order, contract, B_COLUMNS)["checked"] == 100
    actual[1][5] += 0.02e-6
    with pytest.raises(Difference) as failure:
        compare_selector(actual, reference, order, contract, B_COLUMNS)
    assert failure.value.detail["position"] == 2
