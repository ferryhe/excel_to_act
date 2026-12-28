import copy
import importlib
import os
from pathlib import Path
import sys

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools/research/issue90"))

from workload90 import case_id  # noqa: E402
from design import matrix  # noqa: E402
from results90 import reconcile_rows, save_rows  # noqa: E402
from reconcile import NAMES  # noqa: E402


def result(index, value):
    return {"case_id": case_id(index), "targets": [(name, value) for name in NAMES]}


def test_reconciliation_gates_order_coverage_types_and_error_codes(tmp_path):
    oracle = tmp_path / "oracle.jsonl.gz"
    rows = [result(0, 2.0), result(1, {"excel_error": "#DIV/0!"})]
    save_rows(oracle, rows)
    assert reconcile_rows(rows, 2, oracle)["targets"] == 12
    bad = [result(0, True), result(1, {"excel_error": "#NUM!"})]
    report = reconcile_rows(bad, 2, oracle)
    assert report["differences"] == 12
    assert report["first_difference"]["case_id"] == case_id(0)
    with pytest.raises(ValueError, match="Expected case"):
        reconcile_rows([rows[0], rows[0]], 2, oracle)
    with pytest.raises(ValueError, match="six ordered named targets"):
        reconcile_rows([rows[0], {"case_id": case_id(1), "targets": []}], 2, oracle)
    with pytest.raises(ValueError, match="every result"):
        reconcile_rows([rows[0]], 2, oracle)


@pytest.fixture
def rust_extension(monkeypatch):
    path = os.environ.get("ISSUE90_BINARIES")
    if not path:
        pytest.skip("Set ISSUE90_BINARIES to the optional release-build directory")
    monkeypatch.syspath_prepend(path)
    return importlib.import_module("_issue90_rust")


def test_pyo3_rebinds_inputs_on_every_call_and_preserves_order(rust_extension):
    rows = matrix("large", [(0.001, 0.002)] * 5)[:5]
    batch = rust_extension.Batch(2)
    first, work = batch.run_batch(rows)
    assert [row["case_id"] for row in first] == [request["case_id"] for request in rows]
    assert work["partitions"] == [2, 3]
    assert work["worker_pids"] == [os.getpid()]
    assert len({chunk["worker"] for chunk in work["chunks"]}) == 2
    assert work["request_reuses"] == 0
    assert [name for name, _ in first[0]["targets"]] == NAMES
    changed = copy.deepcopy(rows)
    changed[0]["inputs"]["face"]["values"] *= 2
    second, work_again = batch.run_batch(changed)
    assert set(row["worker"] for row in work_again["chunks"]) == set(row["worker"] for row in work["chunks"])
    assert dict(second[0]["targets"])["premium_per_policy"] == 2 * dict(first[0]["targets"])["premium_per_policy"]
    assert second[1:] == first[1:]
    assert batch.run_batch(rows)[0] == first


def test_pyo3_returns_an_excel_error_as_a_typed_target(rust_extension):
    rows = matrix("large", [(0.001, 0.002)] * 5)[:2]
    rows[0]["inputs"]["discount_rate"]["values"][0] = -1.0
    actual, _ = rust_extension.Batch(1).run_batch(rows)
    assert dict(actual[0]["targets"])["total_pv"] == {"excel_error": "#DIV/0!"}
    assert type(dict(actual[1]["targets"])["total_pv"]) is float


@pytest.mark.parametrize("mutate", [
    lambda rows: rows.append(rows[0]),
    lambda rows: rows[0]["inputs"]["mortality_rate"]["values"].pop(),
    lambda rows: rows[0]["inputs"]["face"].update(values=True),
    lambda rows: rows[0]["inputs"]["discount_rate"]["axes"][0]["keys"].reverse(),
    lambda rows: rows[0]["inputs"]["term"].update(values=120.5),
    lambda rows: rows[0]["inputs"]["age"].update(values=35.5),
    lambda rows: rows[0]["inputs"]["premium_rate"].update(values=float("inf")),
    lambda rows: rows[0].update(case_id=" "),
])
def test_pyo3_invalid_input_does_not_poison_retained_workers(rust_extension, mutate):
    requests = matrix("large", [(0.001, 0.002)] * 5)[:4]
    batch = rust_extension.Batch(2)
    expected, _ = batch.run_batch(requests)
    bad = copy.deepcopy(requests)
    mutate(bad)
    with pytest.raises(ValueError):
        batch.run_batch(bad)
    assert batch.run_batch(requests)[0] == expected
