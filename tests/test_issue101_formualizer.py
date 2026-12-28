from contextlib import closing
import json
import os
from pathlib import Path
import sys
from types import SimpleNamespace

from openpyxl import Workbook
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
try:
    from tools.research.issue93 import formualizer_engine as adapter
    from tools.research.issue93.engines import child
    from tools.research.issue93.fixture import WORKBOOK, create_workbook, make_workload, write_json
    from tools.research.issue93.reconcile import compare, expected_rows
    from tools.research.samples24 import benchmark as matrix
    from tools.research.samples24 import reference
finally:
    sys.path.pop(0)


def test_batch_write_and_ordered_read():
    calls = []

    class WorkbookProbe:
        def set_values(self, sheet, row, col, values):
            calls.append((sheet, row, col, values))

        def evaluate_all(self):
            calls.append("all")

        def get_value(self, sheet, row, col):
            calls.append((sheet, row, col))
            return {2: "", 3: None, 4: True}[col]

        def evaluate_cells(self, targets):
            calls.append(targets)
            return [True, None, ""]

        @property
        def sheet_names(self):
            calls.append("sheets")
            return ["Results"]

    edits = [(("Inputs", 2, 1), 12), (("Inputs", 3, 1), False)]
    targets = {"yes": ("Results", 1, 4), "blank": ("Results", 1, 3), "empty": ("Results", 1, 2)}
    for mode in adapter.MODES:
        calls.clear()
        values, phases = adapter.evaluate(WorkbookProbe(), mode, targets, edits)
        assert list(values.items()) == [("yes", True), ("blank", None), ("empty", "")]
        assert calls[0] == ("Inputs", 2, 1, [[12], [False]])
        assert phases["sheet_names_calls"] == 1
        expected_calls = (["all", targets["yes"], targets["blank"], "sheets", targets["empty"]]
                          if mode == "full" else [list(targets.values()), "sheets"])
        assert calls[1:] == expected_calls
    calls.clear()
    with pytest.raises(NotImplementedError, match="contiguous"):
        adapter.evaluate(WorkbookProbe(), "full", targets, [edits[0], (("Inputs", 4, 1), 7)])
    assert not calls


def test_missing_target_is_distinct_from_a_returned_blank():
    workbook = SimpleNamespace(evaluate_cells=lambda targets: [None])
    targets = {"first": ("Inputs", 1, 1), "second": ("Inputs", 1, 2)}
    with pytest.raises(adapter.MissingTargets, match="1 values for 2 targets"):
        adapter.evaluate(workbook, "targets", targets)
    expected = dict.fromkeys(("blank", "missing", "failed", "wrong", "unsupported", "valid"), 1)
    received = {"blank": None, "failed": None, "wrong": True, "unsupported": {"excel_error": "#N/IMPL!"},
                "valid": 1}
    assert matrix.outcome(expected, received, received, ["failed"]) == {
        "correct": 1, "missing": 2, "blank_or_unresolved": 1, "unsupported": 1, "invalid": 0, "mismatch": 1,
    }


def test_matrix_rejects_resuming_with_another_mode(monkeypatch, tmp_path):
    work = tmp_path / "1"
    work.mkdir()
    (work / "formualizer.stats").write_text('{"formualizer_mode": "full"}')
    monkeypatch.setattr(matrix, "ENGINES", ("formualizer",))
    monkeypatch.setattr(matrix, "sources", lambda: [{}])
    monkeypatch.setattr(matrix, "uncached", lambda row, work: work / "input.xlsx")
    with pytest.raises(ValueError, match="different or unrecorded mode"):
        matrix.run(tmp_path, sys.executable, "targets")


@pytest.mark.parametrize("engine", ["pycel", "project"])
def test_matrix_maintenance_classifies_each_read(engine, monkeypatch, tmp_path):
    path = tmp_path / "input" / "model.xlsx"
    good, unread, source = "Data!B2", "Data!D3", "Data!A1"
    write_json(tmp_path / "targets.json", [good, unread])
    write_json(tmp_path / "base.json", {"cells": {good: 3, unread: 8}, "inputs": {source: 1}})
    write_json(tmp_path / "edit.json", {"cells": {good: 9, unread: 8}})
    monkeypatch.setitem(matrix.EDITS, 5, (source, 2))
    monkeypatch.setattr(matrix, "setup", lambda engine: lambda path: SimpleNamespace(close=lambda: None))

    def evaluate(engine, model, path, targets, index, edit=None, *, mode, phases):
        phases["read_failures"] = [unread]
        return {good: 9 if edit == (source, 2) else 3, unread: None}

    monkeypatch.setattr(matrix, "evaluate", evaluate)
    monkeypatch.setattr(matrix, "replay", lambda *args: [{good: 3, unread: None}, {good: 9, unread: None},
                                                         {good: 3, unread: None}])
    result = matrix.worker(engine, path, 5, repeat=1)
    assert result["outcomes"]["missing"] == 1 and result["edit"] is False
    always_missing = int(engine == "pycel")
    for case in result["maintenance_outcomes"]:
        assert (case["correct"], case["missing"], case["blank_or_unresolved"]) == (
            1, always_missing, 1 - always_missing,
        )
    assert all(("read_failures" in phase) is (engine == "pycel") for phase in result["maintenance_phases"])


@pytest.mark.parametrize("engine", ["project", "formulas", "pycel"])
def test_matrix_maintenance_records_available_phases(engine, monkeypatch, tmp_path):
    path = tmp_path / "input" / "phase.xlsx"
    path.parent.mkdir()
    source, target = "Data!B1", "Data!C1"
    with closing(Workbook()) as workbook:
        workbook.active.title = "Data"
        workbook.active.append([2, 3, "=A1+B1"])
        workbook.save(path)
    write_json(tmp_path / "targets.json", [target])
    write_json(tmp_path / "base.json", {"cells": {target: 5}, "inputs": {source: 3}})
    write_json(tmp_path / "edit.json", {"cells": {target: 24}})
    source_key = matrix.key(path, source)
    if engine == "formulas":
        def setup(_engine):
            def calculate(inputs):
                output = SimpleNamespace(value={(0, 0): 2 + inputs.get(source_key, 3)})
                return {matrix.key(path, target): output}
            return lambda _path: SimpleNamespace(calculate=calculate, dsp=SimpleNamespace(data_nodes=[source_key]))
        monkeypatch.setattr(matrix, "setup", setup)
    elif engine == "pycel":
        def setup(_engine):
            def load(_path):
                model = SimpleNamespace(input=3)
                model.evaluate = lambda addr: model.input if addr == source else 2 + model.input
                model.set_value = lambda addr, value: setattr(model, "input", value)
                return model
            return load
        monkeypatch.setattr(matrix, "setup", setup)

    result = matrix.worker(engine, path, 1, repeat=1)
    assert result["edit"] is True
    phases = result["maintenance_phases"]
    assert [row["case"] for row in phases] == ["original", "edit", "restore"]
    duration_keys = {
        "project": ("input_prepare_seconds", "generated_compile_run_read_seconds"),
        "formulas": ("input_prepare_seconds", "compute_api_seconds", "read_seconds"),
        "pycel": ("input_registration_seconds", "edit_seconds", "evaluation_read_seconds"),
    }
    for row in phases:
        assert 0 <= sum(row[field] for field in duration_keys[engine]) <= row["caller_seconds"]
    if engine == "project":
        assert result["maintenance_plan_builds"] == 1 and result["maintenance_plan_prepare_seconds"] >= 0
        assert [row["generated_calls"] for row in phases] == [1, 1, 1]
        assert [row["plan_reused"] for row in phases] == [False, True, True]
    elif engine == "formulas":
        assert [row["calculate_calls"] for row in phases] == [1, 1, 1]
        assert result["maintenance_workbook_loads"] == 1
    else:
        assert [row["evaluate_calls"] for row in phases] == [1, 2, 2]
        assert [row["set_value_calls"] for row in phases] == [0, 1, 1]
        assert [row["input_registration_calls"] for row in phases] == [0, 1, 1]
        assert result["maintenance_workbook_loads"] == 1


def test_ordinary_name_errors_use_typed_comparison():
    name_error = {"excel_error": "#NAME?"}
    actual = {"Data!F2": name_error, "Data!F3": name_error}
    counts = matrix.outcome({"Data!F2": name_error, "Data!F3": 2}, actual, actual)
    assert (counts["correct"], counts["mismatch"], counts["unsupported"]) == (1, 1, 0)
    scoped = matrix.outcome({"Data!F2": name_error, "Data!F3": 2}, actual, actual, unrun_vba={"Data!F3"})
    assert (scoped["correct"], scoped["mismatch"], scoped["unsupported"]) == (1, 0, 1)


def test_probe_reports_binary_version_capability_and_rejection(monkeypatch, tmp_path):
    monkeypatch.setattr(adapter.platform, "system", lambda: "Windows")
    monkeypatch.setattr(adapter.platform, "machine", lambda: "arm64")
    with pytest.raises(adapter.Unavailable, match="No supported.*arm64"):
        adapter.probe()
    monkeypatch.setattr(adapter.platform, "machine", lambda: "AMD64")

    def absent(name):
        raise adapter.PackageNotFoundError(name)

    monkeypatch.setattr(adapter, "version", absent)
    with pytest.raises(adapter.PinUnavailable, match="not installed"):
        adapter.probe()
    monkeypatch.setattr(adapter, "version", lambda name: "0.17.0")
    with pytest.raises(adapter.PinUnavailable, match="found 0.17.0"):
        adapter.probe()
    monkeypatch.setattr(adapter, "version", lambda name: adapter.PIN)
    monkeypatch.setattr(adapter, "import_module", lambda name: SimpleNamespace(Workbook=object))
    with pytest.raises(adapter.Unavailable, match="missing native members"):
        adapter.probe()

    def reject(path, *, backend):
        assert backend == "native"
        raise OSError("invalid workbook container")

    with pytest.raises(adapter.Rejected, match="invalid workbook container"):
        adapter.load(SimpleNamespace(from_path=reject), tmp_path / "bad.xlsx")


@pytest.fixture
def live_wheel():
    if os.getenv("EXCEL_TO_ACT_TEST_FORMUALIZER") != "1":
        pytest.skip("set EXCEL_TO_ACT_TEST_FORMUALIZER=1 with the pinned binary wheel installed")
    return adapter.probe()


@pytest.mark.parametrize("mode", ["full", "targets"])
def test_issue93_live(live_wheel, mode, tmp_path):
    path = tmp_path / WORKBOOK
    create_workbook(path)
    write_json(tmp_path / "workload.json", make_workload(path))
    child("formualizer", tmp_path, tmp_path, mode)
    sample = json.loads((tmp_path / "sample.json").read_bytes())
    assert sample["status"] == "complete", sample.get("reason")
    comparison = compare(sample["rows"], expected_rows())
    assert comparison["cases"]["pass"] == 5, comparison
    assert comparison["targets_compared"] == 30
    assert [case["set_values_calls"] for case in sample["per_case_timing"]] == [1] * 5
    assert [case["sheet_names_calls"] for case in sample["per_case_timing"]] == [0] * 5


@pytest.mark.parametrize("mode", ["full", "targets"])
def test_native_result_keeps_real_blank_and_omits_absent_sheet(live_wheel, mode, tmp_path):
    path = tmp_path / WORKBOOK
    create_workbook(path)
    book = adapter.load(live_wheel, path)
    targets = {"blank": ("Model", 100, 11), "absent": ("NoSuchSheet", 2, 2), "number": ("Model", 3, 4)}
    values, _ = adapter.evaluate(book, mode, targets)
    assert list(values.items()) == [("blank", None), ("number", 20)]


@pytest.mark.parametrize("mode", ["full", "targets"])
def test_native_sample4_keeps_unsupported_vba_observations(live_wheel, mode, tmp_path):
    sample = reference.sources()[3]
    reference.capture(4, sample, tmp_path)
    path = matrix.uncached(sample, tmp_path)
    actual = matrix.worker("formualizer", path, 4, mode, repeat=1)
    assert (actual["correct"], actual["checked"], actual["returned"]) == (8, 16, 16)
    assert (actual["outcomes"]["unsupported"], actual["outcomes"]["mismatch"]) == (8, 0)
    assert actual["vba_results"] == {f"Data!F{i}": {"excel_error": "#NAME?"} for i in range(2, 10)}


def write_independent_model(path, charge):
    with closing(Workbook()) as book:
        inputs = book.active
        inputs.title = "Volume"
        inputs.append([3, charge])
        results = book.create_sheet("Quarterly report")
        results.append(["=Volume!A1*Volume!B1-SUM(1,2)", '=IF(A1>0,"",NA())', "=A1>0", '="#N/A"'])
        book.save(path)


@pytest.mark.parametrize("mode", ["full", "targets"])
def test_independent_workbook_isolation_source_change_and_failed_edit(live_wheel, mode, tmp_path):
    from tools.research.issue93.engines import normalize

    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    write_independent_model(a, 5)
    write_independent_model(b, 2)
    first, second = adapter.load(live_wheel, a), adapter.load(live_wheel, b)
    targets = {key: adapter.position(f"Quarterly report!{key}1") for key in "EBDCA"}

    def results(book, edits=()):
        values, _ = adapter.evaluate(book, mode, targets, edits)
        return [normalize(value, "formualizer") for value in values.values()]

    volume = ("Volume", 1, 1)
    original = results(first)
    changed = results(second, [(volume, 1)])
    assert original == [None, "", "#N/A", True, 12] and original[3] is True
    assert changed == [None, {"excel_error": "#N/A"}, "#N/A", False, -1] and changed[3] is False
    with pytest.raises((TypeError, ValueError)):
        results(first, [(volume, 99), (("Volume", 1, 2), object())])
    assert results(first)[-1] == 12
    assert results(first, [(volume, 2)]) == [None, "", "#N/A", True, 7]
    assert results(second)[-1] == -1
    write_independent_model(a, 11)
    assert results(adapter.load(live_wheel, a))[-1] == 30
    assert results(first)[-1] == 7
