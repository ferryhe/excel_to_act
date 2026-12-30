"""Standalone selector batches preserve guarded reads and ordered device dependencies."""

from hashlib import sha256
import json
import os
from pathlib import Path
import subprocess
from struct import pack
import sys

from openpyxl import Workbook
import pytest

from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid


def _build(tmp_path, formula="=SUMPRODUCT(B1:B2,C1:C2,D1:D2)"):
    book = Workbook()
    sheet = book.active
    sheet.append([1, "=A1+1", 2, 3, "=INDEX(C1:D2,1,A1)", "=ROUND(IF(A1=1,1.005,-1.005),2)"])
    sheet.append([None, "=B1*F1", 5, 7])
    sheet["X1"] = sheet["Y1"] = 1e200
    sheet["G1"] = formula
    sheet["H1"] = "=IF(A1=1,G1,G1+INDEX(C1:C2,A1-1))"
    sheet["I1"] = "=SUM(G1:H1)"
    source = tmp_path / "input.xlsx"
    book.save(source)
    book.close()
    output = tmp_path / "generated"
    write_selector_hybrid(source, output, "Sheet!A1", [f"Sheet!{c}1" for c in "EFGHI"], 1, 2)
    source.unlink()
    return output


def _isolated(bundle, code, *, cuda=False):
    prelude = "import sys, json\nsys.path.insert(0, '.')\nimport batch\n"
    subprocess.run([sys.executable, "-I", "-B", *([] if cuda else ["-S"]), "-c", prelude + code],
                   cwd=bundle, check=True, timeout=30)


def test_standalone_cpu_and_absent_cuda(tmp_path):
    bundle = _build(tmp_path)
    _isolated(bundle, """
with batch.SelectorModel() as runner:
    expected = [[2, 1.01, 82.7, 82.7, 165.4], [3, -1.01, -88.05, -86.05, -174.1]]
    for mode in ('auto', 'cpu'):
        actual = runner.run([1, 2, 1], mode)
        assert all(abs(x-y)<1e-9 for a,b in zip(actual, expected+expected[:1], strict=True)
                   for x,y in zip(a,b,strict=True))
        assert runner.stats['device'] == 'cpu'
        assert 'cuda.bindings.driver' not in sys.modules
    for bad in ([0], [3], [True], [2, 1.5], [], [1, '2']):
        try:
            runner.run(bad)
        except ValueError:
            pass
        else:
            raise AssertionError(bad)
    try:
        runner.run([1, 2], 'require-device')
    except RuntimeError as exc:
        assert 'CUDA' in str(exc)
    else:
        raise AssertionError('CUDA was required')
""")


def test_cli_execution_fingerprints_written_rows(tmp_path):
    bundle = _build(tmp_path)
    stats = tmp_path / "stats.json"
    output = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "auto", stats],
                                     input=b"1\n2\n1\n", cwd=bundle)
    rows = [json.loads(line) for line in output.splitlines()]
    digest = sha256(b"".join(pack("=5d", *row) for row in rows)).hexdigest()
    assert json.loads(stats.read_bytes())["output_sha256"] == digest


def test_device_values_reach_every_assigned_output(tmp_path):
    bundle = _build(tmp_path)
    plan = json.loads((bundle / "plan.json").read_bytes())
    assert plan["device_targets"] == [2, 3, 4]
    assert plan["workspace_bytes"] == 8 * (plan["cpu_steps"] + plan["device_steps"]) * plan["tile"]
    _isolated(bundle, """
from array import array
class Fake:
    def execute(self, group, packed, stats):
        assert group['lanes'] == 2 and group['members'] == 8
        stats['synchronized_round_trips'] += 1
        return array('d', [11, 12, 13, 0, 21, 22, 23, 0])
    def close(self):
        pass
batch._Device = Fake
with batch.SelectorModel() as runner:
    assert runner.run([2, 1], 'require-device') == [[3, -1.01, 11, 12, 13], [2, 1.01, 21, 22, 23]]
    assert runner.stats['device_targets'] == [2, 3, 4]
""")


@pytest.mark.skipif(not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA")
def test_device_guarded_recurrence_and_reuse(tmp_path):
    _isolated(_build(tmp_path), """
with batch.SelectorModel() as runner:
    for order in ([1, 2, 1, 2], [2, 1, 2]):
        expected = runner.run(order, 'cpu')
        actual = runner.run(order, 'require-device')
        assert all(abs(x-y)<1e-9 for a,b in zip(actual,expected,strict=True)
                   for x,y in zip(a,b,strict=True))
        assert runner.stats['kernel_count'] == runner.stats['synchronized_round_trips'] == 1
        assert runner.stats['device_targets'] == [2, 3, 4]
    assert runner.stats['compile_ns'] == runner.stats['module_load_ns'] == 0
    count = runner.plan['tile']
    sequence = ([2, 1] * count)[:count+1]
    actual = runner.run(sequence, 'require-device')
    assert len(actual) == count + 1 and actual[-1] == actual[0]
    assert runner.stats['kernel_count'] == runner.stats['synchronized_round_trips'] == 2
    assert runner.stats['reserved_peak_bytes'] == runner.plan['workspace_bytes'] + runner.device.reserved
""", cuda=True)


@pytest.mark.skipif(not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA")
@pytest.mark.parametrize("bad", ["1/(A1-1)", "INDEX(C1:C2,A1-1)", "MOD(2,A1-1)", "(-2)^0.5",
                                 "SUMPRODUCT(X1:X1,A1:A1,Y1:Y1)"])
def test_active_device_errors_are_not_hidden_by_min(tmp_path, bad):
    bundle = _build(tmp_path, f"=IF(A1=2,MOD(4,-3),MIN(3,{bad}))")
    _isolated(bundle, """
with batch.SelectorModel() as runner:
    assert runner.run([2], 'require-device')[0][2] == -2
    try:
        runner.run([2, 1], 'require-device')
    except ValueError as exc:
        assert 'CUDA selector calculation failed' in str(exc)
        assert runner.stats['device_targets'] == []
    else:
        raise AssertionError('active error suppressed')
""", cuda=True)


def test_stale_constants_are_rejected(tmp_path):
    bundle = _build(tmp_path)
    (bundle / "constants.json").write_text("[]")
    _isolated(bundle, """
try:
    batch.SelectorModel()
except ValueError as exc:
    assert 'constants.json differs' in str(exc)
else:
    raise AssertionError('accepted constants from another export')
""")


def test_cpu_only_plan_has_no_device_score(tmp_path):
    book = Workbook()
    book.active.append([1, "=ROUND(A1/3,2)"])
    source = tmp_path / "source.xlsx"
    book.save(source)
    book.close()
    bundle = tmp_path / "bundle"
    write_selector_hybrid(source, bundle, "Sheet!A1", ["Sheet!B1"], 1, 2)
    _isolated(bundle, """
with batch.SelectorModel() as runner:
    assert runner.run([2, 1]) == [[0.67], [0.33]]
    assert runner.stats['reason'] == 'no_device_targets'
    try:
        runner.run([1], 'require-device')
    except RuntimeError as exc:
        assert 'no_device_targets' in str(exc)
    else:
        raise AssertionError('pure CPU plan accepted')
""")


@pytest.mark.parametrize("defect", ["missing", "misordered", "nan", "swapped", "wrong_reference"])
def test_reconciliation_rejects_invalid_rows(monkeypatch, defect):
    np = pytest.importorskip("numpy")
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.samples24.life10k.hybrid_replay import _check

    reference = np.arange(50, dtype=float).reshape(2, 25)
    native = np.column_stack(([1, 2], [1, 1], reference))
    actual = native.copy()
    if defect == "missing":
        actual = actual[:1]
    elif defect == "misordered":
        actual = actual[::-1]
    elif defect == "nan":
        actual[1, -1] = float("nan")
    elif defect == "swapped":
        actual[:, [2, 3]] = actual[:, [3, 2]]
    else:
        reference = reference[::-1]
    with pytest.raises(ValueError):
        _check(actual, [1, 2], reference, native)


@pytest.mark.parametrize("defect", ["round", "rows", "order", "reference", "native", "template", "rust_source",
                                   "device", "targets", "sync", "timing", "bytes", "median", "warm", "changed",
                                   "workspace", "local", "reserve", "reuse_output"])
def test_approved_rounds_are_individually_checked(monkeypatch, defect):
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.samples24.life10k import hybrid_replay as replay

    data = json.loads((replay.HERE / "hybrid-results.json").read_bytes())
    replay.validate(data)
    hybrid = data["engines"]["hybrid"]
    row = hybrid["rounds"][-1]
    execution = row["execution"]
    invalid = {
        "round": (row, "trial", 5), "rows": (row, "rows", 29999), "order": (row, "order_sha256", "0"*64),
        "reference": (data["base"], "reference_sha256", "0"*64), "native": (data["base"], "excel_sha256", "0"*64),
        "template": (data["base"]["plan"], "source_sha256", "0"*64),
        "rust_source": (data["engines"]["rust"], "generated_sha256", "0"*64),
        "device": (execution, "device", "cpu"), "targets": (execution, "device_targets", []),
        "sync": (execution, "synchronized_round_trips", 0), "timing": (execution, "kernel_sync_ns", 0),
        "bytes": (execution, "host_to_device_bytes", 0), "median": (hybrid, "seconds", 0.001),
        "warm": (data["probes"]["reuse"][1]["execution"], "compile_ns", 123),
        "changed": (data["probes"]["changed"], "checked", 0),
        "workspace": (data["probes"]["reuse"][0]["execution"], "workspace_bytes", 0),
        "local": (data["probes"]["reuse"][0]["execution"], "local_bytes_per_thread", 23320),
        "reserve": (execution, "reserved_peak_bytes", 1),
        "reuse_output": (data["probes"]["reuse"][1]["execution"], "output_sha256", row["output_sha256"]),
    }
    record, key, value = invalid[defect]
    record[key] = value
    with pytest.raises(ValueError):
        replay.validate(data)


def test_cuda_evidence_rejects_actual_cpu_output(monkeypatch):
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.samples24.life10k import hybrid_replay as replay

    data = json.loads((replay.HERE / "hybrid-results.json").read_bytes())
    replay.validate(data)
    cpu = data["probes"]["full_cpu"]
    row = data["engines"]["hybrid"]["rounds"][-1]
    assert row["output_sha256"] != cpu["output_sha256"]
    for key in ("rows", "checked", "maximum", "excel_maximum", "order_sha256", "output_sha256"):
        row[key] = cpu[key]
    with pytest.raises(ValueError, match="execution output"):
        replay.validate(data)


def test_capture_checks_execution_digest_independently(monkeypatch):
    np = pytest.importorskip("numpy")
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.samples24.life10k.hybrid_replay import _check

    native = np.ones((1, 27))
    receipt = {"output_sha256": sha256(native.tobytes()).hexdigest()}
    _check(native, [1], native[:, 2:], native, execution=receipt)
    other = native.copy()
    other[0, -1] += 1e-10
    with pytest.raises(ValueError, match="execution output"):
        _check(other, [1], native[:, 2:], native, execution=receipt)


def test_native_capture_rejects_worktree_before_opening_workbooks(tmp_path, monkeypatch):
    root = Path(__file__).resolve().parents[1]
    monkeypatch.syspath_prepend(str(root))
    from tools.research.samples24.life10k.verify import verify

    (tmp_path / ".git").mkdir()
    monkeypatch.chdir(tmp_path)
    with pytest.raises(ValueError, match="outside Git worktrees"):
        verify(Path("batch.xlsx"), Path("upstream"), Path("template.xlsx"), Path("capture"))
    assert not (tmp_path / "capture").exists()
