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


@pytest.mark.parametrize("mode", ["cpu", pytest.param(
    "require-device", marks=pytest.mark.skipif(not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA"),
)])
def test_selector_hybrid_operator_errors_and_guards(tmp_path, mode):
    book = Workbook()
    ws = book.active
    ws.title = "Shifted"
    ws["D7"] = 1
    ws["E9"], ws["E10"] = 13, 13
    ws["F9"], ws["F10"] = 21, 45
    ws["J9"] = "=D7^2^3"
    ws["J10"] = "=IF(D7=2,INDEX(E9:E10,2),INDEX(E9:E10,1))"
    ws["J11"] = "=IF(D7=2,INDEX(F9:F10,2),INDEX(F9:F10,1))"
    ws["J12"] = "=IF(D7=2,7,(D7-2)^0)"
    ws["J13"] = "=IF(D7=2,7,(D7-2)^-1)"
    ws["J14"] = "=MIN(3,(D7-2)^0)"
    ws["J15"] = "=(D7-2)^2"
    ws["J16"] = "=IF(D7=1,7,(D7-2)^(1/2))"
    source = tmp_path / "shifted.xlsx"
    bundle, active = tmp_path / "bundle", tmp_path / "active"
    book.save(source)
    book.close()
    outputs = [f"Shifted!J{i}" for i in (9, 10, 11, 12, 13, 15, 16)]
    write_selector_hybrid(source, bundle, "Shifted!D7", outputs, 1, 3)
    write_selector_hybrid(source, active, "Shifted!D7", ["Shifted!J14"], 1, 3)
    source.unlink()

    actual_device = mode == "require-device"
    _isolated(bundle, f"""
with batch.SelectorModel() as runner:
    assert runner.run([1, 2, 3, 1], {mode!r}) == [
        [1, 13, 21, 1, -1, 1, 7], [64, 13, 45, 7, 7, 0, 0],
        [729, 13, 21, 1, 1, 1, 1], [1, 13, 21, 1, -1, 1, 7],
    ]
    assert runner.stats['device'] == {'cuda' if actual_device else 'cpu'!r}
""", cuda=actual_device)
    _isolated(active, f"""
with batch.SelectorModel() as runner:
    try:
        runner.run([2], {mode!r})
    except ValueError as exc:
        assert 'Shifted!J14: ^ #NUM!' in str(exc)
    else:
        raise AssertionError('activity error was swallowed')
""", cuda=actual_device)


def test_old_selector_plan_is_rejected_after_operator_change(tmp_path):
    bundle = _build(tmp_path)
    plan_path = bundle / "plan.json"
    plan = json.loads(plan_path.read_bytes())
    plan.pop("operator_semantics_version")
    plan_path.write_text(json.dumps(plan), encoding="utf-8")
    _isolated(bundle, """
try:
    batch.SelectorModel()
except ValueError as exc:
    assert 'operator semantics' in str(exc)
else:
    raise AssertionError('accepted a stale selector plan')
""")


def test_archived_hybrid_evidence_cannot_certify_current_generator():
    from tools.research.samples24.life10k import hybrid_replay

    recorded = json.loads((hybrid_replay.HERE / "hybrid-results.json").read_bytes())
    hybrid_replay.validate(recorded)
    with pytest.raises(ValueError, match="wrong workload, generator or environment"):
        hybrid_replay.validate(recorded, require_current=True)


@pytest.mark.parametrize("mode", ["cpu", pytest.param(
    "require-device", marks=pytest.mark.skipif(not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA"),
)])
def test_hybrid_reports_first_error_across_device_host_and_input_rows(tmp_path, mode):
    source = tmp_path / "hybrid-error-order.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["D7"] = 1
    sheet["E7"] = "=(D7-2)^0"
    sheet["F7"] = "=ROUND(1/(D7-2),2)"
    sheet["E8"] = "=(D7-1)^0"
    sheet["E9"] = "=1/(D7-2)"
    sheet["F8"] = "=(D7-2)^0+E9"
    book.save(source)
    book.close()

    for targets, expected, error in (
        (("E7", "F7"), [1, -1], "Sheet!E7: ^ #NUM!"),
        (("F7", "E7"), [-1, 1], "Sheet!F7: / #DIV/0!"),
        (("F8", "F7"), [0, -1], "Sheet!F8: ^ #NUM!"),
    ):
        bundle = tmp_path / "-".join(targets)
        write_selector_hybrid(source, bundle, "Sheet!D7", [f"Sheet!{a}" for a in targets], 1, 3)
        actual_device = mode == "require-device"
        _isolated(bundle, f"""
with batch.SelectorModel() as runner:
    assert runner.run([1], {mode!r}) == [{expected!r}]
    assert runner.stats['device'] == {'cuda' if actual_device else 'cpu'!r}
    try:
        runner.run([1, 2], {mode!r})
    except (ValueError, ZeroDivisionError) as exc:
        assert {error!r} in str(exc), str(exc)
    else:
        raise AssertionError('active error was swallowed')
""", cuda=actual_device)

    bundle = tmp_path / "input-order"
    write_selector_hybrid(source, bundle, "Sheet!D7", ["Sheet!E8", "Sheet!F7"], 1, 3)
    _isolated(bundle, f"""
with batch.SelectorModel() as runner:
    try:
        runner.run([1, 2], {mode!r})
    except (ValueError, ZeroDivisionError) as exc:
        assert 'Sheet!E8: ^ #NUM!' in str(exc), str(exc)
    else:
        raise AssertionError('earlier request error was swallowed')
""", cuda=actual_device)


@pytest.mark.parametrize("mode", ["cpu", pytest.param(
    "require-device", marks=pytest.mark.skipif(not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA"),
)])
def test_folded_constants_do_not_expand_per_request_device_inputs(tmp_path, mode):
    source = tmp_path / "fixed-device-inputs.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"] = 1
    sheet["B1"] = "=(1+3)^(2/2)"
    sheet["B2"] = "=(1+4)^(2/2)"
    sheet["C1"] = "=(1+6)^(2/2)"
    sheet["C3"] = "=C1"
    sheet["D1"] = "=A1*B1+B2+C3"
    sheet["A2"] = "=A1+1"
    sheet["D3"] = "=SUMPRODUCT(C3:C3,A2:A2)"
    sheet["D2"] = "=IF(A1=1,7,(A1-2)^0)"
    book.save(source)
    book.close()

    bundle = tmp_path / "generated"
    write_selector_hybrid(source, bundle, "Sheet!A1", ["Sheet!C3", "Sheet!D1", "Sheet!D2", "Sheet!D3"], 1, 3)
    source.unlink()
    plan = json.loads((bundle / "plan.json").read_bytes())
    assert plan["inputs"] == 1
    assert plan["device_targets"] == [1, 2, 3]
    assert "v[dst] = dot(" in (bundle / "kernel.cu").read_text()
    require_device = mode == "require-device"
    _isolated(bundle, f"""
with batch.SelectorModel() as runner:
    assert runner.run([1, 3], {mode!r}) == [[7, 16, 7, 14], [7, 24, 1, 28]]
    assert runner.stats['device'] == {'cuda' if require_device else 'cpu'!r}
    try:
        runner.run([2], {mode!r})
    except ValueError as exc:
        assert 'Sheet!D2: ^ #NUM!' in str(exc)
    else:
        raise AssertionError('active zero power was swallowed')
""", cuda=require_device)


@pytest.mark.parametrize("mode", ["cpu", pytest.param(
    "require-device", marks=pytest.mark.skipif(not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA"),
)])
def test_hybrid_locates_first_active_mod_error(tmp_path, mode):
    source = tmp_path / "mod-errors.xlsx"
    book = Workbook()
    ws = book.active
    ws["D7"] = 1
    ws["F7"] = "=MOD(7,D7-2)"
    ws["F8"] = "=IF(D7=2,7,MOD(7,D7-2))"
    ws["F10"] = "=MOD(7,D7-2)+(D7-2)^0"
    ws["F11"] = "=ROUND(IF(D7=2,1.005,-1.005),2)"
    ws["F12"] = "=D7/100"
    book.save(source)
    book.close()
    bundles = {}
    for address in ("F7", "F8", "F10"):
        bundle = tmp_path / address
        targets = ["Sheet!F8", "Sheet!F11", "Sheet!F12"] if address == "F8" else [f"Sheet!{address}"]
        write_selector_hybrid(source, bundle, "Sheet!D7", targets, 1, 4)
        bundles[address] = bundle
    source.unlink()
    device = mode == "require-device"
    _isolated(bundles["F8"], f"""
with batch.SelectorModel() as runner:
    assert runner.run([2, 4], {mode!r}) == [[7, 1.01, 0.02], [1, -1.01, 0.04]]
    assert runner.stats['device'] == {'cuda' if device else 'cpu'!r}
""", cuda=device)
    for address in ("F7", "F10"):
        _isolated(bundles[address], f"""
with batch.SelectorModel() as runner:
    try:
        runner.run([2], {mode!r})
    except (ValueError, ZeroDivisionError) as exc:
        assert 'Sheet!{address}: MOD #DIV/0!' in str(exc), str(exc)
    else:
        raise AssertionError('active remainder error was swallowed')
""", cuda=device)


@pytest.mark.parametrize("with_numpy", [False, True])
def test_column_buffers_match_legacy_and_keep_first_failed_lane(tmp_path, with_numpy):
    if with_numpy:
        pytest.importorskip("numpy")
    _isolated(_build(tmp_path), """
from array import array
class Fake:
    def __init__(self):
        self.input_bytes = []
        self.fail = False
        self.fail_tail = False

    def execute(self, group, packed, stats):
        self.input_bytes.append(packed.tobytes())
        stats['synchronized_round_trips'] += 1
        first, second = [11, 12, 13, 0], [21, 22, 23, 0]
        values = [value for i in range(group['lanes']) for value in (second if i %% 2 else first)]
        if self.fail:
            values[0], values[7] = float('inf'), 1
        if self.fail_tail and group['lanes'] == 1:
            values[3] = 1
        return array('d', values + [0.] * (group['members'] - len(values)))

    def close(self):
        pass

batch._Device = Fake
with batch.SelectorModel() as runner:
    expected = runner.run([2, 1], 'require-device')
    with runner.batch(columns=True) as scope:
        assert scope.run([2, 1], 'require-device') == expected
        assert runner.device.input_bytes[0] == runner.device.input_bytes[1]
        assert runner.stats.get('column_buffers', False) is %r
        assert (runner.stats['writeback_rows'], runner.stats['writeback_cells']) == (2, 6)
        runner.device.fail = True
        try:
            scope.run([2, 1], 'require-device')
        except ValueError as exc:
            assert str(exc) == 'non-finite output'
        else:
            raise AssertionError('invalid row was accepted')
        assert (runner.stats['writeback_rows'], runner.stats['writeback_cells']) == (0, 0)
        runner.device.fail = False
        assert scope.run([2, 1], 'require-device') == expected

        tile = runner.plan['tile']
        selectors = [2, 1] * (tile // 2) + [2]
        assert scope.run(selectors, 'require-device') == expected * (tile // 2) + expected[:1]
        assert (runner.stats['writeback_rows'], runner.stats['writeback_cells']) == (tile+1, 3*(tile+1))
        runner.device.fail_tail = True
        try:
            scope.run(selectors, 'require-device')
        except ValueError as exc:
            assert 'CUDA selector calculation failed' in str(exc)
        else:
            raise AssertionError('failed tail was accepted')
        assert (runner.stats['writeback_rows'], runner.stats['writeback_cells']) == (tile, 3*tile)
        scope.run([2, 1], 'cpu')
        assert (runner.stats['writeback_rows'], runner.stats['writeback_cells']) == (0, 0)
""" % with_numpy, cuda=with_numpy)

@pytest.mark.parametrize("cuda", [False, pytest.param(True, marks=pytest.mark.skipif(
    not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA"))])
def test_explicit_device_layouts_use_current_period_bounds_and_order(tmp_path, cuda):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
    from tools.research.issue157.fixtures import TERMS, fixture

    source = tmp_path / "source.xlsx"
    args, declaration = fixture(source, loan=True, terms=(*TERMS[:-1], 1.5))
    proof = prepare_selector_evidence(source, *args, declaration)
    bundle = tmp_path / "layout"
    write_selector_hybrid(source, bundle, *args, evidence=proof, device_layouts=True)
    _isolated(bundle, f"""
from array import array
import math

class Fake:
    def __init__(self):
        self.modules = {{}}
        self.reserved = 0

    def layout_geometry(self):
        return 4, 8, 'simulated'

    def execute(self, group, packed, stats):
        layout = runner.plan['device_layouts']
        direct = runner.plan['device_targets']
        full = sum(g['end'] - g['start'] + 1 for g in layout['groups'])
        result = array('d')
        self.modules[group['kernel']] = True
        generation = group.get('generation')
        input_width = layout['inputs'] if generation else runner.plan['inputs']
        for lane in range(group['lanes']):
            start = group['cached'] + (2 if generation else 1) + lane * input_width
            n = int(packed[start])
            expected = batch.model.calculate(n)
            result.extend(expected[i] for i in direct)
            result.append(0)
            if generation:
                bounds = packed[start + runner.plan['inputs']:start + layout['inputs']]
                result.extend([generation,
                               full - sum(limit - g['start'] + 1 for limit, g in zip(bounds, layout['groups'], strict=True))])
        result.extend([math.nan] * (group['members'] - len(result)))
        if defect != 'no_sync':
            stats['synchronized_round_trips'] += 1
            stats['kernel_count'] += 1
        if defect is None:
            return result
        return {{'short': result[:-1], 'stale': array('d', [*result[:len(direct)+1],
                  generation-1, *result[len(direct)+2:]]),
                  'missing_value': array('d', [math.nan, *result[1:]])}}.get(defect, result)

    def close(self):
        pass

if not {cuda}:
    batch._Device = Fake

with batch.SelectorModel() as runner:
    requests = [14, 17, 8, 7] * 34 + [17, 8, 8, 24]
    baseline = runner.run(requests, 'cpu')
    useful = set()
    defect = None
    for layout in ('original', 'sorted', 'bounded', 'sorted-bounded', 'policy', 'combined'):
        actual = runner.run(requests, 'require-device', layout=layout)
        assert all(math.isclose(x, y, abs_tol=1e-8, rel_tol=0)
                   for row, reference in zip(actual, baseline, strict=True)
                   for x, y in zip(row, reference, strict=True))
        stats = runner.stats
        assert stats['device'] == 'cuda' and stats['device_rows'] == len(requests)
        assert stats['kernel_count'] == stats['synchronized_round_trips'] == 2
        assert stats['device_targets'] == runner.plan['device_targets']
        assert stats['unused_lanes'] >= 0 and stats['reordered_rows'] >= 0
        assert stats['unproved_group_requests'] == stats['period_groups']
        assert stats['dispatched_device_slots'] == runner.plan['device_steps'] * len(requests)
        if layout in ('sorted', 'sorted-bounded', 'combined'):
            assert stats['reordered_rows'] > 0
        if {cuda}:
            assert stats['cuda_event_ns'] > 0 and stats['device_buffer_reset_bytes'] > 0
            assert stats['device_sampled_peak_used_bytes'] >= stats['device_sampled_start_used_bytes']
        assert stats['omitted_group_periods'] > 0 if layout in ('bounded', 'sorted-bounded', 'combined') else stats['omitted_group_periods'] == 0
        assert stats['full_group_periods'] == stats['omitted_group_periods'] + stats['processed_group_periods']
        useful.add(stats['useful_group_periods'])
    assert len(useful) == 1 and next(iter(useful)) > 0

    assert runner.stats['reserved_peak_bytes'] == runner.device.reserved + runner.plan['workspace_bytes']
    assert runner.run([8, 17, 8], 'require-device') == [baseline[2], baseline[1], baseline[2]]
    assert runner.stats['reserved_peak_bytes'] == runner.device.reserved + 2 * runner.plan['workspace_bytes']
    runner.run([8, 17, 8], 'require-device', layout='bounded')
    assert runner.stats['reserved_peak_bytes'] == runner.device.reserved + 2 * runner.plan['workspace_bytes']

    for defect in ([] if {cuda} else ['no_sync', 'short', 'stale', 'missing_value']):
        try:
            runner.run(requests, 'require-device', layout='sorted-bounded')
        except (RuntimeError, ValueError) as exc:
            assert ('non-finite output' if defect == 'missing_value' else 'CUDA') in str(exc)
            assert runner.stats['device'] == 'cpu' and runner.stats['device_targets'] == []
        else:
            raise AssertionError(defect)
        defect = None
        assert runner.run([8, 17, 8], 'require-device', layout='sorted-bounded') == [baseline[2], baseline[1], baseline[2]]
""", cuda=cuda)


def test_explicit_layout_has_no_unverified_coordinates(tmp_path):
    source = tmp_path / "source.xlsx"
    book = Workbook()
    book.active.append([1, "=A1+1"])
    book.save(source)
    book.close()
    bundle = tmp_path / "layout"
    write_selector_hybrid(source, bundle, "Sheet!A1", ["Sheet!B1"], 1, 2, device_layouts=True)
    _isolated(bundle, """
class Missing:
    def __init__(self):
        raise batch._Unavailable('simulated absent card')

batch._Device = Missing
with batch.SelectorModel() as runner:
    assert not runner.plan['device_layouts']['groups']
    assert runner.plan['device_layouts']['coordinates'] is None
    try:
        runner.run([2, 1, 2], 'require-device', layout='combined')
    except RuntimeError as exc:
        assert 'cuda_unavailable' in str(exc)
    else:
        raise AssertionError('absent card accepted')
    assert runner.run([2, 1, 2], 'cpu') == [[3], [2], [3]]
""")



@pytest.mark.skipif(not os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"), reason="requires CUDA")
def test_cutoff_retains_late_error_and_original_error_precedence(tmp_path):
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
    from tools.research.issue157.fixtures import fixture

    source = tmp_path / "challenged.xlsx"
    args, declaration = fixture(source, challenge=True)
    proof = prepare_selector_evidence(source, *args, declaration)
    bundle = tmp_path / "layout"
    write_selector_hybrid(source, bundle, *args, evidence=proof, device_layouts=True)
    _isolated(bundle, """
with batch.SelectorModel() as runner:
    # Long valid lanes and two different late errors are interleaved across warps.
    for first, second, address in ((17, 19, 'H18'), (19, 17, 'H29')):
        requests = [14, first, 8, second] * 16
        try:
            runner.run(requests, 'require-device', layout='sorted-bounded')
        except ValueError as exc:
            assert address in str(exc), str(exc)
            assert runner.stats['kernel_count'] == runner.stats['synchronized_round_trips'] == 1
            assert runner.stats['device_targets'] == []
        else:
            raise AssertionError('late active error suppressed')
        expected = runner.run([8, 7, 14, 8], 'cpu')
        assert runner.run([8, 7, 14, 8], 'require-device', layout='combined') == expected
""", cuda=True)


def test_device_endpoint_keeps_unshifted_group_periods(tmp_path):
    from openpyxl import load_workbook

    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
    from tools.research.issue157.fixtures import fixture

    source = tmp_path / "source.xlsx"
    args, declaration = fixture(source, loan=True)
    workbook = load_workbook(source)
    sheet = workbook.active
    for address in ("D1", "E1"):
        sheet[address] = sheet[address].value + "+0"
    workbook.save(source)
    workbook.close()
    proof = prepare_selector_evidence(source, *args, declaration)
    bundle = tmp_path / "layout"
    write_selector_hybrid(source, bundle, *args, evidence=proof, device_layouts=True)
    _isolated(bundle, """
from array import array

class Fake:
    def layout_geometry(self):
        return 4, 8, 'simulated'

    def execute(self, group, packed, stats):
        base = group['cached'] + 2
        targets = runner.plan['device_targets']
        result = array('d')
        for i in range(group['lanes']):
            selector = int(packed[base + i*runner.plan['device_layouts']['inputs']])
            row = batch.model.calculate(selector)
            result.extend([*(row[j] for j in targets), 0, group['generation'], 0])
        result.extend([0] * (group['members'] - len(result)))
        stats['synchronized_round_trips'] += 1
        stats['kernel_count'] += 1
        return result

    def close(self):
        pass

batch._Device = Fake
with batch.SelectorModel() as runner:
    requests = [17, 7, 8, 17, 14]
    expected = runner.run(requests, 'cpu')
    assert runner.run(requests, 'require-device', layout='combined') == expected
    stats = runner.stats
    assert stats['period_groups'] == 0 and stats['retained_period_groups'] == 3
    assert stats['omitted_group_periods'] == stats['reordered_rows'] == 0
    assert stats['processed_group_periods'] == stats['useful_group_periods'] == stats['full_group_periods'] == 3600
    assert 'endpoint_needs_device_values' in stats['retention_reasons']
""")


def test_layout_keeps_original_order_when_work_is_equal(tmp_path):
    _isolated(_build(tmp_path), """
original = list(range(8))
policies = [2, 1] * 4
warp = 4
assert batch._device_order('policy', [(22, 9)] * len(original), policies, warp) == original
assert batch._device_order('policy', [()] * len(original), policies, warp) == original

near_equal = [(239,) * 3, (240,) * 3] * 32
for layout in ('sorted', 'sorted-bounded', 'policy', 'combined'):
    assert batch._device_order(layout, near_equal, [2, 1] * 32, 32) == list(range(64))

mixed = [(22, 9), (0, 0)] * 4
grouped = batch._device_order('policy', mixed, policies, warp)
assert grouped == [1, 3, 5, 7, 0, 2, 4, 6]
assert batch._same_policy_neighbors(policies, grouped, warp) > batch._same_policy_neighbors(policies, original, warp)
""")
