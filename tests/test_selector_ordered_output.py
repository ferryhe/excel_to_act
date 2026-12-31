"""Opt-in writing uses the generated selector and its original JSON lines."""

from contextlib import contextmanager
from hashlib import sha256
import json
import os
import signal
import stat
import subprocess
from struct import pack
import sys
from time import monotonic, sleep

import pytest

from test_selector_hybrid import _build, _isolated


def _command(*options, encoders=0, memory=256 << 20, temporary=64 << 20, chunk=2, cpus=None):
    return [sys.executable, "-B", "-S", "batch.py", "--stream", "--mode", "cpu",
            "--chunk-rows", str(chunk), "--encoders", str(encoders), "--cpu-budget", str(cpus or encoders + 1),
            "--memory-bytes", str(memory), "--temp-bytes", str(temporary), *map(str, options)]


def _cli(bundle, request, *options, **configuration):
    return subprocess.run(
        _command(*options, **configuration),
        input=request, capture_output=True, cwd=bundle, timeout=30,
    )


def _change_file(bundle, name, before, after):
    file = bundle / name
    source = file.read_text(encoding="utf-8")
    assert source.count(before) == 1
    file.write_text(source.replace(before, after), encoding="utf-8")
    plan = bundle / "plan.json"
    metadata = json.loads(plan.read_bytes())
    metadata["files"][name] = sha256(file.read_bytes()).hexdigest()
    plan.write_text(json.dumps(metadata), encoding="utf-8")


def _change_writer(bundle, before, after):
    _change_file(bundle, "ordered_output.py", before, after)


_PAUSE_PUBLISH = """
def pause_for_other_cli():
    if not os.environ.get("SELECTOR_TEST_PAUSE_PUBLISH"):
        return
    from time import monotonic, sleep
    marker = Path("publish-paused")
    if marker.exists():
        return
    marker.touch()
    deadline = monotonic() + 12
    while not Path("publish-continue").exists():
        if monotonic() >= deadline:
            raise RuntimeError("publication test barrier timed out")
        sleep(.01)

"""


@contextmanager
def _paused_cli(bundle, request, *options, stdout=subprocess.PIPE):
    env = {**os.environ, "SELECTOR_TEST_PAUSE_PUBLISH": "1"}
    with subprocess.Popen(_command(*options), cwd=bundle, env=env,
                          stdin=subprocess.PIPE, stdout=stdout, stderr=subprocess.PIPE) as process:
        release = bundle / "publish-continue"
        try:
            process.stdin.write(request)
            process.stdin.close()
            process.stdin = None
            marker = bundle / "publish-paused"
            deadline = monotonic() + 8
            while not marker.exists() and monotonic() < deadline and process.poll() is None:
                sleep(.01)
            assert marker.exists()
            yield process, release
        finally:
            release.touch()
            try:
                process.wait(timeout=8)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait(timeout=5)


def test_independent_writer_keeps_numeric_types_fallback_and_legacy_errors(tmp_path):
    _isolated(_build(tmp_path), """
from io import StringIO
from hashlib import sha256
from struct import pack

rows = [[1, -0.0, 1e-231], (2, 0.0, -2.3e+230), [1, -0.0, 1e-231], [99, True, 0.0]]
expected = sha256(b''.join(pack('=3d', *r) for r in rows)).hexdigest()
old, new = StringIO(), StringIO()
assert batch.write_rows(iter(rows), old) == expected
assert batch.write_rows(iter(rows), new, chunk_rows=3, width=3) == expected
assert old.getvalue() == new.getvalue()
assert '-0.0' in new.getvalue() and '1e-231' in new.getvalue()

for row, error in (([1, float('inf'), 2], ValueError), ([1, {'nested': 'text ], ['}, 2], TypeError)):
    output = []
    for options in ({}, {'chunk_rows': 2, 'width': 3}):
        stream = StringIO()
        try:
            batch.write_rows(iter([rows[0], row]), stream, **options)
        except error as exc:
            output.append((stream.getvalue(), str(exc)))
        else:
            raise AssertionError(row)
    assert output[0] == output[1]
""")


def test_independent_writer_snapshots_reused_rows_at_yield(tmp_path):
    _isolated(_build(tmp_path), """
from io import StringIO

def rows():
    row = [0, -0.0]
    for value in (1, 2, 3, 2):
        row[0] = value
        yield row

old, new = StringIO(), StringIO()
expected = batch.write_rows(rows(), old)
actual = batch.write_rows(rows(), new, chunk_rows=3, width=2)
assert new.getvalue() == old.getvalue()
assert actual == expected
""")


def test_independent_writer_reports_short_legacy_format_write(tmp_path):
    _isolated(_build(tmp_path), """
from io import StringIO

class ShortSink(StringIO):
    def write(self, text):
        return super().write(text[:-1])

for row in ([1, -0.0], [True, -0.0]):
    try:
        batch.write_rows([row], ShortSink(), chunk_rows=2, width=2)
    except OSError as exc:
        assert 'incomplete selector output write' in str(exc)
    else:
        raise AssertionError(row)

assert batch.write_rows([[True, -0.0]], ShortSink())
""")


@pytest.mark.parametrize("encoders", [0, 1, 2])
def test_stream_cli_preserves_rows_and_digest(tmp_path, encoders):
    bundle = _build(tmp_path)
    request = b"2\n1\n2\n2\n1\n"
    original = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "cpu"],
                                       input=request, cwd=bundle)
    stats = tmp_path / "receipt.json"
    run = _cli(bundle, request, "--stats", stats, encoders=encoders)
    assert run.returncode == 0, run.stderr
    assert run.stdout == original
    rows = [json.loads(line) for line in original.splitlines()]
    receipt = json.loads(stats.read_bytes())
    assert receipt["written_rows"] == len(rows)
    assert receipt["output_sha256"] == sha256(b"".join(pack("=5d", *row) for row in rows)).hexdigest()
    assert receipt["calculation_complete"] and receipt["delivery_complete"]


@pytest.mark.parametrize("alias", ["same-path", "hard-link", "equivalent-path"])
def test_stdout_receipt_alias_rejected_before_calculation(tmp_path, alias):
    bundle = _build(tmp_path)
    before = "def calculate(n):"
    _change_file(bundle, "model.py", before, before + "\n    open('calculated', 'w').close()")
    result = tmp_path / "redirected.jsonl"
    original = b"existing stdout contents\n"
    result.write_bytes(original)
    receipt = result
    if alias == "hard-link":
        receipt = tmp_path / "other-name.json"
        os.link(result, receipt)
    elif alias == "equivalent-path":
        folder = tmp_path / "subdirectory"
        folder.mkdir()
        receipt = folder / ".." / result.name
    with result.open("ab") as stdout:
        run = subprocess.run(_command("--stats", receipt), cwd=bundle, input=b"1\n2\n",
                             stdout=stdout, stderr=subprocess.PIPE, timeout=30)
    assert not (bundle / "calculated").exists()
    assert run.returncode and b"stdout and receipt must use different files" in run.stderr
    assert result.read_bytes() == receipt.read_bytes() == original
    assert os.path.samefile(result, receipt)


@pytest.mark.parametrize("redirected", [True, False])
def test_stdout_and_separate_receipt_work_with_file_and_pipe(tmp_path, redirected):
    bundle = _build(tmp_path)
    receipt, result = tmp_path / "receipt.json", tmp_path / "redirected.jsonl"
    receipt.write_bytes(b"previous receipt")
    request = b"1\n2\n"
    original = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "cpu"],
                                       input=request, cwd=bundle)
    if redirected:
        with result.open("wb") as stdout:
            run = subprocess.run(_command("--stats", receipt), cwd=bundle, input=request,
                                 stdout=stdout, stderr=subprocess.PIPE, timeout=30)
        received = result.read_bytes()
    else:
        run = _cli(bundle, request, "--stats", receipt)
        received = run.stdout
    assert run.returncode == 0, run.stderr
    assert received == original
    record = json.loads(receipt.read_bytes())
    assert record["delivery_complete"] and record["written_rows"] == 2


@pytest.mark.skipif(not hasattr(os, "mkfifo"), reason="requires a real FIFO")
@pytest.mark.parametrize("target", ["output", "stats"])
@pytest.mark.parametrize("late", [False, True])
def test_nonregular_named_destination_preserved(tmp_path, target, late):
    bundle = _build(tmp_path)
    before = "def calculate(n):"
    _change_file(bundle, "model.py", before, before + "\n    open('calculated', 'w').close()")
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    special, other = (result, receipt) if target == "output" else (receipt, result)
    if late:
        before = "            publication.enter_context(_publication_locks(options.output, options.stats))"
        _change_writer(bundle, before, before + f"\n            os.mkfifo(options.{target})")
    else:
        os.mkfifo(special)
        original_inode = special.lstat().st_ino

    run = _cli(bundle, b"1\n2\n", "--output", result, "--stats", receipt)
    assert (bundle / "calculated").exists() is late
    assert run.returncode and not run.stdout
    assert b"expected an ordinary file destination" in run.stderr
    assert stat.S_ISFIFO(special.lstat().st_mode)
    if not late:
        assert special.lstat().st_ino == original_inode
    assert not other.exists()
    assert not list(tmp_path.glob(".selector-*.tmp"))


def test_small_batch_reads_only_staged_selectors_even_with_large_chunk_setting(tmp_path):
    bundle = _build(tmp_path)
    run = _cli(bundle, b"2\n", chunk=1 << 30)
    assert run.returncode == 0, run.stderr
    assert len(run.stdout.splitlines()) == 1


@pytest.mark.skipif(sys.platform != "linux", reason="Linux address-space budget")
def test_small_batch_memory_share_excludes_unused_encoders(tmp_path):
    if len(os.sched_getaffinity(0)) < 4:
        pytest.skip("requires four available logical CPUs")
    bundle = _build(tmp_path)
    before = "def calculate(n):"
    _change_file(bundle, "model.py", before, """from resource import getrlimit, RLIMIT_AS
with open("model.address-limit", "w") as marker:
    marker.write(str(getrlimit(RLIMIT_AS)[0]))

""" + before)
    before = "    lower, upper = bounds"
    _change_writer(bundle, before, """    from resource import getrlimit, RLIMIT_AS
    Path("requests.address-limit").write_text(str(getrlimit(RLIMIT_AS)[0]))
""" + before)
    before = "    inp, out = sys.stdin.buffer, sys.stdout.buffer"
    _change_writer(bundle, before, """    from resource import getrlimit, RLIMIT_AS
    Path("encoder.address-limit").write_text(str(getrlimit(RLIMIT_AS)[0]))
""" + before)
    recorded = []
    for requested in (1, 3):
        receipt = tmp_path / f"receipt-{requested}.json"
        (bundle / "encoder.address-limit").unlink(missing_ok=True)
        run = _cli(bundle, b"2\n", "--stats", receipt,
                   encoders=requested, cpus=4, memory=96 << 20, temporary=1 << 20, chunk=128)
        assert run.returncode == 0, run.stderr
        record = json.loads(receipt.read_bytes())
        if record["memory_accounting"] != "address_space":
            pytest.skip("host has a sufficiently small cgroup hard limit")
        assert record["encoders"] == 1
        assert record["encoder_exchange_ns"] > 0 and record["encoder_queue_peak_blocks"] == 1
        assert record["per_process_limit_bytes"] == 48 << 20
        assert (bundle / "requests.address-limit").read_text() == str(96 << 20)
        assert (bundle / "model.address-limit").read_text() == str(48 << 20)
        assert (bundle / "encoder.address-limit").read_text() == str(48 << 20)
        recorded.append(run.stdout)
    assert recorded[0] == recorded[1] and len(recorded[0].splitlines()) == 1


@pytest.mark.skipif(sys.platform != "linux", reason="Linux address-space encoder")
def test_encoder_keeps_coordinator_when_device_tile_splits_request(tmp_path):
    bundle = _build(tmp_path)
    _change_file(bundle, "device.py", "class _Device:", """class _Device:
    def execute(self, group, packed, stats):
        stats["synchronized_round_trips"] += 1
        return array("d", [11, 12, 13, 0]) * (group["members"] // 4)

    def close(self):
        pass


class _OriginalDevice:""")
    tile = json.loads((bundle / "plan.json").read_bytes())["tile"]
    request = b"2\n1\n" * (tile // 2) + b"2\n"
    legacy = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "require-device"],
                                     input=request, cwd=bundle)
    receipt = tmp_path / "receipt.json"
    run = _cli(bundle, request, "--mode", "require-device", "--stats", receipt,
               encoders=1, chunk=tile + 1)
    assert run.returncode == 0, run.stderr
    assert run.stdout == legacy
    record = json.loads(receipt.read_bytes())
    assert record["capacity"] == tile and record["blocks"] == record["synchronized_round_trips"] == 2
    assert record["encoders"] == 1 and record["ordered_wait_ns"] > 0


def test_stream_rejects_late_input_before_calculation_and_preserves_target(tmp_path):
    bundle = _build(tmp_path, "=IF(A1=1,1/0,1)")
    path = tmp_path / "result.jsonl"
    path.write_bytes(b"old")
    stats = tmp_path / "receipt.json"
    run = _cli(bundle, b"1\n2\n1\n3\n", "--output", path, "--stats", stats)
    assert run.returncode and not run.stdout
    assert b"invalid selector batch" in run.stderr
    assert path.read_bytes() == b"old" and not stats.exists()
    assert sorted(p.name for p in tmp_path.iterdir()) == ["generated", "result.jsonl"]
    malformed = _cli(bundle, b"0\n2\nmalformed\n", "--output", path, "--stats", stats)
    assert malformed.returncode and not malformed.stdout and b"invalid literal for int" in malformed.stderr
    assert path.read_bytes() == b"old" and not stats.exists()


def test_stream_reports_tail_calculation_failure_before_stdout(tmp_path):
    bundle = _build(tmp_path, "=IF(A1=1,1,1/0)")
    run = _cli(bundle, b"1\n1\n1\n2\n", encoders=1)
    assert run.returncode and not run.stdout
    assert b"#DIV/0!" in run.stderr


def test_stream_rejects_insufficient_resources_without_replacing_output(tmp_path):
    bundle = _build(tmp_path, "=IF(A1=1,1/0,1)")
    path = tmp_path / "result.jsonl"
    path.write_bytes(b"old")
    for options in ({"memory": 1024}, {"temporary": 12}, {"temporary": 1024}):
        run = _cli(bundle, b"1\n2\n1\n", "--output", path, **options)
        assert run.returncode and not run.stdout
        assert b"budget" in run.stderr
        assert path.read_bytes() == b"old"


def test_stream_rejects_oversized_block_before_calling_calculator(tmp_path):
    bundle = _build(tmp_path)
    before = "def calculate(n):"
    _change_file(bundle, "model.py", before, before + """
    if not __import__('os').path.exists('calculated'):
        open('calculated', 'w').close()
""")
    marker = bundle / "calculated"
    result = tmp_path / "result.jsonl"
    result.write_bytes(b"old")
    count = 100_000
    requests = b"1\n" * count
    memory = 24 << 20 if os.name == "nt" else 64 << 20
    run = _cli(bundle, requests, "--output", result, memory=memory, temporary=1 << 30, chunk=count)
    assert not marker.exists()
    assert run.returncode and not run.stdout and b"memory budget" in run.stderr
    assert result.read_bytes() == b"old"
    small = _cli(bundle, requests, "--output", result, memory=memory, temporary=1 << 30, chunk=128)
    assert small.returncode == 0, small.stderr
    assert marker.exists()
    with result.open("rb") as stream:
        assert sum(1 for _ in stream) == count


@pytest.mark.parametrize("receipt_free,total,distinct,success", [
    (0, 65536, True, False), (65536, 65536, True, True),
    (65536, 65536, False, False), (65536, 4096, True, False),
])
def test_preflight_accounts_for_the_receipt_volume(tmp_path, receipt_free, total, distinct, success):
    bundle = _build(tmp_path)
    before = "def calculate(n):"
    _change_file(bundle, "model.py", before, before + "\n    open('calculated', 'w').close()")
    before = 'if __name__ == "__main__":'
    _change_writer(bundle, before, f"""
original_stat = os.stat
def volume_stat(path, *args, **kwargs):
    original = original_stat(path, *args, **kwargs)
    if {distinct} and isinstance(path, (str, Path)) and Path(path).name == "receipt-volume":
        fields = list(original)
        fields[2] += 1
        return os.stat_result(fields)
    return original
os.stat = volume_stat

def volume_usage(path):
    from types import SimpleNamespace
    return SimpleNamespace(free={receipt_free} if Path(path).name == "receipt-volume"
                           else {65536 if receipt_free == 0 else 4096})
disk_usage = volume_usage

original_fd = mkstemp
def stage_temp(*args, **kwargs):
    if {receipt_free} == 0 and Path(kwargs["dir"]).name == "receipt-volume":
        raise OSError(28, "injected full volume")
    return original_fd(*args, **kwargs)
mkstemp = stage_temp

""" + before)
    result, receipt_dir = tmp_path / "result.jsonl", tmp_path / "receipt-volume"
    receipt_dir.mkdir()
    receipt = receipt_dir / "receipt.json"
    result.write_bytes(b"old-result")
    receipt.write_bytes(b"old-receipt")
    run = _cli(bundle, b"2\n", "--output", result, "--stats", receipt, temporary=total)
    assert (bundle / "calculated").exists() is success
    assert not run.stdout
    if success:
        assert run.returncode == 0, run.stderr
        assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()
    else:
        assert run.returncode and b"temporary" in run.stderr
        assert result.read_bytes() == b"old-result"
        assert receipt.read_bytes() == b"old-receipt"


def test_cpu_finishes_calculations_before_reporting_earlier_nonfinite_output(tmp_path):
    bundle = _build(tmp_path, "=IF(A1=1,X1*Y1,1/0)")
    request = b"1\n2\n"
    old = subprocess.run([sys.executable, "-B", "-S", "batch.py", "cpu"], cwd=bundle,
                         input=request, capture_output=True, timeout=30)
    new = _cli(bundle, request, encoders=1, chunk=1)
    for run in (old, new):
        assert run.returncode and not run.stdout and b"#DIV/0!" in run.stderr


def test_one_device_choice_and_original_tile_shape(tmp_path):
    _isolated(_build(tmp_path), """
from array import array

groups = []
class Fake:
    def __init__(self):
        groups.append([])

    def execute(self, group, packed, stats):
        groups[-1].append((group['id'], group['lanes'], packed.tolist()))
        stats['synchronized_round_trips'] += 1
        return array('d', [11, 12, 13, 0]) * (group['members'] // 4)

    def close(self):
        pass

batch._Device = Fake
requests = [1, 2] * 260 + [1]
expected = []
for stream in (False, True):
    with batch.SelectorModel() as runner:
        runner.plan['device_steps'] = 20000
        if stream:
            chunks = lambda n: (requests[i:i+n] for i in range(0, len(requests), n))
            for part in runner._ordered_rows(chunks, len(requests), 'auto', 3):
                assert 1 <= len(part) <= 3
                expected.extend(part)
            assert runner.stats['device'] == 'cuda'
        else:
            original = runner.run(requests)
assert groups[0] == groups[1]
assert expected == original
""")


def test_slow_first_encoder_commits_in_order(tmp_path):
    bundle = _build(tmp_path)
    _change_writer(bundle, "        response = (number, _encode(rows, width, newline), perf_counter_ns())",
                   """        if number == 0:
            from time import monotonic, sleep
            until = monotonic() + 5
            while not Path("second-done").exists():
                if monotonic() >= until:
                    raise RuntimeError("second block did not complete")
                sleep(.01)
        response = (number, _encode(rows, width, newline), perf_counter_ns())""")
    _change_writer(bundle, "        del rows, response", """        if number == 1:
            Path("second-done").touch()
        del rows, response""")
    data = b"2\n1\n2\n2\n1\n"
    old = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "cpu"], cwd=bundle, input=data)
    path, stats = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    run = _cli(bundle, data, "--output", path, "--stats", stats, encoders=2)
    assert run.returncode == 0, run.stderr
    assert not run.stdout and path.read_bytes() == old
    record = json.loads(stats.read_bytes())
    assert record["out_of_order_blocks"] >= 1
    assert record["encoder_queue_peak_blocks"] == 2
    assert record["output_file_sha256"] == sha256(old).hexdigest()


@pytest.mark.parametrize("kind", ["worker", "worker_startup", "disk", "cancel"])
def test_failed_replacement_leaves_existing_file_and_can_retry(tmp_path, kind):
    bundle = _build(tmp_path)
    request = b"2\n1\n2\n2\n1\n"
    chunk = 2
    before = "        response = (number, _encode(rows, width, newline), perf_counter_ns())"
    if kind == "worker":
        after = "        if number == 1:\n            os._exit(51)\n" + before
    elif kind == "worker_startup":
        before = "    _child(int(sys.argv[1]))"
        after = "    os._exit(51)"
        request *= 1200
        chunk = 1024
    else:
        before = "            _write(output, payload)"
        error = "OSError(28, 'injected disk full')" if kind == "disk" else "KeyboardInterrupt"
        after = f"            if metrics['blocks'] == 1:\n                raise {error}\n" + before
    _change_writer(bundle, before, after)
    path, stats = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    path.write_bytes(b"existing")
    run = _cli(bundle, request, "--output", path, "--stats", stats, encoders=2, chunk=chunk)
    assert run.returncode and not run.stdout
    assert {"worker": b"encoder failed", "worker_startup": b"encoder failed",
            "disk": b"disk full", "cancel": b"cancelled"}[kind] in run.stderr
    assert path.read_bytes() == b"existing" and not stats.exists()
    assert sorted(p.name for p in tmp_path.iterdir()) == ["generated", "result.jsonl"]
    _change_writer(bundle, after, before)
    run = _cli(bundle, request, "--output", path, "--stats", stats, encoders=2, chunk=chunk)
    assert run.returncode == 0, run.stderr
    expected = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "cpu"],
                                       cwd=bundle, input=request)
    assert path.read_bytes() == expected
    assert json.loads(stats.read_bytes())["delivery_complete"]
    assert sorted(p.name for p in tmp_path.iterdir()) == ["generated", "receipt.json", "result.jsonl"]


@pytest.mark.parametrize("destination", ["result.jsonl", "receipt.json"])
@pytest.mark.parametrize("existing", [True, False])
def test_pair_is_preserved_if_one_publication_fails(tmp_path, destination, existing):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    options = ("--output", result, "--stats", receipt)
    if existing:
        first = _cli(bundle, b"1\n", *options)
        assert first.returncode == 0, first.stderr
    original = [path.read_bytes() if path.exists() else None for path in (result, receipt)]
    before = 'if __name__ == "__main__":'
    after = f"""
original_replace = os.replace
def fail_replace(source, target):
    if Path(source).name.startswith(".selector-") and Path(target).name == {destination!r}:
        os.replace = original_replace
        if {destination!r} == "receipt.json":
            assert json.loads(Path(target).with_name("result.jsonl").read_bytes())[0] == 3.0
        raise OSError("injected publication failure")
    return original_replace(source, target)
os.replace = fail_replace

""" + before
    _change_writer(bundle, before, after)
    failed = _cli(bundle, b"2\n", *options)
    assert failed.returncode and not failed.stdout and b"injected publication failure" in failed.stderr
    assert [path.read_bytes() if path.exists() else None for path in (result, receipt)] == original
    assert not list(tmp_path.glob(".selector-*.tmp"))
    _change_writer(bundle, after, before)
    retry = _cli(bundle, b"2\n", *options)
    assert retry.returncode == 0, retry.stderr
    assert json.loads(result.read_bytes())[0] == 3.0
    assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()


@pytest.mark.parametrize("with_receipt,signal_after,committed", [
    (True, "result.jsonl", False), (True, "receipt.json", True), (False, "result.jsonl", True),
])
@pytest.mark.parametrize("signum", ["SIGTERM", "SIGINT"])
def test_signal_at_file_commit_has_one_outcome(tmp_path, with_receipt, signal_after, committed, signum):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    options = ("--output", result)
    if with_receipt:
        options += ("--stats", receipt)
    first = _cli(bundle, b"1\n", *options)
    assert first.returncode == 0, first.stderr
    old_file = result.read_bytes()
    old_receipt = receipt.read_bytes() if with_receipt else None
    before = 'if __name__ == "__main__":'
    _change_writer(bundle, before, f"""
original_replace = os.replace
def replace_and_signal(source, target):
    original_replace(source, target)
    if Path(target).name == {signal_after!r}:
        os.replace = original_replace
        signal.raise_signal(signal.{signum})
os.replace = replace_and_signal

""" + before)
    second = _cli(bundle, b"2\n", *options)
    assert not list(tmp_path.glob(".selector-*.tmp"))
    assert not second.stdout
    if committed:
        assert second.returncode == 0, second.stderr
        assert json.loads(result.read_bytes())[0] == 3.0
        if with_receipt:
            assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()
    else:
        assert second.returncode and b"cancelled" in second.stderr
        assert result.read_bytes() == old_file and receipt.read_bytes() == old_receipt


@pytest.mark.parametrize("stdout", [True, False])
def test_device_close_failure_precedes_delivery(tmp_path, stdout):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    options = ("--stats", receipt)
    if not stdout:
        options += ("--output", result)
        first = _cli(bundle, b"1\n", *options)
        assert first.returncode == 0, first.stderr
        old_result, old_receipt = result.read_bytes(), receipt.read_bytes()
    _change_file(bundle, "device.py", "class _Device:", """class _Device:
    def execute(self, group, packed, stats):
        stats["synchronized_round_trips"] += 1
        return array("d", [11, 12, 13, 0]) * (group["members"] // 4)

    def close(self):
        raise RuntimeError("injected CUDA close error")


class _OriginalDevice:""")
    run = _cli(bundle, b"2\n", *options, "--mode", "require-device")
    assert run.returncode and b"injected CUDA close error" in run.stderr
    assert not run.stdout
    if stdout:
        assert not receipt.exists()
    else:
        assert result.read_bytes() == old_result and receipt.read_bytes() == old_receipt
    assert not list(tmp_path.glob(".selector-*.tmp"))


@pytest.mark.skipif(sys.platform != "win32", reason="ordinary Windows readers block replacement")
def test_locked_receipt_preserves_old_pair_and_allows_retry(tmp_path):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    options = ("--output", result, "--stats", receipt)
    first = _cli(bundle, b"1\n", *options)
    assert first.returncode == 0, first.stderr
    old = result.read_bytes()
    with receipt.open("rb") as locked:
        old_receipt = locked.read()
        failed = _cli(bundle, b"2\n", *options)
        assert failed.returncode and not failed.stdout
        assert result.read_bytes() == old
        assert receipt.read_bytes() == old_receipt
        assert not list(tmp_path.glob(".selector-*.tmp"))
    retry = _cli(bundle, b"2\n", *options)
    assert retry.returncode == 0, retry.stderr
    assert json.loads(result.read_bytes())[0] == 3.0
    assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()


@pytest.mark.skipif(sys.platform != "win32", reason="Windows readonly attribute")
def test_readonly_receipt_cannot_replace_either_file(tmp_path):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    options = ("--output", result, "--stats", receipt)
    initial = _cli(bundle, b"1\n", *options)
    assert initial.returncode == 0, initial.stderr
    original = (result.read_bytes(), receipt.read_bytes())
    receipt.chmod(stat.S_IREAD)
    try:
        second = _cli(bundle, b"2\n", *options)
        assert second.returncode and not second.stdout
        assert (result.read_bytes(), receipt.read_bytes()) == original
        assert b"read-only" in second.stderr
        assert receipt.stat().st_file_attributes & stat.FILE_ATTRIBUTE_READONLY
        assert not list(tmp_path.glob(".selector-*.tmp"))
    finally:
        receipt.chmod(stat.S_IREAD | stat.S_IWRITE)
        for backup in tmp_path.glob(".selector-*.tmp"):
            backup.chmod(stat.S_IREAD | stat.S_IWRITE)
    retry = _cli(bundle, b"2\n", *options)
    assert retry.returncode == 0, retry.stderr
    assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()


@pytest.mark.parametrize("overlap", ["pair", "result-only", "first-result-only", "two-directories", "stdout"])
def test_overlapping_cli_publications_keep_results_with_their_receipt(tmp_path, overlap):
    bundle = _build(tmp_path)
    left, right = tmp_path / "left", tmp_path / "right"
    left.mkdir()
    right.mkdir()
    result, receipt = left / "result.jsonl", right / "receipt.json"
    first_options = ("--output", result)
    if overlap != "first-result-only":
        first_options += ("--stats", receipt)
    if overlap == "two-directories":
        second_result, second_receipt = right / "result.jsonl", left / "receipt.json"
        second_options = ("--output", second_result, "--stats", second_receipt)
    elif overlap == "stdout":
        second_options = ("--stats", receipt)
    elif overlap == "result-only":
        second_options = ("--output", result)
    else:
        second_options = ("--output", result, "--stats", receipt)

    original = _cli(bundle, b"1\n", *first_options)
    assert original.returncode == 0, original.stderr
    before = 'if __name__ == "__main__":'
    _change_writer(bundle, before, _PAUSE_PUBLISH + """
original_replace = os.replace
def replace_and_pause(source, target):
    original_replace(source, target)
    if Path(target).name == "result.jsonl":
        pause_for_other_cli()
os.replace = replace_and_pause

""" + before)
    with _paused_cli(bundle, b"2\n", *first_options) as (first, release):
        assert json.loads(result.read_bytes())[0] == 3.0
        second = _cli(bundle, b"1\n", *second_options)
        release.touch()
        stdout, stderr = first.communicate(timeout=10)
        assert first.returncode == 0, stderr
        assert not stdout
    assert second.returncode and b"publication directory busy" in second.stderr
    assert not list(left.glob(".selector-*.tmp")) and not list(right.glob(".selector-*.tmp"))
    assert json.loads(result.read_bytes())[0] == 3.0
    if overlap == "stdout":
        assert len(second.stdout.splitlines()) == 1 and json.loads(second.stdout)[0] == 2.0
        assert b"stdout delivered, but receipt publication failed" in second.stderr
    else:
        assert not second.stdout
    if overlap == "first-result-only":
        assert not receipt.exists()
    else:
        assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()
    if overlap == "two-directories":
        assert not second_result.exists() and not second_receipt.exists()
        retry = _cli(bundle, b"1\n", *second_options)
        assert retry.returncode == 0, retry.stderr
        assert json.loads(second_receipt.read_bytes())["output_file_sha256"] == sha256(
            second_result.read_bytes()).hexdigest()


def test_slow_stdout_does_not_lock_a_publication_directory(tmp_path):
    bundle = _build(tmp_path)
    before = 'if __name__ == "__main__":'
    _change_writer(bundle, before, _PAUSE_PUBLISH + before)
    before = '            call(_write, consumer, data.decode("ascii"))'
    _change_writer(bundle, before, before + "\n            pause_for_other_cli()")
    stream_path, stdout_receipt = tmp_path / "stream", tmp_path / "stream-receipt.json"
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    with stream_path.open("wb") as stream, _paused_cli(
        bundle, b"1\n2\n" * 1000, "--stats", stdout_receipt, stdout=stream,
    ) as (first, release):
        second = _cli(bundle, b"2\n", "--output", result, "--stats", receipt)
        assert second.returncode == 0, second.stderr
        assert not stdout_receipt.exists()
        release.touch()
        _, stderr = first.communicate(timeout=10)
        assert first.returncode == 0, stderr
    assert len(stream_path.read_bytes().splitlines()) == 2000
    assert json.loads(stdout_receipt.read_bytes())["delivery_complete"]
    assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()


def test_publication_lock_holds_through_cancellation_rollback(tmp_path):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    options = ("--output", result, "--stats", receipt)
    initial = _cli(bundle, b"1\n", *options)
    assert initial.returncode == 0, initial.stderr
    original = result.read_bytes(), receipt.read_bytes()
    before = 'if __name__ == "__main__":'
    _change_writer(bundle, before, _PAUSE_PUBLISH + """
original_replace = os.replace
cancelled = False
def replace_then_cancel(source, target):
    global cancelled
    original_replace(source, target)
    if os.environ.get("SELECTOR_TEST_PAUSE_PUBLISH") and Path(target).name == "result.jsonl":
        if cancelled:
            pause_for_other_cli()
        else:
            cancelled = True
            signal.raise_signal(signal.SIGTERM)
os.replace = replace_then_cancel

""" + before)
    with _paused_cli(bundle, b"2\n", *options) as (first, release):
        assert result.read_bytes() == original[0] and not receipt.exists()
        second = _cli(bundle, b"2\n", *options)
        assert second.returncode and b"publication directory busy" in second.stderr
        release.touch()
        stdout, stderr = first.communicate(timeout=10)
        assert first.returncode and b"cancelled" in stderr and not stdout
    assert (result.read_bytes(), receipt.read_bytes()) == original
    assert not list(tmp_path.glob(".selector-*.tmp"))
    retry = _cli(bundle, b"2\n", *options)
    assert retry.returncode == 0, retry.stderr
    assert json.loads(receipt.read_bytes())["output_file_sha256"] == sha256(result.read_bytes()).hexdigest()


def test_failed_rollback_keeps_the_previous_pair_for_recovery(tmp_path):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    options = ("--output", result, "--stats", receipt)
    first = _cli(bundle, b"1\n", *options)
    assert first.returncode == 0, first.stderr
    original = {result.read_bytes(), receipt.read_bytes()}
    before = 'if __name__ == "__main__":'
    _change_writer(bundle, before, """
original_replace = os.replace
publication_failed = False
def fail_replace(source, target):
    global publication_failed
    if Path(source).name.startswith(".selector-") and Path(target).name == "receipt.json":
        publication_failed = True
        raise OSError("injected publication failure")
    if publication_failed and Path(target).name == "result.jsonl":
        raise OSError("injected rollback failure")
    return original_replace(source, target)
os.replace = fail_replace

""" + before)
    failed = _cli(bundle, b"2\n", *options)
    assert failed.returncode and not failed.stdout and b"publication rollback failed" in failed.stderr
    assert not receipt.exists()
    backups = list(tmp_path.glob(".selector-*.tmp"))
    assert len(backups) == 2
    assert {path.read_bytes() for path in backups} == original
    assert all(path.name.encode() in failed.stderr for path in backups)


def test_temp_write_receipt_is_measurable_separately(tmp_path):
    bundle = _build(tmp_path)
    result, receipt = tmp_path / "result.jsonl", tmp_path / "receipt.json"
    run = _cli(bundle, b"1\n2\n", "--output", result, "--stats", receipt)
    assert run.returncode == 0, run.stderr
    record = json.loads(receipt.read_bytes())
    assert record["temp_input_output_write_bytes"] == 16 + result.stat().st_size
    assert record["temp_receipt_write_accounting"] == "receipt_file_size"
    assert "temp_write_bytes" not in record
    assert record["temp_input_output_write_bytes"] + receipt.stat().st_size <= record["temp_limit_bytes"]


def test_closed_stdout_has_no_success_receipt(tmp_path):
    bundle = _build(tmp_path)
    source = tmp_path / "requests"
    source.write_bytes(b"1\n2\n" * 4000)
    stats = tmp_path / "receipt.json"
    env = {**os.environ, "TMPDIR": str(tmp_path), "TMP": str(tmp_path), "TEMP": str(tmp_path)}
    with source.open("rb") as requests, subprocess.Popen(
        _command("--stats", stats, encoders=1, chunk=128), cwd=bundle, env=env,
        stdin=requests, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
    ) as process:
        process.stdout.close()
        assert process.wait(timeout=20)
        assert b"consumer closed" in process.stderr.read()
    assert sorted(p.name for p in tmp_path.iterdir()) == ["generated", "requests"]


_WINDOWS_PIPE_CANCEL_HOST = r"""
import ctypes as c
from ctypes import wintypes as w
import json
from pathlib import Path
import msvcrt
import os
import signal
import subprocess
import sys
from time import monotonic, sleep

direction, directory, bundle, args = sys.argv[1:]
directory, bundle, args = Path(directory), Path(bundle), json.loads(args)
api = c.WinDLL("kernel32", use_last_error=True)
assert api.GetConsoleCP(), "requires a real Windows console to deliver Ctrl+Break"
api.PeekNamedPipe.argtypes = (w.HANDLE, c.c_void_p, w.DWORD, c.c_void_p,
                             c.POINTER(w.DWORD), c.c_void_p)
scratch = directory / "scratch"
env = {**os.environ, "TMP": str(scratch), "TEMP": str(scratch), "TMPDIR": str(scratch)}
prefix = b""
with (directory / "requests").open("rb") as source, subprocess.Popen(
    args, cwd=bundle, env=env,
    stdin=subprocess.PIPE if direction == "stdin" else source,
    stdout=subprocess.PIPE, stderr=subprocess.PIPE, bufsize=0,
    creationflags=subprocess.CREATE_NEW_PROCESS_GROUP,
) as child:
    try:
        deadline = monotonic() + 12
        if direction == "stdin":
            assert child.stdin.write(b"1\n") == 2
            while not (bundle / "next-stdin-line").exists():
                assert child.poll() is None and monotonic() < deadline
                sleep(.01)
        else:
            available = w.DWORD()
            pipe = msvcrt.get_osfhandle(child.stdout.fileno())
            while available.value < 4096:
                assert child.poll() is None and monotonic() < deadline
                assert api.PeekNamedPipe(pipe, None, 0, None, c.byref(available), None)
                sleep(.01)
            prefix = child.stdout.read(4096)
            assert len(prefix) == 4096
        sleep(.2)
        assert child.poll() is None
        started = monotonic()
        child.send_signal(signal.CTRL_BREAK_EVENT)
        try:
            child.wait(timeout=3)
            exited_stalled = True
        except subprocess.TimeoutExpired:
            exited_stalled = False
            child.kill()
            child.wait(timeout=5)
        elapsed = monotonic() - started
        # Only touch the peer handles again after the process has exited.
        if child.stdin is not None:
            child.stdin.close()
            child.stdin = None
        tail, error = child.communicate(timeout=10)
        (directory / "observed-stdout").write_bytes(prefix + tail)
        print(json.dumps(dict(exited_stalled=exited_stalled, elapsed=elapsed, exit=child.returncode,
                              stderr=error.decode(errors="replace"), prefix_before_signal=len(prefix))))
    finally:
        if child.poll() is None:
            child.kill()
            child.wait(timeout=5)
"""


@pytest.mark.skipif(sys.platform != "win32", reason="real Windows console and anonymous pipes")
@pytest.mark.parametrize("direction,encoders", [("stdin", 0), ("stdout", 0), ("stdout", 2)])
def test_windows_ctrl_break_exits_while_pipe_peer_stays_stalled(tmp_path, direction, encoders):
    bundle = _build(tmp_path)
    (tmp_path / "scratch").mkdir()
    receipt, result = tmp_path / "receipt.json", tmp_path / "result.jsonl"
    old_receipt, old_result = b"previous receipt", b"previous result"
    receipt.write_bytes(old_receipt)
    result.write_bytes(old_result)
    requests = b"2\n1\n" * 15000
    (tmp_path / "requests").write_bytes(requests)
    options = ("--stats", receipt)
    if direction == "stdin":
        before = "        yield int(line)"
        _change_writer(bundle, before, before + "\n        Path('next-stdin-line').touch()")
        options += ("--output", result)
    command = _command(*options, encoders=encoders, chunk=512)
    startup = subprocess.STARTUPINFO()
    startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    startup.wShowWindow = subprocess.SW_HIDE
    result_host = subprocess.run(
        [sys.executable, "-B", "-S", "-c", _WINDOWS_PIPE_CANCEL_HOST,
         direction, str(tmp_path), str(bundle), json.dumps(command)],
        capture_output=True, timeout=40, creationflags=subprocess.CREATE_NEW_CONSOLE, startupinfo=startup,
    )
    assert result_host.returncode == 0, result_host.stderr
    observed = json.loads(result_host.stdout)
    print(json.dumps(dict(direction=direction, encoders=encoders, **observed)))
    assert observed["exited_stalled"], observed
    assert observed["exit"] and "selector output cancelled" in observed["stderr"], observed
    assert receipt.read_bytes() == old_receipt and result.read_bytes() == old_result
    assert not list(tmp_path.glob(".selector-*.tmp")) and not list((tmp_path / "scratch").iterdir())
    output = (tmp_path / "observed-stdout").read_bytes()
    if direction == "stdin":
        assert not output
        retry = _cli(bundle, b"2\n1\n", *options, encoders=encoders, chunk=512)
        assert retry.returncode == 0, retry.stderr
        assert json.loads(receipt.read_bytes())["written_rows"] == 2
    else:
        original = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "cpu"],
                                           input=requests, cwd=bundle)
        assert 0 < observed["prefix_before_signal"] <= len(output) < len(original)
        assert original.startswith(output)
        retry = _cli(bundle, requests, *options, encoders=encoders, chunk=512)
        assert retry.returncode == 0, retry.stderr
        assert retry.stdout == original and json.loads(receipt.read_bytes())["written_rows"] == 30000


def test_sigterm_after_stdout_prefix_has_no_receipt_or_replay(tmp_path):
    bundle = _build(tmp_path)
    before = '            call(_write, consumer, data.decode("ascii"))'
    _change_writer(bundle, before, before + "\n            call(consumer.flush)\n"
                   "            signal.raise_signal(signal.SIGTERM)")
    request = b"1\n2\n" * 2000
    original = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "cpu"],
                                       input=request, cwd=bundle)
    receipt = tmp_path / "receipt.json"
    run = _cli(bundle, request, "--stats", receipt, chunk=128)
    assert run.returncode and b"cancelled" in run.stderr
    assert 0 < len(run.stdout) < len(original) and original.startswith(run.stdout)
    assert not receipt.exists()


@pytest.mark.parametrize("fail", [False, True])
def test_stdout_exit_status_tracks_receipt_publication(tmp_path, fail):
    bundle = _build(tmp_path)
    before = 'if __name__ == "__main__":'
    _change_writer(bundle, before, f"""
original_replace = os.replace
def replace_receipt(source, target):
    if {fail}:
        raise OSError("injected receipt publication failure")
    original_replace(source, target)
    signal.raise_signal(signal.SIGTERM)
os.replace = replace_receipt

""" + before)
    request = b"2\n1\n2\n"
    original = subprocess.check_output([sys.executable, "-B", "-S", "batch.py", "cpu"],
                                       input=request, cwd=bundle)
    receipt = tmp_path / "receipt.json"
    run = _cli(bundle, request, "--stats", receipt)
    assert run.stdout == original
    if fail:
        assert run.returncode and b"receipt publication failed" in run.stderr and not receipt.exists()
    else:
        assert run.returncode == 0, run.stderr
        assert json.loads(receipt.read_bytes())["delivery_complete"]


def test_slow_consumer_keeps_fixed_block_peaks_at_tenfold_input(tmp_path):
    bundle = _build(tmp_path)
    peaks = []
    for size in (3000, 30000):
        source = tmp_path / "requests"
        source.write_bytes(b"1\n2\n" * (size // 2))
        stats = tmp_path / "receipt.json"
        expected = subprocess.check_output(
            [sys.executable, "-B", "-S", "batch.py", "cpu"], cwd=bundle, input=source.read_bytes())
        digest = sha256()
        with source.open("rb") as requests, subprocess.Popen(
            _command("--stats", stats, encoders=2, chunk=128), cwd=bundle,
            stdin=requests, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        ) as process:
            while block := process.stdout.read(4096):
                digest.update(block)
                sleep(.002)
            assert process.wait(timeout=10) == 0, process.stderr.read()
        assert digest.digest() == sha256(expected).digest()
        receipt = json.loads(stats.read_bytes())
        assert receipt["written_rows"] == size
        peaks.append(tuple(receipt[key] for key in
                           ("production_peak_rows", "encoder_queue_peak_blocks", "delivery_peak_bytes")))
    assert peaks == [(128, 2, 65536), (128, 2, 65536)]


@pytest.mark.skipif(sys.platform != "linux", reason="external cooperative SIGTERM on Linux")
@pytest.mark.parametrize("request_size", [1, 3])
def test_sigterm_aborts_pending_encoder_and_cleans_the_stage(tmp_path, request_size):
    bundle = _build(tmp_path)
    before = "        response = (number, _encode(rows, width, newline), perf_counter_ns())"
    _change_writer(bundle, before, """        from time import sleep
        Path("encoder.starting").write_text(str(os.getpid()))
        os.replace("encoder.starting", "encoder.pid")
        sleep(60)
""" + before)
    path = tmp_path / "result.jsonl"
    path.write_bytes(b"existing")
    with subprocess.Popen(_command("--output", path, encoders=1), cwd=bundle,
                          stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE) as process:
        process.stdin.write(b"1\n" * request_size)
        process.stdin.close()
        marker = bundle / "encoder.pid"
        deadline = monotonic() + 10
        while not marker.exists() and monotonic() < deadline and process.poll() is None:
            sleep(.01)
        try:
            assert marker.exists()
            encoder = int(marker.read_text())
        finally:
            if process.poll() is None:
                process.send_signal(signal.SIGTERM)
        assert process.wait(timeout=10)
        assert b"cancelled" in process.stderr.read() and not process.stdout.read()
    with pytest.raises(ProcessLookupError):
        os.kill(encoder, 0)
    assert path.read_bytes() == b"existing"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["generated", "result.jsonl"]
