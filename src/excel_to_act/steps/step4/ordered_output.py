"""Bounded ordered JSON lines for the generated selector CLI."""

from array import array
from collections import deque
from concurrent.futures import ThreadPoolExecutor, wait
from contextlib import ExitStack, closing, contextmanager, suppress
from errno import EINVAL
from hashlib import file_digest, sha256
from itertools import chain
import json
import math
import os
from pathlib import Path
import pickle
from shutil import disk_usage
import signal
from stat import FILE_ATTRIBUTE_READONLY, S_ISFIFO, S_ISREG
import subprocess
import sys
from tempfile import TemporaryFile, gettempdir, mkstemp
from time import perf_counter_ns


def _fixed_row(row, width):
    return type(row) in (list, tuple) and len(row) == width and all(
        (type(v) is float and math.isfinite(v)) or (type(v) is int and v.bit_length() < 1024)
        for v in row)


def _encode(rows, width, newline):
    started = perf_counter_ns()
    if all(_fixed_row(row, width) for row in rows):
        return _encode_numeric(rows, newline, started)
    lines, values = [], array("d")
    for row in rows:
        lines.append(json.dumps(row, allow_nan=False))
        values.extend(array("d", row))
    return (newline.join(lines) + newline).encode("ascii"), values.tobytes(), perf_counter_ns() - started, 0


def _encode_numeric(rows, newline, started):
    # Only exact numeric arrays can contain the separators used here.
    payload = (json.dumps(rows, allow_nan=False)[1:-1].replace("], [", "]" + newline + "[")
               + newline).encode("ascii")
    encoded = perf_counter_ns()
    raw = array("d", chain.from_iterable(rows)).tobytes()
    return payload, raw, encoded - started, perf_counter_ns() - encoded


def write_chunks(rows, stream, chunk_rows, width):
    if type(chunk_rows) is not int or chunk_rows < 1:
        raise ValueError("chunk_rows must be positive")
    digest = sha256()
    block = []

    def flush_block():
        if block:
            payload, raw, _, _ = _encode_numeric(block, "\n", perf_counter_ns())
            _write(stream, payload.decode("ascii"))
            digest.update(raw)
            block.clear()

    pending = iter(rows)
    while True:
        try:
            row = next(pending)
        except StopIteration:
            break
        except BaseException:
            flush_block()
            raise
        if _fixed_row(row, width):
            block.append(tuple(row))
            if len(block) == chunk_rows:
                flush_block()
        else:
            flush_block()
            _write(stream, json.dumps(row, allow_nan=False) + "\n")
            digest.update(array("d", row))
    flush_block()
    return digest.hexdigest()


def _write(stream, value):
    if stream.write(value) != len(value):
        raise OSError("incomplete selector output write")


def _child(parent):
    if sys.platform == "linux":
        import ctypes

        if ctypes.CDLL(None, use_errno=True).prctl(1, signal.SIGKILL, 0, 0, 0) or os.getppid() != parent:
            raise RuntimeError("could not bind encoder lifetime to selector process")
    inp, out = sys.stdin.buffer, sys.stdout.buffer
    while inp.peek(1):
        number, rows, width, newline = pickle.load(inp)
        response = (number, _encode(rows, width, newline), perf_counter_ns())
        pickle.dump(response, out, protocol=pickle.HIGHEST_PROTOCOL)
        out.flush()
        del rows, response


def _exchange(process, number, rows, width, newline):
    started = perf_counter_ns()
    try:
        pickle.dump((number, rows, width, newline), process.stdin, protocol=pickle.HIGHEST_PROTOCOL)
        process.stdin.flush()
        returned, encoded, finished = pickle.load(process.stdout)
    except (EOFError, OSError, pickle.PickleError) as exc:
        raise RuntimeError(f"selector encoder failed for block {number}") from exc
    if returned != number:
        raise RuntimeError("selector encoder returned a different block")
    return encoded, finished, perf_counter_ns() - started


def _stop(process):
    try:
        if process.poll() is None:
            process.kill()
            process.wait(timeout=5)
    finally:
        for pipe in (process.stdin, process.stdout):
            with suppress(OSError):
                pipe.close()


def _encode_in_order(chunks, width, newline, encoders, stats, *, inline_exchange=False):
    if encoders == 0:
        for rows in chunks:
            stats["production_peak_rows"] = max(stats["production_peak_rows"], len(rows))
            stats["encoder_queue_peak_blocks"] = 1
            yield len(rows), _encode(rows, width, newline)
        return

    with ExitStack() as cleanup:
        pool = None if inline_exchange else cleanup.enter_context(ThreadPoolExecutor(max_workers=encoders))
        processes = []
        # Avoid a second process per encoder from the Windows venv redirector.
        python = sys._base_executable if sys.platform == "win32" else sys.executable
        for _ in range(encoders):
            process = subprocess.Popen(
                [python, "-I", "-B", "-S", __file__, str(os.getpid())],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
            )
            cleanup.callback(_stop, process)
            processes.append(process)
        pending = deque()
        max_finished = 0

        def collect():
            nonlocal max_finished
            size, future = pending.popleft()
            started = perf_counter_ns()
            encoded, finished, exchange_ns = future.result()
            stats["ordered_wait_ns"] += perf_counter_ns() - started
            stats["encoder_exchange_ns"] += exchange_ns
            if finished < max_finished:
                stats["out_of_order_blocks"] += 1
            max_finished = max(max_finished, finished)
            return size, encoded

        for number, rows in enumerate(chunks):
            stats["production_peak_rows"] = max(stats["production_peak_rows"], len(rows))
            process = processes[number % encoders]
            if pool is None:
                encoded, _, exchange_ns = _exchange(process, number, rows, width, newline)
                stats["encoder_exchange_ns"] += exchange_ns
                stats["encoder_queue_peak_blocks"] = 1
                yield len(rows), encoded
                continue
            if len(pending) == encoders:
                yield collect()
            pending.append((len(rows), pool.submit(_exchange, process, number, rows, width, newline)))
            stats["encoder_queue_peak_blocks"] = max(stats["encoder_queue_peak_blocks"], len(pending))
        while pending:
            yield collect()
        for process in processes:
            process.stdin.close()
            if process.wait(timeout=5):
                raise RuntimeError("selector encoder did not exit successfully")


def _request_lines(stream, cancelled):
    while True:
        if cancelled is not None and cancelled.is_set():
            raise KeyboardInterrupt
        line = stream.readline(65537)
        if not line:
            return
        if len(line) > 65536:
            raise ValueError("selector input line exceeds the streaming budget")
        yield int(line)


def _stage_requests(selectors, bounds, stream, limit):
    lower, upper = bounds
    rows, invalid = 0, False
    block = array("Q")
    for selector in selectors:
        # The legacy CLI parses every line before it reports an out-of-range selector.
        if invalid or type(selector) is not int or not lower <= selector <= upper:
            invalid = True
            continue
        rows += 1
        if 8 * rows > limit:
            raise ValueError("selector input exceeds the temporary byte budget")
        block.append(selector)
        if len(block) == 8192:
            _write(stream, block.tobytes())
            del block[:]
    if invalid or not rows:
        raise ValueError("invalid selector batch")
    _write(stream, block.tobytes())
    stream.seek(0)
    return rows


def _read_requests(stream, size):
    while data := stream.read(8 * size):
        part = array("Q")
        part.frombytes(data)
        yield part


@contextmanager
def _staging_file(destination, directory):
    if destination is None:
        with TemporaryFile(dir=directory) as stream:
            yield stream, None
        return
    fd, name = mkstemp(dir=directory, prefix=".selector-", suffix=".tmp")
    try:
        with os.fdopen(fd, "w+b") as stream:
            yield stream, Path(name)
    finally:
        Path(name).unlink(missing_ok=True)


def _sync(stream):
    stream.flush()
    os.fsync(stream.fileno())


def _backup_path(path):
    fd, name = mkstemp(dir=path.parent, prefix=".selector-", suffix=".tmp")
    os.close(fd)
    path = Path(name)
    path.unlink()
    return path


@contextmanager
def _flock_directory(directory):
    import fcntl

    fd = os.open(directory, os.O_RDONLY | os.O_DIRECTORY)
    try:
        try:
            fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            raise BlockingIOError(f"selector publication directory busy: {directory}") from None
        yield
    finally:
        os.close(fd)


@contextmanager
def _mutex_directory(directory):
    import ctypes as c
    from ctypes import wintypes as w

    api = c.WinDLL("kernel32", use_last_error=True)
    api.CreateMutexW.argtypes = (c.c_void_p, w.BOOL, w.LPCWSTR)
    api.CreateMutexW.restype = w.HANDLE
    api.WaitForSingleObject.argtypes = (w.HANDLE, w.DWORD)
    api.WaitForSingleObject.restype = w.DWORD
    api.ReleaseMutex.argtypes = (w.HANDLE,)
    api.CloseHandle.argtypes = (w.HANDLE,)
    key = sha256(os.fsencode(os.path.normcase(directory))).hexdigest()
    handle = api.CreateMutexW(None, False, "Global\\ExcelToActSelectorPublish-" + key)
    if not handle:
        raise c.WinError(c.get_last_error())
    try:
        status = api.WaitForSingleObject(handle, 0)
        if status == 258:  # WAIT_TIMEOUT
            raise BlockingIOError(f"selector publication directory busy: {directory}")
        if status not in (0, 128):  # WAIT_OBJECT_0 or WAIT_ABANDONED
            raise c.WinError(c.get_last_error())
        try:
            yield
        finally:
            api.ReleaseMutex(handle)
    finally:
        api.CloseHandle(handle)


@contextmanager
def _publication_locks(*destinations):
    directories = sorted({path.parent.resolve() for path in destinations if path is not None})
    lock = _mutex_directory if sys.platform == "win32" else _flock_directory
    with ExitStack() as held:
        for directory in directories:
            held.enter_context(lock(directory))
        yield


def _ordinary_destination(path):
    if path is None:
        return None
    try:
        info = path.lstat()
    except FileNotFoundError:
        return None
    if not S_ISREG(info.st_mode):
        raise ValueError(f"expected an ordinary file destination: {path}")
    if sys.platform == "win32" and info.st_file_attributes & FILE_ATTRIBUTE_READONLY:
        raise PermissionError(f"selector destination is read-only: {path}")
    return info


def _check_destinations(output, receipt, consumer):
    _ordinary_destination(output)
    receipt_info = _ordinary_destination(receipt)
    if output is None and receipt_info is not None:
        stdout_info = os.fstat(consumer.fileno())
        if S_ISREG(stdout_info.st_mode) and os.path.samestat(stdout_info, receipt_info):
            raise ValueError("selector stdout and receipt must use different files")


def _publish_pair(replacement, output, receipt, stats, check_cancelled):
    previous_output, previous_stats = _backup_path(output), _backup_path(stats)
    try:
        if os.path.lexists(output):
            os.link(output, previous_output, follow_symlinks=False)
        if os.path.lexists(stats):
            os.replace(stats, previous_stats)
        check_cancelled()
        os.replace(replacement, output)
        check_cancelled()
        os.replace(receipt, stats)
    except BaseException:
        try:
            # A missing stage means its atomic replacement already happened.
            if not replacement.exists():
                if os.path.lexists(previous_output):
                    os.replace(previous_output, output)
                else:
                    output.unlink(missing_ok=True)
            if os.path.lexists(previous_stats):
                os.replace(previous_stats, stats)
            elif not receipt.exists():
                stats.unlink(missing_ok=True)
        except OSError as exc:
            raise OSError(f"selector publication rollback failed; check {previous_output} and {previous_stats}: "
                          f"{exc}") from exc
        previous_output.unlink(missing_ok=True)
        raise
    previous_output.unlink(missing_ok=True)
    previous_stats.unlink(missing_ok=True)


def _copy_to_stdout(prepared, consumer, call):
    try:
        while data := prepared.read(65536):
            call(_write, consumer, data.decode("ascii"))
        call(consumer.flush)
    except (OSError, KeyboardInterrupt) as exc:
        # Prevent a second flush to a failed consumer during interpreter shutdown.
        if consumer is sys.stdout:
            with open(os.devnull, "wb") as sink:
                os.dup2(sink.fileno(), consumer.fileno())
        # The Windows CRT can report a closed redirected stdout as EINVAL.
        if sys.platform == "win32" and isinstance(exc, OSError) and exc.errno == EINVAL:
            raise BrokenPipeError("selector output consumer closed") from exc
        raise


@contextmanager
def _pipe_io(stream, memory_limit, memory_used):
    if sys.platform != "win32" or not S_ISFIFO(os.fstat(stream.fileno()).st_mode):
        yield (lambda operation, *args: operation(*args)), None
        return

    import ctypes as c
    from ctypes import wintypes as w
    from msvcrt import get_osfhandle
    from threading import Event, get_native_id

    # The single I/O thread is scoped to this phase. The process job still limits its memory and CPU.
    api = c.WinDLL("kernel32", use_last_error=True)
    api.OpenThread.argtypes = (w.DWORD, w.BOOL, w.DWORD)
    api.OpenThread.restype = w.HANDLE
    api.CancelSynchronousIo.argtypes = (w.HANDLE,)
    api.CancelIoEx.argtypes = (w.HANDLE, c.c_void_p)
    api.CloseHandle.argtypes = (w.HANDLE,)
    if memory_used() + (2 << 20) > memory_limit:
        raise ValueError("selector pipe I/O thread cannot fit the memory budget")

    pipe = get_osfhandle(stream.fileno())
    handle = None
    cancelled = Event()

    try:
        with ThreadPoolExecutor(max_workers=1) as pool:
            def call(operation, *args):
                start = Event()

                def run():
                    nonlocal handle
                    start.wait()
                    if cancelled.is_set():
                        return None
                    if handle is None:
                        handle = api.OpenThread(1, False, get_native_id())  # THREAD_TERMINATE
                        if not handle:
                            raise c.WinError(c.get_last_error())
                    return operation(*args)

                pending = None
                try:
                    pending = pool.submit(run)
                    start.set()
                    # Return control to Python regularly even when the pipe call is blocked.
                    while not pending.done():
                        wait((pending,), timeout=.05)
                    return pending.result()
                except KeyboardInterrupt:
                    # No operation runs until submit has returned its future to this thread.
                    cancelled.set()
                    start.set()
                    if pending is not None and not pending.cancel():
                        while not pending.done():
                            with suppress(KeyboardInterrupt):
                                if handle and not api.CancelSynchronousIo(handle) and c.get_last_error() != 1168:
                                    api.CancelIoEx(pipe, None)
                                # ERROR_NOT_FOUND can mean the worker has not entered its next pipe call yet.
                                wait((pending,), timeout=.01)
                    raise

            yield call, cancelled
    finally:
        if handle:
            api.CloseHandle(handle)


def _admit_memory(runner, options, count, encoders, exchange_threads, limits, memory_used):
    plan = runner.plan
    width = len(plan["targets"])
    block_rows = min(count, options.chunk_rows)
    pointer = sys.getsizeof([None]) - sys.getsizeof([])
    scalar = max(sys.getsizeof(0.0), sys.getsizeof((1 << 1024) - 1))
    row_bytes = sys.getsizeof([]) + (width + 2) * pointer + width * scalar
    # Model rows coexist with JSON text copies, the binary64 stream and IPC replies.
    codec_bytes = block_rows * (4 * (312 * width + 2) + 16 * width)
    calculation_rows, device_buffers = block_rows, 0
    if options.mode != "cpu" and plan["device_targets"]:
        capacity = runner._device_capacity(count)
        calculation_rows = max(block_rows, min(count, capacity))
        device_buffers = 24 * (plan["cached"] + capacity * (plan["inputs"] + len(plan["device_targets"]) + 1))
    memory_now = memory_used()
    per_process = limits.get("per_process_limit_bytes")
    thread_bytes = (8 if per_process is not None else 1) << 20
    worker_base = _proc_memory(1) if limits["memory_accounting"] == "linux_cgroup_memory_max" else memory_now
    worker_bytes = worker_base + block_rows * row_bytes + codec_bytes + (1 << 20) if encoders else 0
    other_bytes = ((1 << 20) + exchange_threads * thread_bytes + device_buffers
                   + calculation_rows * (row_bytes + 24)
                   + (encoders + 1) * (block_rows * row_bytes + codec_bytes))
    parent_bytes = memory_now + other_bytes + (plan["cpu_steps"] + plan["device_steps"]) * (scalar + pointer)
    if per_process is None:
        ceiling = limits.get("cgroup_limit_bytes", options.memory_bytes)
        fits = parent_bytes + encoders * worker_bytes <= ceiling
    else:
        fits = max(parent_bytes, worker_bytes) <= per_process
    if not fits:
        raise ValueError("selector block and in-flight buffers cannot fit the memory budget")
    return dict(memory_preflight_used_bytes=memory_now, memory_planned_parent_bytes=parent_bytes,
                memory_planned_encoder_bytes=worker_bytes,
                memory_planned_other_bytes=other_bytes + (encoders * worker_bytes if per_process is None else 0))


def _write_batch(snapshot, open_model, source, consumer, options, limits, memory_used, begin_publish):
    started = perf_counter_ns()
    plan, _ = snapshot
    width = len(plan["targets"])
    directory = options.output.parent if options.output is not None else gettempdir()
    newline = os.linesep if options.output is not None else "\n"
    input_limit = min(options.temp_bytes, disk_usage(directory).free)
    metrics = dict.fromkeys((
        "calculation_ns", "encode_ns", "binary64_pack_ns", "binary64_hash_ns", "stage_write_ns",
        "encoder_exchange_ns", "ordered_wait_ns", "out_of_order_blocks", "blocks", "written_rows",
        "production_peak_rows", "encoder_queue_peak_blocks"), 0)
    # Acquire publication locks after staging and keep them through staging cleanup.
    with ExitStack() as publication, TemporaryFile(dir=directory) as requests, ExitStack() as cleanup:
        with _pipe_io(source, options.memory_bytes, memory_used) as (read, cancelled):
            count = read(_stage_requests, _request_lines(source, cancelled), plan["bounds"], requests, input_limit)
        input_bytes = count * 8
        # A finite binary64-convertible integer has at most 309 digits plus its sign.
        output_upper = count * (312 * width + len(newline))
        receipt_upper = (16384 + len(json.dumps(plan["device_targets"])) + len(json.dumps(limits))
                         if options.stats is not None else 0)
        if input_bytes + output_upper + receipt_upper > options.temp_bytes:
            raise ValueError("selector output upper bound exceeds the temporary byte budget")
        shared_volume = options.stats is None or os.stat(directory).st_dev == os.stat(options.stats.parent).st_dev
        if output_upper + (receipt_upper if shared_volume else 0) > disk_usage(directory).free:
            raise ValueError("selector output exceeds available temporary space on the result volume")
        if not shared_volume and receipt_upper > disk_usage(options.stats.parent).free:
            raise ValueError("selector receipt exceeds available temporary space on the receipt volume")
        encoders = min(options.encoders, (count + options.chunk_rows - 1) // options.chunk_rows)
        # A single block has no exchange to overlap and need not map a pthread stack under RLIMIT_AS.
        inline_exchange = (limits["memory_accounting"] == "address_space" and encoders == 1
                           and count <= options.chunk_rows
                           and (options.mode == "cpu" or not plan["device_targets"] or count <= plan["tile"]))
        if limits["memory_accounting"] == "address_space":
            limits["per_process_limit_bytes"] = _address_space_limit(options.memory_bytes // (encoders + 1))
        model_scope = cleanup.enter_context(ExitStack())
        load_started = perf_counter_ns()
        runner = model_scope.enter_context(open_model(snapshot))
        model_load_ns = perf_counter_ns() - load_started
        reuse_scope = None
        while True:
            try:
                planned = _admit_memory(runner, options, count, encoders, 0 if inline_exchange else encoders,
                                        limits, memory_used)
                if options.reuse:
                    reuse_scope = model_scope.enter_context(runner.ordered_reuse(options, planned, limits))
                break
            except ValueError:
                if not options.automatic_memory or options.chunk_rows == 1:
                    raise
                options.chunk_rows = max(1, options.chunk_rows // 2)
        metrics.update(planned)
        metrics.update(preflight_ns=perf_counter_ns() - started - model_load_ns, model_load_ns=model_load_ns,
                       input_spool_bytes=input_bytes,
                       output_upper_bytes=output_upper, receipt_upper_bytes=receipt_upper,
                       encoders=encoders, chunk_rows=options.chunk_rows)
        output, replacement = cleanup.enter_context(_staging_file(options.output, directory))
        ordered = runner._ordered_rows(lambda size: _read_requests(requests, min(size, count)),
                                       count, options.mode, options.chunk_rows, reuse_scope)

        def calculate():
            while True:
                tick = perf_counter_ns()
                rows = next(ordered, None)
                metrics["calculation_ns"] += perf_counter_ns() - tick
                if rows is None:
                    break
                yield rows

        value_digest, file_hash = sha256(), sha256()
        output_bytes = 0
        encoded = cleanup.enter_context(closing(
            _encode_in_order(calculate(), width, newline, encoders, metrics, inline_exchange=inline_exchange)))
        for size, (payload, raw, encode_ns, pack_ns) in encoded:
            if output_bytes + len(payload) > output_upper:
                raise ValueError("selector output exceeds the temporary byte budget")
            tick = perf_counter_ns()
            value_digest.update(raw)
            metrics["binary64_hash_ns"] += perf_counter_ns() - tick
            tick = perf_counter_ns()
            _write(output, payload)
            file_hash.update(payload)
            metrics["stage_write_ns"] += perf_counter_ns() - tick
            output_bytes += len(payload)
            metrics["encode_ns"] += encode_ns
            metrics["binary64_pack_ns"] += pack_ns
            metrics["blocks"] += 1
            metrics["written_rows"] += size
            if metrics["blocks"] == 1:
                metrics["first_staged_block_ns"] = perf_counter_ns() - started
            del payload, raw
        if metrics["written_rows"] != count:
            raise RuntimeError("selector output row count differs from preflight")
        tick = perf_counter_ns()
        _sync(output)
        output.seek(0)
        if file_digest(output, "sha256").digest() != file_hash.digest():
            raise OSError("selector output failed staged file verification")
        verified = perf_counter_ns()
        model_scope.close()
        metrics.update(stage_verify_ns=verified - tick, model_close_ns=perf_counter_ns() - verified,
                       calculation_complete=True,
                       staging_complete=True, output_spool_bytes=output_bytes,
                       temp_input_output_write_bytes=input_bytes + output_bytes,
                       temp_receipt_write_accounting="receipt_file_size" if options.stats is not None else "none",
                       temp_read_bytes=input_bytes + output_bytes * (2 if replacement is None else 1),
                       output_sha256=value_digest.hexdigest(), staged_file_sha256=file_hash.hexdigest(),
                       memory_limit_bytes=options.memory_bytes, temp_limit_bytes=options.temp_bytes,
                       calculation_peak_rows=min(count, runner.stats.get("capacity", options.chunk_rows)),
                       delivery_peak_bytes=min(65536, output_bytes) if replacement is None else 0,
                       ready_to_deliver_ns=perf_counter_ns() - started, **limits)
        if replacement is not None:
            metrics["output_file_sha256"] = metrics["staged_file_sha256"]
            output.close()
        receipt_path, receipt_bytes = None, 0
        if options.stats is not None:
            receipt, receipt_path = cleanup.enter_context(_staging_file(options.stats, options.stats.parent))
            data = (json.dumps({**runner.stats, **metrics, "delivery_complete": True}, allow_nan=False)
                    + "\n").encode("ascii")
            if len(data) > receipt_upper:
                raise ValueError("selector receipt exceeds the temporary byte budget")
            _write(receipt, data)
            _sync(receipt)
            receipt.close()
            receipt_bytes = len(data)
        if replacement is not None:
            publication.enter_context(_publication_locks(options.output, options.stats))
            _check_destinations(options.output, options.stats, consumer)
            check_cancelled = begin_publish()
            check_cancelled()
            if receipt_path is None:
                os.replace(replacement, options.output)
            else:
                _publish_pair(replacement, options.output, receipt_path, options.stats, check_cancelled)
        else:
            output.seek(0)
            with _pipe_io(consumer, options.memory_bytes, memory_used) as (write, _):
                _copy_to_stdout(output, consumer, write)
            check_cancelled = begin_publish()
            if receipt_path is not None:
                try:
                    publication.enter_context(_publication_locks(options.stats))
                    _check_destinations(None, options.stats, consumer)
                    check_cancelled()
                    os.replace(receipt_path, options.stats)
                except (OSError, ValueError) as exc:
                    raise OSError(f"selector stdout delivered, but receipt publication failed: {exc}") from exc
        runner.stats.update(metrics, delivery_complete=True, temp_receipt_write_bytes=receipt_bytes,
                            temp_write_bytes=input_bytes + output_bytes + receipt_bytes)


def _existing_memory_limit(requested):
    import re

    membership = next((line[3:] for line in Path("/proc/self/cgroup").read_text().splitlines()
                       if line.startswith("0::")), None)
    if membership is None:
        return None
    path = Path(membership)
    for line in Path("/proc/self/mountinfo").read_text().splitlines():
        fields, fs = line.split(" - ", 1)
        if fs.split()[0] != "cgroup2":
            continue
        root, mount = (Path(re.sub(r"\\([0-7]{3})", lambda m: chr(int(m[1], 8)), name))
                       for name in fields.split()[3:5])
        if not path.is_relative_to(root) or ".." in path.parts:
            continue
        group = mount / path.relative_to(root)
        try:
            if str(os.getpid()) not in (group / "cgroup.procs").read_text().splitlines():
                continue
            governing = None
            while True:
                try:
                    limit = (group / "memory.max").read_text().strip()
                except FileNotFoundError:
                    limit = ""
                if limit.isdigit() and (governing is None or int(limit) < governing[0]):
                    governing = (int(limit), group)
                if group == mount:
                    break
                group = group.parent
            if governing is not None and governing[0] <= requested:
                ceiling, group = governing
                usage = group / "memory.current"
                if int(usage.read_text()) >= ceiling:
                    raise ValueError("selector memory budget is already exhausted in this cgroup")
                return ceiling, usage
        except OSError:
            continue
    return None


def _proc_memory(column=0):
    return int(Path("/proc/self/statm").read_text().split()[column]) * os.sysconf("SC_PAGE_SIZE")


def _address_space_limit(ceiling):
    import resource

    limit, hard = resource.getrlimit(resource.RLIMIT_AS)
    if limit != resource.RLIM_INFINITY:
        ceiling = min(ceiling, limit)
    if ceiling <= _proc_memory():
        raise ValueError("selector memory budget cannot cover interpreter startup per process")
    resource.setrlimit(resource.RLIMIT_AS, (ceiling, hard))
    return ceiling


def _limits(memory, cpus, processes):
    if sys.platform == "win32":
        return _windows_limits(memory, cpus, processes)
    if sys.platform != "linux":
        raise RuntimeError("streaming resource budgets are unavailable on this platform")
    available = sorted(os.sched_getaffinity(0))
    if cpus > len(available):
        raise ValueError("selector CPU budget exceeds available logical CPUs")
    if len(list(Path("/proc/self/task").iterdir())) != 1:
        raise RuntimeError("cannot establish the selector CPU budget after threads have started")
    affinity = available[:cpus]
    os.sched_setaffinity(0, affinity)
    group = _existing_memory_limit(memory)
    if group is not None:
        ceiling, usage = group
        return (dict(memory_accounting="linux_cgroup_memory_max", cgroup_limit_bytes=ceiling, cpu_ids=affinity),
                lambda: int(usage.read_text()))
    ceiling = _address_space_limit(memory)
    return dict(memory_accounting="address_space", per_process_limit_bytes=ceiling, cpu_ids=affinity), _proc_memory


def _windows_limits(memory, cpus, processes):
    import ctypes as c
    from ctypes import wintypes as w

    class Basic(c.Structure):
        _fields_ = [("process_time", c.c_longlong), ("job_time", c.c_longlong), ("flags", w.DWORD),
                    ("min_working_set", c.c_size_t), ("max_working_set", c.c_size_t),
                    ("active", w.DWORD), ("affinity", c.c_size_t), ("priority", w.DWORD),
                    ("scheduling", w.DWORD)]

    class Extended(c.Structure):
        _fields_ = [("basic", Basic), ("io", c.c_ulonglong * 6), ("process_memory", c.c_size_t),
                    ("job_memory", c.c_size_t), ("peak_process_memory", c.c_size_t),
                    ("peak_job_memory", c.c_size_t)]

    class Memory(c.Structure):
        _fields_ = [("size", w.DWORD), ("faults", w.DWORD), ("counters", c.c_size_t * 8),
                    ("private", c.c_size_t)]

    api = c.WinDLL("kernel32", use_last_error=True)
    api.GetCurrentProcess.restype = w.HANDLE
    api.GetProcessAffinityMask.argtypes = (w.HANDLE, c.c_void_p, c.c_void_p)
    api.K32GetProcessMemoryInfo.argtypes = (w.HANDLE, c.c_void_p, w.DWORD)
    api.CreateJobObjectW.restype = w.HANDLE
    api.SetInformationJobObject.argtypes = (w.HANDLE, c.c_int, c.c_void_p, w.DWORD)
    api.AssignProcessToJobObject.argtypes = (w.HANDLE, w.HANDLE)
    api.CloseHandle.argtypes = (w.HANDLE,)
    process = api.GetCurrentProcess()
    def memory_used():
        used = Memory()
        if not api.K32GetProcessMemoryInfo(process, c.byref(used), c.sizeof(used)):
            raise c.WinError(c.get_last_error())
        return used.private

    local, system = c.c_size_t(), c.c_size_t()
    if not api.GetProcessAffinityMask(process, c.byref(local), c.byref(system)):
        raise c.WinError(c.get_last_error())
    available = [i for i in range(local.value.bit_length()) if local.value & 1 << i]
    if cpus > len(available):
        raise ValueError("selector CPU budget exceeds available logical CPUs")
    if memory <= memory_used():
        raise ValueError("selector memory budget cannot cover interpreter startup")
    affinity = available[:cpus]
    job = api.CreateJobObjectW(None, None)
    if not job:
        raise c.WinError(c.get_last_error())
    info = Extended()
    # The process tree, including every encoder, shares one private-commit ceiling.
    info.basic.flags = 0x200 | 0x2000 | 0x10 | 0x8  # job memory, kill on close, affinity, active processes
    info.basic.affinity = sum(1 << i for i in affinity)
    info.basic.active = processes
    info.job_memory = memory
    if not (api.SetInformationJobObject(job, 9, c.byref(info), c.sizeof(info))
            and api.AssignProcessToJobObject(job, process)):
        error = c.WinError(c.get_last_error())
        api.CloseHandle(job)
        raise RuntimeError(f"could not enforce selector process tree budget: {error}")
    # Hold the non-inherited job handle until this isolated CLI process exits.
    return dict(memory_accounting="process_tree_private_commit", cpu_ids=affinity), memory_used


def cli_options(arguments):
    import argparse

    parser = argparse.ArgumentParser(prog="batch.py --stream")
    parser.add_argument("--mode", choices=("auto", "cpu", "require-device"), default="auto")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--stats", type=Path)
    parser.add_argument("--chunk-rows", type=int, default=1024)
    parser.add_argument("--encoders", type=int, default=0)
    parser.add_argument("--reuse", action="store_true")
    parser.add_argument("--cache-entries", type=int)
    parser.add_argument("--cpu-budget", type=int, required=True)
    parser.add_argument("--memory-bytes", type=int, required=True)
    parser.add_argument("--temp-bytes", type=int, required=True)
    options = parser.parse_args(arguments)
    options.automatic_memory = False
    options.resource_budget = None
    if (options.encoders < 0 or options.encoders >= options.cpu_budget
            or not all(0 < value <= sys.maxsize for value in (
                options.chunk_rows, options.cpu_budget, options.memory_bytes, options.temp_bytes))):
        parser.error("positive resource budgets and a CPU for calculation plus each encoder are required")
    if options.cache_entries is not None and (options.cache_entries < 0 or not options.reuse):
        parser.error("--cache-entries requires --reuse and a nonnegative integer")
    if options.output is not None and options.stats is not None and options.output.resolve() == options.stats.resolve():
        parser.error("output and receipt must use different paths")
    return options


def run_stream(read_plan, open_model, options):
    publishing = False
    cancellation_requested = False

    def interrupted(*_):
        nonlocal cancellation_requested
        if not publishing:
            raise KeyboardInterrupt
        cancellation_requested = True

    def begin_publish():
        nonlocal publishing
        # After the final atomic replacement, leave signals deferred through cleanup and exit.
        publishing = True

        def check_cancelled():
            if cancellation_requested:
                raise KeyboardInterrupt

        return check_cancelled

    signal.signal(signal.SIGINT, interrupted)
    signal.signal(signal.SIGTERM, interrupted)
    if hasattr(signal, "SIGBREAK"):
        signal.signal(signal.SIGBREAK, interrupted)
    try:
        for destination in (options.output, options.stats):
            if destination is not None and not destination.parent.is_dir():
                raise ValueError(f"expected an ordinary file destination: {destination}")
        _check_destinations(options.output, options.stats, sys.stdout)
        limits, memory_used = _limits(options.memory_bytes, options.cpu_budget, options.encoders + 1)
        if getattr(options, "resource_budget", None) is not None:
            limits["stream_resource_budget"] = options.resource_budget
        _write_batch(read_plan(), open_model, sys.stdin, sys.stdout, options,
                     limits, memory_used, begin_publish)
    except KeyboardInterrupt:
        raise SystemExit("selector output cancelled") from None
    except MemoryError:
        raise SystemExit("selector output exceeded the memory budget") from None
    except BrokenPipeError:
        raise SystemExit("selector output consumer closed") from None
    except (OSError, RuntimeError, ValueError, ArithmeticError) as exc:
        raise SystemExit(f"selector output failed: {exc}") from None


if __name__ == "__main__":
    _child(int(sys.argv[1]))
