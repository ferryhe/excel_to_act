"""Replayable byte budgets for selector research, shared with emitted Rust."""
import os
from pathlib import Path
from struct import calcsize, pack, unpack
import re
import sys

BUDGET_VERSION = "selector.resource_budget.v1"
# Keep staging and its budget at 8 KiB per buffer across Python's changing I/O defaults.
SELECTOR_BUFFER_BYTES = 8 * 1024
_MAX_BYTES = 2**64 - 1

# Both runtimes consume these assignments in order. All operands are unsigned bytes.
_INPUTS = ("available", "accounted", "granularity", "background_drop", "overhead",
           "restriction", "pending", "requested")
_RULES = (
    ("reserve", "add", "granularity", "background_drop"),
    ("reserved_bytes", "add", "reserve", "overhead"),
    ("system_remaining_bytes", "sub", "available", "reserved_bytes"),
    ("remaining_bytes", "min", "system_remaining_bytes", "restriction"),
    ("additional_bytes", "sub", "remaining_bytes", "pending"),
    ("effective_bytes", "add", "accounted", "additional_bytes"),
    ("shortfall_bytes", "sub", "requested", "additional_bytes"),
)


def _bytes(value):
    if type(value) is not int or not 0 <= value <= _MAX_BYTES:
        raise ValueError("resource budget quantities must be unsigned 64-bit byte counts")
    return value


def memory_budget(snapshot, *, memory_bytes=None, pending_bytes=0, minimum_bytes=0, overhead_bytes=0):
    """Apply the common rule, without probing, to a snapshot and simultaneous new work."""
    if snapshot["version"] != BUDGET_VERSION or snapshot["unit"] != "bytes":
        raise ValueError("unsupported resource budget snapshot")
    unknown = list(snapshot.get("unknown", ()))
    for field in ("available_bytes", "accounted_bytes", "granularity_bytes"):
        if snapshot.get(field) is None:
            unknown.append(field)
    drop = snapshot.get("background_drop_bytes")
    if drop is None:
        unknown.append("background_drop_bytes")
    limits = dict(snapshot["limits"])
    accounted = snapshot.get("accounted_bytes")
    if memory_bytes is not None:
        ceiling = _bytes(memory_bytes)
        if accounted is not None:
            limits["user"] = (_bytes(accounted), ceiling)
    restrictions = {key: max(0, _bytes(limit) - _bytes(used))
                    for key, (used, limit) in limits.items() if used is not None}
    blocked = tuple(name for name in unknown if name != "background_drop_bytes")
    unavailable = bool(blocked)
    granularity = _bytes(snapshot.get("granularity_bytes") or 0)
    values = dict(zip(_INPUTS, (
        0 if unavailable else _bytes(snapshot["available_bytes"]), _bytes(accounted or 0),
        granularity, granularity if drop is None else _bytes(drop), _bytes(overhead_bytes),
        min(restrictions.values(), default=_MAX_BYTES), _bytes(pending_bytes), _bytes(minimum_bytes),
    ), strict=True))
    operations = {"add": lambda left, right: min(_MAX_BYTES, left + right),
                  "sub": lambda left, right: max(0, left - right), "min": min}
    for key, op, left, right in _RULES:
        values[key] = operations[op](values[left], values[right])
    already_over = any(used is not None and used > limit for used, limit in limits.values())
    reason = ("measurement_unavailable" if unavailable else
              "existing_usage_exceeds_limit" if already_over else
              "simultaneous_work_exceeds_budget" if pending_bytes > values["remaining_bytes"] else
              "minimum_working_set_exceeds_budget" if values["shortfall_bytes"] else "admitted")
    scopes = {"system": values["system_remaining_bytes"], **restrictions}
    return {
        "version": BUDGET_VERSION, "unit": "bytes", "accounting": snapshot["accounting"],
        "accounted_bytes": accounted, "available_bytes": snapshot.get("available_bytes"),
        "reserved_bytes": values["reserved_bytes"], "system_remaining_bytes": values["system_remaining_bytes"],
        "granularity_bytes": snapshot.get("granularity_bytes"), "background_drop_bytes": drop,
        "scope_limits": {name: [used, limit] for name, (used, limit) in limits.items()},
        "pending_bytes": pending_bytes, "minimum_bytes": minimum_bytes, "overhead_bytes": overhead_bytes,
        "additional_bytes": values["additional_bytes"], "effective_bytes": values["effective_bytes"],
        "shortfall_bytes": values["shortfall_bytes"], "remaining_by_scope": scopes,
        "basis": sorted(name for name, remaining in scopes.items() if remaining == values["remaining_bytes"]),
        "unknown": sorted(set(unknown)), "reason": reason,
    }


def require_memory(decision, stage):
    if decision["reason"] != "admitted":
        raise ValueError(f"selector memory budget rejected {stage}: {decision['reason']} "
                         f"(requires {decision['minimum_bytes']} additional bytes, "
                         f"{decision['additional_bytes']} available, unknown {decision['unknown']})")
    return decision


def selector_buffers(steps, width):
    """Return the byte bounds of a numeric result row and one evaluation's live buffers."""
    pointer = calcsize("P")
    scalar = sys.getsizeof(0.0)
    row = sys.getsizeof([]) + (2 * pointer + scalar) * width
    return row, row + steps * (pointer + scalar) + 8 * SELECTOR_BUFFER_BYTES


def selector_allocator_slack():
    # CPython can map an entire arena when allocating small objects. Allow the rounding for
    # pooled result objects and separately for the raw buffers that hold the result references.
    if sys.implementation.name != "cpython":
        return 0
    arena = 2**20 if calcsize("P") == 8 else 2**18
    return 2 * arena


def stage_selector_requests(selectors, spool, lower, upper):
    """Count and validate an iterable without a request list in process memory."""
    count = 0
    for selector in selectors:
        if type(selector) is not int or not lower <= selector <= upper:
            raise ValueError("invalid selector batch")
        spool.write(pack("<Q", selector))
        count += 1
    if not count:
        raise ValueError("invalid selector batch")
    spool.seek(0)
    return count, (unpack("<Q", raw)[0] for raw in iter(lambda: spool.read(8), b""))


def memory_snapshot():
    """Measure fresh platform headroom. Persist the resulting numbers to replay a decision."""
    from time import sleep

    result = {"version": BUDGET_VERSION, "unit": "bytes", "accounting": "unknown",
              "available_bytes": None, "accounted_bytes": None, "granularity_bytes": None,
              "background_drop_bytes": None, "limits": {}, "unknown": []}
    try:
        if sys.platform == "linux":
            probe = _linux_memory
        elif sys.platform == "win32":
            probe = _windows_memory
        else:
            result["unknown"].append("platform_memory_measurement")
            return result
        first = probe()
        sleep(0)
        result.update(probe())
        result["background_drop_bytes"] = max(0, first["available_bytes"] - result["available_bytes"])
    except (OSError, ValueError, KeyError, IndexError, StopIteration):
        result["unknown"].append("platform_memory_measurement")
    return result


def _linux_memory():
    import resource

    return _linux_memory_at(Path("/proc"), resource.getrlimit(resource.RLIMIT_AS)[0], resource.RLIM_INFINITY)


def _linux_memory_at(proc, soft, unlimited):
    available = next(int(line.split()[1]) * 1024 for line in (proc / "meminfo").read_text().splitlines()
                     if line.startswith("MemAvailable:"))
    page = os.sysconf("SC_PAGE_SIZE")
    used = int((proc / "self/statm").read_text().split()[0]) * page
    limits = {} if soft == unlimited else {"process_address_space": (used, soft)}
    unknown = []
    membership = (proc / "self/cgroup").read_text().splitlines()
    groups = linux_cgroup_paths(proc, membership=membership)
    if groups is None:
        unknown.append("container_memory_limit")
    else:
        for level, parent in enumerate(groups):
            ceiling = parent / "memory.max"
            if ceiling.is_file() and (value := ceiling.read_text().strip()) != "max":
                limits[f"container_memory_{level}"] = (
                    int((parent / "memory.current").read_text()),
                    int(value),
                )
    if ("container_memory_limit" not in unknown
            and any("memory" in line.split(":")[1].split(",") for line in membership)):
        unknown.append("container_memory_limit")
    return {"available_bytes": available, "accounted_bytes": used, "granularity_bytes": page,
            "accounting": "process_address_space", "limits": limits, "unknown": unknown}


def linux_cgroup_paths(proc, *, membership=None):
    """Return the cgroup v2 member and its ancestors through the visible mount."""
    if membership is None:
        membership = (proc / "self/cgroup").read_text().splitlines()
    group = next((line[3:] for line in membership if line.startswith("0::")), None)
    if group is None:
        return ()
    group = Path(group)
    for line in (proc / "self/mountinfo").read_text().splitlines():
        fields, filesystem = line.split(" - ", 1)
        if filesystem.split()[0] != "cgroup2":
            continue
        root, mount = (
            Path(re.sub(r"\\([0-7]{3})", lambda m: chr(int(m[1], 8)), name))
            for name in fields.split()[3:5]
        )
        if not group.is_relative_to(root) or ".." in group.parts:
            continue
        member = mount / group.relative_to(root)
        if (member / "cgroup.procs").is_file():
            return (member, *(parent for parent in member.parents if parent.is_relative_to(mount)))
    return None


def _windows_memory():
    import ctypes as c
    from ctypes import wintypes as w

    class Status(c.Structure):
        _fields_ = [("size", w.DWORD), ("load", w.DWORD), ("total", c.c_uint64),
                    ("available", c.c_uint64), ("commit_total", c.c_uint64),
                    ("commit_available", c.c_uint64), ("virtual_total", c.c_uint64),
                    ("virtual_available", c.c_uint64), ("extended", c.c_uint64)]

    class Counters(c.Structure):
        _fields_ = [("size", w.DWORD), ("faults", w.DWORD), ("other", c.c_size_t * 8),
                    ("private", c.c_size_t)]

    class SystemInfo(c.Structure):
        _fields_ = [("architecture", w.DWORD), ("page", w.DWORD), ("minimum", c.c_void_p),
                    ("maximum", c.c_void_p), ("active", c.c_size_t), ("processors", w.DWORD),
                    ("processor_type", w.DWORD), ("granularity", w.DWORD),
                    ("processor_level", w.WORD), ("processor_revision", w.WORD)]

    class BasicJob(c.Structure):
        _fields_ = [("process_time", c.c_int64), ("job_time", c.c_int64), ("flags", w.DWORD),
                    ("min_ws", c.c_size_t), ("max_ws", c.c_size_t), ("active", w.DWORD),
                    ("affinity", c.c_size_t), ("priority", w.DWORD), ("schedule", w.DWORD)]

    class JobLimits(c.Structure):
        _fields_ = [("basic", BasicJob), ("io", c.c_uint64 * 6), ("process", c.c_size_t),
                    ("job", c.c_size_t), ("peak_process", c.c_size_t), ("peak_job", c.c_size_t)]

    api = c.WinDLL("kernel32", use_last_error=True)
    api.GetCurrentProcess.restype = w.HANDLE
    api.K32GetProcessMemoryInfo.argtypes = (w.HANDLE, c.c_void_p, w.DWORD)
    api.IsProcessInJob.argtypes = (w.HANDLE, w.HANDLE, c.POINTER(w.BOOL))
    api.QueryInformationJobObject.argtypes = (w.HANDLE, c.c_int, c.c_void_p, w.DWORD, c.c_void_p)
    status, counters, info, in_job = Status(), Counters(), SystemInfo(), w.BOOL()
    status.size = c.sizeof(status)
    process = api.GetCurrentProcess()
    if not (api.GlobalMemoryStatusEx(c.byref(status))
            and api.K32GetProcessMemoryInfo(process, c.byref(counters), c.sizeof(counters))
            and api.IsProcessInJob(process, None, c.byref(in_job))):
        raise c.WinError(c.get_last_error())
    api.GetSystemInfo(c.byref(info))
    limits = {"process_commit": (0, status.commit_available), "process_address_space": (0, status.virtual_available)}
    unknown = []
    if in_job.value:
        job = JobLimits()
        if not api.QueryInformationJobObject(None, 9, c.byref(job), c.sizeof(job), None):
            unknown.append("windows_job_memory_limit")
        else:
            if job.basic.flags & 0x100:
                limits["job_process_commit"] = (counters.private, job.process)
            if job.basic.flags & 0x200:
                # Peak is conservative on platforms that expose no current job commit.
                current = (c.c_size_t * 2)()
                charged = current[0] if api.QueryInformationJobObject(
                    None, 28, c.byref(current), c.sizeof(current), None) else job.peak_job
                limits["job_private_commit"] = (charged, job.job)
    return {"available_bytes": status.available, "accounted_bytes": counters.private,
            "granularity_bytes": info.granularity, "accounting": "process_private_commit",
            "limits": limits, "unknown": unknown}


def rust_memory_source():
    """Emit the shared rule and native platform adapter without a runtime Python dependency."""
    source = Path(__file__).with_name("resource_budget_native.rs").read_text(encoding="utf-8")
    arguments = ", ".join(f"{name}: u64" for name in _INPUTS)
    assignments = "\n".join(f"    let {name} = {op}({left}, {right});" for name, op, left, right in _RULES)
    fields = ", ".join(name for name, *_ in _RULES if name != "reserve")
    return source.replace("__VERSION__", BUDGET_VERSION).replace(
        "__RULE__", f"fn evaluate({arguments}) -> Rule {{\n{assignments}\n    Rule {{ {fields} }}\n}}")
