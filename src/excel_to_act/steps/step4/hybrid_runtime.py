"""Standalone runner for a single fixed input. CUDA is optional and loaded on first use."""

from array import array
from ctypes import c_void_p
import hashlib
import json
import math
from pathlib import Path
from time import perf_counter_ns


class _Unavailable(RuntimeError):
    pass


def _ok(result):
    error, *values = result
    if error.value:
        raise RuntimeError(str(error))
    return values[0] if len(values) == 1 else values


class _Device:
    def __init__(self):
        try:
            from cuda.bindings import driver as cu, nvrtc
            _ok(cu.cuInit(0))
            device = _ok(cu.cuDeviceGet(0))
            _ok(nvrtc.nvrtcVersion())
            attributes = cu.CUdevice_attribute
            major = _ok(cu.cuDeviceGetAttribute(attributes.CU_DEVICE_ATTRIBUTE_COMPUTE_CAPABILITY_MAJOR, device))
            minor = _ok(cu.cuDeviceGetAttribute(attributes.CU_DEVICE_ATTRIBUTE_COMPUTE_CAPABILITY_MINOR, device))
            self.context = _ok(cu.cuDevicePrimaryCtxRetain(device))
        except (ImportError, OSError, RuntimeError) as exc:
            raise _Unavailable(str(exc)) from exc
        self.cu, self.nv, self.device = cu, nvrtc, device
        self.arch = f"--gpu-architecture=sm_{major}{minor}".encode()
        self.modules, self.buffers, self.constants = {}, {}, {}
        self.reserved = 0
        self.events = []
        self.geometry = None

    def layout_geometry(self):
        if self.geometry is None:
            cu = self.cu
            attributes = cu.CUdevice_attribute
            warp = _ok(cu.cuDeviceGetAttribute(attributes.CU_DEVICE_ATTRIBUTE_WARP_SIZE, self.device))
            maximum = _ok(cu.cuDeviceGetAttribute(attributes.CU_DEVICE_ATTRIBUTE_MAX_THREADS_PER_BLOCK, self.device))
            name = _ok(cu.cuDeviceGetName(256, self.device)).split(b"\0", 1)[0].decode()
            self.geometry = warp, min(maximum // warp, 4) * warp, name
        return self.geometry

    def _function(self, source, stats):
        if source not in self.modules:
            nv, cu = self.nv, self.cu
            start = perf_counter_ns()
            program = _ok(nv.nvrtcCreateProgram(source.encode(), b"hybrid.cu", 0, [], []))
            try:
                _ok(nv.nvrtcCompileProgram(program, 2, [self.arch, b"--fmad=false"]))
                binary = bytearray(_ok(nv.nvrtcGetCUBINSize(program)))
                _ok(nv.nvrtcGetCUBIN(program, binary))
            finally:
                _ok(nv.nvrtcDestroyProgram(program))
            loaded = perf_counter_ns()
            stats["compile_ns"] += loaded - start
            module = _ok(cu.cuModuleLoadData(binary))
            try:
                function = _ok(cu.cuModuleGetFunction(module, b"calculate"))
            except Exception:
                _ok(cu.cuModuleUnload(module))
                raise
            self.modules[source] = module, function
            stats["module_load_ns"] += perf_counter_ns() - loaded
        return self.modules[source][1]

    def execute(self, group, packed, stats):
        cu = self.cu
        _ok(cu.cuCtxPushCurrent(self.context))
        try:
            layout = "generation" in group
            if layout and "device_sampled_peak_used_bytes" not in stats:
                free, total = _ok(cu.cuMemGetInfo())
                stats["device_sampled_start_used_bytes"] = total - free
            fn = self._function(group["kernel"], stats)
            index, lanes = group["id"], group["lanes"]
            if index not in self.buffers:
                tick = perf_counter_ns() if layout else 0
                size = group["input_bytes"] + group["output_bytes"]
                self.buffers[index] = _ok(cu.cuMemAlloc(size))
                self.reserved += size
                if layout:
                    stats["allocation_ns"] = stats.get("allocation_ns", 0) + perf_counter_ns() - tick
            if layout:
                while len(self.events) < 2:
                    self.events.append(_ok(cu.cuEventCreate(0)))
            stats["reserved_peak_bytes"] = self.reserved
            inputs = int(self.buffers[index])
            output = inputs + group["input_bytes"]
            host = array("d", [0.]) * group["members"]
            prefix = packed[:group["cached"]].tobytes()
            skip = len(prefix) if self.constants.get(index) == prefix else 0
            length = group["input_bytes"] - skip
            start = perf_counter_ns()
            if length:
                _ok(cu.cuMemcpyHtoD(inputs + skip, packed.buffer_info()[0] + skip, length))
                self.constants[index] = prefix
                stats["host_to_device_bytes"] += length
                stats["host_to_device_calls"] += 1
            uploaded = perf_counter_ns()
            block = group.get("block", 128)
            if layout:
                # Require each active amount and receipt to be written on this launch.
                valid_bytes = group["valid_output_bytes"]
                _ok(cu.cuMemsetD8(output, 255, valid_bytes))
                stats["device_buffer_reset_ns"] = stats.get("device_buffer_reset_ns", 0) + perf_counter_ns() - uploaded
                stats["device_buffer_reset_bytes"] = stats.get("device_buffer_reset_bytes", 0) + valid_bytes
            launch = perf_counter_ns() if layout else uploaded
            if layout:
                _ok(cu.cuEventRecord(self.events[0], 0))
            _ok(cu.cuLaunchKernel(fn, (lanes + block - 1) // block, 1, 1, block, 1, 1, 0, None,
                                  ((inputs, output), (c_void_p, c_void_p)), 0))
            stats["kernel_count"] += 1
            if layout:
                _ok(cu.cuEventRecord(self.events[1], 0))
            _ok(cu.cuCtxSynchronize())
            synchronized = perf_counter_ns()
            if layout:
                elapsed = _ok(cu.cuEventElapsedTime(*self.events))
                if not math.isfinite(elapsed) or elapsed < 0:
                    raise RuntimeError("invalid CUDA event duration")
                stats["cuda_event_ns"] = stats.get("cuda_event_ns", 0) + round(elapsed * 1_000_000)
            download = perf_counter_ns() if layout else synchronized
            _ok(cu.cuMemcpyDtoH(host.buffer_info()[0], output, group["output_bytes"]))
            stats["host_to_device_ns"] += uploaded - start
            stats["kernel_sync_ns"] += synchronized - launch
            stats["device_to_host_ns"] += perf_counter_ns() - download
            stats["device_to_host_bytes"] += group["output_bytes"]
            stats["device_to_host_calls"] += 1
            stats["synchronized_round_trips"] += 1
            if layout:
                free, total = _ok(cu.cuMemGetInfo())
                stats["device_sampled_peak_used_bytes"] = max(stats.get("device_sampled_peak_used_bytes", 0),
                                                              stats["device_sampled_start_used_bytes"], total - free)
            return host
        finally:
            _ok(cu.cuCtxPopCurrent())

    def close(self):
        cu = self.cu
        _ok(cu.cuCtxPushCurrent(self.context))
        try:
            for event in self.events:
                _ok(cu.cuEventDestroy(event))
            for pointer in self.buffers.values():
                _ok(cu.cuMemFree(pointer))
            for module, _ in self.modules.values():
                _ok(cu.cuModuleUnload(module))
        finally:
            _ok(cu.cuCtxPopCurrent())
            _ok(cu.cuDevicePrimaryCtxRelease(self.device))


class HybridModel:
    """Keep compiled kernels and immutable operands across calls to one generated package."""

    def __init__(self):
        import model
        self.model = model
        self.base = Path(__file__).resolve().parent
        manifest = json.loads((self.base / "model_manifest.json").read_bytes())
        raw = (self.base / "hybrid_plan.json").read_bytes()
        if hashlib.sha256(raw).hexdigest() != manifest["files"]["hybrid_plan.json"]:
            raise ValueError("hybrid plan digest differs from the generated package")
        self.layout_digest = manifest["files"]["input_layout.json"]
        for name in ("pricing.py", "formula_families.py"):
            if hashlib.sha256((self.base / name).read_bytes()).hexdigest() != manifest["files"][name]:
                raise ValueError(f"{name} differs from the generated package")
        plan = json.loads(raw)
        self.binding = plan["binding"]
        if (plan["schema_version"] != "hybrid.plan.v1" or manifest.get("hybrid") != self.binding or
                any(manifest[key] != plan["binding"][key] for key in
                    ("source_sha256", "design_sha256", "semantic_plan_sha256", "trace_sha256"))):
            raise ValueError("hybrid plan binding differs from the generated package")
        self.groups = plan["groups"]
        for index, group in enumerate(self.groups):
            group["id"] = index
        self.device = self.unavailable = None

    def __enter__(self):
        return self

    def __exit__(self, *_):
        if self.device is not None:
            self.device.close()
            self.device = None

    def run_model(self, mode="auto"):
        if mode not in ("cpu", "auto", "require-device"):
            raise ValueError("expected cpu, auto or require-device")
        self.stats = dict.fromkeys((
            "initialization_ns", "compile_ns", "module_load_ns", "pack_ns", "writeback_ns",
            "host_to_device_ns", "kernel_sync_ns", "device_to_host_ns", "kernel_count",
            "host_to_device_bytes", "device_to_host_bytes", "host_to_device_calls",
            "device_to_host_calls", "synchronized_round_trips", "reserved_peak_bytes",
        ), 0)
        self.stats.update(mode=mode, groups=[
            dict(id=g["id"], members=g["members"], device="cpu",
                 reason="forced_cpu" if mode == "cpu" else g["reason"]) for g in self.groups])
        self.direct, self.downstream = set(), set()
        layout = (self.base / "input_layout.json").read_bytes()
        if hashlib.sha256(layout).hexdigest() != self.layout_digest:
            raise ValueError("hybrid input or target bindings differ from the generated package")
        result = self.model._run_model(self.base, json.loads(layout), layout, None, None, hybrid=self)
        if mode == "require-device" and not (self.direct or self.downstream):
            raise RuntimeError("this run requires CUDA to contribute to a target: " +
                               (self.unavailable or "no eligible result"))
        self.stats.update(direct_targets=len(self.direct), downstream_targets=len(self.downstream - self.direct))
        return {**result, "hybrid": self.stats, "hybrid_binding": self.binding}

    def execute(self, index, values):
        group, stats = self.groups[index], self.stats
        actual = stats["groups"][index]
        if stats["mode"] == "cpu":
            return False
        start = perf_counter_ns()
        packed = array("d")
        for name, indices in group["inputs"]:
            value = self.model.runtime.at(values, name, indices)
            if type(value) not in (int, float) or not math.isfinite(value):
                actual["reason"] = "non_numeric_input"
                return False
            packed.append(value)
        stats["pack_ns"] += perf_counter_ns() - start
        if self.device is None and self.unavailable is None:
            start = perf_counter_ns()
            try:
                self.device = _Device()
            except _Unavailable as exc:
                self.unavailable = str(exc)
            stats["initialization_ns"] += perf_counter_ns() - start
        if self.device is None:
            actual["reason"] = "device_unavailable"
            return False
        output = self.device.execute(group, packed, stats)
        actual.update(lanes=group["lanes"], operations=group["operations"])
        start = perf_counter_ns()
        if len(output) != group["members"]:
            raise RuntimeError("incomplete device result")
        if not all(map(math.isfinite, output)):
            actual["reason"] = "nonfinite_result"
            return False
        offset = 0
        for name, size in group["outputs"]:
            values[name][:size] = output[offset:offset + size]
            offset += size
        stats["writeback_ns"] += perf_counter_ns() - start
        self.direct.update(group["direct"])
        self.downstream.update(group["downstream"])
        actual.update(device="cuda", direct_targets=len(group["direct"]),
                      downstream_targets=len(group["downstream"]))
        return True
