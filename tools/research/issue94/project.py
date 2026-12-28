"""Independent CPU and CUDA implementations of the pinned cluster workload."""

from concurrent.futures import ProcessPoolExecutor
import importlib.util
import multiprocessing
import os
from time import perf_counter, perf_counter_ns

import numpy as np

from .assets import FIELDS, MONTHS, load_inputs


CHUNK = 4096


def prepare(inputs, cases):
    policies, mortality, rates = inputs
    _, age, term, _, insured, _ = policies.T
    premium = np.round(insured * rates[age.astype(int) - 20, (term.astype(int) - 10) // 5], 2)
    points = np.column_stack((policies, premium))
    months = np.arange(MONTHS)
    expenses = (1.01 ** (months / 12)) * 5
    discount = ((1.03 ** (1 / 12) - 1) + 1) ** -months
    annual_lapse = np.maximum(0.2 - 0.02 * np.arange(21), 0.02)
    annual = np.asarray([(lapse, mort) for _, lapse, mort in cases])
    mort_annual = annual[:, 1, None, None] * mortality[:80]
    lapse_annual = annual[:, 0, None] * annual_lapse
    if not (np.isfinite(annual).all() and np.all(annual > 0)
            and np.all(mort_annual <= 1) and np.all(lapse_annual <= 1)):
        raise ValueError("Invalid stress multipliers for cluster inputs")
    return (points, 1 - (1 - mort_annual) ** (1 / 12),
            1 - (1 - lapse_annual) ** (1 / 12), np.stack((expenses, discount)))


def numpy_project(points, mortality, lapse, factors):
    start = perf_counter_ns()
    ids, age, term, initial, insured, elapsed, gross = points.T
    age, end, elapsed = age.astype(int), term.astype(int) * 12, elapsed.astype(int)
    n = len(points)
    out = np.zeros((len(mortality), n, len(FIELDS) + 1))
    out[:, :, 0] = ids
    for s, (mort, lapse_rates) in enumerate(zip(mortality, lapse, strict=True)):
        inforce = np.where(elapsed > 0, initial, 0.0)
        for month in range(min(MONTHS, int(np.max(end - elapsed)))):
            duration = elapsed + month
            year = duration // 12
            new = np.where(duration == 0, initial, 0.0)
            inforce = np.where(duration < end, inforce + new, 0.0)
            deaths = inforce * mort[np.minimum(age + year, 79), np.minimum(year, 5)]
            lapses = (inforce - deaths) * lapse_rates[np.minimum(year, 20)]
            premium = inforce * gross
            claim = deaths * insured
            expense = new * 300 + inforce * factors[0, month]
            commission = np.where(year == 0, premium, 0.0)
            out[s, :, 1 + month // 12] += premium - claim - expense - commission
            for i, cashflow in enumerate((premium, claim, expense, commission), 21):
                out[s, :, i] += cashflow * factors[1, month]
            inforce = inforce - lapses - deaths
    finish_pv(out)
    return out, start, perf_counter_ns(), os.getpid()


def finish_pv(out):
    out[:, :, 25] = out[:, :, 21] - out[:, :, 22] - out[:, :, 23] - out[:, :, 24]


def native_extension(path):
    spec = importlib.util.spec_from_file_location("_issue94_rust", path)
    if spec is None or spec.loader is None:
        raise ValueError("The built PyO3 extension is required")
    native = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(native)
    if native.build_profile() != "release":
        raise ValueError("The PyO3 extension was not built with --release")
    return native


def cuda_project(torch, points, mortality, lapse, factors):
    staging = perf_counter()
    pinned = [torch.from_numpy(a).pin_memory() for a in (points, mortality, lapse, factors)]
    host = torch.empty((len(mortality), len(points), len(FIELDS) + 1), dtype=torch.float64,
                       device="cpu", pin_memory=True)
    event = [torch.cuda.Event(enable_timing=True) for _ in range(4)]
    torch.cuda.reset_peak_memory_stats()
    started = perf_counter()
    event[0].record()
    policies, mort, lapses, curves = (a.to("cuda", non_blocking=True) for a in pinned)
    event[1].record()
    ids, age, term, count, insured, elapsed, premium_pp = policies.T
    duration = elapsed.to(torch.int64)[:, None] + torch.arange(MONTHS, device="cuda")
    years = duration // 12
    active = duration < (12 * term[:, None])
    acquired = duration == 0
    monthly_mort = mort[:, (age.to(torch.int64)[:, None] + years).clamp(max=79), years.clamp(max=5)]
    monthly_lapse = lapses[:, years.clamp(max=20)]
    survival = torch.where(active, (1 - monthly_mort) * (1 - monthly_lapse), 0.0)
    alive = torch.cat((torch.ones_like(survival[:, :, :1]), survival[:, :, :-1]), dim=2)
    active_count = alive.cumprod(dim=2) * count[None, :, None] * active
    premiums = active_count * premium_pp[None, :, None]
    claims = active_count * monthly_mort * insured[None, :, None]
    expenses = active_count * curves[0] + acquired * 300 * count[:, None]
    commissions = premiums * (years == 0)
    net = (premiums - claims - expenses - commissions).reshape(len(mortality), len(points), 20, 12)
    pvs = [(flow * curves[1]).sum(dim=2, keepdim=True) for flow in (premiums, claims, expenses, commissions)]
    result = torch.cat((ids.expand(len(mortality), -1).unsqueeze(2), net.sum(dim=3), *pvs,
                        pvs[0] - pvs[1] - pvs[2] - pvs[3]), dim=2)
    event[2].record()
    transfer = perf_counter()
    host.copy_(result, non_blocking=True)
    event[3].record()
    sync = perf_counter()
    torch.cuda.synchronize()
    done = perf_counter()
    if not result.is_cuda or result.dtype != torch.float64:
        raise RuntimeError("The projection did not execute on CUDA FP64")
    return host.numpy(), {
        "compute_s": event[1].elapsed_time(event[2]) / 1000,
        "h2d_s": event[0].elapsed_time(event[1]) / 1000,
        "d2h_s": event[2].elapsed_time(event[3]) / 1000,
        "sync_s": done - sync, "d2h_submit_s": sync - transfer,
        "cuda_wall_s": done - started, "host_staging_s": started - staging,
        "allocated_bytes": torch.cuda.max_memory_allocated(),
        "reserved_bytes": torch.cuda.max_memory_reserved(),
        "h2d_bytes": sum(a.nbytes for a in (points, mortality, lapse, factors)),
        "d2h_bytes": host.numel() * host.element_size(),
    }


def pin_process(cores, registration=None):
    import psutil

    process = psutil.Process()
    process.cpu_affinity(cores)
    if set(process.cpu_affinity()) != set(cores):
        raise RuntimeError("Could not set the requested CPU affinity")
    if registration is not None:
        (registration / f"member-{process.pid}").touch()


class Candidates:
    def __init__(self, mode, cluster, binary, cores, registration):
        self.mode = mode
        self.inputs = load_inputs(cluster)
        self.pools = []
        self.device = None
        if mode == "python-2":
            self.pools = [ProcessPoolExecutor(max_workers=1, mp_context=multiprocessing.get_context("spawn"),
                                             initializer=pin_process, initargs=([core], registration)) for core in cores]
        elif mode.startswith("pyo3"):
            self.native = native_extension(binary)
        elif mode == "cuda":
            import torch

            if not torch.cuda.is_available() or torch.version.cuda is None:
                raise RuntimeError("CUDA device and CUDA-enabled PyTorch are required")
            torch.set_num_threads(1)
            self.torch = torch
            self.device = torch.cuda.get_device_name()

    def call(self, cases):
        start = perf_counter()
        points, mortality, lapse, factors = prepare(self.inputs, cases)
        phases = {"assembly_s": perf_counter() - start}
        if self.mode == "cuda":
            out, gpu_phases = cuda_project(self.torch, points, mortality, lapse, factors)
            phases.update(gpu_phases)
        elif self.mode.startswith("pyo3"):
            workers = int(self.mode[-1])
            start = perf_counter()
            payloads = [a.astype("<f8", copy=False).tobytes() for a in (points, mortality, lapse, factors)]
            encoded = perf_counter()
            raw, setup, compute, schedule, returned, thread_ids, pid = self.native.run(
                *payloads, workers, CHUNK
            )
            out = np.frombuffer(raw, dtype="<f8").reshape(len(points), len(cases), len(FIELDS) + 1).transpose(1, 0, 2)
            phases.update({"encode_s": encoded - start, "decode_s": setup, "compute_s": compute,
                           "schedule_s": schedule, "return_copy_s": returned,
                           "boundary_total_s": perf_counter() - start, "thread_ids": thread_ids,
                           "pid": pid, "chunk_size": CHUNK})
            if len(set(thread_ids)) != workers or pid != os.getpid():
                raise RuntimeError("PyO3 parallelism or in-process execution did not match the request")
        elif self.pools:
            start = perf_counter()
            futures = [self.pools[(i // CHUNK) % 2].submit(
                numpy_project, points[i:i + CHUNK], mortality, lapse, factors
            )
                       for i in range(0, len(points), CHUNK)]
            chunks = [future.result() for future in futures]
            out = np.concatenate([data for data, *_ in chunks], axis=1)
            starts, stops = [x[1] for x in chunks], [x[2] for x in chunks]
            pids = sorted({pid for *_, pid in chunks})
            if len(pids) != 2 or os.getpid() in pids:
                raise RuntimeError("Two Python worker processes were not observed")
            phases.update({"compute_s": (max(stops) - min(starts)) / 1e9,
                           "compute_worker_sum_s": sum(stop - begin for begin, stop in zip(starts, stops)) / 1e9,
                           "boundary_total_s": perf_counter() - start,
                           "worker_pids": pids, "chunk_size": CHUNK})
        else:
            out, began, done, _ = numpy_project(points, mortality, lapse, factors)
            phases["compute_s"] = (done - began) / 1e9
        start = perf_counter()
        raw_ids = out[:, :, 0]
        ids = raw_ids.astype(np.int64)
        if not np.array_equal(ids, raw_ids):
            raise ValueError("The backend returned invalid policy IDs")
        result = (out[:, :, 1:], ids, cases, (FIELDS,) * len(cases))
        phases["result_s"] = perf_counter() - start
        return result, phases

    def close(self):
        for pool in self.pools:
            pool.shutdown(cancel_futures=True)
