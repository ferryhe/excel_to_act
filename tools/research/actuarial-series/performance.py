"""Recalculate paper 2 using public aggregates and a synthetic CPU experiment only."""

import argparse
from functools import cache
from hashlib import sha256
from itertools import accumulate, product
import json
from math import ceil, isfinite
from pathlib import Path
from statistics import median
from time import perf_counter_ns

RESEARCH = Path(__file__).resolve().parents[1]
MIB = 2**20
PR151_SHA256 = {
    "7e7fb4a8b50fbd44095a14b3965a98b1fc9ac4a87f46ee12ce0838e20168c296",  # 249ec818
    "f1bb5ad851e5bf929d4ad446139c8d3d48c834d5b1d1e2db1deafff5df2a3379",  # 8da5dedf
}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def report(label, *fields):
    print(label, *fields)


def stats(xs):
    return tuple(round(f(xs), 6) for f in (median, min, max))


def traffic(plan, n, tile, reuse=False):
    """Capacity follows selector_runtime. A tile change assumes kernel regeneration."""
    capacity = min(tile, 1 << (n - 1).bit_length())
    chunks = ceil(n / capacity)
    prefix = plan["cached"] * 8
    up = (1 + capacity * plan["inputs"]) * 8
    down = (1 + len(plan["device_targets"])) * capacity * 8
    workspace = (plan["cpu_steps"] + plan["device_steps"]) * tile * 8
    return (chunks, chunks * up + (0 if reuse else prefix), chunks * down,
            prefix + up + down + workspace)


def stages(row):
    x = row["execution"]
    wall = 1000 * (row["elapsed_s"] if "elapsed_s" in row else x["call_s"])
    init = sum(x[k] for k in ("initialization_ns", "compile_ns", "module_load_ns")) / 1e6
    host = (x["pack_ns"] + x["writeback_ns"]) / 1e6
    copies = (x["host_to_device_ns"] + x["device_to_host_ns"]) / 1e6
    launch = x["kernel_sync_ns"] / 1e6
    other = wall - init - host - copies - launch
    require(other >= 0, "inconsistent stage times")
    return wall, init, host, copies, launch, other


def selector():
    data = json.loads((RESEARCH / "samples24/life10k/hybrid-results.json").read_bytes())
    plan = data["base"]["plan"]
    n = plan["bounds"][1] - plan["bounds"][0] + 1
    require(data["schema_version"] == "issue144.v1" and n == 30000, "unexpected selector")
    independent = sum(x["device_steps"] for x in plan["dependencies"])
    joint = plan["device_steps"]
    report("device slots, separate / joint / avoided %", independent, joint,
           100 * (1 - joint / independent))
    report("batch slots, separate / joint", independent * n, joint * n)
    report("old selector minimum rows", max(512, ceil(8_000_000 / joint)))
    times = {}
    for key, engine in data["engines"].items():
        rows = engine["rounds"]
        require(len(rows) == 6 and all(
            r["checked"] == n * 25 and max(r["maximum"], r["excel_maximum"]) <= 1e-6
            for r in rows), "incomplete reconciliation")
        ts = [r["elapsed_s"] for r in rows]
        times[key] = ts
        build = engine["convert_s"] + engine.get("compile_s", 0)
        report(key, "processes / six ms / last five (median,min,max) ms", engine["workers"],
               [round(t * 1000, 4) for t in ts], stats([t * 1000 for t in ts[1:]]))
        report(key, "max RSS MiB / build s / cumulative s", max(r["peak_mib"] for r in rows),
               build, [round(build + t, 6) for t in accumulate(ts)])
    report("hybrid / rust", median(times["hybrid"][1:]) / median(times["rust"][1:]))
    gaps = [a - b for a, b in zip(times["hybrid"], times["rust"], strict=True)]
    report("cumulative hybrid minus rust, before build s", list(accumulate(gaps)))
    probes = data["probes"]
    for key in ("small_cpu", "small_gpu", "full_cpu", "changed", "restored"):
        report(key, probes[key]["elapsed_s"] * 1000, "ms", probes[key]["maximum"])
    rows = data["engines"]["hybrid"]["rounds"]
    report("ms: wall, init, host, copies, launch-to-sync, residual")
    for i, row in enumerate(rows + probes["reuse"]):
        s = stages(row)
        x = row["execution"]
        comparison = (x["kernel_count"], x["host_to_device_bytes"], x["device_to_host_bytes"],
                      x["reserved_peak_bytes"])
        require(traffic(plan, row["rows"], plan["tile"], i == 7) == comparison, "traffic")
        report("round" if i < 6 else "reuse", i + 1 if i < 6 else i - 5,
               [round(t, 5) for t in s], "copy %", round(100 * s[3] / s[0], 4))
    groups = [stages(row) for row in rows[1:]]
    for label, indices in (("copies", (3,)), ("sync", (4,)), ("copies+sync", (3, 4))):
        report(label, "ms", stats([sum(g[j] for j in indices) for g in groups]))
    for count, tile in ((4096, 4096), (4097, 4096), (n, 2048), (n, 4096)):
        report("rows / tile / (launches, H2D B, D2H B, reserved B)",
               count, tile, traffic(plan, count, tile))


def first_win(overhead, saving):
    """First strict win in the affine model. An initial lead can later disappear."""
    if overhead < 0:
        return 1
    return overhead // saving + 2 if saving > 0 else None


def specialized():
    data = json.loads((RESEARCH / "issue94/measurements.json").read_bytes())
    paths = data["paths"]
    for key in ("pyo3-1", "pyo3-2", "cuda"):
        row = paths[key]
        for check in row["reconciliation"].values():
            require(not any(check[x] for x in
                            ("outside_tolerance", "nonfinite", "structural_mismatches")),
                    "failed issue94 checks")
        report(key, "cold, first, warm ms / warm RSS MiB",
               [row[r]["wall_s"]["median"] * 1000 for r in ("cold", "first", "warm")],
               row["warm"]["rss_bytes"]["median"] / MIB)
    phases = paths["cuda"]["warm"]["phases"]
    report("CUDA H2D, D2H, allocated, reserved B", [phases[k + "_bytes"]["median"]
           for k in ("h2d", "d2h", "allocated", "reserved")])
    # project.prepare builds one mortality and lapse table per scenario, on the host.
    points = data["workload"]["policies"] * 7
    rates = 80 * 6 + 21
    total = 8 * (points + 3 * rates + 2 * 240)
    require(phases["h2d_bytes"]["median"] == total, "unexpected tensor layout")
    report("deduplicate one table of each kind: bytes saved / %", rates * 8,
           100 * rates * 8 / total)

    def ns(key, phase, field):
        return round(paths[key][phase]["wall_s"][field] * 1e9)

    for cpu, candidate in (("pyo3-1", "pyo3-2"), ("pyo3-1", "cuda"), ("pyo3-2", "cuda")):
        for start in ("cold", "first"):
            wins = []
            # Use opposite extrema for best and worst cases. These are not confidence limits.
            for a, b in (("max", "min"), ("median", "median"), ("min", "max")):
                extra = ns(candidate, start, b) - ns(cpu, start, a)
                saving = ns(cpu, "warm", a) - ns(candidate, "warm", b)
                wins.append(first_win(extra, saving))
            report(cpu, "->", candidate, start, "K best, central, worst", wins)


def large(path):
    # #151 is separate from the baseline. Only process an explicitly provided snapshot.
    text = path.read_text(encoding="utf-8")
    require(sha256(text.encode()).hexdigest() in PR151_SHA256, "wrong #151 snapshot")
    data = json.loads(text)
    # Keep the original six-round comparison. The merge added two Formualizer runs.
    for name in ("rust", "project", "hybrid", "lifelib"):
        e = data["engines"][name]
        require(len(e["samples_s"]) == len(e["peaks_mib"]) == 6, "expected six #151 rounds")
        report(name, "workers / last five s / peak MiB", e["workers"],
               stats(e["samples_s"][1:]), max(e["peaks_mib"]))
    report("hybrid launches", data["engines"]["hybrid"]["kernel_counts"])


def premium(p):
    # Whole-cent synthetic single-policy monthly premium. No Excel rounding emulation.
    return (3500 + p % 577) / 100


def mortality(attained, column, stress):
    annual = (0.0004 + 0.00004 * attained + 0.00003 * column) * stress
    return 1 - (1 - annual) ** (1 / 12)


def lapse(year, stress):
    annual = max(0.2 - 0.02 * year, 0.02) * stress
    return 1 - (1 - annual) ** (1 / 12)


def curves(month):
    return 5 * 1.01 ** (month / 12), 1.03 ** (-month / 12)


def scenarios(s):
    if s == 30:
        return list(product((1, 1.05, 1.1, 1.15, 1.2), (1, 1.1, 1.2, 1.3, 1.4, 1.5)))
    return [(1, 1), (1, 1.5), (1.15, 1)][:s]


def project(policies, shocks, cached, broken=False):
    functions = (premium, mortality, lapse, curves)
    if cached:
        functions = tuple(map(cache, functions))  # new caches per batch
    unit, qx, lx, factors = functions
    result = []
    for s, (mort, withdrawal) in enumerate(shocks):
        for p in range(policies):
            age = 20 + p % 20
            elapsed = (239 * (p % 20)) // 19
            face = 100000 + p
            price = unit(p)
            alive = 1.0
            annual = [0.0] * 20
            pv_prem = pv_claim = pv_exp = pv_comm = 0.0
            for t in range(240 - elapsed):
                y = (elapsed + t) // 12
                # The wrong key aliases all mortality shocks to the first (base) table.
                q = qx(age + y, min(y, 5), shocks[0][0] if broken else mort)
                rate = lx(y, withdrawal)
                maintenance, discount = factors(t)
                deaths = alive * q
                lapses = (alive - deaths) * rate
                prem = alive * price
                claim = deaths * face
                expense = alive * maintenance + (300 if elapsed + t == 0 else 0)
                commission = prem if y == 0 else 0.0
                annual[t // 12] += prem - claim - expense - commission
                pv_prem += prem * discount
                pv_claim += claim * discount
                pv_exp += expense * discount
                pv_comm += commission * discount
                alive = alive - lapses - deaths
            net = pv_prem - pv_claim - pv_exp - pv_comm
            result.append((p, s, *annual, pv_prem, pv_claim, pv_exp, pv_comm, net))
    counts = []
    if cached:
        for f in functions:
            c = f.cache_info()
            counts.append((c.hits + c.misses, c.misses))
    return result, counts


def synthetic(p, s, pairs, memory):
    shocks = scenarios(s)
    baseline, _ = project(p, shocks, False)
    shared, counts = project(p, shocks, True)
    require(len(baseline) == p * s and all(len(row) == 27 and all(map(isfinite, row))
                                         for row in baseline), "synthetic domain")
    require(baseline == shared, "cache changed outputs")
    report("synthetic", (p, s), "calls, misses for premium, q, lapse, curves", counts)
    if s == 3:
        wrong, _ = project(p, shocks, True, broken=True)
        differences = [[abs(x - y) for x, y in zip(a[2:], b[2:], strict=True)]
                       for a, b in zip(baseline, wrong, strict=True)]
        report("negative control: affected paths / metrics > 1e-6 / max difference",
               sum(max(row) > 1e-6 for row in differences),
               sum(d > 1e-6 for row in differences for d in row), max(map(max, differences)))
        require(any(max(row) > 1e-6 for row in differences), "negative control did not fail")
    if pairs:
        timings = {False: [], True: []}
        for i in range(pairs):
            for cached in ((False, True) if i % 2 == 0 else (True, False)):
                start = perf_counter_ns()
                rows, _ = project(p, shocks, cached)
                timings[cached].append((perf_counter_ns() - start) / 1e6)
                require(rows == baseline, "timed projection differs")
                del rows
        a, b = timings[False], timings[True]
        report("direct / cached ms, paired cached/direct (median,min,max)",
               stats(a), stats(b), stats([y / x for x, y in zip(a, b, strict=True)]))
    if memory:
        import gc
        import tracemalloc

        peaks = []
        for cached in (False, True):
            gc.collect()
            tracemalloc.start()
            rows, _ = project(p, shocks, cached)
            peaks.append(tracemalloc.get_traced_memory()[1])
            tracemalloc.stop()
            require(rows == baseline, "memory probe differs")
            del rows
        report("traced peak Python allocations B, direct / cached", peaks)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pr151", type=Path,
                        help="optional policy-batches.json at 249ec818 or 8da5dedf")
    parser.add_argument("--pairs", type=int, default=0, help="even number of optional timing pairs")
    parser.add_argument("--memory", action="store_true", help="separate Python allocation probes")
    args = parser.parse_args()
    if args.pairs < 0 or args.pairs % 2:
        parser.error("--pairs must be an even nonnegative integer")
    selector()
    specialized()
    if args.pr151:
        large(args.pr151)
    for p, s in ((600, 1), (200, 3), (20, 30)):
        synthetic(p, s, args.pairs, args.memory)


if __name__ == "__main__":
    main()
