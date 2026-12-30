"""Paper 2, section 5.4. Offline arithmetic and synthetic warp scheduling, no GPU required."""

import argparse
from contextlib import redirect_stdout
from io import StringIO
from itertools import permutations
from math import ceil
from random import Random
from statistics import median
from time import perf_counter_ns

WIDTH = 32
HORIZON = 240
POLICIES = 100_000

# Rounded project-supplied figures. No individual durations or raw timings were available.
RUST_SECONDS = (2.979, 1.658)  # 6 scenarios
GROUP_MEANS = (240.00, 218.93, 89.49)
GPU_SECONDS = (39.25, 0.44, 15.51, 0.40, 14.21, 147.52)  # 100 scenarios


def require(condition, message):
    if not condition:
        raise ValueError(message)


def project_summary():
    before, after = RUST_SECONDS
    fixed, original, ordered = GROUP_MEANS
    pack, up, sync, down, restore, wall = GPU_SECONDS
    gap = (WIDTH - 1) * HORIZON / POLICIES
    low, high = ordered - 0.005 - gap, ordered + 0.005
    print("PROJECT SUMMARIES: arithmetic only, not new timings")
    print(f"Rust saved {before-after:.3f} s, {100*(1-after/before):.7f}%, {before/after:.4f}x")
    print("Rust reduction range if rounded to 0.001 s: "
          f"[{100*(1-(after+.0005)/(before-.0005)):.5f}, "
          f"{100*(1-(after-.0005)/(before+.0005)):.5f}]%")
    print(f"mean gap <= {gap:.4f} months, implied mean in [{low:.4f}, {high:.4f}]")
    print(f"useful lanes per scenario: fixed {100*low/fixed:.4f}..{100*high/fixed:.4f}%, "
          f"original {100*low/(original+.005):.4f}..{100*high/(original-.005):.4f}%, "
          f"ordered >= {100*(1-gap/(ordered-.005)):.5f}%")
    print(f"host pack+restore {pack+restore:.2f}, copies {up+down:.2f}, "
          f"residual {wall-sum(GPU_SECONDS[:-1]):.2f}, without sync {wall-sync:.2f} s")
    print("100 scenarios: conditional proportional model, fully scalable sync interval")
    for label, mean in zip(("fixed", "original", "ordered"), GROUP_MEANS, strict=True):
        groups = POLICIES * 100 // WIDTH
        reduction = 1 - mean / fixed
        saved = sync * reduction
        print(f"{label}: approx {groups*mean:.0f} warp-months, {100*reduction:.6f}% fewer, "
              f"save {saved:.8f} s, wall {wall-saved:.8f} s, {100*saved/wall:.6f}% less")
    print(f"order after early exit: {100*(1-ordered/original):.6f}% fewer warp-months, "
          f"save {sync*(original-ordered)/fixed:.8f} s")
    for s in (6, 100):
        groups = POLICIES * s // WIDTH
        padded = POLICIES * ceil(s / WIDTH)
        print(f"S={s}: compact groups {groups}, policy-only groups {padded}, "
              f"policy-only warp-month range [{padded*low:.1f}, {padded*high:.1f}], "
              f"policy-only useful lanes {100*groups/padded:.4f}%")


def bucket_order(lengths):
    """Stable descending order of indices for integer monthly horizons."""
    buckets = [[] for _ in range(HORIZON + 1)]
    for p, length in enumerate(lengths):
        if not 0 <= length <= HORIZON:
            raise ValueError("invalid horizon")
        buckets[length].append(p)
    return [p for bucket in reversed(buckets) for p in bucket]


def comparison_order(lengths):
    return sorted(range(len(lengths)), key=lengths.__getitem__, reverse=True)


def direct_work(lengths, width=WIDTH):
    """One scenario, contiguous groups. A partial final group consumes one warp."""
    return sum(max(lengths[i:i + width]) for i in range(0, len(lengths), width))


def lower_bound(lengths, scenarios):
    """Independent count of active paths at each month, rounded up to whole warps."""
    counts = [0] * (HORIZON + 1)
    for length in lengths:
        counts[length] += 1
    active = work = 0
    for t in range(HORIZON, 0, -1):
        active += scenarios * counts[t]
        work += (active + WIDTH - 1) // WIDTH
    return work


def hybrid_work(lengths, scenarios):
    """Full warps per policy, then compact all tails. Requires descending lengths."""
    full, rem = divmod(scenarios, WIDTH)
    work = full * sum(lengths)
    # Tail lane j belongs to policy j // rem. The first lane has the longest
    # horizon in a descending sequence. Never evaluate j // rem when rem is zero.
    if rem:
        work += sum(lengths[j // rem] for j in range(0, len(lengths) * rem, WIDTH))
    return work


def verify_restore(order, scenarios):
    """Verify round-trip lane indices for all original scenario-major IDs."""
    n = len(order)
    rank = [0] * n
    for i, p in enumerate(order):
        rank[p] = i
    full = scenarios // WIDTH * WIDTH
    rem = scenarios - full
    # Consecutive ranges exactly partition the packed lane space. Verify the
    # original ID of each lane against the inverse permutation and split point.
    for i, p in enumerate(order):
        require(order[rank[p]] == p, "policy permutation")
        for s in range(scenarios):
            if s < full:
                slot = rank[p] * full + s
                row, scenario = divmod(slot, full)
            else:
                slot = n * full + rank[p] * rem + s - full
                row, offset = divmod(slot - n * full, rem)
                scenario = full + offset
            if row != i or scenario * n + order[row] != s * n + p:
                raise ValueError("incorrect scenario-major ID")
    return n * scenarios


def blocked(lengths, policies_per_launch, scenarios):
    """Sort locally. Each launch handles all supplied scenarios of its own policies."""
    launches = groups = work = 0
    for i in range(0, len(lengths), policies_per_launch):
        part = lengths[i:i + policies_per_launch]
        ordered = [part[p] for p in bucket_order(part)]
        work += hybrid_work(ordered, scenarios)
        groups += ceil(len(part) * scenarios / WIDTH)
        launches += 1
    return launches, groups, work


def synthetic(lengths, scenarios):
    n = len(lengths)
    order = bucket_order(lengths)
    require(order == comparison_order(lengths), "unstable order")
    ids = verify_restore(order, scenarios)
    ordered = [lengths[p] for p in order]
    optimum = lower_bound(lengths, scenarios)
    mixed = hybrid_work(ordered, scenarios)
    require(mixed == optimum, "hybrid optimum")
    require(0 <= WIDTH * direct_work(ordered) - sum(lengths) <= (WIDTH - 1) * HORIZON,
            "sorted work bound")
    useful = sum(lengths) * scenarios
    print(f"SYNTHETIC S={scenarios} restored IDs={ids} useful path-months={useful}")
    print("strategy                         launches   groups  warp-months   useful %")

    def show(label, launches, groups, work):
        require(work >= optimum and groups * WIDTH >= ids, label)
        util = f"{100 * useful / (WIDTH * work):.5f}" if work else "N/A"
        print(f"{label:32s} {launches:8,d} {groups:8,d} {work:12,d} {util:>10}")

    # Hypothetical launch cap, not an inference about the actual #151 lane layout.
    cap = 4000
    groups = ceil(n / WIDTH) * scenarios
    launches = ceil(n / cap) * scenarios
    show("fixed 240", launches, groups, groups * HORIZON)
    show("early exit in input order", launches, groups, scenarios * direct_work(lengths))
    c, g, w = blocked(lengths, cap, 1)
    show("sort inside each 4000 rows", scenarios * c, scenarios * g, scenarios * w)
    baseline = scenarios * direct_work(ordered)
    show("global sort per scenario", launches, groups, baseline)
    padded = ceil(scenarios / WIDTH)
    show("one policy, padded", ceil(n / (cap // (padded * WIDTH))),
         n * padded, padded * sum(lengths))
    local = 40 if scenarios == 100 else 640
    show(f"tail mix per {local} policies", *blocked(lengths, local, scenarios))
    show("global tail mix", ceil(ids / cap), ceil(ids / WIDTH), mixed)
    saving = f"{100 * (1 - mixed / baseline):.5f}%" if baseline else "N/A"
    print(f"extra saving vs global sort per scenario: {saving}")


def checks():
    # With no active months, only the fixed-horizon schedule has a nonzero denominator.
    for lengths, s in (([0], 6), ([0] * WIDTH, 100)):
        with redirect_stdout(StringIO()) as output:
            synthetic(lengths, s)
        rows = output.getvalue().splitlines()
        require(rows[2].endswith(" 0.00000"), "fixed-horizon zero utilization")
        require(all(row.endswith(" N/A") for row in rows[3:]), "undefined zero-work ratios")
    # Independent exhaustive minimum with a partial last group at width four.
    values = (0, 1, 2, 7, 12, 12, 240)
    best = min(direct_work(p, 4) for p in permutations(values))
    require(direct_work(sorted(values, reverse=True), 4) == best, "small optimum")
    for n in (1, 7, 31, 32, 33, 65, 401):
        lengths = [values[i % len(values)] for i in range(n)]
        order = bucket_order(lengths)
        ordered = [lengths[p] for p in order]
        for s in (1, 6, 31, 32, 33, 64, 100):
            expanded = [x for x in ordered for _ in range(s)]
            require(hybrid_work(ordered, s) == lower_bound(lengths, s) == direct_work(expanded),
                    "independent expanded schedule")
            verify_restore(order, s)


def time_order(lengths):
    samples = {comparison_order: [], bucket_order: []}
    reference = comparison_order(lengths)
    require(bucket_order(lengths) == reference, "order differs")
    for i in range(10):
        for f in (reversed(samples) if i % 2 else samples):
            start = perf_counter_ns()
            order = f(lengths)
            samples[f].append((perf_counter_ns() - start) / 1e6)
            require(order == reference, "timed order differs")
            del order
    for f, elapsed in samples.items():
        print(f"{f.__name__} only, ms: median {median(elapsed):.3f}, "
              f"range [{min(elapsed):.3f}, {max(elapsed):.3f}]")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--time-order", action="store_true", help="time CPU permutation building")
    args = parser.parse_args()
    project_summary()
    checks()
    rng = Random(151)
    lengths = [int(rng.random() * (HORIZON + 1)) for _ in range(POLICIES)]
    print(f"SYNTHETIC uniform 0..240, P={POLICIES}, mean {sum(lengths)/POLICIES:.6f}")
    for scenarios in (6, 100):
        synthetic(lengths, scenarios)
    if args.time_order:
        time_order(lengths)


if __name__ == "__main__":
    main()
