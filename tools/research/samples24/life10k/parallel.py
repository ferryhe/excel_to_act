"""Full calculation fallback for slow serial adapters, with the same source and target cells."""

from concurrent.futures import ProcessPoolExecutor
import json
from multiprocessing import get_context
from pathlib import Path
import sys
from time import perf_counter

import numpy as np

from batch import adapter


def load(name, barrier):
    global calculate
    sys.setrecursionlimit(20000)
    calculate = adapter(name)
    barrier.wait(timeout=120)


def ready(_):
    return True


def block(start):
    return np.array([calculate(i + 1) for i in range(start, start + 100)], dtype=float)


def run(name, count):
    ctx = get_context("fork")
    gate = ctx.Barrier(count)
    expected = np.load("../expected.npy").reshape(-1, 25)
    with ProcessPoolExecutor(count, mp_context=ctx, initializer=load, initargs=(name, gate)) as pool:
        assert all(pool.map(ready, range(count)))
        start = perf_counter()
        parts = []
        for i, part in enumerate(pool.map(block, range(0, 30000, 100)), 1):
            parts.append(part)
            if i % 20 == 0:
                print(name, i * 100, perf_counter() - start, flush=True)
        values = np.concatenate(parts)
        elapsed = perf_counter() - start
    assert values.shape == (30000, 27)
    assert (values[:, 0] == np.arange(30000) % 10000 + 1).all()
    assert (values[:, 1] == np.arange(30000) // 10000 + 1).all()
    diff = np.abs(values[:, 2:] - expected)
    print("max", diff.max(), "outside", (diff > 1e-6).sum(), flush=True)
    assert diff.max() <= 1e-6
    Path("parallel.json").write_text(
        json.dumps(dict(seconds=elapsed, workers=count, maximum=float(diff.max())))
    )


if __name__ == "__main__":
    run(sys.argv[1], int(sys.argv[2]))
