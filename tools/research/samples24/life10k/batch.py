"""Sequential, changing inputs. Stop at the first unreproducible row."""

import json
from pathlib import Path
import sys
from time import perf_counter

import numpy as np

from trial import TARGETS, INPUT, INDEX
from tools.research.samples24.benchmark import evaluate
from tools.research.samples24.export_replay import restore


def adapter(name):
    sys.path.insert(0, str(Path.cwd()))
    if name == "formualizer":
        book = restore(name)

        def calculate(n):
            book.set_value("Results", 5, 2, n)
            book.evaluate_all()
            return [book.get_value("Results", 12, j) for j in range(3, 30)]

        return calculate
    if name in ("pycel", "formulas"):
        if name == "pycel":
            model = restore(name)
        else:
            from formulas import ExcelModel

            model = ExcelModel().from_dict(json.loads(Path("expressions.json").read_bytes()))

        def calculate(n):
            answer = evaluate(name, model, Path("model.xlsx"), TARGETS, INDEX, (INPUT, n))
            return [answer[a] for a in TARGETS]

        return calculate
    if name == "modelwright":
        import generated

        return lambda n: [*map(generated.calculate({INPUT: n}).get, TARGETS)]
    if name == "project":
        import model

        return lambda n: [*map(model.run_model({INPUT: n})["targets"].get, TARGETS)]
    from worker import prepare

    fn = prepare(name, INDEX, Path("model.xlsx"), TARGETS)
    return lambda n: [*map(fn().get, TARGETS)]


def run(name):
    assert not Path("model.xlsx").exists()
    sys.setrecursionlimit(20000)
    calculate = adapter(name)
    expected = np.load("../expected.npy").reshape(-1, 25)
    assert expected.shape == (30000, 25)
    values = np.empty((30000, 27))
    start = perf_counter()
    for i in range(30000):
        values[i] = calculate(i + 1)
        if i < 3 or (i + 1) % 100 == 0:
            print(i + 1, perf_counter() - start, values[i, :3], values[i, -1], flush=True)
        if i < 3:
            np.testing.assert_allclose(values[i], [i + 1, 1, *expected[i]], rtol=0, atol=1e-6)
    seconds = perf_counter() - start
    assert (values[:, 0] == np.arange(30000) % 10000 + 1).all()
    assert (values[:, 1] == np.arange(30000) // 10000 + 1).all()
    diff = np.abs(values[:, 2:] - expected)
    print("max", diff.max(), "outside", (diff > 1e-6).sum(), flush=True)
    assert diff.max() <= 1e-6
    Path("passed.json").write_text(json.dumps(dict(seconds=seconds, maximum=float(diff.max()))))


if __name__ == "__main__":
    run(sys.argv[1])
