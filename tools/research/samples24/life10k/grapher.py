"""Resolve the dynamic INDEX ranges before attempting direct calculation."""

from excel_grapher.evaluator import FormulaEvaluator
from time import perf_counter
import numpy as np
from pathlib import Path
from typing import Annotated
from excel_grapher.core.cell_types import Between
from excel_grapher.grapher.dynamic_refs import DynamicRefConfig, DynamicRefLimits
from excel_grapher.grapher import create_dependency_graph
import json
import sys

sys.setrecursionlimit(20000)
targets = json.load(open("targets.json"))
ranges = {
    "Results!B5": (1, 30000),
    "Results!B8": (1, 10000),
    "Results!C8": (1, 3),
    "Results!D8": (20, 59),
    "Results!E8": (10, 20),
}
for i in range(6, 246):
    ranges[f"Monthly!D{i}"] = (0, 40)
for i in range(6, 246):
    ranges[f"Monthly!B{i}"] = (i - 6, i - 6)
for i in range(6, 10006):
    for col, bounds in [("C", (20, 59)), ("E", (10, 20)), ("H", (0, 240))]:
        ranges[f"Policies!{col}{i}"] = bounds
conf = DynamicRefConfig.from_constraints(
    {k: Annotated[int, Between(*r)] for k, r in ranges.items()},
    limits=DynamicRefLimits(max_branches=30000, max_cells=100000, max_depth=32),
)
graph = create_dependency_graph(Path("model.xlsx"), targets, load_values=True, dynamic_refs=conf)

model = FormulaEvaluator(graph)
expected = np.load("../expected.npy").reshape(-1, 25)
start = perf_counter()
for i, wanted in enumerate(expected):
    overrides = {"Results!B5": i + 1}
    values = [model.evaluate(addr, overrides=overrides) for addr in targets]
    if i < 3 or (i + 1) % 100 == 0:
        print(i + 1, perf_counter() - start, values[:3], values[-1], flush=True)
    np.testing.assert_allclose(values, [i % 10000 + 1, i // 10000 + 1, *wanted], atol=1e-6, rtol=0)
