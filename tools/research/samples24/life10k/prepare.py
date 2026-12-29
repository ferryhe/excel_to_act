"""Private inputs and independent check values, kept outside the Pages bundle."""

import json
from pathlib import Path
import sys

import numpy as np

from tools.research.issue94.assets import CASES, MODEL, POINTS, load_inputs, read_snapshots, sheet


def prepare(root, dest):
    policies, mortality, rates = load_inputs(root)
    values, ids, _, _ = read_snapshots(root)
    assert (ids == policies[:, 0]).all()
    rows = list(
        sheet(
            root / POINTS,
            (
                "policy_id",
                "age_at_entry",
                "sex",
                "policy_term",
                "policy_count",
                "sum_assured",
                "duration_mth",
            ),
        )
    )
    raw = policies[:, 4] * rates[policies[:, 1].astype(int) - 20, (policies[:, 2].astype(int) - 10) // 5]
    print(MODEL, len(rows), rows[0], np.count_nonzero(np.isclose(raw * 100 % 1, 0.5, rtol=0, atol=1e-8)))
    data = dict(points=rows, mortality=mortality[18:].tolist(), rates=rates.tolist(), cases=CASES)
    (dest / "inputs.json").write_text(json.dumps(data, allow_nan=False))
    np.save(dest / "expected.npy", values)


if __name__ == "__main__":
    prepare(Path(sys.argv[1]), Path(sys.argv[2]))
