"""Run the original modelx implementation with cache clearing under the pinned runtime."""

import json
from pathlib import Path
import sys
from time import perf_counter


from tools.research.issue94.assets import CASES, read_snapshots
from tools.research.issue94.reconcile import reconcile
from tools.research.issue94.upstream import Upstream


def run(root, folder):
    assert json.loads((folder / "excel.json").read_text())["checked"] == 750000
    original = read_snapshots(root)
    model = Upstream(root)
    times = []
    try:
        for n in range(6):
            start = perf_counter()
            output, _ = model.call(CASES)
            times.append(perf_counter() - start)
            report = reconcile(output, original)
            assert report["passed"], report["first_difference"]
            print(n, times[-1], report["largest_abs"], flush=True)
    finally:
        model.close()
    (folder / "lifelib.json").write_text(json.dumps(dict(seconds=times, maximum=report["largest_abs"])))


if __name__ == "__main__":
    run(Path(sys.argv[1]), Path(sys.argv[2]))
