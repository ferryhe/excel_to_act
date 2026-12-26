"""Isolated, full-evidence reference or CPU trial on a checked standalone bundle."""

import hashlib
import json
from pathlib import Path
import sys
import time


def _digest(row):
    data = json.dumps(row, allow_nan=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(data.encode()).hexdigest()


def main():
    folder, source, destination, count = sys.argv[1:]
    sys.path.insert(0, folder)
    import model

    requests = json.loads(Path(source).read_bytes())
    workers = int(count)
    stats = {}
    if workers:
        timer_scope = "batch_api"
        start = time.perf_counter()
        results = model.run_batch(requests, include_cells=True, workers=workers, stats=stats)
        seconds = time.perf_counter() - start
    else:
        timer_scope = "serial_api_cumulative"
        seconds = 0.0

        def serial_rows():
            nonlocal seconds
            for request in requests:
                inputs, external_data = request["inputs"], request["external_data"]
                start = time.perf_counter()
                row = model.run_model(inputs, external_data)
                seconds += time.perf_counter() - start
                yield dict(case_id=request["case_id"], **row)

        results = serial_rows()
    hashes, outputs = [], 0
    for request, row in zip(requests, results, strict=True):
        if (row["case_id"] != request["case_id"] or row["status"] != "pass"
                or not row["targets"] or len(row["cells"]) != row["formula_count"]):
            raise ValueError(f"Incomplete or reordered case {request['case_id']}")
        hashes.append(_digest(row))
        outputs += len(row["targets"])
    result = dict(hashes=hashes, outputs=outputs, stats=stats, seconds=seconds, timer_scope=timer_scope)
    Path(destination).write_text(json.dumps(result, allow_nan=False), encoding="utf-8")


if __name__ == "__main__":
    main()
