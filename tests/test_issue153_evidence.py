from copy import deepcopy

import pytest

from tools.research.issue153.protocol import Difference, validate_rounds


@pytest.fixture
def paired_rounds():
    scope = {"requests_sha256": "requests", "cpu_ids": [0], "device_budget": "none",
             "contract_sha256": "detail", "host": "test"}
    rows = []
    for index in range(12):
        rows.append({"side": ("baseline", "candidate")[index % 2], "round": index // 2 + 1,
                     "scope": "cold", "pid": index + 100, "context": deepcopy(scope),
                     "returncode": 0, "host_seconds": 0.01, "execution": {
                         "requested": "cpu", "actual": "cpu", "host_runtime": "rust",
                         "processes": 1, "device_rows": 0, "device_targets": [],
                         "failures": 0, "driver": None, "shards": [],
                     }})
    return rows, scope


def test_single_process_rust_cpu_needs_no_cuda(paired_rounds):
    rows, scope = paired_rounds
    assert validate_rounds(rows, scope, "cold") is None


@pytest.mark.parametrize(("fault", "message"), [
    ("few", "round count"), ("alternation", "order"), ("input", "requests_sha256"),
    ("budget", "cpu_ids"), ("detail", "contract_sha256"), ("fake_cuda", "device evidence"),
    ("partial_cuda", "synchronized"), ("failed", "returncode"), ("pid", "fresh process"),
])
def test_bad_evidence_has_no_comparison(paired_rounds, fault, message):
    rows, scope = paired_rounds
    if fault == "few":
        rows.pop()
    elif fault == "alternation":
        rows[0], rows[1] = rows[1], rows[0]
    elif fault in {"input", "budget", "detail"}:
        field = {"input": "requests_sha256", "budget": "cpu_ids", "detail": "contract_sha256"}[fault]
        rows[3]["context"][field] = "different"
    elif fault in {"fake_cuda", "partial_cuda"}:
        run = rows[1]["execution"]
        run.update(requested="require-device", actual="hybrid", device_rows=4, device_targets=[2])
        if fault == "partial_cuda":
            run["driver"] = {"observer": "cuda.bindings.driver", "launch": 1,
                             "sync": 0, "download": 1, "lanes": 4}
            run["shards"] = [{"kernel_count": 1, "synchronized_round_trips": 0,
                              "device_to_host_calls": 1, "device_to_host_bytes": 64,
                              "rows": 4, "device_targets": [2], "device": "cuda"}]
    elif fault == "failed":
        rows[1]["returncode"] = 1
    elif fault == "pid":
        rows[1]["pid"] = rows[0]["pid"]
    with pytest.raises(Difference, match=message):
        validate_rounds(rows, scope, "cold")
