import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools/research/issue90"))

from workload90 import chunks, make_requests  # noqa: E402
from design import PERIODS, RATES, matrix  # noqa: E402


def test_extension_preserves_original_policies_and_does_not_repeat():
    original = matrix("large", [(0.001 * (i + 1), 0.002 * (i + 1)) for i in range(5)])
    rows = make_requests(original, 103)
    assert rows[:400] == original
    assert len({row["case_id"] for row in rows}) == 412
    assert len({row["inputs"]["face"]["values"] for row in rows[::4]}) == 103
    assert [row["case_id"] for row in rows[400:404]] == [f"p101-s{s}" for s in range(1, 5)]
    for row in rows:
        for name in RATES:
            assert len(row["inputs"][name]["values"]) == PERIODS


def test_chunk_boundaries_cover_every_ordered_case_once():
    rows = list(range(4004))
    parts = list(chunks(rows))
    assert [len(part) for part in parts] == [2000, 2000, 4]
    assert [row for part in parts for row in part] == rows
    assert list(chunks([])) == []


def test_generation_rejects_modified_frozen_prefix():
    original = matrix("large", [(0.001, 0.002)] * 5)
    original[5]["inputs"]["face"]["values"] = 0
    with pytest.raises(ValueError, match="original"):
        make_requests(original, 100)
