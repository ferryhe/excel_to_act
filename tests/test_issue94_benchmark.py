"""Offline checks of issue #94 gates, duration boundaries and public aggregates."""

from copy import deepcopy
import json
import os
from pathlib import Path

import pytest

with pytest.MonkeyPatch.context() as imports:
    imports.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.issue92 import catalog
    from tools.research.issue94 import assets, report
    from tools.research.issue94.reconcile import reconcile


def test_asset_clearance_is_per_exact_revision_bytes_path_and_use(tmp_path):
    catalog_root = tmp_path / "catalog"
    upstream = tmp_path / "upstream"
    rows = []
    for kind, names in assets.ASSETS.items():
        for name in names:
            file = upstream / assets.CLUSTER / name
            file.parent.mkdir(parents=True, exist_ok=True)
            file.write_text(f"offline test {name}", encoding="utf-8")
            source = f"{assets.SOURCE}/{name}"
            binding = {"kind": kind, "source": source, "revision": assets.REVISION, "sha256": catalog.sha256(file)}
            rows.append({**binding, "file": str(file), "review": {
                **binding, "evidence": [source], "scope": assets.SCOPE,
                "decisions": {"local": "approved", "aggregates": "approved"},
            }, "publication": dict.fromkeys(catalog.PUBLICATION, source)})
    catalog.import_rows(catalog_root, rows)
    assert assets.cleared(catalog_root, upstream, "aggregates") == assets.cleared(catalog_root, upstream, "local")

    edited = deepcopy(rows[-1])
    edited["review"]["decisions"]["aggregates"] = "denied"
    catalog.import_rows(catalog_root, [edited])
    assert len(assets.cleared(catalog_root, upstream, "local")) == 16
    with pytest.raises(ValueError, match="aggregates clearance"):
        assets.cleared(catalog_root, upstream, "aggregates")

    alternate = tmp_path / "different-file.xlsx"
    original = Path(edited["file"])
    alternate.write_bytes(original.read_bytes())
    catalog.import_rows(catalog_root, [{**edited, "file": str(alternate)}])
    with pytest.raises(ValueError, match="local clearance"):
        assets.cleared(catalog_root, upstream, "local")

    catalog.import_rows(catalog_root, [rows[-1]])
    original.write_bytes(b"changed from the approved content")
    with pytest.raises(ValueError, match="local clearance"):
        assets.cleared(catalog_root, upstream, "local")


def test_projection_year_end_maturity_and_acquisition():
    np = pytest.importorskip("numpy")
    with pytest.MonkeyPatch.context() as imports:
        imports.syspath_prepend(str(Path(__file__).resolve().parents[1]))
        from tools.research.issue94.project import numpy_project

    points = np.array([[1, 45, 10, 1, 1000, 107, 100],
                       [2, 45, 10, 1, 1000, 108, 100],
                       [3, 45, 10, 1, 1000, 120, 100],
                       [4, 45, 10, 1, 1000,   0, 100]], dtype=float)
    factors = np.stack([np.full(240, 5), np.ones(240)])
    result, begin, end, pid = numpy_project(points, np.zeros((1, 80, 6)), np.zeros((1, 21)), factors)
    assert pid > 0 and begin < end
    assert result[0, :, 0].tolist() == [1, 2, 3, 4]
    assert result[0, :, 1:3].tolist() == [[1140, 95], [1140, 0], [0, 0], [-360, 1140]]
    assert result[0, 0, 21:].tolist() == [1300, 0, 65, 0, 1235]
    assert result[0, 2, 1:].tolist() == [0] * 25


def test_pyo3_release_matches_numpy_across_scenarios_and_workers():
    build = os.environ.get("ISSUE94_BUILD")
    if not build:
        pytest.skip("Set ISSUE94_BUILD to the release-build directory")
    import numpy as np
    from tools.research.issue94.benchmark import check_build
    from tools.research.issue94.project import native_extension, numpy_project

    _, binary = check_build(Path(build))
    native = native_extension(binary)
    points = np.array(
        [[1, 45, 10, 1, 1000, 0, 100], [2, 36, 20, 3, 1500, 107, 75], [3, 50, 10, 1, 900, 120, 80]],
        dtype="<f8",
    )
    mortality = np.stack([np.zeros((80, 6)), np.full((80, 6), 0.002)])
    lapse = np.stack([np.zeros(21), np.full(21, 0.01)])
    factors = np.stack([np.full(240, 5.0), 1.03 ** (-np.arange(240) / 12)])
    inputs = (points, mortality, lapse, factors)
    expected = numpy_project(*inputs)[0]
    payload = [array.astype("<f8", copy=False).tobytes() for array in inputs]
    for workers in (1, 2):
        raw, *_, ids, pid = native.run(*payload, workers, 1)
        assert pid == os.getpid() and len(set(ids)) == workers
        actual = np.frombuffer(raw, dtype="<f8").reshape(3, 2, 26).transpose(1, 0, 2)
        np.testing.assert_allclose(actual, expected, rtol=1e-12, atol=1e-12)
    with pytest.raises(ValueError, match="Invalid cluster buffer"):
        native.run(payload[0][:-1], *payload[1:], 1, 1)


def test_comparison_rejects_wrong_ids_axes_and_values_with_json_evidence():
    np = pytest.importorskip("numpy")
    values = np.zeros((1, 2, 2))
    ids = np.array([[1, 2]])
    cases = (assets.CASES[0],)
    fields = ((0, "pv_premiums"),)
    expected = (values, ids, cases, fields)
    assert reconcile(expected, expected)["checked_values"] == 4
    numerical = values.copy()
    numerical[0, 0, 1], numerical[0, 1, 0] = 2e-6, np.nan
    checked = reconcile((numerical, ids, cases, fields), expected)
    assert checked["nonfinite"] == checked["outside_tolerance"] == 1
    assert checked["first_difference"]["field"] == "pv_premiums"
    assert checked["first_difference"]["scenario"] == "base"
    assert not checked["passed"]
    json.dumps(checked, allow_nan=False)
    bad = reconcile((values, np.array([[2, 2]]), cases, (("pv_premiums", 0),)), expected)
    assert bad["axes"]["policy"] == {"missing": 1, "extra": 0, "duplicate": 1, "order": 1}
    assert bad["axes"]["field"]["order"] == 2
    assert bad["first_difference"]["axis"] == "policy"
    assert not bad["passed"]
    json.dumps(bad, allow_nan=False)
    malformed = reconcile((values, ids.ravel(), cases, fields), expected)
    assert malformed["first_difference"] == {"axis": "shape_or_type"}


def test_memory_rejects_launcher_only_and_sums_only_complete_timed_readings():
    pytest.importorskip("numpy")
    with pytest.MonkeyPatch.context() as imports:
        imports.syspath_prepend(str(Path(__file__).resolve().parents[1]))
        from tools.research.issue94.benchmark import memory

    samples = [(1, 3, [(100, 2000), (200, 1000)]),
               (10, 11, [(100, 3)]),
               (11, 12, [(100, 3), (200, 97), (300, 13)]),
               (13, 14, [(100, 4), (200, 94), (300, 28)]),
               (15, 16, [(100, 3000), (200, 1), (300, 1)])]
    with pytest.raises(ValueError, match="actual evaluator"):
        memory(samples, 10, 11, [100, 200])
    assert memory(samples, 10, 15, [100, 200, 300]) == {
        "bytes": 126, "samples": 2, "all_window_samples": 3, "at_peak_ns": (13, 14),
        "rss_pid_bytes": [(100, 4), (200, 94), (300, 28)],
    }
    with pytest.raises(ValueError, match="observed process members"):
        report.execution("upstream", {"phases": {}, "memory": {"rss_pid_bytes": [(100, 5)]}},
                         {"pid": 100, "evaluator_pid": 200})


def test_public_aggregates_discard_rows_and_enforce_complete_reference():
    check = {"passed": True, "checked_values": report.OUTPUTS, "nonfinite": 0, "outside_tolerance": 0,
             "first_difference": None, "largest_abs": 1e-11,
             "axes": {"shape": 0, **{axis: dict.fromkeys(("order", "missing", "extra", "duplicate"), 0)
                                     for axis in ("scenario", "policy", "field")}},
             "worst": {"policy_id": 123, "message": "unapproved-private-row"},
             "scenarios": [{"scenario": case, "checked_values": report.OUTPUTS // 3, "nonfinite": 0,
                            "outside_tolerance": 0, "largest_abs": 1e-11} for case, *_ in assets.CASES]}
    report.checked_comparison(check, assets.CASES)
    summary = report.validation([{"comparison": {"snapshot": check, "upstream": check}}])
    assert summary["snapshot"]["values"] == 750_000
    assert summary["snapshot"]["worst_scenarios"] == sorted(case[0] for case in assets.CASES)
    assert "unapproved-private-row" not in json.dumps(summary)
    assert "policy_id" not in json.dumps(summary)
    with pytest.raises(ValueError, match="Incomplete or failed"):
        report.checked_comparison({**check, "checked_values": 749_999}, assets.CASES)
