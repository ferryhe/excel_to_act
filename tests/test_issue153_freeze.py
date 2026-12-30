import json
import subprocess

import pytest

from tools.research.issue153 import measure, private, reliability
from tools.research.issue153.fixtures import _b_workbook, b_reference
from tools.research.issue153.protocol import file_sha, write_rows
from tools.research.issue153.reliability import freeze


def test_private_shards_preserve_order_and_independent_metrics(tmp_path, monkeypatch):
    from openpyxl import Workbook

    workbook = Workbook()
    _b_workbook(workbook)
    source = tmp_path / "source.xlsx"
    workbook.save(source)
    workbook.close()
    order_a, order_b = tmp_path / "order-a.jsonl", tmp_path / "order-b.jsonl"
    reference_a, reference_b = tmp_path / "ref-a.jsonl", tmp_path / "ref-b.jsonl"
    for order, reference, selectors in ((order_a, reference_a, [1, 4]),
                                        (order_b, reference_b, [7, 1, 3])):
        write_rows(order, selectors)
        write_rows(reference, (b_reference(n) for n in selectors))
    monkeypatch.setattr(private, "SHARD", 2)
    monkeypatch.setattr(measure, "SHARD", 2)
    output = tmp_path / "private"
    prepared = private.prepare(source, output, 3, 3, "synthetic independent oracle",
                               order_files=[order_a, order_b], reference_jsonl=[reference_a, reference_b])
    folder, manifest = measure.dataset(output, "B")
    assert [chunk["rows"] for chunk in prepared["B"]["reference"]["parts"]] == [2, 2, 1]
    assert list(measure._reference_rows(folder, manifest["reference"]["parts"])) == [
        b_reference(n) for n in [1, 4, 7, 1, 3]]
    checked = measure.run(output, "B", tmp_path / "measurements")
    assert checked["qualified"]
    assert checked["checks"]["baseline"]["cold-1"]["checked"] == 125
    assert checked["checks"]["candidate"]["cold-6"]["method"] == "verified_shard_digest"


def test_24_formula_probe_preserves_unobserved_states(tmp_path):
    root = tmp_path / "frozen"
    report = freeze(root)
    probe = json.loads((root / "probe.json").read_bytes())
    assert len(report["targets"]) == 24
    for target in probe["targets"]:
        assets = target["assets"]
        workbook = root / assets["recreated_workbook_path"]
        assert workbook.parent == root / "workbooks"
        assert workbook.name == f"{target['case']}.xlsx"
        assert file_sha(workbook) == assets["recreated_workbook_sha256"]
    assert probe["historical_142"]["cell_observations"] == "unverified"
    by_case = {row["case"]: row for row in probe["targets"]}
    case = by_case["B4"]
    assert case["source_target"] == "M!B1" and case["requested_values"] == [1, 2, 3]
    assert [row["raw"] for row in case["original_python"]["requests"]] == [1, 256, 6561]
    assert [row["classification"] for row in case["original_python"]["requests"]] == [
        "match", "mismatch", "mismatch",
    ]
    assert case["rust"]["classification"] == case["excel"]["level"] == "unverified"
    assert by_case["C3"]["original_python"]["classification"] == "bind_rejection"
    assert by_case["C2"]["original_python"]["requests"][0]["classification"] == "exit"


def test_starting_probe_hash_accepts_git_and_windows_line_endings(tmp_path, monkeypatch):
    raw = reliability.PROBE.read_bytes().replace(b"\r\n", b"\n")
    source = tmp_path / "reliability.py"
    monkeypatch.setattr(reliability, "PROBE", source)
    for newline in (b"\n", b"\r\n"):
        source.write_bytes(raw.replace(b"\n", newline))
        assert reliability._lf_sha(source) == reliability.FROZEN_PROBE_SHA
        assert len(reliability._load_probe().CASES["B"]) == 4
    source.write_bytes(raw + b"# changed semantic source\n")
    with pytest.raises(ValueError, match="starting revision"):
        reliability._load_probe()


@pytest.mark.parametrize("git_file", [False, True])
def test_private_prepare_and_run_refuse_a_second_git_worktree(tmp_path, git_file):
    from openpyxl import Workbook

    checkout = tmp_path / "other-checkout"
    command = ["git", "init", "-q"]
    if git_file:
        command.extend(("--separate-git-dir", str(tmp_path / "metadata")))
    subprocess.run([*command, str(checkout)], check=True)
    assert (checkout / ".git").is_file() == git_file
    assert subprocess.check_output(["git", "-C", str(checkout), "rev-parse", "--is-inside-work-tree"],
                                   text=True).strip() == "true"
    source, reference = tmp_path / "source.xlsx", tmp_path / "reference.jsonl"
    workbook = Workbook()
    _b_workbook(workbook)
    workbook.save(source)
    workbook.close()
    write_rows(reference, (b_reference(n) for n in range(1, 10)))
    arguments = (3, 3, "synthetic independent oracle")
    private_out = checkout / "prepared"
    with pytest.raises(ValueError, match="outside Git worktrees"):
        private.prepare(source, private_out, *arguments, reference_jsonl=[reference])
    assert not private_out.exists()
    external = tmp_path / "external"
    private.prepare(source, external, *arguments, reference_jsonl=[reference])
    run_out = checkout / "measured"
    with pytest.raises(ValueError, match="outside Git worktrees"):
        measure.run(external, "B", run_out)
    assert not run_out.exists()


def test_starting_probe_observations_do_not_execute_live_generator(tmp_path, monkeypatch):
    def unexpected(*args, **kwargs):
        pytest.fail("The published archive must not execute the live generator")

    monkeypatch.setattr(subprocess, "run", unexpected)
    case = next(row for row in freeze(tmp_path / "frozen")["targets"] if row["case"] == "B4")
    assert [row["raw"] for row in case["original_python"]["requests"]] == [1, 256, 6561]
    assert set(case["starting_generated_sources"]) == {"python", "rust"}


def test_starting_probe_rejects_unbound_supplied_log(tmp_path):
    log = tmp_path / "later.log"
    log.write_text("B4 =A1^2^3 expected (1, 64, 729)\n   case.py [1, 64, 729] ['match', 'match', 'match']\n",
                   encoding="utf-8")
    destination = tmp_path / "frozen"
    with pytest.raises(ValueError, match="does not match the archived starting observations"):
        freeze(destination, probe_log=log)
    assert not destination.exists()


def test_starting_archive_digest_refuses_changed_record(tmp_path, monkeypatch):
    data = json.loads(reliability.STARTING_ARCHIVE.read_bytes())
    case = next(row for row in data["cases"] if row["case"] == "B4")
    case["python"][1] = {"raw": 64, "classification": "match"}
    changed = tmp_path / "starting-probe.json"
    changed.write_text(json.dumps(data), encoding="utf-8")
    monkeypatch.setattr(reliability, "STARTING_ARCHIVE", changed)
    destination = tmp_path / "frozen"
    with pytest.raises(ValueError, match="pinned starting archive"):
        freeze(destination)
    assert not destination.exists()
