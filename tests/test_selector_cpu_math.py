"""Real #178 host, independently checked operands, and retained decisions."""

from contextlib import closing
from decimal import Decimal, ROUND_HALF_UP
import json
import math
import os
import shutil
import subprocess
import sys

from openpyxl import Workbook, load_workbook
import pytest

from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from tools.research.issue153.protocol import Difference, read_rows, write_rows
from tools.research.issue165 import math_build, math_fixture
from tools.research.issue165.generate import generate
from tools.research.issue165.replay import compile_bundle, math_environment, verify_attempt
from tools.research.issue177 import fixtures as reservoir


@pytest.fixture(scope="module")
def compiler():
    rustc = shutil.which("rustc")
    if not rustc:
        pytest.skip("native selector tests require rustc")
    return rustc


def run(binary, root, requests, env, variant="full", *options, mode="cpu"):
    return subprocess.run(
        [binary, mode, variant, root, "1", str(2**20), *options, requests],
        capture_output=True,
        text=True,
        env=env,
        timeout=30,
    )


def test_retain_decisions_aliases_checked_inputs_and_folded_constants(tmp_path, compiler):
    source = tmp_path / "public.xlsx"
    math_fixture.fixture(source)
    with closing(load_workbook(source)) as book:
        sheet = book.active
        for column, formula in zip(
            "ABCDEFGH",
            (
                "A1^0.5",
                "A2+0",
                "IF(B2>1,7,8)",
                "INDEX(Z1:Z2,MOD(A1,2)+1)",
                "1/(A1^0.5-1)",
                "ROUND(MOD(A1,3),0)",
                "MOD(3,2)+A1",
                "2^3+A1",
            ),
            strict=True,
        ):
            sheet[f"{column}2"] = "=" + formula
        book.save(source)
    args = (math_fixture.SELECTOR, [f"Math!{c}2" for c in "CDEFGH"], 1, 2)
    plan = generate(source, tmp_path / "bundle", *args, cpu_math=True, id_columns=0)
    assert {site["retained"] for site in plan["cpu_math"]["sites"]} == {
        "IF",
        "INDEX",
        "checked_div",
        "ROUND",
        "constant operands",
    }
    assert (
        len(plan["cpu_math"]["sites"]) == 5
    )  # The literal power was already folded by the binder.
    if "-windows-gnu" in subprocess.check_output([compiler, "-vV"], text=True):
        with pytest.raises(ValueError, match="no eligible dynamic"):
            compile_bundle(
                tmp_path / "bundle", tmp_path / "unavailable.exe", compiler, cpu_math="pow"
            )
        with pytest.raises(ValueError, match="missing ucrtbase.dll symbol"):
            math_build._windows_library("ucrtbase.dll", ("missing_math_function",))
    for column, name in zip("QRS", ("POWER", "EXP", "LN"), strict=True):
        with pytest.raises(ValueError, match=f"unsupported selector expression call {name}"):
            generate(source, tmp_path / name, args[0], [f"Math!{column}1"], 1, 2, cpu_math=True)


def test_leading_identifier_count_without_coordinate_evidence(tmp_path):
    source = tmp_path / "public.xlsx"
    math_fixture.fixture(source)
    targets = math_fixture.TARGETS[:2]
    for count in (None, 0, 1, 2):
        plan = generate(
            source,
            tmp_path / str(count),
            math_fixture.SELECTOR,
            targets,
            1,
            2,
            cpu_math=True,
            id_columns=count,
        )
        math_plan = plan["cpu_math"]
        assert math_plan.get("id_columns") == count
        assert sum(s["retained"] == "identifier" for s in math_plan["sites"]) == (
            2 if count is None else count
        )
    for count in (-1, True, 2, 3):
        with pytest.raises(ValueError, match="id_columns"):
            generate(
                source,
                tmp_path / "invalid",
                math_fixture.SELECTOR,
                targets[:1],
                1,
                2,
                cpu_math=True,
                id_columns=count,
            )
    with pytest.raises(ValueError, match="id_columns"):
        generate(source, tmp_path / "default", *math_fixture.ARGS, id_columns=0)


def test_exact_identifier_and_independent_metric_without_coordinate_evidence(tmp_path, compiler):
    source = tmp_path / "public.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "M"
        sheet["A1"] = 1
        sheet["B1"] = sheet["C1"] = sheet["F1"] = "=(131+A1)^0.1111111111111111"
        sheet["D1"] = "=A1+(B1-C1)"
        sheet["E1"] = "=IF(C1>1,7,8)"
        book.save(source)

    # Replacing only B1 changed the first identifier to 0.9999999999999998 on Windows GNU.
    implicit = tmp_path / "implicit"
    plan = generate(source, implicit, "M!A1", ["M!D1", "M!E1"], 1, 2, cpu_math=True)
    assert all(site["retained"] for site in plan["cpu_math"]["sites"])
    mode = "framework"
    if os.name == "nt" and "-windows-gnu" in subprocess.check_output([compiler, "-vV"], text=True):
        mode = "pow"
        with pytest.raises(ValueError, match="no eligible dynamic"):
            compile_bundle(implicit, tmp_path / "unavailable.exe", compiler, cpu_math=mode)

    bundle, binary = tmp_path / "bundle", tmp_path / "candidate.exe"
    targets = ["M!D1", "M!F1", "M!E1"]
    generate(source, bundle, "M!A1", targets, 1, 2, cpu_math=True, id_columns=1)
    compile_bundle(bundle, binary, compiler, cpu_math=mode, trace_math=True)
    requests, reference = tmp_path / "requests", tmp_path / "reference"
    write_rows(requests, [1, 2])
    write_rows(reference, [[n, (131 + n) ** (1 / 9), 7] for n in (1, 2)])
    output = tmp_path / "output"
    proc = run(binary, output, requests, math_environment(bundle, binary))
    assert not proc.returncode, proc.stderr
    contract = {"targets": targets, "columns": targets, "id_columns": 1, "tolerance": 1e-12}
    args = (bundle, output / "1", requests, contract, {"independent": reference})
    report = verify_attempt(*args, binary=binary)
    assert report["checks"]["independent"]["checked"] == 4
    assert report["execution"]["cpu_math"]["calls"]["pow"] == 2
    with pytest.raises(Difference, match="CPU math identifier columns"):
        verify_attempt(*args[:3], {**contract, "id_columns": 0}, args[4], binary=binary)


def test_replay_run_accepts_ordinary_bundle(tmp_path, compiler):
    source, bundle, binary = (
        tmp_path / "public.xlsx",
        tmp_path / "bundle",
        tmp_path / "ordinary.exe",
    )
    math_fixture.fixture(source)
    generate(source, bundle, math_fixture.SELECTOR, ["Math!E1"], 1, 16)
    compile_bundle(bundle, binary, compiler)
    requests = tmp_path / "requests"
    write_rows(requests, [2, 3])
    replay = [sys.executable, "-B", "-m", "tools.research.issue165.replay", "run", bundle, binary]
    for mode in ("cpu", "auto"):
        output = tmp_path / mode
        subprocess.run(
            [*replay, mode, "full", output, "1", str(2**20), requests], check=True, timeout=30
        )
        assert list(read_rows(output / "1/complete/rows.jsonl")) == [[-8.0], [0.25]]


def test_native_math_arms_guards_errors_and_receipts(tmp_path, compiler, monkeypatch):
    source = tmp_path / "public.xlsx"
    math_fixture.fixture(source)
    bundle = tmp_path / "bundle"
    plan = generate(
        source, bundle, *math_fixture.ARGS, cpu_math=True, id_columns=0, period_segments=True
    )
    original = generate(source, tmp_path / "default", *math_fixture.ARGS, period_segments=True)
    assert "cpu_math" not in original
    assert set(original["variants"]) == {"cpu", "auto", "require-device"}
    assert plan["variants"] == {"cpu": original["variants"]["cpu"]}
    assert set(plan["variants"]) == set(plan["cpu_math"]["modes"])
    for field in ("ordered_sha256", "mapping_sha256", "kernel_sha256", "tables_sha256"):
        assert original[field] == plan[field]
    sites = plan["cpu_math"]["sites"]
    assert sorted(site["operation"] for site in sites if not site["retained"]) == sorted(
        math_build.SYMBOLS
    )
    assert (
        next(site for site in sites if site["retained"] == "ROUND")["operation"]
        == "power_positive_exponent"
    )
    cases = [1, 2, 3, 4, 5, 6, 7, 8, 9, 16]
    requests = tmp_path / "requests"
    write_rows(requests, cases)
    target = subprocess.check_output([compiler, "-vV"], text=True)
    modes = ["original", "framework"]
    if os.name == "nt" and "-windows-gnu" in target:
        modes.extend(("pow", "fmod", "both"))
    else:
        with pytest.raises(ValueError, match="Windows GNU"):
            compile_bundle(bundle, tmp_path / "unsupported", compiler, cpu_math="pow")
    binaries, results = {}, {}
    for mode in modes:
        binary = binaries[mode] = tmp_path / f"{mode}.exe"
        build = compile_bundle(
            bundle, binary, compiler, cpu_math=mode, trace_math=mode != "original"
        )
        env = math_environment(bundle, binary)
        path = tmp_path / mode
        proc = run(binary, path, requests, env)
        assert not proc.returncode, proc.stderr
        complete = path / "1" / "complete"
        rows = results[mode] = list(read_rows(complete / "rows.jsonl"))
        proof = json.loads((complete / "stats.json").read_bytes())["cpu_math"]
        assert proof["identity"] == build["cpu_math"]["identity"]
        assert proof["binary_sha256"] == build["binary_sha256"]
        if mode != "original":
            calls = proof["calls"]
            assert calls["pow"] + calls["power_edges_retained"] == calls["fmod"] == 2 * len(cases)
            assert calls["power_edges_retained"] == (3 if mode in ("pow", "both") else 0)
        if mode in ("pow", "fmod", "both"):
            assert proof["runtime"]["ucrt"]["symbols"] == list(math_build.IMPLEMENTATIONS[mode])
        for n, row, legacy in zip(cases, rows, results["original"], strict=True):
            a, b, divisor = math_fixture.CASES[n - 1]
            if n in (8, 9):
                assert row[0] == (math.ulp(0.0) if n == 8 else 0.0)
            else:
                assert row[0] == pytest.approx(a**b, rel=1e-14, abs=0)
            assert row[1] == pytest.approx(math.sqrt(math.sqrt((n + 1) / 10)), rel=1e-14)
            assert row[2:4] == [a % -3, a % divisor]
            assert all(math.copysign(1, x) == 1 for x in row[2:4] if x == 0)
            assert row[4] == float(
                (Decimal(n - 3) / 8).quantize(Decimal(".01"), rounding=ROUND_HALF_UP)
            )
            assert row[5] == 8 + n and row[6:] == legacy[6:]
            assert row[8:] == ([11, 42, 1, 7] if row[7] > 0.452 else [12, 41, 0, 7])
        for case, error in (
            (10, "#NUM!"),
            (11, "#NUM!"),
            (12, "#DIV/0!"),
            (13, "#NUM!"),
            (14, "#DIV/0!"),
            (15, "#NUM!"),
        ):
            order = tmp_path / f"fault-{mode}-{case}.txt"
            write_rows(order, [2, case, 12])
            root = order.with_suffix("")
            assert run(binary, root, order, env).returncode
            fault = json.loads((root / "1/failure.json").read_bytes())
            assert (fault["position"], fault["selector"]) == (2, case)
            operation = "Math!H1: MOD" if case == 14 else "Math!E1: ^"
            assert f"{operation} {error}" in fault["error"]
            assert not (root / "1/complete").exists()

    assert results["framework"] == results["original"]
    if "both" in modes:
        assert results["both"] == results["pow"] and results["fmod"] == results["original"]
    binary = binaries[modes[-1]]
    env = math_environment(bundle, binary)
    for mode in ("auto", "require-device"):
        assert "forced cpu mode" in run(binary, tmp_path / mode, requests, env, mode=mode).stderr
    assert "missing CPU math proof" in run(binary, tmp_path / "direct", requests, {}).stderr
    assert (
        "budget"
        in run(binary, tmp_path / "small", requests, env, "full", "--memory-bytes", "1").stderr
    )
    with pytest.raises(ValueError, match="missing CPU math"):
        math_environment(tmp_path / "default", binary)
    reference = tmp_path / "original.jsonl"
    write_rows(reference, results["original"])
    contract = {
        "targets": math_fixture.TARGETS,
        "columns": math_fixture.TARGETS,
        "id_columns": 0,
        "tolerance": 1e-12,
    }
    args = (bundle, tmp_path / modes[-1] / "1", requests, contract, {"baseline": reference})
    report = verify_attempt(*args, binary=binary)
    assert report["checks"]["baseline"]["checked"] == len(cases) * len(math_fixture.TARGETS)
    if hasattr(os, "sched_getaffinity"):
        from tools.research.issue165.measure import run_pairs

        paired = tmp_path / "paired"
        inputs = (bundle, binary, paired, requests, contract, {"baseline": reference})
        options = dict(
            cpu_ids=[min(os.sched_getaffinity(0))],
            memory_bytes=2**30,
            temp_bytes=2**20,
            rounds=1,
            resident_rounds=1,
        )
        with pytest.raises(ValueError, match="excluded for require-device"):
            run_pairs(*inputs, **options)
        assert not paired.exists()
        comparison = run_pairs(
            *inputs, candidate_mode="cpu", candidate_variant="segmented", **options
        )
        assert comparison["all_reconciled_within_budget"]
    receipt = args[1] / "reconciliation.json"
    saved = receipt.read_bytes()
    with pytest.raises(ValueError, match="--binary"):
        verify_attempt(*args)
    with pytest.raises(FileNotFoundError, match=r"btoh\.build\.json"):
        verify_attempt(*args, binary=tmp_path / "btoh.exe")
    with pytest.raises(Difference, match="CPU math execution differs"):
        verify_attempt(*args, binary=binaries["original"])
    assert (args[1] / "complete").is_dir() and not (args[1] / "quarantine").exists()
    assert not (args[1] / "reconciliation_failure.json").exists()
    assert verify_attempt(*args, binary=binary) == report
    assert receipt.read_bytes() == saved
    stats_file = args[1] / "complete/stats.json"
    changed_stats = json.loads(stats_file.read_bytes())
    changed_stats["cpu_math"]["identity"] = "different execution"
    stats_file.write_text(json.dumps(changed_stats), encoding="utf-8")
    with pytest.raises(Difference, match="CPU math execution differs"):
        verify_attempt(*args, binary=binary)
    assert (args[1] / "quarantine").is_dir()
    assert receipt.read_bytes() == saved
    with monkeypatch.context() as changed:
        changed.setattr(math_build, "_runtime", lambda *_: {"version": "other"})
        with pytest.raises(ValueError, match="stale CPU math"):
            math_environment(bundle, binary)
    link_map = binary.with_suffix(".map")
    saved_map = link_map.read_bytes()
    link_map.write_bytes(b"other link map")
    with pytest.raises(ValueError, match="stale CPU math"):
        math_environment(bundle, binary)
    link_map.write_bytes(saved_map)
    swapped = tmp_path / "wrong.exe"
    shutil.copyfile(binary, swapped)
    shutil.copyfile(
        binaries["original"].with_suffix(".build.json"), swapped.with_suffix(".build.json")
    )
    with pytest.raises(ValueError, match="stale CPU math"):
        math_environment(bundle, swapped)


def test_eligible_ops_on_real_reuse_and_cut_paths(tmp_path, compiler):
    source = tmp_path / "reservoir.xlsx"
    declaration = reservoir.fixture(source)
    with closing(load_workbook(source)) as book:
        sheet = book.active
        for column, formula in zip(
            "OPQRSTU",
            (
                "B1^C1",
                "B1^0.5",
                "MOD(B1,3)",
                "MOD(B1,C1)",
                "ROUND(B1/8,2)",
                "-((B1-B1)^3)",
                "MOD(-(B1-B1),-3)",
            ),
            strict=True,
        ):
            sheet[f"{column}1"] = "=" + formula
        book.save(source)
    targets = reservoir.TARGETS + [f"Reservoir!{c}1" for c in "OPQRSTU"]
    args = (reservoir.ARGS[0], targets, *reservoir.ARGS[2:])
    evidence = prepare_selector_evidence(source, *args, declaration)
    bundle = tmp_path / "bundle"
    plan = generate(source, bundle, *args, evidence=evidence, period_segments=True, cpu_math=True)
    assert set(plan["variants"]) == {"cpu"}
    assert not plan["device_layouts"]["names"]
    assert {"full", "reuse", "segment-full", "segmented", "reuse-segmented"} <= set(
        plan["variants"]["cpu"]
    )
    ids = reservoir.requests()
    requests = tmp_path / "requests.txt"
    write_rows(requests, ids)
    modes = ["framework"]
    if os.name == "nt" and "-windows-gnu" in subprocess.check_output([compiler, "-vV"], text=True):
        modes.append("both")
    for mode in modes:
        binary = tmp_path / f"{mode}.exe"
        compile_bundle(bundle, binary, compiler, cpu_math=mode, trace_math=True)
        env = math_environment(bundle, binary)
        for variant in plan["variants"]["cpu"]:
            output = tmp_path / f"{mode}-{variant}"
            proc = run(binary, output, requests, env, variant)
            assert not proc.returncode, proc.stderr
            complete = output / "1/complete"
            stats = json.loads((complete / "stats.json").read_bytes())
            calls = stats["cpu_math"]["calls"]
            assert calls["pow"] > 0 and calls["fmod"] > 0
            if "reuse" in variant:
                assert sum(stats["formula_reuses_fixed_p_s_ps"]) > 0
            if variant.endswith("segmented"):
                assert stats["omitted_segment_periods"] > 0
            for n, row in zip(ids, read_rows(complete / "rows.jsonl"), strict=True):
                expected = reservoir.reference(n)
                p, s = expected[:2]
                assert row[:-7] == expected
                assert row[-7] == p**s
                assert row[-6] == pytest.approx(math.sqrt(p), rel=1e-14)
                assert row[-5:-2] == [p % 3, p % s, (p * 100 // 8 + int(p % 2 != 0)) / 100]
                assert [math.copysign(1, x) for x in row[-2:]] == [-1, 1]
