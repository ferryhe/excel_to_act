"""Build the public benchmark tables with Python's standard library."""

import argparse
import hashlib
import json
import math
import re
import sys
from pathlib import Path
from statistics import fmean, median
from tempfile import TemporaryDirectory

from tools.research.samples24.life10k import hybrid_replay as selector_replay
from tools.research.samples24.loops import backend_comparison, hybrid_replay

ROOT = Path(__file__).resolve().parents[3]
RELEASE = "2026-12-28.1"
SYNTHETIC_RELEASE = "2026-12-28.2"
AFTER_108_RELEASE = "2026-12-28.3"
AFTER_118_RELEASE = "2026-12-28.4"
SOURCE_24 = "tools/research/samples24"
SOURCE_AFTER_108 = SOURCE_24 + "/after108"
SOURCE_AFTER_118 = SOURCE_24 + "/after118"
SOURCE_93 = "tools/research/issue95/approved"
SOURCE_94 = "tools/research/issue94"
PIN = "7d6bedb9303d727bc4deb33d6c131ed768a46474"
REPO = "https://github.com/ferryhe/excel_to_act"
DOC_93 = REPO + "/blob/432a344dc3eec0a1a3e5371ba92349b8e641a974/tools/research/issue93/README.md"
DOC_94 = REPO + "/blob/417dba616b8360ff8e1856a449542cd9755fe26a/tools/research/issue94/README.md"

# Hashes of reviewed UTF-8 with LF, independent of Git's checkout newline setting.
EXPANDED = SOURCE_24 + "/expanded/measurements.json"
PERFORMANCE = SOURCE_24 + "/uniform/results.json"
LIFE = SOURCE_24 + "/life10k/results.json"
LOOPS = SOURCE_24 + "/loops/results.json"
BACKENDS = SOURCE_24 + "/loops/backend-comparison.json"
CPU = SOURCE_93 + "/cpu-workbooks.json"
HYBRID = SOURCE_24 + "/loops/hybrid-results.json"
SELECTOR = SOURCE_24 + "/life10k/hybrid-results.json"
BATCHES = SOURCE_93 + "/policy-batches.json"
CPU_NAMES = ("project", "rust", "ruby")
HYBRID_DATE = "2026-12-30"
HYBRID_COMMIT = "3b378c6d369f57ed10000e5e4f53d73d786832bf"
# The approved #142 source tree and #143 summary were measured on the same host.
HYBRID_SAME_HOST = ("388c7acd2318f6eeda233d186eabf71433b14161",
                    "b1f37c571a215c72f854fac9a0fb8a5400ef474795670780d5dd768489da72ab")
MIB = 2 ** 20
APPROVED = {
    BATCHES: "f1bb5ad851e5bf929d4ad446139c8d3d48c834d5b1d1e2db1deafff5df2a3379",
    CPU: "040769f92ff1260abe1b014003d67bad00bf66f087fddb7e2245c20d24c1da1b",
    HYBRID: "b1f37c571a215c72f854fac9a0fb8a5400ef474795670780d5dd768489da72ab",
    SELECTOR: "3bf585a56f315d17d6234e8de4005d797845a07a9f17ada7b82b632637eeadd3",
    LOOPS: "4ee317d4838e33862123116daf95cc32a1f1aac64a71bf7c7559140881c6887b",
    BACKENDS: "02566f8644346c10d8486082463d9211e8085a46c126b7d4966ae4228fb5c9a7",
    LIFE: "816667d5f6ce754b5531865c7c4143ec65c62a08658e57febe8e747180098a8a",
    PERFORMANCE: "027373bb326e8b36c706571384be68ecdf1d293ad8014fd87868e658c97de6fb",
    EXPANDED: "3621e5104dde3ee10539738e7484b2a948c8e25125e99d051d8ee21c8656738a",
    f"{SOURCE_24}/report.md": "5ddde9c0de466414a87ebab6cb33a7b7b46a2ca051ff61b88f55e270f31d06c7",
    f"{SOURCE_24}/catalog-export.json": "16874c3b35aa926b3e5bbbb6a997371e326c5232a82a2e0e78f0308e4da4ca89",
    f"{SOURCE_24}/measurements.json": "5abba956e7d46e0a005cd7a472af5900f3934e66d53f550692e767d2570fea10",
    f"{SOURCE_AFTER_108}/measurements.json": "57abcad7b5e39c5c2fe4f148ddd874f2da680292b2d2bf8f0aae05b71de0dc6b",
    f"{SOURCE_AFTER_108}/report.md": "c6c141862984f12746966a0f7283dde3498626a6668249b8096985ed8410ccc7",
    f"{SOURCE_AFTER_118}/measurements.json": "ec11315f8a97b4bd18f74a47cfb7f917ddd973ce033dca2035daf6be1fdb9df7",
    f"{SOURCE_AFTER_118}/report.md": "66870660c5814302e3f5e8c52e05747e5b0b5d5df0ea7d97e8883833dd6fa3b3",
    f"{SOURCE_93}/catalog-export.json": "070fdb9f06b3de5426735b82a3fa059ea575d721d08ff61857dc39a8d232fb9e",
    f"{SOURCE_93}/public-comparison.json": "1bef0f68926d57eb0e1c926787658506e1f453b4750ec996afe5219fbafed158",
    f"{SOURCE_93}/public-comparison.md": "fa8cc97de3728dd80e6cdb0fd254aec082bedc38fc2985346de6524833c1868b",
    f"{SOURCE_94}/measurements.json": "8ff745095cadf0932456235288fe812c60ed3c866aa4355f45dadd8c71af35ca",
    f"{SOURCE_94}/report.md": "cb358b5d47841e6ff45cab3ab65a5d6a31b26122ad764af4905e4ce510a8a535",
    f"{SOURCE_94}/NOTICE": "f5cbde0b600552deed16354d7390db5bfc8e52c84e77ab897fcfc6ed1ff2dad8",
}
ASSETS = ("index.html", "style.css", "board.js", "app.js", "favicon.svg", "backends.html", "backends.js")
TITLE_TAG = b'<meta name="application-name" content="Excel benchmark archive">'


class PublishError(ValueError):
    pass


def require(condition, reason):
    if not condition:
        raise PublishError(reason)


def read_approved(root):
    files = {}
    for name, digest in APPROVED.items():
        contents = (root / name).read_bytes().replace(b"\r\n", b"\n")
        require(hashlib.sha256(contents).hexdigest() == digest, "approval mismatch")
        files[name] = contents
    return files


def validate_manifest(manifest, sample, lifelib):
    require(manifest.keys() == {"schema_version", "sources"} and manifest["schema_version"] == 1,
            "invalid catalog schema")
    sources = manifest["sources"]
    require(len(sources) == 17 and sources[0] == sample, "invalid catalog membership")
    for row in sources:
        require(row.keys() == {"sample_id", "kind", "permissions", "publication"}
                and row["permissions"] == ["aggregates"], "invalid catalog scope")
        require(row["publication"].keys() == {"title", "source_url", "license", "attribution",
                                             "notice", "modifications"}, "invalid public source fields")
    source = lifelib["source"]
    require(source == {"repository": "https://github.com/lifelib-dev/lifelib", "revision": PIN,
                       "cleared_assets": len(sources) - 1}
            and all(row["publication"]["source_url"].startswith(f"{source['repository']}/blob/{PIN}/")
                    for row in sources[1:]), "invalid lifelib provenance")


def validate_counts(counts, total):
    require(type(total) is int and total > 0 and all(type(n) is int and 0 <= n <= total for n in counts)
            and sum(counts) == total, "invalid reconciliation denominator")


def metric(stats, scale=1, *, status="observed", samples=None, speedup=None):
    if stats is None:
        return {"status": "unmeasured"}
    low, median, high = (stats[key] for key in ("min", "median", "max"))
    require(all(type(n) in (int, float) and math.isfinite(n) for n in (low, median, high))
            and 0 < low <= median <= high, "invalid measure range")
    return {"status": status, "min": low * scale, "median": median * scale, "max": high * scale,
            "samples": stats.get("samples", samples), **({"speedup": speedup} if speedup is not None else {})}


def claims_group(data):
    require(data["schema"] == "issue93.synthetic_comparison.v1", "invalid claims schema")
    rows = []
    engines = {row["engine"]: row for row in data["engines"]}
    baseline = engines["project"]
    for name, row in engines.items():
        counts = {key: row[key] for key in ("pass", "fail", "timeout", "unsupported", "skipped", "total")}
        validate_counts(tuple(counts[key] for key in ("pass", "fail", "timeout", "unsupported", "skipped")),
                        counts["total"])
        verified, targets = row["verified_formula_targets"], row["formula_targets_tested"]
        validate_counts((verified, targets - verified), targets)
        require(counts["total"] == 5 and targets == 6, "invalid claims workload denominator")
        caller = row["caller_seconds"]
        comparable = (name in {"project", "formulas"} and caller is not None
                      and baseline["caller_seconds"] is not None
                      and all(engine["pass"] == engine["total"]
                              and engine["verified_formula_targets"] == engine["formula_targets_tested"]
                              for engine in (row, baseline)))
        caller_status = "comparable" if comparable else "observed"
        ratio = baseline["caller_seconds"]["median"] / caller["median"] if comparable else None
        if name == "formulas" and comparable:
            require(math.isclose(1 / ratio, data["caller_speedups"][name], rel_tol=1e-12),
                    "invalid claims ratio")
        conversion = row["conversion"]
        converted, workbooks = conversion["converted_workbooks"], conversion["sample_workbooks"]
        validate_counts((converted, workbooks - converted), workbooks)
        rows.append({
            "name": name, "version": row["version"], "device": "CPU · 单子进程",
            "scope": "共同调用边界" if comparable else "独立计时观察",
            "accuracy": {**counts, "formula_pass": verified, "formula_total": targets},
            "code": {"converted": converted, "total": workbooks}
            if row["code_generation"] == "project_bundle" else None,
            "metrics": {
                "caller": metric(caller, 1000, status=caller_status, samples=6, speedup=ratio),
                "end_to_end": metric(row["end_to_end_seconds"], 1000, samples=6),
                "case_rate": metric(row["cases_per_second"], status=caller_status, samples=6),
                "ram_process": metric(row["peak_process_tree_bytes"], 2**-20, samples=6),
                **{key: metric(None) for key in ("cold", "change", "warm_rate")},
                "vram_warm": {"status": "na"},
            },
        })
    return {
        "id": "claims", "title": "两期赔款工作簿", "sample_class": "自建 Excel 合成样本",
        "workload": "1 份工作簿 · 5 个案例 · 6 个公式目标",
        "host": "Windows x64 · Intel CPU · 20 逻辑核",
        "date": "2026-12-28 (UTC)", "origin": "自建样本和 Windows 桌面 Excel 原生重算",
        "version": "Issue #93 · issue93.synthetic_comparison.v1",
        "baseline": "project 0.1.0", "tolerance": "绝对和相对各 1e-12",
        "method": DOC_93, "issue": REPO + "/issues/93", "run": REPO + "/pull/97",
        "report": "claims-report.md", "primary": "caller", "rows": rows,
        "notes": "每个工具 6 次独立进程运行。调用方计时包含输入应用、求值和输出整理。"
                 "project 与 formulas 共享此比较口径。Formualizer、Pycel 使用各自的增量路径。"
                 "端到端含新进程、初始化、结果写入和退出，各工具初始化与生成工作不同。"
                 "调用方吞吐按每轮 5 个案例除以调用方耗时，再汇总中位数和范围。"
                 "公开汇总未单列冷启动、改值或暖态吞吐。"
                 "主机内存是该轮进程树工作集峰值，不能跨工具当作等价初始化的排名。",
        "code_method": "评估步骤包括检查生成的业务函数名与依赖。单改一个输入时沿用同一运行包。"
                       "修改源公式后独立重新生成，按相同的五个案例检查依赖和输出变化。"
                       "维护试验的逐项结果与耗时未纳入公开汇总。",
    }


LIFE_PATHS = {
    "upstream": ("上游 modelx", "modelx", "CPU · 单核"),
    "python-1": ("Python 单核", "python", "CPU · 单核"),
    "python-2": ("Python 双核", "python", "CPU · 双核"),
    "pyo3-1": ("PyO3 单核", "pyo3", "CPU · 单核"),
    "pyo3-2": ("PyO3 双核", "pyo3", "CPU · 双核"),
    "cuda": ("CUDA + CPU", "torch", "CUDA · RTX 5080"),
}


def life_reconciliation(path, outputs, tolerance):
    accuracy = {}
    for key, comparisons in (("snapshot", 10), ("upstream", 11)):
        row = path["reconciliation"][key]
        require(row["comparisons"] == comparisons and row["values"] == comparisons * outputs,
                "invalid lifelib denominator")
        accuracy[key] = {field: row[field] for field in
                         ("values", "outside_tolerance", "nonfinite", "structural_mismatches", "largest_abs")}
        accuracy[key]["expected"] = comparisons * outputs
    reconciled = all(row["largest_abs"] <= tolerance and
                     not any(row[key] for key in ("outside_tolerance", "nonfinite", "structural_mismatches"))
                     for row in accuracy.values())
    return accuracy, reconciled


def life_group(data):
    workload = data["workload"]
    outputs, tolerance = workload["outputs_per_batch"], workload["absolute_tolerance"]
    require(outputs == workload["policies"] * len(workload["scenarios"]) * workload["outputs_per_scenario_policy"]
            and outputs > 0, "invalid lifelib output count")
    paths = data["paths"]
    baseline = paths["upstream"]
    rows = []
    for key, (name, backend, device) in LIFE_PATHS.items():
        path = paths[key]
        accuracy, reconciled = life_reconciliation(path, outputs, tolerance)
        _, baseline_reconciled = life_reconciliation(baseline, outputs, tolerance)
        rank_scope = "comparable" if reconciled and baseline_reconciled else "observed"
        metrics = {}
        for timing, phase, samples in (("cold", "cold", 3), ("first", "first", 1), ("warm", "warm", 5),
                                       ("change", "changed", 1), ("restore", "restored", 1)):
            stats = path[phase]["wall_s"]
            require(stats["samples"] == samples, "invalid lifelib timing sample count")
            ratio = baseline[phase]["wall_s"]["median"] / stats["median"]
            if "speedup" in path[phase]:
                require(math.isclose(ratio, path[phase]["speedup"]["upstream"], rel_tol=1e-12),
                        "invalid lifelib ratio")
            metrics[timing] = metric(stats, 1000, status=rank_scope,
                                     speedup=ratio if rank_scope == "comparable" else None)
            metrics[f"ram_{timing}"] = metric(path[phase]["rss_bytes"], 2**-20, status=rank_scope)
            memory = path[phase]["phases"].get("allocated_bytes")
            metrics[f"vram_{timing}"] = metric(memory, 2**-20) if key == "cuda" else {"status": "na"}
        warm = path["warm"]
        rate = {**warm["wall_s"], "median": warm["outputs_per_s"],
                "min": outputs / warm["wall_s"]["max"], "max": outputs / warm["wall_s"]["min"]}
        require(math.isclose(rate["median"], outputs / warm["wall_s"]["median"], rel_tol=1e-12),
                "invalid lifelib throughput")
        metrics["warm_rate"] = metric(rate, status=rank_scope)
        rows.append({"name": name, "version": f"{backend} {data['versions'][backend]}",
                     "device": device, "scope": "完整批次共同边界", "accuracy": accuracy,
                     "code": None, "metrics": metrics})
    host = data["host"]
    return {
        "id": "lifelib", "title": "lifelib 定期寿险投影", "sample_class": "lifelib 合成在保保单",
        "workload": "10,000 份保单 × 3 个情景 × 25 项输出 · 750,000 个值/批次",
        "host": f"{host['os']} · {host['logical_cpus']} 逻辑核 · {host['gpu']}",
        "date": "2026-12-28 (UTC)", "origin": "固定版 lifelib 样本、上游静态表与独立 modelx 原样运行",
        "version": f"Issue #94 · lifelib {PIN}", "runtime": data["versions"],
        "baseline": "上游 modelx", "tolerance": "数值绝对容差 1e-6",
        "method": DOC_94, "issue": REPO + "/issues/94", "report": "lifelib-report.md",
        "primary": "warm", "rows": rows,
        "notes": "同机的 CPU 和 CUDA 路径完成同一批次，设备列标明执行资源。"
                 "冷启动从启动新进程到完整结果可用，保留操作系统文件缓存。首批、暖态、改值与恢复从输入处理到结果可用。"
                 "改值调整退保与死亡压力，改值与恢复各测一次。暖态五次完整重算，未复用投影结果。"
                 "暖态吞吐为每批输出数除以暖态耗时，范围使用对应的最慢和最快批次。"
                 "主机内存为进程树采样峰值，瞬时峰值可能遗漏。显存为 PyTorch 已分配峰值，CPU 路径不适用。",
        "code_method": "本组直接比较已有投影实现。未执行 Excel 代码生成或生成代码维护试验。",
    }


def initial_dataset(root):
    approved = read_approved(root)
    manifest = json.loads(approved[f"{SOURCE_93}/catalog-export.json"])
    claims = json.loads(approved[f"{SOURCE_93}/public-comparison.json"])
    life = json.loads(approved[f"{SOURCE_94}/measurements.json"])
    validate_manifest(manifest, claims["sample"], life)
    data = {"release": RELEASE, "groups": [claims_group(claims), life_group(life)]}
    return {
        "benchmarks.json": (json.dumps(data, ensure_ascii=False, allow_nan=False,
                                       separators=(",", ":")) + "\n").encode(),
        "catalog-export.json": approved[f"{SOURCE_93}/catalog-export.json"],
        "claims-report.md": approved[f"{SOURCE_93}/public-comparison.md"],
        "lifelib-report.md": approved[f"{SOURCE_94}/report.md"].replace(
            b"(measurements.json)", f"({DOC_94.rsplit('/', 1)[0]}/measurements.json)".encode()
        ).replace(b"(README.md)", f"({DOC_94})".encode()),
        "NOTICE.txt": approved[f"{SOURCE_94}/NOTICE"],
    }


def synthetic_common(sample):
    return sample["targets"] > 0 and all(v.get("correct") == sample["targets"]
                                         for v in sample["engines"].values())


def synthetic_metrics(samples, engine):
    runs = [s["engines"][engine] for s in samples]
    times = [sum(v["ms"][i] for v in runs) for i in range(6)]

    def observed(values):
        return metric({"min": min(values), "median": median(values), "max": max(values)},
                      samples=len(values), status="comparable")

    return {"reload": observed(times[1:]), "first_load": observed(times[:1]),
            "file_peak": observed([v["mib"] for v in runs])}


def synthetic_group(measurements, catalog):
    samples = measurements["samples"]
    versions = measurements["versions"]
    require(len(samples) == len(catalog["sources"]) == 24 and len(versions) == 4,
            "invalid synthetic workload")
    for sample, source in zip(samples, catalog["sources"], strict=True):
        require(source["permissions"] == ["aggregates", "redistribution"]
                and source["sample_id"] == sample["sample_id"]
                and source["publication"]["title"] == sample["name"]
                and sample["engines"].keys() == versions.keys(), "invalid synthetic provenance")
    books = [s for s in samples if s["targets"]]
    invalid, = [s for s in samples if not s["targets"]]
    common = [s for s in books if synthetic_common(s)]
    require(len(books) == 23 and common, "missing synthetic comparison")
    total = sum(s["checked"] for s in books)
    rows = []

    for engine, version in versions.items():
        cases = [s["engines"][engine] for s in books]
        correct = sum(v.get("correct", 0) for v in cases)
        returned = sum(v.get("returned", 0) for v in cases)
        validate_counts((correct, returned - correct, total - returned), total)
        rows.append({
            "name": engine, "version": version, "device": "CPU · 单子进程",
            "metrics": synthetic_metrics(common, engine),
            "accuracy": {"pass": sum(s["targets"] == s["engines"][engine].get("correct") for s in books),
                         "total": len(books), "formula_pass": correct, "formula_total": total,
                         "wrong": returned - correct, "missing": total - returned,
                         "rejected": bool(invalid["engines"][engine].get("rejection"))},
            "code": {"edit": sum(v.get("edit", False) for v in cases),
                     "standalone": sum(s["standalone"] for s in books) if engine == "project" else None},
        })
    baseline = next(r for r in rows if r["name"] == "project")
    for row in rows:
        for key in ("reload", "first_load"):
            row["metrics"][key]["speedup"] = baseline["metrics"][key]["median"] / row["metrics"][key]["median"]
    details = []
    for s in samples:
        detail = {"name": s["name"], "checked": s["checked"], "targets": s["targets"],
                  "common": s in common, "engines": {}}
        for engine, v in s["engines"].items():
            detail["engines"][engine] = (
                {"correct": v["correct"], "ms": median(v["ms"][1:]), "mib": v["mib"]}
                if "ms" in v else {"status": v.get("failure") or v.get("rejection") or "未拒绝"})
        details.append(detail)
    return {
        "id": "synthetic24", "title": "24 份合成样本", "primary": "reload",
        "sample_class": "开源合成工作簿", "rows": rows, "details": details,
        "workload": f"4 个工具 · {len(common)} 份共同全对 · {sum(s['targets'] for s in common)} 格",
        "host": "Windows x64 · Intel Core Ultra 7 265KF · Python 3.11.9",
        "date": "2026-12-28", "version": "合成样本 · v1", "baseline": "project（excel_to_act 0.1.0）",
        "origin": "SheetGraph、Formualizer 和 Excel-twin 的 MIT 样本。参考为 Excel 16.0 或生成器独立结果。",
        "tolerance": "相对和绝对各 1e-9，文本、布尔和错误类型单独核对。",
        "method": REPO + "/tree/main/tools/research/samples24",
        "report": "samples24-report.md",
        "notes": "每个工具与文件使用独立进程。首次和随后 5 次均重新打开、计算并读回，排除进程启动与导入。"
                 "各轮耗时按共同全对文件求和。内存为各文件的进程树采样峰值分布。"
                 "共同集含同一模型的多种封装，不能据此推断大型模型性能。",
        "code_method": "10 份有改值案例的文件均核对原值、改值和恢复结果。本项目使用生成的 Python 函数，"
                       "其他工具调用模型接口。独立包另测移除原表后能否运行且全对，未测的路径不评分。",
    }


def synthetic_comparison(before, after, old_group, previous_release):
    require(before["versions"].keys() == after["versions"].keys(), "different comparison tools")
    pairs = []
    for old, new in zip(before["samples"], after["samples"], strict=True):
        require(all(old[key] == new[key] for key in ("sample_id", "targets", "checked", "reference")),
                "different comparison workload")
        if synthetic_common(old) and synthetic_common(new):
            pairs.append((old, new))
    require(pairs, "missing shared comparison workload")
    old_samples, new_samples = zip(*pairs)
    rows = []
    for row in old_group["rows"]:
        name = row["name"]
        old = {key: value["median"] for key, value in synthetic_metrics(old_samples, name).items()}
        new = {key: value["median"] for key, value in synthetic_metrics(new_samples, name).items()}
        rows.append({"name": name, "version": row["version"], "accuracy": row["accuracy"], "code": row["code"],
                     "before": old, "after": new,
                     "speedup": {key: old[key] / new[key] for key in ("first_load", "reload")}})
    return {"release": previous_release, "files": len(pairs),
            "cells": sum(s["targets"] for s in old_samples), "rows": rows}


def synthetic_dataset(root, release=SYNTHETIC_RELEASE):
    files = initial_dataset(root)
    approved = read_approved(root)
    catalog = json.loads(files["catalog-export.json"])
    extra = json.loads(approved[f"{SOURCE_24}/catalog-export.json"])
    sources = {SYNTHETIC_RELEASE: SOURCE_24, AFTER_108_RELEASE: SOURCE_AFTER_108, AFTER_118_RELEASE: SOURCE_AFTER_118}
    source = sources[release]
    raw = approved[f"{source}/measurements.json"]
    measurements = json.loads(raw)
    group = synthetic_group(measurements, extra)
    if release != SYNTHETIC_RELEASE:
        previous, version = {
            AFTER_108_RELEASE: (SYNTHETIC_RELEASE, "v2 · 8a9df06"),
            AFTER_118_RELEASE: (AFTER_108_RELEASE, "v3 · fa6eab6"),
        }[release]
        before = json.loads(approved[f"{sources[previous]}/measurements.json"])
        group["version"] = f"合成样本 · {version}"
        group["baseline"] = f"project（excel_to_act {measurements['versions']['project']}）"
        group["comparison"] = synthetic_comparison(before, measurements, synthetic_group(before, extra), previous)
    if release == AFTER_118_RELEASE:
        group["notes"] += ("本项目使用 Python 追踪求值。第 11 份按原生成器计分，Returns!J4 的错误类型"
                           "与桌面 Excel 不同。桌面 Excel 补测结果单列在复跑说明中。")
    catalog["sources"].extend(extra["sources"])
    data = json.loads(files["benchmarks.json"])
    data["release"] = release
    data["groups"].insert(0, group)
    for name, obj in (("benchmarks.json", data), ("catalog-export.json", catalog)):
        files[name] = (json.dumps(obj, ensure_ascii=False, allow_nan=False, separators=(",", ":")) + "\n").encode()
    files["samples24-report.md"] = approved[f"{source}/report.md"]
    files["samples24-measurements.json"] = raw
    return files


DATASETS = {RELEASE: initial_dataset, SYNTHETIC_RELEASE: synthetic_dataset,
            AFTER_108_RELEASE: lambda root: synthetic_dataset(root, AFTER_108_RELEASE),
            AFTER_118_RELEASE: lambda root: synthetic_dataset(root, AFTER_118_RELEASE)}
DEFAULT_RELEASE = AFTER_118_RELEASE


def project_trials(books, common):
    projects = [s["engines"]["project"] for s in books]
    exported = [p for p in projects if p["export"]]
    rust = [p["rust_trial"] for p in projects if "rust_ms" in p["rust_trial"]]

    def total(runs, field):
        require(all(len(r[field]) == 6 for r in runs), "incomplete runs")
        return round(median(sum(r[field][i] for r in runs) for i in range(1, 6)), 2)

    return {
        "graphs": sum(p["local_analysis"]["graphs"] for p in projects),
        "common_model_ms": total([s["engines"]["project"] for s in common], "model_ms"),
        "all_ms": total(projects, "ms"), "passed": len(exported),
        "reload_ms": total(exported, "ms"), "model_ms": total(exported, "model_ms"),
        "rust_count": len(rust), "rust_ms": total(rust, "rust_ms"), "python_ms": total(rust, "python_ms"),
        "build_s": round(sum(r["build_ms"] for r in rust) / 1000, 2),
    }


def attach_performance(books, versions, measurements):
    for book, sample in zip(books, measurements, strict=True):
        runs = sample["engines"]
        require(book["input_sha256"] == sample["input_sha256"] and runs.keys() == versions.keys(),
                "different performance workload")
        rust = runs["rust"]
        book["engines"]["rust"] = {"correct": rust.get("correct", 0), "failure": rust.get("reason")}
        for name, run in runs.items():
            book["engines"][name]["performance"] = run
            if "failure" in run:
                require("correct" not in run and run.get("reason"), "unexplained failure")
                continue
            require(0 <= run["correct"] <= book["checked"] and len(run["run_ns"]) == 6 and
                    min(run["run_ns"]) > 0 and run["peak_mib"] > 0 and run["convert_ms"] > 0, "invalid timing")
            run["median_ns"] = median(run["run_ns"][1:])


def memory_cost(run):
    return run["peak_mib"] + run.get("reserved_peak_bytes", 0) / MIB


def score_rows(books, versions, commits):
    for book in books:
        valid = [r["performance"] for r in book["engines"].values()
                 if r["performance"].get("correct") == book["targets"]]
        comparable = [r for r in valid if r.get("comparable", True)]
        paired_cpu = book.get("paired_cpu_performance", {})
        for run in valid:
            # An isolated hybrid run is scored against its same-environment CPU control.
            peers = comparable if run.get("comparable", True) else [run, paired_cpu]
            if all(peers):
                run["speed_points"] = 15 * min(r["median_ns"] for r in peers) / run["median_ns"]
                run["memory_points"] = 5 * min(map(memory_cost, peers)) / memory_cost(run)

    rows = []
    for name, version in versions.items():
        runs = [s["engines"][name] for s in books]
        valid = [r["performance"] for r, s in zip(runs, books) if r["performance"].get("correct") == s["targets"]]
        metrics = {
            "conversion": median(r["convert_ms"] for r in valid),
            "time": median(r["median_ns"] for r in valid) / 1000,
            "ram": max(r["peak_mib"] for r in valid),
        } if valid else {}
        passed = sum(r.get("correct") == s["targets"] for r, s in zip(runs, books))
        accuracy = fmean(r.get("correct", 0) / s["checked"] for r, s in zip(runs, books))
        points = {"pass": 30 * passed / len(books), "accuracy": 30 * accuracy,
                  "standalone": 20 * len(valid) / len(books),
                  "speed": sum(r.get("speed_points", 0) for r in valid) / len(books),
                  "memory": sum(r.get("memory_points", 0) for r in valid) / len(books)}
        rows.append({
            "name": name, "version": version, "commit": commits.get(name, "")[:7],
            "metrics": metrics, "score": sum(points.values()), "points": points,
            "accuracy": {"pass": passed, "total": len(books), "mean_accuracy": accuracy,
                         "formula_pass": sum(r.get("correct", 0) for r in runs),
                         "formula_total": sum(s["checked"] for s in books)},
            "code": {"edit": sum(r.get("edit", False) for r in runs) if any("edit" in r for r in runs) else None,
                     "standalone": len(valid)},
        })
    return rows


def file_result(result, targets):
    perf = result["performance"]
    item = {"correct": result["correct"]} if "correct" in result else {}
    status = result.get("failure") or result.get("rejection")
    if status:
        item["status"] = status
    if perf.get("correct") != targets:
        if "failure" in perf:
            item["export_error"] = perf["reason"]
            if perf["failure"].startswith("run"):
                item["export_stage"] = perf["failure"]
        else:
            item["export_correct"] = perf["correct"]
    return item


def prepare_books(raw, previous, performance):
    samples, versions = raw["samples"], raw["versions"]
    for sample, old in zip(samples, previous["samples"], strict=True):
        require(all(sample[key] == old[key] for key in ("sample_id", "name", "targets", "checked"))
                and sample["engines"].keys() == versions.keys(), "different leaderboard workload")
        for result in sample["engines"].values():
            require(0 <= result.get("correct", 0) <= sample["checked"], "invalid cell count")
            if "export_correct" in result:
                require(0 <= result["export_correct"] <= sample["checked"] and
                        result["export"] == (result["export_correct"] == sample["targets"]), "invalid replay")
    books = [s for s in samples if s["checked"]]
    timed = [name for name in versions if any("ms" in s["engines"][name] for s in books)]
    common = [s for s in books if all(s["engines"][name].get("correct") == s["targets"] for name in timed)]
    require(common and len(books) == 23, "missing comparable files")
    versions["rust"] = versions["project"]
    raw["commits"]["rust"] = raw["commits"]["project"]
    raw["performance_environment"] = performance["environment"]
    attach_performance(books, versions, performance["samples"])
    return books, common


def leaderboard(raw, previous, performance):
    books, common = prepare_books(raw, previous, performance)
    rows = score_rows(books, raw["versions"], raw["commits"])
    details = [{"name": s["name"], "targets": s["targets"], "checked": s["checked"], "common": s in common,
                "engines": {k: file_result(v, s["targets"]) for k, v in s["engines"].items()}} for s in books]
    trials = project_trials(books, common)
    both = [s["engines"] for s in books
            if all("speed_points" in s["engines"][key]["performance"] for key in ("project", "rust"))]
    if both:
        trials["matched"] = {"files": len(both), **{
            key: median(pair[key]["performance"]["median_ns"] for pair in both) / 1000
            for key in ("project", "rust")}}
    trials["previous_ms"] = round(synthetic_metrics(common, "project")["reload"]["median"], 2)
    raw["ranking"] = sorted(rows, key=lambda row: -row["score"])
    return {"id": "synthetic24", "expanded": True, "date": raw["date"], "rows": rows, "details": details,
            "trials": trials, "host": performance["environment"]}, books


def life_results(batch, names):
    require((batch["policies"], batch["scenarios"], batch["fields"], batch["tolerance"]) == (10000, 3, 25, 1e-6),
            "different lifelib workload")
    require(batch["excel"]["checked"] == 750000 and 0 <= batch["excel"]["maximum"] <= 1e-6,
            "Excel reference reconciliation failed")
    runs = batch["engines"]
    require(runs.keys() == set(names) | {"lifelib", "excel"}, "incomplete lifelib comparison")
    for name, run in runs.items():
        if "seconds" not in run:
            require(run.get("failure") and "peak_mib" not in run, "unexplained lifelib failure")
            if "partial_peak_mib" in run:
                require(run["failure"] == "run_timeout" and 0 < run["partial_peak_mib"] < math.inf,
                        "invalid partial RSS measurement")
            continue
        native = name in ("excel", "lifelib")
        times, peaks = run.get("samples_s", []), run.get("peaks_mib", [])
        require(run.get("standalone") is (not native) and not run.get("direct") and not run.get("failure")
                and run.get("workers") == (1 if native else 12)
                and len(times) == len(peaks) == 6
                and all(isinstance(x, (int, float)) and math.isfinite(x) and x > 0 for x in times + peaks)
                and run["seconds"] == median(times[1:]) and run.get("peak_mib") == max(peaks),
                "invalid full-batch measurements")
        require(run["checked"] == 750000 and 0 <= run["maximum"] <= 1e-6, "invalid full-batch results")
        if name in ("rust", "project"):
            require(all(math.isfinite(x) and x > 0 for x in
                        [run.get("convert_s", 0), run.get("convert_peak_mib", 0)]),
                    "invalid conversion measurements")
    return {name: {key: run[key] for key in ("seconds", "failure", "workers", "direct", "peak_mib", "partial_peak_mib") if key in run}
            for name, run in runs.items()}


def validate_loops(data, books):
    def six(values):
        return len(values) == 6 and all(type(v) in (int, float) and 0 < v < math.inf for v in values)

    require(data["schema_version"] == "issue121.v1" and data["baseline"] != data["candidate"]
            and len(data["retests"]["samples"]) == len(data["retests"]["selector"]) == 2,
            "invalid loop comparison")
    before, after = data["synthetic"]["before"], data["synthetic"]["after"]
    require(len(before) == len(after) == 2 and after[1]["source_bytes"] < before[1]["source_bytes"],
            "invalid model size comparison")
    for old, new, count in zip(before, after, (106, 1060), strict=True):
        require(old["input_sha256"] == new["input_sha256"] and (old["bodies"], old["loops"]) == (count, 0)
                and (new["bodies"], new["loops"]) == (1, 1) and not new["fallbacks"], "invalid loop structure")
        for row in (old, new):
            require(row["correct"] == row["rows"] == row["members"] == count
                    and six(row["samples_ms"]) and six(row["peaks_mib"])
                    and row["source_bytes"] == sum(row["source_files"].values()) > 0
                    and row["package_bytes"] >= row["source_bytes"] + row["static_bytes"]
                    and min(row["executable_bytes"], row["convert"]["ms"], row["compile"]["ms"]) > 0,
                    "invalid synthetic replay")
    shared = data["shared_formula"]
    require(shared["targets"] == shared["mapped_formula_members"] == shared["python_correct"] == 14501
            and not shared["rust_workbook_completed"], "inconsistent shared-formula coverage")
    for pair in [data["samples"], *data["retests"]["samples"]]:
        require(len(pair["before"]) == len(pair["after"]) == len(books) == 23, "incomplete loop replay")
        for book, old, new in zip(books, pair["before"], pair["after"], strict=True):
            require(all(book[k] == old[k] == new[k] for k in ("name", "input_sha256", "targets", "checked")),
                    "different loop workload")
            if book["name"] == "shared_formula_loading.xlsx":
                require(book["input_sha256"] == shared["input_sha256"]
                        and new["project"].get("correct") == shared["python_correct"]
                        and not new["rust"].get("correct"), "wrong shared-formula sample")
            for key in ("rust", "project"):
                for run in (old[key], new[key]):
                    if "correct" in run:
                        require(0 <= run["correct"] <= book["checked"] and six(run["samples_ns"])
                                and run["warm_ns"] == median(run["samples_ns"][1:]), "invalid loop replay")
                    else:
                        require(any(run.get(stage, {}).get("failure") for stage in ("convert", "compile", "run")),
                                "unexplained loop failure")
                historical = book["engines"][key]["performance"].get("correct", 0)
                require(new[key].get("correct", 0) >= old[key].get("correct", 0) >= historical, "lost formula coverage")
    exact = data["formal_python"]
    measured = exact["compared_to_baseline"]
    sizes = measured["artifacts"]
    runs = measured["result"]
    require((exact["rows"], exact["requests"], exact["matched_targets_per_request"]) == (1060, 2, 2)
            and sizes["baseline"]["metadata_bytes"] == sizes["candidate"]["metadata_bytes"] > 0
            and len(runs["baseline"]) == len(runs["candidate"]) == 3, "invalid formal Python comparison")
    for request in ("saved", "increased"):
        ratios = []
        for old, new in zip(runs["baseline"], runs["candidate"], strict=True):
            for run in (old[request], new[request]):
                calls = run["samples_ns"]
                require(len(calls) == 75 and all(type(n) is int and n > 0 for n in calls)
                        and run["warm_ms"] == median(calls[11:]) / 1e6, "invalid formal Python timing")
            ratios.append(new[request]["warm_ms"] / old[request]["warm_ms"])
        require(median(ratios) == measured["paired_ratios"][request], "incorrect formal Python ratio")
    require(data["selector_static_regeneration"], "missing static data regeneration test")
    for pair in [data["selector"], *data["retests"]["selector"]]:
        for key in ("rust", "project"):
            require(pair["before"][key]["generated_sha256"] == pair["after"][key]["generated_sha256"],
                    "different selector programs")
            for run in (pair["before"][key], pair["after"][key]):
                require((run["workers"], run["rows"], run["columns"], run["checked"]) == (12, 30000, 27, 750000)
                        and six(run["samples_ms"]) and six(run["peaks_mib"]) and run["peak_mib"] == max(run["peaks_mib"])
                        and 0 <= run["maximum"] <= 1e-6 and run["switch_verified"] and run["invalid_values_refused"],
                        "invalid selector replay")


def archive_files(root):
    """Reproduce the historical site locally, outside the Pages artifact."""
    require(DEFAULT_RELEASE in DATASETS, "default release unavailable")
    releases = sorted(DATASETS, reverse=True)
    files = {name: (root / "web/benchmarks" / name).read_bytes().replace(b"\r\n", b"\n") for name in ASSETS}
    approved = read_approved(root)
    raw = json.loads(approved[EXPANDED])
    backend_comparison.validate(json.loads(approved[BACKENDS]), raw["samples"])
    files["backend-comparison.json"] = approved[BACKENDS]
    group, raw["samples"] = leaderboard(raw, json.loads(approved[f"{SOURCE_AFTER_118}/measurements.json"]),
                                        json.loads(approved[PERFORMANCE]))
    loops = json.loads(approved[LOOPS])
    validate_loops(loops, raw["samples"])
    sizes = " → ".join(f'{loops["synthetic"][side][1]["source_bytes"]:,}' for side in ("before", "after"))
    files["index.html"] = files["index.html"].replace(b"@LOOP_SIZES@", sizes.encode())
    files["rust-loops.json"] = approved[LOOPS]
    raw["life10k"] = json.loads(approved[LIFE])
    group["life"] = life_results(raw["life10k"], raw["versions"])
    group["life_date"] = raw["life10k"]["date"]
    files["measurements.json"] = json.dumps(raw, ensure_ascii=False, allow_nan=False, indent=2).encode()
    for row in group["rows"]:
        del row["points"]  # The downloadable measurements retain the full score breakdown.
    files["leaderboard.json"] = json.dumps({"groups": [group]}, ensure_ascii=False, allow_nan=False,
                                           separators=(",", ":")).encode()
    files["index.html"] = files["index.html"].replace(b"@ARCHIVES@", ",".join(releases).encode()).replace(
        b"@DEFAULT_RELEASE@", DEFAULT_RELEASE.encode()
    )
    for release in releases:
        files.update({f"datasets/{release}/{name}": body for name, body in DATASETS[release](root).items()})
    return files


def validate_cpu(data, hybrid, books):
    require(data["method"] == {"calls": 6, "timing": "same_process_call_ns"}
            and re.fullmatch(r"\d{4}-\d{2}-\d{2}", data["date"])
            and all(re.fullmatch(r"[0-9a-f]{40}", data[key]) for key in ("commit", "source_tree"))
            and re.fullmatch(r"[0-9a-f]{64}", data["wheel_sha256"]), "invalid CPU provenance or timing")
    env = data["environment"]
    require(env["logical_cpu_affinity"] == [6] and "-WSL2-" in env["system"]
            and all(env[k] for k in ("cpu", "python", "rust", "ruby")), "invalid CPU replay environment")
    measured = data["workbooks"]
    require((len(measured), sum(r["targets"] for r in measured), sum(r["checked"] for r in measured))
            == (23, 16478, 16475), "different CPU replay scope")
    for row, gpu, book in zip(measured, hybrid["workbooks"], books, strict=True):
        require(all(row[k] == gpu[k] for k in ("id", "input_sha256", "targets", "checked",
                                               "target_file_sha256", "reference_file_sha256"))
                and all(row[k] == book[k] for k in ("input_sha256", "targets", "checked")),
                "different CPU replay workbook or references")
        for name in CPU_NAMES:
            run = row[name]
            correct = run["correct"]
            require(type(correct) is int and 0 <= correct <= row["checked"], "invalid CPU reconciliation")
            if "failure" in run:
                require(correct == 0 and run.keys() == {"correct", "failure"}
                        and run["failure"] in ("convert", "compile", "run"), "invalid CPU failure")
                continue
            ns = run["samples_ns"]
            require(len(ns) == 6 and all(type(n) is int and n > 0 for n in ns)
                    and all(type(n) in (int, float) and 0 < n < math.inf
                            for n in (run["convert_ms"], run["peak_mib"]))
                    and (type(run["compile_ms"]) in (int, float) and 0 < run["compile_ms"] < math.inf
                         if name == "rust" else "compile_ms" not in run),
                    "incomplete CPU timings")


def hybrid_performance(run, conversion, *, comparable=True):
    if run["status"] != "pass":
        return {}
    rounds = run["rounds"]
    return {"correct": run["correct"], "median_ns": median(r["ns"] for r in rounds[1:]),
            "convert_ms": conversion, "peak_mib": run["runtime_peak_mib"],
            "reserved_peak_bytes": max(r["reserved_peak_bytes"] for r in rounds), "comparable": comparable}


def deployment(name, run):
    export = run.get("convert_s", 0)
    compile_s = run.get("compile_s", 0) if name == "rust" else 0
    require(0 < export < math.inf and (name != "rust" or 0 < compile_s < math.inf),
            "missing export or compilation time")
    return export + compile_s


def windows_batches(data):
    engines, sample = data["engines"], data["excel_sample"]
    require((data["policies"], data["scenarios"], data["fields"]) == (100000, 100, 25)
            and engines.keys() == {"rust", "project", "hybrid", "lifelib", "formualizer"}
            and data["environment"]["system"] == "Windows", "different scale workload")
    require(sample["rows"] == 1008 and sample["checked"] == 25200 and 0 <= sample["maximum"] <= 1e-6,
            "invalid Excel sample")
    checked = data["policies"] * data["scenarios"] * data["fields"]

    def row(name, run, *, large=True):
        times, peaks = run["samples_s"], run["peaks_mib"]
        rounds = 2 if name == "formualizer" else 6
        require(run["workers"] == (1 if name == "hybrid" else 12)
                and len(times) == len(peaks) == rounds and all(0 < x < math.inf for x in times + peaks),
                "invalid Windows batch measurements")
        if large:
            require(run["identical_outputs"] == rounds, "scale outputs changed")
        reference = large and name == "lifelib"
        if not reference:
            expected = checked if large else 750000
            require(run.get("checked") == expected and 0 <= run.get("maximum", math.inf) <= 1e-6,
                    "incomplete batch reconciliation")
        return {"first_s": times[0], "seconds": fmean(times) if rounds == 2 else median(times[1:]),
                "rounds": rounds, "peak_mib": max(peaks),
                "maximum": None if reference else run["maximum"], "workers": run["workers"],
                "deploy_s": None if name == "lifelib" else deployment(name, run),
                "vram_mib": run.get("vram_mib", 0), "date": data["date"], "environment": "Windows"}

    small = row("lifelib", data["lifelib_10k"], large=False)
    gpu = engines["hybrid"]
    require(gpu["kernel_counts"] == [2500] * 6 and 0 < gpu["vram_mib"] < math.inf,
            "incomplete scale CUDA execution")
    life = {name: row(name, run) for name, run in engines.items()}
    life["hybrid"]["gpu"] = data["environment"]["device"]
    return small, {"policies": data["policies"], "scenarios": data["scenarios"], "checked": checked,
                   "excel_checked": sample["checked"], "life": life}


def current_results(approved):
    cpu, hybrid, selector, raw, batch = (json.loads(approved[path])
                                        for path in (CPU, HYBRID, SELECTOR, EXPANDED, LIFE))
    books, _ = prepare_books(raw, json.loads(approved[f"{SOURCE_AFTER_118}/measurements.json"]),
                             json.loads(approved[PERFORMANCE]))
    hybrid_replay.validate(hybrid)
    validate_cpu(cpu, hybrid, books)
    selector_replay.validate(selector)
    env = hybrid["environment"]
    comparable = ((cpu["source_tree"], hashlib.sha256(approved[HYBRID]).hexdigest()) == HYBRID_SAME_HOST
                  and all(env[k] == cpu["environment"][k] for k in ("system", "logical_cpu_affinity", "python")))
    validated = life_results(batch, raw["versions"])
    unavailable = {name: run["failure"] for name, run in validated.items() if "failure" in run}
    # The project's Ruby backend has no changing-input policy selector yet.
    unavailable["ruby"] = "no_selector"
    life = {}
    for name, run in validated.items():
        if "seconds" not in run or name == "lifelib":
            continue
        old = batch["engines"][name]
        life[name] = {**run, "date": batch["date"], "first_s": old["samples_s"][0],
                      "maximum": old["maximum"], "vram_mib": 0,
                      "deploy_s": None, "environment": "Windows" if name == "excel" else "WSL"}
    for name, run in selector["engines"].items():
        life[name] = {key: run[key] for key in ("first_s", "seconds", "maximum", "peak_mib", "workers")}
        life[name].update(vram_mib=run["reserved_peak_bytes"] / MIB, date=selector["date"], environment="WSL",
                          deploy_s=deployment(name, run))

    life["hybrid"]["gpu"] = selector["environment"]["device"]
    life["lifelib"], scale = windows_batches(json.loads(approved[BATCHES]))

    # Replace the previous project runs before setting per-workbook performance baselines.
    versions, commits = raw["versions"], raw["commits"]
    versions.update(project=cpu["environment"]["python"], rust=cpu["environment"]["rust"],
                    ruby=cpu["environment"]["ruby"].split()[1], hybrid=env["cuda_bindings"])
    commits.update({name: cpu["commit"] for name in CPU_NAMES}, hybrid=HYBRID_COMMIT)
    for book, host, gpu in zip(books, cpu["workbooks"], hybrid["workbooks"], strict=True):
        for name in CPU_NAMES:
            run = host[name]
            perf = {}
            if run["correct"] == book["targets"]:
                perf = {"correct": run["correct"], "median_ns": median(run["samples_ns"][1:]),
                        "convert_ms": run["convert_ms"] + run.get("compile_ms", 0), "peak_mib": run["peak_mib"]}
            book["engines"][name] = {"correct": run["correct"], "performance": perf}
        auto = gpu["auto"]
        book["engines"]["hybrid"] = {"correct": auto["correct"],
                                    "performance": hybrid_performance(auto, gpu["conversion_ms"], comparable=comparable)}
        if not comparable:
            book["paired_cpu_performance"] = hybrid_performance(gpu["cpu"], gpu["conversion_ms"])
            if auto["placement"] == "cuda":
                require(book["paired_cpu_performance"], "missing same-environment CPU control")

    rows = score_rows(books, versions, commits)
    modes = hybrid["coverage"]["auto"]["placement"]
    device = {mode: modes.get(mode, 0) for mode in ("cuda", "cpu_only", "mixed", "failed")}
    device_pairs = [gpu for gpu in hybrid["workbooks"] if gpu["auto"]["placement"] == "cuda"
                    and gpu["cpu"]["status"] == "pass"]
    for row in rows:
        name = row["name"]
        row["date"] = HYBRID_DATE if name == "hybrid" else cpu["date"] if name in CPU_NAMES else raw["date"]
        valid = [perf for b in books if (perf := b["engines"][name]["performance"]).get("correct") == b["targets"]]
        if valid:
            row["metrics"]["vram"] = max(p.get("reserved_peak_bytes", 0) for p in valid) / MIB
        if name == "hybrid":
            row.update(device=device, comparable=comparable, gpu=env["device"])
            if device_pairs:
                row["paired_cpu"] = {"workbooks": len(device_pairs),
                                     "repeat_us": 1000 * median(gpu["cpu"]["repeat_ms"] for gpu in device_pairs),
                                     "rss_mib": max(gpu["cpu"]["runtime_peak_mib"] for gpu in device_pairs),
                                     "direct_targets": sum(min(r["direct_targets"] for r in gpu["auto"]["rounds"])
                                                           for gpu in device_pairs)}
    return {"date": max(selector["date"], life["lifelib"]["date"]), "reference_date": raw["date"], "scale": scale,
            "rows": sorted(rows, key=lambda row: (not row.get("comparable", True), -row["score"])), "life": life,
            "policies": batch["policies"], "scenarios": batch["scenarios"], "checked": batch["excel"]["checked"],
            "unavailable": unavailable, "timeout_s": batch["method"]["timeout_s"]}


def site_files(root):
    results = current_results(read_approved(root))
    public = root / "web/benchmarks"
    files = {name: (public / source).read_bytes().replace(b"\r\n", b"\n")
             for name, source in (("index.html", "ranking.html"), ("board.js", "ranking.js"),
                                  ("style.css", "ranking.css"), ("favicon.svg", "favicon.svg"))}
    files["leaderboard.json"] = json.dumps(results, allow_nan=False, separators=(",", ":")).encode()
    version = hashlib.sha256(b"".join(files.values())).hexdigest()[:12].encode()
    files["index.html"] = files["index.html"].replace(b"@VERSION@", version)
    return files


def publish(root, output):
    files = site_files(root)
    existing = output.exists()
    require(not existing or (output.is_dir() and (output / "index.html").is_file()
                             and TITLE_TAG in (output / "index.html").read_bytes()), "output already in use")
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as temp:
        draft, previous = Path(temp) / "draft", Path(temp) / "previous"
        for name, body in files.items():
            destination = draft / name
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_bytes(body)
        if existing:
            output.rename(previous)
        try:
            draft.rename(output)
        except OSError:
            if existing:
                previous.rename(output)
            raise


def main(argv=None, *, root=ROOT):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    args = parser.parse_args(argv)
    try:
        publish(root, args.output.resolve())
    except PublishError as error:
        print(f"Build rejected: {error}.", file=sys.stderr)
        return 1
    except (OSError, ValueError, KeyError, TypeError, ZeroDivisionError, OverflowError):
        print("Build rejected: input or output unavailable.", file=sys.stderr)
        return 1
    print("Benchmark site built.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
