"""Publish allowlisted aggregate measurements from a complete cluster benchmark."""

import argparse
import json
import math
from pathlib import Path
import re
from statistics import median, pstdev

from tools.research.issue92.catalog import sha256

from .assets import CASES, CHANGED, COLD, FIELDS, MODES, REPOSITORY, REVISION, SIZE, WARM, cleared, external
from .reconcile import TOLERANCE


OUTPUTS = SIZE * len(CASES) * len(FIELDS)
BASELINES = ("python-1", "python-2", "upstream")
LABELS = {"upstream": "上游 modelx", "python-1": "Python 单核", "python-2": "Python 双核",
          "pyo3-1": "PyO3 单核", "pyo3-2": "PyO3 双核", "cuda": "CUDA + CPU"}
TIMING_PHASES = ("assembly_s", "compute_s", "result_s", "upstream_overhead_s", "boundary_total_s",
                 "compute_worker_sum_s", "encode_s", "decode_s", "schedule_s", "return_copy_s",
                 "host_staging_s", "h2d_s", "d2h_s", "d2h_submit_s", "sync_s", "cuda_wall_s")
DEVICE_PHASES = ("allocated_bytes", "reserved_bytes", "h2d_bytes", "d2h_bytes")
SOURCE_FILES = {"assets.py", "benchmark.py", "project.py", "reconcile.py", "upstream.py",
                "Cargo.toml", "Cargo.lock", "projection.rs", "../issue92/catalog.py"}


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


def stats(values):
    if not values or any(type(value) not in (int, float) or not math.isfinite(value) or value < 0 for value in values):
        raise ValueError("Invalid aggregate measurement")
    return {"samples": len(values), "median": median(values), "min": min(values),
            "max": max(values), "population_stddev": pstdev(values)}


def checked_comparison(check, cases):
    if (check["passed"] is not True or check["checked_values"] != OUTPUTS
            or check["nonfinite"] != 0 or check["outside_tolerance"] != 0
            or check["first_difference"] is not None or check["axes"]["shape"] != 0
            or any(group[k] for group in (check["axes"][name] for name in ("scenario", "policy", "field"))
                   for k in ("order", "missing", "extra", "duplicate"))):
        raise ValueError("Incomplete or failed reconciliation")
    if [row["scenario"] for row in check["scenarios"]] != [row[0] for row in cases]:
        raise ValueError("Unexpected scenario order in reconciliation")
    for row in check["scenarios"]:
        if (row["checked_values"] != OUTPUTS // len(CASES) or row["nonfinite"] != 0
                or row["outside_tolerance"] != 0 or not 0 <= row["largest_abs"] <= TOLERANCE):
            raise ValueError("Incomplete or failed scenario comparison")
    if check["largest_abs"] != max(row["largest_abs"] for row in check["scenarios"]):
        raise ValueError("Saved comparison magnitudes disagree")


def execution(mode, result, process):
    phases = result["phases"]
    required = {process["pid"], process["evaluator_pid"], *phases.get("worker_pids", ())}
    if not required.issubset(pid for pid, _ in result["memory"]["rss_pid_bytes"]):
        raise ValueError("RSS peak lacks one of the observed process members")
    if mode == "python-2":
        if len(set(phases["worker_pids"])) != 2 or process["evaluator_pid"] in phases["worker_pids"]:
            raise ValueError("Incomplete Python worker evidence")
    elif mode.startswith("pyo3"):
        if phases["pid"] != process["evaluator_pid"] or len(set(phases["thread_ids"])) != int(mode[-1]):
            raise ValueError("Incomplete in-process release PyO3 evidence")
    elif mode == "cuda":
        if (any(phases[key] <= 0 for key in ("compute_s", "h2d_s", "d2h_s", "sync_s", "h2d_bytes"))
                or phases["d2h_bytes"] != (OUTPUTS + SIZE * len(CASES)) * 8
                or not 0 < phases["allocated_bytes"] <= phases["reserved_bytes"]):
            raise ValueError("Incomplete CUDA device activity or memory evidence")


def read_mode(run, mode, after_ns):
    measured, setup = [], []
    cache = None
    device = None
    for phase, i in (*(("cold", i) for i in range(COLD)), ("retained", 0)):
        directory = run / f"{mode}-{phase}-{i}"
        raw = read(directory / "validation.json")
        process = read(directory / "process.json")
        ordered = ["cold"] if phase == "cold" else ["first", *(["warm"] * WARM), "changed", "restored"]
        if (process["status"] != "ok" or process["returncode"] != 0
                or not after_ns <= process["launched_ns"] < process["ended_ns"]
                or [row["label"] for row in raw["results"]] != ordered
                or raw["process"]["calls"] != len(ordered)
                or raw["process"]["pid"] != process["evaluator_pid"]
                or len({creation for _, tree in process["tree_discoveries"] for pid, creation in tree
                        if pid == process["evaluator_pid"]}) != 1):
            raise ValueError("Failed or incomplete process receipt")
        setup.append(raw["process"]["setup_s"])
        if mode == "upstream" and phase == "retained":
            times = raw["process"]["cache_hit_api_s"]
            if len(times) != len(CASES) or any(value <= 0 for value in times):
                raise ValueError("Incomplete upstream cache evidence")
            cache = sum(times)
        if mode == "cuda":
            name = raw["process"]["device"]
            if not isinstance(name, str) or not re.fullmatch(r"NVIDIA [A-Za-z0-9 .()+-]+", name) or device not in (None, name):
                raise ValueError("CUDA device identity changed or is invalid")
            device = name
        for sample, result in enumerate(raw["results"]):
            left, right = result["start_ns"], result["end_ns"]
            peak_start, peak_end = result["memory"]["at_peak_ns"]
            if (not max(after_ns, process["launched_ns"]) <= left <= peak_start <= peak_end <= right <= process["ended_ns"]
                    or result["memory"]["bytes"] <= 0 or result["memory"]["samples"] <= 0
                    or result["wall_s"] <= 0
                    or not math.isclose(result["wall_s"], (right - left) / 1e9, rel_tol=1e-12)
                    or (phase == "cold" and left != process["launched_ns"])
                    or (phase == "retained" and result["wall_s"] != result["caller_s"])):
                raise ValueError("Measurement windows overlap or do not match their boundary")
            if sha256(directory / f"sample-{sample}.npz") != result["result_sha256"]:
                raise ValueError("A complete private output archive is missing or changed")
            execution(mode, result, process)
            comparisons = result["comparison"]
            changed = result["label"] == "changed"
            if set(comparisons) != ({"upstream"} if changed else {"snapshot", "upstream"}):
                raise ValueError("A required reference comparison is missing")
            for check in comparisons.values():
                checked_comparison(check, CHANGED if changed else CASES)
            after_ns = right
            measured.append(result)
        after_ns = process["ended_ns"]
    return measured, after_ns, {"setup_s": stats(setup), "cache_hit_s": cache, "device": device}


def timings(results, label):
    rows = [row for row in results if row["label"] == label]
    wall = stats([row["wall_s"] for row in rows])
    phases = {key: stats([row["phases"][key] for row in rows])
              for key in (*TIMING_PHASES, *DEVICE_PHASES) if key in rows[0]["phases"]}
    return {"wall_s": wall, "caller_s": stats([row["caller_s"] for row in rows]),
            "rss_bytes": stats([row["memory"]["bytes"] for row in rows]),
            "rss_samples": stats([row["memory"]["samples"] for row in rows]),
            "evidence_write_s": stats([row["evidence_s"] for row in rows]),
            "outputs_per_s": OUTPUTS / wall["median"],
            "policy_scenarios_per_s": SIZE * len(CASES) / wall["median"], "phases": phases}


def validation(results):
    stats_by_reference = {}
    for reference in ("snapshot", "upstream"):
        checks = [row["comparison"][reference] for row in results if reference in row["comparison"]]
        worst = max(checks, key=lambda row: row["largest_abs"])
        stats_by_reference[reference] = {
            "comparisons": len(checks), "values": len(checks) * OUTPUTS, "outside_tolerance": 0,
            "nonfinite": 0, "structural_mismatches": 0, "first_difference": None,
            "largest_abs": worst["largest_abs"],
            "worst_scenarios": sorted({scenario["scenario"] for row in checks for scenario in row["scenarios"]
                                       if scenario["largest_abs"] == worst["largest_abs"]}),
        }
    return stats_by_reference


def public_text(value, pattern):
    if not isinstance(value, str) or not re.fullmatch(pattern, value):
        raise ValueError("Unexpected public environment metadata")
    return value


def summary(run, catalog, upstream):
    inputs = read(run / "inputs.json")
    statuses = read(run / "complete.json")
    if (statuses != {"revision": REVISION, "modes": list(MODES), "cold": COLD, "warm": WARM}
            or (run / "failure.json").exists() or inputs["revision"] != REVISION
            or cleared(catalog, upstream, "aggregates") != inputs["assets"]):
        raise ValueError("A complete matching run and current aggregate clearances are required")
    source = Path(__file__).resolve().parent
    if (set(inputs["sources"]) != SOURCE_FILES
            or any(sha256(source / name) != digest for name, digest in inputs["sources"].items())):
        raise ValueError("The measured source has changed")
    gate = read(run / "independent-upstream.json")
    checked_comparison(gate["snapshot"], CASES)
    checked_comparison(gate["restored"], CASES)
    # The zero baseline and positive per-stress counts distinguish a recompute from a cache hit.
    changes = gate["changed_distinct"]
    if len(changes) != len(CHANGED) or not changes[0] == 0 < min(changes[1:]):
        raise ValueError("Missing independent stress evidence")
    environment = read(run / "environment.json")
    after = read(run / "independent-upstream" / "process.json")["ended_ns"]
    rows = {}
    device = None
    for mode in MODES:
        results, after, process = read_mode(run, mode, after)
        rows[mode] = {label: timings(results, label) for label in ("cold", "first", "warm", "changed", "restored")}
        rows[mode].update({"setup_s": process["setup_s"], "cache_hit_s": process["cache_hit_s"],
                           "reconciliation": validation(results)})
        if mode == "cuda":
            device = process["device"]
    for row in rows.values():
        for period in ("cold", "first", "warm"):
            row[period]["speedup"] = {baseline: rows[baseline][period]["wall_s"]["median"]
                                      / row[period]["wall_s"]["median"] for baseline in BASELINES}
    gpu = [line.split(", ") for line in environment["gpu"]]
    driver, memory_mib = next((driver, memory) for name, driver, memory in gpu if name == device)
    version_pattern = r"[0-9]+\.[0-9]+(?:\.[0-9]+)?(?:\+cu[0-9]+)?"
    python_deps = {key: public_text(environment["dependencies"][key], version_pattern)
                   for key in ("numpy", "pandas", "modelx", "openpyxl", "psutil", "torch")}
    return {
        "schema_version": 1, "source": {"repository": REPOSITORY, "revision": REVISION,
                                       "cleared_assets": len(inputs["assets"])},
        "workload": {"policies": SIZE, "scenarios": [case[0] for case in CASES],
                     "outputs_per_scenario_policy": len(FIELDS), "outputs_per_batch": OUTPUTS,
                     "absolute_tolerance": TOLERANCE},
        "host": {"os": public_text(environment["os"], r"Windows|Linux"),
                 "cpu": public_text(environment["cpu"], r"[A-Za-z0-9 ,()_-]+"),
                 "logical_cpus": int(environment["logical_cpus"]), "affinity": list(map(int, environment["cores"])),
                 "gpu": device, "driver": public_text(driver, version_pattern), "gpu_memory_mib": int(memory_mib)},
        "versions": {"python": public_text(environment["python"], version_pattern), **python_deps,
                     "rustc": public_text(environment["rust"]["rustc"].split()[1], version_pattern),
                     "cargo": public_text(environment["rust"]["cargo"].split()[1], version_pattern), "pyo3": "0.24.2"},
        "preparation": {"snapshot_read_s": stats([environment["snapshot_read_s"]])["median"],
                        "rust_build_s": stats([environment["rust"]["seconds"]])["median"]},
        "guards": {name: int(environment["guards"][name]) for name in (
            "existing_duration", "maturity_in_horizon", "at_least_one_year_end", "maturity_at_year_boundary",
            "chunk_seams")},
        "independent": {"static_largest_abs": gate["snapshot"]["largest_abs"],
                        "restored_largest_abs": gate["restored"]["largest_abs"],
                        "different_values_by_changed_scenario": changes},
        "paths": rows,
    }


def markdown(data):
    def spread(info, scale=1000):
        return f"{info['median'] * scale:,.3f} [{info['min'] * scale:,.3f}, {info['max'] * scale:,.3f}]"

    host, versions = data["host"], data["versions"]
    output = [
        "# lifelib cluster 一万份保单实测", "",
        f"固定 lifelib `{REVISION}`。每批含 10,000 份已有持续月龄的合成保单和三个情景。每份每情景返回第 0–19 年净现金流和五项现值，共 750,000 个数值。绝对容差 `1e-6`。", "",
        f"实测主机运行 {host['os']}，有 {host['logical_cpus']} 个逻辑 CPU。双核路径使用逻辑 CPU {host['affinity'][0]} 和 {host['affinity'][1]}，单核及 CUDA 主机端使用前者。GPU 为 {host['gpu']}，驱动 {host['driver']}，设备容量 {host['gpu_memory_mib']:,} MiB。", "",
        "依赖版本为 " + "、".join(f"{package} {version}" for package, version in versions.items()) + "。", "",
        "## 同一调用边界的耗时和吞吐量", "",
        "耗时以毫秒报告中位数和范围。三次冷启动从创建 Python 新进程到该批完整结果可用。保留进程的首批和五次暖态重算，从折算输入或选择情景开始，到完整有序输出可用。冷启动保留操作系统文件缓存。重算不复用投影结果。", "",
        "| 路径 | 冷启动 ms | 首批 ms | 暖态重算 ms | 冷启动输出/秒 | 暖态输出/秒 |",
        "| --- | ---: | ---: | ---: | ---: | ---: |",
    ]
    for name, row in data["paths"].items():
        output.append(f"| {LABELS[name]} | {spread(row['cold']['wall_s'])} | {spread(row['first']['wall_s'])} | "
                      f"{spread(row['warm']['wall_s'])} | {row['cold']['outputs_per_s']:,.0f} | {row['warm']['outputs_per_s']:,.0f} |")
    output += ["", "倍率为同阶段基准耗时中位数除以本路径耗时中位数。大于 1 表示本路径更快。", "",
               "| 路径 | 冷启动相对 Python 单核 / 双核 / 上游 | 首批相对 Python 单核 / 双核 / 上游 | 暖态相对 Python 单核 / 双核 / 上游 |",
               "| --- | ---: | ---: | ---: |"]
    for name, row in data["paths"].items():
        cols = [" / ".join(f"{row[stage]['speedup'][base]:.2f}×" for base in BASELINES)
                for stage in ("cold", "first", "warm")]
        output.append(f"| {LABELS[name]} | {' | '.join(cols)} |")
    output += ["", "## 内存和计算阶段", "",
               "主机内存是同一采样时段父进程与活动工作进程的 RSS / Windows 工作集之和。共享页可能重复计入，短于采样间隔的峰值可能遗漏。CUDA 显存由 PyTorch 在同步后读取该批分配峰值和保留峰值，驱动、上下文及分配器之外的显存开销由设备自行管理。", "",
               "| 路径 | 冷主机 MiB | 首批主机 MiB | 暖主机 MiB | 暖重算计算 ms |",
               "| --- | ---: | ---: | ---: | ---: |"]
    for name, row in data["paths"].items():
        values = [spread(row[stage]["rss_bytes"], 1 / 2**20) for stage in ("cold", "first", "warm")]
        output.append(f"| {LABELS[name]} | {' | '.join(values)} | {spread(row['warm']['phases']['compute_s'])} |")
    cuda = data["paths"]["cuda"]
    gpu_stages = cuda["warm"]["phases"]
    native = data["paths"]["pyo3-2"]["warm"]["phases"]
    python = data["paths"]["python-2"]["warm"]["phases"]
    output += ["", "| CUDA 批次 | 分配峰值 MiB | 保留峰值 MiB | H2D ms | D2H ms | 调用方同步等待 ms |",
               "| --- | ---: | ---: | ---: | ---: | ---: |"]
    for stage, label in (("cold", "冷启动"), ("first", "首批"), ("warm", "暖态")):
        p = cuda[stage]["phases"]
        output.append(f"| {label} | {spread(p['allocated_bytes'], 1 / 2**20)} | "
                      f"{spread(p['reserved_bytes'], 1 / 2**20)} | {spread(p['h2d_s'])} | "
                      f"{spread(p['d2h_s'])} | {spread(p['sync_s'])} |")
    cached = data["paths"]["upstream"]["cache_hit_s"]
    prep = data["preparation"]
    output += ["", f"暖态 CUDA 每批 H2D {gpu_stages['h2d_bytes']['median']:,} 字节，D2H {gpu_stages['d2h_bytes']['median']:,} 字节。"
               "CPU 按保单匹配和舍入费率，构建情景月率、折现、通胀和传输缓冲区。GPU 用 FP64 做死亡、退保、存续和现金流计算，再按年和现值口径汇总。设备事件测传输和计算区间，主机同步等待可能与设备时间重叠。", "",
               f"双核 Python 暖态从提交两个工作进程到合并结果的中位数为 {python['boundary_total_s']['median']*1000:.3f} ms。"
               "计算列取最早分块计算开始到最后完成的跨度，机器可读摘要另有分块计算时间之和。"
               f"双核 PyO3 在调用方进程内释放 GIL，使用两个 Rust 线程，暖态最长线程实际投影 {native['compute_s']['median']*1000:.3f} ms，"
               f"调度、分配与同步开销 {native['schedule_s']['median']*1000:.3f} ms，返回字节复制 {native['return_copy_s']['median']*1000:.3f} ms。", "",
               f"另测读取六张静态表 {prep['snapshot_read_s']:.3f} s，release 构建 {prep['rust_build_s']:.3f} s。"
               f"上游三个情景已有缓存时，两项原始结果 API 读取合计 {cached*1000:.3f} ms。该值省去完整的批结果组装。"
               "机器可读摘要另列进程加载、证据写入与压力复算。", "",
               "## 全量对账", "",
               "三种标准情景的每一个样本同时核对六张静态表和一轮单独启动、原样运行的上游模型。新压力按独立上游结果核对，随后恢复标准情景再核对两套参照。保单 ID、情景、字段和列顺序均经过检查。每条路径另覆盖已持续月龄、按月判定的到期（覆盖投影年度边界和年度内其他月份）、投影跨年及分块边界。", "",
               "| 路径 | 对静态表逐值核对 | 最大绝对差（情景） | 对独立上游逐值核对 | 最大绝对差（情景） |",
               "| --- | ---: | --- | ---: | --- |"]
    def error(item):
        return f"{item['largest_abs']:.3g}（{'、'.join(item['worst_scenarios'])}）"

    for name, row in data["paths"].items():
        static, upstream = (row["reconciliation"][key] for key in ("snapshot", "upstream"))
        output.append(f"| {LABELS[name]} | {static['values']:,} | {error(static)} | {upstream['values']:,} | {error(upstream)} |")
    fastest = min(data["paths"], key=lambda name: data["paths"][name]["warm"]["wall_s"]["median"])
    cold_fastest = min(data["paths"], key=lambda name: data["paths"][name]["cold"]["wall_s"]["median"])
    fastest_rows = data["paths"][fastest]
    cold_rows = data["paths"][cold_fastest]
    output += ["", "超容差、缺失、重复、顺序错误和非有限值均为 0，各路径没有首差。逐次收据保留每个样本、轴和情景的核对明细。", "",
               "## 迁移范围", "",
               f"{LABELS[fastest]} 的暖态中位数最短，耗时 {fastest_rows['warm']['wall_s']['median']*1000:.3f} ms，"
               f"主机工作集峰值中位数 {fastest_rows['warm']['rss_bytes']['median']/2**20:.1f} MiB。"
               f"{LABELS[cold_fastest]} 的冷启动中位数最短，耗时 {cold_rows['cold']['wall_s']['median']*1000:.3f} ms。"
               "常驻进程大量重算时，可按暖态耗时及内存预算选择迁移路径。按需启动的进程应以冷启动与首批耗时为依据。", "",
               "存续递推、逐月现金流和聚合可作为整批迁移单元，保单字段、费率表审批、输入校验和对账继续由调用方处理。上游同样是向量化 Python，其 modelx 情景缓存和 pandas 表运算都计入真实调用路径。", "",
               "结果适用于该主机、依赖组合和固定工作量。更大批量、其他显卡、线程配置、不同的保单或费率结构需要单独测量。",
               "", "机器可读数据见 [measurements.json](measurements.json)，复跑步骤见 [README.md](README.md)。", ""]
    return "\n".join(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("run", "catalog", "upstream", "out"):
        parser.add_argument(f"--{name}", type=Path, required=True)
    args = parser.parse_args()
    data = summary(external(args.run), args.catalog, args.upstream)
    args.out.mkdir(parents=True, exist_ok=True)
    (args.out / "measurements.json").write_text(json.dumps(data, allow_nan=False, indent=2) + "\n", encoding="utf-8")
    (args.out / "report.md").write_text(markdown(data), encoding="utf-8")


if __name__ == "__main__":
    main()
