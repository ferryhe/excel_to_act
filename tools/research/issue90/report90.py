"""Summarize complete verified Issue #90 runs and write the tracked data and report."""

import argparse
from collections import Counter
import math
from pathlib import Path

from workload90 import CHUNK_SIZE, SCENARIOS
from design import digest, PERIODS, TOLERANCE
from measure88 import read
from reconcile import COLD_RUNS, FORMULAS, NAMES, WARM_CALLS, positive, stats
from results90 import atomic_json, sample_file


SIZES = (10_000, 100_000)
PRIMARY_MODES = ("python-1", "python-2", "pyo3-1", "pyo3-2", "cuda")
PAIR_MODES = ("pyo3-1", "subprocess-1", "pyo3-2", "subprocess-2")
LABELS = {"python-1": "Python 单核", "python-2": "Python 双核",
          "pyo3-1": "PyO3 单核", "pyo3-2": "PyO3 双核", "cuda": "CUDA ＋ CPU"}


def work_breakdown(chunks, workers, requests):
    if len(chunks) != math.ceil(requests / CHUNK_SIZE):
        raise ValueError("Wrong number of outer chunks")
    for index, work in enumerate(chunks):
        count = min(CHUNK_SIZE, requests - index * CHUNK_SIZE)
        if (work["cases"] != count or work["periods"] != count * PERIODS or
                work["formula_values"] != count * FORMULAS or work["request_reuses"] != 0 or
                work["workers_used"] != workers):
            raise ValueError("Invalid chunk work or worker participation")

    calls = {"outer_chunks": len(chunks), "workers_per_chunk": workers,
             "partitions_per_chunk": sorted({tuple(chunk["partitions"]) for chunk in chunks}),
             "periods": requests * PERIODS, "formula_values": requests * FORMULAS, "request_reuses": 0,
             "chunk_calls_seconds": sum(chunk["api_seconds"] for chunk in chunks)}
    formula_reuses = Counter()
    for chunk in chunks:
        formula_reuses.update(chunk.get("formula_reuses_by_axes", {}))
    calls.update(formula_reuses=sum(chunk["formula_reuses"] for chunk in chunks),
                 formula_reuses_by_axes=dict(formula_reuses))
    if "gpu" in chunks[0]:
        gpu = [chunk["gpu"] for chunk in chunks]
        calls["device"] = {key: gpu[0][key] for key in ("device", "device_name", "capability", "torch",
                                                        "cuda_runtime", "dtype")}
        calls["gpu_sum"] = {key: sum(chunk[key] for chunk in gpu) for key in (
            "host_compute_seconds", "h2d_event_seconds", "gpu_event_seconds", "d2h_event_seconds",
            "host_sync_seconds", "host_pack_seconds", "host_unpack_seconds", "result_pack_seconds",
            "h2d_bytes", "d2h_bytes", "lanes", "gpu_full_formula_values", "gpu_recomputed_full_formulas",
            "gpu_discount_denominators")}
        calls["gpu_peak"] = {key: max(chunk[key] for chunk in gpu) for key in (
            "peak_allocated_bytes", "peak_reserved_bytes")}
        calls["formula_compute_critical_seconds"] = (calls["gpu_sum"]["host_compute_seconds"]
                                                     + calls["gpu_sum"]["gpu_event_seconds"])
    else:
        evaluators = {str(worker["worker"]) for chunk in chunks for worker in chunk["chunks"]}
        calls["evaluators"] = sorted(evaluators)
        calls["formula_compute_critical_seconds"] = sum(
            max(worker["compute_seconds"] for worker in chunk["chunks"]) for chunk in chunks)
        calls["formula_compute_sum_seconds"] = sum(
            worker["compute_seconds"] for chunk in chunks for worker in chunk["chunks"])
        for key in ("bind_seconds", "parallel_seconds", "result_pack_seconds", "request_write_seconds",
                    "result_receive_seconds", "result_decode_seconds", "result_bytes", "result_merge_seconds",
                    "result_encode_seconds", "result_wire_seconds"):
            if key in chunks[0]:
                calls[key] = sum(chunk[key] for chunk in chunks)
        if "result_encode_seconds" in chunks[0]:
            worker_stages = {}
            for chunk in chunks:
                for worker in chunk["chunks"]:
                    for field in ("bind_seconds", "compute_seconds", "result_pack_seconds"):
                        if not positive(worker[field]):
                            raise ValueError("Missing old worker bind/evaluate/pack measurement")
                    totals = worker_stages.setdefault(worker["worker"], Counter())
                    totals.update({key: value for key, value in worker.items() if key != "worker"})
                if not all(positive(chunk[field]) for field in ("result_encode_seconds", "result_wire_seconds")):
                    raise ValueError("Missing old result encode and write measurement")
            calls["worker_stages"] = worker_stages
    return calls


def process_records(path, frozen, policies, mode, phase, index):
    complete = read(path / "done.json")
    if complete["run_fingerprint"] != frozen["run_fingerprint"]:
        raise ValueError(f"Run fingerprint differs for {path}")
    timings = complete["timings"]
    calls = WARM_CALLS + 1 if phase == "retained" else 1
    if len(timings) != calls:
        raise ValueError(f"Wrong number of completed calls for {path}")

    requests = policies * SCENARIOS
    workers = 2 if mode.endswith("-2") else 1
    observed_cores = frozen["environment"]["cores"]["logical_ids"][:workers]
    working_set_sha = digest(path / "working-set.tsv")
    command_sha = digest(path / "command.json")
    for sample, timing in enumerate(timings):
        detail_path = sample_file(path, sample, "json")
        detail = read(detail_path)
        outputs = sample_file(path, sample, "jsonl.gz")
        expected_phase = ("first" if sample == 0 else "warm") if phase == "retained" else phase
        if (timing["sample"] != sample or timing["phase"] != expected_phase or detail["sample"] != sample
                or detail["mode"] != mode or detail["workers"] != workers or detail["count"] != requests
                or detail["pid"] != complete["pid"] or detail["workload_sha256"] != complete["workload_sha256"]
                or any(cores != observed_cores for cores in detail["affinity"].values())):
            raise ValueError(f"Sample identity, participating affinity or dimensions differ for {detail_path}")
        comparison = detail["comparison"]
        created = (mode, phase, index) == ("python-1", "cold", 0)
        memory = timing["memory"]
        if (comparison["targets"] != requests * len(NAMES) or comparison["cases"] != requests
                or comparison["differences"] != 0 or comparison["first_difference"] is not None
                or comparison["oracle_created"] is not created or not positive(timing["caller_seconds"])
                or not positive(detail["api_seconds"]) or not positive(memory["peak_bytes"])
                or not memory["samples"]):
            raise ValueError(f"Missing verified timing, memory or result evidence for {detail_path}")
        work = work_breakdown(detail["work_chunks"], workers, requests)
        yield {**timing, "process_index": index, "pid": detail["pid"], "api_window": detail["api_window"],
               "api_seconds": detail["api_seconds"], "input_load_seconds": detail["input_load_seconds"],
               "backend_setup_seconds": detail["backend_setup_seconds"], "setup": detail["backend_setup"],
               "progress_observation_seconds": detail["progress_observation_seconds"],
               "comparison": comparison, "work": work, "affinity": detail["affinity"],
               "api_minus_formula_seconds": detail["api_seconds"] - work["formula_compute_critical_seconds"],
               "sha256": {"workload": detail["workload_sha256"], "raw_sample": digest(detail_path),
                          "results": digest(outputs), "working_set_trace": working_set_sha,
                          "command": command_sha}}


def summarize(records, policies):
    result = {}
    for phase in ("cold", "first", "warm"):
        group = [row for row in records if row["phase"] == phase]
        if len(group) != {"cold": COLD_RUNS, "first": 1, "warm": WARM_CALLS}[phase]:
            raise ValueError(f"Cannot summarize an incomplete {phase} phase")
        durations = [row["caller_seconds"] for row in group]
        result[phase] = {
            "seconds": stats(durations),
            "policies_per_second": stats([policies / elapsed for elapsed in durations]),
            "requests_per_second": stats([policies * SCENARIOS / elapsed for elapsed in durations]),
            "caller_and_children_peak_bytes": stats([row["memory"]["all_in_window_peak_bytes"] for row in group]),
            "peak_observing_all_evaluators_bytes": stats([row["memory"]["peak_bytes"] for row in group]),
            "memory_observed_cadence_seconds": stats([row["memory"]["actual_mean_interval_seconds"]
                for row in group if row["memory"]["actual_mean_interval_seconds"] is not None]),
            "compute_critical_seconds": stats([row["work"]["formula_compute_critical_seconds"] for row in group]),
            "api_minus_formula_seconds": stats([row["api_minus_formula_seconds"] for row in group]),
        }
        for name in ("input_load_seconds", "backend_setup_seconds"):
            values = [row[name] for row in group if row[name] is not None]
            if values:
                result[phase][name] = stats(values)
        if "gpu_peak" in group[0]["work"]:
            result[phase]["gpu_peak"] = {key: stats([row["work"]["gpu_peak"][key] for row in group])
                                         for key in group[0]["work"]["gpu_peak"]}
            result[phase]["gpu_seconds"] = {key: stats([row["work"]["gpu_sum"][key] for row in group])
                                            for key in group[0]["work"]["gpu_sum"] if key.endswith("_seconds")}
    return result


def paired_savings(paths, workers):
    legacy = paths[f"subprocess-{workers}"]["summary"]
    extension = paths[f"pyo3-{workers}"]["summary"]
    return {phase: {"legacy_seconds": legacy[phase]["seconds"]["median"],
                    "pyo3_seconds": extension[phase]["seconds"]["median"],
                    "saved_ms": 1_000 * (legacy[phase]["seconds"]["median"] - extension[phase]["seconds"]["median"]),
                    "speedup": legacy[phase]["seconds"]["median"] / extension[phase]["seconds"]["median"],
                    "saved_host_bytes": legacy[phase]["caller_and_children_peak_bytes"]["median"]
                    - extension[phase]["caller_and_children_peak_bytes"]["median"]}
            for phase in ("cold", "first", "warm")}


def run_receipts(run, first_mode, allowed_modes):
    frozen = read(run / f"freeze-{first_mode}.json")
    if tuple(frozen["sizes"]) != SIZES or tuple(frozen["modes"]) not in allowed_modes:
        raise ValueError(f"Unexpected scales or paths for {run}")
    completed = read(run / "progress.json")
    if completed.get("completed") is not True or completed["completed_processes"] != (
            len(SIZES) * len(frozen["modes"]) * (COLD_RUNS + 1)):
        raise ValueError(f"The timing runner has not completed all checkpoints for {run}")
    gates = {name: read(run / f"{name}.json") for name in ("python-gate", "accelerator-gate")}
    for key, name in (("gate_sha256", "python-gate"), ("accelerator_gate_sha256", "accelerator-gate")):
        if digest(run / f"{name}.json") != frozen[key]:
            raise ValueError(f"Measurement gate changed in {run}: {name}")
    return frozen, gates


def collect_paths(run, frozen, modes):
    sizes = {}
    last_api_end = float("-inf")
    for policies in SIZES:
        paths = {}
        for mode in modes:
            folder = run / str(policies) / mode
            samples = [sample for phase, count in (("cold", COLD_RUNS), ("retained", 1)) for index in range(count)
                       for sample in process_records(folder / f"{phase}-{index}", frozen, policies, mode, phase, index)]
            cold_and_first = [(row["pid"], row["api_window"][0]) for row in samples
                              if row["phase"] in ("cold", "first")]
            if len(set(cold_and_first)) != COLD_RUNS + 1 or any(
                    row["pid"] != cold_and_first[-1][0] for row in samples if row["phase"] == "warm"):
                raise ValueError(f"Cold freshness or warm process retention failed for {folder}")
            for sample in samples:
                start, end = sample["api_window"]
                if not last_api_end < start < end:
                    raise ValueError(f"Calls overlap or run out of order for {folder}")
                last_api_end = end
            paths[mode] = {"samples": samples, "summary": summarize(samples, policies)}
        if len({row["sha256"]["workload"] for path in paths.values() for row in path["samples"]}) != 1:
            raise ValueError(f"The paths did not run the same frozen workload at {policies} policies")
        sizes[str(policies)] = paths
    return sizes


def collect(run, prepared, paired_run):
    original_modes = (*PRIMARY_MODES, "subprocess-1", "subprocess-2")
    frozen, gates = run_receipts(run, "python-1", (PRIMARY_MODES, original_modes))
    paired_frozen, paired_gates = run_receipts(paired_run, "pyo3-1", (PAIR_MODES,))
    if frozen["environment"] != paired_frozen["environment"]:
        raise ValueError("Primary and matched runs must use the same environment and affinity")
    original_inputs = frozen["inputs"]["prepared"]
    paired_inputs = paired_frozen["inputs"]["prepared"]
    for name, sha in original_inputs.items():
        if not name.startswith("binaries/") or name.startswith("binaries/_issue90_rust"):
            if paired_inputs.get(name) != sha:
                raise ValueError(f"Matched run used a different input or PyO3 extension: {name}")
    for names, group in ((("batch90.py", "results90.py", "workload90.py"), "common"),
                         (("extension.rs", "parallel.rs", "Cargo.lock", "Cargo.toml"), "optional")):
        for name in names:
            key = f"tools/research/issue90/{name}"
            if frozen["inputs"][group][key] != paired_frozen["inputs"][group][key]:
                raise ValueError(f"Shared timed source changed: {name}")

    primary = collect_paths(run, frozen, PRIMARY_MODES)
    matched = collect_paths(paired_run, paired_frozen, PAIR_MODES)
    oracle_source = {"run_fingerprint": frozen["run_fingerprint"], "results": {
        size: paths["python-1"]["samples"][0]["sha256"]["results"] for size, paths in primary.items()}}
    if paired_frozen["oracle_source"] != oracle_source:
        raise ValueError("Matched run used different Python oracle archives")

    native_path = prepared / "native/provenance.json"
    if digest(native_path) != original_inputs["native/provenance.json"]:
        raise ValueError("The native Excel timing receipt differs from the frozen preparation")
    preparation = read(native_path)
    preparation["python_workbook_bundle_and_excel_seconds"] = float((prepared / "prep-seconds.txt").read_text())

    def receipt(freeze, gate_data):
        return {"freeze": freeze,
                "release_build": {key: value for key, value in gate_data["accelerator-gate"]["optional_rust"].items()
                                  if key != "generation_inputs"},
                "gate_reports": {"python": gate_data["python-gate"]["reports"],
                                 "accelerators": gate_data["accelerator-gate"]["samples"]}}

    data = {**receipt(frozen, gates), "paired": receipt(paired_frozen, paired_gates),
            "tolerance": {"absolute": TOLERANCE, "relative": TOLERANCE},
            "superseded_primary_modes": [mode for mode in frozen["modes"] if mode not in PRIMARY_MODES],
            "preparation": preparation, "sizes": {}}
    for size, paths in primary.items():
        paired_paths = matched[size]
        workloads = {path["samples"][0]["sha256"]["workload"]
                     for path in (*paths.values(), *paired_paths.values())}
        if len(workloads) != 1:
            raise ValueError(f"Primary and matched result workloads differ at {size} policies")
        if any("worker_stages" not in sample["work"] for mode in PAIR_MODES if mode.startswith("subprocess-")
               for sample in paired_paths[mode]["samples"]):
            raise ValueError(f"Matched old protocol lacks per-worker bind and pack evidence at {size} policies")
        for mode in LABELS:
            paths[mode]["python_speedups"] = {
                base: {phase: paths[base]["summary"][phase]["seconds"]["median"]
                       / paths[mode]["summary"][phase]["seconds"]["median"] for phase in ("cold", "warm")}
                for base in ("python-1", "python-2")}
        data["sizes"][size] = {"paths": paths, "paired_paths": paired_paths, "pyo3_vs_subprocess": {
            str(workers): paired_savings(paired_paths, workers) for workers in (1, 2)}}
    return data


def timing_range(values):
    return f'{values["median"]:.3f} [{values["min"]:.3f}, {values["max"]:.3f}]'


def report(data):
    out = ["# 10,000 和 100,000 份定期寿险保单实测", "",
           "每份保单 4 个原情景，每案 120 期及 6 个目标。每条路径实算 3 次冷启动、"
           "1 次保留进程首批和 5 次暖态批次。下表的范围是实测最小值至最大值。",
           "Windows 可在进程退出后复用 PID。用 PID 和进程首个 API 起点识别每次进程寿命，"
           "同时检查所有调用时间窗按执行顺序互不重叠。",
           "逐次数据、校验覆盖、文件指纹和环境信息见 [measurements.json](measurements.json)。", ""]
    env = data["freeze"]["environment"]
    out += [f'本次测试使用 {env["host"]}、{env["memory_bytes"] / 2**30:.1f} GiB 内存及逻辑 CPU '
            f'{", ".join(map(str, env["cores"]["logical_ids"]))}。单核使用第一颗物理核。'
            f'Python 版本为 {env["python"].split()[0]}。Rust 生成与 release 构建分别为 '
            f'{data["release_build"]["generation_seconds"]:.2f} 和 '
            f'{data["release_build"]["build_seconds"]:.2f} 秒。Python 工作簿与模型生成加上 Excel 准备耗时 '
            f'{data["preparation"]["python_workbook_bundle_and_excel_seconds"]:.2f} 秒，'
            f'其中原生 Excel 捕获为 {data["preparation"]["capture_seconds"]:.2f} 秒。'
            '这些准备耗时独立于调用耗时。', ""]
    out += [f'五路主测指纹 `{data["freeze"]["run_fingerprint"]}`。独立同期配对指纹 '
            f'`{data["paired"]["freeze"]["run_fingerprint"]}`。同期配对重复实测同一 release PyO3 扩展，'
            '沿用主测的 Python 参考批。五路主表沿用原始主测样本，配对表只采用同期复测样本。'
            '先前采用协调线程绑值和流式发送的子进程试跑已从配对统计中排除。', "",
            "同核数 Rust 配对从相同的有序 Python 请求开始。PyO3 保留这些 Python 对象、扩展和线程池。"
            "子进程从一次写入的紧凑 JSON 文件读取并解析预载数据。每行含案例 ID、原顺序五个标量和共享费率表索引。转换、编码、写文件、"
            "子进程读取和解析、启动线程及就绪握手计入冷启动。文件在子进程关闭后清理。"
            f'配对构建的 Rust 生成与 release 构建分别为 {data["paired"]["release_build"]["generation_seconds"]:.2f} '
            f'和 {data["paired"]["release_build"]["build_seconds"]:.2f} 秒，独立于调用耗时。', "",
            "每个暖态分块执行相同公式与分区，并各自重新绑定 Rust 数值。PyO3 校验类型、结构、轴和案例 ID。"
            "子进程沿用 #88 的工作线程分工，各线程逐案绑值、求值并组装 JSON 行。协调线程有序合并，"
            "将整块结果编码为字节缓冲区，再通过标准输出写入并刷新。"
            "配对保留各自真实调用边界的差异。分块大小由调用指令传入，工作诊断通过计时外的独立指令收集。", ""]
    for policies, observation in data["sizes"].items():
        out += [f'## {int(policies):,} 份保单', '',
                "| 路径 | 冷启动（秒） | 保留进程首批（秒） | 暖态（秒） | 冷／暖保单每秒 | 冷／暖请求每秒 | 冷／暖宿主峰值（MiB） |",
                "| --- | ---: | ---: | ---: | ---: | ---: | ---: |"]
        paths = observation["paths"]
        paired_paths = observation["paired_paths"]
        for mode, label in LABELS.items():
            cold, first, warm = (paths[mode]["summary"][phase] for phase in ("cold", "first", "warm"))
            out.append(f'| {label} | {timing_range(cold["seconds"])} | {first["seconds"]["median"]:.3f} | '
                       f'{timing_range(warm["seconds"])} | '
                       f'{cold["policies_per_second"]["median"]:,.1f}／{warm["policies_per_second"]["median"]:,.1f} | '
                       f'{cold["requests_per_second"]["median"]:,.1f}／{warm["requests_per_second"]["median"]:,.1f} | '
                       f'{cold["caller_and_children_peak_bytes"]["median"] / 2**20:.1f}／'
                       f'{warm["caller_and_children_peak_bytes"]["median"] / 2**20:.1f} |')
        out += ["", "| 候选路径 | 对 Python 单核冷／暖 | 对 Python 双核冷／暖 |",
                "| --- | ---: | ---: |"]
        for mode, label in LABELS.items():
            ratio = paths[mode]["python_speedups"]
            out.append(f'| {label} | {ratio["python-1"]["cold"]:.2f}×／{ratio["python-1"]["warm"]:.2f}× | '
                       f'{ratio["python-2"]["cold"]:.2f}×／{ratio["python-2"]["warm"]:.2f}× |')
        out += ["", "### 同核数接口复测", "",
                "| 核数与阶段 | 子进程（秒） | 同期 PyO3（秒） | PyO3 省时（毫秒） | 加速比 | "
                "子进程／同期 PyO3 宿主峰值（MiB） | PyO3 宿主内存节省（MiB） |",
                "| --- | ---: | ---: | ---: | ---: | ---: | ---: |"]
        for workers, pair in observation["pyo3_vs_subprocess"].items():
            legacy = paired_paths[f"subprocess-{workers}"]["summary"]
            pyo3 = paired_paths[f"pyo3-{workers}"]["summary"]
            for phase, label in (("cold", "冷"), ("first", "保留进程首批"), ("warm", "暖")):
                value = pair[phase]
                old_time = timing_range(legacy[phase]["seconds"]) if phase != "first" else f'{value["legacy_seconds"]:.3f}'
                new_time = timing_range(pyo3[phase]["seconds"]) if phase != "first" else f'{value["pyo3_seconds"]:.3f}'
                old_rss, new_rss = (path[phase]["caller_and_children_peak_bytes"]["median"] / 2**20
                                    for path in (legacy, pyo3))
                out.append(f'| {workers} 核 {label} | {old_time} | {new_time} | '
                           f'{value["saved_ms"]:+,.2f} | {value["speedup"]:.2f}× | {old_rss:.1f}／{new_rss:.1f} | '
                           f'{value["saved_host_bytes"] / 2**20:+.1f} |')
        out += [""]
        winner = {phase: min(LABELS, key=lambda mode: paths[mode]["summary"][phase]["seconds"]["median"])
                  for phase in ("cold", "warm")}
        best_cold = paths[winner["cold"]]
        startup = stats([row["caller_seconds"] - row["api_seconds"] for row in best_cold["samples"]
                         if row["phase"] == "cold"])["median"]
        best_warm = paths[winner["warm"]]["summary"]["warm"]
        out.append(f'在五路主测中，按调用方耗时中位数，单次新进程任务选 {LABELS[winner["cold"]]}，'
                   f'进程内重复调用选 {LABELS[winner["warm"]]}。冷启动最快的路径从创建进程到进入批算 API '
                   f'的中位数为 {startup:.3f} 秒。暖态最快的路径公式段中位数为 '
                   f'{best_warm["compute_critical_seconds"]["median"]:.3f} 秒，'
                   f'API 其余工作为 {best_warm["api_minus_formula_seconds"]["median"]:.3f} 秒。')
        for label, group in (("五路主测", paths), ("接口复测", paired_paths)):
            reports = [row["comparison"] for path in group.values() for row in path["samples"]]
            compared = sum(row["targets"] for row in reports if not row["oracle_created"])
            out += ["", f'{label}检查 {sum(row["targets"] for row in reports):,} 个目标，'
                    f'其中与生成 Python 参考批直接对账 {compared:,} 个目标。'
                    f'最大绝对差 {max(row["max_absolute"] for row in reports):.3g}，'
                    f'最大相对差 {max(row["max_relative"] for row in reports):.3g}，无首差、无缺失。']
        out += ["", "| 路径 | 暖态公式段（秒） | 暖态 API 其余工作（秒） |",
                "| --- | ---: | ---: |"]
        for mode, label in LABELS.items():
            warm = paths[mode]["summary"]["warm"]
            out.append(f'| {label} | {warm["compute_critical_seconds"]["median"]:.3f} | '
                       f'{warm["api_minus_formula_seconds"]["median"]:.3f} |')
        out += ["", "公式段按各外层分块最慢工作者的时间相加。CUDA 的公式段含设备计算事件间隔和主机公式时间。"
                "API 其余工作还含生成模型的输入校验、元数据、进程调度或通信等各路径自身的成本。"]
        out += ["", "| 核数 | 旧子进程冷预加载／文件读取／解析（毫秒） | 同期 PyO3 导入＋线程（毫秒） | "
                "旧子进程暖态绑／组／合并／编码／发送／解码（毫秒） | 同期 PyO3 暖态绑／组（毫秒） | "
                "旧接口／同期 PyO3 暖态公式（毫秒） |",
                "| --- | ---: | ---: | ---: | ---: | ---: |"]
        for workers in (1, 2):
            old = paired_paths[f"subprocess-{workers}"]
            pyo3 = paired_paths[f"pyo3-{workers}"]
            old_setup = [row["setup"] for row in old["samples"] if row["phase"] == "cold"]
            old_preload = stats([sum(setup[key] for key in ("preload_transform_seconds", "preload_encode_seconds",
                                 "preload_write_seconds", "process_start_seconds", "ready_reply_seconds"))
                                 for setup in old_setup])["median"]
            file_read, file_parse = (stats([setup[key] for setup in old_setup])["median"]
                                     for key in ("file_read_seconds", "file_parse_seconds"))
            new_load = stats([row["setup"]["extension_import_seconds"] + row["setup"]["worker_setup_seconds"]
                              for row in pyo3["samples"] if row["phase"] == "cold"])["median"]

            def warm_fields(path, *names):
                group = [row["work"] for row in path["samples"] if row["phase"] == "warm"]
                return "／".join(f'{1_000 * stats([row[name] for row in group])["median"]:,.2f}' for name in names)

            old_io = warm_fields(old, "bind_seconds", "result_pack_seconds", "result_merge_seconds",
                                 "result_encode_seconds", "result_wire_seconds", "result_decode_seconds")
            new_io = warm_fields(pyo3, "bind_seconds", "result_pack_seconds")
            old_compute, new_compute = (path["summary"]["warm"]["compute_critical_seconds"]["median"]
                                        for path in (old, pyo3))
            out.append(f'| {workers} | {1_000 * old_preload:,.2f}／{1_000 * file_read:,.2f}／'
                       f'{1_000 * file_parse:,.2f} | {1_000 * new_load:,.2f} | '
                       f'{old_io} | {new_io} | {1_000 * old_compute:,.2f}／{1_000 * new_compute:,.2f} |')
        out += ["", "旧子进程的绑值、求值和组装分别按每个分块最慢工作线程统计。"
                "文件读取和解析包含在一次性预加载中。各阶段中位数独立统计，发送和接收计时可能重叠，"
                "也会包含操作系统调度及等待。接口差额按同核数、整批调用方可用结果的实测时间计算。"]
        for workers, pair in observation["pyo3_vs_subprocess"].items():
            cold, warm = pair["cold"], pair["warm"]
            cold_direction = "少用" if cold["saved_ms"] >= 0 else "多用"
            warm_direction = "少用" if warm["saved_ms"] >= 0 else "多用"
            memory_direction = "节省" if warm["saved_host_bytes"] >= 0 else "增加"
            out += ["", f'与 {workers} 核预加载子进程配对，PyO3 冷启动{cold_direction} '
                    f'{abs(cold["saved_ms"]):,.2f} 毫秒，暖态{warm_direction} '
                    f'{abs(warm["saved_ms"]):,.2f} 毫秒，暖态宿主峰值{memory_direction} '
                    f'{abs(warm["saved_host_bytes"]) / 2**20:.1f} MiB。'
                    '差额同时反映 Python 输入绑定和结果组装、旧接口的实际传输成本以及公式段的实测波动。']
            new_range = paired_paths[f"pyo3-{workers}"]["summary"]["warm"]["seconds"]
            old_range = paired_paths[f"subprocess-{workers}"]["summary"]["warm"]["seconds"]
            overlap = (max(new_range["min"], old_range["min"]), min(new_range["max"], old_range["max"]))
            if overlap[0] <= overlap[1]:
                fraction = abs(warm["saved_ms"]) / (10 * warm["legacy_seconds"])
                out.append(f'两组暖态范围重叠于 {overlap[0]:.3f}–{overlap[1]:.3f} 秒，中位数相差 {fraction:.2f}%。'
                           '选择时可同时考虑宿主工作集和进程内集成。')
            elif warm["saved_ms"] < 0:
                out.append(f'已有 {workers} 核旧子进程并以暖态延迟为先时，可以沿用预加载子进程。')
            elif warm["saved_ms"] > 0:
                out.append(f'这组复测支持连续调用时选用 {workers} 核 PyO3，以缩短请求延迟。')

        cuda = paths["cuda"]["summary"]
        times = cuda["warm"]["gpu_seconds"]
        gpu = paths["cuda"]["samples"][0]["work"]["device"]
        cold_cuda = stats([row["setup"]["torch_import_seconds"] + row["setup"]["cuda_init_seconds"]
                           for row in paths["cuda"]["samples"] if row["phase"] == "cold"])["median"]
        out += ["", f'{gpu["device_name"]} 使用 PyTorch {gpu["torch"]} 和 CUDA {gpu["cuda_runtime"]}。'
                f'冷启动中 PyTorch 导入和设备初始化的合计中位数为 {cold_cuda:.3f} 秒。'
                f'CUDA 暖态的主机计算、设备计算、上传、下载与显式同步分别为 '
                f'{times["host_compute_seconds"]["median"]:.3f}、{times["gpu_event_seconds"]["median"]:.3f}、'
                f'{times["h2d_event_seconds"]["median"]:.3f}、{times["d2h_event_seconds"]["median"]:.3f} 和 '
                f'{times["host_sync_seconds"]["median"]:.3f} 秒。冷／暖显存分配峰值的中位数为 '
                f'{cuda["cold"]["gpu_peak"]["peak_allocated_bytes"]["median"] / 2**20:.2f}／'
                f'{cuda["warm"]["gpu_peak"]["peak_allocated_bytes"]["median"] / 2**20:.2f} MiB，'
                f'保留峰值为 {cuda["cold"]["gpu_peak"]["peak_reserved_bytes"]["median"] / 2**20:.2f}／'
                f'{cuda["warm"]["gpu_peak"]["peak_reserved_bytes"]["median"] / 2**20:.2f} MiB。', ""]
    return "\n".join(out).rstrip() + "\n"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("run", type=Path)
    parser.add_argument("output", type=Path, help="directory for measurements.json and report.md")
    parser.add_argument("--paired-run", type=Path, required=True, help="separate matched PyO3 and subprocess run")
    parser.add_argument("--prepared", type=Path, help="prepared inputs, defaults to a sibling directory called prepared")
    args = parser.parse_args()
    run_directory = args.run.resolve()
    prepared = args.prepared.resolve() if args.prepared else run_directory.parent / "prepared"
    evidence = collect(run_directory, prepared, args.paired_run.resolve())
    args.output.mkdir(exist_ok=True)
    atomic_json(args.output / "measurements.json", evidence)
    (args.output / "report.md").write_text(report(evidence), encoding="utf-8", newline="\n")
