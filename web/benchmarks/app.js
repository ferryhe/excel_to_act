import { $, archive, english, format, groups, load, params, releases } from "./board.js";

const metrics = {
  reload: ["再次加载与求值合计", "ms"],
  first_load: ["首次加载与求值合计", "ms"],
  file_peak: ["各文件内存峰值中位数", "MiB"],
  caller: ["调用方耗时", "ms"],
  end_to_end: ["全过程耗时", "ms"],
  case_rate: ["调用方吞吐", "案例/秒", true],
  cold: ["冷启动耗时", "ms"],
  first: ["首批耗时", "ms"],
  warm: ["暖态重算耗时", "ms"],
  change: ["改值重算耗时", "ms"],
  restore: ["恢复后重算耗时", "ms"],
  warm_rate: ["暖态吞吐", "输出值/秒", true],
  ram_process: ["全过程主机内存峰值", "MiB"],
  ram_cold: ["冷启动主机内存峰值", "MiB"],
  ram_first: ["首批主机内存峰值", "MiB"],
  ram_warm: ["暖态主机内存峰值", "MiB"],
  ram_change: ["改值主机内存峰值", "MiB"],
  ram_restore: ["恢复主机内存峰值", "MiB"],
  vram_cold: ["冷启动显存峰值", "MiB"],
  vram_first: ["首批显存峰值", "MiB"],
  vram_warm: ["暖态显存峰值", "MiB"],
  vram_change: ["改值显存峰值", "MiB"],
  vram_restore: ["恢复显存峰值", "MiB"],
};
const statuses = {
  comparable: "可比",
  observed: "有测量 · 不可比",
  unmeasured: "未测 / 未公开",
  na: "不适用",
};
const englishLabels = {
  "再次加载与求值合计": "Repeat load and evaluation",
  "首次加载与求值合计": "First load and evaluation",
  "各文件内存峰值中位数": "Median peak memory per file",
  "调用方耗时": "Caller time",
  "全过程耗时": "End-to-end time",
  "调用方吞吐": "Caller throughput",
  "案例/秒": "cases/s",
  "冷启动耗时": "Cold start",
  "首批耗时": "First batch",
  "暖态重算耗时": "Warm recalculation",
  "改值重算耗时": "Recalculation after edit",
  "恢复后重算耗时": "Recalculation after restore",
  "暖态吞吐": "Warm throughput",
  "输出值/秒": "outputs/s",
  "全过程主机内存峰值": "Peak RAM, full run",
  "冷启动主机内存峰值": "Peak RAM, cold start",
  "首批主机内存峰值": "Peak RAM, first batch",
  "暖态主机内存峰值": "Peak RAM, warm run",
  "改值主机内存峰值": "Peak RAM, edit",
  "恢复主机内存峰值": "Peak RAM, restore",
  "冷启动显存峰值": "Peak VRAM, cold start",
  "首批显存峰值": "Peak VRAM, first batch",
  "暖态显存峰值": "Peak VRAM, warm run",
  "改值显存峰值": "Peak VRAM, edit",
  "恢复显存峰值": "Peak VRAM, restore",
  "全部工具": "All tools",
  "全部类别": "All sample types",
  "全部主机": "All hosts",
  "全部设备": "All devices",
  "可比": "Comparable",
  "有测量 · 不可比": "Measured, not comparable",
  "未测 / 未公开": "Unmeasured or unpublished",
  "不适用": "N/A",
  "未测": "Not tested",
  "公开汇总未列": "Not in public results",
  "未拒绝": "Not rejected",
  "是": "Yes",
  "否": "No",
  "24 份合成样本": "24 synthetic workbooks",
  "两期赔款工作簿": "Two-period claims workbook",
  "lifelib 定期寿险投影": "lifelib term life projection",
  "开源合成工作簿": "Open-source synthetic workbooks",
  "自建 Excel 合成样本": "Custom Excel fixture",
  "lifelib 合成在保保单": "Synthetic in-force policies",
  "4 个工具 · 11 份共同全对 · 65 格": "4 tools · 11 files passed by all · 65 cells",
  "4 个工具 · 12 份共同全对 · 71 格": "4 tools · 12 files passed by all · 71 cells",
  "1 份工作簿 · 5 个案例 · 6 个公式目标": "1 workbook · 5 cases · 6 formula targets",
  "10,000 份保单 × 3 个情景 × 25 项输出 · 750,000 个值/批次": "10,000 policies × 3 scenarios × 25 outputs · 750,000 values per batch",
  "上游 modelx": "Upstream modelx",
  "project（excel_to_act 0.1.0）": "project (excel_to_act 0.1.0)",
  "Python 单核": "Python, 1 core",
  "Python 双核": "Python, 2 cores",
  "PyO3 单核": "PyO3, 1 core",
  "PyO3 双核": "PyO3, 2 cores",
  "CPU · 单子进程": "CPU · 1 subprocess",
  "CPU · 单核": "CPU · 1 core",
  "CPU · 双核": "CPU · 2 cores",
  "Windows x64 · Intel CPU · 20 逻辑核": "Windows x64 · Intel CPU · 20 logical cores",
  "Windows · 20 逻辑核 · NVIDIA GeForce RTX 5080": "Windows · 20 logical cores · NVIDIA GeForce RTX 5080",
  "工具": "Tool",
  "工具 · 版本": "Tool · version",
  "状态": "Status",
  "最小–最大": "Min–max",
  "次数": "Runs",
  "计时观察与缺失项": "Other timing observations and missing values",
  "整份通过": "Files passed",
  "逐格通过": "Cells passed",
  "改值与恢复全对": "Edit and restore passed",
  "独立 Python 包全对": "Standalone Python packages passed",
  "正确性与代码质量对照": "Accuracy and code quality comparison",
  "首次合计（ms）": "First run total (ms)",
  "后 5 次合计中位数（ms）": "Median total, last 5 runs (ms)",
  "文件内存峰值中位数（MiB）": "Median peak memory per file (MiB)",
  "耗时与内存对照": "Time and memory comparison",
  "通过率": "Pass rate",
  "返回不符": "Mismatches",
  "无有效值": "No valid result",
  "拒绝无效文件": "Rejected invalid file",
  "合成样本正确性": "Synthetic workbook accuracy",
  "文件": "File",
  "核对 / 目标": "Checked / targets",
  "逐份测试结果": "Results by file",
  "通过 / 案例总数": "Passed / cases",
  "核对通过 / 公式目标": "Passed / formula targets",
  "错误": "Failed",
  "超时": "Timed out",
  "不支持": "Unsupported",
  "跳过": "Skipped",
  "公式求值结果": "Formula results",
  "实现 · 版本": "Implementation · version",
  "参考来源": "Reference",
  "核对值数 / 预期总数": "Checked / expected",
  "最大绝对差": "Max absolute error",
  "超容差": "Outside tolerance",
  "非有限值": "Non-finite",
  "结构错误": "Structural errors",
  "上游静态表": "Upstream snapshot",
  "独立 modelx": "Independent modelx run",
  "寿险双参考对账": "Life projection reconciliation against both references",
  "维护与独立运行": "Maintenance and standalone execution",
  "生成成功 / 本组工作簿": "Generated / workbooks",
  "维护试验结果": "Maintenance test",
  "代码生成覆盖": "Code generation coverage",
  "数据版本": "Data release",
  "测量日期": "Test date",
  "样本来源": "Source",
  "执行环境": "Host",
  "数值容差": "Tolerance",
  "计时口径": "Timing method",
  "运行依赖": "Dependencies",
  "复跑步骤与方法": "Method and reproduction steps",
  "实测汇总报告": "Benchmark report",
  "下载此版汇总数据（JSON）": "Download results (JSON)",
  "下载 #92 公开来源清单（JSON）": "Download the #92 source catalog (JSON)",
  "基准 Issue": "Benchmark issue",
  "下载逐轮测量（JSON）": "Download individual runs (JSON)",
  "原生测量及复跑验证": "Native measurements and rerun checks",
  "lifelib 署名与许可证": "lifelib credits and license",
};

const englishMethods = {
  synthetic24: {
    origin: "MIT-licensed samples from SheetGraph, Formualizer and Excel-twin. References come from Excel 16.0 or independent generators.",
    tolerance: "Relative and absolute tolerances of 1e-9. Text, booleans and error types are checked separately.",
    notes: "Each tool and file pair runs in a separate process. All six runs reopen, calculate and read the workbook, excluding process startup and imports. Times are summed over files passed by all tools. Memory shows sampled process-tree peaks per file. The common set includes multiple packages of one model and does not predict large-model performance.",
    code_method: "Ten files are checked before editing, after an edit and after restoring the input. This project reuses generated Python functions. Other tools use model APIs. Standalone packages must run without the workbook and match every target. Untested export paths are unscored.",
  },
  claims: {
    origin: "Custom fixture recalculated in desktop Excel.",
    tolerance: "Absolute tolerance of 1e-6",
    notes: "Six fresh processes per tool. Caller time includes input changes, evaluation and output collection. Only project and formulas share this timing scope. Formualizer and Pycel use their own incremental paths. End-to-end time includes launch, initialization, output writes and exit. Throughput uses five cases per run. Cold starts, edits and warm throughput are not reported separately. Peak process-tree memory includes different setup work and is not ranked.",
    code_method: "Checks cover generated function names and dependencies, reusing the same package after an input edit, then regenerating after a formula edit and checking dependencies and outputs for the same five cases. Individual maintenance results and timings were not published.",
  },
  lifelib: {
    origin: "Pinned lifelib sample, upstream snapshot and an independent run of the original modelx implementation.",
    tolerance: "Absolute and relative tolerances of 1e-12",
    notes: "CPU and CUDA process the same batch on one host. A cold start runs from process launch to complete results with the OS file cache retained. Other timings run from input handling to results. Lapse and mortality stresses are changed and restored once. Five warm runs recalculate without reusing projections. Throughput divides outputs per batch by warm time. The range uses the slowest and fastest batches. Sampled peak process-tree RAM may miss short spikes. VRAM is peak PyTorch allocation and does not apply to CPU runs.",
    code_method: "This workload compares existing projection implementations. Excel code generation and maintenance were not tested.",
  },
};


const tr = (text) => english ? (englishLabels[text] ?? text) : text;
const toolName = (row) => tr(row.name) + " · " + row.version;
const number = (value) => format.format(value);
const tool = (row) => `${row.name} · ${row.version}`;
const el = (tag, message, className) => {
  const node = document.createElement(tag);
  if (message != null) node.textContent = tr(message);
  if (className) node.className = className;
  return node;
};

let selectedGroup;

function populate(id, values, all) {
  const control = $(id);
  const options = [...new Map(values)].map(([value, label]) => new Option(tr(label), value));
  control.replaceChildren(...(all ? [new Option(tr(all), "")] : []), ...options);
}

function table(container, headings, rows, label) {
  const scroller = el("div", null, "table-scroll");
  scroller.tabIndex = 0;
  scroller.setAttribute("role", "region");
  scroller.setAttribute("aria-label", tr(label));
  const result = el("table");
  const head = result.createTHead().insertRow();
  for (const heading of headings) {
    const cell = el("th", heading);
    cell.scope = "col";
    head.append(cell);
  }
  const body = result.createTBody();
  for (const [name, ...values] of rows) {
    const row = body.insertRow();
    const label = el("th", name);
    label.scope = "row";
    row.append(label, ...values.map((value) => el("td", value, "numeric")));
  }
  scroller.append(result);
  container.replaceChildren(el("p", english ? "Scroll right for more columns." : "向右滑动表格可查看更多列。", "scroll-hint"), scroller);
}

let loopRuns;

export async function showLoops() {
  if (!loopRuns) {
    const response = await fetch("rust-loops.json");
    if (!response.ok) throw new Error("Unavailable");
    loopRuns = await response.json();
  }
  const { date, baseline, candidate, synthetic, samples, selector, environment } = loopRuns;
  const text = (zh, en) => english ? en : zh;
  const title = text("Rust 公式分组前后对照", "Rust formula grouping · before and after");
  const panel = $("loops");
  const download = el("a", text("下载逐轮测量及失败原因（JSON）", "Download all runs and failure reasons (JSON)"));
  download.href = "rust-loops.json";
  download.download = "";
  const method = el("a", "复跑步骤与方法");
  method.href = "https://github.com/ferryhe/excel_to_act/tree/main/tools/research/samples24/loops";
  const intro = el("p");
  intro.append(download, " · ", method);
  panel.replaceChildren(el("h1", title, "intro"),
    el("p", [date, baseline.slice(0, 7) + " → " + candidate.slice(0, 7), environment.cpu, environment.os,
      "Rust " + environment.rust, "Python " + environment.python].join(" · "), "summary"),
    el("p", text("仅复测 excel_to_act，原榜单不变。工作簿和万单表展示首组测量值。另列三组配对的比值中位数（新版 ÷ 基线）。超过 1.10 表示该项增加超过 10%。",
      "Only excel_to_act was retested. Rankings are unchanged. Workbook and policy tables show the first pair and the median ratio across three pairs (new ÷ baseline). A ratio over 1.10 means an increase above 10%."), "summary"), intro);

  const pair = (source, metric) => ["before", "after"].map(side => number(metric(source[side]))).join(" → ");
  function median(values) {
    values.sort((a, b) => a - b);
    const mid = Math.floor(values.length / 2);
    return values.length % 2 ? values[mid] : (values[mid - 1] + values[mid]) / 2;
  }
  const warm = run => median(run.samples_ms.slice(1));
  const ratio = (scope, key, metric) => median([...loopRuns.paired_ratios[scope][key][metric]]).toFixed(3);
  function section(heading, note, columns, rows) {
    const block = el("section", null, "panel");
    const result = el("div");
    table(result, columns, rows, heading);
    block.append(el("h2", heading), el("p", note), result);
    panel.append(block);
  }
  section(text("固定输入 · 复制公式", "Fixed inputs · copied formulas"), text(
    "每行计算行号加 10。移走原表后，每个版本独立启动 6 次，逐格核对全部通过。转换和锁定依赖的 release 编译分别计时。运行含启动和输出，复测取后 5 次中位数。",
    "Each row adds 10 to its row number. Every cell matched in six standalone launches per version without the workbook. Conversion and locked release compilation are timed separately. Runs include startup and output. Repeat time is the median of the last five."),
  [text("指标", "Metric"), text("106 行", "106 rows"), text("1,060 行", "1,060 rows")], [
    [text("计算体", "Computation bodies"), run => run.bodies],
    [text("循环", "Loops"), run => run.loops],
    [text("全部模型源码（字节）", "All model source (bytes)"), run => run.source_bytes],
    [text("静态数据（字节）", "Static data (bytes)"), run => run.static_bytes],
    [text("源码包（字节）", "Source package (bytes)"), run => run.package_bytes],
    [text("可执行文件（字节）", "Executable (bytes)"), run => run.executable_bytes],
    [text("转换（ms）", "Conversion (ms)"), run => run.convert.ms],
    [text("编译（ms）", "Compilation (ms)"), run => run.compile.ms],
    [text("首次运行（ms）", "First run (ms)"), run => run.samples_ms[0]],
    [text("复测（ms）", "Repeat (ms)"), warm],
    [text("运行峰值（MiB）", "Peak RSS (MiB)"), run => Math.max(...run.peaks_mib)],
  ].map(([label, metric]) => [label, ...[0, 1].map(i => pair(synthetic, runs => metric(runs[i])))]));

  const engines = ["project", "rust"];
  const passed = (file, key) => file[key].correct === file.targets;
  const common = (files, key) => files.filter((file, i) =>
    passed(samples.before[i], key) && passed(samples.after[i], key)).map(file => file[key]);
  section(text("23 份工作簿 · 独立运行", "23 workbooks · standalone results"), text(
    "每个目标核对 6 次。耗时取两版都全对的文件中位数，复算计进程内后 5 次调用，固定输入可能被编译器优化。共享公式样本的 14,501 个目标都已映射，Python 全对。Rust 仍缺部分范围引用及 SUM 内的数组乘法，整本未通过。",
    "Each target was checked six times. Times are medians across files passed by both versions. Repeat calls use the last five in-process runs. Compilers can optimize fixed inputs. All 14,501 shared-formula targets were mapped and matched in Python. Rust still lacks some range references and array products inside SUM, so this workbook fails."),
  [text("指标", "Metric"), "Python", "Rust"], [
    [text("整本全对（共 23 份）", "Files passed (of 23)"), (files, key) => files.filter(file => passed(file, key)).length],
    [text("正确目标（可核对 16,475 个）", "Matched targets (of 16,475 checkable)"),
      (files, key) => files.reduce((n, file) => n + (file[key].correct ?? 0), 0)],
    [text("转换（ms）", "Conversion (ms)"), (files, key) => median(common(files, key).map(run => run.convert.ms))],
    [text("首次调用（ns）", "First call (ns)"), (files, key) => median(common(files, key).map(run => run.first_ns))],
    [text("复算（ns）", "Repeat call (ns)"), (files, key) => median(common(files, key).map(run => run.warm_ns))],
    [text("运行峰值（MiB）", "Peak RSS (MiB)"), (files, key) => Math.max(...common(files, key).map(run => run.run.peak_mib))],
  ].map(([label, metric]) => [label, ...engines.map(key => pair(samples, files => metric(files, key)))])
    .concat([[text("三组比值中位数（转换 / 复算 / 内存）", "Median ratios (conversion / repeat / RSS)"),
      ...engines.map(key => ["convert", "warm", "peak"].map(metric => ratio("fixed", key, metric)).join(" / "))]]));

  const formal = loopRuns.formal_python.compared_to_baseline.paired_ratios;
  const results = [formal.saved, formal.increased].map(value => value.toFixed(3)).join(" / ");
  panel.append(el("p", text(
    `Windows 正式 Python 包另测两条已批准的合成请求。分开存储 Rust 调度后，复算耗时与基线的比值分别为 ${results}。每条核对 75 次，取后 64 次中位数。`,
    `A separate Windows test used two approved synthetic requests in the generated Python package. With Rust schedules stored separately, repeat time ratios were ${results}. Each request ran 75 times using the median of the last 64 calls.`),
  "summary"));

  section(text("万单 · 可切换序号", "10,000 policies · variable selector"), text(
    "12 个进程运行 6 轮。每轮切换 30,000 个保单情景，核对顺序和 750,000 个数值，最大绝对误差不超过 0.000001。计时含启动到写完结果，取后 5 轮中位数。修改静态表后须重新生成。",
    "Twelve processes ran six batches. Each batch checked the order of 30,000 policy scenarios and all 750,000 values within 0.000001. Times cover startup through output, using the median of the last five. Static table edits require regeneration."),
  [text("语言", "Language"), text("整批耗时（ms）", "Batch time (ms)"), text("运行峰值（MiB）", "Peak RSS (MiB)"),
    text("三组比值中位数（耗时 / 内存）", "Median ratios (time / RSS)")],
  engines.map(key => [key === "project" ? "Python" : "Rust", pair(selector, runs => warm(runs[key])),
    pair(selector, runs => runs[key].peak_mib), ratio("selector", key, "warm_ms") + " / " + ratio("selector", key, "peak_mib")]));
  document.title = title;
  panel.hidden = false;
}

function chartRow(row, measure, unit, maximum) {
  const item = el("div", null, "rank-item");
  const name = el("div", null, "rank-name");
  name.append(el("strong", row.name), el("small", `${row.version} · ${tr(row.device)}`));
  const bar = el("div", null, "bar-track");
  bar.setAttribute("aria-hidden", "true");
  const fill = el("span", null, "bar-fill");
  const range = el("span", null, "range");
  fill.style.width = `${100 * measure.median / maximum}%`;
  range.style.left = `${100 * measure.min / maximum}%`;
  range.style.width = `${100 * (measure.max - measure.min) / maximum}%`;
  bar.append(fill, range);
  const values = el("div");
  values.append(el("span", `${number(measure.median)} ${unit}`, "median"));
  if (measure.speedup != null) {
    values.append(el("span", `${number(measure.speedup)}× ${english ? "speedup" : "加速比"}`, "ratio"));
  }
  const details = el("span", `${number(measure.min)}–${number(measure.max)} ${unit} · n=${measure.samples}`, "range-value");
  details.title = `${english ? "Full precision " : "完整精度："}${measure.min} / ${measure.median} / ${measure.max} ${unit}`;
  values.append(details);
  item.append(name, bar, values);
  return item;
}

function sortMeasures(entries, metricKey) {
  const order = $("order").value;
  const direction = metrics[metricKey][2] ? -1 : 1;
  entries.sort(([left, a], [right, b]) => {
    if (order !== "name") {
      const performance = Number(b.median != null) - Number(a.median != null);
      if (performance) return performance;
      const diff = direction * (order === "reverse" ? -1 : 1) * (a.median - b.median);
      if (diff) return diff;
    }
    return tr(left.name).localeCompare(tr(right.name), document.documentElement.lang);
  });
}

function renderRankings(group, rows) {
  const key = $("metric").value;
  const [label, unit] = metrics[key].map(tr);
  $("ranking-context").textContent = `${label} · ${tr(group.workload)} · ${english ? "Baseline" : "基准"} ${tr(group.baseline)}`;
  const entries = rows.map((row) => [row, row.metrics[key] ?? { status: "unmeasured" }]);
  sortMeasures(entries, key);
  const ranked = entries.filter(([, measure]) => measure.status === "comparable");
  const observations = entries.filter(([, measure]) => measure.status !== "comparable");
  const count = (status) => entries.filter(([, measure]) => measure.status === status).length;
  const totals = english
    ? `${ranked.length} comparable · ${count("observed")} not comparable · ${count("unmeasured")} unmeasured or unpublished · ${count("na")} N/A`
    : `${ranked.length} 可比 · ${count("observed")} 不可比 · ${count("unmeasured")} 未测或未公开 · ${count("na")} 不适用`;
  const empty = english ? "No matching results. Reset the filters or choose a different workload."
    : "没有符合筛选条件的记录。可清空筛选或切换工作量。";
  $("summary").textContent = rows.length ? totals : empty;
  let keyText = english ? "Bars show medians. Orange lines show the range." : "条长为中位数，橙线为最小至最大值。";
  if (ranked.some(([, measure]) => measure.speedup != null)) {
    keyText += english ? " Speedup is baseline time divided by run time." : "加速比为基准耗时 ÷ 本路径耗时。";
  }
  $("chart-key").textContent = ranked.length ? keyText : "";
  const max = Math.max(...ranked.map(([, measure]) => measure.max));
  $("rankings").replaceChildren(...ranked.map(([row, measure]) => chartRow(row, measure, unit, max)));
  if (rows.length && !ranked.length) {
    $("rankings").append(el("p", english ? "No ranked results for this metric. Show other and missing results above." : "此指标没有可排名的记录。勾选上方选项查看观察与缺失项。"));
  }
  const details = $("observations");
  details.hidden = !$("show-observations").checked || !rows.length;
  if (details.hidden) return;
  if (!observations.length) {
    details.replaceChildren(el("p", english ? "No additional observations or missing results." : "当前筛选没有额外观察或缺失项。"));
    return;
  }
  table(details, ["工具 · 版本", "状态", english ? `Median (${unit})` : `中位数（${unit}）`, "最小–最大", "次数"],
    observations.map(([row, measure]) => [
      toolName(row), statuses[measure.status], measure.median == null ? "—" : number(measure.median),
      measure.min == null ? "—" : `${number(measure.min)}–${number(measure.max)}`,
      measure.samples ?? "—",
    ]), "计时观察与缺失项");
}

function renderComparison(group, rows) {
  const comparison = group.comparison;
  $("comparison").hidden = !comparison || !rows.length;
  if (!comparison || !rows.length) return;
  const pairs = rows.map((row) => [comparison.rows.find((old) => old.name === row.name), row]);
  $("comparison-scope").textContent = `${comparison.release} → ${$("release").value}` +
    (english ? ". All four tools use the same files and references." : "。四个工具按相同的样本与参考值核对。");
  const change = (before, after) => `${before} → ${after}`;
  const count = (value, total) => `${number(value)} / ${number(total)}`;
  table($("comparison-quality"), ["工具", "整份通过", "逐格通过", "改值与恢复全对", "独立 Python 包全对"],
    pairs.map(([old, after]) => {
      const a = old.accuracy;
      const b = after.accuracy;
      return [old.name, change(count(a.pass, a.total), count(b.pass, b.total)),
        change(count(a.formula_pass, a.formula_total), count(b.formula_pass, b.formula_total)),
        change(count(old.code.edit, 10), count(after.code.edit, 10)),
        after.code.standalone == null ? "未测" :
          change(count(old.code.standalone, a.total), count(after.code.standalone, b.total))];
    }), "正确性与代码质量对照");
  $("comparison-timing-scope").textContent = english
    ? `All four tools passed ${comparison.files} files (${number(comparison.cells)} cells) in both releases. Speedup is previous time divided by current time.`
    : `两个版本均由四工具全对的文件共 ${comparison.files} 份、${number(comparison.cells)} 格。加速比为旧版耗时除以新版耗时。`;
  const timing = (row, key) => change(number(row.before[key]), number(row.after[key])) +
    (english ? ` (${number(row.speedup[key])}×)` : `（${number(row.speedup[key])}×）`);
  table($("comparison-timing"), ["工具", "首次合计（ms）", "后 5 次合计中位数（ms）", "文件内存峰值中位数（MiB）"],
    pairs.map(([row]) => [row.name, timing(row, "first_load"), timing(row, "reload"),
      change(number(row.before.file_peak), number(row.after.file_peak))]), "耗时与内存对照");
}

function renderAccuracy(group, rows) {
  $("file-results").hidden = !rows.length || !group.details;
  if (group.details) {
    const timeout = group.details.some((file) => file.name === "shared_formula_loading.xlsx"
      && file.engines.formulas.status === "timeout");
    $("accuracy-context").textContent = english
      ? "Of 23 formula files, two lack external references and cannot pass in full. One invalid file is tested separately. The largest file has 14,501 cells." +
        (timeout ? " formulas exceeded 180 seconds on this file and returned no valid results." : "") +
        " Rows are sorted by files passed."
      : `23 份含公式，其中 2 份缺外链参考值，不能算整份通过。另测 1 份无效文件。最大样本占 14,501 格${timeout ? "，formulas 在此超过 180 秒，计入无有效值" : ""}。表格按整份通过数排列。`;
    const sorted = [...rows].sort((a, b) => b.accuracy.pass - a.accuracy.pass
      || b.accuracy.formula_pass - a.accuracy.formula_pass);
    table($("accuracy"), ["工具 · 版本", "整份通过", "逐格通过", "通过率", "返回不符", "无有效值", "拒绝无效文件"],
      sorted.map((row) => {
        const a = row.accuracy;
        return [toolName(row), number(a.pass) + " / " + a.total, number(a.formula_pass) + " / " + number(a.formula_total),
          number(100 * a.formula_pass / a.formula_total) + "%", number(a.wrong), number(a.missing), a.rejected ? "是" : "否"];
      }), "合成样本正确性");
    $("file-key").textContent = english
      ? "Cells passed · median time over the last five runs (ms) · peak working set (MiB). ★ marks timed files. An error means the run did not finish."
      : "依次显示通过格数、后 5 次耗时中位数（ms）、峰值工作集（MiB）。★ 表示计时文件。异常类型表示未完成计算。";
    table($("files"), ["文件", "核对 / 目标", ...rows.map((r) => r.name)],
      group.details.map((file) => [file.name + (file.common ? " ★" : ""), file.checked + " / " + file.targets,
        ...rows.map((r) => {
          const v = file.engines[r.name];
          return v.status ?? [number(v.correct), number(v.ms), number(v.mib)].join(" · ");
        })]), "逐份测试结果");
    return;
  }
  const isClaims = group.id === "claims";
  if (isClaims) {
    $("accuracy-context").textContent = english
      ? "All five cases are checked against native Excel on every run. Formula coverage uses six targets."
      : "逐项对照原生 Excel。公式覆盖率的分母是本样本的 6 个目标。5 个案例中，每轮都吻合才计为通过。";
    table($("accuracy"), ["工具 · 版本", "通过 / 案例总数", "核对通过 / 公式目标", "错误", "超时", "不支持", "跳过"],
      rows.map((row) => {
        const a = row.accuracy;
        return [toolName(row), `${a.pass} / ${a.total}`,
          `${a.formula_pass} / ${a.formula_total} · ${number(100 * a.formula_pass / a.formula_total)}%`,
          a.fail, a.timeout, a.unsupported, a.skipped];
      }), "公式求值结果");
    return;
  }
  $("accuracy-context").textContent = english
    ? "Both the upstream snapshot and modelx run check policies, scenarios, fields, order and values. Missing, duplicate and out-of-order entries count as structural errors."
    : "静态表与独立上游分别校验保单、情景、字段、顺序和数值。结构错误单列，包含缺失、重复或顺序不符。";
  table($("accuracy"), ["实现 · 版本", "参考来源", "核对值数 / 预期总数", "最大绝对差", "超容差", "非有限值", "结构错误"],
    rows.flatMap((row) => [["snapshot", "上游静态表"], ["upstream", "独立 modelx"]].map(([key, label]) => {
      const a = row.accuracy[key];
      return [toolName(row), label, `${number(a.values)} / ${number(a.expected)}`, a.largest_abs.toExponential(3),
        number(a.outside_tolerance), number(a.nonfinite), number(a.structural_mismatches)];
    })), "寿险双参考对账");
}

function renderEvidence(group) {
  const method = english ? englishMethods[group.id] : group;
  const version = english ? group.version.replace("合成样本", "Synthetic workbooks") : group.version;
  const note = english && group.notes.includes("Returns!J4")
    ? " This project uses Python with tracing. File 11 uses the original generator, whose error type at Returns!J4 differs from Excel. See the reproduction notes for the Excel check."
    : "";
  const list = [
    ["数据版本", version], ["测量日期", group.date], ["样本来源", method.origin],
    ["执行环境", group.host], ["数值容差", method.tolerance], ["计时口径", method.notes + note],
  ];
  if (group.runtime) {
    list.push(["运行依赖", Object.entries(group.runtime).map(([name, version]) => `${name} ${version}`).join(" · ")]);
  }
  $("metadata").replaceChildren(...list.flatMap(([label, value]) => [el("dt", label), el("dd", value)]));
  const links = [
    ["复跑步骤与方法", group.method], ["实测汇总报告", archive + group.report],
    ["下载此版汇总数据（JSON）", archive + "benchmarks.json", true],
    ["下载 #92 公开来源清单（JSON）", archive + "catalog-export.json", true],
  ];
  if (group.issue) links.splice(2, 0, ["基准 Issue", group.issue]);
  if (group.details) links.push(["下载逐轮测量（JSON）", archive + "samples24-measurements.json", true]);
  if (group.run) links.splice(3, 0, ["原生测量及复跑验证", group.run]);
  if (group.id === "lifelib") links.push(["lifelib 署名与许可证", archive + "NOTICE.txt"]);
  const items = links.map(([label, url, download]) => {
    const item = el("li");
    const link = el("a", label);
    link.href = url;
    if (download) link.download = "";
    item.append(link);
    return item;
  });
  const ul = el("ul");
  ul.append(...items);
  $("evidence-links").replaceChildren(ul);
}

function render() {
  const group = selectedGroup;
  const filters = { tool: $("tool").value, sample: $("sample").value,
    environment: $("environment").value, device: $("device").value };
  const rows = group.rows.filter((row) => (!filters.tool || tool(row) === filters.tool)
    && (!filters.sample || group.sample_class === filters.sample)
    && (!filters.environment || group.host === filters.environment)
    && (!filters.device || row.device === filters.device));
  renderRankings(group, rows);
  renderComparison(group, rows);
  $("accuracy").hidden = !rows.length;
  renderAccuracy(group, rows);
  $("code-method").textContent = (english ? englishMethods[group.id] : group).code_method;
  $("code").hidden = !rows.length || group.id === "lifelib";
  if (group.details) {
    table($("code"), ["工具 · 版本", "改值与恢复全对", "独立 Python 包全对"],
      rows.map((row) => [toolName(row), row.code.edit + " / 10",
        row.code.standalone == null ? "未测" : row.code.standalone + " / 23"]), "维护与独立运行");
  } else if (!$("code").hidden) {
    table($("code"), ["工具 · 版本", "生成成功 / 本组工作簿", "维护试验结果"],
      rows.map((row) => [toolName(row), row.code ? `${row.code.converted} / ${row.code.total}` : "不适用",
        row.code ? "公开汇总未列" : "不适用"]), "代码生成覆盖");
  }
  renderEvidence(group);
}

function selectGroup(id, metric) {
  document.title = document.querySelector("#dashboard h1").textContent;
  selectedGroup = groups.find((group) => group.id === id) ?? groups[0];
  for (const btn of $("groups").children) btn.setAttribute("aria-pressed", String(btn.value === selectedGroup.id));
  const keys = new Set(selectedGroup.rows.flatMap((row) => Object.keys(row.metrics)));
  populate("metric", Object.entries(metrics).filter(([key]) => keys.has(key)).map(([key, [label]]) => [key, label]));
  $("metric").value = metric ?? selectedGroup.primary;
  params.set("group", selectedGroup.id);
  history.replaceState(null, "", `?${params}${location.hash}`);
  render();
}

function renderControls() {
  const buttons = groups.map((group) => {
    const button = el("button");
    button.type = "button";
    button.value = group.id;
    button.append(el("strong", group.title), el("span", group.workload));
    button.addEventListener("click", () => selectGroup(group.id));
    return button;
  });
  $("groups").replaceChildren(...buttons);
  const allRows = groups.flatMap((group) => group.rows);
  populate("tool", allRows.map((row) => [tool(row), toolName(row)]), "全部工具");
  populate("sample", groups.map((group) => [group.sample_class, group.sample_class]), "全部类别");
  populate("environment", groups.map((group) => [group.host, group.host]), "全部主机");
  populate("device", allRows.map((row) => [row.device, row.device]), "全部设备");
}

export function show() {
  populate("release", releases.map((release) => [release, release]));
  $("release").value = params.get("release");
  renderControls();
  selectGroup(params.get("group"));
}

export function translate() {
  const filters = ["tool", "sample", "environment", "device"].map((id) => [id, $(id).value]);
  renderControls();
  for (const [id, value] of filters) $(id).value = value;
  selectGroup(selectedGroup.id, $("metric").value);
}

$("filters").addEventListener("change", (event) => {
  if (event.target.id === "release") load($("release").value);
  else render();
});
$("filters").addEventListener("reset", (event) => {
  event.preventDefault();
  for (const key of ["tool", "sample", "environment", "device"]) $(key).value = "";
  $("order").value = "best";
  $("metric").value = selectedGroup.primary;
  $("show-observations").checked = false;
  render();
});
$("show-observations").addEventListener("change", render);
