const $ = (id) => document.getElementById(id);
const params = new URLSearchParams(location.search);
const languageKey = "excel-benchmarks-language";
const labels = [...document.querySelectorAll("[data-en], [data-en-label]")].map((node) => {
  const property = node.dataset.enLabel ? "ariaLabel" : "textContent";
  return [node, property, node[property], node.dataset.enLabel ?? node.dataset.en];
});
const engines = ["python", "rust", "ruby"];
let data;
let failed = false;
let english;
let number;
let smallNumber;
const text = (zh, en) => english ? en : zh;
const n = (value) => value == null ? "—" : (value > 0 && value < 0.001 ? smallNumber : number).format(value);
const median = (values) => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];
const title = (key) => ({ python: "Python", rust: "Rust", ruby: text("项目 Ruby", "Project Ruby") })[key];

function element(tag, content) {
  const node = document.createElement(tag);
  node.textContent = content;
  return node;
}

function table(id, heading, headings, values) {
  const scroller = element("div", "");
  scroller.className = "table-scroll";
  scroller.tabIndex = 0;
  scroller.setAttribute("role", "region");
  scroller.setAttribute("aria-labelledby", heading);
  const grid = element("table", "");
  const head = grid.createTHead().insertRow();
  for (const label of headings) {
    const cell = element("th", label);
    cell.scope = "col";
    head.append(cell);
  }
  const body = grid.createTBody();
  for (const [label, ...cells] of values) {
    const row = body.insertRow();
    const first = element("th", label);
    first.scope = "row";
    row.append(first);
    for (const value of cells) row.insertCell().textContent = value;
  }
  scroller.append(grid);
  const hint = element("p", text("左右滑动查看更多指标。", "Swipe for more columns."));
  hint.className = "scroll-hint";
  $(id).replaceChildren(hint, scroller);
}

function render() {
  $("status").textContent = data ? "" : failed ? text("暂时无法读取实测数据。", "Could not load the measurements.") :
    text("正在加载测量数据…", "Loading measurements…");
  if (!data) return;
  const { scope, coverage, matched, selector, cuda, environment, date } = data;
  $("scope").textContent = text(
    `${n(scope.workbooks)} 份去缓存工作簿，${n(scope.targets)} 个目标，${n(scope.comparable)} 个可对账，${n(scope.missing_reference)} 个缺参考值。移走原表后，在新进程里连续六轮全部正确才计入整本通过。`,
    `${n(scope.workbooks)} cache-stripped workbooks, ${n(scope.targets)} targets, ${n(scope.comparable)} comparable and ${n(scope.missing_reference)} missing references. A full pass requires six correct calculations in a fresh process after removing the workbook.`);
  table("coverage", "coverage-title", [text("引擎", "Engine"), text("整本通过", "Full passes"),
    text("正确目标", "Correct targets"), text("转换失败", "Conversion failures"), text("编译失败", "Build failures"),
    text("运行失败", "Run failures"), text("结果不一致", "Result differences"), text("仅缺参考", "Only missing references")],
  engines.map((engine) => {
    const { correct, outcomes } = coverage[engine];
    return [title(engine), `${n(outcomes.pass)} / ${n(scope.workbooks)}`, `${n(correct)} / ${n(scope.comparable)}`,
      ...[outcomes.conversion_failed, outcomes.build_failed, outcomes.execution_failed, outcomes.execution_difference,
        outcomes.missing_reference].map(n)];
  }));
  $("matched-scope").textContent = text(`${n(matched.workbook_ids.length)} 份工作簿 · 仅比较同一批全对结果。`,
    `${n(matched.workbook_ids.length)} workbooks · compared on the same fully reconciled subset.`);
  const matchedFields = [
    ["conversion_ms", "转换（毫秒）", "Conversion (ms)"], ["conversion_peak_mib", "转换峰值内存（MiB）", "Conversion peak RSS (MiB)"],
    ["first_ms", "首次模型调用（毫秒）", "First model call (ms)"], ["repeat_ms", "重复模型调用（毫秒）", "Repeat model call (ms)"],
    ["process_ms", "六轮进程总时长（毫秒）", "Six-call process time (ms)"], ["runtime_peak_mib", "运行峰值内存（MiB）", "Runtime peak RSS (MiB)"],
    ["source_bytes", "生成源码（字节）", "Generated source (bytes)"], ["package_bytes", "生成包（字节）", "Generated package (bytes)"],
    ["compile_ms", "Cargo 编译（毫秒）", "Cargo build (ms)"], ["compile_peak_mib", "编译峰值内存（MiB）", "Build peak RSS (MiB)"],
    ["executable_bytes", "编译后程序（字节）", "Compiled executable (bytes)"],
  ];
  table("matched", "matched-title", [text("指标", "Metric"), ...engines.map(title)],
    matchedFields.map(([key, zh, en]) => [text(zh, en), ...engines.map((engine) => n(matched.metrics[engine]?.[key]))]));

  $("cuda-scope").textContent = text(
    `${cuda.versions.device} · ${n(cuda.scenario_count)} 个批准情景 · ${n(cuda.target_count)} 个目标及 ${n(cuda.formula_count)} 个公式值与原生 Excel、批准的 Python 一致。`,
    `${cuda.versions.device} · ${n(cuda.scenario_count)} approved scenarios · ${n(cuda.target_count)} targets and ${n(cuda.formula_count)} formula results reconciled with native Excel and approved Python.`);
  const [first, ...warm] = cuda.device.samples;
  const warmMedian = (key) => median(warm.map((row) => row[key]));
  const time = (seconds) => n(seconds * 1000);
  const three = data.cuda_three_arrays;
  const [firstThree, ...warmThree] = three.device.samples;
  const transfers = `${n(firstThree.host_to_device_bytes)} / ${n(firstThree.device_to_host_bytes)}`;
  const timed = `${time(firstThree.end_to_end_seconds)} / ${time(median(warmThree.map((row) => row.end_to_end_seconds)))}`;
  $("cuda-three").textContent = text(
    `另测三组等形矩形，${n(three.scenario_count)} 个批准情景的 ${n(three.target_count)} 个目标和 ${n(three.formula_count)} 个公式值均与原生 Excel 和批准的 Python 一致。每轮同步传输 ${transfers} 字节（主机到设备 / 设备到主机），首轮 / 后五轮总耗时中位数为 ${timed} 毫秒。`,
    `A separate three-array test reconciled ${n(three.target_count)} targets and ${n(three.formula_count)} formula results across ${n(three.scenario_count)} approved scenarios. Synchronized transfers were ${transfers} bytes (host to device / device to host) per run. First run / median of the last five runs: ${timed} ms.`);
  const cudaFields = [
    ["end_to_end_seconds", "批次总耗时（毫秒）", "Batch end to end (ms)"], ["cpu_compute_seconds", "CPU 分区（毫秒）", "CPU partitions (ms)"],
    ["host_to_device_seconds", "主机到设备，同步（毫秒）", "Host to device, synchronized (ms)"],
    ["device_to_host_seconds", "设备到主机，同步（毫秒）", "Device to host, synchronized (ms)"],
  ];
  table("cuda", "cuda-title", [text("阶段", "Stage"), text("CUDA 首轮", "CUDA first"), text("CUDA 后五轮中位数", "CUDA median of last five"),
    text("批准的 Python 首轮", "Approved Python first"), text("批准的 Python 后五轮中位数", "Approved Python median of last five")], [
    ...cudaFields.map(([key, zh, en]) => [text(zh, en), time(first[key]), time(warmMedian(key)),
      key === "end_to_end_seconds" ? time(cuda.python.seconds[0]) : "—",
      key === "end_to_end_seconds" ? time(median(cuda.python.seconds.slice(1))) : "—"]),
    [text("设备调用含首次 JIT，同步（毫秒）", "Device call incl. first JIT, synchronized (ms)"),
      time(first.first_kernel_call_seconds), time(warmMedian("cuda_compute_seconds")), "—", "—"],
    [text("主机到设备 / 设备到主机（字节）", "Host to device / device to host (bytes)"),
      `${n(first.host_to_device_bytes)} / ${n(first.device_to_host_bytes)}`, "—", "—", "—"],
    [text("设备分配峰值（字节）", "Peak device allocation (bytes)"), n(cuda.device.peak_device_allocated_bytes), "—", "—", "—"],
    [text("主机进程工作集峰值（MiB）", "Peak host working set (MiB)"), n(cuda.device.host_bytes / 2 ** 20), "—",
      n(cuda.python.host_bytes / 2 ** 20), "—"],
    [text("设备初始化 / 内核代码生成（毫秒）", "Device setup / lowering (ms)"),
      `${time(cuda.device.device_setup_seconds)} / ${time(cuda.device.lowering_seconds)}`, "—", "—", "—"],
    [text("显式 CPU 回退，总耗时（毫秒）", "Explicit CPU fallback end to end (ms)"), "—", "—",
      time(cuda.fallback.end_to_end_seconds), "—"],
  ]);

  table("selector", "selector-title", [text("引擎", "Engine"), text("首次（秒）", "First batch (s)"),
    text("后五轮中位数（秒）", "Median of last five (s)"), text("峰值内存（MiB）", "Peak RSS (MiB)")],
  ["python", "rust"].map((engine) => {
    const row = selector[engine];
    return [title(engine), n(row.samples_s[0]), n(median(row.samples_s.slice(1))), n(Math.max(...row.peaks_mib))];
  }));
  $("versions").textContent = `${date} · ${environment.cpu} · ${environment.system} · Python ${environment.python} · ` +
    `Rust ${environment.rust} · ${environment.ruby} · Windows Python ${cuda.versions.python} · Excel ${cuda.versions.excel} · ` +
    `PyTorch ${cuda.versions.pytorch} · CUDA ${cuda.versions.cuda_toolkit} / ${cuda.versions.driver}`;
  $("results").hidden = false;
}

function language(lang) {
  english = lang === "en";
  const locale = english ? "en" : "zh-CN";
  document.documentElement.lang = locale;
  number = new Intl.NumberFormat(locale, { maximumFractionDigits: 3 });
  smallNumber = new Intl.NumberFormat(locale, { maximumSignificantDigits: 3 });
  for (const [item, property, zh, en] of labels) item[property] = text(zh, en);
  $("home").href = `./?lang=${lang}`;
  $("history").href = `./?view=details&lang=${lang}`;
  for (const button of $("language").children) button.setAttribute("aria-pressed", String(button.value === lang));
  render();
}

let initial = params.get("lang");
if (!["zh", "en"].includes(initial)) {
  try { initial = localStorage.getItem(languageKey); } catch { /* Storage is optional. */ }
}
language(initial === "en" ? "en" : "zh");
$("language").addEventListener("click", (event) => {
  const lang = event.target.value;
  if (!lang) return;
  params.set("lang", lang);
  if (location.protocol !== "file:") history.replaceState(null, "", `?${params}`);
  try { localStorage.setItem(languageKey, lang); } catch { /* The URL stores the choice. */ }
  language(lang);
});
try {
  const response = await fetch("backend-comparison.json");
  if (!response.ok) throw new Error("Unavailable");
  data = await response.json();
} catch {
  failed = true;
}
render();
