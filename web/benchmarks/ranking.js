"use strict";

const params = new URLSearchParams(location.search);
const en = params.get("lang") === "en";
const batch = params.get("view") === "batch";
const t = (zh, english) => en ? english : zh;
const find = selector => document.querySelector(selector);
const names = {
  project: "excel_to_act · Python", rust: "excel_to_act · Rust", ruby: "excel_to_act · Ruby",
  hybrid: "excel_to_act · CPU + CUDA",
  formualizer: "Formualizer", pycel: "Pycel", excel_grapher: "Excel Grapher", modelwright: "Modelwright",
  codcel: "Codcel CLI", afc: "Abacus AFC", excel: "Microsoft Excel", lifelib: "lifelib · modelx"
};
const number = n => n.toLocaleString("en-US");
const fixed = n => n.toFixed(2);
const ms = n => n.toLocaleString("en-US", {minimumFractionDigits: 2, maximumFractionDigits: 2});
const replay = n => n.toLocaleString("en-US", {maximumFractionDigits: 4});
const columns = batch ? [
  [t("复跑中位数", "Repeat median") + " (ms)", r => r.seconds * 1000, ms, true],
  [t("首轮", "First run") + " (ms)", r => r.first_s * 1000, ms, true],
  [t("主机 RSS", "Host RSS") + " (MiB)", r => r.peak_mib, fixed, true],
  [t("独立显存", "GPU memory") + " (MiB)", r => r.vram_mib, fixed, true],
  [t("最大绝对误差", "Max absolute error"), r => r.maximum, n => n.toExponential(2), true],
  [t("计算进程", "Worker processes"), r => r.workers,
    (n, r) => r.name === "hybrid" ? `${n} + CUDA` : number(n)]
] : [
  [t("综合分", "Score"), r => r.score, n => n.toFixed(3)],
  [t("整本通过", "Passed"), r => r.accuracy.pass, (n, r) => n + "/" + r.accuracy.total],
  [t("平均准确率", "Mean accuracy"), r => r.accuracy.mean_accuracy, n => fixed(100 * n) + "%"],
  [t("独立通过", "Standalone"), r => r.code.standalone, (n, r) => n + "/" + r.accuracy.total],
  [t("转换", "Build") + " (ms)", r => r.metrics.conversion, ms, true],
  [t("复算", "Replay") + " (µs)", r => r.metrics.time, replay, true],
  [t("主机 RSS", "Host RSS") + " (MiB)", r => r.metrics.ram, fixed, true],
  [t("独立显存", "GPU memory") + " (MiB)", r => r.metrics.vram, fixed, true]
];

function description(row) {
  if (batch) {
    return `${row.environment} · ${row.date}`;
  }
  if (row.device) {
    const {cuda, cpu_only, mixed, failed} = row.device;
    const total = row.accuracy.total;
    return t(`GPU 通过 ${cuda}/${total} · 纯 CPU ${cpu_only}
部分上卡 ${mixed} · 失败 ${failed}`,
             `GPU passed ${cuda}/${total} · CPU-only ${cpu_only}
Partial GPU ${mixed} · Failed ${failed}`);
  }
  return "";
}

function render(data) {
  const rows = batch ? Object.entries(data.life).filter(([, r]) => r.seconds != null)
    .map(([name, r]) => ({name, ...r})) : data.rows;
  const total = data.rows[0].accuracy.total;
  find("time").textContent = t("更新于 ", "Updated ") + data.date;
  find("#summary").textContent = batch
    ? t(`${number(data.policies)} 份保单 × ${data.scenarios} 个情景 · 每轮核对 ${number(data.checked)} 个值 · ${rows.length} 项通过`,
        `${number(data.policies)} policies × ${data.scenarios} scenarios · ${number(data.checked)} values per run · ${rows.length} passed`)
    : t(`${total} 份工作簿 · ${rows.length} 种配置 · 点击列名排序`,
        `${total} workbooks · ${rows.length} configurations · Select a column to sort`);
  if (batch) {
    find("#notes").textContent = t(
      `每轮启动新进程并写出整批。只列 6 轮全部通过的配置，误差上限为 0.000001。复跑取后 5 轮中位数，内存为 6 轮峰值。
WSL 共用同一组 12 个逻辑 CPU；混合路径为 1 个 CPU 进程，每条记录由 1 个 CUDA 线程计算设备部分。Excel 和 lifelib 各用 1 个 Windows 计算进程，Excel 内部线程数未测。
显存为 ${data.life.hybrid.gpu.split(",")[0]} 保留的工作区和输入输出缓冲区，排除驱动上下文和代码。`,
      `Each run starts fresh processes and writes the full batch. All six runs must pass within 0.000001 absolute error. Repeat time is the median of the last five runs. Memory is the peak of all six.
WSL uses the same 12 logical CPUs. The hybrid run uses one CPU process and one CUDA thread per record. Excel and lifelib each use one Windows calculation process. Excel’s internal thread count was not measured.
GPU memory covers the ${data.life.hybrid.gpu.split(",")[0]} workspace and I/O buffers, excluding the driver context and code.`);
  } else {
    const hybrid = rows.find(row => row.device);
    const cpu = rows.find(row => row.name === "project");
    find("#notes").textContent = t(
      `每份工作簿等权。整本通过、平均准确率、独立通过、复算速度、内存分别占 30、30、20、15、5 分。失败仍计入 23 份。
每份工作簿在 WSL 单逻辑 CPU 下同进程调用 6 次。复算取后 5 轮中位数，转换含编译。内存按各文件主机 RSS 峰值加独立显存峰值的上界计分。显存为 CUDA 保留的缓冲，排除驱动上下文和代码。
CPU 三端实测 ${cpu.date}，CPU + CUDA 实测 ${hybrid.date}，第三方结果 ${data.reference_date}。GPU 通过须 6 轮全对且每轮设备结果参与输出。`,
      `Each workbook carries equal weight. Pass, mean accuracy, standalone pass, replay speed and memory carry 30, 30, 20, 15 and 5 points. Failures remain in the 23-workbook denominator.
Each workbook runs six calls in one process on one logical WSL CPU. Replay uses the median of the last five calls. Build includes compilation. Memory scores use the sum of host RSS and GPU peaks per workbook. GPU memory covers reserved CUDA buffers, excluding the driver context and code.
CPU runs are from ${cpu.date}, CPU + CUDA from ${hybrid.date}, third-party results from ${data.reference_date}. A GPU pass requires correct results and device contributions in all six calls.`);
    if (hybrid.paired_cpu?.direct_targets) {
      const targets = number(hybrid.paired_cpu.direct_targets);
      find("#notes").textContent += t(`本次 ${hybrid.gpu.split(",")[0]} 每轮直接计算至少 ${targets} 个目标。`,
                                       ` The ${hybrid.gpu.split(",")[0]} directly computed at least ${targets} targets in every call.`);
    }
    if (!hybrid.comparable && hybrid.paired_cpu) {
      const {repeat_us, rss_mib} = hybrid.paired_cpu;
      find("#notes").textContent += t(
        `
CPU + CUDA 属于独立环境。设备通过文件的同环境强制 CPU 对照为 ${ms(repeat_us / 1000)} ms、${fixed(rss_mib)} MiB RSS。`,
        `
CPU + CUDA ran in a separate environment. Its forced CPU control on GPU-passed workbooks measured ${ms(repeat_us / 1000)} ms and ${fixed(rss_mib)} MiB RSS.`);
    }
  }

  const head = find("thead tr");
  const first = document.createElement("th");
  first.textContent = t("排名 / 工具", "Rank / Tool");
  head.append(first);
  const body = find("tbody");
  let active;
  function sort(index) {
    const [, value, , lower] = columns[index];
    const th = head.cells[index + 1];
    const ascending = active === th ? th.getAttribute("aria-sort") !== "ascending" : !!lower;
    if (active) active.removeAttribute("aria-sort");
    active = th;
    th.setAttribute("aria-sort", ascending ? "ascending" : "descending");
    const sorted = [...rows].sort((a, b) => {
      if (a.comparable === false || b.comparable === false) {
        return Number(a.comparable === false) - Number(b.comparable === false);
      }
      const x = value(a), y = value(b);
      if (x == null || y == null) return Number(x == null) - Number(y == null);
      return ascending ? x - y : y - x;
    });
    body.replaceChildren();
    sorted.forEach((row, i) => {
      const tr = body.insertRow();
      tr.dataset.engine = row.name;
      const label = document.createElement("th");
      label.scope = "row";
      const rank = document.createElement("span");
      rank.className = "rank";
      rank.textContent = value(row) == null || row.comparable === false ? "–" : i + 1;
      label.append(rank, names[row.name] || row.name);
      const detail = description(row);
      if (detail) {
        const meta = document.createElement("small");
        meta.textContent = detail;
        label.append(meta);
      }
      tr.append(label);
      columns.forEach(([, get, format], j) => {
        const cell = tr.insertCell();
        if (!batch && j === 0) {
          const bar = document.createElement("span");
          bar.className = "bar";
          bar.style.setProperty("--score", row.score + "%");
          cell.append(bar);
        }
        cell.append(get(row) == null ? "—" : format(get(row), row));
      });
    });
  }
  columns.forEach(([title], i) => {
    const th = document.createElement("th");
    const button = document.createElement("button");
    button.textContent = title;
    button.onclick = () => sort(i);
    th.append(button);
    head.append(th);
  });
  sort(0);
}

document.documentElement.lang = t("zh-CN", "en");
find("h1").textContent = t("Excel 实测榜", "Excel benchmarks");
document.title = find("h1").textContent + " · excel_to_act";
find("#board").textContent = t("综合榜单", "Leaderboard");
find("#batch").textContent = t("万单计算", "10,000 policies");
find(batch ? "#batch" : "#board").setAttribute("aria-current", "page");
const lang = t("zh", "en");
find("#board").href = "?lang=" + lang;
find("#batch").href = "?view=batch&lang=" + lang;
find("#language").href = (batch ? "?view=batch&" : "?") + "lang=" + t("en", "zh");
find("#language").textContent = t("English", "中文");
find("#language").lang = t("en", "zh-CN");
fetch("leaderboard.json" + new URL(document.currentScript.src).search)
  .then(response => {
    if (!response.ok) throw new Error(response.statusText);
    return response.json();
  })
  .then(render)
  .catch(() => { find("#summary").textContent = t("数据加载失败，请刷新重试。", "Could not load results. Please reload."); });
