"use strict";

const params = new URLSearchParams(location.search);
const en = params.get("lang") === "en";
const batch = params.get("view") === "batch";
const t = (zh, english) => en ? english : zh;
const find = selector => document.querySelector(selector);
const names = {
  project: "excel_to_act · Python", rust: "excel_to_act · Rust", ruby: "excel_to_act · Ruby",
  formualizer: "Formualizer", pycel: "Pycel", excel_grapher: "Excel Grapher", modelwright: "Modelwright",
  codcel: "Codcel CLI", afc: "Abacus AFC", excel: "Microsoft Excel", lifelib: "lifelib · modelx"
};
const number = n => n.toLocaleString("en-US");
const fixed = n => n.toFixed(2);
const ms = n => n.toLocaleString("en-US", {minimumFractionDigits: 2, maximumFractionDigits: 2});
const columns = batch ? [
  [t("整批耗时", "Batch") + " (ms)", r => r.seconds * 1000, ms, true],
  [t("峰值内存", "Peak") + " (MiB)", r => r.peak_mib, fixed, true],
  [t("最大绝对误差", "Max absolute error"), r => r.maximum, n => n.toExponential(2), true],
  [t("进程数", "Processes"), r => r.workers, number]
] : [
  [t("综合分", "Score"), r => r.score, fixed],
  [t("整本通过", "Passed"), r => r.accuracy.pass, (n, r) => n + "/" + r.accuracy.total],
  [t("平均准确率", "Mean accuracy"), r => r.accuracy.mean_accuracy, n => fixed(100 * n) + "%"],
  [t("独立通过", "Standalone"), r => r.code.standalone, (n, r) => n + "/" + r.accuracy.total],
  [t("转换", "Build") + " (ms)", r => r.metrics.conversion, ms, true],
  [t("复算", "Replay") + " (µs)", r => r.metrics.time, n => n.toLocaleString("en-US", {maximumFractionDigits: 4}), true],
  [t("峰值", "Peak") + " (MiB)", r => r.metrics.ram, fixed, true]
];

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
  find("#notes").textContent = batch
    ? t("仅列出全部核对通过的结果，绝对误差上限为 0.000001。耗时取后 5 轮中位数，内存取 6 轮最高值。\nExcel 和 lifelib 使用 Windows 单进程，其他工具使用 WSL 12 进程。万单成绩单独排名。",
        "Only complete runs within 0.000001 absolute error qualify. Time is the median of the last five runs, memory the peak of all six.\nExcel and lifelib use one Windows process. Other entries use 12 WSL processes. Batch results are ranked separately.")
    : t(`每份工作簿等权。整本通过、平均准确率、独立通过、复算速度、内存分别占 30、30、20、15、5 分。\nexcel_to_act 使用 ${data.date} 独立复测，其他工具沿用 ${data.reference_date} 的工作簿结果。耗时取各自独立通过集的中位数，转换含编译。`,
        `Equal workbook weights. Pass, mean accuracy, standalone pass, replay speed and memory carry 30, 30, 20, 15 and 5 points.\nexcel_to_act uses standalone runs from ${data.date}. Other workbook results are from ${data.reference_date}. Times are medians over each entry’s standalone passes. Build includes compilation.`);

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
      const x = value(a), y = value(b);
      if (x == null || y == null) return Number(x == null) - Number(y == null);
      return ascending ? x - y : y - x;
    });
    body.replaceChildren();
    sorted.forEach((row, i) => {
      const tr = body.insertRow();
      const label = document.createElement("th");
      label.scope = "row";
      const rank = document.createElement("span");
      rank.className = "rank";
      rank.textContent = value(row) == null ? "–" : i + 1;
      label.append(rank, names[row.name] || row.name);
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
