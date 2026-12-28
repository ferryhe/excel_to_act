"use strict";

const archiveConfig = document.querySelector('meta[name="dataset-archives"]');
const releases = archiveConfig.content.split(",");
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
const $ = (id) => document.getElementById(id);
const format = new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 3 });
const number = (value) => format.format(value);
const tool = (row) => `${row.name} · ${row.version}`;
const el = (tag, message, className) => {
  const node = document.createElement(tag);
  if (message != null) node.textContent = message;
  if (className) node.className = className;
  return node;
};

let groups;
let selectedGroup;
let archive;
const params = new URLSearchParams(location.search);

function populate(id, values, all) {
  const control = $(id);
  const options = [...new Map(values)].map(([value, label]) => new Option(label, value));
  control.replaceChildren(...(all ? [new Option(all, "")] : []), ...options);
}

function table(container, headings, rows, label) {
  const scroller = el("div", null, "table-scroll");
  scroller.tabIndex = 0;
  scroller.setAttribute("role", "region");
  scroller.setAttribute("aria-label", label);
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
  container.replaceChildren(el("p", "向右滑动表格可查看更多列。", "scroll-hint"), scroller);
}

function chartRow(row, measure, unit, maximum) {
  const item = el("div", null, "rank-item");
  const name = el("div", null, "rank-name");
  name.append(el("strong", row.name), el("small", `${row.version} · ${row.device}`));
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
    values.append(el("span", `${number(measure.speedup)}× 加速比`, "ratio"));
  }
  const details = el("span", `${number(measure.min)}–${number(measure.max)} ${unit} · n=${measure.samples}`, "range-value");
  details.title = `完整精度：${measure.min} / ${measure.median} / ${measure.max} ${unit}`;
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
    return left.name.localeCompare(right.name, "zh-CN");
  });
}

function renderRankings(group, rows) {
  const key = $("metric").value;
  const [label, unit] = metrics[key];
  $("ranking-context").textContent = `${label} · ${group.workload} · 基准 ${group.baseline}`;
  const entries = rows.map((row) => [row, row.metrics[key] ?? { status: "unmeasured" }]);
  sortMeasures(entries, key);
  const ranked = entries.filter(([, measure]) => measure.status === "comparable");
  const observations = entries.filter(([, measure]) => measure.status !== "comparable");
  const count = (status) => entries.filter(([, measure]) => measure.status === status).length;
  const message = rows.length
    ? `${ranked.length} 可比 · ${count("observed")} 不可比 · ${count("unmeasured")} 未测或未公开 · ${count("na")} 不适用`
    : "没有符合筛选条件的记录。可清空筛选或切换工作量。";
  $("summary").textContent = message;
  $("chart-key").textContent = ranked.length
    ? "条长为中位数，橙线为最小至最大值。" +
      (ranked.some(([, measure]) => measure.speedup != null) ? "加速比为基准耗时 ÷ 本路径耗时。" : "")
    : "";
  const max = Math.max(...ranked.map(([, measure]) => measure.max));
  $("rankings").replaceChildren(...ranked.map(([row, measure]) => chartRow(row, measure, unit, max)));
  if (rows.length && !ranked.length) {
    $("rankings").append(el("p", "此指标没有可排名的记录。勾选上方选项查看观察与缺失项。"));
  }
  const details = $("observations");
  details.hidden = !$("show-observations").checked || !rows.length;
  if (details.hidden) return;
  if (!observations.length) {
    details.replaceChildren(el("p", "当前筛选没有额外观察或缺失项。"));
    return;
  }
  table(details, ["工具 · 版本", "状态", `中位数（${unit}）`, "最小–最大", "次数"],
    observations.map(([row, measure]) => [
      tool(row), statuses[measure.status], measure.median == null ? "—" : number(measure.median),
      measure.min == null ? "—" : `${number(measure.min)}–${number(measure.max)}`,
      measure.samples ?? "—",
    ]), "计时观察与缺失项");
}

function renderComparison(group, rows) {
  const comparison = group.comparison;
  $("comparison").hidden = !comparison || !rows.length;
  if (!comparison || !rows.length) return;
  const pairs = rows.map((row) => [comparison.rows.find((old) => old.name === row.name), row]);
  $("comparison-scope").textContent = `${comparison.release} → ${$("release").value}。四个工具按相同的样本与参考值核对。`;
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
  $("comparison-timing-scope").textContent = `两个版本均由四工具全对的文件共 ${comparison.files} 份、${number(comparison.cells)} 格。加速比为旧版耗时除以新版耗时。`;
  const timing = (row, key) => change(number(row.before[key]), number(row.after[key])) +
    `（${number(row.speedup[key])}×）`;
  table($("comparison-timing"), ["工具", "首次合计（ms）", "后 5 次合计中位数（ms）", "文件内存峰值中位数（MiB）"],
    pairs.map(([row]) => [row.name, timing(row, "first_load"), timing(row, "reload"),
      change(number(row.before.file_peak), number(row.after.file_peak))]), "耗时与内存对照");
}

function renderAccuracy(group, rows) {
  $("file-results").hidden = !rows.length || !group.details;
  if (group.details) {
    const timeout = group.details.some((file) => file.name === "shared_formula_loading.xlsx"
      && file.engines.formulas.status === "timeout") ? "，formulas 在此超过 180 秒，计入无有效值" : "";
    $("accuracy-context").textContent = `23 份含公式，其中 2 份缺外链参考值，不能算整份通过。另测 1 份无效文件。最大样本占 14,501 格${timeout}。表格按整份通过数排列。`;
    const sorted = [...rows].sort((a, b) => b.accuracy.pass - a.accuracy.pass
      || b.accuracy.formula_pass - a.accuracy.formula_pass);
    table($("accuracy"), ["工具 · 版本", "整份通过", "逐格通过", "通过率", "返回不符", "无有效值", "拒绝无效文件"],
      sorted.map((row) => {
        const a = row.accuracy;
        return [tool(row), number(a.pass) + " / " + a.total, number(a.formula_pass) + " / " + number(a.formula_total),
          number(100 * a.formula_pass / a.formula_total) + "%", number(a.wrong), number(a.missing), a.rejected ? "是" : "否"];
      }), "合成样本正确性");
    table($("files"), ["文件", "核对 / 目标", ...rows.map((r) => r.name)],
      group.details.map((file) => [file.name + (file.common ? " ★" : ""), file.checked + " / " + file.targets,
        ...rows.map((r) => {
          const v = file.engines[r.name];
          return v.status ?? [number(v.correct), number(v.ms), number(v.mib)].join(" · ");
        })]), "逐份测试结果");
    return;
  }
  const isClaims = group.id === "claims";
  $("accuracy-context").textContent = isClaims
    ? "逐项对照原生 Excel。公式覆盖率的分母是本样本的 6 个目标。5 个案例中，每轮都吻合才计为通过。"
    : "静态表与独立上游分别校验保单、情景、字段、顺序和数值。结构错误单列，包含缺失、重复或顺序不符。";
  if (isClaims) {
    table($("accuracy"), ["工具 · 版本", "通过 / 案例总数", "核对通过 / 公式目标", "错误", "超时", "不支持", "跳过"],
      rows.map((row) => {
        const a = row.accuracy;
        return [tool(row), `${a.pass} / ${a.total}`,
          `${a.formula_pass} / ${a.formula_total} · ${number(100 * a.formula_pass / a.formula_total)}%`,
          a.fail, a.timeout, a.unsupported, a.skipped];
      }), "公式求值结果");
    return;
  }
  table($("accuracy"), ["实现 · 版本", "参考来源", "核对值数 / 预期总数", "最大绝对差", "超容差", "非有限值", "结构错误"],
    rows.flatMap((row) => [["snapshot", "上游静态表"], ["upstream", "独立 modelx"]].map(([key, label]) => {
      const a = row.accuracy[key];
      return [tool(row), label, `${number(a.values)} / ${number(a.expected)}`, a.largest_abs.toExponential(3),
        number(a.outside_tolerance), number(a.nonfinite), number(a.structural_mismatches)];
    })), "寿险双参考对账");
}

function renderEvidence(group) {
  const list = [
    ["数据版本", group.version], ["测量日期", group.date], ["样本来源", group.origin],
    ["执行环境", group.host], ["数值容差", group.tolerance], ["计时口径", group.notes],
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
  $("code-method").textContent = group.code_method;
  $("code").hidden = !rows.length || group.id === "lifelib";
  if (group.details) {
    table($("code"), ["工具 · 版本", "改值与恢复全对", "独立 Python 包全对"],
      rows.map((row) => [tool(row), row.code.edit + " / 10",
        row.code.standalone == null ? "未测" : row.code.standalone + " / 23"]), "维护与独立运行");
  } else if (!$("code").hidden) {
    table($("code"), ["工具 · 版本", "生成成功 / 本组工作簿", "维护试验结果"],
      rows.map((row) => [tool(row), row.code ? `${row.code.converted} / ${row.code.total}` : "不适用",
        row.code ? "公开汇总未列" : "不适用"]), "代码生成覆盖");
  }
  renderEvidence(group);
}

function selectGroup(id) {
  selectedGroup = groups.find((group) => group.id === id) ?? groups[0];
  for (const btn of $("groups").children) btn.setAttribute("aria-pressed", String(btn.value === selectedGroup.id));
  const keys = new Set(selectedGroup.rows.flatMap((row) => Object.keys(row.metrics)));
  populate("metric", Object.entries(metrics).filter(([key]) => keys.has(key)).map(([key, [label]]) => [key, label]));
  $("metric").value = selectedGroup.primary;
  params.set("group", selectedGroup.id);
  history.replaceState(null, "", `?${params}${location.hash}`);
  render();
}

async function load(release) {
  archive = `datasets/${release}/`;
  $("dashboard").hidden = true;
  $("load-status").hidden = false;
  $("load-status").textContent = "正在加载已公开的汇总数据…";
  try {
    const response = await fetch(archive + "benchmarks.json");
    if (!response.ok) throw new Error("Unavailable");
    ({ groups } = await response.json());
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
    populate("tool", allRows.map((row) => [tool(row), tool(row)]), "全部工具");
    populate("sample", groups.map((group) => [group.sample_class, group.sample_class]), "全部类别");
    populate("environment", groups.map((group) => [group.host, group.host]), "全部主机");
    populate("device", allRows.map((row) => [row.device, row.device]), "全部设备");
    params.set("release", release);
    selectGroup(params.get("group"));
    $("load-status").hidden = true;
    $("dashboard").hidden = false;
  } catch {
    $("load-status").textContent = "暂时无法读取汇总数据。请刷新页面重试。";
  }
}

populate("release", releases.map((release) => [release, release]));
const requestedRelease = params.get("release");
$("release").value = releases.includes(requestedRelease) ? requestedRelease : archiveConfig.dataset.default;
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
load($("release").value);
