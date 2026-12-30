export { $, archive, english, format, groups, load, params, releases };

const archiveConfig = document.querySelector('meta[name="dataset-archives"]');
const releases = archiveConfig.content.split(",");

const $ = (id) => document.getElementById(id);
let english = false;
let format;
let details;
let groups;
let archive;
const params = new URLSearchParams(location.search);

// Each step is a program operation on the tested path, excluding installation.
const workflows = {
  project: ["excel_to_act", "Python", "逐格计算", "Evaluate cells",
    ["FormulaEvaluator(path)", "evaluate_cell(sheet, row, col)"],
    "打开工作簿，按工作表、行和列计算目标格。另测了生成 Python 包后独立运行。",
    "Open the workbook and evaluate each target by sheet, row and column. A separate test ran the generated Python package."],
  rust: ["excel_to_act · Rust", "Rust", "编译固定场景", "Fixed inputs",
    ["read_source", "write_project", "cargo build --release", "approved(request)"],
    "从同一份工作簿追踪公式，生成并编译 Rust 程序。综合榜使用固定输入，未支持的公式按失败计分。",
    "Trace the same workbook, generate and compile a Rust program. The composite benchmark uses fixed inputs. Unsupported formulas count as failures."],
  formualizer: ["Formualizer", "Python / Rust", "整本重算", "Recalculate all",
    ["Workbook.from_path(path)", "evaluate_all()", "get_value(sheet, row, col)"],
    "通过 Python 接口调用 Rust 内核，重算整本。独立测试用自建适配器保存公式、常量、表和日期系统，在新进程中重建模型。此方式不保留所有名称和外链。",
    "Call the Rust engine from Python. Our adapter saves formulas, constants, tables and the date system and rebuilds the model in a new process. It does not preserve all names or external references."],
  pycel: ["Pycel", "Python", "按地址计算", "Evaluate by address",
    ["ExcelCompiler(filename=path)", "evaluate(address)"],
    "按地址计算依赖。独立测试用 to_file 保存计算图，再用 from_file 加载并计算。",
    "Calculate dependencies by address. Save the graph with to_file, then reload it with from_file and calculate."],
  formulas: ["formulas", "Python", "建图后批量计算", "Calculate graph",
    ["ExcelModel().loads(path)", "finish()", "calculate()", "result[key].value"],
    "建立计算图，批量计算后按地址取值。独立测试用 to_dict 保存表达式，在新进程中用 from_dict 恢复并计算。",
    "Calculate a graph and read target cells. Save expressions with to_dict and restore the model with from_dict in a fresh process."],
  excel_grapher: ["Excel Grapher", "Python", "沿依赖逐格计算", "Follow references",
    ["create_dependency_graph", "FormulaEvaluator", "evaluate"],
    "从目标格追踪引用并逐格求值。另测了绑定输入输出、生成 Python 包并调用计算函数。",
    "Trace references and evaluate each target. A separate test bound inputs and outputs, generated a Python package and called its functions."],
  modelwright: ["Modelwright", "Python", "生成并调用模块", "Generate module",
    ["extract_workbook", "build_dependency_graph", "translate_formula_cell", "infer_generated_module_contract", "generate_python_module", "calculate"],
    "提取公式和依赖，确定输入输出，生成 Python 模块，调用 calculate 取值。",
    "Extract formulas and dependencies, identify inputs and outputs, generate a Python module and call calculate."],
  xl_translator: ["xl_translator", "Python", "生成并运行脚本", "Generate script",
    ["extract", "build_graph", "classify_functions", "emit_script", "exec"],
    "提取公式、分析引用和函数，生成并执行 Python 脚本，从 cells 读取结果。",
    "Analyze formulas, references and functions, generate and run a Python script, then read the cells dictionary."],
  codcel: ["Codcel CLI", "Rust", "生成并编译代码", "Generate and build",
    ["codcel-io.toml", "codcel generate", "cargo run"],
    "配置输入输出，用命令行生成免费版 Rust 项目，再用 Cargo 编译并运行。",
    "Configure inputs and outputs, generate a Rust project with the free CLI target, then build and run it with Cargo."],
  afc: ["Abacus AFC", "Java", "绑定后编译调用", "Bind and compile",
    ["loadSpreadsheet", "bind", "compile", "newComputation"],
    "用 Abacus Formula Compiler 将单元格绑定到 Java 方法。独立测试将编译结果保存为 JAR，在新 JVM 中加载。4 份生成成功，3 份全对。",
    "Bind cells to Java methods with Abacus Formula Compiler. Save the compiled engine as a JAR and load it in a new JVM. Four files produced JARs and three passed."],
  excel_to_code: ["excel_to_code", "Ruby", "生成并调用类", "Generate class",
    ["excel_to_ruby", "Sheet.new", "getters"],
    "将工作簿转换成 Ruby 类，创建实例，调用目标格对应的方法取值。",
    "Convert the workbook to a Ruby class, create an instance and call the methods for the target cells."],
  excel2py: ["excel2py", "Python", "启动失败", "Startup failed",
    ["excel2py.py → AttributeError (ExcelToPy.inputs)"],
    "Linux 缺少 win32com。Windows 复测时 ExcelToPy.inputs 未初始化，23 份均未生成代码。",
    "Linux lacks win32com. On Windows, ExcelToPy.inputs was uninitialized and all 23 attempts failed before code generation."],
};
let sortKey = "score";
let ascending = false;

function node(tag, text) {
  const item = document.createElement(tag);
  item.textContent = text;
  return item;
}

function renderBoard() {
  const group = groups[0];
  $("explore").href = `?view=details&release=${boardRelease}&lang=${english ? "en" : "zh"}`;
  $("tested").textContent = (english ? "Tested " : "测试日期 ") + group.date +
    (group.life_date ? " – " + group.life_date : "") +
    (boardRelease === archiveConfig.dataset.default ? "" : " · " + boardRelease);
  $("fail-head").hidden = $("raw").hidden = !group.expanded;
  $("conversion-head").hidden = !group.expanded;
  $("batch-head").hidden = $("views").hidden = !group.life;
  $("project-trials").hidden = !group.expanded;
  $("loop-report").hidden = !group.expanded;
  const cells = format.format(group.rows[0].accuracy.formula_total);
  const count = group.details.length;
  $("scope").textContent = english
    ? `${group.rows.length} engines · ${count} ${group.expanded ? "equally weighted " : ""}synthetic workbooks · ${cells} cells · No AI calls`
    : `${group.rows.length} 个项目 · ${count} 份合成工作簿${group.expanded ? "等权" : ""} · ${cells} 格 · 未调用 AI`;
  const common = group.details.filter(file => file.common);
  const targets = common.reduce((total, file) => total + file.targets, 0);
  $("timing-basis").textContent = english
    ? `Time and RAM cover only the ${common.length} files all engines passed (${targets} cells).`
    : `耗时与内存仅比较全部引擎都算对的 ${common.length} 份文件（${targets} 格）。`;
  $("samples-note").textContent = english
    ? "SheetGraph, Formualizer and Excel-twin supplied 23 formula files and one invalid file. Two lack external references and cannot pass in full. One shared-formula file accounts for 88% of checked cells. ★ marks timed files."
    : "样本来自 SheetGraph、Formualizer 和 Excel-twin，含 23 份公式文件和 1 份无效文件。2 份缺外链参考值，无法整本通过。共享公式文件占核对格数的 88%。★ 表示计时文件。";
  if (group.details.some(file => file.name === "shared_formula_loading.xlsx" && file.engines.formulas.status === "timeout")) {
    $("samples-note").textContent += english
      ? " The formulas engine timed out on that file. Its 14,501 cells count as missing."
      : " formulas 在共享公式文件上超时，该文件的 14,501 格均计为缺失。";
  }
  $("workflow-note").textContent = english
    ? "Steps count Python operations for one result, excluding installation. Only excel_to_act was also tested for export. It traced formulas, generated a Python package and ran it without the workbook."
    : "步数按取得一个结果所需的 Python 操作计算，不含安装。只有 excel_to_act 另测了独立导出，先追踪公式，再生成 Python 包，移走原表后运行核对。";
  $("versions").textContent = english
    ? "Formualizer 0.18.0, Pycel 1.0b30 and formulas 1.3.4 were the latest PyPI releases on 2026-12-28."
    : "截至 2026-12-28，Formualizer 0.18.0、Pycel 1.0b30 和 formulas 1.3.4 均为 PyPI 最新发布版。";
  $("score-note").textContent = english
    ? "Pass rates earn up to 40 points for whole files, 40 for correct cells and 10 for editing and restoring inputs. Repeat time and RAM earn 5 each, multiplied by the best value divided by the engine’s value. Export and steps are unscored."
    : "整本通过、逐格正确、改值恢复按通过率分别计 40、40、10 分。重复耗时与内存各 5 分，按最优值除以本项实测值折算。独立导出和操作步数不计分。";
  $("timing-note").textContent = english
    ? "Each run reopens, calculates and reads the workbooks. Repeat time is the median total of the last five runs. RAM is the median of per-file peaks."
    : "每轮重新打开、计算并读回工作簿。重复耗时为后五轮总耗时的中位数，内存为各文件峰值的中位数。";
  if (group.expanded) {
    $("scope").textContent = english
      ? `11 projects · 12 configurations · ${count} equally weighted workbooks · 10,000 policies × 3 scenarios · No AI calls`
      : `11 个项目 · 12 种配置 · ${count} 份合成工作簿等权 · 1 万份保单 × 3 个情景 · 未调用 AI`;
    $("scores").querySelector('[value="time"]').textContent = english ? "Recalc" : "复算耗时";
    $("scores").querySelector('[value="accuracy"]').textContent = english ? "Avg. accuracy" : "平均准确率";
    $("samples-note").textContent = english
      ? "Sources include SheetGraph, Formualizer and Excel-twin. Two files lack some external references. Only verifiable cells count toward accuracy and neither file can pass in full."
      : "样本来自 SheetGraph、Formualizer 和 Excel-twin。2 份缺少部分外链参考值，只按可核对的格子计算准确率，无法整本通过。";
    $("timing-basis").textContent = english
      ? "The score covers the 23 workbooks. Select Speed for 10k failures. Other metrics show median time per file and the highest runtime memory across its standalone passes. File sets differ. Scores compare the same file. — means unavailable."
      : "综合分按 23 份文件计算，万单耗时独立排名。其余性能只统计独立全对的文件，耗时取单份中位数，内存取复算峰值。评分时逐份对比。— 表示无数据。";
    $("samples-note").textContent += english
      ? " The separate lifelib model projects 240 months per policy. It returns 20 annual cash flows and five present values for each of three scenarios."
      : " 另测 lifelib 万单模型。逐月推演 240 个月，每份保单在三个情景下分别核对 20 年净现金流和 5 项现值。";
    const t = group.trials;
    const m = t.matched;
    if (m) $("matched").textContent = (english
      ? `New test · Median recalc time on the same ${m.files} passing files with fixed inputs`
      : `本次实测 · 两版都全对的 ${m.files} 份，固定输入下单份复算中位数`)
      + ` · Python ${m.project.toFixed(2)} µs · Rust ${m.rust.toFixed(2)} µs`;
    const average = (t.all_ms / count).toFixed(2);
    const fresh = t.previous_ms.toFixed(2);
    $("python-results").textContent = english
      ? `Earlier Windows test · Python reloading all ${count} files took ${t.all_ms} ms total (${average} ms per file), including partial results. For the ${common.length} timed files, reloading took ${fresh} ms and calling generated models took ${t.common_model_ms} ms. Across all ${t.passed} fully correct exports, the respective totals were ${t.reload_ms} and ${t.model_ms} ms. Model calls exclude conversion and import.`
      : `早期 Windows 测试 · Python 重开计算全部 ${count} 份合计 ${t.all_ms} ms，折合每份 ${average} ms，含未全对文件。早期对照的 ${common.length} 份重开合计 ${fresh} ms，调用已生成模型合计 ${t.common_model_ms} ms。扩大到独立运行全对的 ${t.passed} 份，两者分别为 ${t.reload_ms} 和 ${t.model_ms} ms。复算不含转换和模块导入。`;
    $("rust-results").textContent = english
      ? `Earlier Rust trial · Only ${t.rust_count}/${count} files passed with fixed inputs. Text operations and some functions are outside this backend’s scope. On those ${t.rust_count} files, launching a fresh process per file in WSL took ${t.rust_ms} ms total for Rust and ${t.python_ms} ms for Python. Rust builds took ${t.build_s} s separately. Startup is included, so this does not measure formula speed alone.`
      : `早期 Rust 试跑 · 固定输入下 ${t.rust_count}/${count} 份全对。当前后端只覆盖部分公式，文本拼接、MATCH 等未通过。仅这 ${t.rust_count} 份在 WSL 中逐份启动新进程，Rust 合计 ${t.rust_ms} ms，Python 合计 ${t.python_ms} ms。Rust 编译另耗 ${t.build_s} 秒。数据包含启动开销，不能据此推算纯计算加速倍数。`;
    $("analysis-results").textContent = english
      ? `Local analysis · The separate inventory and dependency scan built graphs for ${t.graphs}/${count} files. The earlier Windows test used Python to trace and calculate only the requested cells and their dependencies. Full scans are excluded. Download the results below for individual failures.`
      : `本地分析 · 单独做了工作簿清点和依赖分析，${t.graphs}/${count} 份建成依赖图。早期对照用 Python 从目标格追踪并计算相关公式，耗时不含全表扫描。各文件的失败原因见下方下载数据。`;
    $("workflow-note").textContent = english
      ? "For the 10k test, excel_to_act uses write_selector_model to generate Python or Rust. Each program reads a Results!B5 value (1–30,000) per line. The steps below refer to the composite benchmark. Steps count the program operations below, excluding installation and separate export tests. Standalone code may use libraries and generated data. Edit tests check the original, changed and restored values."
      : "万单测试用 write_selector_model 导出 Python 或 Rust，逐行输入 Results!B5 序号（1–30000）。下列操作对应综合榜。步数按下方程序操作计算，不含安装和另做的导出测试。独立运行仍可使用运行库和生成的数据。改值恢复核对原值、修改和恢复三种状态。";
    $("versions").textContent = english
      ? "Versions refer to the composite benchmark. The 10k test uses local excel_to_act changes. The archive contains the earlier four-engine runs."
      : "版本号和提交号对应综合榜。万单测试使用本地修复的 excel_to_act。历史数据保留此前的四工具对照。";
    $("score-note").textContent = english
      ? `Each file counts for 1/${count}. A full pass earns 30 points, correct cells up to 30, standalone success 20, recalc speed 15 and memory 5. For each file, standalone passes earn performance points in proportion to the best time or memory divided by their own. Other runs earn no performance points. Conversion time is unscored.`
      : `每份工作簿占 1/${count}。整本全对 30 分，正确格数占可核对格数的比例折算 30 分，独立运行全对 20 分，复算速度 15 分，内存 5 分。每份只比较独立运行全对的配置，速度和内存分别按该文件最优值除以实测值给分，其余配置该项为零。首次转换不计分。`;
    $("timing-note").textContent = english
      ? "Direct accuracy and edits use the earlier results on the same files. For Rust the compiled run also supplies accuracy. Conversion starts at process launch and includes model generation and any required compilation. Dependencies are preinstalled. Without the workbook, each model calculates six times using the same inputs. We take the median of the last five calls, excluding process startup. Peak RSS includes the runtime. Each stage has a 180 s limit. The composite benchmark uses fixed Rust inputs. The separate 10k test switches policies."
      : "整本通过率、准确率和改值沿用同批直接测试，项目 Rust 版以编译结果核对准确率。首次转换从启动进程到生成可运行模型，含必要编译，依赖已预装。移走 Excel 后，以同一输入独立计算 6 次，取后 5 次中位数，复算不含进程启动。峰值内存含运行环境。转换和复算各限时 180 秒。综合榜的 Rust 测试固定输入。万单速度榜单独测试切换保单。";
  }
  $("host").textContent = group.host;
  $("workbooks").replaceChildren(...group.details.map(file =>
    node("li", file.name + (!group.expanded && file.common ? " ★" : ""))));
  $("calls").replaceChildren(...group.rows.flatMap(row => {
    const [name, language, , , steps, zh, en] = workflows[row.name];
    const method = node("dd", group.expanded ? (english ? en : zh) : "");
    method.append(node("code", steps.join(" → ")));
    return [node("dt", name + " · " + language), method];
  }));
  renderScores();
}

function describeFailure(status) {
  const reason = {
    MOD: ["不支持 MOD 取余", "MOD unsupported"],
    INDEX: ["INDEX 动态引用失败", "Dynamic INDEX failed"],
    inputs: ["ExcelToPy.inputs 未初始化", "ExcelToPy.inputs unset"],
    build_timeout: ["编译超过 180 秒", "Compile exceeded 180 s"],
    run_timeout: ["未在 180 秒内跑完全量", "Incomplete after 180 s"],
    T4: ["公式解析失败", "Formula parse error"], T5: ["函数不支持", "Unknown function"],
    T6: ["找不到可计算的输出", "No usable output"], L10: ["文件打开失败", "Open failed"],
    NoTargets: ["未返回目标值", "No target values"], timeout: ["超过 180 秒", "180 s timeout"],
    unsupported: ["函数不支持", "Unsupported function"],
    unsupported_formula: ["公式不支持", "Unsupported formula"],
    unsupported_dependency_edge: ["依赖关系不支持", "Unsupported dependency"],
    DynamicRefError: ["动态引用未解析", "Unresolved dynamic reference"],
  }[status];
  return reason ? reason[Number(english)] : status;
}

function batchTime(seconds) {
  return seconds < 1 ? (seconds * 1000).toFixed(1) + " ms" : seconds.toFixed(2) + " s";
}

function speedRows(group, body) {
  const labels = {project: "excel_to_act · Python", excel: "Microsoft Excel", lifelib: "lifelib · modelx"};
  const metric = sortKey === "batchRam" ? "peak_mib" : "seconds";
  const rows = Object.entries(group.life).filter(([,r]) => r.seconds)
    .sort(([,a],[,b]) => a[metric] - b[metric]);
  const ranked = rows.map(([name,r], i) => [name, r, i + 1]);
  if (!ascending) ranked.reverse();
  const failed = Object.entries(group.life).filter(([,r]) => !r.seconds);
  for (const [name,r,rank] of ranked.concat(failed)) {
    const row = body.insertRow();
    row.insertCell().textContent = rank ?? "—";
    const th = node("th", labels[name] || workflows[name][0]);
    th.scope = "row";
    row.append(th);
    row.insertCell().textContent = r.seconds ? batchTime(r.seconds) : "—";
    row.insertCell().textContent = r.seconds ? format.format(Math.round(30000/r.seconds)) : "—";
    row.insertCell().textContent = r.peak_mib ? r.peak_mib.toFixed(1) + " MiB" : "—";
    const path = !workflows[name] ? (english ? "Native · Windows" : "原生 · Windows")
      : r.direct ? (english ? "Workbook" : "直接读表") : (english ? "Standalone" : "独立转换");
    row.insertCell().textContent = path + (r.workers > 1 ? " · " + r.workers + (english ? " processes" : " 进程") : "");
    const result = row.insertCell();
    result.textContent = r.seconds ? (english ? "750,000 matched" : "75 万项全对") : describeFailure(r.failure);
    if (r.partial_peak_mib) result.append(node("small", (english ? "Peak before timeout" : "超时前峰值")
      + " · " + (r.partial_peak_mib / 1024).toFixed(2) + " GiB"));
  }
}

function renderScores() {
  const group = groups[0];
  const batch = sortKey === "batch" || sortKey === "batchRam";
  $("speed-head").hidden = $("batch-note").hidden = !batch;
  $("scores").tHead.rows[0].hidden = $("timing-basis").hidden = $("standalone-note").hidden = batch;
  for (const b of $("views").children) b.setAttribute("aria-pressed", String((b.value === "batch") === batch));
  const timed = group.rows.filter(row => row.metrics.reload);
  const bestTime = Math.min(...timed.map(r => r.metrics.reload.median));
  const bestRam = Math.min(...timed.map(r => r.metrics.file_peak.median));
  const results = group.rows.map(row => {
    const a = row.accuracy;
    const pass = a.pass / a.total;
    const accuracy = group.expanded ? a.mean_accuracy : a.formula_pass / a.formula_total;
    const edit = row.code.edit;
    const time = group.expanded ? row.metrics.time : row.metrics.reload?.median;
    const ram = group.expanded ? row.metrics.ram : row.metrics.file_peak?.median;
    const score = group.expanded ? row.score
      : 40 * (pass + accuracy) + edit + 5 * bestTime / time + 5 * bestRam / ram;
    return { row, pass, accuracy, edit, time, ram, score, conversion: row.metrics.conversion,
      standalone: row.code.standalone == null ? null : row.code.standalone / a.total };
  });
  results.sort((a, b) => Number(a[sortKey] == null) - Number(b[sortKey] == null)
    || (ascending ? 1 : -1) * (a[sortKey] - b[sortKey]) || b.score - a.score);
  for (const button of $("scores").querySelectorAll("button")) {
    if (button.value === sortKey) button.parentNode.setAttribute("aria-sort", ascending ? "ascending" : "descending");
    else button.parentNode.removeAttribute("aria-sort");
  }
  const body = $("scores").tBodies[0];
  body.replaceChildren();
  if (batch) return speedRows(group, body);
  let rank = 0;
  results.forEach((result, i) => {
    const { row, score, pass, accuracy, time, ram } = result;
    const [label, language, zh, en, steps] = workflows[row.name];
    const name = group.expanded && row.name === "project" ? "excel_to_act · Python" : label;
    const a = row.accuracy;
    const tr = body.insertRow();
    function cell(value, note) {
      const td = tr.insertCell();
      td.textContent = value;
      if (note) td.append(node("small", note));
      return td;
    }
    if (!i || result[sortKey] !== results[i - 1][sortKey]) rank = i + 1;
    cell(result[sortKey] == null ? "—" : rank);
    const engine = node("th", name);
    engine.scope = "row";
    const revision = row.commit || (row.name === "project" && group.version?.match(/[a-f0-9]{7}$/)?.[0]);
    engine.append(node("small", row.version + (revision ? " · " + revision : "")));
    tr.append(engine);
    const bar = node("span", "");
    bar.style.setProperty("--score", score + "%");
    cell(score.toFixed(group.expanded ? 2 : 1)).append(bar);
    if (group.life) {
      const run = group.life[row.name];
      cell(run.seconds ? batchTime(run.seconds) : (english ? "Failed" : "未通过"),
           run.direct && run.seconds ? (english ? "Workbook" : "直接读表") : "");
    }
    cell((100 * pass).toFixed(1) + "%", `${a.pass} / ${a.total}`);
    cell((100 * accuracy).toFixed(2) + "%", group.expanded ? "" : `${format.format(a.formula_pass)} / ${format.format(a.formula_total)}`);
    const standalone = cell("");
    if (group.expanded) cell(result.conversion == null ? "—" : (result.conversion / 1000).toFixed(3) + " s");
    if (time == null) cell("—");
    else if (group.expanded) cell(time < 1000 ? time.toFixed(2) + " µs" : (time / 1000).toFixed(2) + " ms");
    else cell(time.toFixed(2) + " ms", (english ? "First " : "首次 ") + row.metrics.first_load.median.toFixed(1) + " ms");
    cell(ram == null ? "—" : ram.toFixed(1) + " MiB");
    cell(row.code.edit == null ? "—" : row.code.edit + " / 10");
    const effort = row.name === "excel2py" ? "AttributeError" : steps.length + (english ? " steps" : " 步");
    cell(english ? en : zh, language + " · " + effort);
    const count = row.code.standalone;
    const rate = (100 * count / a.total).toFixed(1) + "%";
    const fraction = `${count} / ${a.total}`;
    if (group.expanded) {
      const tag = {rust: english ? "Fixed" : "固定输入", formualizer: english ? "Adapter" : "自建适配",
        excel2py: english ? "Failed" : "启动失败"}[row.name];
      const replay = node("button", rate + " ↗");
      const title = name + (english ? " · standalone failures" : " · 独立运行未通过");
      replay.setAttribute("aria-label", title + " · " + rate);
      replay.onclick = () => {
        $("failure-title").textContent = title;
        const misses = group.details.filter(f => {
          const v = f.engines[row.name];
          return v.export_error || v.export_correct != null;
        });
        $("failed-files").replaceChildren(...misses.map(file => {
          const v = file.engines[row.name];
          const stage = v.export_stage?.startsWith("run") ? (english ? "Run" : "运行") : (english ? "Export" : "生成");
          const reason = describeFailure(v.export_error);
          const detail = reason ? stage + " · " + reason : `${v.export_correct} / ${file.targets}`;
          return node("li", file.name + " · " + detail);
        }));
        $("failures").showModal();
      };
      standalone.append(replay, node("small", tag ? tag + " · " + fraction : fraction));
      const failed = group.details.filter(f => f.targets && f.engines[row.name].correct !== f.targets);
      const button = node("button", failed.length + " ↗");
      button.setAttribute("aria-label", name + (english ? " · files not passed" : " 未全对文件"));
      button.onclick = () => {
        $("failure-title").textContent = name + (english ? " · files not passed" : " 未全对文件");
        $("failed-files").replaceChildren(...failed.map(file => {
          const v = file.engines[row.name];
          const description = describeFailure(v.status);
          const missing = file.targets - file.checked;
          const note = missing ? (english ? ` · ${missing} missing reference(s)` : ` · 缺 ${missing} 个参考值`) : "";
          return node("li", file.name + " · " + (description || `${v.correct} / ${file.checked}` + note));
        }));
        $("failures").showModal();
      };
      cell("").append(button);
    } else if (count == null) {
      standalone.textContent = english ? "Not tested" : "未测";
      standalone.className = "untested";
    } else standalone.append(rate, node("small", fraction));
  });
}

function sortBoard(event) {
  if (!event.target.closest("thead button, #views button")) return;
  const key = event.target.value;
  if (!key) return;
  ascending = key === sortKey && !event.target.closest("#views") ? !ascending : ["time", "ram", "conversion", "batch", "batchRam"].includes(key);
  if (key === "batch" || key === "batchRam") params.set("view", "batch");
  else params.delete("view");
  if (location.protocol !== "file:") history.replaceState(null, "", `?${params}${location.hash}`);
  sortKey = key;
  renderScores();
}
$("scores").addEventListener("click", sortBoard);
$("views").addEventListener("click", sortBoard);

function loadStatus(failed) {
  const status = $("load-status");
  status.dataset.failed = String(failed);
  const loading = english ? "Loading published results…" : "正在加载已公开的汇总数据…";
  const failure = english ? "Could not load the data. Refresh to try again." : "暂时无法读取汇总数据。请刷新页面重试。";
  status.textContent = failed ? failure : loading;
}

async function load(release) {
  archive = `datasets/${release}/`;
  $("dashboard").hidden = true;
  $("load-status").hidden = false;
  loadStatus(false);
  try {
    if (params.get("view") === "loops") {
      details = await import("./app.js");
      await details.showLoops();
      $("load-status").hidden = true;
      return;
    }
    const group = params.get("group") ?? "synthetic24";
    const latest = group === "synthetic24" && !params.has("release") && params.get("view") !== "details";
    const response = await fetch(latest ? "leaderboard.json" : archive + "benchmarks.json");
    if (!response.ok) throw new Error("Unavailable");
    ({ groups } = await response.json());
    if (groups[0].id === "synthetic24" && group === "synthetic24" && params.get("view") !== "details") {
      if (latest && params.get("view") === "batch") {
        sortKey = "batch";
        ascending = true;
      }
      renderBoard();
      $("board").hidden = false;
    } else {
      details = await import("./app.js");
      params.set("release", release);
      params.set("view", "details");
      details.show();
      $("explore").hidden = true;
      $("archive-footer").hidden = false;
      $("dashboard").hidden = false;
    }
    $("load-status").hidden = true;
  } catch {
    loadStatus(true);
  }
}

const staticLabels = [...document.querySelectorAll("[data-en], [data-en-label]")].map((node) => {
  const property = node.dataset.enLabel ? "ariaLabel" : node.tagName === "META" ? "content" : "textContent";
  return { node, property, zh: node[property], en: node.dataset.enLabel ?? node.dataset.en };
});

function setLanguage(lang) {
  english = lang === "en";
  const locale = english ? "en" : "zh-CN";
  document.documentElement.lang = locale;
  format = new Intl.NumberFormat(locale, { maximumFractionDigits: 3 });
  for (const { node, property, zh, en } of staticLabels) node[property] = english ? en : zh;
  for (const button of $("language").children) button.setAttribute("aria-pressed", String(button.value === lang));
  $("language").hidden = false;
  $("home").href = "?lang=" + lang;
  $("loop-report").href = "?view=loops&lang=" + lang;
  $("backends").href = "backends.html?lang=" + lang;
  if (!$("board").hidden) renderBoard();
  else if (!$("loops").hidden) details.showLoops();
  else if (!$("dashboard").hidden) details.translate();
  else loadStatus($("load-status").dataset.failed === "true");
}

const storageKey = "excel-benchmarks-language";
let initialLanguage = params.get("lang");
if (!["zh", "en"].includes(initialLanguage)) {
  try { initialLanguage = localStorage.getItem(storageKey); } catch { /* Storage is optional. */ }
}
setLanguage(initialLanguage === "en" ? "en" : "zh");
$("language").addEventListener("click", (event) => {
  const lang = event.target.value;
  if (!lang) return;
  params.set("lang", lang);
  if ($("dashboard").hidden) history.replaceState(null, "", `?${params}${location.hash}`);
  try { localStorage.setItem(storageKey, lang); } catch { /* The URL still stores the choice. */ }
  setLanguage(lang);
});

const requestedRelease = params.get("release");
const boardRelease = releases.includes(requestedRelease) ? requestedRelease : archiveConfig.dataset.default;
load(boardRelease);
