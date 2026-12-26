interface ExcelCell { input?: boolean; address: string; row: number; column: number; value: string; formula: string; names: string[] }
interface ExcelName { name: string; address: string }
interface ExcelGrid {
  sheet: string; sheets: string[]; row: number; column: number; rowCount: number; columnCount: number;
  maxRow: number; maxColumn: number; cells: ExcelCell[]; names: ExcelName[];
}
interface ExcelChoice extends ExcelName { reason?: string; input?: boolean; value?:string }
interface ExcelAdvice { answer: string; suggestions: (ExcelChoice & {formula: string})[] }

const excelPickKey = "excel-to-act.excel.outputs." + live?.project + "." + data.source.workbook_sha256;
const excelPicked = new Map<string, ExcelChoice>();
if (live?.project) {
  try {
    const choices: ExcelChoice[] = JSON.parse(sessionStorage.getItem(excelPickKey) ?? "[]");
    for (const choice of choices) excelPicked.set(choice.address,choice);
  } catch { /* The active tab can still retain output selections in memory. */ }
}
let excelGrid: ExcelGrid | undefined;
let excelActive: ExcelCell | undefined;
let excelManualFocus: ExcelCell | undefined;
let excelPreferredName = "";
let excelQuery = "", excelSearchError = "", excelPrompt = "";
let excelGridError = "", excelGridBusy = false, excelGridRequest = 0;
let excelAdvice: ExcelAdvice | undefined, excelAdviceError = "", excelAdviceBusy = false;

function canBrowseExcel() {
  return !!live?.project && data.origin === "native";
}
function excelSelections(): string[] {
  return [...excelPicked.values()].filter(i=>!i.input).map(item => item.name || item.address);
}
function excelInputs() {
  return [...excelPicked.values()].filter(i=>i.input).map(i=>i.address);
}
function setExcelChoice(choice: ExcelChoice, use: boolean) {
  if (use && choice.input && excelInputs().length >= 64) return tell(t("请选择 1 至 64 个可变字段。"));
  if (use) excelPicked.set(choice.address, choice);
  else excelPicked.delete(choice.address);
  updateExcelChoices();
}
function updateExcelChoices() {
  try { sessionStorage.setItem(excelPickKey, JSON.stringify([...excelPicked.values()])); }
  catch { /* Keep the current tab's in-memory selections. */ }
  paintExcelInspector();
  paintExcelSelections();
  syncExcelAdviceChecks();
  $("excel-grid")?.querySelectorAll<HTMLButtonElement>("[data-excel-cell]").forEach(cell => {
    cell.classList.toggle("chosen", excelPicked.has(cell.dataset.excelCell));
  });
}
let excelRole="";
let pendingExcelTarget="";
function openExcelView(role="", target="") {
  if (!canBrowseExcel()) return;
  excelManualFocus=undefined;
  excelRole=role;
  const draft=live.matrix;
  pendingExcelTarget=target || (role==="inputs" ? excelInputs()[0] || draft?.inputs?.find(i=>i.enabled)?.address || ""
    : role==="outputs" ? outputScope().outputs[0] || live.replay?.outputs?.[0] || "" : "");
  excelQuery="";
  excelSearchError="";
  const url = new URL(location.href);
  for (const name of ["manifest","fingerprint","version","matrixRevision","key"]) url.searchParams.delete(name);
  url.searchParams.set("project", live.project);
  url.searchParams.set("stage", "3");
  url.searchParams.set("view", "excel");
  if (url.href !== location.href) history.pushState(null,"",url);
  show(2,"excel");
  workspace?.home();
  window.scrollTo(0,0);
  $("excel-title").focus({preventScroll:true});
}
function leaveExcelUrl(next: Section | number) {
  const url = new URL(location.href);
  if (url.searchParams.get("view") !== "excel") return;
  for (const name of ["view","manifest","fingerprint","version","matrixRevision","key"]) url.searchParams.delete(name);
  if (typeof next === "number") url.searchParams.set("stage", String(stageReport(next).stage));
  else url.searchParams.delete("stage");
  history.replaceState(null,"",url);
}
window.addEventListener("popstate", () => {
  if (!canBrowseExcel()) return;
  const params = new URLSearchParams(location.search);
  if (params.has("view") && (params.get("stage")==="3" || boundStudioLink(params))) openStudioLink(params,2);
  else if (excelView) show(2);
});

function excelColumnName(column: number): string {
  let name = "";
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name;
  return name;
}
function excelPoint(address: string, fallback = excelGrid?.sheet) {
  const match = address.trim().match(/^(?:(.+)!)?\$?([A-Z]{1,3})\$?([1-9]\d*)$/i);
  if (!match) return;
  const input = match[1] || fallback;
  const sheet = excelGrid?.sheets.find(s => s.toLowerCase() === input?.toLowerCase())
    ?? excelGrid?.sheets.find(s => s.toLowerCase() === input?.replace(/^'|'$/g,"").replaceAll("''","'").toLowerCase());
  const column = [...match[2].toUpperCase()].reduce((n,c) => n * 26 + c.charCodeAt(0) - 64, 0), row = Number(match[3]);
  if (sheet && row <= 1048576 && column <= 16384) return {sheet, row, column};
}
function excelAt(row: number, column: number) {
  return excelGrid.cells.find(cell => cell.row === row && cell.column === column) ?? {
    address: excelGrid.sheet + "!" + excelColumnName(column) + row, row, column, value: "", formula: "", names: []
  };
}
function revealExcelCell(button: HTMLButtonElement) {
  const scroller = $("excel-grid"), viewport = scroller.getBoundingClientRect(), cell = button.getBoundingClientRect();
  const left = viewport.left + 42, top = viewport.top + 20;
  scroller.scrollLeft += cell.left < left ? cell.left - left : Math.max(0,cell.right - viewport.right);
  scroller.scrollTop += cell.top < top ? cell.top - top : Math.max(0,cell.bottom - viewport.bottom);
}
function focusExcelCell(cell: ExcelCell, name = "", keyboard = false) {
  excelActive = cell;
  excelPreferredName = cell.names.includes(name) ? name : "";
  $("excel-grid")?.querySelectorAll<HTMLButtonElement>("[data-excel-cell]").forEach(button => {
    const active = button.dataset.excelCell === cell.address;
    button.tabIndex = active ? 0 : -1;
    button.setAttribute("aria-pressed", String(active));
    if (active && keyboard) button.focus({preventScroll:true});
    if (active) revealExcelCell(button);
  });
  paintExcelInspector();
}
async function loadExcelGrid(sheet?: string, row?: number, column?: number, target?: {row:number;column:number;name?:string}) {
  const request = ++excelGridRequest;
  excelGridBusy = true;
  excelGridError = "";
  if (excelView) paintExcelGrid();
  try {
    const grid = await api<ExcelGrid>("/api/excel", {...liveBinding(), op:"grid", sheet, row, column});
    if (request !== excelGridRequest) return;
    if (excelView && grid.sheet !== excelGrid?.sheet) $("excel-grid").scrollTo(0,0);
    excelGrid = grid;
    if (target) {
      excelActive = excelAt(target.row, target.column);
      excelPreferredName = excelActive.names.includes(target.name) ? target.name : "";
    } else {
      excelActive = grid.cells[0] || excelAt(grid.row,grid.column);
      excelPreferredName = "";
    }
  } catch (error) {
    if (request !== excelGridRequest) return;
    excelGridError = (error as Error).message;
  } finally {
    if (request === excelGridRequest) {
      excelGridBusy = false;
      if (excelView) {
        paintExcelGrid();
        paintExcelNames();
        paintExcelSelections();
        paintExcelAdvice();
        if (target && !excelGridError) focusExcelCell(excelActive, excelPreferredName);
        if (!excelGridError) focusDefinition();
      }
    }
  }
}
function focusDefinition() {
  if (!pendingExcelTarget || !excelGrid || excelGridBusy) return;
  const target=pendingExcelTarget;
  pendingExcelTarget="";
  locateExcel(target);
}
function locateExcel(query: string) {
  const name = excelGrid?.names.find(item => item.name.toLowerCase() === query.toLowerCase());
  const target = excelPoint(name?.address || query);
  excelSearchError = target ? "" : t("找不到此名称或单元格。请使用 Excel 定义名称、A1 或 工作表!A1。","Name or cell not found. Enter a defined name, A1, or Sheet!A1.");
  if (!target) { paintExcelNames(); return; }
  $<HTMLDetailsElement>("excel-names-details").open = false;
  void goToExcelCell(name || {...target, address:query, name:""});
}
async function goToExcelCell(choice: ExcelChoice) {
  const point = excelPoint(choice.address);
  if (!point) return;
  const {sheet,row,column} = point;
  const grid = excelGrid;
  excelSearchError = "";
  paintExcelNames();
  if (sheet === grid.sheet && row >= grid.row && row < grid.row + grid.rowCount &&
      column >= grid.column && column < grid.column + grid.columnCount) {
    focusExcelCell(excelAt(row,column),choice.name);
    return;
  }
  const rowStart = Math.floor((row - 1) / grid.rowCount) * grid.rowCount + 1;
  const columnStart = Math.floor((column - 1) / grid.columnCount) * grid.columnCount + 1;
  await loadExcelGrid(sheet,rowStart,columnStart,{row,column,name:choice.name});
}

function excelCellButton(cell: ExcelCell) {
  const value = cell.value || (cell.formula ? "ƒx" : "");
  return `<button type="button" data-excel-cell="${esc(cell.address)}" data-row="${cell.row}" data-column="${cell.column}"
    class="${cell.formula ? cell.names.length ? "named-formula" : "formula-cell" : ""} ${excelPicked.has(cell.address)?"chosen":""}"
    aria-pressed="${cell.address === excelActive?.address}" tabindex="${cell.address === excelActive?.address ? 0 : -1}"
    aria-label="${esc(cell.address + (value ? " · " + value : ""))}"
    title="${esc([cell.address, ...cell.names, cell.formula || value].filter(Boolean).join(" · "))}">${esc(value || "\u00a0")}</button>`;
}
function paintExcelGrid() {
  const container = $("excel-grid"), picker = $<HTMLSelectElement>("excel-sheet");
  if (!container || !picker) return;
  const grid = excelGrid;
  picker.disabled = excelGridBusy || !grid;
  picker.innerHTML = (grid?.sheets ?? []).map(s => `<option ${s === grid.sheet ? "selected" : ""} value="${esc(s)}">${esc(s)}</option>`).join("");
  $<HTMLInputElement>("excel-find-input").disabled = !grid || excelGridBusy;
  $<HTMLButtonElement>("excel-find-button").disabled = !grid || excelGridBusy;
  $<HTMLButtonElement>("excel-suggest-button").disabled = !grid || excelAdviceBusy;
  const panel = $("excel-grid-status");
  panel.textContent = excelGridBusy ? t("正在读取工作簿…", "Reading workbook…") : trStatus(excelGridError);
  $("excel-retry").hidden = !excelGridError || excelGridBusy;
  const rows = grid ? Array.from({length:grid.rowCount},(_,i) => grid.row + i) : [];
  const columns = grid ? Array.from({length:grid.columnCount},(_,i) => grid.column + i) : [];
  for (const [id, enabled] of [
    ["rows-back", grid?.row > 1], ["rows-next", grid?.row + grid?.rowCount <= grid?.maxRow],
    ["cols-back", grid?.column > 1], ["cols-next", grid?.column + grid?.columnCount <= grid?.maxColumn],
  ] as const) $<HTMLButtonElement>("excel-" + id).disabled = excelGridBusy || !enabled;
  $("excel-range").textContent = grid ? `${excelColumnName(grid.column)}${grid.row}:${excelColumnName(columns.at(-1))}${rows.at(-1)}` : "";
  if (!grid) { container.innerHTML = ""; return; }
  container.innerHTML=excelTable(grid,excelCellButton);
  const active = container.querySelector<HTMLButtonElement>('[data-excel-cell][aria-pressed="true"]');
  if (active) revealExcelCell(active);
  paintExcelInspector();
}
function excelTable(grid:ExcelGrid, cellMarkup:(cell:ExcelCell)=>string) {
  const rows=Array.from({length:grid.rowCount},(_,i)=>grid.row+i);
  const columns=Array.from({length:grid.columnCount},(_,i)=>grid.column+i);
  const cells = new Map(grid.cells.map(cell => [cell.row * 16385 + cell.column, cell]));
  const head = "<thead><tr><th></th>"+columns.map(column => `<th scope="col">${excelColumnName(column)}</th>`).join("")+"</tr></thead>";
  return `<table aria-label="${esc(t("工作表单元格", "Worksheet cells"))}">${head}<tbody>${rows.map(row =>
    `<tr><th scope="row">${row}</th>${columns.map(column => {
      const cell = cells.get(row * 16385 + column) || {
        address:grid.sheet + "!" + excelColumnName(column) + row,row,column,value:"",formula:"",names:[]
      };
      return `<td>${cellMarkup(cell)}</td>`;
    }).join("")}</tr>`).join("")}</tbody></table>`;
}

async function previewExcel(panel:HTMLElement,tab:WorkspaceTab) {
  panel.innerHTML=`<div class="bar"><label><span></span> <select></select></label>
    <button type="button" data-sheet-page="-1"></button>
    <button type="button" data-sheet-page="1"></button>
    ${button("打开 Excel 选择工具","workspace-editor","excel")}</div>
    <div class="excel-grid"></div><p role="status"></p>`;
  const picker=panel.querySelector("select"), contents=panel.querySelector<HTMLElement>(".excel-grid");
  const status=panel.querySelector("p");
  const pageButtons=[...panel.querySelectorAll<HTMLButtonElement>("[data-sheet-page]")];
  const editor=panel.querySelector('[data-action="workspace-editor"]');
  tab.localize=()=>{
    picker.previousElementSibling.textContent=t("工作表","Worksheet");
    pageButtons[0].textContent=t("上一页","Previous");
    pageButtons[1].textContent=t("下一页","Next");
    editor.textContent=t("打开 Excel 选择工具","Open Excel selection tools");
    contents.querySelector("table")?.setAttribute("aria-label",t("工作表单元格","Worksheet cells"));
    if (picker.disabled) status.textContent=t("正在读取工作簿…","Reading workbook…");
  };
  tab.localize();
  let grid:ExcelGrid;
  const [sourceSheet,sourceRow,sourceColumn]=tab.artifact.key?JSON.parse(tab.artifact.key) as [string,number,number]:[];
  async function load(sheet?:string,row=1,column=1) {
    picker.disabled=true;
    pageButtons.forEach(b=>b.disabled=true);
    status.textContent=t("正在读取工作簿…","Reading workbook…");
    try {
      grid=await api<ExcelGrid>("/api/excel",{...liveBinding(),op:"grid",sheet,row,column});
      if (!panel.isConnected) return;
      tab.selected=grid.sheet;
      tab.scroll=grid.row;
      picker.replaceChildren(...grid.sheets.map(name=>new Option(name,name,false,name===grid.sheet)));
      contents.innerHTML=excelTable(grid,cell=>`<span title="${esc([cell.address,cell.formula].filter(Boolean).join(" · "))}">${esc(cell.value || cell.formula || "")}</span>`);
      status.textContent=`${grid.sheet} · ${grid.row}–${grid.row+grid.rowCount-1}`;
      pageButtons[0].disabled=grid.row===1;
      pageButtons[1].disabled=grid.row+grid.rowCount>grid.maxRow;
    } catch (error) { status.textContent=trStatus(error.message); }
    finally { picker.disabled=false; }
  }
  picker.onchange=()=>void load(picker.value);
  pageButtons.forEach(b=>b.onclick=()=>void load(grid.sheet,Math.max(1,grid.row+Number(b.dataset.sheetPage)*grid.rowCount),grid.column));
  await load(tab.selected||sourceSheet,tab.scroll||sourceRow||1,sourceColumn||1);
}
function paintExcelInspector() {
  const detail = $("excel-inspector"), cell = excelActive;
  if (!detail) return;
  if (!cell) { detail.innerHTML = `<p class="muted">${t("点选单元格以查看明细。", "Select a cell to inspect it.")}</p>`; return; }
  const selected = excelPicked.get(cell.address);
  const gap=excelRole==="mapping" && mappingPreview?.items.find(i=>i.address===cell.address);
  const name = selected?.name ?? (excelPreferredName || cell.names[0] || "");
  const cellType = cell.formula ? (cell.names.length ? t("命名公式输出","Named formula output") : t("公式单元格","Formula cell"))
    : cell.input ? t("源输入","Source input") : cell.value ? t("只读","Read only") : t("空白单元格","Blank cell");
  detail.innerHTML = `<div class="row"><h3>${esc(cell.address)}</h3>${tag(cellType,cell.formula ? "good" : "")}
    ${cell.names.map(n=>tag(n)).join("")}</div>
    <dl><dt>${t("上次保存值","Last saved value")}</dt><dd>${esc(cell.value || "—")}</dd>
    ${cell.formula ? `<dt>${t("源公式","Source formula")}</dt><dd><code>${esc(cell.formula)}</code></dd>` : ""}</dl>
    ${cell.formula && cell.names.length ? `<label>${t("输出引用","Output reference")}<select id="excel-output-ref">
      ${[...cell.names,""].map(n=>`<option value="${esc(n)}" ${n===name?"selected":""}>${esc(n||cell.address)}</option>`).join("")}</select></label>`:""}
    ${gap ? button(t("返回修复预览","Back to repair preview"),"mapping-check",gap.name,"primary")
      : excelRole==="mapping" && live.matrix?.hasMappingTrace ? button(t("检查并修复映射","Check and repair mappings"),"mapping-check","","primary")
      : cell.formula ? `<button type="button" id="excel-choose-cell" class="${selected?"":"primary"}">${selected ?
      t("移出已选输出", "Remove from selected outputs") : t("加入已选输出", "Add to selected outputs")}</button>`
      : cell.input ? `<button type="button" id="excel-choose-cell" class="primary">${selected ?
        t("移出已选输入","Remove input") : t("选为输入","Select as input")}</button>` : ""}`;
  const add=$("excel-choose-cell");
  const ref=$<HTMLSelectElement>("excel-output-ref");
  if (ref && selected) ref.onchange=()=>setExcelChoice({...selected,name:ref.value},true);
  if (add) add.onclick=() => {
    setExcelChoice({address:cell.address,name:ref?.value??name,input:cell.input,value:cell.value}, !selected);
    $("excel-choose-cell")?.focus({preventScroll:true});
  };
}
function paintExcelNames() {
  const grid = excelGrid, panel = $("excel-names");
  if (!panel) return;
  $("excel-find-error").textContent = excelSearchError;
  if (!grid) { panel.innerHTML = ""; return; }
  const query = excelQuery.toLowerCase().trim();
  const matching = grid.names.filter(item => !query || item.name.toLowerCase().includes(query) || item.address.toLowerCase().includes(query));
  const visible = matching.slice(0,25);
  panel.innerHTML = `<div class="excel-name-list">${visible.map((item,index) =>
    `<button type="button" data-excel-name="${index}"><b>${esc(item.name)}</b> <small>${esc(item.address)}</small></button>`).join("") ||
    `<p class="muted">${t("没有匹配的定义名称。", "No matching defined names.")}</p>`}</div>
    ${matching.length > visible.length ? `<small>${t("显示前 25 个名称，可搜索缩小范围。","Showing the first 25 names. Search to narrow the list.")}</small>` : ""}`;
  panel.onclick = e => {
    const button = (e.target as Element).closest<HTMLButtonElement>("[data-excel-name]");
    if (button) void goToExcelCell(visible[Number(button.dataset.excelName)]);
  };
  $("excel-names-count").textContent = " · " + matching.length;
}
function paintExcelSelections() {
  const panel = $("excel-selected");
  if (!panel) return;
  const choices = [...excelPicked.values()];
  const inputs = choices.filter(c=>c.input), outputs = choices.filter(c=>!c.input);
  const draft=live.matrix?.revision && !live.matrix.published ? live.matrix : undefined;
  const boundary = live.actions.find(action => action.id === "step3-input"), ready = !!boundary && !boundary.disabledReason;
  const list = (rows:ExcelChoice[],title:string) => `<h3>${title} · ${rows.length}</h3>
    ${rows.length ? `<ul class="excel-choice-list">${rows.map(choice =>
      `<li><button type="button" class="link" data-excel-selected="${choices.indexOf(choice)}">${esc(choice.name || choice.address)}</button>
        <small>${choice.name ? esc(choice.address) : ""}${choice.input?" · "+esc(choice.value):""}</small>
        <button type="button" class="link" data-excel-remove="${choices.indexOf(choice)}" aria-label="${esc(t("移除 ", "Remove ") + (choice.name || choice.address))}">×</button></li>`).join("")}</ul>` : ""}`;
  panel.innerHTML=`<h2>${t("已选字段","Selected fields")} · ${choices.length}</h2>
    <div class="row">${draft?`<button class="link" id="excel-load-draft" ${excelGrid?"":"disabled"}>${draft.submitted?t(`载入矩阵 R${draft.submitted}`,`Load matrix R${draft.submitted}`):t("载入当前草稿","Load current draft")}</button>`:""}
    ${choices.length?`<button class="link" id="excel-clear">${t("清空选择","Clear picks")}</button>`:""}</div>
    ${list(inputs,t("输入","Inputs"))}${list(outputs,t("输出","Outputs"))}
    ${!choices.length?`<p class="muted">${t("点选原始值作为输入，点选公式作为输出。","Pick source values as inputs and formulas as outputs.")}</p>`:""}
    ${ready ? "" : `<p class="muted">${esc(t(boundary?.disabledReason || ""))}</p>`}
    <button type="button" id="excel-use-matrix" ${outputs.length && ready && !jobBusy ? "" : "disabled"}>${t("生成情景草稿","Generate scenario draft")}</button>
    ${outputs.length?`<button type="button" class="link" id="excel-use-boundary" ${ready && !jobBusy?"":"disabled"}>${t("仅用基线…","Baseline only…")}</button>`:""}`;
  $<HTMLButtonElement>("excel-auto").disabled = !ready || jobBusy;
  panel.onclick = e => {
    const action = (e.target as Element).closest<HTMLButtonElement>("button");
    if (!action) return;
    if (action.id==="excel-clear") {
      excelPicked.clear();
      updateExcelChoices();
    } else if (action.id==="excel-load-draft" && draft && excelGrid) {
      const named=draft.outputs.map(n=>n.includes("!")?{address:n,name:""}:excelGrid.names.find(i=>i.name===n));
      if (named.some(i=>!i)) return tell(t("请核对输出名称。","Check the output names."));
      if (choices.length && !confirm(t("用当前草稿替换已选字段？","Replace these picks with the current draft?"))) return;
      excelPicked.clear();
      for (const item of named) excelPicked.set(item.address,item);
      for (const i of draft.inputs) if (i.enabled)
        excelPicked.set(i.address,{input:true,address:i.address,name:i.name,value:String(i.base)});
      updateExcelChoices();
    } else if (Object.hasOwn(action.dataset,"excelSelected")) void goToExcelCell(choices[Number(action.dataset.excelSelected)]);
    else if (Object.hasOwn(action.dataset,"excelRemove")) setExcelChoice(choices[Number(action.dataset.excelRemove)],false);
    else if (!jobBusy && (action.id === "excel-use-matrix" || action.id === "excel-use-boundary")) {
      setBaselineMode(action.id==="excel-use-boundary");
      show(2);
      window.scrollTo(0,0);
      if (action.id === "excel-use-matrix") promptMatrixOutputs(excelSelections());
      else baselineAction(true);
    }
  };
}
function syncExcelAdviceChecks() {
  $("excel-advice")?.querySelectorAll<HTMLInputElement>("[data-excel-advice-check]").forEach(input => {
    input.checked = excelPicked.has(input.value);
  });
}
function paintExcelAdvice() {
  const panel = $("excel-advice");
  if (!panel) return;
  const choices = excelAdvice?.suggestions || [];
  const rows = `<ul class="excel-advice-list">${choices.map((choice,i) =>
    `<li><label><input type="checkbox" data-excel-advice-check="${i}" value="${esc(choice.address)}" ${excelPicked.has(choice.address)?"checked":""}>
      ${esc(choice.name || choice.address)}</label>
      <button type="button" class="link" data-excel-advice-locate="${i}">${esc(choice.address)}</button>
      <p>${feedback(choice.reason)}</p></li>`).join("")}</ul>`;
  panel.innerHTML = `<p class="excel-advice-status" role="status">${esc(excelAdviceBusy ? t("Codex 正在查看候选输出…","Codex is reviewing candidate outputs…") : trStatus(excelAdviceError))}</p>
    ${excelAdvice ? `<div class="excel-codex-result"><h3>${t("Codex 建议","Codex suggestions")} · ${excelAdvice.suggestions.length}</h3>
      ${rows}
      ${excelAdvice.answer ? `<p class="matrix-note">${feedback(excelAdvice.answer)}</p>` : ""}</div>` : ""}`;
  $<HTMLButtonElement>("excel-suggest-button").disabled = !excelGrid || excelAdviceBusy;
  panel.onchange = e => {
    const box = (e.target as Element).closest<HTMLInputElement>("[data-excel-advice-check]");
    if (box) setExcelChoice(choices[Number(box.dataset.excelAdviceCheck)], box.checked);
  };
  panel.onclick = e => {
    const button = (e.target as Element).closest<HTMLButtonElement>("[data-excel-advice-locate]");
    if (button) void goToExcelCell(choices[Number(button.dataset.excelAdviceLocate)]);
  };
}
async function askForExcelAdvice() {
  if (excelAdviceBusy || !excelGrid) return;
  excelAdviceBusy = true;
  excelAdviceError = "";
  paintExcelAdvice();
  try {
    const {sheet,row,column} = excelGrid;
    excelAdvice = await api<ExcelAdvice>("/api/excel", {
      ...liveBinding(),op:"suggest",sheet,row,column,active:excelManualFocus===excelActive?excelActive?.address:undefined,message:excelPrompt,locale:studioLocale
    });
  } catch (error) {
    excelAdviceError = (error as Error).message;
  } finally {
    excelAdviceBusy = false;
    if (excelView) paintExcelAdvice();
  }
}
function renderExcel() {
  const title=excelRole==="mapping"?t("核对映射来源","Inspect mapping source"):excelRole==="inputs"?t("定义输入","Define inputs"):excelRole==="outputs"?t("定义输出","Define outputs"):t("选择输入和输出","Select inputs and outputs");
  $("main").innerHTML = `<div class="heading"><div><h1 id="excel-title" tabindex="-1">3 · ${title}</h1>
    <p>${esc(data.title)} · ${t("显示上次保存的值和源公式。","Shows the last saved values and source formulas.")}</p></div>
    ${button(t("返回第 3 步","Back to Stage 3"),"excel-back")}</div>
    <div class="excel-workspace">
      <section class="panel excel-sheet-panel"><div class="excel-toolbar">
        <label>${t("工作表","Worksheet")}<select id="excel-sheet"></select></label>
        <form id="excel-find"><label>${t("定位到定义名称或地址","Go to a defined name or address")}<input id="excel-find-input" type="search"
          placeholder="${esc(t("例如 GP 或 Premium!J1","For example, GP or Premium!J1"))}" value="${esc(excelQuery)}"></label>
          <button id="excel-find-button" type="submit">${t("定位","Go")}</button></form></div>
        <p id="excel-find-error" role="status"></p>
        <details id="excel-names-details" class="excel-names"><summary>${t("Excel 定义名称","Excel defined names")}<span id="excel-names-count"></span></summary><div id="excel-names"></div></details>
        <div class="excel-toolbar excel-pager">
          <div class="row"><button type="button" id="excel-rows-back">${t("上页行","Previous rows")}</button>
            <button type="button" id="excel-rows-next">${t("下页行","Next rows")}</button>
            <button type="button" id="excel-cols-back">${t("前一组列","Previous columns")}</button>
            <button type="button" id="excel-cols-next">${t("后一组列","Next columns")}</button></div>
          <span id="excel-range" class="mono" aria-live="polite"></span>
        </div>
        <div class="row excel-feedback"><p id="excel-grid-status" role="status"></p><button type="button" id="excel-retry" hidden>${t("重试","Retry")}</button></div>
        <div id="excel-inspector" class="excel-inspector"></div><div id="excel-grid" class="excel-grid"></div>
      </section>
      <div class="stack excel-side">
        <section class="panel pad"><h2>${t("让 Codex 帮我选","Ask Codex")}</h2>
          <form id="excel-suggest"><label>${t("要验证的模型结果（可选）","Model results to validate (optional)")}
            <textarea id="excel-target" rows="3" maxlength="2000" placeholder="${esc(t("例如：找出保费和现值结果","For example, find premium and present value outputs"))}">${esc(excelPrompt)}</textarea></label>
            <button type="button" class="primary" id="excel-auto">${t("AI 识别并生成矩阵","Identify and generate with AI")}</button>
            <small>${t("保留手选字段。未选输入时，先确定输出，再倒推、分类并用 Excel 逐项验证。只生成草稿。","Keeps your picks. For automatic inputs, trace back from outputs, classify and verify each change in Excel. Creates a draft only.")}</small>
            <button type="submit" class="link" id="excel-suggest-button">${t("只推荐输出","Suggest outputs only")}</button>
          </form>
        </section>
        <section id="excel-selected" class="panel pad" aria-live="polite"></section>
        <div id="excel-advice"></div>
      </div>
    </div>`;
  $("excel-sheet").onchange = e => { void loadExcelGrid((e.target as HTMLSelectElement).value); };
  $("excel-find-input").oninput = e => {
    excelQuery = (e.target as HTMLInputElement).value;
    excelSearchError = "";
    if (excelQuery.trim()) $<HTMLDetailsElement>("excel-names-details").open = true;
    paintExcelNames();
  };
  $("excel-find").onsubmit = e => { e.preventDefault(); locateExcel(excelQuery.trim()); };
  $("excel-suggest").onsubmit = e => { e.preventDefault(); void askForExcelAdvice(); };
  $("excel-auto").onclick = () => autoMatrix(true);
  $("excel-target").oninput = e => { excelPrompt = (e.target as HTMLTextAreaElement).value; };
  $("excel-retry").onclick = () => { void loadExcelGrid(excelGrid?.sheet, excelGrid?.row, excelGrid?.column); };
  for (const [id, dy, dx] of [["rows-back",-1,0],["rows-next",1,0],["cols-back",0,-1],["cols-next",0,1]] as const) {
    $("excel-"+id).onclick = () => {
      const g = excelGrid;
      if (g && !excelGridBusy) void loadExcelGrid(g.sheet, Math.max(1,g.row+dy*g.rowCount), Math.max(1,g.column+dx*g.columnCount));
    };
  }
  $("excel-grid").onclick = e => {
    const button = (e.target as Element).closest<HTMLButtonElement>("[data-excel-cell]");
    if (button) {
      focusExcelCell(excelAt(Number(button.dataset.row),Number(button.dataset.column)));
      excelManualFocus=excelActive;
    }
  };
  $("excel-grid").onkeydown = e => {
    if (!excelActive || !["ArrowUp","ArrowDown","ArrowLeft","ArrowRight"].includes(e.key)) return;
    const row = excelActive.row + (e.key === "ArrowUp" ? -1 : e.key === "ArrowDown" ? 1 : 0);
    const col = excelActive.column + (e.key === "ArrowLeft" ? -1 : e.key === "ArrowRight" ? 1 : 0);
    if (row >= excelGrid.row && row < excelGrid.row + excelGrid.rowCount && col >= excelGrid.column && col < excelGrid.column + excelGrid.columnCount) {
      e.preventDefault();
      focusExcelCell(excelAt(row,col),"",true);
      excelManualFocus=excelActive;
    }
  };
  paintExcelGrid();
  paintExcelInspector();
  paintExcelNames();
  paintExcelAdvice();
  paintExcelSelections();
  if (!excelGrid && !excelGridBusy && !excelGridError) void loadExcelGrid();
  else focusDefinition();
}
