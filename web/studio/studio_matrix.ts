type Scalar = string | number | boolean;
interface MatrixInput { address: string; name: string; base: Scalar; enabled: boolean; options: Scalar[]; reason?: string; bounds?:number[]; allowed?:Scalar[]; whole?:boolean; dynamic?:string; suggested?:boolean }
interface MatrixCase { id: string; kind: string; values: Record<string, Scalar>; changedVectors?: Record<string, number> }
interface FixedMapping { name:string; address:string; value:Scalar }
interface MappingGaps { items:FixedMapping[]; digest:string; revision:string }
interface JobResult { mappingGaps?:MappingGaps }
interface MatrixDraft {
  hasMappingTrace?:boolean; fixedMappings?:FixedMapping[];
  moreInputs?: boolean;
  revision: string; inputs: MatrixInput[]; outputs: string[]; cases: MatrixCase[]; seed: number;
  outputAdvice?: {name:string;reason:string}[];
  recognition?: string; review?: {answer:string; decision:string;checks?:ExcelChecks}; submitted?: number;
  published?: string; vectors?: Metadata;
}
interface LiveStudio { matrix?: MatrixDraft }
interface ExcelChecks {
  case_count:number; numeric_output_count:number; invalid_inputs:Record<string,string[]>;
  invalid_outputs:Record<string,string[]>; same_as_baseline:string[]; validation_pass_count:Record<string,number>;
}
interface Diagnosis {
  revision:string; answer:string; checks?:ExcelChecks; error?:string; cases?:MatrixCase[];
  changes?:{disable:string[];remove:string[];upsert:unknown[]};
}
interface JobResult { diagnosis?:Diagnosis }

function excelCheckOption(checked:boolean) {
  const hint=t("禁用宏，在临时副本检查输入校验、无变化情景和输出错误。需要 Windows 版 Excel，耗时取决于情景数量。","Requires Excel on Windows. A macro-disabled copy checks input validation, unchanged scenarios and output errors. Time varies with case count.");
  return `<label class="check" title="${esc(hint)}"><input type="checkbox" name="excel" aria-description="${esc(hint)}" ${checked?"checked":""}>${t("用本机 Excel 实算并附上检查摘要","Run desktop Excel and include the check summary")}</label>`;
}
function diagnoseMatrix() {
  const title=t("排查并修复","Diagnose and repair");
  matrixModal(title,`<label>${t("希望检查什么？","What should Codex check?")}<textarea name="message" rows="3" maxlength="4000">${esc($<HTMLTextAreaElement>("codex-input").value)}</textarea></label>
    <p>${t("发送当前字段、情景和复核摘要，先预览建议。不会提交或审批。","Share fields, cases and review summaries to preview suggestions. No submission or approval.")}</p>
    ${excelCheckOption(true)}`,
    t("开始排查","Diagnose"),form=>{
      const fields=new FormData(form);
      matrixJob("diagnose",title,{excel:fields.has("excel"),message:fields.get("message")||""});
    });
}
function excelFindings(c?:ExcelChecks) {
  if (!c) return "";
  const lines=(values:Record<string,string[]>)=>Object.entries(values).map(([k,v])=>k+" · "+v.join(", ")).join("\n");
  return `<details open><summary>Excel · ${c.case_count} ${t("个情景","cases")} · ${c.numeric_output_count} ${t("个数值输出","numeric outputs")}</summary>
    <p class="matrix-note">${esc([lines(c.invalid_inputs),lines(c.invalid_outputs)].filter(Boolean).join("\n")||t("未检出校验失败或输出错误。","No validation failures or output errors detected."))}</p>
    <small>${t("校验通过次数（0 也可能表示无规则）","Validation passes (0 can mean no rule)")} · ${esc(Object.entries(c.validation_pass_count).map(([k,v])=>k+" × "+v).join(", "))}</small>
    ${c.same_as_baseline.length?`<p>${t("输出与基线相同","Same outputs as baseline")} · ${esc(c.same_as_baseline.join(", "))}</p>`:""}</details>`;
}
function showDiagnosis(d:Diagnosis) {
  const m=live.matrix, title=t("排查结果","Diagnosis");
  const info=excelFindings(d.checks)+`<article class="report">${feedback(d.answer,true)}</article>`;
  if (!d.changes || d.revision!==m?.revision) {
    modal(title,info+(d.error?`<p class="warning">${t("建议未通过本地检查，草稿未改变。","Suggestion failed validation. Draft unchanged.")} ${esc(d.error)}</p>`:""));
    return;
  }
  const before=new Map(m.cases.map(c=>[c.id,c])), after=new Map(d.cases.map(c=>[c.id,c]));
  function describe(c?:MatrixCase) {
    return c?esc(c.kind+" · "+Object.entries(c.values).map(([k,v])=>k+" = "+v).join(", ")):"—";
  }
  const diff=[...new Set([...before.keys(),...after.keys()])].filter(id=>describe(before.get(id))!==describe(after.get(id)));
  matrixModal(title,info+
    (d.changes.disable.length?`<p>${t("改为固定输入","Fix at baseline")} · ${esc(d.changes.disable.join(", "))}</p>`:"")+
    matrixTable([t("情景","Case"),t("修改前","Before"),t("修改后","After")],diff.map(id=>
      `<tr><td>${esc(id)}</td><td>${describe(before.get(id))}</td><td>${describe(after.get(id))}</td></tr>`))+
    `<p>${t("应用后自动备份原草稿，需重新复核。已提交记录不变。","Applying backs up the draft and requires a new review. Submitted records stay intact.")}</p>`,
    t("应用到草稿","Apply to draft"),()=>matrixJob("repair",title,{revision:d.revision,changes:d.changes,confirmed:true}));
}
function mappingTable(items:FixedMapping[]) {
  return matrixTable([t("定义名称","Defined name"),t("在 Excel 中定位","Locate in Excel"),t("固定值","Fixed value")],
    items.map(i=>`<tr><td>${esc(i.name)}</td><td>${button(i.address,"mapping-cell",i.address,"link")}</td><td>${esc(String(i.value))}</td></tr>`));
}
let mappingPreview:MappingGaps;
function showMappingGaps(result:MappingGaps,focus:string) {
  const m=live.matrix, title=t("修复缺失映射","Repair missing mappings");
  if (!m || m.revision!==result.revision) return tell(t("情景矩阵已更新，请刷新。","Matrix changed. Please reload."));
  const items=result.items, first=items.find(i=>i.name===focus);
  if (!items.length || (focus && !first)) {
    modal(title,`<p>${esc(focus)} ${t("没有可安全补齐的固定来源。请核对定义名称及其引用。","No verified fixed source to add. Check the defined name and its reference.")}</p>${focus?button(t("在 Excel 中定位","Locate in Excel"),"mapping-cell",focus):""}`);
    return;
  }
  mappingPreview=result;
  const rows=first?[first,...items.filter(i=>i!==first)]:items;
  matrixModal(title,`<p><b>R${m.submitted} · ${m.cases.length} ${t("个情景","cases")}</b> · ${esc(m.outputs.join(" · "))}</p>
    <p>${t(`公式读取了 ${items.length} 个未映射的固定来源。点击地址查看原单元格。补齐映射会保留全部输入、输出和情景，不改 Excel。`,
    `Formulas read ${items.length} unmapped fixed sources. Select an address to inspect it. Adding mappings preserves inputs, outputs, cases and the workbook.`)}</p>
    ${mappingTable(rows)}
    <p>${t("自动备份原矩阵。新草稿需复核，已提交的版本和审批记录不变。","The original matrix is backed up. Review the new draft separately. Submitted revisions and approvals stay intact.")}</p>`,
    t("补齐全部并保存为草稿","Add all and save draft"),()=>matrixJob("fixMappings",title,{revision:result.revision,digest:result.digest,confirmed:true}));
}
const baselineKey="excel-to-act.baseline."+live?.project+"."+data.source.workbook_sha256;
let baselineMode=!!live && sessionStorage.getItem(baselineKey)==="yes";
function setBaselineMode(enabled:boolean) {
  baselineMode=enabled;
  sessionStorage.setItem(baselineKey,enabled?"yes":"no");
}
function outputScope() {
  const report=data.stages[2], m=live.matrix;
  const boundary=report.boundaryOnly?report.revision:report.boundaryRevision ?? data.inputBoundary?.revision;
  const recorded=report.boundaryOutputs ?? data.designDraft?.targets.map(x=>x.selector) ?? [];
  const outputs=recorded.length?recorded:m?.outputs ?? excelSelections();
  const differentOutputs=!!recorded.length && !!m?.revision &&
    (m.outputs.length!==recorded.length || m.outputs.some((name,i)=>name!==recorded[i]));
  const differentRevision=!!boundary && !!m?.revision && !m.published && m.submitted!==boundary;
  const matrixLabel=m?.submitted?t(`矩阵 R${m.submitted}`,`Matrix R${m.submitted}`):t("矩阵草稿","Matrix draft");
  const source=[!report.boundaryOnly && report.revision && t(`设计报告 R${report.revision}`,`Design report R${report.revision}`),
    boundary && t(`输入边界 R${boundary}`,`Input boundary R${boundary}`)].filter(Boolean).join(" · ");
  return {outputs,source,matrixLabel,differentRevision,mismatch:differentRevision || differentOutputs};
}
function outputWarning() {
  const scope=outputScope(), m=live.matrix;
  if (!scope.mismatch) return "";
  const title=scope.differentRevision && !m.submitted?t("矩阵草稿尚未提交","Matrix draft not submitted"):
    scope.differentRevision?t("矩阵版本与报告不一致","Matrix and report versions differ"):
    t("矩阵输出与报告不一致","Matrix and report outputs differ");
  return `<div class="warning output-warning" role="alert"><strong>${title}</strong>
    <div>${esc(scope.source)} · ${esc(scope.outputs.join(" · "))}</div>
    <div>${esc(scope.matrixLabel)} · ${m.cases.length} ${t("个情景","cases")} · ${esc(m.outputs.join(" · "))}</div>
    <div>${t("当前报告未采用这份矩阵。要改用矩阵，请先提交并确认新的输入边界，再生成设计报告。",
    "This report does not use this matrix. To use it, submit and confirm a new input boundary, then regenerate the design report.")}</div></div>`;
}
function baselineAction(fromExcel=false) {
  const action=live.actions.find(a=>a.id==="step3-input");
  if (!action || action.disabledReason) return;
  const outputs=fromExcel?excelSelections():outputScope().outputs;
  workflowAction({...action,label:t("仅提交基线输入边界","Submit baseline boundary"),
    description:t("只使用工作簿保存值，不应用情景取值。保留矩阵草稿。正式变化对账仍需矩阵。","Use saved workbook values only. Draft cases are kept but excluded. Formal variation reconciliation still requires scenarios."),
    fields:action.fields.map(f=>({...f,required:true,value:outputs.join("\n")||f.value}))},true);
  const m=live.matrix;
  if (m?.submitted) {
    const form=$("action-form"), field=form.querySelector("textarea");
    const warning=document.createElement("p");
    warning.className="warning";
    warning.setAttribute("role","status");
    field.parentElement.after(warning);
    const update=()=>{
      const names=field.value.split(/\r?\n/).map(s=>s.trim()).filter(Boolean);
      warning.textContent=t(`本次设计只使用 ${names.join(" · ")}，不包含 R${m.submitted} 的 ${m.cases.length} 个情景。`,
        `The design will use only ${names.join(" · ")} and exclude all ${m.cases.length} cases from R${m.submitted}.`);
    };
    field.oninput=update;
    update();
  }
}
function matrixJob(op: string, label: string, args: Record<string,unknown>={}) {
  void startJob({route:"/api/matrix", label, body:{op, revision: live.matrix?.revision || "", language:studioLocale, ...args}});
}
function matrixButton(op: string, label: string, cls="", index=-1, hint="") {
  return `<button type="button" title="${esc(hint)}" aria-description="${esc(hint)}" class="${cls}" data-matrix="${op}" data-index="${index}">${esc(label)}</button>`;
}
function matrixTable(labels: string[], rows: string[]) {
  return `<div class="matrix-table"><table><thead><tr>${labels.map(x=>`<th>${esc(x)}</th>`).join("")}</tr></thead>
    <tbody>${rows.join("")}</tbody></table></div>`;
}
function matrixKinds(): Metadata {
  return {baseline:t("基线","Baseline"), single:t("单项","Single"),combined:t("组合","Combined"),
    boundary:t("边界","Boundary"), random:t("随机","Random")};
}
function matrixModal(title: string, content: string, submit: string, run: (form:HTMLFormElement)=>void) {
  modal(title, `<form id="matrix-form">${content}<p id="matrix-error" role="alert"></p>
    <div class="row">${button(t("取消","Cancel"),"close")}<button class="primary">${esc(submit)}</button></div></form>`);
  $("dialog").classList.add("preview-dialog");
  const form = $<HTMLFormElement>("matrix-form");
  form.onsubmit = e=>{
    e.preventDefault();
    try { run(form); $<HTMLDialogElement>("dialog").close(); }
    catch (err) { $("matrix-error").textContent = (err as Error).message; }
  };
}

interface LiveStudio {
  replay?: {matrix?:MatrixDraft; outputs:string[]; rows:(string|number)[][]; formulas:number; exact:number; tolerance:number;
    review:string; note:string; noteEn:string; scope:string; scopeEn:string};
}
function renderReplay(box:HTMLElement) {
  const r=live.replay;
  const title=t("独立实算对账","Independent recalculation");
  const total=r.rows.length*r.outputs.length;
  const count=t(`${r.rows.length} 个情景 · ${r.outputs.length} 个输出 · ${total} 次输出比较`,
    `${r.rows.length} cases · ${r.outputs.length} outputs · ${total} output comparisons`);
  const current=data.inputBoundary?.caseCount;
  const mismatch=current && current!==r.rows.length ? `<p class="warning">${t(
    `当前输入边界有 ${current} 个情景。这份独立记录包含 ${r.rows.length} 个情景，不能用作本次对账结果。`,
    `The input boundary has ${current} cases. This independent record has ${r.rows.length} cases and cannot validate the current selection.`)}</p>`:"";
  box.innerHTML=`<div class="matrix-head"><div><h2>${title}</h2><p>${count} · ${t("仅供参考，不计入审批","For reference only, outside formal approval")}</p></div>
    ${tag(t("工程复验","Engineering check"))}</div>${mismatch}
    <p>${esc(studioLocale==="en"?r.scopeEn:r.scope)}</p>
    <p class="matrix-note">${t("完全相等","Exact matches")} ${esc(r.exact)} / ${total} · ${t("中间公式","Intermediate formulas")} ${Number(r.formulas).toLocaleString(studioLocale)} · ${t("绝对或相对容差","Absolute or relative tolerance")} ${esc(r.tolerance)}</p>
    <p>${esc(studioLocale==="en"?r.noteEn:r.note)}</p>
    <details><summary>${t("Codex 情景复核原文","Original Codex scenario review")}</summary><p class="matrix-note">${esc(r.review)}</p></details>
    <div class="row"><label>${t("输出","Output")} <select id="replay-output">${r.outputs.map((key,i)=>`<option value="${i}">${esc(key)}</option>`).join("")}</select></label>
    <label>${t("搜索情景","Search cases")} <input id="replay-search" type="search"></label></div>
    <div id="replay-rows"></div>`;
  function paint() {
    const first=2+3*Number($<HTMLSelectElement>("replay-output").value);
    const query=$<HTMLInputElement>("replay-search").value.trim().toLowerCase();
    $("replay-rows").innerHTML=matrixTable([t("情景","Case"),"Excel","Python",t("绝对差","Absolute difference"),t("公式数","Formulas")],
      r.rows.filter(row=>String(row[0]).toLowerCase().includes(query)).map(row=>
        "<tr>"+[row[0],...row.slice(first,first+3),row[1]].map(v=>`<td>${esc(v)}</td>`).join("")+"</tr>"));
  }
  $("replay-output").onchange=paint;
  $("replay-search").oninput=paint;
  paint();
}
function generateWithCodex(fromExcel:boolean, inputs:string[], outputs:string[], message:string) {
  setBaselineMode(false);
  const sheet=fromExcel?excelGrid?.sheet:undefined, active=fromExcel && excelManualFocus===excelActive?excelActive?.address:undefined;
  if (fromExcel) { show(2); window.scrollTo(0,0); }
  matrixJob("generate",t("AI 识别并生成矩阵","Identify and generate with AI"),
    {auto:true,outputs:outputs.join("\n"),inputs,message,sheet,active});
}
function configureMatrix(message:string) {
  const m=live.matrix;
  const automatic=t("按要求识别","Identify from instructions");
  const choices:{label:string;inputs:string[];outputs:string[]}[]=[
    {label:t("由 Codex 识别输入和输出","Let Codex identify inputs and outputs"),inputs:[],outputs:[]}
  ];
  if (m?.revision && !m.published) choices.unshift({
    label:t("沿用矩阵字段，重新建议测试值","Keep matrix fields and suggest new test values"),
    inputs:m.inputs.filter(i=>i.enabled).map(i=>i.address),outputs:m.outputs
  });
  if (excelPicked.size) choices.unshift({
    label:t("保留 Excel 选取，补齐未选部分","Keep Excel selections and fill gaps"),
    inputs:excelInputs(),outputs:excelSelections()
  });
  matrixModal(t("允许 Codex 设置本次草稿","Allow Codex to set up this draft"),
    `<label>${t("设置要求","Instructions")}<textarea name="goal" required maxlength="2000" rows="3"
      placeholder="${esc($<HTMLTextAreaElement>("codex-input").placeholder)}">${esc(message)}</textarea></label>
    <label>${t("字段范围","Field selection")}<select name="scope">${choices.map((c,i)=>`<option value="${i}">${c.label}</option>`).join("")}</select></label>
    <p id="setup-fields" class="matrix-note"></p>
    <p>${t("将本次要求和相关的公式、标签、源值及校验规则发给 Codex。只保存情景草稿，不改 Excel、不提交或审批。","Send these instructions and relevant formulas, labels, source values and validation rules to Codex. Only the draft is saved. No workbook edits, submission or approval.")}</p>
    ${m?.revision?`<p class="warning">${t("将备份原草稿和复核意见。新草稿会替换手工修改及复核意见。","The original draft and review will be backed up. The new draft replaces manual edits and review findings.")}</p>`:""}`,
    t("允许一次并生成草稿","Allow once and generate draft"),form=>{
      const fd=new FormData(form), goal=String(fd.get("goal")).trim();
      if (!goal || goal.length>2000) throw Error(t("请输入 1 至 2000 字的设置要求。","Enter instructions of 1 to 2,000 characters."));
      const {inputs,outputs}=choices[Number(fd.get("scope"))];
      generateWithCodex(excelView,inputs,outputs,goal);
    });
  const scope=$("matrix-form").querySelector("select");
  function preview() {
    const c=choices[scope.selectedIndex];
    $("setup-fields").textContent=t("输入","Inputs")+" · "+(c.inputs.join(", ")||automatic)+"\n"+
      t("输出","Outputs")+" · "+(c.outputs.join(", ")||automatic);
  }
  scope.onchange=preview;
  preview();
}
function autoMatrix(fromExcel:boolean) {
  const outputs=excelSelections(), inputs=excelInputs();
  const scope=t("向 Codex 发送候选公式、标签、相关源值和校验规则，生成可修改的草稿。",
    "Send candidate formulas, labels, related source values and validation rules to Codex to create an editable draft.");
  if (!confirm([scope,t("输入","Inputs")+" · "+(inputs.join(", ")||t("自动识别","Automatic")),
    t("输出","Outputs")+" · "+(outputs.join(", ")||t("自动识别","Automatic")),
    live.matrix?.revision?t("将备份当前草稿和复核意见，再生成新草稿。","The current draft and review will be backed up before a new draft is saved."):""].join("\n"))) return;
  generateWithCodex(fromExcel,inputs,outputs,excelPrompt);
}
function matrixRange(i:MatrixInput) {
  const values=i.allowed;
  if (values?.length) {
    const continuous=values.length>6 && values.every((v,n)=>typeof v==="number" && v===Number(values[0])+n);
    return "Excel · "+(continuous?values[0]+"–"+values.at(-1)+t("（整数）"," (integers)"):values.join(" / "));
  }
  if (i.bounds?.length) return "Excel · "+i.bounds.join("–")+(i.whole?t("（整数）"," (integers)"):"");
  if (i.dynamic) return t("动态规则待核对 · ","Check dynamic rule · ")+i.dynamic;
  if (i.suggested && typeof i.base==="number" && i.options.length) {
    const points=[i.base,...i.options as number[]];
    return t("AI 测试区间 · ","AI test range · ")+Math.min(...points)+"–"+Math.max(...points);
  }
  return t("未读取到固定范围","No fixed range found");
}
function checkTestValue(i:MatrixInput,v:Scalar) {
  if (i.allowed?.length && !i.allowed.includes(v) || i.bounds?.length && (Number(v)<i.bounds[0] || Number(v)>i.bounds[1])
      || i.whole && !Number.isInteger(v)) throw Error(i.address+" · "+matrixRange(i));
}
function parseMatrixValue(item:MatrixInput, text:string): Scalar {
  if (text.trim()) {
    if (typeof item.base==="string") return text;
    if (typeof item.base==="number" && Number.isFinite(Number(text))) return Number(text);
    if (typeof item.base==="boolean" && /^(true|false)$/i.test(text)) return text.toLowerCase()==="true";
  }
  throw Error(item.address + t(" · 请按基线的类型输入有效值。"," · Enter a value of the same type as the baseline."));
}
function matrixInputs(m:MatrixDraft, title:string) {
  const checked=new Set<number>(), values=new Map<number,string>();
  m.inputs.forEach((item,n)=>{ if (item.enabled) checked.add(n); });
  matrixModal(title, `<p>${t("勾选可变字段，每行一个测试值。其余字段保留源值。重新生成会替换草稿中的情景和复核意见。",
    "Select variable inputs and enter one test value per line. Other inputs stay fixed. Rebuilding replaces draft cases and their review.")}</p>
    <div class="row"><label>${t("搜索字段或地址","Find name or address")} <input type="search" id="input-filter"></label>
      <label class="check"><input type="checkbox" id="enabled-only" ${checked.size?"checked":""}>${t("仅已选","Selected only")}</label>
      <span id="input-count" class="muted"></span>
      <button type="button" id="input-prev">${t("上一页","Previous")}</button><button type="button" id="input-next">${t("下一页","Next")}</button></div>
    <div id="matrix-options"></div>`,
    t("重新生成情景","Rebuild cases"), ()=>{
      const selected:Record<string,Scalar[]>={};
      for (const n of checked) {
        const i=m.inputs[n];
        const options=(values.get(n)??i.options.join("\n")).split("\n").filter(s=>s.trim()).map(v=>parseMatrixValue(i,v));
        if (!options.length || options.length>6 || options.includes(i.base)) throw Error(i.address+" · "+t("请提供 1 至 6 个有效变化值。"));
        options.forEach(v=>checkTestValue(i,v));
        selected[i.address]=options;
      }
      if (!checked.size || checked.size>64) throw Error(t("请选择 1 至 64 个可变字段。"));
      matrixJob("rebuild",title,{selected});
    });
  const panel=$("matrix-options"), search=$<HTMLInputElement>("input-filter"), only=$<HTMLInputElement>("enabled-only");
  const prev=$<HTMLButtonElement>("input-prev"), next=$<HTMLButtonElement>("input-next");
  let offset=0;
  function paint() {
    const query=search.value.trim().toLowerCase();
    const indexes:number[]=[];
    m.inputs.forEach((i,n)=>{
      if ((!only.checked || checked.has(n)) && (!query || (i.name+" "+i.address).toLowerCase().includes(query))) indexes.push(n);
    });
    const rows=indexes.slice(offset,offset+40).map(n=>{
      const i=m.inputs[n];
      return `<tr><td><label class="check"><input type="checkbox" name="use${n}" data-n="${n}" ${checked.has(n)?"checked":""}>
        ${esc(i.name)}</label><small>${esc(i.address)}</small></td><td>${esc(i.base)}</td>
        <td>${esc(matrixRange(i))}</td><td><textarea rows="2" name="values${n}" data-n="${n}" aria-label="${esc(i.address)}">${esc(values.get(n)??i.options.join("\n"))}</textarea>
        ${i.reason?`<small>${feedback(i.reason)}</small>`:""}</td></tr>`;
    });
    panel.innerHTML=matrixTable([t("可变字段","Variable inputs"),t("基线","Baseline"),t("取值范围","Value range"),t("测试值","Test values")],rows);
    $("input-count").textContent=(indexes.length?offset+1:0)+"–"+(offset+rows.length)+" / "+indexes.length;
    prev.disabled=offset===0;
    next.disabled=offset+40>=indexes.length;
  }
  panel.oninput=e=>{
    const el=e.target as HTMLInputElement, n=Number(el.dataset.n);
    if (el.type==="checkbox") el.checked ? checked.add(n) : checked.delete(n);
    else values.set(n,el.value);
  };
  search.oninput=only.onchange=()=>{offset=0;paint();};
  prev.onclick=()=>{offset-=40;paint();};
  next.onclick=()=>{offset+=40;paint();};
  paint();
}
function matrixCase(m:MatrixDraft, index:number, title:string) {
  const row=m.cases[index], kinds=matrixKinds();
  const inputs=m.inputs.filter(i=>i.enabled);
  const manualKinds = ["single","combined","boundary", ...(row?.kind === "random" ? ["random"] : [])];
  matrixModal(title, `<label>${t("编号（以英文字母开头）","ID (start with a letter)")}
      <input name="caseId" pattern="[a-zA-Z][a-zA-Z0-9_\\-]{0,63}" value="${esc(row?.id)}" required></label>
    <label>${t("情景类型","Case type")}<select name="kind">${manualKinds.map(k=>
      `<option value="${k}" ${k===row?.kind?"selected":""}>${kinds[k]}</option>`).join("")}</select></label>
    <p>${t("只填要修改的值。留空沿用基线。编辑后需重新复核。","Leave unchanged values blank. Changes require a new review.")}</p>
    ${matrixTable([t("输入","Input"),kinds.baseline,t("变化值","Override")],inputs.map((i,n)=>
      `<tr><td>${esc(i.name)}<br><small>${esc(i.address)}</small></td><td>${esc(i.base)}</td>
        <td><input name="value${n}" aria-label="${esc(i.address)}" value="${esc(row?.values[i.address])}"></td></tr>`))}`,
    t("保存情景","Save case"), form=>{
      const fd=new FormData(form), values:Record<string,Scalar>={};
      inputs.forEach((i,n)=>{
        const text=String(fd.get("value"+n));
        if (text.trim()) {
          const value=parseMatrixValue(i,text);
          if (value!==i.base) {checkTestValue(i,value); values[i.address]=value;}
        }
      });
      const cases=m.cases.slice(), id=String(fd.get("caseId")), kind=String(fd.get("kind"));
      const count=Object.keys(values).length;
      if (!count || (kind==="single" && count!==1) || (kind==="combined" && count<2))
        throw Error(t("单项需改一个值，组合需改两个或以上。","Change one input for a single case or at least two for a combined case."));
      if (cases.some((c,n)=>n!==index && c.id.toLowerCase()===id.toLowerCase()))
        throw Error(t("编号已存在。","Duplicate case ID."));
      cases[row?index:cases.length]={id,kind,values};
      matrixJob("save",title,{cases});
    });
}
function promptMatrixOutputs(outputs:string[]) {
  const inputs=excelInputs();
  matrixModal(t("填写名称或地址","Enter name or address"),
    `${inputs.length?`<p>${t("仅改变以下输入","Vary only these inputs")} · ${esc(inputs.join(", "))}</p>`:""}
    <label>${t("输出的 Excel 定义名称或单元格，每行一个")}<textarea name="outputs" rows="4" required>${esc(outputs.join("\n"))}</textarea></label>
    <p>${t("例如 GP 或 Premium!J1。请选择数值公式。","For example, GP or Premium!J1. Choose numeric formulas.")}</p>
    ${live.matrix?.revision?`<label class="check"><input type="checkbox" required> ${t("备份当前草稿和复核意见，并替换为新草稿。","Back up the current draft and review and replace them with a new draft.")}</label>`:""}`,
    t("生成矩阵草稿","Generate draft"),form=>matrixJob("generate",t("生成矩阵草稿","Generate draft"),{inputs,outputs:new FormData(form).get("outputs")}));
}
function openMatrixEditor() {
  if (!canBrowseExcel() || page!==2 || jobBusy) return;
  renderMatrix();
  $<HTMLDialogElement>("matrix-editor").showModal();
}
function renderMatrix() {
  const panel=$("scenario-matrix");
  if (!panel || data.origin!=="native") return;
  const m=live.matrix, kinds=matrixKinds(), locked=!!m?.published;
  const blocked = live.actions.find(a=>a.id==="step3-input")?.disabledReason;
  const draft=!!live.matrix?.revision, editable=draft && !locked && !blocked;
  const submitted=!!m?.submitted;
  const title=t("业务情景矩阵","Business scenarios");
  const canInspect=!!(data.designDraft as Design & {tool_interface?:{support_domain?:{cases?:unknown[]}}})?.tool_interface?.support_domain?.cases?.length;
  const labels:Metadata = {
    auto:t("从输出倒推输入并生成情景","Trace inputs from outputs and generate cases"), generate:t("填写名称或地址","Enter name or address"), inspect:t("读取已提交矩阵","View submitted matrix"),
    recognize:t("AI 建议取值","Suggest values with AI"), review:t("复核情景矩阵","Review scenarios"),
    confirm:t("仅提交","Submit only"),submitReview:t("提交并请 Codex 复核输入边界","Submit and review boundary with Codex"),inputs:t("修改输入和取值","Edit inputs and values"),
    add:t("新增情景","Add case"),edit:t("修改","Edit"), remove:t("删除","Delete")
  };
  const hints:Metadata={
    auto:t("先确定输出。未手选输入时，Codex 分类后用 Excel 逐项实算。将替换矩阵草稿。","Select outputs first. Excel tests each proposed input after Codex classifies it. Keeps manual picks and replaces the draft."),
    inputs:t("选择可变字段、修改测试值并重新生成情景。","Change variable fields and test values, then rebuild the cases."),
    generate:t("按 Excel 定义名称或公式地址生成草稿。","Build a draft from defined names or formula addresses."),
    recognize:t("仅为已选输入建议取值，经 Excel 实算后重新生成，替换手动修改。","Verify values for selected inputs in Excel. Rebuilding replaces manual edits."),
    inspect:t("查看已提交的情景和费率，原记录保持不变。","View submitted cases and rates without changing the record."),
    review:t("让 Codex 检查情景覆盖和输入组合。不会提交或批准。","Ask Codex to check case coverage and combinations. No submission or approval."),
    confirm:t("提交输入边界，稍后手动启动边界复核。","Submit the input boundary and start its review later."),
    submitReview:t("提交新版本，将这份报告发给 Codex 独立复核并记录结论。","Submit a new revision and send this report to Codex for independent review and recording."),
    add:t("基于原始值添加一个测试情景。","Add a test case based on the saved values."),
    edit:t("修改此情景，保存后需要重新复核。","Edit this case. Saving requires a new review."),
    remove:t("删除此情景并清除草稿复核意见。","Delete this case and clear the draft review.")
  };
  const btn=(op:string,cls="",index=-1)=>matrixButton(op,labels[op],cls,index,hints[op]);
  const active=draft?m.inputs.filter(i=>i.enabled):[];
  const inputs=draft?active.map(i=>i.name):excelInputs();
  const {outputs,source,matrixLabel,mismatch}=outputScope();
  const choice=(number:number,role:string,name:string,items:string[],hint:string,count=items.length)=>{
    const limit=role==="outputs"?4:3;
    const preview=items.slice(0,limit).join(" · ")+(items.length>limit?" …":"");
    return `<button type="button" class="field-toggle" id="define-${role}" aria-expanded="false" aria-controls="fields-${role}" title="${esc(hint)}">
      <span><b>${number} · ${name}</b> ${count?tag(String(count)):""}</span><small>${esc(preview||hint)}</small></button>`;
  };
  const inputHint=t("选择模型中可变的原始值，设置测试范围。","Pick raw values to vary and set test ranges.");
  const outputHint=t("指定要与 Excel 对账的公式结果。","Choose the formula results to compare with Excel.");
  const pick=(role:string,hint:string)=>`<button type="button" title="${esc(hint)}" data-action="excel-open" data-value="${role}">${t("在 Excel 中选取","Pick in Excel")}</button>`;
  const table=active.length?matrixTable([t("输入","Input"),kinds.baseline,t("取值范围","Value range"),t("测试值","Test values")],active.map(i=>
    `<tr><td>${esc(i.name)} <small>${esc(i.address)}</small></td><td>${esc(i.base)}</td><td>${esc(matrixRange(i))}</td>
    <td>${i.suggested?"AI · ":""}${esc(i.options.join(" / ")||(locked?"—":t("请补充","Add values")))}
    ${i.reason?`<details><summary>${t("依据","Reason")}</summary>${feedback(i.reason)}</details>`:""}</td></tr>`)):"";
  const showCases=!blocked && !baselineMode && inputs.length>0;
  const caseHint=submitted?t("已提交 R","Submitted R")+m.submitted:locked?t("只读","Read only"):
    m?.review?.decision==="approve"?t("复核通过 · 待提交","Reviewed · ready to submit"):
    m?.review?.decision==="reject"?t("需修订","Changes requested"):m?.review?t("需人工核对","Needs human review"):
    draft?t("草稿 · 待复核","Draft · needs review"):t("生成情景草稿","Generate scenario draft");
  panel.innerHTML=`${!blocked&&!baselineMode&&!submitted&&!locked?`<div class="row matrix-start">
      ${draft?`<strong>${t(`草稿 · ${m.cases.length} 个情景 · ${m.review?.decision==="approve"?"待提交":"未提交"}`,`Draft · ${m.cases.length} cases · ${m.review?.decision==="approve"?"Ready to submit":"Not submitted"}`)}</strong>`:""}
      ${btn("auto",draft?"link":"primary")}${!draft&&canInspect?btn("inspect"):""}</div>`:""}
    ${m?.hasMappingTrace && !locked && !blocked?`<div class="row matrix-start">
      <strong>R${m.submitted} · ${m.cases.length} ${t("个情景","cases")}</strong>
      ${button(t("检查并修复映射","Check and repair mappings"),"mapping-check")}</div>`:""}
    ${m?.fixedMappings?.length && !baselineMode?`<details><summary>${t("已补齐的固定来源","Added fixed sources")} · ${m.fixedMappings.length}</summary>${mappingTable(m.fixedMappings)}</details>`:""}
    <div class="field-toggles">
      ${choice(1,"inputs",t("定义输入","Define inputs")+(mismatch?" · "+matrixLabel:""),inputs,inputHint)}
      ${choice(2,"outputs",t("定义输出","Define outputs"),outputs,outputHint)}
      ${showCases?choice(3,"cases",title+(mismatch?" · "+matrixLabel:""),[],caseHint,m?.cases?.length||0):""}
    </div>
    ${!blocked?`<div class="row matrix-mode"><label class="check"><input type="checkbox" id="baseline-only" ${baselineMode?"checked":""}>${t("仅用基线，不生成业务情景矩阵","Baseline only, no scenarios")}</label>
      ${baselineMode?`<button type="button" id="submit-baseline">${t("提交基线输入边界…","Submit baseline boundary…")}</button>`:""}</div>`:""}
    <section id="fields-inputs" class="field-body" aria-labelledby="define-inputs" hidden>
      <p>${inputHint}</p>
      <div class="row">${pick("inputs",inputHint)}${editable&&!baselineMode?btn("inputs")+btn("recognize","link"):""}
      ${!draft&&!blocked&&!baselineMode?`<button type="button" id="next-outputs">${inputs.length?t("下一步 · 定义输出","Next · Define outputs"):t("按输出反查输入","Infer inputs from outputs")}</button>`:""}</div>
      ${baselineMode?`<p>${t("使用 Excel 保存值，保留已有草稿。正式变化对账仍需矩阵。","Use saved Excel values. The draft is kept. Formal variation reconciliation requires scenarios.")}</p>`:table}
      ${!draft&&inputs.length?`<p>${esc(inputs.join(" · "))}</p>`:""}
      ${draft&&m.recognition?`<details><summary>${t("Codex 识别意见","Codex findings")}</summary><div class="matrix-note">${evidenceMarkup(m.recognition!)}</div></details>`:""}
    </section>
    <section id="fields-outputs" class="field-body" aria-labelledby="define-outputs" hidden>
      ${source?`<strong>${esc(source)}</strong>`:""}
      <p>${outputHint} ${t("可用定义名称或公式地址，例如 GP 或 Premium!J1。","Use a defined name or formula address, e.g. GP or Premium!J1.")}</p>
      <div class="row">${pick("outputs",outputHint)}${!blocked&&!baselineMode?btn("generate"):""}</div>
      ${outputs.map(name=>`<div class="output-field"><b>${esc(name)}</b><small>${mismatch?"":feedback(m?.outputAdvice?.find(x=>x.name===name)?.reason||"")}</small></div>`).join("")}
    </section>${showCases?'<section id="fields-cases" class="field-body" aria-labelledby="define-cases" hidden></section>':""}`;
  if (!blocked) $("baseline-only").onchange=()=>{
    setBaselineMode($<HTMLInputElement>("baseline-only").checked);
    renderMatrix();
    drawMessages();
    $("baseline-only").focus();
  };
  if ($("submit-baseline")) $("submit-baseline").onclick=()=>baselineAction();
  const toggles=panel.querySelectorAll<HTMLButtonElement>(".field-toggle");
  function expand(role:string) {
    for (const item of toggles) {
      const expanded=item.id==="define-"+role;
      item.setAttribute("aria-expanded",String(expanded));
      $(item.getAttribute("aria-controls")).hidden=!expanded;
    }
  }
  for (const toggle of toggles) {
    const body=$(toggle.getAttribute("aria-controls"));
    toggle.after(body);
    toggle.onclick=()=>expand(body.hidden?body.id.slice(7):"");
  }
  const append=(html:string)=>panel.insertAdjacentHTML("beforeend",html);
  if (blocked) {
    append(`<p class="muted">${esc(t(blocked))}</p>`);
    return;
  }
  if (!draft && !baselineMode) {
    const role=!inputs.length?"inputs":!outputs.length?"outputs":"cases";
    $("next-outputs").onclick=()=>{expand("outputs"); $("define-outputs").focus();};
    if (role==="cases") $("fields-cases").innerHTML=matrixButton("generate",t("用已选字段生成","Generate from selection"));
    if (!data.inputBoundary?.revision && !data.stages[2].revision) expand(role);
  }
  const replace=t("此操作会替换当前情景草稿。继续吗？","Replace the current scenario draft?");
  if (draft && showCases) {
    const byAddress=new Map(active.map(i=>[i.address,i]));
    const review=m.review;
    const incomplete=!locked && (!active.length || active.some(i=>!m.cases.some(c=>Object.hasOwn(c.values,i.address))));
    const verdict:Metadata={approve:t("通过","Approved"),reject:t("需修订","Changes requested"),uncertain:t("需人工核对","Needs human review")};
    const rows=m.cases.map((row,n)=>{
      const values=Object.entries(row.values).map(([k,v])=>`<b>${esc(byAddress.get(k)?.name || k)}</b> · ${esc(k)} · ${esc(byAddress.get(k)?.base)} → ${esc(v)}`);
      for (const [key,n] of Object.entries(row.changedVectors || {}))
        values.push(esc(key)+" · "+n+t(" 个位置变化"," positions changed"));
      return `<tr><td>${esc(row.id)}</td><td>${tag(kinds[row.kind]||row.kind)}</td><td>${values.join("<br>")||t("工作簿保存值","Saved values")}</td>
        ${!locked?`<td>${n?btn("edit","link",n)+btn("remove","link",n):"—"}</td>`:""}</tr>`;
    });
    const verdictReady=review?.decision==="approve";
    const note=locked?t("已提交的矩阵只读。","The submitted matrix is read-only."):
      submitted?t("修改后会生成草稿，已提交的记录保持不变。","Edits create a draft and keep the submitted record intact."):
      incomplete?t("请展开「定义输入」补充测试值。","Open Define inputs to add test values."):
      review?.decision==="reject"?t("请按复核意见修改，再复核。","Resolve the findings and review again."):
      review?.decision==="uncertain"?t("请核对下方待确认项，按需修改，再点击「复核情景矩阵」。复核通过后可提交。","Check the open items below, make any needed changes, and select Review scenarios again. You can submit after the review passes."):
      verdictReady?t("核对复核意见后可提交。提交后还需审核输入边界。","Check the findings, then submit for input boundary review."):
      t("将字段、测试值和情景发送给 Codex，检查覆盖范围和输入组合。","Send fields, test values and cases to Codex to check coverage and combinations.");
    const ready=!submitted && !locked && !incomplete && verdictReady;
    const findings=review?`<details ${!submitted&&!locked&&review.decision!=="approve"?"open":""}><summary>${t("Codex 情景复核意见","Codex scenario review")} · ${esc(verdict[review.decision])}</summary>${excelFindings(review.checks)}<p class="matrix-note">${feedback(review.answer)}</p></details>`:"";
    const step=submitted||incomplete||ready?"":btn("review",locked?"":"primary");
    const content=`<div class="matrix-head"><div><small>${note}</small></div>
        <div class="row">${editable?btn("add","link"):""}${step&&!locked?excelCheckOption(false):""}${step}</div></div>
      ${mismatch?`<p>${esc(matrixLabel)} · ${esc(m.outputs.join(" · "))}</p>`:""}
      ${ready?"":findings}
      ${m.vectors?tag(Object.keys(m.vectors).length+t(" 个向量"," vectors")):""}
      <label id="matrix-search-parent"><input type="search" id="matrix-search" aria-label="${t("搜索情景","Search cases")}" placeholder="${t("搜索情景、字段或地址","Search cases, inputs or addresses")}"></label>
      ${matrixTable([t("编号","ID"),t("类型","Type"),t("相对基线的变化","Changes from baseline"),...(!locked?[t("操作","Actions")]:[])],rows)}`;
    $("fields-cases").innerHTML=content;
    if (ready) {
      append(`<section id="matrix-submit"><small class="stage-phase">${t("定义模型边界","Define model scope")}</small>
        <h2>${t(`下一步 · 提交 ${m.cases.length} 个情景`,`Next · Submit ${m.cases.length} cases`)}</h2>${findings}
        <p><b>${t("本次提交的输出","Outputs to submit")}</b> · ${esc(m.outputs.join(" · "))}</p>
        <p>${t("提交新版本会使下游审批和交付失效。Codex 独立复核会记录结论，通过后仍需你审批。","A new revision invalidates downstream approvals and delivery. Codex records an independent review. You still decide whether to approve.")}</p>
        <div class="row"><label class="check"><input id="matrix-checked" type="checkbox">${t("已核对输入、情景变化和复核意见","I have checked the inputs, variations and review findings")}</label>
        <fieldset class="row" id="submit-actions" disabled>${btn("confirm","link")}${btn("submitReview","primary")}</fieldset></div></section>`);
      $("matrix-checked").onchange=()=>$<HTMLFieldSetElement>("submit-actions").disabled=!$<HTMLInputElement>("matrix-checked").checked;
    } else if (!submitted && !locked) expand(incomplete?"inputs":"cases");
    if (!incomplete && !submitted && !locked) {
      $("fields-inputs").insertAdjacentHTML("beforeend",`<button id="next-cases" type="button">${t("沿用当前输出，查看情景","Keep outputs and view cases")}</button>`);
      $("next-cases").onclick=()=>{expand("cases"); $("define-cases").focus();};
    }
    $("matrix-search").oninput=e=>{
      const query=(e.target as HTMLInputElement).value.toLowerCase().trim();
      panel.querySelectorAll<HTMLTableRowElement>("#matrix-search-parent + .matrix-table tbody tr").forEach(row=>row.hidden=!row.textContent.toLowerCase().includes(query));
    };
  }
  panel.onclick=async e=>{
    const b=(e.target as Element).closest<HTMLButtonElement>("[data-matrix]");
    if (!b || jobBusy) return;
    const op=b.dataset.matrix, label=labels[op], index=Number(b.dataset.index);
    if (op==="auto") autoMatrix(false);
    else if (op==="generate") promptMatrixOutputs(outputs);
    else if (op==="inputs") {
      if (m.moreInputs) {
        b.disabled=true;
        try {
          m.inputs=await api<MatrixInput[]>("/api/matrix-inputs",{...liveBinding(),revision:m.revision});
          m.moreInputs=false;
        } catch (error) { return tell(trStatus((error as Error).message)); }
        finally { b.disabled=false; }
        if (!b.isConnected || jobBusy) return;
      }
      matrixInputs(m,label);
    }
    else if (op==="edit" || op==="add") matrixCase(m,index,label);
    else if (op==="remove") {
      if (confirm(t("删除情景并清除本次复核意见？","Remove this case and clear its review?")+" "+m.cases[index].id))
        matrixJob("save",label,{cases:m.cases.filter((_,n)=>n!==index)});
    } else if (op==="confirm" || op==="submitReview") {
      if ($<HTMLInputElement>("matrix-checked").checked) matrixJob("confirm",label,{confirmed:true,reviewBoundary:op==="submitReview"});
    } else if (op==="inspect") {
      if (!draft||locked||confirm(replace)) matrixJob(op,label);
    } else if (op==="review" && !locked) matrixJob(op,label,{excel:panel.querySelector<HTMLInputElement>('[name="excel"]').checked});
    else if (op==="review" || op==="recognize") {
      const notice=op==="recognize"&&!locked?t("识别会根据建议重新生成情景，替换手工修改。","Identification will rebuild cases and replace manual changes."):"";
      if (confirm(notice+t("将相关字段、源地址和测试值发送给 Codex，继续吗？","Send the relevant fields, addresses and test values to Codex?"))) matrixJob(op,label);
    }
  };
}
