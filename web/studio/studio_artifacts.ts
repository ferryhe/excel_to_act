// The selected artifact is independent of workflow approval and draft state.
function waitingFor(r:StudioReport) {
  if (r.branchGaps || data.origin!=="native" || r.guide?.status!=="blocked" || r.guide.next==null ||
      r.status==="stale" || r.status==="rejected") return "";
  const number=stageNumber(stagePage(r.guide.next));
  return t(`等待第 ${number} 步`,`Waiting for Step ${number}`);
}

function workflowProgress() {
  const fmt=new Intl.NumberFormat(studioLocale);
  const active=stageOrder.find(i=>!stageComplete(stageReport(i)));
  const current=active==null?null:stageReport(active);
  const boundary=data.inputBoundary;
  const hint=current?.guide;
  const title=hint?t(hint.title):t("流程已完成","Workflow complete");
  const detail=hint?t(hint.detail):t("可查阅最终报告与审批记录。","The final report and decisions are available.");
  const outputs=boundary?.boundaryOutputs || data.stages[2].boundaryOutputs || [];
  function evidence(r:StudioReport) {
    if (r.status==="stale" || r.guide?.status==="stale") return t("上游或证据已变更","Inputs or evidence changed");
    if (r.stage===3 && boundary?.revision)
      return [t("输入边界","Input boundary")+" R"+boundary.revision,
        boundary.caseCount?t(`${boundary.caseCount} 个情景`,`${boundary.caseCount} cases`):"",
        !r.boundaryOnly && r.revision?t("设计","Design")+" R"+r.revision:""].filter(Boolean).join(" · ");
    if (r.stage===0 && calculation.summary && r.status==="pass") {
      const s=calculation.summary;
      return t(`${s.classified} / ${s.total} 已识别结构`,`${s.classified} / ${s.total} structures identified`)+
        (s.axes_classified==null?"":` · P/S/T ${s.axes_classified} / ${s.total}`);
    }
    if (r.codeStatistics)
      return t(`${fmt.format(r.codeStatistics.formula_implementations)} 个公式实现`,`${fmt.format(r.codeStatistics.formula_implementations)} formula implementations`);
    if (r.comparison?.cases!=null) {
      const c=r.comparison;
      return t(`${c.cases} 个情景 · ${c.outputs} 次输出比较 · ${c.differences} 项超差`,
        `${c.cases} cases · ${c.outputs} output comparisons · ${c.differences} mismatches`);
    }
    if (r.packageVersion) return t("包版本","Package")+" "+r.packageVersion;
    if (r.revision) return "R"+r.revision;
    const action=live.actions.find(a=>a.stage===r.stage && a.id!=="step5-baseline");
    return action ? t(action.label) : "";
  }
  return `<div class="path-context"><strong>${esc(title)}</strong><p>${esc(detail)}</p>
    ${outputs.length?`<small>${t("输出","Outputs")} · ${outputs.map(esc).join(" · ")}</small>`:""}</div>
    <ol class="path-list">${stageOrder.map(i=>{
      const r=stageReport(i),done=stageComplete(r);
      const state=waitingFor(r) || t(r.guide?guideLabels[r.guide.status]:statuses[r.status] || r.status);
      return `<li class="${done?"finished":active===i?"in-progress":""}" ${active===i?'aria-current="step"':""}>
        <b>${stageNumber(i)}</b><div><strong>${esc(t(stageNames[i]))}</strong><small>${esc(evidence(r))}</small></div><span>${esc(state)}</span>
      </li>`;
    }).join("")}</ol>`;
}

function artifactPanelChoices(index:number,r:StudioReport,boundary:boolean) {
  const automatic=index===calculationPage;
  const design=index===2 && !boundary && canBrowseExcel();
  const graph=design && current && designPhase(r)===3;
  const cases=design && (data.designDraft as Design & {tool_interface?:{support_domain?:{status:string;cases?:unknown[]}}})?.tool_interface?.support_domain;
  const choices:Metadata={};
  const progress=live.project && data.origin==="native" && !boundary;
  const progressLabel=t("流程进度","Workflow progress");
  if (progress && automatic && !r.revision) choices.progress=progressLabel;
  if (graph) choices.overview=t("计算关系","Calculation flow");
  if (design && (!r.revision || designPhase(r)===1)) choices.matrix=t("输入、输出与情景","Inputs, outputs and cases");
  if (r.branchGaps) choices.gaps=t("对账结果与分支缺口","Reconciliation and branch gaps");
  if (automatic) choices.report=t("分类与优化建议报告");
  else if (r.revision) {
    choices.report=r.boundaryOnly?t("输入边界","Input boundary"):t("步骤报告");
    choices.json=(r.boundaryOnly?t("输入边界","Input boundary")+" · ":"")+"JSON";
    choices.approvals=t("审批记录");
    choices.evidence=t("报告与证据");
  }
  if (r.stage===5 && lastReconciliationFailure() && data.origin==="native" && !choices.report)
    choices.report=t("步骤报告");
  if (cases?.status==="exact_cases" && cases.cases?.length && data.inputBoundary?.revision) {
    choices.submitted=t("已提交情景","Submitted cases")+" · "+cases.cases.length;
    choices.matrix=outputScope().matrixLabel;
  }
  if (index===4 && live.replay && progress && data.inputBoundary?.caseCount &&
      live.replay.rows.length!==data.inputBoundary.caseCount) choices.progress=progressLabel;
  if (index===4 && live.replay) choices.replay=t("独立实算对账","Independent recalculation")+" · "+live.replay.rows.length;
  if (progress) choices.progress=progressLabel;
  if (design && !choices.matrix) choices.matrix=t("输入、输出与情景","Inputs, outputs and cases");
  if (design && canEditExecutionPlan()) choices["execution-plan"]=t("执行计划","Execution plan");
  if (r.stage===4 && data.origin==="native" && live.project && data.ontology) {
    choices.rust=t("Rust 实算与对账","Rust execution and comparison");
    choices.gpu=t("GPU 实算与对账","GPU execution and comparison");
  }
  return {choices,graph,design,automatic};
}
function artifactPanels(index:number,r:StudioReport,boundary:boolean) {
  const {choices,graph,design,automatic}=artifactPanelChoices(index,r,boundary);
  if (!Object.keys(choices).length) return live.project?`<p class="screen-empty">${t("这一步还没有生成报告。","No report yet for this step.")}</p>`:"";
  return `<section class="screen-bar"><label>${t("展示","Display")}
    <select id="artifact-select">${Object.entries(choices).map(([k,v])=>`<option value="${k}">${esc(v)}</option>`).join("")}</select></label>
    <div class="row">${index===2&&!data.stages[2].boundaryOnly&&data.inputBoundary?.revision?button(boundary?"分析设计":"输入边界",boundary?"stage":"boundary","2"):""}
    ${design?button(t("手动设置输入、输出与情景","Edit inputs, outputs and cases"),"edit-matrix"):""}
    ${index===2 && canBrowseExcel()?button(t("查看 Excel","View Excel"),"excel-open","","link"):""}
    ${button(t("放大","Expand"),"expand-screen","","link")}</div></section>
    ${graph?'<section data-pane="overview" class="panel screen-flow"></section>':""}
    ${choices.progress?'<section data-pane="progress" class="panel workflow-path"></section>':""}
    ${choices.submitted?'<section class="panel pad" data-pane="submitted"></section>':""}
    ${choices.gaps?'<section class="panel pad" data-pane="gaps"></section>':""}
    ${choices.replay?'<section class="panel pad" data-pane="replay"></section>':""}
    ${design?'<section class="panel pad" data-pane="matrix"></section>':""}
    ${choices["execution-plan"]?'<section class="panel pad" data-pane="execution-plan"></section>':""}
    ${choices.rust?'<section class="panel pad" data-pane="rust"></section>':""}
    ${choices.gpu?'<section class="panel pad" data-pane="gpu"></section>':""}
    ${r.revision && !automatic?`<section data-pane="json" class="panel pad json-tree"></section>
      <div data-pane="approvals">${approvals(r)}</div>`:""}`;
}
function setupArtifacts(preferred?:string) {
  const select=$<HTMLSelectElement>("artifact-select");
  if (!select) {
    document.querySelectorAll<HTMLElement>("#main [data-pane]").forEach(el=>el.hidden=true);
    return;
  }
  $("chat-screen").append(select.closest(".screen-bar"));
  select.onchange=()=>{
    $<HTMLDetailsElement>("chat-options").open=false;
    $("projected-message")?.remove();
    displayPane(select.value);
    if (workspace?.showingArtifact) workspace.home();
    updateCodexContext();
    drawMessages();
    if (!dockedCodex.matches) toggleCodex(false,false);
    window.scrollTo(0,0);
  };
  if (!preferred || !displayPane(preferred)) displayPane(select.value);
}
function displayPane(kind:string, focus?:GraphNode) {
  const select=$<HTMLSelectElement>("artifact-select");
  if (!select || ![...select.options].some(o=>o.value===kind)) return false;
  select.value=kind;
  const r=boundaryView?data.inputBoundary:stageReport(Number(page));
  for (const el of document.querySelectorAll<HTMLElement>("#main [data-pane]")) {
    el.hidden=el.dataset.pane!==kind;
    if (el.hidden || $("main").hidden) continue;
    if (kind==="rust" || kind==="gpu") {
      void openBackendTrial(el,kind);
      continue;
    }
    if (kind==="overview") paintDependencies(el,focus);
    if (el.dataset.ready) continue;
    el.dataset.ready="1";
    if (kind==="progress") el.innerHTML=workflowProgress();
    else if (kind==="report") {
      if (r.stage===0) continue;
      if (r.deferred) void loadPagedReport(r,boundaryView);
      else if (r.markdown) {
        $("stage-report").innerHTML=markdown(r.markdown);
        renderFlows($("stage-report"));
        enableReportToolbar();
      }
    } else if (kind==="json") void showJson(el,r,boundaryView);
    else if (kind==="matrix") {
      const m=live.matrix, scope=outputScope();
      el.innerHTML=outputWarning()+`<h2>${esc(scope.matrixLabel)}</h2><p>${t("输出","Outputs")} · ${esc((m?.outputs||excelSelections()).join(" · ")||"—")}</p>`;
      if (m?.revision) renderCases(el,m.inputs.filter(i=>i.enabled),m.cases,{view:"matrix"});
      else el.innerHTML+=`<p>${t("输入","Inputs")} · ${esc(excelInputs().join(" · ")||"—")}</p>`;
    }
    else if (kind==="gaps") {
      el.innerHTML=comparisonSummary(r.branchGaps,"gap-counts")+'<article class="report" id="gap-report"></article>';
      showBranchGaps($("gap-report"),r.branchGaps);
    }
    else if (kind==="replay") renderReplay(el);
    else if (kind==="submitted") void submittedCases(el);
    else if (kind==="execution-plan") void openExecutionPlan(el);
  }
  return true;
}

interface BackendComparison {
  rust?:unknown; actual?:unknown; excel:unknown; python:unknown;
  excel_difference:number|null; python_difference:number|null; excel_status:string; python_status:string;
}
interface BackendTrial {
  status:string; message?:string; trial?:string;
  build?:{status:string; message?:string; lowering_seconds?:number; device_setup_seconds?:number;
    toolchain?:{rustc?:string; target?:string; device?:string;
    pytorch?:string; cuda_toolkit?:string; precision?:string}};
  run?:{status:string; message?:string; backend?:string; timing?:Record<string,number>;
    partitions?:{id:string; device:string; actual:string|null; objects:string[]}[];
    cases:{case_id:string; status:string; targets?:Record<string,unknown>}[]};
  reconciliation?:{status:string; message?:string; cases:{case_id:string;
    outputs:(BackendComparison&{selector:string; output_id:string})[];
    cells?:(BackendComparison&{address:string})[]}[]};
}
async function openBackendTrial(panel:HTMLElement, backend:"rust"|"gpu") {
  const gpu=backend==="gpu", path=`/api/${backend}-trial`;
  const title=gpu?t("GPU 实算与对账","GPU execution and comparison"):t("Rust 实算与对账","Rust execution and comparison");
  const status=(value:string)=>({missing:t("尚未运行","Pending"),running:t("运行中","Running"),
    pass:t("通过","Pass"),fail:t("失败","Fail"),blocked:t("受阻","Blocked"),stale:t("证据已失效","Stale"),
    fallback:t("CPU 回退","CPU fallback"),
    interrupted:t("任务已中断","Interrupted")}[value]||value);
  const display=(value:unknown)=>value===null?"—":esc(JSON.stringify(value) ?? "—");
  const pending=document.createElement("p");
  pending.setAttribute("role","status");
  pending.textContent=gpu?t("正在核验 GPU 证据…","Checking GPU evidence…"):t("正在核验 Rust 证据…","Checking Rust evidence…");
  panel.replaceChildren(pending);
  try {
    const result=await api<BackendTrial>(path,{...liveBinding(),action:"open"});
    if (!pending.isConnected) return;
    const {build,run,reconciliation}=result;
    const steps=[[t("构建","Build"),build],[t("运行","Run"),run],[t("对账","Comparison"),reconciliation]] as const;
    const blocked=jobBusy||result.status==="running"?"disabled":"";
    const actual=gpu?(run?.backend==="cpu"?t("CPU 回退","CPU fallback"):"CUDA / CPU"):"Rust";
    const values=(row:BackendComparison)=>`<td>${display(gpu?row.actual:row.rust)}</td><td>${display(row.excel)}</td>
      <td>${display(row.excel_difference)} · ${esc(status(row.excel_status))}</td>
      <td>${display(row.python)}</td><td>${display(row.python_difference)} · ${esc(status(row.python_status))}</td>`;
    const table=(heading:string, rows:string)=>`<div class="matrix-table"><table><thead><tr><th scope="col">${heading}</th>
      <th scope="col">${esc(actual)}</th><th scope="col">Excel</th><th scope="col">${gpu?t("与 Excel 的差值","Difference from Excel"):t("Rust − Excel 差值","Rust − Excel difference")}</th>
      <th scope="col">Python</th><th scope="col">${gpu?t("与 Python 的差值","Difference from Python"):t("Rust − Python 差值","Rust − Python difference")}</th>
      </tr></thead><tbody>${rows}</tbody></table></div>`;
    const timing=run?.timing, toolchain=build?.toolchain;
    const durations=timing?([
      [t("代码生成","Code generation"),build?.lowering_seconds],
      [t("设备初始化","Device setup"),build?.device_setup_seconds],
      [t("主机到显卡","Host to device"),timing.host_to_device_seconds],
      [t("首次内核调用（含编译或缓存加载）","First kernel call (includes compile or cache load)"),timing.first_kernel_call_seconds],
      [t("后续 CUDA 计算","Subsequent CUDA compute"),timing.cuda_compute_seconds],
      [t("显卡到主机","Device to host"),timing.device_to_host_seconds],
      [t("CPU 计算","CPU compute"),timing.cpu_compute_seconds],
      [t("端到端运行","End-to-end execution"),timing.end_to_end_seconds],
    ] as const).filter(([,value])=>value!==undefined):[];
    panel.innerHTML=`<h2>${esc(title)}</h2>
      <p role="status">${esc(status(result.status))}${result.message?` · ${esc(result.message)}`:""}</p>
      <button type="button" class="primary" data-backend-run ${blocked}>${gpu?t("运行 CUDA 试算","Run CUDA trial"):t("构建、运行并对账","Build, run and compare")}</button>
      ${gpu?`<button type="button" data-backend-run="cpu" ${blocked}>${t("使用已批准的 Python CPU 回退","Run approved Python CPU fallback")}</button>`:""}
      <ul>${steps.filter(([,record])=>record).map(([label,record])=>
        `<li>${esc(label)} · ${esc(status(record.status))}${record.message?` · ${esc(record.message)}`:""}</li>`).join("")}</ul>
      ${toolchain?.rustc?`<p>${esc(toolchain.rustc.split("\n")[0])} · ${esc(toolchain.target)}</p>`:""}
      ${toolchain?.device?`<p>${esc(toolchain.device)} · PyTorch ${esc(toolchain.pytorch)} · CUDA ${esc(toolchain.cuda_toolkit)} · ${esc(toolchain.precision)}</p>`:""}
      ${run?.partitions?.length?`<ul>${run.partitions.map(part=>`<li>${esc(part.id)} · ${esc(part.device.toUpperCase())} →
        ${esc(part.actual?.toUpperCase()||t("未执行","Unrun"))} · ${esc(part.objects.join(", "))}</li>`).join("")}</ul>`:""}
      ${durations.length?`<p>${durations.map(([label,value])=>`${esc(label)} ${value?.toFixed(6)} s`).join(" · ")}</p>`:""}
      ${reconciliation?.cases.length?reconciliation.cases.map(item=>`<h3>${esc(item.case_id)}</h3>
        ${table(t("输出","Output"),item.outputs.map(row=>`<tr><th scope="row">${esc(row.selector)} · ${esc(row.output_id)}</th>${values(row)}</tr>`).join(""))}
        ${item.cells?.some(row=>row.excel_status!=="pass"||row.python_status!=="pass")?
          `<details><summary>${t("公式单元格差异","Formula-cell mismatches")}</summary>${table(t("单元格","Cell"),item.cells
            .filter(row=>row.excel_status!=="pass"||row.python_status!=="pass")
            .map(row=>`<tr><th scope="row">${esc(row.address)}</th>${values(row)}</tr>`).join(""))}</details>`:""}`).join(""):
        (run?.cases||[]).map(item=>`<h3>${esc(item.case_id)} · ${esc(status(item.status))}</h3>
          <ul>${Object.entries(item.targets||{}).map(([key,value])=>`<li>${esc(key)} · ${display(value)}</li>`).join("")}</ul>`).join("")}
      ${result.trial?`<p>${t("本地证据目录","Local evidence folder")} · <code>${esc(result.trial)}</code></p>`:""}`;
    const buttons=panel.querySelectorAll<HTMLButtonElement>("[data-backend-run]");
    buttons.forEach(button=>button.onclick=()=>{
      if (jobBusy) return;
      buttons.forEach(item=>item.disabled=true);
      void startJob({route:path,label:title,body:gpu?{action:"run",fallback:button.dataset.backendRun==="cpu"}:{action:"run"}});
    });
  } catch (error) {
    if (pending.isConnected) panel.innerHTML=`<p role="alert">${esc((error as Error).message)}</p>`;
  }
}
interface ExecutionPartition {
  id: string; device: "cpu" | "gpu"; objects: string[];
  wave?: number; prerequisite_partitions?: string[];
}
interface ExecutionSettings { order: string[]; partitions: ExecutionPartition[] }
interface ExecutionContext {
  dependency_basis: string; review: string[]; inputs: string[]; outputs: Record<string,string[]>;
  objects: Record<string,{name:string;method:string;
    prerequisites:{ref:string;offsets:number[];offsets_complete?:boolean}[];review:string[]}>;
  declared_recurrences: {group:string;axis:string;start:number;stop_exclusive:number;
    snapshot_before_update:boolean;objects:string[]}[];
}
interface ExecutionPlan extends ExecutionSettings {
  recurrences: {objects:string[];partition:string;row_order:string}[];
  cross_partition_dependencies: {prerequisite:string;consumer:string;offsets:number[];from_partition:string;to_partition:string}[];
}
interface ExecutionPreview {
  preview: string; plan: ExecutionPlan;
  impact: {old_decisions:boolean;classification?:number;generation?:number;reconciliation?:number;delivery:boolean};
}
function canEditExecutionPlan() {
  const design=data.stages[2];
  return canBrowseExcel() && !design?.boundaryOnly && design?.status!=="stale" && !!design?.revision &&
    data.ontologyProvenance?.kind==="embedded" && !!Object.keys(model?.calculations || {}).length;
}
function executionPartitionFields(part:ExecutionPartition) {
  return `<fieldset data-plan-partition><legend>${t("分区","Partition")}</legend>
    <label>${t("分区 ID","Partition ID")} <input name="partition" value="${esc(part.id)}"></label>
    <label>${t("目标设备意图","Target device intent")}
      <select name="device"><option value="cpu">CPU</option><option value="gpu" ${part.device==="gpu"?"selected":""}>GPU</option></select></label>
    <label>${t("成员对象 ID（每行一个）","Member object IDs (one per line)")}
      <textarea name="members" rows="4">${esc(part.objects.join("\n"))}</textarea></label>
    <button type="button" data-plan-remove>${t("移除此分区","Remove this partition")}</button>
  </fieldset>`;
}
function executionContextMarkup(context:ExecutionContext) {
  const prerequisites=(items:ExecutionContext["objects"][string]["prerequisites"])=>items.map(dep=>{
    const offsets=dep.offsets.map(String);
    if (!offsets.length || dep.offsets_complete===false) offsets.push(t("行偏移未确定","Unknown row offset"));
    return `<li><code>${esc(dep.ref)}</code> · ${esc(offsets.join(", "))}</li>`;
  }).join("");
  return `<details><summary>${t("本体对象、依赖和递推约束","Ontology objects, prerequisites and recurrence constraints")}</summary>
    <p>${context.dependency_basis==="observed_union"?t("依赖来自已观测情景","Dependencies come from observed cases"):
      t("依赖来自静态分析","Dependencies come from static analysis")}</p>
    <p>${t("输入对象","Input objects")} · ${esc(context.inputs.join(", ") || "—")}</p>
    <ul>${Object.entries(context.outputs).map(([id, refs])=>
      `<li>${t("输出","Output")} <code>${esc(id)}</code> ← ${esc(refs.join(", ") || "—")}</li>`).join("")}</ul>
    <ul>${Object.entries(context.objects).map(([id, row])=>
      `<li><code>${esc(id)}</code> · ${esc(row.name)} · ${esc(ontologyTerm(row.method))}
        ${row.review.length?`<p class="warning">${esc(row.review.join(" · "))}</p>`:""}
        ${row.prerequisites.length?`<ul>${prerequisites(row.prerequisites)}</ul>`:""}</li>`).join("")}</ul>
    ${context.declared_recurrences.map(group=>
      `<p>${esc(group.group)} · ${esc(group.axis)} [${group.start}, ${group.stop_exclusive}) ·
        ${esc(group.objects.join(" → "))}${group.snapshot_before_update?` · ${t("更新前取快照","Snapshot before update")}`:""}</p>`).join("")}
    ${context.review.length?`<p class="warning">${esc(context.review.join(" · "))}</p>`:""}
  </details>`;
}
function executionResultMarkup(plan:ExecutionPlan) {
  return `<p>${t("执行顺序","Execution order")} · ${esc(plan.order.join(" → "))}</p>
    <ul>${plan.partitions.map(part=>
      `<li><strong>${esc(part.id)}</strong> · ${part.device.toUpperCase()} · ${t("批次","Wave")} ${part.wave} ·
        ${esc(part.objects.join(" → "))}${part.prerequisite_partitions?.length
          ?` · ${t("依赖分区","Prerequisite partitions")} ${esc(part.prerequisite_partitions.join(", "))}`:""}</li>`).join("")}</ul>
    ${plan.recurrences.map(group=>
      `<p>${t("按行递增执行","Ascending row recurrence")} · ${esc(group.partition)} · ${esc(group.objects.join(" → "))}</p>`).join("")}
    ${plan.cross_partition_dependencies.map(edge=>
      `<p>${t("跨分区依赖","Cross-partition prerequisite")} ·
        ${esc(`${edge.prerequisite} (${edge.from_partition}) → ${edge.consumer} (${edge.to_partition})`)} ·
        ${t("行偏移","Row offsets")} ${esc(edge.offsets.join(", ") || "—")}</p>`).join("")}`;
}
async function openExecutionPlan(panel:HTMLElement) {
  const binding=liveBinding(), path="/api/execution-plan";
  panel.innerHTML=`<p role="status">${t("正在加载执行计划…","Loading execution plan…")}</p>`;
  try {
    const opened=await api<{revision:number;context:ExecutionContext;settings:ExecutionSettings;error?:string;
      saved:boolean;plan?:ExecutionPlan}>(path,{...binding,action:"open"});
    if (!panel.isConnected) return;
    const revision=opened.revision;
    panel.innerHTML=`<h2>${t("执行计划","Execution plan")} · R${revision}</h2>
      <p>${opened.saved?t("当前设计已保存执行计划。","This design has a saved execution plan."):
        t("可从本体依赖起草一份计划。","Draft a plan from the ontology prerequisites.")}</p>
      <p>${t("CPU 和 GPU 记录目标设备。可使用批准的计划试跑 Rust 或 CUDA。",
        "CPU and GPU indicate the target device. Approved plans can drive the Rust or CUDA trial.")}</p>
      ${executionContextMarkup(opened.context)}
      ${opened.plan?`<details><summary>${t("查看已保存的计划","View saved plan")}</summary>${executionResultMarkup(opened.plan)}</details>`:""}
      <fieldset data-plan-editor>
        <label>${t("执行顺序（按顺序每行一个对象 ID）","Execution order (one object ID per line)")}
          <textarea name="order" rows="6">${esc(opened.settings.order.join("\n"))}</textarea></label>
        <div data-plan-partitions>${opened.settings.partitions.map(executionPartitionFields).join("")}</div>
        <div class="row"><button type="button" data-plan-add>${t("添加分区","Add partition")}</button>
          <button type="button" data-plan-preview>${t("预览执行计划","Preview execution plan")}</button>
          <button type="button" class="primary" data-plan-confirm disabled>${t("确认并提交此预览","Confirm and submit this preview")}</button></div>
      </fieldset><p role="status" data-plan-status>${esc(opened.error || "")}</p><div data-plan-result></div>`;
    const editor=panel.querySelector<HTMLFieldSetElement>("[data-plan-editor]");
    const partitions=editor.querySelector("[data-plan-partitions]");
    const confirm=editor.querySelector<HTMLButtonElement>("[data-plan-confirm]");
    const status=panel.querySelector<HTMLElement>("[data-plan-status]");
    const result=panel.querySelector<HTMLElement>("[data-plan-result]");
    let preview="";
    const invalidate=()=>{
      preview="";
      confirm.disabled=true;
      status.textContent="";
      result.replaceChildren();
    };
    const ids=(value:string)=>value.split(/\r?\n/).map(line=>line.trim()).filter(Boolean);
    const settings=()=>({
      order:ids(editor.querySelector<HTMLTextAreaElement>('[name="order"]').value),
      partitions:[...partitions.querySelectorAll("[data-plan-partition]")].map(part=>({
        id:part.querySelector<HTMLInputElement>('[name="partition"]').value,
        device:part.querySelector<HTMLSelectElement>('[name="device"]').value,
        objects:ids(part.querySelector<HTMLTextAreaElement>('[name="members"]').value)
      }))
    });
    editor.oninput=invalidate;
    editor.onclick=async event=>{
      const control=(event.target as HTMLElement).closest("button");
      if (!control) return;
      if (control.hasAttribute("data-plan-add")) {
        partitions.insertAdjacentHTML("beforeend",executionPartitionFields({id:"",device:"cpu",objects:[]}));
        partitions.lastElementChild.querySelector("input").focus();
        invalidate();
      }
      if (control.hasAttribute("data-plan-remove")) {
        control.closest("[data-plan-partition]").remove();
        editor.querySelector<HTMLButtonElement>("[data-plan-add]").focus();
        invalidate();
      }
      const submit=control===confirm;
      if (!submit && !control.hasAttribute("data-plan-preview")) return;
      if (!submit) invalidate();
      editor.disabled=true;
      status.textContent=t("正在核对执行计划…","Checking execution plan…");
      try {
        const request={...binding,settings:settings()};
        if (submit) {
          await api(path,{...request,action:"confirm",preview});
          rememberView();
          location.assign("/?" + new URLSearchParams({project:binding.project,stage:"3",view:"execution-plan"}));
          return;
        }
        const checked=await api<ExecutionPreview>(path,{...request,action:"preview"});
        const impact=checked.impact;
        const affected=[
          impact.old_decisions?t(`设计审批 R${revision}`,`Design decisions R${revision}`):"",
          impact.classification?t(`计算分类 R${impact.classification}`,`Calculation classification R${impact.classification}`):"",
          impact.generation?t(`模型生成 R${impact.generation}`,`Model generation R${impact.generation}`):"",
          impact.reconciliation?t(`对账 R${impact.reconciliation}`,`Reconciliation R${impact.reconciliation}`):"",
          impact.delivery?t("当前交付","Current delivery"):""
        ].filter(Boolean);
        result.innerHTML=`<h3>${t("预览","Preview")}</h3>
          <p>${t("确认会创建待复核的设计版本。","Confirmation creates a design revision for review.")}</p>
          ${affected.length?`<p class="warning">${t("将失效","Will become stale")} · ${esc(affected.join(" · "))}</p>`:""}
          ${live.draft?.log.length || live.draft?.suggestions.length
            ?`<p class="warning">${t("未提交的本体注释仍对应原设计。","Pending ontology annotations belong to the earlier design.")}</p>`:""}
          ${executionResultMarkup(checked.plan)}`;
        preview=checked.preview;
        confirm.disabled=false;
        status.textContent=t("计划校验通过","Plan validation passed");
      } catch(error) {
        invalidate();
        status.textContent=trStatus(error.message);
      } finally {
        editor.disabled=false;
      }
    };
  } catch(error) {
    panel.textContent=trStatus(error.message);
    delete panel.dataset.ready;
  }
}
function classificationMethod(method:string) {
  const methods:Metadata={row_map:t("逐行计算","Row mapping"),row_recurrence:t("逐行递推","Row recurrence"),
    reduction:t("聚合","Reduction")};
  return Object.hasOwn(methods,method)?methods[method]:ontologyTerm(method);
}
function classificationOpportunity(name:string) {
  const opportunities:Metadata={
    batch_source_rows:t("批量计算源表行","Batch source-row calculations"),
    reuse_stable_lookup_inputs:t("复用稳定的查表输入","Reuse stable lookup inputs"),
    ordered_row_evaluation:t("保留逐行递推顺序","Keep recurrence order"),
    preserve_excel_range_reduction:t("保留 Excel 区域聚合语义","Preserve Excel range reduction semantics"),
    transpose_block:t("按块转置","Transpose a block"),
  };
  return Object.hasOwn(opportunities,name)?opportunities[name]:name;
}
function classificationAxis(axis:CalculationAxis) {
  return axis==="fixed"?t("无 P/S/T 变化","No P/S/T variation"):axis==="review"?ontologyTerm(axis):axis;
}
function classificationReview(c:CalculationClassification) {
  return [c.method,c.axes,c.observed_axes].includes("review") || c.method==="unclassified" ||
    !!(c.risks?.length || c.axis_risks?.length || c.observed_axis_risks?.length);
}
function classificationDetail(c:CalculationClassification) {
  const fields=[
    [t("计算方法","Calculation method"),classificationMethod(c.method)],
    [t("第 3 步方法","Step 3 method"),c.previous_method && classificationMethod(c.previous_method)],
    [t("静态 P/S/T 维度","Static P/S/T dimensions"),classificationAxis(c.axes)],
    [t("已测路径维度","Tested-path dimensions"),classificationAxis(c.observed_axes)],
    [t("已确认维度","Known dimensions"),c.observed_axes==="review" && classificationAxis(c.observed_known_axes)],
    [t("观察到此计算的情景数","Cases that observed this calculation"),c.observed_cases],
  ];
  const candidates=[
    c.optimization && classificationOpportunity(c.optimization),
    c.reuse_candidate && t("跨请求复用","Reuse across requests"),
  ].filter(Boolean);
  const notes=(title:string,items:string[])=>items.length?`<h4>${esc(title)}</h4><ul>${items.map(item=>`<li>${esc(classificationNote(item))}</li>`).join("")}</ul>`:"";
  return `${classificationReview(c)?tag(ontologyTerm("review"),"warn"):""}
    <dl>${fields.filter(([,value])=>value || value===0).map(([label,value])=>`<dt>${esc(label)}</dt><dd>${esc(value)}</dd>`).join("")}</dl>
    ${notes(t("优化建议","Optimization opportunities"),candidates)}
    ${notes(t("分类依据","Classification evidence"),[...new Set([...(c.evidence ?? []),...(c.axis_evidence ?? [])])])}
    ${notes(t("待复核风险","Risks to review"),[...new Set([...(c.risks ?? []),...(c.axis_risks ?? []),...(c.observed_axis_risks ?? [])])])}`;
}
function classificationBrowser() {
  const rows=[...nodes.values()].filter(n=>n.raw.classification);
  if (!rows.length) return "";
  const methods=[...new Set(rows.map(n=>n.raw.classification.method))].sort();
  const axes=[...new Set(rows.map(n=>n.raw.classification.axes).filter(Boolean))].sort();
  const options=(keys:string[], label:(key:string)=>string)=>keys.map(key=>`<option value="${esc(key)}">${esc(label(key))}</option>`).join("");
  return `<section id="classification-browser" aria-labelledby="classification-heading">
    <h3 id="classification-heading">${t("本体计算对象","Ontology calculations")}</h3>
    <div class="row">
      <div><label for="classification-method">${t("计算方法","Calculation method")}</label>
        <select id="classification-method"><option value="">${t("全部方法","All methods")}</option>${options(methods,classificationMethod)}</select></div>
      <div><label for="classification-axis">${t("静态 P/S/T 维度","Static P/S/T dimensions")}</label>
        <select id="classification-axis"><option value="">${t("全部维度","All dimensions")}</option>${options(axes,classificationAxis)}</select></div>
      <label class="check"><input id="classification-review" type="checkbox"> ${t("只看待复核","Only calculations that need review")}</label>
    </div>
    <label for="classification-object">${t("计算对象","Calculation")}</label>
    <select id="classification-object"></select>
    <small id="classification-count" role="status"></small>
    <div id="classification-object-detail"></div>
  </section>`;
}
function setupClassificationBrowser() {
  const select=$<HTMLSelectElement>("classification-object");
  if (!select) return;
  const method=$<HTMLSelectElement>("classification-method"), axis=$<HTMLSelectElement>("classification-axis");
  const review=$<HTMLInputElement>("classification-review");
  const showSelected=()=>{
    const selected=nodes.get(select.value);
    $("classification-object-detail").innerHTML=selected?
      button(t("在本体图谱中查看","View in ontology graph"),"select",selected.key,"link")+classificationDetail(selected.raw.classification):"";
  };
  const filterCalculations=()=>{
    const selected=select.value;
    const matches=[...nodes.values()].filter(({raw:{classification:c}})=>c &&
      (!method.value || c.method===method.value) && (!axis.value || c.axes===axis.value) &&
      (!review.checked || classificationReview(c)));
    select.disabled=!matches.length;
    select.replaceChildren(...matches.map(n=>{
      const name=displayName(n);
      return new Option(name===n.id?name:`${name} · ${n.id}`,n.key);
    }));
    if (matches.some(n=>n.key===selected)) select.value=selected;
    $("classification-count").textContent=t(`${matches.length} 个匹配`,`${matches.length} matching`);
    showSelected();
  };
  select.onchange=showSelected;
  method.onchange=axis.onchange=review.onchange=filterCalculations;
  filterCalculations();
}
function batchOrderRecommendation(order:CalculationReport["batchOrder"]) {
  if (order?.schema_version !== "calculation.batch_order.v1") return "";
  const reasons:Record<string,string> = {
    policy_candidates:t("P/PT 复用候选多于 S/ST。","There are more P/PT than S/ST reuse candidates."),
    scenario_candidates:t("S/ST 复用候选多于 P/PT。","There are more S/ST than P/PT reuse candidates."),
    tie:t("两组复用候选数量相同。","The two groups have equal candidate counts."),
    no_directional_candidates:t("没有已核实的 P/PT 或 S/ST 复用候选。","No validated P/PT or S/ST reuse candidates."),
    no_comparable_variation:t("尚未同时确认独立的保单和情景输入维度。","Independent policy and scenario input axes are not both confirmed."),
    missing:t("尚未保存第 4 步的分类计划。","No saved Step 4 classification plan."),
    stale:t("第 4 步的分类依据已失效。","The Step 4 classification evidence is stale."),
    unsupported:t("已保存的计划缺少受支持的复用和输入维度依据。","The saved plan lacks supported reuse and input-axis evidence."),
  };
  const candidates=order.evidence?.candidate_counts;
  const axes={policy:t("保单","Policy"),scenario:t("情景","Scenario")};
  const suggestion=order.available
    ? {policy_first:t("保单优先","Policy first"),scenario_first:t("情景优先","Scenario first"),
       keep_order:t("保留原序","Keep the input order")}[order.suggestion]
    : t("暂不可用","Unavailable");
  return `<section id="batch-order" aria-labelledby="batch-order-heading">
    <h3 id="batch-order-heading">${t("批量请求顺序建议","Batch request order")}</h3>
    <p><strong>${esc(suggestion)}</strong>
    ${order.outer && order.inner ? esc(t(` · 外层 ${axes[order.outer]}，内层 ${axes[order.inner]}`,
      ` · Outer loop ${axes[order.outer]}, inner loop ${axes[order.inner]}`)) : ""}</p>
    <p>${esc(reasons[order.reason_code] ?? "")}</p>
    ${candidates ? `<p>${t("复用候选对象","Reuse-candidate objects")} ·
      ${(["P","PT","S","ST"] as const).map(axis=>`${axis} ${esc(candidates[axis])}`).join(" · ")}</p>
      <p>${t("请核对实际批次是否有重复的保单或情景值，以及另一维度是否变化。候选数只表示潜在复用，提速需实测。单次请求的依赖和时间递推沿用原计算顺序。",
        "Check repeated policy or scenario values and variation of the other axis in your batch. Candidate counts describe potential reuse. Measure any speedup separately. Each request keeps its dependency and recurrence order.")}</p>` : ""}
    </section>`;
}
function calculationReport(r:CalculationReport) {
  const s=r.summary;
  const order=batchOrderRecommendation(r.batchOrder);
  if (!s && !r.markdown) return `${order}<p>${t("运行后可查看计算分类和优化建议。","Run this step to see calculation classifications and optimization opportunities.")}</p>`;
  const percent = new Intl.NumberFormat(studioLocale,{style:"percent",maximumFractionDigits:1});
  const rate = s?.total > 0 ? `${percent.format(s.previously_classified / s.total)} → ${percent.format(s.classified / s.total)}` : "";
  return `${order}${s?`<h3>${t("分类汇总","Classification summary")}</h3>
    ${rate?`<p>${t("结构识别率","Structure recognition rate")} <strong>${esc(rate)}</strong></p>`:""}
    <div class="row">${tag(t(`共 ${s.total} 个计算`, `${s.total} calculations`))}
    ${tag(t(`已分类 ${s.classified} 个`, `${s.classified} classified`))}
    ${tag(t(`已有方法 ${s.previously_classified} 个`, `${s.previously_classified} previously classified`))}
    ${tag(t(`原有分类中 ${s.ready} 个已观察且无已知风险`, `Of those previously classified, ${s.ready} were observed and have no known risks`))}</div>
    ${s.formula_families!=null?tag(t(`${s.formula_families} 个公式族`,`${s.formula_families} formula families`)):""}
    ${s.formula_templates!=null?tag(t(`${s.formula_templates} 个公式模板`,`${s.formula_templates} formula templates`)):""}`:""}
    ${classificationBrowser()}
    ${s?`${calculationAxes(s,percent)}
    <details><summary>${t("计算方法分布与优化机会","Calculation methods and optimization opportunities")}</summary>
    ${Object.keys(s.methods).length?matrixTable([t("计算方法","Calculation method"),t("数量","Count")],
      Object.entries(s.methods).map(([method,count])=>`<tr><td>${esc(classificationMethod(method))}</td><td>${esc(count)}</td></tr>`)):""}
    ${Object.keys(s.optimization_candidates ?? {}).length?`<h3>${t("优化建议","Optimization opportunities")}</h3>
      ${matrixTable([t("优化机会","Opportunity"),t("数量","Count")],Object.entries(s.optimization_candidates).map(([name,count])=>
        `<tr><td>${esc(classificationOpportunity(name))}</td><td>${esc(count)}</td></tr>`))}`:""}
    </details>`:""}
    ${r.markdown?`<details id="calculation-details"><summary>${t("查看完整分类报告","View the full classification report")}</summary></details>`:""}`;
}
function calculationAxes(s:CalculationReport["summary"],percent:Intl.NumberFormat) {
  if (!s.axes) return "";
  const rate=s.total ? `${percent.format(s.axes_previously_classified / s.total)} → ${percent.format(s.axes_classified / s.total)}` : "—";
  const pathCount=s.observed_path_axes_classified;
  const pathRate=s.observed && pathCount!=null ? `${percent.format(pathCount / s.observed)} (${pathCount}/${s.observed})` : "—";
  const policies=t("跨保单","Across policies"), scenarios=t("跨情景","Across scenarios");
  const shared=t("跨保单和情景","Across policies and scenarios");
  const axes: [CalculationAxis,string,string][]=[
    ["fixed",t("无 P/S/T 变化","No P/S/T variation"),shared],
    ["P",t("保单","Policy"),scenarios],
    ["S",t("情景","Scenario"),policies],
    ["T",t("投影时间","Projection time"),shared],
    ["PT",t("保单、投影时间","Policy and projection time"),scenarios],
    ["ST",t("情景、投影时间","Scenario and projection time"),policies],
    ["PS",t("保单、情景","Policy and scenario"),"—"],
    ["PST",t("保单、情景、投影时间","Policy, scenario and projection time"),"—"],
    ["review",t("待复核","Needs review"),"—"],
  ];
  return `<h3>${t("P/S/T 维度分类","P/S/T dimension classification")}</h3>
    <p>${t("维度分类率","Dimension classification rate")} <strong>${esc(rate)}</strong></p>
    <div class="row">
    ${tag(t(`已触发对象的静态分类 ${s.axes_observed_classified}/${s.observed}`,`Static classification of observed objects ${s.axes_observed_classified}/${s.observed}`))}
    ${tag(t(`待复核 ${s.axes.review ?? 0} 个`,`${s.axes.review ?? 0} need review`))}
    ${tag(t(`复用候选 ${s.reuse_candidates} 个`,`${s.reuse_candidates} reuse candidates`))}</div>
    ${pathCount==null?"":`<p>${t("已测路径维度分类率","Dimension classification rate on tested paths")} <strong>${esc(pathRate)}</strong> ·
      ${t("仅覆盖已测路径。复用需要另行核验运行时依赖和对应值。",
        "Covers tested paths only. Reuse requires separate verification of runtime dependencies and values.")}</p>`}
    <p>${t("第 5 步的工程批量试算记录实际复用次数。递推保留计算顺序。","Step 5 batch trials report actual reuse counts. Recurrences keep their calculation order.")}</p>
    <details><summary>${t("维度分布和潜在复用范围","Dimensions and potential reuse scope")}</summary>
    ${matrixTable([t("维度","Dimension"),t("含义","Meaning"),t("数量","Count"),t("潜在复用范围","Potential reuse scope")],
      axes.map(([axis,meaning,reuse])=>`<tr><td>${axis==="review"?"—":axis}</td><td>${esc(meaning)}</td><td>${esc(s.axes[axis] ?? 0)}</td><td>${esc(reuse)}</td></tr>`))}
    <p>${t("T 表示输出保留了投影时间轴。仅当输入和计算条件一致时，才可能在所示范围内复用。",
      "T means the output retains projection time. Reuse within these scopes requires matching inputs and calculation conditions.")}</p></details>`;
}
function codeStatistics(stats:StudioReport["codeStatistics"]) {
  if (!stats) return "";
  const format=new Intl.NumberFormat(studioLocale);
  const bindings=format.format(stats.formula_bindings), bodies=format.format(stats.formula_implementations);
  const original=format.format(stats.original_python_bytes), generated=format.format(stats.generated_python_bytes);
  const modules=stats.unique_formula_modules==null || stats.unique_pricing_modules==null?"":t(
    `独立公式模块 ${stats.unique_formula_modules} / ${stats.formula_modules} · 独立计算驱动 ${stats.unique_pricing_modules} / ${stats.pricing_modules}`,
    `Distinct formula modules ${stats.unique_formula_modules} / ${stats.formula_modules} · Distinct pricing drivers ${stats.unique_pricing_modules} / ${stats.pricing_modules}`);
  return `<p class="pad" id="code-statistics">${t(
    `${bindings} 个公式绑定 · ${bodies} 个生成的公式实现 · 公式与定价文件 ${original} → ${generated} 字节`,
    `${bindings} formula bindings · ${bodies} generated formula implementations · Formula and pricing files ${original} → ${generated} bytes`)}${modules?"<br>"+esc(modules):""}</p>`;
}
function comparisonSummary(c:StudioReport["comparison"],id="comparison-summary") {
  if (!c || c.cases==null) return "";
  const fmt=new Intl.NumberFormat(studioLocale);
  const metrics=[
    [t("情景","Cases"),c.cases], [t("输出比较次数","Output comparisons"),c.outputs],
    [t("公式比较次数","Formula comparisons"),c.formulas], [t("超差","Mismatches"),c.differences],
  ] as const;
  return `<div class="pad" id="${id}">
    <div class="row">${metrics.map(([label,n])=>n==null?"":tag(label+" · "+fmt.format(n))).join("")}</div>
    ${c.outcomes==null || c.covered==null?"":`<p>${t("全本体已观察的分支结果","Observed branch outcomes across the ontology")} · ${fmt.format(c.covered)} / ${fmt.format(c.outcomes)}</p>`}
  </div>`;
}

interface ReconciliationRow {
  target: string; indices?: number[]; business_keys?: unknown[]; address?: string;
  excel: unknown; python: unknown; delta?: number; matched?: boolean; abs_tol?: number; rel_tol?: number;
  reason?: string; source_reason?: string; indices_reason?: string; business_keys_reason?: string;
}
interface ReconciliationSample {kind: string; target?: string; address?: string; model?: unknown; excel?: unknown; reason?: string}
interface ReconciliationDetail {
  case_id?: string; scope: string; status: string; stage?: string; reason?: string; evidence_reason?: string;
  completed_case_count?: number; variant_id?: string; rows: ReconciliationRow[]; mismatch_count?: number;
  mismatch_examples: ReconciliationSample[]; truncated?: boolean;
  targets: {selector: string; label: string}[];
  first_divergence?: {status: string; reason?: string; address?: string; model?: unknown; excel?: unknown;
    targets?: string[]; affected_path_ids?: string[]; source_formula?: string; excel_formula?: string;
    function_reason?: string;
    mismatch?: ReconciliationSample; generated_function?: {name: string; module: string; line: number; code: string}};
  dependencies: Record<string, {configured?: {label: string; consumer_targets: string[]}[];
    active_reads?: {variable_id?: string; shared?: boolean; addresses: string[]}[]; reason?: string}>;
}
const reconciliationPages=new Map<string,{etag: string; detail: ReconciliationDetail}>();
function lastReconciliationFailure() {
  if (live.reconciliationJob) return "";
  if (live.failedReconciliationJob) sessionStorage.setItem(viewKey+".reconciliationFailure",live.failedReconciliationJob);
  return live.failedReconciliationJob || sessionStorage.getItem(viewKey+".reconciliationFailure") || "";
}
function resetReconciliation() {
  reconciliationPages.clear();
  const panel=$<HTMLDetailsElement>("reconciliation-detail");
  if (panel) {
    panel.open=false;
    panel.querySelector("[data-reconciliation-result]").replaceChildren();
  }
}
function reconciliationMessage(message: string) {
  const messages:Metadata={comparison_missing:t("回执未记录此项比较。","The receipt has no comparison for this output."),
    shape_mismatch:t("回执记录的形状与声明坐标不一致。","The receipt shape differs from the declared coordinates."),
    value_missing:t("回执缺少一侧的值。","One comparison value is missing."),
    tolerance_missing:t("回执未记录容差。","The receipt has no recorded tolerances."),
    keys_unavailable:t("未记录业务轴键。","Business axis keys were not recorded."),
    indices_unavailable:t("未记录逻辑索引。","Logical indices were not recorded."),
    source_unmapped:t("未绑定源单元格。","No source cell is bound."),
    active_trace_unavailable:t("缺少此输出的完整活动依赖证据。","Complete active dependency evidence is unavailable for this output."),
    case_receipt_unavailable:t("没有可用的单案回执。","No case receipt is available."),
    generated_function_unavailable:t("现有证据无法定位对应生成函数。","The receipt cannot locate a generated function for this cell."),
    first_divergence_unavailable:t("回执未记录首个差异。","The receipt has no first divergence.")};
  return message && (Object.hasOwn(messages,message) ? messages[message] : trStatus(message));
}
function reconciliationValue(value: unknown) {
  return value==null?t("未知","Unknown"):typeof value==="object" ? JSON.stringify(value) : String(value);
}
function reconciliationCell(address: string) {
  return address ? `<button type="button" class="link mono" data-reconciliation-cell="${esc(address)}">${esc(address)}</button>` : "";
}
function paintReconciliation(panel: HTMLElement, detail: ReconciliationDetail, target: string, r: StudioReport) {
  const scopes:Metadata={exact_cases:t("正式逐案对账","Formal case reconciliation"),
    saved_scenario:t("已保存情景","Saved scenario"),baseline_only:t("仅基线","Baseline only"),
    failed_run:t("本次执行失败","Current run failed")};
  const stages:Metadata={preflight:t("运行前检查","Preflight"),validate:t("验证 Python 模型","Validate Python model"),
    oracle:t("捕获 Excel 实算","Capture Excel calculation"),reconcile:t("对账比较","Reconcile"),
    finalize:t("汇总正式报告","Finalize")};
  const status=detail.status==="ready_for_review" ? t("对账通过","Reconciled") : detail.status==="evidence_missing" ?
    t("证据缺失","Evidence missing") : ["blocked","fail","failed","not_ready"].includes(detail.status) ? t("对账未通过","Reconciliation failed") :
      t("运行状态未知","Unknown execution status");
  const review=r.guide?.status==="recorded" || r.guide?.status==="approved" ? t("已记录批准","Approval recorded") :
    r.guide?.status==="rejected" ? t("已退回","Returned for changes") : t("待复核","Review pending");
  const first=detail.first_divergence, fn=first?.generated_function;
  const row=(x:ReconciliationRow)=>`<tr><td>${esc(detail.targets.find(item=>item.selector===x.target)?.label || x.target)}</td>
    <td>${esc(x.business_keys?.join(" · ") || "")}${x.indices!==null && x.indices!==undefined ?
      `<small class="mono">${esc(JSON.stringify(x.indices))}</small>` : ""}</td>
    <td>${reconciliationCell(x.address) || esc(reconciliationMessage(x.source_reason))}</td>
    ${[x.excel,x.python,x.delta,x.abs_tol,x.rel_tol].map(v=>`<td class="mono">${esc(reconciliationValue(v))}</td>`).join("")}
    <td>${x.matched==null ? t("未知","Unknown") : x.matched ? t("一致","Match") : t("超差","Mismatch")}
      ${[x.reason,x.indices_reason,x.business_keys_reason].filter(Boolean).map(reason=>`<small>${esc(reconciliationMessage(reason))}</small>`).join("")}</td></tr>`;
  const showDeps=(k:string)=>{
    const dep=detail.dependencies[k];
    if (!dep) return "";
    const active=dep.active_reads;
    return `<section><h4>${t("配置的消费目标","Configured consumer targets")}</h4>
      <p>${esc(dep.configured?.map(item=>`${item.label} (${item.consumer_targets.join(", ")})`).join(" · ") ||
        (dep.configured ? t("无","None") : t("未记录","Not recorded")))}</p>
      <h4>${t("源解释器实际读取","Observed source reads")}</h4>
      ${active?.length ? active.map(({addresses,shared,variable_id},index)=>`<details class="source-reads" data-output="${esc(k)}" data-group="${index}">
        <summary>${esc(variable_id || t("未映射输入","Unmapped input"))} · ${shared==null ? t("归属未知","Sharing unknown") :
          shared ? t("多个输出共享","Shared across outputs") : t("此输出专用","Exclusive to this output")} · ${addresses.length}</summary>
        <div></div></details>`).join("") :
        `<p>${esc(active ? t("没有输入读取。","No input reads.") : reconciliationMessage(dep.reason))}</p>`}</section>`;
  };
  panel.innerHTML=`<div class="row" role="status">${tag(scopes[detail.scope] || t("对账证据","Reconciliation evidence"))}
      ${tag(status)}${detail.scope==="failed_run" ? "" : tag(review)}
      ${detail.case_id ? tag(detail.case_id) : ""}${detail.variant_id ? tag(detail.variant_id) : ""}</div>
    ${detail.stage ? `<p>${esc(stages[detail.stage] || detail.stage)} · ${t("已完成情景","Completed cases")} ${esc(reconciliationValue(detail.completed_case_count))}</p>` : ""}
    ${[detail.reason,detail.evidence_reason].filter(Boolean).map(reason=>`<p>${esc(reconciliationMessage(reason))}</p>`).join("")}
    ${detail.rows.length ? `<div class="tbl"><table><thead><tr>${[t("业务输出","Business output"),t("业务键与索引","Business key and index"),
      t("源单元格","Source cell"),"Excel","Python",t("差值","Delta"),t("绝对容差","Absolute tolerance"),
      t("相对容差","Relative tolerance"),t("比较状态","Comparison")].map(v=>`<th>${v}</th>`).join("")}</tr></thead>
      <tbody>${detail.rows.map(row).join("")}</tbody></table></div>` : ""}
    ${detail.mismatch_count!=null ? `<p><strong>${t("整案差异总数","Total case mismatches")}</strong> · ${detail.mismatch_count}
      ${detail.truncated ? ` · ${t("样例最多显示 50 项","Up to 50 examples shown")}` : ""}</p>` : ""}
    ${first ? `<details id="reconciliation-first"><summary>${t("整案首个差异","First divergence in this case")}</summary>
      ${first.address ? `<p>${reconciliationCell(first.address)} · Excel ${esc(reconciliationValue(first.excel))} · Python ${esc(reconciliationValue(first.model))}</p>` : ""}
      ${first.reason ? `<p>${esc(reconciliationMessage(first.reason))}</p>` : ""}
      ${first.targets?.length ? `<p>${t("关联输出","Related outputs")} · ${esc(first.targets.join(" · "))}</p>` : ""}
      ${first.affected_path_ids?.length ? `<p>${t("影响路径","Affected paths")} · ${esc(first.affected_path_ids.join(" · "))}</p>` : ""}
      ${first.source_formula ? `<p>${t("源公式","Source formula")} · <code>${esc(first.source_formula)}</code></p>` : ""}
      ${first.excel_formula ? `<p>${t("Excel 公式","Excel formula")} · <code>${esc(first.excel_formula)}</code></p>` : ""}
      ${first.mismatch ? `<p>${esc(first.mismatch.target || first.mismatch.kind)} · Excel ${esc(reconciliationValue(first.mismatch.excel))}
        · Python ${esc(reconciliationValue(first.mismatch.model))}</p>` : ""}
      ${fn ? `<details><summary>${t("跳到生成函数","Go to generated function")} · <code>${esc(fn.name)}</code></summary>
        <p class="mono">${esc(fn.module)}:${fn.line}</p><pre>${esc(fn.code)}</pre></details>` :
        first.function_reason ? `<p>${esc(reconciliationMessage(first.function_reason))}</p>` : ""}</details>` : ""}
    ${detail.mismatch_examples.length ? `<details><summary>${t("整案差异样例","Case mismatch examples")} · ${detail.mismatch_examples.length}</summary><ul>
      ${detail.mismatch_examples.map(item=>`<li>${reconciliationCell(item.address)} ${esc(item.target || item.kind)} ·
        Excel ${esc(reconciliationValue(item.excel))} · Python ${esc(reconciliationValue(item.model))}</li>`).join("")}</ul></details>` : ""}
    ${target ? showDeps(target) : Object.keys(detail.dependencies).map(showDeps).join("")}`;
  panel.querySelectorAll<HTMLDetailsElement>(".source-reads").forEach(reads=>reads.ontoggle=()=>{
    if (reads.open) reads.querySelector("div").innerHTML ||= detail.dependencies[reads.dataset.output]
      .active_reads[Number(reads.dataset.group)].addresses.map(reconciliationCell).join(" ");
  });
}

function setupReconciliation(r: StudioReport) {
  const wrapper=$("reconciliation-panel"), failed=lastReconciliationFailure();
  wrapper.replaceChildren();
  if (!failed && !r.reconciliation) return;
  const cases=r.reconciliation?.cases || [];
  const options=(values:{value:string; label:string}[])=>values.map(item=>
    `<option value="${esc(item.value)}">${esc(item.label)}</option>`).join("");
  wrapper.innerHTML=`<details id="reconciliation-detail" class="pad"><summary>${t("正式对账明细","Formal reconciliation details")}</summary>
    <div class="row"><label${failed && r.reconciliation ? "" : " hidden"}>${t("对账记录","Reconciliation record")}
      <select id="reconciliation-record">${failed ? `<option value="failed">${t("本次执行失败","Current run failed")}</option>` : ""}
        ${r.reconciliation ? `<option value="saved">${t("已保存报告","Saved report")} · R${r.revision}</option>` : ""}</select></label>
      <label hidden>${t("情景","Case")} <select id="reconciliation-case">${options(cases.map(value=>({value,label:value})))}</select></label>
      <label hidden>${t("业务输出","Business output")} <select id="reconciliation-target"></select></label></div>
    <section aria-live="polite" data-reconciliation-result></section></details>`;
  const details=$<HTMLDetailsElement>("reconciliation-detail"), result=details.querySelector<HTMLElement>("[data-reconciliation-result]");
  const record=$<HTMLSelectElement>("reconciliation-record"), scenario=$<HTMLSelectElement>("reconciliation-case");
  const target=$<HTMLSelectElement>("reconciliation-target");
  const setTargets=(names:ReconciliationDetail["targets"], picked:string)=>{
    const all=record.value==="failed" || !r.reconciliation?.targets.length;
    target.innerHTML=options([...(all && names.length ? [{value:"",label:t("全部输出","All outputs")}] : []),
      ...names.map(item=>({value:item.selector,label:item.label}))]);
    if ((all && !picked) || names.some(item=>item.selector===picked)) target.value=picked;
    target.parentElement.hidden=!names.length;
  };
  let request:AbortController;
  function chooseRecord() {
    const saved=record.value==="saved";
    scenario.parentElement.hidden=!saved || !cases.length;
    setTargets(saved ? (r.reconciliation?.targets || []).map(selector=>({selector,label:selector})) : [],target.value);
    void load();
  }
  async function load() {
    request?.abort();
    result.replaceChildren();
    if (!details.open) return;
    const loading=new AbortController();
    request=loading;
    const picked=target.value, grant=mcpGrant;
    const current=()=>details.isConnected && details.open && !loading.signal.aborted && grant===mcpGrant;
    const parameters=new URLSearchParams({project:live.project});
    if (record.value==="failed") parameters.set("job_id",failed);
    else {
      parameters.set("manifest",live.manifest);
      parameters.set("revision",String(r.revision));
      parameters.set("report_sha",r.jsonSha256);
      if (scenario.value) parameters.set("case_id",scenario.value);
    }
    if (picked) parameters.set("target",picked);
    const key=JSON.stringify([live.token,grant,parameters.toString()]);
    const cached=reconciliationPages.get(key);
    const headers:Metadata={"X-Studio-Token":live.token};
    if (grant) headers["X-Studio-Grant"]=grant;
    if (cached?.etag) headers["If-None-Match"]=cached.etag;
    result.textContent=t("正在加载对账证据…","Loading reconciliation evidence…");
    try {
      const response=await fetch("/api/reconciliation-detail?"+parameters,{headers,signal:loading.signal});
      if (!current()) return;
      const detail=response.status===304 && cached ? cached.detail : await response.json() as ReconciliationDetail & {error?:string};
      if (!current()) return;
      if (!response.ok && response.status!==304) throw Error((detail as {error?:string}).error || String(response.status));
      reconciliationPages.delete(key);
      if (reconciliationPages.size>=8) reconciliationPages.delete(reconciliationPages.keys().next().value);
      reconciliationPages.set(key,{etag:response.headers.get("ETag"),detail});
      if (detail.targets.length || record.value==="failed") setTargets(detail.targets,picked);
      paintReconciliation(result,detail,picked,r);
    } catch (error) {
      if (!current()) return;
      reconciliationPages.delete(key);
      result.textContent=trStatus((error as Error).message);
    }
  }
  details.ontoggle=()=>void load();
  record.onchange=chooseRecord;
  scenario.onchange=target.onchange=()=>void load();
  result.onclick=event=>{
    const cell=(event.target as Element).closest<HTMLButtonElement>("[data-reconciliation-cell]");
    if (cell) openExcelView("",cell.dataset.reconciliationCell);
  };
  chooseRecord();
}

function outputScopeSummary(comparison:StudioReport["comparison"]) {
  if (comparison?.cases==null) return "";
  const scope=comparison.outputScope;
  const title=t("本次合同的验证范围");
  const limit=t("数值对账的结论仅适用于已验证的情景和计算路径。本体仍包含其他计算和分支。");
  if (!scope) return `<section class="pad" id="output-validation-scope"><h3>${title}</h3>
    <p>${t("此版本的报告未记录按输出追溯的验证范围或独立补测。")}</p><p>${limit}</p></section>`;
  const fmt=new Intl.NumberFormat(studioLocale);
  const number=(n:number)=>fmt.format(n);
  const tested=scope.supplement;
  const supplemental=!tested ? t("报告未记录补测结果","No supplemental test result is recorded") :
    tested.status==="not_run" ? t("未运行补测") :
    (tested.status==="pass"?t("补测通过"):t("补测未通过")) + " · " + t(
      `${number(tested.matched)} / ${number(tested.cases)} 个情景数值一致 · 新发现的单个分支结果 ${number(tested.new_branches)}`,
      `${number(tested.matched)} / ${number(tested.cases)} cases with matching values · Newly observed individual branch outcomes ${number(tested.new_branches)}`) +
    (scope.new_branch_path_count==null?"":" · "+t(
      `此前未见的分支与动态范围组合 ${number(scope.new_branch_path_count)}`,
      `Previously unobserved combinations of branches and dynamic ranges ${number(scope.new_branch_path_count)}`));
  return `<section class="pad" id="output-validation-scope"><h3>${title}</h3>
    <p><strong>${t("合同输出")}</strong> · ${Object.entries(scope.targets).map(([name,address])=>
      `${esc(name)} <code>${esc(address)}</code>`).join(" · ")}</p>
    <p>${t(
      `涉及的计算 ${number(scope.calculation_count)} / ${number(scope.ontology_calculations)} · 各案合计 ${number(scope.formula_addresses)} 个不同公式单元格`,
      `Calculations exercised ${number(scope.calculation_count)} / ${number(scope.ontology_calculations)} · ${number(scope.formula_addresses)} distinct formula cells across cases`)}</p>
    <p>${t(
      `涉及的分支位置 ${number(scope.active_sites)} / ${number(scope.catalog_sites)} · 源公式追踪与 Python 模型一致的分支结果 ${number(scope.observed_outcomes)} / ${number(scope.required_outcomes)}。Excel 实算核对输出和公式数值。`,
      `Branch sites exercised ${number(scope.active_sites)} / ${number(scope.catalog_sites)} · Branch outcomes matching between the source formula trace and the Python model ${number(scope.observed_outcomes)} / ${number(scope.required_outcomes)}. Excel recalculation checks output and formula values.`)}</p>
    <p>${t(
      `正式情景中未观察到的分支结果 ${number(scope.unobserved_outcomes)} · 独立异常测试验证的回退分支 ${number(scope.verified_fallbacks)}`,
      `Branch outcomes unobserved in formal cases ${number(scope.unobserved_outcomes)} · Fallback outcomes verified by separate fault tests ${number(scope.verified_fallbacks)}`)}</p>
    <p><strong>${t("独立探索性补测","Separate exploratory tests")}</strong> · ${supplemental}${t(
      "。生成包的支持范围以正式情景为准。", ". The generated package supports the formal cases.")}</p><p>${limit}</p>
  </section>`;
}
function showBranchGaps(el:HTMLElement,c:StudioReport["branchGaps"]) {
  const gaps=c.gaps || [], fmt=new Intl.NumberFormat(studioLocale);
  const fallback=gaps.filter(g=>g.arm.endsWith("/fallback")).length;
  el.innerHTML=`<h3>${t("上次逐案对账 · 分支验证未通过","Last case comparison · Branch coverage incomplete")}</h3>
    <p>${t(`另有 ${c.exceptions} 项异常测试通过，未计入正常分支覆盖。仍有 ${fmt.format(gaps.length)} 个分支结果缺少依据。`,
           `${c.exceptions} separate fault tests passed. They are excluded from normal coverage. Evidence is missing for ${fmt.format(gaps.length)} outcomes.`)}</p>
    <p>${t(`回到第 3 步补充情景。涉及异常回退的 ${fallback} 项需要实际触发或单独测试。其他分支若不属于本次范围，需逐项说明原因并复核。`,
           `Add cases in Step 3. The ${fallback} missing fallbacks require an actual case or a separate fault test. For each other out-of-scope outcome, document and review the reason.`)}</p>
    <div class="row"><label>${t("查找单元格或公式","Find cell or formula")} <input type="search" id="gap-search"></label>
      <label><input type="checkbox" id="gap-errors"> ${t("只看异常回退","Fallbacks only")}</label></div>
    <div class="row"><span role="status"></span><button type="button" id="gap-more"></button></div>
    <div class="tbl"><table><thead><tr><th>${t("单元格","Cell")}</th>
      <th>${t("缺少的分支","Missing outcome")}</th><th>${t("公式对象","Formula object")}</th></tr></thead><tbody></tbody></table></div>`;
  const search=$<HTMLInputElement>("gap-search"), errors=$<HTMLInputElement>("gap-errors");
  const outcomes:Metadata={true:t("条件成立","True"),false:t("条件不成立","False"),normal:t("正常路径","Normal path"),fallback:t("异常回退","Fallback")};
  const more=$<HTMLButtonElement>("gap-more");
  let expanded=false;
  const draw=()=>{
    const q=search.value.trim().toLowerCase();
    const rows=gaps.filter(g=>(!errors.checked || g.arm.endsWith("/fallback")) && (g.cell+" "+g.arm).toLowerCase().includes(q));
    more.hidden=rows.length<=50;
    more.textContent=expanded?t("收起","Collapse"):t("展开全部","Show all");
    el.querySelector('[role="status"]').textContent=t(`匹配 ${rows.length} 项`,`${rows.length} matches`);
    el.querySelector("tbody").innerHTML=(expanded ? rows : rows.slice(0,50)).map(g=>{
      const [object,branch]=g.arm.split("/");
      return `<tr><td>${esc(g.cell)}</td><td>${esc(outcomes[branch] || branch || g.arm)}</td><td class="mono">${esc(object)}</td></tr>`;
    }).join("");
  };
  more.onclick=()=>{ expanded=!expanded; draw(); };
  search.oninput=errors.onchange=draw;
  draw();
}
interface ExecutionAdvice {
  status: "suggested" | "blocked";
  reason: string; reason_zh: string; evidence_time: string | null; request_count: number | null;
  request: {memory_bytes: number | null} | null;
  decision: {selected: string | null} | null;
  options?: {id:string; detail:string; scope:string; reason_code?:string}[];
  action: {id: string; plan: string; request: {workers: number}} | null;
  reuse: {changed_axes: Record<string,string | null>; held_axes: string[]; held_inputs: string[]} | null;
  limits?: {evidence: string; acceptance: string};
  resource: {
    launch_bytes: number; guard_scope: string | null; effective: {basis: string[]; reason: string};
  } | null;
}
function executionMib(bytes:number) {
  return new Intl.NumberFormat(studioLocale,{maximumFractionDigits:2}).format(bytes/1048576)+" MiB";
}
function executionAdviceDetails(advice:ExecutionAdvice) {
  const resources=advice.resource;
  const changes=Object.entries(advice.reuse?.changed_axes ?? {});
  const names:Metadata={"python.cpu.full":"Python CPU",formualizer:"Formualizer",research_cuda:"CUDA"};
  const scopes:Metadata={formal_trial:t("正式流程工程试算","Formal workflow trial"),
    explicit_comparison:t("显式对照","Explicit comparison"),research:t("隔离研究","Isolated research")};
  const details:Metadata={full:t("完整单元格证据","Full cell evidence"),summary:t("摘要","Summary"),
    finite_numeric:t("有限数值输出","Finite numeric output")};
  const reasons:Metadata={
    detail_unavailable:t("此对照无法提供完整单元格证据。","The comparison does not provide full cell evidence."),
    explicit_comparison:t("请使用现有的显式 Formualizer 对照操作。","Use the existing explicit Formualizer comparison action."),
    research_only:t("请使用单独授权的研究入口及其已验证包。","Use the separately authorized research entry point and its verified package."),
  };
  const options=(advice.options ?? []).map(option=>{
    const reason=option.reason_code && (reasons[option.reason_code] ?? option.reason_code);
    return `<li data-execution-option="${esc(option.id)}"><strong>${esc(names[option.id] ?? option.id)}</strong>
      · ${esc(scopes[option.scope] ?? option.scope)} · ${esc(details[option.detail] ?? option.detail)}
      ${reason ? ` · ${esc(reason)}` : ""}</li>`;
  });
  return `<p role="status">${esc(t(advice.reason_zh,advice.reason))}</p>
    <p>${t("审批证据时间","Approval evidence time")} ·
      ${esc(advice.evidence_time ?? t("待核实","Unverified"))}</p>
    ${advice.limits?.acceptance==="separate_excel_reconciliation" ? `<p>
      ${t("工程试算保留原序和完整单元格证据。正式验收需另做 Excel 对账。",
        "The engineering trial preserves original order and full cell evidence. Formal acceptance requires separate Excel reconciliation.")}</p>` : ""}
    ${advice.decision?.selected ? `<p>${t("建议策略","Suggested strategy")} · <code>${esc(advice.decision.selected)}</code>
      · ${t(`${advice.request_count} 个已批准情景`,`${advice.request_count} approved cases`)}</p>` : ""}
    ${options.length ? `<h4>${t("候选方案","Execution options")}</h4><ul>${options.join("")}</ul>` : ""}
    ${resources ? `<p>${t("用户内存上限","Requested memory limit")} ·
      ${advice.request?.memory_bytes == null ? t("自动","Automatic") : esc(executionMib(advice.request.memory_bytes))}</p>
      <p>${t("当次可预留内存","Memory available to reserve")} · ${esc(executionMib(resources.launch_bytes))}
      · ${esc(resources.effective.basis.join(", "))}</p>
      <p>${t("实际占用和性能待运行后核对。","Actual usage and performance require execution.")}</p>` : ""}
    ${changes.length ? `<p>${t("经批准的变化维度","Axes of approved changes")} · ${changes.map(([name,axis])=>
      esc(`${name} ${axis ?? t("待核实","Unverified")}`)).join(" · ")}
      ${advice.reuse.held_axes.length ? ` · ${t("保留维度","Held axes")} ${esc(advice.reuse.held_axes.join(", "))}` : ""}</p>
      <p>${t("未变更的已批准输入","Approved inputs held fixed")} ·
      ${esc(advice.reuse.held_inputs.join(", ") || t("无","None"))}</p>` : ""}`;
}
function showExecutionAdvice() {
  modal(t("执行方式建议","Execution advice"),`<form id="execution-advice-form">
    <label>${t("引擎","Engine")}<select name="engine"><option value="auto">${t("自动","Automatic")}</option>
    <option value="python">Python CPU</option><option value="gpu">${t("必须用 GPU","Require GPU")}</option>
    <option value="formualizer">Formualizer</option></select></label>
    <label>${t("CPU 工作进程数","CPU worker count")} <select name="workers">
    ${[1,2,3,4].map(n=>`<option>${n}</option>`).join("")}</select></label>
    <label>${t("内存上限（MiB，留空则自动）","Memory limit (MiB, blank for automatic)")}
    <input name="memory" type="number" min="0" max="8589934591" step="1"></label>
    <label>${t("明细","Detail")}<select name="detail"><option value="full">${t("完整单元格证据","Full cell evidence")}</option>
    <option value="summary">${t("摘要","Summary")}</option></select></label>
    <label>${t("变化的输入逻辑名（可选，逗号分隔）","Changed input names (optional, comma-separated)")}
    <input name="changes" type="text"></label>
    <label class="check"><input name="trial" type="checkbox"> ${t("准备受控试算","Prepare a guarded trial")}</label>
    <div class="row">${button(t("关闭","Close"),"close")}<button class="primary">${t("查询","Check")}</button></div>
    <div id="execution-advice-result" aria-live="polite"></div></form>`);
  const form=$<HTMLFormElement>("execution-advice-form"), panel=$("execution-advice-result");
  let revision=0;
  form.oninput=()=>{revision++;panel.replaceChildren();};
  form.onsubmit=async event=>{
    event.preventDefault();
    const current=++revision, values=new FormData(form), memory=String(values.get("memory"));
    const request={manifest:live.manifest, request_set:"approved", engine:values.get("engine"),
      detail:values.get("detail"), purpose:values.has("trial")?"trial":"explain",
      workers:Number(values.get("workers")), memory_bytes:memory===""?null:Number(memory)*1048576,
      changes:String(values.get("changes")).split(/[,，]/).map(value=>value.trim()).filter(Boolean)};
    panel.textContent=t("正在核对当前证据…","Checking current evidence…");
    try {
      const advice=await api<ExecutionAdvice>("/api/execution-advice",{project:live.project,request});
      if (current!==revision || !form.isConnected) return;
      panel.innerHTML=executionAdviceDetails(advice);
      const action=live.actions.find(item=>item.id==="calculation-batch" && !item.disabledReason);
      if (action && advice.action) {
        const ready=document.createElement("button");
        ready.type="button";
        ready.textContent=t("查看试算并确认","Review and confirm trial");
        ready.onclick=()=>{
          if (jobBusy) return tell(t("当前项目有任务正在执行","A project task is already running"));
          workflowAction(action,false,advice.action);
        };
        panel.append(ready);
      }
    } catch (error) {
      if (current===revision) panel.textContent=trStatus((error as Error).message);
    }
  };
}
type TrialPhase = "serial" | "batch";
interface TrialExecution {
  schema_version:string; actual_strategy:string; actual_workers:number; requested_memory_bytes:number|null;
  revalidated_resource:Record<TrialPhase,{effective:{effective_bytes:number; basis:string[]}}>;
  actual_resource:Partial<Record<TrialPhase,{scope:string; ceiling_bytes:number;
    coordinator_bytes_at_finish?:number; coordinator_peak_rss_bytes?:number}>> & {tree_peak_bytes:number|null};
}
function trialExecutionDetails(receipt:TrialExecution) {
  const scopes:Metadata={
    trial_tree_private_commit:t("试算进程树私有提交量","Trial process tree private commit"),
    sum_of_trial_process_address_space:t("试算进程地址空间总额","Sum of trial process address space"),
    user:t("用户上限","User limit"), system:t("系统内存","System memory"),
  };
  const unknown=t("未测量","Not measured");
  const requested=receipt.requested_memory_bytes == null ? t("自动","Automatic") : executionMib(receipt.requested_memory_bytes);
  const bytes=(value:number|null|undefined)=>value == null ? unknown : executionMib(value);
  const rows=(["serial","batch"] as const).map(phase=>{
    const budget=receipt.revalidated_resource?.[phase]?.effective;
    const guard=receipt.actual_resource?.[phase];
    return `<tr><th scope="row">${phase==="serial"?t("串行对照","Serial reference"):t("批量试算","Batch trial")}</th>
      <td>${esc(bytes(budget?.effective_bytes))}
        ${budget?.basis?.length?" · "+esc(budget.basis.map(scope=>scopes[scope] ?? scope).join(", ")):""}</td>
      <td>${esc(bytes(guard?.ceiling_bytes))}
        ${guard?.scope?" · "+esc(scopes[guard.scope] ?? guard.scope):""}</td>
      <td>${guard?.coordinator_bytes_at_finish != null
        ? esc(`${t("协调进程结束时私有提交量","Coordinator private commit at finish")} · ${bytes(guard.coordinator_bytes_at_finish)}`)
        : guard?.coordinator_peak_rss_bytes != null
          ? esc(`${t("协调进程峰值常驻内存","Coordinator peak RSS")} · ${bytes(guard.coordinator_peak_rss_bytes)}`) : esc(unknown)}</td></tr>`;
  });
  return `<details class="batch-execution"><summary>${t("试算执行回执","Trial execution receipt")}</summary>
    <p>${t("实际策略","Actual strategy")} · <code>${esc(receipt.actual_strategy)}</code>
      · ${t("实际工作进程数","Actual workers")} ${esc(receipt.actual_workers)}</p>
    <p>${t("用户内存上限","Requested memory limit")} · ${esc(requested)}</p>
    ${matrixTable([t("阶段","Phase"),t("执行前重验额度及来源","Revalidated budget and source"),
      t("实际守卫上限及作用域","Applied guard ceiling and scope"),t("实际占用","Observed usage")],rows)}
    <p>${t("进程树内存峰值","Process tree memory peak")} · ${esc(bytes(receipt.actual_resource?.tree_peak_bytes))}</p>
    </details>`;
}
function calculationBatch(result:CalculationReport["batch"]) {
  const action=live?.actions.find(a=>a.id==="calculation-batch" && !a.disabledReason);
  const advice = live?.project ? button(t("执行方式建议","Execution advice"),"execution-advice")
    : data.executionAdvice ? executionAdviceDetails(data.executionAdvice) : "";
  if (!action && !result) return advice ? `<section class="pad" id="execution-advice">${advice}</section>` : "";
  const duration=result && new Intl.NumberFormat(studioLocale,{maximumFractionDigits:3}).format(result.seconds);
  const reuseByAxes=Object.entries(result?.formulaReusesByAxes ?? {}).filter(([,count])=>count>0)
    .map(([axis,count])=>`${axis==="exact"?t("依赖相同","Matching dependencies"):axis} ${count}`).join(" · ");
  return `<section class="pad" id="calculation-batch" aria-labelledby="calculation-batch-heading">
    <h3 id="calculation-batch-heading">${t("工程批量试算","Engineering batch trial")}</h3>
    <p>${t("计算已确认的请求，并逐项对照同一模型的串行结果。正式验证仍使用 Excel 逐案对账。",
      "Run the confirmed requests and compare each result with the same model's serial execution. Formal validation uses case-by-case Excel reconciliation.")}</p>
    ${advice}${action?button(action.label,"run-action",action.id):""}
    ${result?`<p>${t(`最近一次成功试算中，${result.matched}/${result.cases} 个情景与串行结果一致，共核对 ${result.outputs} 个输出值。`,
      `In the last successful trial, ${result.matched}/${result.cases} cases matched serial results across ${result.outputs} output values.`)}</p>
    <div class="row">
    ${tag(t(`CPU 进程使用 ${result.workersUsed} 个，选择 ${result.workers} 个`,`CPU workers used ${result.workersUsed}, requested ${result.workers}`))}
    ${tag(t(`公式结果复用 ${result.formulaReuses} 次`,`${result.formulaReuses} formula result reuses`))}
    ${tag(t(`相同请求复用 ${result.requestReuses} 次`,`${result.requestReuses} repeated request reuses`))}
    ${tag(t(`批处理含启动用时 ${duration} 秒`,`Batch time including startup ${duration} s`))}</div>
    ${reuseByAxes?`<p>${t("实际公式复用分布","Actual formula reuse by dimension")} · ${esc(reuseByAxes)}</p>`:""}
    ${result.execution ? trialExecutionDetails(result.execution) : ""}`:""}
    </section>`;
}
function paintDependencies(panel:HTMLElement,focus?:GraphNode,nameFor=displayName) {
  const outputs=Object.keys(model.outputs).map(id=>nodes.get("output:"+id)).sort((a,b)=>a.raw.result_order-b.raw.result_order);
  const selected=focus || outputs[0];
  if (!selected) return;
  const n=selected.type==="output" && selected.up.length===1?selected.up[0].node:selected;
  const card=(o:GraphNode)=>`<button class="flow-card ${o.type}" data-action="select" data-value="${esc(o.key)}">
    <strong>${esc(nameFor(o))}</strong><small>${o.type==="output"?t("输出")+" · ":""}${esc(o.sources[0]||t(types[o.type]))}</small></button>`;
  const column=(label:string,items:GraphNode[])=>`<div class="flow-stack"><small>${label} · ${items.length}</small>
    ${items.slice(0,5).map(card).join("")}${items.length>5?button(t("查看全部","See all"),"select",n.key,"link"):""}</div>`;
  const embedded=data.ontologyProvenance.kind==="embedded";
  panel.innerHTML=`<div class="bar"><div class="tabs">${outputs.map(o=>`<button data-output="${esc(o.key)}" class="${o===selected?"active":""}">${esc(nameFor(o))}</button>`).join("")}</div>
    ${tag(embedded?"第 3 步内嵌本体":sourceTitle,embedded?"good":"warn")}</div>
    <div class="flow-map">${column(t("直接上游","Direct inputs"),n.up.map(x=>x.node))}
    <span>→</span><div class="flow-stack focal"><small>${esc(t(types[n.type]))}</small>${card(n)}</div><span>→</span>
    ${column(t("直接下游","Direct uses"),n.down.map(x=>x.node))}</div>
    <div class="bar"><small>${t("点击对象查看完整依赖","Select an object to inspect its dependencies")}</small>${tag(t(`${model.case_ids.length} 个情景`,`${model.case_ids.length} cases`))}</div>`;
  for (const b of panel.querySelectorAll<HTMLButtonElement>("[data-output]"))
    b.onclick=()=>paintDependencies(panel,nodes.get(b.dataset.output),nameFor);
}

// Render the linear Mermaid module chains emitted by Steps 6 and 7 without external scripts.
function renderFlows(parent:HTMLElement) {
  for (const pre of parent.querySelectorAll<HTMLElement>("pre.mermaid-source")) {
    const lines=pre.textContent.trim().split(/\r?\n/).map(s=>s.trim()).filter(Boolean);
    if (lines.shift()!=="flowchart LR") continue;
    const names=new Map<string,string>();
    while (lines.length) {
      const match=lines[0].match(/^(\w+)\["([^"]+)"\]$/);
      if (!match) break;
      names.set(match[1],match[2]);lines.shift();
    }
    const order=lines.length?lines[0].split(/\s*-->\s*/):[...names.keys()];
    if (lines.length>1 || order.length!==names.size || !names.size || order.some(k=>!names.has(k))) continue;
    const box=document.createElement("details");
    box.innerHTML=`<summary data-mermaid-source>${t("查看 Mermaid 源码","Mermaid source")}</summary>`;
    pre.before(box);box.append(pre);
    box.insertAdjacentHTML("beforebegin",`<div class="module-flow">${order.map(k=>`<b>${esc(names.get(k))}</b>`).join("<span>→</span>")}</div>`);
  }
}
async function showJson(panel:HTMLElement,r:StudioReport,boundary:boolean) {
  panel.textContent=t("正在加载报告…","Loading report…");
  const params=new URLSearchParams({stage:boundary?"boundary":String(r.stage),kind:"json",sha:r.jsonSha256});
  if (r.revision) params.set("revision",String(r.revision));
  try {
    const response=await fetchRecord(params);
    const value=await response.json();
    if (!panel.isConnected) return;
    panel.replaceChildren();
    jsonRow(panel,r.schemaVersion||"JSON",value,true);
  } catch(e) {
    panel.textContent=trStatus(e.message);
    delete panel.dataset.ready;
  }
}
function jsonRow(parent:HTMLElement,key:string,value:unknown,open=false) {
  if (!value || typeof value!=="object") {
    const row=document.createElement("p");
    row.innerHTML=`<b>${esc(key)}</b>　${esc(JSON.stringify(value))}`;
    parent.append(row);
    return;
  }
  const keys=Object.keys(value), item=document.createElement("details");
  item.innerHTML=`<summary>${esc(key)} <small>${Array.isArray(value)?"[ ]":"{ }"} · ${keys.length}</small></summary>`;
  let count=0;
  function more() {
    const end=Math.min(count+50,keys.length);
    while (count<end) {
      const k=keys[count++];
      jsonRow(item,k,(value as Record<string,unknown>)[k]);
    }
    if (count<keys.length) {
      const next=document.createElement("button");
      next.dataset.jsonMore="";
      next.textContent=t("继续展开","Show more");
      next.onclick=()=>{ next.remove();more(); };
      item.append(next);
    }
  }
  item.ontoggle=()=>{ if (item.open && !count) more(); };
  parent.append(item);
  item.open=open;
}

// Handle explicit viewing requests only. Questions, changes and approvals stay with Codex.
// A generated answer may reuse the same screen as a stored artifact.
function requestedVisual(message:string) {
  if (/不(?:用|要|必)|别(?:画|展示)|无需|只(?:想|要)?(?:问|解释)|\b(?:don't|without|do not)\b/i.test(message)) return false;
  return /(?:在|到|放|投).{0,5}(?:中间|屏幕|展示区|显示屏)|(?:生成|做|整理|画|列|绘制|展示|显示|对比|输出).{0,80}(?:表格|对比表|汇总表|清单|图表|流程图|关系图|示意图|依赖图|mermaid|json|报告)|(?:用|以)(?:表格|图表|流程图|mermaid|json).{0,10}(?:展示|显示|列出|呈现|说明)|\b(?:draw|plot|render|visualize)\b|\b(?:make|create|generate|show|display|put)\b.*\b(?:table|diagram|flowchart|screen|center|json|report)\b/i.test(message);
}
function requestDisplay(message:string) {
  if (!live?.project || !/^(?:请|帮我|能否|可以|麻烦|给我|想|我想|please\s+)*(?:展示|显示|打开|查看|看看|看一下|看下|看|切到|show\b|open\b|display\b|view\b)/i.test(message)
      || /[？?]|为什么|怎么|是否|问题|有没有|哪里|原因|有哪些|如何|能不能|修改|编辑|设置|生成|复核一下|(?<!已)(?<!未)提交|并且|然后|解释|分析一下|\b(?:why|how|what|where|which|issues?|problems?|edit|change|explain|submit|approve|generate)\b/i.test(message)) return false;
  if (/(上一条|刚才的|上一个|last (answer|response)|previous (answer|response))/.test(message.toLowerCase())) {
    const recent=conversationUI?.lastAnswer();
    const previous=recent?{role:"assistant" as const,content:recent}:
      live.messages.findLast(m=>m.role==="assistant" && !/^(已展示|Showing) · /.test(m.content));
    if (!previous) return false;
    projectMessage(previous);
    $<HTMLTextAreaElement>("codex-input").value="";
    return true;
  }
  if (/对比|汇总表|差异|比较|区别|分析结果|\b(?:compare|comparison|differences?)\b/i.test(message)
      || (/表格|\btable\b/i.test(message) && !/情景|矩阵|cases|scenarios|matrix/i.test(message))) return false;
  const stage=message.match(/(?:第\s*([1-8一二三四五六七八])\s*步|(?:step|stage)\s*([1-8])\b)/i);
  const token=stage?.[1] || stage?.[2];
  let index=token?stageOrder[(Number(token)||"一二三四五六七八".indexOf(token)+1)-1]:typeof page==="number"?page:2;
  const boundary=/输入边界|input boundary/i.test(message);
  const matrix=/情景|矩阵|输入输出|scenario|matrix|cases/i.test(message);
  const graph=/本体|ontology|依赖|上下游|计算关系|dependencies|dependency|upstream|downstream/i.test(message);
  const flow=/mermaid|流程图/i.test(message);
  const replay=/独立实算|独立对账|independent recalculation/i.test(message);
  const batchTrial=data.origin==="native" && /批量试算|batch trial/i.test(message);
  const classification=data.origin==="native" && /计算分类|分类与优化|优化计划|优化建议|classification|optimization (?:plan|opportunities)|P\/S\/T/i.test(message);
  const excel=/excel|工作表/i.test(message);
  const progress=data.origin==="native" && /流程进度|全部进度|整体进度|工作流进度|workflow progress|overall progress/i.test(message);
  let kind=progress?"progress":replay?"replay":/json/i.test(message)?"json":/审批记录|审批历史|approvals?|decisions?/i.test(message)?"approvals":
    /证据|evidence/i.test(message)?"evidence":boundary || flow || batchTrial || classification || /报告|report/i.test(message)?"report":matrix?"matrix":graph?"overview":"";
  if (!kind && !stage && !excel) return false;
  if (!stage && (boundary || matrix || graph || excel || /设计报告|design report/i.test(message))) index=2;
  if (replay && !stage) index=4;
  if (classification && !stage) index=calculationPage;
  if (batchTrial && !stage) index=3;
  if (!stageOrder.includes(index)) return false;
  workspace?.home();
  const r=stageReport(index);
  let title="", found=false;
  if ((r.boundaryOnly || !r.revision) && /设计报告|design report/i.test(message)) {
    tell(t("尚未提交设计报告。可在第 3 步预览。","No submitted design report. Preview it in Step 3."));
    return true;
  }
  if (kind==="overview") {
    const query=message.replace(/^(?:请|帮我|能否|可以|麻烦|给我|想|我想|please\s+)*(?:展示|显示|打开|查看|看看|看一下|看下|看|切到|show|open|display|view)/i,"")
      .replace(stage?.[0]||"","").replace(/(?:依赖关系|依赖图|依赖|计算关系|上下游|本体图谱|本体|图谱|的|关系图|\b(?:dependencies|dependency|of|for|graph|ontology|upstream|downstream|me|the)\b)/gi," ").trim();
    if (!query && current && /本体|ontology/i.test(message)) {
      show("graph"); title=t("本体图谱"); found=true;
    } else if (current) {
      const match=(n:GraphNode)=>[displayName(n),n.id,...n.sources].some(s=>s.toLowerCase()===query.toLowerCase());
      const matches=query?[...nodes.values()].filter(match):[current];
      const objects=matches.filter(n=>n.type!=="output");
      const n=objects.length===1?objects[0]:matches.length===1?matches[0]:undefined;
      if (n) {
        show(2); found=displayPane("overview",n); title=displayName(n)+" · "+t("计算关系","Calculation flow");
      } else if (matches.length>1) {
        keyword=query;group=filter="";show("graph");title=t("匹配对象，请选择工作表","Matches, select a sheet");found=true;
      }
    }
  } else if (!kind && excel && canBrowseExcel()) {
    openExcelView();title="Excel";found=true;
  } else {
    const tab=boundary && !r.boundaryOnly?"boundary":undefined;
    if (!tab || data.inputBoundary?.revision) {
      show(index,tab);
      if (kind==="matrix" && !/草稿|未提交|draft|输入输出/i.test(message) && document.querySelector('[data-pane="submitted"]')) kind="submitted";
      found=!kind || displayPane(kind);
      if (batchTrial) found=found && !!$("calculation-batch");
      if (found && flow) {
        const r=boundaryView?data.inputBoundary:stageReport(index);
        const article=$("stage-report");
        const isolate=()=>{
          if (!article?.isConnected) return;
          const search=$<HTMLInputElement>("report-search");
          if (search) { search.value="flowchart LR";search.dispatchEvent(new Event("input")); }
          const diagram=article.querySelector(".module-flow");
          if (diagram) diagram.scrollIntoView({block:"center"});
          else tell(t("当前报告没有可绘制的模块流程图","No supported module flow in this report"));
        };
        if (r.deferred) reportPages.get(reportCacheKey(r.stage,r.revision,r.mdSha256))?.then(isolate,()=>{});
        else isolate();
      }
      title=t(stageNames[index])+(kind?" · "+($<HTMLSelectElement>("artifact-select")?.selectedOptions[0]?.textContent||""):"");
    }
  }
  if (found && !flow) {
    const batch=batchTrial && $("calculation-batch");
    if (batch) batch.scrollIntoView({block:"start"});
    else window.scrollTo(0,0);
  }
  if (found) updateCodexContext();
  const answer=found?t("已展示","Showing")+" · "+title:t("当前没有匹配的产物。请指明步骤、对象名称或单元格地址。","No matching artifact. Specify a step, object name or cell address.");
  live.messages.push({role:"user",content:message},{role:"assistant",content:answer});
  $<HTMLTextAreaElement>("codex-input").value="";
  chatting=true;
  drawMessages();
  if (found && !dockedCodex.matches) toggleCodex(false,false);
  void api("/api/display",{project:live.project,message,answer}).catch(()=>tell(t("展示记录未保存","Display history was not saved")));
  return true;
}

function projectMessage(message:ChatMessage,preview=false) {
  workspace?.home();
  if (!message) return;
  if (!dockedCodex.matches) toggleCodex(false,false);
  const main=$("main");
  let panel=$("projected-message");
  if (!panel) {
    panel=document.createElement("section");
    panel.id="projected-message";
    panel.className="panel";
    main.append(panel);
  }
  if (preview) panel.dataset.preview="1";
  else delete panel.dataset.preview;
  panel.innerHTML=`<div class="bar"><h2>${preview?t("设计预览"):t("对话内容","From chat")}</h2>
    <button type="button" class="link">${t("返回","Back")}</button></div><article class="report"></article>`;
  const article=panel.querySelector("article");
  const text=message.content.trim();
  const json=text.match(/```json\s*([\s\S]+?)\s*```/i);
  if (!preview && (json || /^[\[{]/.test(text))) {
    try {
      const value=JSON.parse(json?json[1]:text);
      article.classList.add("json-tree");
      if (json) article.innerHTML=markdown(text.slice(0,json.index));
      jsonRow(article,"JSON",value,true);
      if (json) article.insertAdjacentHTML("beforeend",markdown(text.slice(json.index+json[0].length)));
    } catch { /* Partial JSON remains readable as text. */ }
  }
  if (!article.childElementCount) {
    article.innerHTML=preview || /^\||^```mermaid/m.test(text)?markdown(text):evidenceMarkup(text);
    renderFlows(article);
  }
  if (!preview) {
    const title=article.classList.contains("json-tree")?"JSON":article.querySelector(".module-flow")?t("流程图","Flowchart"):
      article.querySelector("table")?t("表格","Table"):t("对话内容","From chat");
    panel.querySelector("h2").textContent=title;
  }
  panel.querySelector("button").onclick=()=>{panel.remove();drawMessages();};
  if (!preview) drawMessages();
  window.scrollTo(0,0);
}

async function submittedCases(panel:HTMLElement) {
  panel.textContent=t("正在核对情景与输入边界…","Checking cases against the input boundary…");
  try {
    const {inputs,cases}=await api<{inputs:MatrixInput[];cases:MatrixCase[]}>("/api/submitted-cases",liveBinding());
    if (!panel.isConnected) return;
    panel.innerHTML=`<h2>${t("输入边界","Input boundary")} R${data.inputBoundary.revision}</h2>`;
    renderCases(panel,inputs,cases,{view:"submitted"});
  } catch(e) {
    panel.textContent=trStatus(e.message);
    delete panel.dataset.ready;
  }
}

function renderCases(panel:HTMLElement,inputs:MatrixInput[],cases:MatrixCase[],origin?:Omit<ActionRow,"caseId"|"address">) {
    const names=inputs.map(i=>live.cellNames?.[i.address]?.[0]||i.name);
    const kinds=matrixKinds();
    const vectors=cases.some(c=>Object.keys(c.changedVectors||{}).length);
    const labels=[t("情景","Case"),t("类型","Type"),...names,...(vectors?[t("向量变化","Vector changes")]:[])];
    const draft=live?.matrix;
    const editable=origin && data.origin==="native" && draft?.revision && !draft.published &&
      live.actions.some(a=>a.id==="step3-input"&&!a.disabledReason);
    const known=editable?new Map(draft.cases.map(row=>[row.id,row])):undefined;
    const draftInputs=editable?new Map(draft.inputs.filter(item=>item.enabled).map(item=>[item.address,item])):undefined;
    panel.innerHTML+=`<div class="bar"><h2>${cases.length} ${t("个情景","cases")}</h2>${tag(t("只读","Read only"))}</div>`+
      matrixTable(labels,cases.map(c=>`<tr data-scenario-case="${esc(c.id)}"><td>${esc(c.id)}</td><td>${esc(kinds[c.kind]||c.kind)}</td>${inputs.map(i=>{
        const changed=Object.hasOwn(c.values,i.address);
        const edit=changed && c.id!=="saved" && draftInputs?.get(i.address) && known.get(c.id)?.values[i.address]===c.values[i.address];
        const hint=changed?`${i.address} · ${t("基线","Baseline")} ${i.base}`:i.address;
        return `<td data-case-address="${esc(i.address)}" class="${changed?"case-change":""}" title="${esc(hint)}">
          ${esc(changed?c.values[i.address]:i.base)} ${edit?`<button type="button" class="link" data-case-preview
          aria-label="${esc(t("预览情景改动","Preview scenario change")+" · "+c.id+" · "+i.address)}">${t("更改","Change")}</button>`:""}</td>`;
      }).join("")}${vectors?`<td>${esc(Object.entries(c.changedVectors||{}).map(([k,v])=>k+" × "+v).join(", "))}</td>`:""}</tr>`));
    panel.querySelectorAll<HTMLButtonElement>("[data-case-preview]").forEach(button=>{
      button.onclick=()=>{
        if (jobBusy) return;
        const caseId=button.closest<HTMLElement>("[data-scenario-case]").dataset.scenarioCase;
        const address=button.closest<HTMLElement>("[data-case-address]").dataset.caseAddress;
        openCaseAction({...origin,caseId,address},draftInputs.get(address),known.get(caseId).values[address]);
      };
    });
}
