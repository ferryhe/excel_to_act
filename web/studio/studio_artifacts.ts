// The selected artifact is independent of workflow approval and draft state.
function artifactPanels(index:number,r:Report,boundary:boolean) {
  const design=index===2 && !boundary && canBrowseExcel();
  const graph=design && current && designPhase(r)===3;
  const cases=design && (data.designDraft as Design & {tool_interface?:{support_domain?:{status:string;cases?:unknown[]}}})?.tool_interface?.support_domain;
  const choices:Metadata={};
  if (graph) choices.overview=t("计算关系","Calculation flow");
  if (design && (!r.revision || designPhase(r)===1)) choices.matrix=t("输入、输出与情景","Inputs, outputs and cases");
  if (r.revision) {
    choices.report=r.boundaryOnly?t("输入边界","Input boundary"):t("步骤报告");
    choices.json=(r.boundaryOnly?t("输入边界","Input boundary")+" · ":"")+"JSON";
    choices.approvals=t("审批记录");
    choices.evidence=t("报告与证据");
  }
  if (cases?.status==="exact_cases" && cases.cases?.length && data.inputBoundary?.revision) {
    choices.submitted=t("已提交情景","Submitted cases")+" · "+cases.cases.length;
    choices.matrix=outputScope().matrixLabel;
  }
  if (index===4 && live.replay) choices.replay=t("独立实算对账","Independent recalculation");
  if (design && !choices.matrix) choices.matrix=t("输入、输出与情景","Inputs, outputs and cases");
  if (!Object.keys(choices).length) return live.project?`<p class="screen-empty">${t("这一步还没有生成报告。","No report yet for this step.")}</p>`:"";
  return `<section class="screen-bar"><label>${t("展示","Display")}
    <select id="artifact-select">${Object.entries(choices).map(([k,v])=>`<option value="${k}">${esc(v)}</option>`).join("")}</select></label>
    <div class="row">${index===2&&!data.stages[2].boundaryOnly&&data.inputBoundary?.revision?button(boundary?"分析设计":"输入边界",boundary?"stage":"boundary","2"):""}
    ${design?button(t("手动设置输入、输出与情景","Edit inputs, outputs and cases"),"edit-matrix"):""}
    ${index===2 && canBrowseExcel()?button(t("查看 Excel","View Excel"),"excel-open","","link"):""}
    ${button(t("放大","Expand"),"expand-screen","","link")}</div></section>
    ${graph?'<section data-pane="overview" class="panel screen-flow"></section>':""}
    ${choices.submitted?'<section class="panel pad" data-pane="submitted"></section>':""}
    ${choices.replay?'<section class="panel pad" data-pane="replay"></section>':""}
    ${design?'<section class="panel pad" data-pane="matrix"></section>':""}
    ${r.revision?`<section data-pane="json" class="panel pad json-tree"></section>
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
  const r=boundaryView?data.inputBoundary:data.stages[Number(page)];
  for (const el of document.querySelectorAll<HTMLElement>("#main [data-pane]")) {
    el.hidden=el.dataset.pane!==kind;
    if (el.hidden) continue;
    if (kind==="overview") paintDependencies(el,focus);
    if (el.dataset.ready) continue;
    el.dataset.ready="1";
    if (kind==="report") {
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
      if (m?.revision) renderCases(el,m.inputs.filter(i=>i.enabled),m.cases);
      else el.innerHTML+=`<p>${t("输入","Inputs")} · ${esc(excelInputs().join(" · ")||"—")}</p>`;
    }
    else if (kind==="replay") renderReplay(el);
    else if (kind==="submitted") void submittedCases(el);
  }
  return true;
}
function paintDependencies(panel:HTMLElement,focus?:GraphNode) {
  const outputs=Object.keys(model.outputs).map(id=>nodes.get("output:"+id)).sort((a,b)=>a.raw.result_order-b.raw.result_order);
  const selected=focus || outputs[0];
  if (!selected) return;
  const n=selected.type==="output" && selected.up.length===1?selected.up[0].node:selected;
  const card=(o:GraphNode)=>`<button class="flow-card ${o.type}" data-action="select" data-value="${esc(o.key)}">
    <strong>${esc(displayName(o))}</strong><small>${o.type==="output"?t("输出")+" · ":""}${esc(o.sources[0]||t(types[o.type]))}</small></button>`;
  const column=(label:string,items:GraphNode[])=>`<div class="flow-stack"><small>${label} · ${items.length}</small>
    ${items.slice(0,5).map(card).join("")}${items.length>5?button(t("查看全部","See all"),"select",n.key,"link"):""}</div>`;
  panel.innerHTML=`<div class="bar"><div class="tabs">${outputs.map(o=>`<button data-output="${esc(o.key)}" class="${o===selected?"active":""}">${esc(displayName(o))}</button>`).join("")}</div>
    ${tag(sourceTitle,data.ontologyProvenance.kind==="embedded"?"good":"warn")}</div>
    <div class="flow-map">${column(t("直接上游","Direct inputs"),n.up.map(x=>x.node))}
    <span>→</span><div class="flow-stack focal"><small>${esc(t(types[n.type]))}</small>${card(n)}</div><span>→</span>
    ${column(t("直接下游","Direct uses"),n.down.map(x=>x.node))}</div>
    <div class="bar"><small>${t("点击对象查看完整依赖","Select an object to inspect its dependencies")}</small>${tag(t(`${model.case_ids.length} 个情景`,`${model.case_ids.length} cases`))}</div>`;
  for (const b of panel.querySelectorAll<HTMLButtonElement>("[data-output]")) b.onclick=()=>paintDependencies(panel,nodes.get(b.dataset.output));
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
    box.innerHTML=`<summary>${t("查看 Mermaid 源码","Mermaid source")}</summary>`;
    pre.before(box);box.append(pre);
    box.insertAdjacentHTML("beforebegin",`<div class="module-flow">${order.map(k=>`<b>${esc(names.get(k))}</b>`).join("<span>→</span>")}</div>`);
  }
}
async function showJson(panel:HTMLElement,r:Report,boundary:boolean) {
  panel.textContent=t("正在加载报告…","Loading report…");
  const params=new URLSearchParams({project:live.project,stage:boundary?"boundary":String(r.stage),kind:"json",sha:r.jsonSha256});
  try {
    const response=await fetch("/api/report?"+params);
    if (!response.ok) throw Error((await response.json()).error);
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
    const previous=live.messages.findLast(m=>m.role==="assistant" && !/^(已展示|Showing) · /.test(m.content));
    if (!previous) return false;
    projectMessage(previous);
    $<HTMLTextAreaElement>("codex-input").value="";
    return true;
  }
  if (/对比|汇总表|差异|比较|区别|分析结果|\b(?:compare|comparison|differences?)\b/i.test(message)
      || (/表格|\btable\b/i.test(message) && !/情景|矩阵|cases|scenarios|matrix/i.test(message))) return false;
  const stage=message.match(/(?:第\s*([1-7一二三四五六七])\s*步|(?:step|stage)\s*([1-7]))/i);
  const token=stage?.[1] || stage?.[2];
  let index=token?(Number(token)||"一二三四五六七".indexOf(token)+1)-1:typeof page==="number"?page:2;
  const boundary=/输入边界|input boundary/i.test(message);
  const matrix=/情景|矩阵|输入输出|scenario|matrix|cases/i.test(message);
  const graph=/本体|ontology|依赖|上下游|计算关系|dependencies|dependency|upstream|downstream/i.test(message);
  const flow=/mermaid|流程图/i.test(message);
  const replay=/独立实算|独立对账|independent recalculation/i.test(message);
  const excel=/excel|工作表/i.test(message);
  let kind=replay?"replay":/json/i.test(message)?"json":/审批记录|审批历史|approvals?|decisions?/i.test(message)?"approvals":
    /证据|evidence/i.test(message)?"evidence":boundary || flow || /报告|report/i.test(message)?"report":matrix?"matrix":graph?"overview":"";
  if (!kind && !stage && !excel) return false;
  if (!stage && (boundary || matrix || graph || excel || /设计报告|design report/i.test(message))) index=2;
  if (replay && !stage) index=4;
  if (index>=data.stages.length) return false;
  const r=data.stages[index];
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
      if (found && flow) {
        const r=boundaryView?data.inputBoundary:data.stages[index];
        const article=$("stage-report");
        const isolate=()=>{
          if (!article?.isConnected) return;
          const search=$<HTMLInputElement>("report-search");
          if (search) { search.value="flowchart LR";search.dispatchEvent(new Event("input")); }
          const diagram=article.querySelector(".module-flow");
          if (diagram) diagram.scrollIntoView({block:"center"});
          else tell(t("当前报告没有可绘制的模块流程图","No supported module flow in this report"));
        };
        if (r.deferred) reportPages.get(r.mdSha256)?.then(isolate,()=>{});
        else isolate();
      }
      title=t(stageNames[index])+(kind?" · "+($<HTMLSelectElement>("artifact-select")?.selectedOptions[0]?.textContent||""):"");
    }
  }
  if (found && !flow) window.scrollTo(0,0);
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
    renderCases(panel,inputs,cases);
  } catch(e) {
    panel.textContent=trStatus(e.message);
    delete panel.dataset.ready;
  }
}

function renderCases(panel:HTMLElement,inputs:MatrixInput[],cases:MatrixCase[]) {
    const names=inputs.map(i=>live.cellNames?.[i.address]?.[0]||i.name);
    const kinds=matrixKinds();
    const vectors=cases.some(c=>Object.keys(c.changedVectors||{}).length);
    const labels=[t("情景","Case"),t("类型","Type"),...names,...(vectors?[t("向量变化","Vector changes")]:[])];
    panel.innerHTML+=`<div class="bar"><h2>${cases.length} ${t("个情景","cases")}</h2>${tag(t("只读","Read only"))}</div>`+
      matrixTable(labels,cases.map(c=>`<tr><td>${esc(c.id)}</td><td>${esc(kinds[c.kind]||c.kind)}</td>${inputs.map(i=>{
        const changed=Object.hasOwn(c.values,i.address);
        return `<td class="${changed?"case-change":""}" title="${esc(i.address)}">${esc(changed?c.values[i.address]:i.base)}</td>`;
      }).join("")}${vectors?`<td>${esc(Object.entries(c.changedVectors||{}).map(([k,v])=>k+" × "+v).join(", "))}</td>`:""}</tr>`));
}
