let stageChat=false;
interface ChatProposal {action:"configure"|"repair"; instruction:string; inputs:string[]; outputs:string[]}
interface JobResult {chatVersion?:number; prompt?:string; stage?:number; proposal?:ChatProposal}
let proposal:ChatProposal|undefined;
let issue:{stage:number; message:string}|undefined;

function scopeSummary(index:number) {
  if (index!==2 || !canBrowseExcel()) return "";
  const r=data.stages[index], m=live.matrix;
  const scope=outputScope();
  if (baselineMode) {
    const label=scope.source || t("仅基线","Baseline only");
    return scope.outputs.length?`<div class="focus-scope"><span>${esc(label)} · ${t("输出","Outputs")}</span> ${esc(scope.outputs.join(" · "))}</div>`:"";
  }
  const phase=designPhase(r);
  const unsubmitted=m?.revision && !m.submitted && !m.published;
  const draft=phase===1 && unsubmitted;
  const warning=unsubmitted?t(`另有 ${m.cases.length} 个情景的未提交草稿`,`Separate draft with ${m.cases.length} unsubmitted cases`):
    t("矩阵版本与报告不一致","Matrix and report versions differ");
  const separate=phase>1 && unsubmitted && canConfigureMatrix();
  const ready=m?.review?.decision==="approve";
  const alternate=separate?button(ready?t("提交另一份草稿","Submit alternate draft"):t("复核另一份草稿","Review alternate draft"),
    ready?"chat-submit":"chat-review","","link"):"";
  const label=draft?t("待确认草稿","Draft for review"):scope.source;
  const outputs=draft?m.outputs:scope.outputs;
  const fields=m?.revision && (!scope.mismatch || draft) ? m.inputs.filter(i=>i.enabled) : [];
  const detail=fields.length?`<details class="focus-fields"><summary>${fields.length} ${t("个输入","inputs")} · ${m.cases.length} ${t("个情景","cases")}</summary>
    ${fields.map(i=>`<p>${esc(i.name)} · ${esc(i.address)} · ${esc(String(i.base))} → ${esc(i.options?.join(" / ")||"—")}</p>`).join("")}${m.recognition?evidenceMarkup(m.recognition):""}</details>`:"";
  return `
    ${scope.mismatch || separate?`<details class="warning scope-difference"><summary>${warning} · ${esc(scope.source)}${r.caseCount?t(` 使用 ${r.caseCount} 个情景`,` uses ${r.caseCount} cases`):""}</summary>${outputWarning()}${alternate}</details>`:""}
    ${outputs?.length?`<div class="focus-scope"><span>${esc(label)} · ${t("输出","Outputs")}</span> ${esc(outputs.join(" · "))}${detail}</div>`:""}
  `;
}
function conversationNext(r:StudioReport,next:string) {
  if (!canConfigureMatrix()) return next;
  if (baselineMode) {
    if (r.revision && r.status!=="stale" && !(r.boundaryOnly && r.guide?.status==="rejected")) return next;
    return `<div class="guide-next"><h2>${t("使用 Excel 保存值作为基线","Use saved Excel values as the baseline")}</h2>
      <div class="row">${button(t("提交基线输入边界…","Submit baseline boundary…"),"chat-baseline","","primary")}</div></div>`;
  }
  const m=live.matrix;
  if (m?.revision && !m.submitted && !m.published) {
    const ready=m.review?.decision==="approve";
    if (designPhase(r)!==1) return next;
    return `<div class="guide-next"><h2>${ready?t("情景复核通过","Scenarios reviewed"):m.review?t("请核对复核意见","Check review findings"):t("草稿待复核","Draft ready for review")}</h2>
      <div class="row">${button(ready?t("确认并提交输入边界","Confirm and submit boundary"):
        m.review?t("重新复核情景","Review scenarios again"):t("复核情景","Review scenarios"),ready?"chat-submit":"chat-review","","primary")}</div></div>`;
  }
  if (!r.revision || (r.boundaryOnly && r.guide?.status==="rejected")) {
    return `<div class="guide-next"><h2>${t("说明要验证的输入和输出","Describe the inputs and outputs to test")}</h2>
      <div class="row">${button(t("推荐并验证输入输出","Suggest and verify inputs and outputs"),"chat-candidates","","primary")}
      ${button(t("查看 Excel","View Excel"),"excel-open","","link")}</div></div>`;
  }
  return next;
}
function conversationNotes(recent:ChatMessage[]) {
  const index=Number(page), r=stageReport(index), m=index===2 && !baselineMode?live.matrix:undefined;
  const review=m?.revision && !m.submitted && !m.published && designPhase(r)===1?m.review?.answer:
    [r.human,r.delegate,r.agent,r.typesafe].find(x=>x?.decision==="reject")?.message || (r.guide?.approve && r.agent?.message);
  const messages=$("codex-messages");
  if (review && !recent.some(x=>x.content===review))
    messages.insertAdjacentHTML("beforeend",`<article class="message"><strong>${t("需要核对","For review")}</strong>${review===r.human?.message?markdown(review):feedback(review,true)}</article>`);
  if (proposal && index===2 && !baselineMode && canConfigureMatrix()) {
    const p=proposal, setup=p.action==="configure";
    const action=setup?t("按方案生成草稿","Generate draft"):t("预览情景修订","Preview case changes");
    messages.insertAdjacentHTML("beforeend",`<article class="message plan"><strong>${t("待确认方案","Proposed change")}</strong>
      <p>${esc(p.instruction)}</p>
      ${setup?`<p>${t("输入","Inputs")} · ${esc(p.inputs.join(", ")||t("按要求识别","Identify from instructions"))}<br>${t("输出","Outputs")} · ${esc(p.outputs.join(", ")||t("按要求识别","Identify from instructions"))}</p>`:""}
      ${setup && m?.revision?`<p>${t("将备份当前草稿和复核意见，再生成新草稿。","The current draft and review will be backed up before a new draft is saved.")}</p>`:""}
      ${button(action,"chat-apply","","primary")} ${button(t("暂不修改","Not now"),"chat-cancel")}</article>`);
  }
  messages.scrollTop=messages.scrollHeight;
}
function applyProposal() {
  if (!proposal || !stageChat || baselineMode || !canConfigureMatrix() || jobBusy) return;
  const {action,instruction,inputs,outputs}=proposal;
  if (action==="repair") {
    matrixJob("diagnose",t("预览情景修订","Preview case changes"),{message:instruction,excel:false});
    return;
  }
  matrixJob("generate",t("生成矩阵草稿","Generate draft"),{auto:true,inputs,outputs:outputs.join("\n"),message:instruction});
}
function submitChatMatrix() {
  const m=live.matrix;
  if (baselineMode || !canConfigureMatrix() || m?.review?.decision!=="approve" || jobBusy) return;
  const label=t("提交并请 Codex 复核输入边界","Submit and review boundary with Codex");
  matrixModal(label,`<p>${m.cases.length} ${t("个情景","cases")} · ${esc(m.outputs.join(" · "))}</p>
    <p>${t("提交新版本会使下游审批和交付失效。Codex 独立复核会记录结论，通过后仍需你审批。","A new revision invalidates downstream approvals and delivery. Codex records an independent review. You still decide whether to approve.")}</p>
    <label class="check"><input type="checkbox" required>${t("已核对输入、情景变化和复核意见","I have checked the inputs, variations and review findings")}</label>`,
    label,()=>matrixJob("confirm",label,{confirmed:true,reviewBoundary:true}));
}
