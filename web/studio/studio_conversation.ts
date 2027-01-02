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
function applyProposal(selected=proposal) {
  if (!selected || !stageChat || baselineMode || !canConfigureMatrix() || jobBusy) return;
  const {action,instruction,inputs,outputs}=selected;
  if (action==="repair") {
    matrixJob("diagnose",t("预览情景修订","Preview case changes"),{message:instruction,excel:false});
    return;
  }
  matrixJob("generate",t("生成矩阵草稿","Generate draft"),{auto:true,inputs,outputs:outputs.join("\n"),message:instruction});
}

type ConversationTransport = "app" | "cli";
type ConversationStatus = "pending" | "running" | "completed" | "interrupted" | "error";
interface ConversationReport {stage:number;revision?:number;digest?:string;view:string}
interface ConversationScope {
  stage?:Stage; step?:string; stepTitle?:string; keys?:string[]; manifest?:string; fingerprint?:string; version?:number;
  stageRevision?:number; matrixRevision?:string; configRevision?:string;
  grantVersion?:number;
  conversation?:boolean; includeMatrix?:boolean; issue?:string;
  displayedReport?:ConversationReport;
}
interface ConversationTurn {
  project:string; request:string; message:string; status:ConversationStatus; transport:ConversationTransport;
  scope:ConversationScope; cursor:string; answer:string; error?:string; notice?:string; thread?:string; turn?:string;
  proposal?:ChatProposal; suggestions?:Suggestion[]; tools:{service:string; tool:string; callId:string; status:ConversationStatus;
    resultId?:string}[];
  links:{url:string; label:string}[];
  presentation?:"answer"|"analysis";
  analysis?:{result:string;reason?:string}[];
  actionPlan?:StudioActionPlan; actionError?:string | {reason_code:string; reason:string; reason_zh:string};
}
interface ConversationState {turns:ConversationTurn[]; busy?:boolean; unchanged?:boolean; more?:boolean}
interface ConversationStart extends ConversationScope {
  message:string; request:string; transport:ConversationTransport; locale:string; useMcp?:boolean; mcpGrant?:string;
  actionSession?:string;
}
interface SavedConversation extends Omit<ConversationStart,"mcpGrant"|"actionSession"> {
  project:string; context?:string; grantProof?:string;
}
let conversationUI:ConversationUI|undefined;

const conversationActive=(status:ConversationStatus)=>status==="pending" || status==="running";

function conversationAnswer(turn:ConversationTurn) {
  return turn.actionError && turn.answer===trialPreviewRefusal ? t(trialPreviewRefusal) : turn.answer;
}

function conversationReport():ConversationReport|undefined {
  const artifact=workspace?.activeArtifact;
  if (artifact) {
    const {stage,revision,digest,view}=artifact;
    if (revision && typeof stage==="number" && ["report","json","submitted","approvals","evidence"].includes(view))
      return {stage,revision,digest,view};
  } else if ($("projected-message")?.dataset.preview==="1") {
    return {stage:3,view:"design-preview"};
  } else if (boundaryView && data.inputBoundary?.revision) {
    const {stage,revision,mdSha256:digest}=data.inputBoundary;
    return {stage,revision,digest,view:"report"};
  }
}
function conversationLabel(status:ConversationStatus) {
  return ({pending:t("等待连接","Connecting"),running:t("处理中","Working"),completed:t("已完成","Completed"),
    interrupted:t("已中断","Interrupted"),error:t("失败","Failed")})[status];
}
function conversationError(code:string,transport:ConversationTransport) {
  return ({login:transport==="cli"?t("请运行 codex login 后重试。","Run codex login and retry."):
    t("请在 Studio 专用的 Codex 目录登录后重试。也可以使用 CLI。",
      "Sign in to the dedicated Studio Codex profile and retry, or use the CLI."),
    profile:t("Studio 的 Codex 专用目录或只读配置不可用。","The Studio Codex profile or read-only configuration is unavailable."),
    connection:t("与 Codex 的连接已中断。","The connection to Codex ended."),
    startup:t("无法启动 Codex App Server。请检查 Codex CLI 版本。","Could not start Codex App Server. Check the Codex CLI version."),
    quota:t("Codex 已达到额度或速率限制。","Codex reached a quota or rate limit."),
    scope:t("项目版本或只读授权已变更。请刷新项目后重新提问。","The project version or read-only permission changed. Refresh the project before asking again."),
    timeout:t("Codex 等待超时。","Codex timed out.")}[code] || t("Codex 未能完成请求。","Codex could not complete the request."));
}

function sourceLink(value:string) {
  let url:URL;
  try { url=new URL(value); } catch { return; }
  if (url.username || url.password || !["http:","https:"].includes(url.protocol) ||
      url.hostname===location.hostname || url.hostname==="localhost" || url.hostname==="[::1]" ||
      url.hostname.startsWith("127.")) return;
  return url;
}

function currentConversationLink(value:string, scope:ConversationScope) {
  const url=studioDisplayUrl(value);
  if (!url || !currentStudioLink(url.searchParams) || scope.manifest!==live.manifest ||
      scope.fingerprint!==data.fingerprint || scope.version!==version) return;
  const {stage,view,available}=studioLinkTarget(url.searchParams);
  if (!available) return;
  const index=stagePage(stage);
  if (studioArtifactViews.has(view) && !Object.hasOwn(artifactPanelChoices(index,stageReport(index),false).choices,view)) return;
  return url;
}

function inputEvidenceLink(value:string) {
  const url=new URL(value,location.origin);
  return url.origin===location.origin && url.pathname==="/api/input-evidence" &&
    url.searchParams.get("project")===live?.project && url.searchParams.has("run") && url.searchParams.has("sha");
}

function openConversationSource(link:HTMLAnchorElement):void {
  const params=new URL(link.href).searchParams;
  if (inputEvidenceLink(link.href)) return void openRecord(params.toString(),link.textContent);
  openStudioLink(params,page,excelView?"excel":boundaryView?"boundary":undefined,true);
}

class ConversationUI {
  private turns=new Map<string,ConversationTurn>();
  private list=document.createElement("div");
  private connection=document.createElement("div");
  private earlier=document.createElement("button");
  private pending?:ConversationStart;
  private receipt?:SavedConversation;
  private unreceived?:SavedConversation;
  private recoveryUnavailable=false;
  private preparing=false;
  private clearComposer=false;
  private visualScopes=new Map<string,string>();
  private analysis=new Map<string,StudioAnalysis>();
  private active?:string;
  private timer?:number;
  private connectionError?:"offline"|"expired";
  private stopping=false;
  private older=false;
  private readonly key:string;
  private input=$<HTMLTextAreaElement>("codex-input");
  private sendButton=document.querySelector<HTMLButtonElement>('#codex-form button[value="chat"]');
  private cli=$<HTMLButtonElement>("conversation-cli");

  constructor(private binding:{project:string; context?:string}, private capture:()=>ConversationScope,
              private label:(scope:ConversationScope)=>string, private workbook=false,
              private view=()=>"") {
    this.key=`studio.conversation.pending.${binding.project}`;
    try {
      const draft=sessionStorage.getItem(this.key+".composer");
      if (draft && !this.input.value) this.input.value=draft;
      sessionStorage.removeItem(this.key+".composer");
    } catch { /* Composer text is still available in this tab. */ }
    this.cli.hidden=false;
    this.cli.onclick=()=>{
      $<HTMLDetailsElement>("chat-options").open=false;
      this.send(this.input.value.trim(),"cli");
    };
    this.list.id="conversation-messages";
    this.earlier.type="button";
    this.earlier.onclick=()=>void this.load(this.turns.size);
    this.connection.setAttribute("role","status");
    this.list.onclick=event=>this.control(event);
    void this.load();
  }

  private call(body:{action:string; [key:string]:unknown}) {
    const request={...this.binding,...body,summary:true};
    if (body.action==="state") {
      const params=new URLSearchParams();
      for (const [key,value] of Object.entries(request)) if (value!==undefined) params.set(key,String(value));
      return api<ConversationState>("/api/conversation?" + params);
    }
    return api<ConversationState>("/api/conversation",request);
  }

  get busy() { return this.preparing || Boolean(this.active || this.pending); }

  lastAnswer() { return Array.from(this.turns.values()).findLast(turn=>turn.status==="completed")?.answer; }

  private merge(rows:ConversationTurn[]) {
    for (const row of rows) {
      if (row.project!==this.binding.project) continue;
      this.turns.set(row.request,row);
      if (conversationActive(row.status)) this.active=row.request;
      else if (this.active===row.request) {
        this.active=undefined;
        this.stopping=false;
      }
      if (this.pending?.request===row.request) this.acknowledge();
      const original=this.visualScopes.get(row.request);
      if ((row.presentation==="analysis" || row.presentation===undefined && row.analysis?.some(choice=>!choice.reason)) &&
          row.tools.some(tool=>tool.resultId) &&
          original!==undefined && original===this.view() && !row.actionPlan && !row.proposal &&
          !this.analysis.has(row.request)) this.showAnalysis(row);
      else this.analysis.get(row.request)?.update(row);
      if (!conversationActive(row.status) && this.visualScopes.has(row.request)) {
        this.visualScopes.delete(row.request);
        if (this.workbook && row.actionPlan) showActionPlan(row.actionPlan);
        if (this.workbook && row.status==="completed" && !row.proposal && !row.actionPlan && !this.input.value && original===this.view() &&
            !row.tools.some(tool=>tool.resultId) && !row.links.length &&
            !extractStudioLinks(row.answer).links.size && requestedVisual(row.message))
          projectMessage({role:"assistant",content:conversationAnswer(row)});
      }
    }
  }

  private showAnalysis(turn:ConversationTurn) {
    if (!workspace) return;
    let pane=this.analysis.get(turn.request);
    if (!pane) {
      pane=new StudioAnalysis(turn, (known, more)=>api<AnalysisResponse>("/api/conversation",{
        ...this.binding, action:more?"analysis-more":"analysis", request:turn.request, known,
        ...(more?{result:more}:{}), ...(this.workbook?{mcpGrant, fingerprint:data.fingerprint}:{})}), this.workbook,
        ()=>this.capture().grantVersion);
      this.analysis.set(turn.request,pane);
    }
    workspace.showAnalysis(pane.content);
    pane.update(turn);
  }

  private acknowledge() {
    try { sessionStorage.removeItem(this.key); } catch { /* The server receipt is already durable. */ }
    const prompt=this.pending?.message;
    if (this.clearComposer && prompt && this.input.value.trim()===prompt) this.input.value="";
    this.pending=undefined;
    this.receipt=undefined;
  }

  private async load(offset=0) {
    try {
      const state=await this.call({action:"state",offset});
      if (offset) this.turns=new Map([...state.turns.map(row=>[row.request,row] as const),...this.turns]);
      this.merge(state.turns);
      this.older=!!state.more;
      this.connectionError=undefined;
      if (!offset) {
        const saved=JSON.parse(sessionStorage.getItem(this.key+".unreceived") || "null") as SavedConversation|null;
        if (saved && !this.turns.has(saved.request)) this.unreceived=saved;
        const unknown=JSON.parse(sessionStorage.getItem(this.key) || "null") as SavedConversation|null;
        if (unknown && !this.turns.has(unknown.request)) {
          const receipt=await this.call({action:"state",request:unknown.request});
          this.merge(receipt.turns);
          if (!receipt.turns.length) this.rememberUnreceived(unknown);
        }
        sessionStorage.removeItem(this.key);
      }
      this.schedule();
      if (!offset && this.workbook) {
        const ref=sessionStorage.getItem(actionRetryKey());
        if (ref) {
          sessionStorage.removeItem(actionRetryKey());
          const turn=this.turns.get(ref) || (await this.call({action:"state",request:ref})).turns[0];
          if (turn) this.retry(turn,turn.transport,true);
        }
      }
    } catch (error) { this.connectionFailed(error); }
    this.draw();
  }

  private rememberUnreceived(saved:SavedConversation) {
    this.unreceived=saved;
    this.recoveryUnavailable=false;
    try {
      sessionStorage.setItem(this.key+".unreceived",JSON.stringify(saved));
      sessionStorage.removeItem(this.key);
    } catch { /* The unsubmitted question remains visible in this tab. */ }
  }

  private clearUnreceived() {
    this.unreceived=undefined;
    try { sessionStorage.removeItem(this.key+".unreceived"); } catch { /* The receipt remains scoped on the server. */ }
  }

  private schedule() {
    window.clearTimeout(this.timer);
    if (this.active && !this.connectionError) this.timer=window.setTimeout(()=>{ void this.poll(); },250);
  }

  private async poll() {
    const request=this.active;
    if (!request) return;
    try {
      const reply=await this.call({action:"state",request,wait:true,cursor:this.turns.get(request)?.cursor});
      if (request!==this.active) return;
      if (!reply.unchanged && !reply.turns.length) throw Error();
      this.merge(reply.turns);
      this.schedule();
      if (!reply.unchanged) this.draw();
    } catch (error) { this.connectionFailed(error); this.draw(); }
  }

  async send(message:string,transport:ConversationTransport="app",scope=this.capture(),recovered?:SavedConversation) {
    if (!message || this.busy || this.connectionError==="expired" || (this.workbook && jobBusy) ||
        $<HTMLInputElement>("chat-mcp").disabled) return;
    const useMcp=recovered?.useMcp ?? (this.workbook?stageChat && !!mcpGrant:$<HTMLInputElement>("chat-mcp").checked);
    const grant=this.workbook && useMcp?mcpGrant:undefined;
    const start:ConversationStart={...scope,message,request:recovered?.request ?? crypto.randomUUID(),transport,
      locale:recovered?.locale ?? studioLocale,useMcp,mcpGrant:grant};
    const originalView=this.view();
    this.preparing=true;
    this.draw();
    try {
      if (recovered) {
        const state=await this.call({action:"state",request:recovered.request});
        if (state.turns.length) {
          this.clearUnreceived();
          this.merge(state.turns);
          this.schedule();
          return;
        }
      }
      const grantProof=grant?Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",
        new TextEncoder().encode(grant))),value=>value.toString(16).padStart(2,"0")).join(""):undefined;
      const scopeStillValid=()=>!recovered || this.canRestore(recovered,grant===mcpGrant?grantProof:undefined);
      if (!scopeStillValid()) {
        this.recoveryUnavailable=true;
        return;
      }
      if (this.workbook && !await flushDraft()) return;
      if (!scopeStillValid()) {
        this.recoveryUnavailable=true;
        return;
      }
      if (this.workbook && !recovered) start.version=version;
      if (this.workbook && ["native","attached"].includes(data.origin)) start.actionSession=await openActionSession();
      const {mcpGrant:_,actionSession:__,...safeStart}=start;
      this.receipt={...safeStart,...this.binding,grantProof};
      try { sessionStorage.setItem(this.key,JSON.stringify(this.receipt)); } catch { /* Keep the input. */ }
      this.pending=start;
      this.clearComposer=!recovered;
      if (recovered) this.clearUnreceived();
      this.visualScopes.set(start.request,originalView);
    } catch (error) {
      this.connectionFailed(error);
      return;
    } finally {
      this.preparing=false;
      if (!this.pending) this.draw();
    }
    await this.submit(start);
  }

  private canRestore(saved:SavedConversation,grantProof?:string) {
    if (saved.project!==this.binding.project || !["app","cli"].includes(saved.transport) ||
        typeof saved.useMcp!=="boolean") return false;
    if (this.workbook) {
      const report=typeof saved.stage==="number"?stageReport(stagePage(saved.stage)):undefined;
      return !!report && saved.manifest===live.manifest && saved.fingerprint===data.fingerprint &&
        saved.version===version && saved.stageRevision===(report.revision ?? null) &&
        JSON.stringify(saved.displayedReport)===JSON.stringify(this.capture().displayedReport) &&
        saved.matrixRevision===(live.matrix?.revision ?? null) && !saved.keys?.some(key=>!nodes.has(key)) &&
        (!saved.useMcp || (!!grantProof && grantProof===saved.grantProof));
    }
    const steps=data.projectContext.steps ?? [];
    return (steps.length?steps.some(step=>step.id===saved.step):saved.step===null) &&
      saved.configRevision===data.projectContext.revision && saved.useMcp===$<HTMLInputElement>("chat-mcp").checked &&
      (!saved.useMcp || (saved.context===this.binding.context && saved.grantVersion===this.capture().grantVersion));
  }

  private async submit(start:ConversationStart) {
    this.connectionError=undefined;
    this.draw();
    try {
      const reply=await this.call({action:"start",...start});
      this.merge(reply.turns);
      if (reply.busy) {
        if (this.receipt) this.rememberUnreceived(this.receipt);
        this.pending=undefined;
        this.receipt=undefined;
        this.visualScopes.delete(start.request);
      }
      this.schedule();
    } catch (error) { this.connectionFailed(error); }
    this.draw();
  }

  private async reconnect() {
    this.connectionError=undefined;
    const pending=this.pending;
    if (!pending) {
      if (this.active) return this.poll();
      return this.load();
    }
    try {
      const state=await this.call({action:"state",request:pending.request});
      if (state.turns.length) this.merge(state.turns);
      else {
        if (this.receipt) this.rememberUnreceived(this.receipt);
        this.pending=undefined;
        this.receipt=undefined;
        this.visualScopes.delete(pending.request);
      }
      this.schedule();
    } catch (error) { this.connectionFailed(error); }
    this.draw();
  }

  private async interrupt(request:string) {
    this.stopping=true;
    this.draw();
    try { await this.call({action:"interrupt",request}); }
    catch (error) { this.stopping=false; this.connectionFailed(error); this.draw(); }
  }

  private connectionFailed(error:{status?:number}) {
    this.connectionError=error?.status===403 || error?.status===401?"expired":"offline";
  }

  private refresh() {
    const draft=this.input.value;
    try {
      if (draft && draft.trim()!==this.pending?.message) sessionStorage.setItem(this.key+".composer",draft);
    } catch {
      if (draft) return tell(t("请复制输入框中的文字后刷新页面。","Copy the text in the composer before refreshing."));
    }
    location.reload();
  }

  private retry(turn:ConversationTurn,transport:ConversationTransport,regenerate=false) {
    const current=this.capture(), original=turn.scope;
    if (!this.workbook) return this.send(turn.message,transport,{...current,step:original.step});
    const report=typeof original.stage==="number"?stageReport(stagePage(original.stage)):undefined;
    if (!report || original.keys?.some(key=>!nodes.has(key))) {
      if (!this.input.value) this.input.value=turn.message;
      tell(t("原步骤或对象已不可用。请选择当前范围后发送。","The original step or object is unavailable. Select the current scope and send the question."));
      return;
    }
    this.send(turn.message,transport,{...current,stage:original.stage,step:actionStep(original.stage as number),stageRevision:report.revision ?? null,
      displayedReport:regenerate?current.displayedReport:original.displayedReport ?? current.displayedReport,
      keys:original.keys,conversation:original.conversation,includeMatrix:original.includeMatrix,issue:original.issue});
  }

  private control(event:MouseEvent) {
    const link=(event.target as Element).closest<HTMLAnchorElement>("a");
    if (link && this.workbook) {
      event.preventDefault();
      openConversationSource(link);
      return;
    }
    const button=(event.target as Element).closest<HTMLButtonElement>("button");
    if (!button) return;
    const d=button.dataset;
    const turn=this.turns.get(button.closest<HTMLElement>("[data-conversation-request]")?.dataset.conversationRequest);
    if (d.conversationReconnect!==undefined) void this.reconnect();
    else if (d.conversationRefresh!==undefined) this.refresh();
    else if (d.conversationResend!==undefined && this.unreceived && !this.sendButton.disabled) {
      const saved=this.unreceived;
      const {project:_,context:__,grantProof:___,...scope}=saved;
      if (!this.workbook && !saved.useMcp) scope.grantVersion=this.capture().grantVersion;
      void this.send(saved.message,saved.transport,scope,saved);
    }
    else if (d.conversationInterrupt!==undefined && turn) void this.interrupt(turn.request);
    else if (d.conversationRetry && turn) this.retry(turn,d.conversationRetry as ConversationTransport);
    else if (d.conversationAnalysis!==undefined && turn) this.showAnalysis(turn);
    else if (d.conversationShow!==undefined && turn && this.workbook) {
      projectMessage({role:"assistant",content:conversationAnswer(turn)});
    } else if (d.conversationActionPlan!==undefined && turn?.actionPlan && this.workbook) {
      showActionPlan(turn.actionPlan);
      void actionPlanCommand("state");
    } else if (d.conversationProposal!==undefined && turn && this.canApply(turn)) {
      event.stopPropagation();
      applyProposal(turn.proposal);
    } else if (d.conversationSuggestions!==undefined && turn && this.suggestionScope(turn)) {
      try {
        loadPacket({schema_version:aiVersion,fingerprint:turn.scope.fingerprint,
          suggestions:structuredClone(turn.suggestions)},true);
        save();
        show("review");
        workspace?.home();
      } catch (error) { tell(error.message); }
    }
  }

  private suggestionScope(turn:ConversationTurn) {
    return this.workbook && !jobBusy && !!turn.suggestions?.length && turn.scope.version===version &&
      turn.scope.manifest===live.manifest && turn.scope.fingerprint===data.fingerprint;
  }

  private canApply(turn:ConversationTurn) {
    const current=this.capture(), original=turn.scope;
    return this.workbook && !!turn.proposal && !jobBusy && !pendingDraft && !saving && !baselineMode && canConfigureMatrix() &&
      ["manifest","fingerprint","version","stage","stageRevision","matrixRevision"].every(key=>
        current[key as keyof ConversationScope]===original[key as keyof ConversationScope]);
  }

  draw() {
    for (const pane of this.analysis.values()) if (pane.content.isConnected) pane.refresh();
    this.sendButton.disabled=this.busy || this.connectionError==="expired" || (this.workbook && jobBusy) ||
      $<HTMLInputElement>("chat-mcp").disabled;
    this.cli.disabled=this.sendButton.disabled;
    this.cli.textContent=t("使用 CLI","Use CLI");
    this.earlier.hidden=!this.older;
    this.earlier.textContent=t("加载更早的对话","Load earlier conversation");
    const log=$('codex-messages');
    const follow=log.scrollHeight-log.scrollTop-log.clientHeight<80;
    const focused=document.activeElement as HTMLElement;
    const focusRequest=focused?.closest<HTMLElement>("[data-conversation-request]")?.dataset.conversationRequest;
    const focusControl=focused && Array.from(focused.attributes).find(attr=>attr.name.startsWith("data-conversation-"));
    this.list.replaceChildren(this.earlier,this.connection);
    this.connection.innerHTML=this.connectionError==="expired"
      ? `<p>${t("工作台会话已过期。刷新即可恢复对话。","The Studio session expired. Refresh to recover the conversation.")} <button type="button" data-conversation-refresh>${t("刷新并恢复","Refresh and recover")}</button></p>`
      : this.connectionError==="offline"?`<p>${t("连接已断开。","The connection was lost.")} <button type="button" data-conversation-reconnect>${t("重连","Reconnect")}</button></p>`
      : this.pending || this.preparing?`<p data-conversation-state="pending">${conversationLabel("pending")}</p>`:
        this.unreceived?`<div><strong>${t("未提交的问题","Unsubmitted question")}</strong><p>${esc(this.unreceived.message)}</p>
          ${this.recoveryUnavailable?`<p>${t("原范围或授权已变更。请选择当前范围后重新提问。","The original scope or permission changed. Choose the current scope and send the question again.")}</p>`:
            `<button type="button" data-conversation-resend ${this.sendButton.disabled?"disabled":""}>${t("发送这条问题","Send this question")}</button>`}</div>`:"";
    for (const turn of this.turns.values()) {
      const status=this.stopping && this.active===turn.request ? t("正在中断","Stopping") : conversationLabel(turn.status);
      const label=this.label(turn.scope);
      const lookup=this.workbook?(turn.transport==="app"? (value:string)=>currentConversationLink(value,turn.scope):
        studioDisplayUrl):sourceLink;
      const answer=conversationAnswer(turn);
      const parsed=extractStudioLinks(answer,lookup);
      const verified=turn.links.map(link=>`<a href="${esc(link.url)}">${esc(inputEvidenceLink(link.url)?
        t("查看 Excel 逐项实算记录","View Excel calculation records"):link.label)}</a>`);
      if (this.workbook) for (const [url,title] of parsed.links) {
        if (turn.transport==="app" && !turn.links.some(link=>new URL(link.url,location.origin).href===url))
          verified.push(`<a href="${esc(url)}">${esc(title || t("在中间展示","Show in center"))}</a>`);
        else if (turn.transport==="cli" && new URL(url).searchParams.get("project")===this.binding.project)
          verified.push(button(title || t("在中间展示","Show in center"),"studio-link",url,"link project-message"));
      }
      const proposal=this.canApply(turn)?turn.proposal:undefined;
      const actionError=typeof turn.actionError==="string" ? trStatus(turn.actionError)
        : turn.actionError && t(turn.actionError.reason_zh,turn.actionError.reason);
      if (!this.workbook) for (const [url,title] of parsed.links)
        verified.push(`<a href="${esc(url)}" target="_blank" rel="noopener noreferrer">${esc(title || url)}</a>`);
      const tools=turn.tools.map(tool=>`<li data-conversation-tool="${esc(tool.callId)}"><code>${esc(tool.service)}/${esc(tool.tool)}</code> · ${conversationLabel(tool.status)}</li>`).join("");
      this.list.insertAdjacentHTML("beforeend",`<section class="conversation-turn" data-conversation-request="${esc(turn.request)}">
        <article class="message user"><strong>${t("你","You")}</strong><p>${esc(turn.message)}</p></article>
        <article class="message assistant"><strong>Codex</strong> <small data-conversation-state="${turn.status}">${esc(status)}${label?` · ${esc(label)}`:""}${turn.transport==="cli"?" · CLI":""}</small>
        ${tools?`<ul class="conversation-tools">${tools}</ul>`:""}${answer?evidenceMarkup(parsed.text):""}
        ${verified.length?`<p class="row">${verified.join(" ")}</p>`:""}
        ${turn.error?`<p role="alert">${esc(conversationError(turn.error,turn.transport))}</p>`:""}
        ${actionError?`<p role="alert">${esc(actionError)}</p>`:""}
        ${turn.status==="running" && turn.notice==="reconnecting"?`<p>${t("Codex 正在重新连接。","Codex is reconnecting.")}</p>`:""}
        ${proposal?`<p>${esc(proposal.instruction)}</p>`:""}
        <div class="row">
        ${conversationActive(turn.status) && turn.transport==="app" && !this.stopping?`<button type="button" data-conversation-interrupt>${t("中断","Interrupt")}</button>`:""}
        ${(turn.status==="interrupted" || turn.status==="error") && !this.busy?`<button type="button" data-conversation-retry="${turn.transport}">${t("重试","Retry")}</button>
          ${turn.transport==="app"?`<button type="button" data-conversation-retry="cli">${t("使用 CLI 重试","Retry with CLI")}</button>`:""}`:""}
        ${turn.tools.some(tool=>tool.resultId)?`<button type="button" data-conversation-analysis>${t("打开分析","Open analysis")}</button>`:""}
        ${turn.status==="completed" && turn.answer && this.workbook && !verified.length && !turn.tools.some(tool=>tool.resultId)?`<button type="button" data-conversation-show>${t("在中间展示","Show in center")}</button>`:""}
        ${proposal?`<button type="button" data-conversation-proposal data-action="chat-apply">${proposal.action==="configure"?t("按方案生成草稿","Generate draft"):t("预览情景修订","Preview case changes")}</button>`:""}
        ${turn.actionPlan?`<button type="button" data-conversation-action-plan>${t("查看操作预览","Review action preview")}</button>`:""}
        ${this.suggestionScope(turn)?`<button type="button" data-conversation-suggestions>${t("查看待确认建议","Review suggestions")}</button>`:""}
        </div></article></section>`);
    }
    log.append(this.list);
    if (focusControl) {
      const parent=focusRequest?this.list.querySelector(`[data-conversation-request="${CSS.escape(focusRequest)}"]`):this.list;
      parent?.querySelector<HTMLElement>(`[${focusControl.name}="${CSS.escape(focusControl.value)}"]`)?.focus({preventScroll:true});
    }
    if (follow) log.scrollTop=log.scrollHeight;
  }
}

type ActionPlanStatus = "pending"|"running"|"done"|"error"|"cancelled"|"invalidated"|"stale"|"unavailable";
interface StudioActionPlan {
  id:string; request?:string; action:string; project:string; step:string; stage:number; label:string; formal:boolean;
  status:ActionPlanStatus; reason?:string; effects:string[]; downstream:number[];
  scope:{object:string; report:string; case?:string; field?:string};
  versions:{source:string; manifest:string; fingerprint:string; version:number; matrixRevision?:string;
            reportRevision?:number; reportJson?:string; reportMarkdown?:string};
  before:Record<string,unknown>; after:Record<string,unknown>;
  recovery:{stage:number; report:string; detail?:string};
  job?:{id:string; status:string; error?:string; logs?:string[];
    result?:Pick<JobResult,"markdown"|"project"|"ontologyReady"|"execution"|"reason_code"|"reason"|"reason_zh"> & {
      recommendation?:string;
      review?:{decision:"approve"|"reject"|"uncertain";answer:string;checks?:ExcelChecks}}};
}
interface ActionSession {project:string; session:string; token:string}
interface ActionRow {view:string; caseId:string; address:string; artifact?:WorkspaceArtifact; query?:string}
interface StoredActionPlan {plan:StudioActionPlan; row?:ActionRow; uncertain?:boolean; message?:string}
const actionSessionKey="studio.action.session";
const actionTabKey="studio.action.tab";
const actionStep=(stage:number)=>stage===0?"calculation":`step-${stage}`;
const actionPlanKey=()=>`studio.action.preview.${live.project}`;
const actionReceiptKey=(project=live.project)=>`studio.action.receipt.${project}`;
const actionRetryKey=()=>`studio.action.regenerate.${live.project}`;
let openingActionSession:Promise<string>|undefined;
let selectedAction:StoredActionPlan|undefined;
let actionReceipt:StoredActionPlan|undefined;
let confirmedHere:StoredActionPlan|undefined;
let actionTimer:number|undefined;
let actionPending=false;
let hideActionPlan=false;

function actionSession():ActionSession|undefined {
  try { return JSON.parse(sessionStorage.getItem(actionSessionKey) || "null"); }
  catch { return; }
}

async function leaveActionSession(nextProject:string) {
  const current=actionSession();
  if (current && current.project!==nextProject) {
    const {project,session,token}=current;
    try { await api("/api/action-plan",{project,session,action:"close"},token); }
    catch (error) { if (error.status!==403 && error.status!==401) throw error; }
    sessionStorage.removeItem(actionSessionKey);
    sessionStorage.removeItem(`studio.action.preview.${current.project}`);
  }
}

async function openActionSession() {
  if (!openingActionSession) openingActionSession=(async()=>{
    await leaveActionSession(live.project);
    const session=actionSession()?.session || sessionStorage.getItem(actionTabKey) || crypto.randomUUID();
    await api("/api/action-plan",{project:live.project,session,action:"open"});
    sessionStorage.setItem(actionTabKey,session);
    sessionStorage.setItem(actionSessionKey,JSON.stringify({project:live.project,session,token:live.token}));
    return session;
  })().catch(error=>{openingActionSession=undefined;throw error;});
  return openingActionSession;
}

function planText(value:unknown):string {
  if (value==null || value==="") return "—";
  if (typeof value==="boolean") return value?t("是","Yes"):t("否","No");
  if (Array.isArray(value)) return value.map(planText).join(" · ") || "—";
  if (typeof value==="object") return Object.entries(value).map(([key,item])=>key+" · "+planText(item)).join("\n") || "—";
  return ({"input-boundary":t("输入边界","Input boundary"),"design-report":t("设计报告","Design report"),
    "completed-step":t("整步报告","Step completion report"),"ontology-draft":t("本体草稿","Ontology draft"),
    "scenario-selection":t("输入输出选择","Input and output selection"),"scenario-case":t("情景变化","Scenario change"),
    "scenario-review":t("情景复核","Scenario review"),approve:t("通过","Approve"),reject:t("退回","Reject")}[String(value)] ||
    trStatus(String(value)));
}

function planValues(values:Record<string,unknown>) {
  const labels:Metadata={inputs:t("输入","Inputs"),outputs:t("输出","Outputs"),cases:t("情景数","Cases"),
    revision:t("报告版本","Report revision"),status:t("当前状态","Status"),value:t("取值","Value"),
    action:t("操作","Action"),report:t("报告","Report"),review:t("复核","Review"),excel:t("Excel 实算","Excel recalculation"),
    human:t("人工决定","Human decision"),agent:t("独立复核","Independent review"),reason:t("依据","Reason"),
    modelRevision:t("模型版本","Model revision"),designRevision:t("设计版本","Design revision"),
    designApprovals:t("设计审批","Design approvals"),draftVersion:t("草稿版本","Draft version")};
  return Object.entries(values).map(([key,value])=>`<dt>${esc(labels[key] || key)}</dt><dd>${esc(planText(value))}</dd>`).join("");
}

function saveActionPlan() {
  const serialize=(stored:StoredActionPlan)=>JSON.stringify(stored,(key,value:unknown)=>key==="markdown"?undefined:value);
  if (selectedAction) sessionStorage.setItem(actionPlanKey(),serialize(selectedAction));
  else sessionStorage.removeItem(actionPlanKey());
  if (actionReceipt) sessionStorage.setItem(actionReceiptKey(),serialize(actionReceipt));
}

function drawActionPlan() {
  const pane=$("studio-action-plan");
  if (!pane) return;
  pane.hidden=!selectedAction || hideActionPlan;
  if (pane.hidden) return;
  const {plan,row,uncertain,message}=selectedAction;
  const status:Record<ActionPlanStatus,string>={pending:t("待确认","Awaiting confirmation"),running:t("执行中","Running"),
    done:t("已执行","Completed"),error:t("执行失败","Failed"),cancelled:t("已取消","Cancelled"),
    invalidated:t("授权已变化","Authorization changed"),stale:t("版本已变化","Versions changed"),
    unavailable:t("此预览已失效或服务已重启。若已确认，先核对步骤报告和任务结果。",
      "This preview is unavailable. If you confirmed it, check the step report and job outcome before issuing another action.")};
  const effects:Metadata={"draft-only":t("仅影响草稿。已提交报告与审批保留。","Draft only. Submitted reports and approvals stay in place."),
    "clear-matrix-review":t("应用后重新复核情景草稿。","Review the scenario draft again after applying this change."),
    "replace-draft":t("替换草稿前会备份现有草稿。","The existing draft is backed up before replacement."),
    "new-draft":t("创建情景草稿。","Creates a scenario draft."),
    "replace-current-design":t("新输入边界将成为本步骤的当前记录。原设计保留在历史中。",
      "The new input boundary replaces the current design for this step. The earlier design remains in history."),
    "retire-design-approvals":t("原设计审批不再适用于当前步骤。","Its approvals no longer apply to the current step."),
    "invalidate-downstream":t("新版本或退回会使受影响的下游审批失效。","A new revision or rejection invalidates affected downstream approvals."),
    "invalidate-delivery":t("受影响的现有交付需重新核验。","Affected delivery must be verified again."),
    "native-excel":t("用本机 Excel 在工作簿副本上实算。","Runs native Excel on a private workbook copy."),
    "input-verification-evidence":t("保存独立的输入实算记录。","Saves a separate record of the input verification."),
    "choose-verification-output":t("Codex 将从封存工作簿中选择待验证的公式输出。","Codex will select a formula output in the sealed workbook."),
    "external-excel":t("缺少已确认的外部输入时，可能需要在工作簿副本中用 Excel 重新采集。",
      "If confirmed external input evidence is missing, this can capture it with Excel on a private workbook copy.")};
  const title=plan.action==="verify-inputs"?t(plan.label,"Identify and verify inputs in Excel"):t(plan.label);
  const stage=plan.stage===0?t("计算分类","Calculation classification"):t(stageNames[stagePage(plan.stage)]);
  const previouslyChecked=pane.querySelector<HTMLInputElement>("[data-plan-acknowledge]")?.checked;
  const canConfirm=plan.status==="pending" && !uncertain && !actionReceipt?.uncertain && !actionPending && !jobBusy;
  const needsReason=["human-approve","human-reject"].includes(plan.action) && !plan.after.reason;
  const review=plan.job?.result?.review;
  const jobResult=plan.job?.result;
  const failure=plan.reason ? trStatus(plan.reason) : jobResult?.reason_code && jobResult.reason_zh
    ? t(jobResult.reason_zh,jobResult.reason) : trStatus(plan.job?.error || message || "");
  const verdicts={approve:t("通过","Approved"),reject:t("退回","Rejected"),uncertain:t("证据不足","Insufficient evidence")};
  const rejected=plan.status==="done" && (plan.action==="human-reject" || review?.decision==="reject");
  pane.innerHTML=`<header class="row spread"><h3>${t("操作预览","Action preview")} · ${esc(title)}</h3>
    <button type="button" class="link" data-plan-control="hide" aria-label="${t("收起预览","Hide preview")}">×</button></header>
    <p><strong>${esc(plan.project)}</strong> · ${esc(stage)} · <code>${esc(plan.step)}</code><br>
    ${esc(planText(plan.scope.report))} · ${esc(planText(plan.scope.object))}${plan.scope.case?" · "+esc(plan.scope.case):""}
    ${plan.scope.field?" · "+esc(plan.scope.field):""}</p>
    <details><summary>${t("源版本","Source versions")} · ${t("草稿","Draft")} ${plan.versions.version}${plan.versions.reportRevision?" · R"+plan.versions.reportRevision:""}</summary>
      <dl>${planValues({[t("工作簿","Workbook")]:plan.versions.source,[t("工作流","Workflow")]:plan.versions.manifest,
        [t("本体","Ontology")]:plan.versions.fingerprint,[t("情景矩阵","Scenario matrix")]:plan.versions.matrixRevision,
        [t("报告数据","Report data")]:plan.versions.reportJson,[t("报告正文","Report text")]:plan.versions.reportMarkdown})}</dl></details>
    <div class="action-plan-values"><section><h4>${t("变更前","Before")}</h4><dl>${planValues(plan.before)}</dl></section>
      <section><h4>${t("变更后","After")}</h4><dl>${planValues(plan.after)}</dl></section></div>
    ${plan.effects.length?`<ul>${plan.effects.map(effect=>`<li>${esc(effects[effect])}</li>`).join("")}</ul>`:""}
    ${plan.downstream.length?`<p>${t("受影响步骤","Affected steps")} · ${esc(plan.downstream.map(s=>t(stageNames[stagePage(s)])).join(" · "))}</p>`:""}
    <p data-plan-status="${plan.status}" role="status">${esc(uncertain?t("确认结果待核对。请重新连接查看任务状态。","Confirmation status is unknown. Reconnect to check the job."):status[plan.status])}</p>
    ${review?`<p data-plan-verdict="${review.decision}"><strong>${t("独立复核结论","Independent review verdict")} · ${verdicts[review.decision]}</strong></p>
      ${excelFindings(review.checks)}<p class="matrix-note">${esc(review.answer)}</p>`:""}
    ${plan.job?.result?.recommendation?evidenceMarkup(plan.job.result.recommendation):""}
    ${plan.status==="done" && plan.job?.result?.execution ? trialExecutionDetails(plan.job.result.execution) : ""}
    ${needsReason?`<p>${t("请在对话中给出复核依据，再生成预览。","Give your reason in the conversation and regenerate the preview.")}</p>`:""}
    ${plan.status==="pending" && plan.formal && !uncertain?`<label class="check"><input type="checkbox" data-plan-acknowledge
      ${previouslyChecked?"checked":""}> ${t("我已核对项目、版本和影响，并确认执行此操作","I have checked the project, versions and impact and approve this action")}</label>`:""}
    ${failure?`<p role="alert">${esc(failure)}</p>`:""}
    ${["running","error"].includes(plan.status) && plan.job?.logs?.length?`<details><summary>${t("任务记录","Job log")}</summary><p>${esc(plan.job.logs.join("\n"))}</p></details>`:""}
    <div class="row">${plan.status==="pending" && !uncertain?`<button type="button" data-plan-control="cancel" ${actionPending?"disabled":""}>${t("取消","Cancel")}</button>
      <button type="button" class="primary" data-plan-control="confirm" ${(canConfirm && !needsReason && (!plan.formal || previouslyChecked))?"":"disabled"}>${t("确认执行","Confirm and run")}</button>`:""}
      ${uncertain || message || plan.status==="running"?`<button type="button" data-plan-control="state" ${actionPending?"disabled":""}>${t("查询状态","Check status")}</button>`:""}
      ${actionReceipt && actionReceipt!==selectedAction?`<button type="button" data-plan-control="receipt">${t("查看最近的执行收据","Show latest action receipt")}</button>`:""}
      ${plan.job?.result?.markdown?`<button type="button" data-plan-control="design">${t("查看设计预览","Show design preview")}</button>`:""}
      ${plan.job?.result?.project?`<button type="button" data-plan-control="conversion">${t("打开新转换","Open new conversion")}</button>`:""}
      ${plan.request && ["stale","invalidated","unavailable","error","cancelled"].includes(plan.status)?`<button type="button" data-plan-control="regenerate">${t("用原问题重新预览","Regenerate from original question")}</button>`:""}
      ${rejected || ["error","unavailable"].includes(plan.status)?`<button type="button" data-plan-control="recover">${t("返回处理步骤","Open recovery step")}</button>`:""}
      ${row?`<button type="button" data-plan-control="return">${t("返回情景差异","Return to scenario difference")}</button>`:""}
    </div>`;
  const acknowledge=pane.querySelector<HTMLInputElement>("[data-plan-acknowledge]");
  if (acknowledge) acknowledge.onchange=()=>{
    pane.querySelector<HTMLButtonElement>('[data-plan-control="confirm"]').disabled=!acknowledge.checked || !canConfirm || needsReason;
  };
}

function showActionPlan(plan:StudioActionPlan,row?:ActionRow) {
  if (selectedAction?.plan.id!==plan.id) {
    $("studio-action-plan")?.replaceChildren();
    selectedAction=actionReceipt?.plan.id===plan.id?actionReceipt:{plan};
  }
  if (row) selectedAction.row=row;
  hideActionPlan=false;
  saveActionPlan();
  drawActionPlan();
  toggleCodex(true,false);
}

function monitorActionReceipt() {
  clearTimeout(actionTimer);
  if (actionReceipt?.plan.status!=="running") return;
  actionTimer=window.setTimeout(()=>{
    if (actionPending) monitorActionReceipt();
    else void actionPlanCommand("state",false,actionReceipt);
  },900);
}

async function actionPlanCommand(action:"state"|"confirm"|"cancel",acknowledged=false,target=selectedAction) {
  if (actionPending || !target) return;
  const {plan}=target;
  const checkingReceipt=target.uncertain;
  actionPending=true;
  target.message="";
  if (action==="confirm") {
    if (jobBusy || actionReceipt?.uncertain || !await flushDraft()) { actionPending=false; return; }
    actionReceipt=target;
    confirmedHere=target;
    target.uncertain=true;
    saveActionPlan();
  }
  drawActionPlan();
  try {
    const session=await openActionSession();
    const result=await api<{plan:StudioActionPlan}>("/api/action-plan",{project:live.project,session,
      id:plan.id,action,confirmed:action==="confirm",acknowledged});
    target.plan={...plan,...result.plan};
    target.uncertain=false;
    if (target.plan.status==="running") actionReceipt=target;
    saveActionPlan();
    if (target.plan.status==="running") {
      if (!jobBusy) setJobBusy(true);
      monitorActionReceipt();
    } else if (plan.status==="running" || (target.plan.status==="done" && (action==="confirm" || checkingReceipt))) {
      if (target.plan.status==="done") {
        const output=target.plan.job?.result;
        if (target===confirmedHere && target===selectedAction && output?.project) reloadLive(output.project);
        else if (target===confirmedHere && target===selectedAction && output?.markdown && !output.ontologyReady) {
          setJobBusy(false);
          showJobDesignPreview(output.markdown);
        } else reloadLive();
      }
      else if (!jobId) setJobBusy(false);
    }
  } catch (error) {
    target.message=error.message;
  } finally {
    actionPending=false;
    drawActionPlan();
  }
}

function setupActionPlan() {
  if (!["native","attached"].includes(data.origin) || !live.project) return;
  const pane=document.createElement("section");
  pane.id="studio-action-plan";
  pane.className="panel pad";
  pane.hidden=true;
  $("codex-messages").after(pane);
  pane.onclick=event=>{
    const control=(event.target as Element).closest<HTMLButtonElement>("[data-plan-control]")?.dataset.planControl;
    if (!control || !selectedAction) return;
    const {plan,row}=selectedAction;
    if (control==="hide") {
      hideActionPlan=true;
      drawActionPlan();
      return;
    }
    if (control==="confirm" || control==="cancel" || control==="state")
      void actionPlanCommand(control,pane.querySelector<HTMLInputElement>("[data-plan-acknowledge]")?.checked);
    if (control==="receipt" && actionReceipt) {
      showActionPlan(actionReceipt.plan,actionReceipt.row);
      void actionPlanCommand("state");
    }
    if (control==="design" && plan.job?.result?.markdown) showJobDesignPreview(plan.job.result.markdown);
    if (control==="conversion" && plan.job?.result?.project) reloadLive(plan.job.result.project);
    if (control==="return" && row) returnToActionRow(row);
    if (control==="recover") {
      workspace?.home();
      show(stagePage(plan.recovery.stage),plan.recovery.report==="input-boundary"?"boundary":undefined);
      if (plan.recovery.report==="scenario-review") openMatrixEditor();
      if (plan.job?.error) tell(trStatus(plan.job.error));
    }
    if (control==="regenerate" && plan.request) {
      sessionStorage.setItem(actionRetryKey(),plan.request);
      reloadLive();
    }
  };
  try {
    selectedAction=JSON.parse(sessionStorage.getItem(actionPlanKey()) || "null");
    actionReceipt=JSON.parse(sessionStorage.getItem(actionReceiptKey()) || "null");
    if (!selectedAction || actionReceipt?.plan.id===selectedAction.plan.id) selectedAction=actionReceipt;
    if (actionReceipt?.uncertain || actionReceipt?.plan.status==="running") void actionPlanCommand("state",false,actionReceipt);
    else if (selectedAction) void actionPlanCommand("state");
  } catch { /* The original question remains in conversation history. */ }
}

function openCaseAction(row:ActionRow,item:MatrixInput,value:Scalar) {
  matrixModal(t("修改情景取值","Change scenario value"),
    `<p>${esc(row.caseId)} · ${esc(row.address)}</p><label>${t("新取值","New value")}
    <input name="value" value="${esc(String(value))}" required></label>`,t("查看预览","Preview"),form=>{
      const next=String(new FormData(form).get("value"));
      parseMatrixValue(item,next);
      void (async()=>{
        try {
          if (!await flushDraft()) return;
          await changingMcp;
          const session=await openActionSession();
          const {plan}=await api<{plan:StudioActionPlan}>("/api/action-plan",{...liveBinding(),session,action:"preview",
            matrixRevision:live.matrix.revision,step:"step-3",mcpGrant:mcpGrant || undefined,
            intent:{id:"matrix-case",fields:{case:row.caseId,address:row.address,value:next}}});
          showActionPlan(plan,row);
        } catch (error) { tell(trStatus(error.message)); }
      })();
    });
}

function returnToActionRow(row:ActionRow) {
  if (!dockedCodex.matches) toggleCodex(false,false);
  if (row.artifact) {
    const artifact=row.view==="matrix"?workspace?.findView(3,"matrix") || row.artifact:row.artifact;
    workspace?.open(artifact,undefined,{caseId:row.caseId,query:row.query});
  } else {
    workspace?.home();
    if (page!==stagePage(3)) show(stagePage(3));
    displayPane(row.view);
  }
  const locate=()=>{
    const rows=document.querySelectorAll<HTMLElement>(`[data-scenario-case="${CSS.escape(row.caseId)}"]`);
    const match=[...rows].find(item=>item.getClientRects().length && !item.closest("[hidden]"));
    if (!match) return false;
    const cell=match.querySelector<HTMLElement>(`[data-case-address="${CSS.escape(row.address)}"]`) || match;
    cell.tabIndex=-1;
    cell.focus({preventScroll:true});
    cell.scrollIntoView({block:"nearest"});
    return true;
  };
  if (!locate()) {
    const observer=new MutationObserver(()=>{if (locate()) observer.disconnect();});
    observer.observe($("workspace-panes"),{childList:true,subtree:true});
    observer.observe($("main"),{childList:true,subtree:true});
    window.setTimeout(()=>observer.disconnect(),4000);
  }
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
