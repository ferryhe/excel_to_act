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
interface ConversationScope {
  stage?:Stage; step?:string; stepTitle?:string; keys?:string[]; manifest?:string; fingerprint?:string; version?:number;
  stageRevision?:number; matrixRevision?:string; configRevision?:string;
  grantVersion?:number;
  conversation?:boolean; includeMatrix?:boolean; issue?:string;
}
interface ConversationTurn {
  project:string; request:string; message:string; status:ConversationStatus; transport:ConversationTransport;
  scope:ConversationScope; cursor:string; answer:string; error?:string; notice?:string; thread?:string; turn?:string;
  proposal?:ChatProposal; suggestions?:Suggestion[]; tools:{service:string; tool:string; callId:string; status:ConversationStatus}[];
  links:{url:string; label:string}[];
}
interface ConversationState {turns:ConversationTurn[]; busy?:boolean; unchanged?:boolean; more?:boolean}
interface ConversationStart extends ConversationScope {
  message:string; request:string; transport:ConversationTransport; locale:string; useMcp?:boolean; mcpGrant?:string;
}
interface SavedConversation extends Omit<ConversationStart,"mcpGrant"> {
  project:string; context?:string; grantProof?:string;
}
let conversationUI:ConversationUI|undefined;

const conversationActive=(status:ConversationStatus)=>status==="pending" || status==="running";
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
      if (!conversationActive(row.status) && this.visualScopes.has(row.request)) {
        const original=this.visualScopes.get(row.request);
        this.visualScopes.delete(row.request);
        if (this.workbook && row.status==="completed" && !row.proposal && !this.input.value && original===this.view() &&
            !row.links.length && !extractStudioLinks(row.answer).links.size && requestedVisual(row.message))
          projectMessage({role:"assistant",content:row.answer});
      }
    }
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
    const start={...scope,message,request:recovered?.request ?? crypto.randomUUID(),transport,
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
      const {mcpGrant:_,...safeStart}=start;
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

  private retry(turn:ConversationTurn,transport:ConversationTransport) {
    const current=this.capture(), original=turn.scope;
    if (!this.workbook) return this.send(turn.message,transport,{...current,step:original.step});
    const report=typeof original.stage==="number"?stageReport(stagePage(original.stage)):undefined;
    if (!report || original.keys?.some(key=>!nodes.has(key))) {
      if (!this.input.value) this.input.value=turn.message;
      tell(t("原步骤或对象已不可用。请选择当前范围后发送。","The original step or object is unavailable. Select the current scope and send the question."));
      return;
    }
    this.send(turn.message,transport,{...current,stage:original.stage,stageRevision:report.revision ?? null,
      keys:original.keys,conversation:original.conversation,includeMatrix:original.includeMatrix,issue:original.issue});
  }

  private control(event:MouseEvent) {
    const link=(event.target as Element).closest<HTMLAnchorElement>("a");
    if (link && this.workbook) {
      event.preventDefault();
      openStudioLink(new URL(link.href).searchParams,page,excelView?"excel":boundaryView?"boundary":undefined,true);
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
    else if (d.conversationShow!==undefined && turn && this.workbook) {
      projectMessage({role:"assistant",content:turn.answer});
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
      const parsed=extractStudioLinks(turn.answer,lookup);
      const verified=turn.links.map(link=>`<a href="${esc(link.url)}">${esc(link.label)}</a>`);
      if (this.workbook) for (const [url,title] of parsed.links) {
        if (turn.transport==="app" && !turn.links.some(link=>new URL(link.url,location.origin).href===url))
          verified.push(`<a href="${esc(url)}">${esc(title || t("在中间展示","Show in center"))}</a>`);
        else if (turn.transport==="cli" && new URL(url).searchParams.get("project")===this.binding.project)
          verified.push(button(title || t("在中间展示","Show in center"),"studio-link",url,"link project-message"));
      }
      const proposal=this.canApply(turn)?turn.proposal:undefined;
      if (!this.workbook) for (const [url,title] of parsed.links)
        verified.push(`<a href="${esc(url)}" target="_blank" rel="noopener noreferrer">${esc(title || url)}</a>`);
      const tools=turn.tools.map(tool=>`<li data-conversation-tool="${esc(tool.callId)}"><code>${esc(tool.service)}/${esc(tool.tool)}</code> · ${conversationLabel(tool.status)}</li>`).join("");
      this.list.insertAdjacentHTML("beforeend",`<section class="conversation-turn" data-conversation-request="${esc(turn.request)}">
        <article class="message user"><strong>${t("你","You")}</strong><p>${esc(turn.message)}</p></article>
        <article class="message assistant"><strong>Codex</strong> <small data-conversation-state="${turn.status}">${esc(status)}${label?` · ${esc(label)}`:""}${turn.transport==="cli"?" · CLI":""}</small>
        ${tools?`<ul class="conversation-tools">${tools}</ul>`:""}${turn.answer?evidenceMarkup(parsed.text):""}
        ${verified.length?`<p class="row">${verified.join(" ")}</p>`:""}
        ${turn.error?`<p role="alert">${esc(conversationError(turn.error,turn.transport))}</p>`:""}
        ${turn.status==="running" && turn.notice==="reconnecting"?`<p>${t("Codex 正在重新连接。","Codex is reconnecting.")}</p>`:""}
        ${proposal?`<p>${esc(proposal.instruction)}</p>`:""}
        <div class="row">
        ${conversationActive(turn.status) && turn.transport==="app" && !this.stopping?`<button type="button" data-conversation-interrupt>${t("中断","Interrupt")}</button>`:""}
        ${(turn.status==="interrupted" || turn.status==="error") && !this.busy?`<button type="button" data-conversation-retry="${turn.transport}">${t("重试","Retry")}</button>
          ${turn.transport==="app"?`<button type="button" data-conversation-retry="cli">${t("使用 CLI 重试","Retry with CLI")}</button>`:""}`:""}
        ${turn.status==="completed" && turn.answer && this.workbook && !verified.length?`<button type="button" data-conversation-show>${t("在中间展示","Show in center")}</button>`:""}
        ${proposal?`<button type="button" data-conversation-proposal data-action="chat-apply">${proposal.action==="configure"?t("按方案生成草稿","Generate draft"):t("预览情景修订","Preview case changes")}</button>`:""}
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
function submitChatMatrix() {
  const m=live.matrix;
  if (baselineMode || !canConfigureMatrix() || m?.review?.decision!=="approve" || jobBusy) return;
  const label=t("提交并请 Codex 复核输入边界","Submit and review boundary with Codex");
  matrixModal(label,`<p>${m.cases.length} ${t("个情景","cases")} · ${esc(m.outputs.join(" · "))}</p>
    <p>${t("提交新版本会使下游审批和交付失效。Codex 独立复核会记录结论，通过后仍需你审批。","A new revision invalidates downstream approvals and delivery. Codex records an independent review. You still decide whether to approve.")}</p>
    <label class="check"><input type="checkbox" required>${t("已核对输入、情景变化和复核意见","I have checked the inputs, variations and review findings")}</label>`,
    label,()=>matrixJob("confirm",label,{confirmed:true,reviewBoundary:true}));
}
