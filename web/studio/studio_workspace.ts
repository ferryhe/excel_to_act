interface StudioCategory {id:string; title:string; english?:string}
interface StudioCatalog {
  categories:StudioCategory[];
  steps:{id:string; stage:number; category:string}[];
  artifacts:WorkspaceArtifact[];
}
interface WorkspaceArtifact {
  view:string; step:string; category:string; stage?:number; revision?:number;
  path?:string; digest:string; state:"current"|"history"|"draft"|"missing"|"stale";
  key?:string; workflow?:string; record?:string;
  scenarioAvailability?:"available"|"absent"|"unknown";
}
interface WorkspaceTab {
  artifact:WorkspaceArtifact;
  content:HTMLElement;
  pinned:boolean;
  ready?:boolean;
  failed?:boolean;
  text?:string;
  scroll?:number;
  query?:string;
  selected?:string;
  locale?:StudioLocale;
  localize?:()=>void;
  locateObject?:(key:string)=>void;
}
const artifactId=(a:WorkspaceArtifact)=>JSON.stringify([a.view,a.path || a.step,a.revision ?? 0,a.digest,a.key ?? ""]);
const workspaceLabels=()=>({
  report:t("报告","Report"), json:"JSON", submitted:t("已提交情景","Submitted scenarios"),
  excel:"Excel", matrix:t("情景草稿","Scenario draft"), graph:t("本体","Ontology"),
  overview:t("计算关系","Calculation flow"), approvals:t("审批记录","Approval records"), evidence:t("证据","Evidence"),
} as Metadata);
const workspaceStates=()=>({
  current:t("当前提交版","Current submission"), history:t("历史版本","Historical version"),
  draft:t("草稿","Draft"), missing:t("缺失","Missing"), stale:t("已过期","Stale"),
});
let workspace:StudioWorkspace|undefined;

class StudioWorkspace {
  private tabs:WorkspaceTab[]=[];
  private active:WorkspaceTab|undefined;
  private analysis:HTMLElement|undefined;
  private split=false;
  private mode="steps";
  private category="";
  private step="";
  private storageKey:string;
  private desktop=matchMedia("(min-width: 1100px)");

  constructor(identity:string, private categories:StudioCategory[], private artifacts:WorkspaceArtifact[],
              private renderArtifact:(tab:WorkspaceTab)=>Promise<void>,
              private renderStep:(id:string)=>string,
              private missingCategory:(id:string)=>string,
              private dirty?:(tab:WorkspaceTab)=>boolean,
              private openLatest?:(artifact:WorkspaceArtifact)=>void,
              private changes?:{project:string;context?:string;stepLabel:(id:string)=>string}) {
    this.storageKey="studio.workspace."+identity;
    try {
      const saved=JSON.parse(sessionStorage.getItem(this.storageKey) || "null");
      if (saved) {
        this.mode=saved.mode;
        this.category=saved.category;
        this.step=saved.step;
        this.split=saved.split;
        this.tabs=saved.tabs.map((tab:WorkspaceTab)=>{
          const a=tab.artifact;
          const matching=this.artifacts.find(item=>artifactId(item)===artifactId(a));
          return this.create(matching ?? a,tab);
        });
        this.active=this.tabs.find(tab=>artifactId(tab.artifact)===saved.active);
      }
    } catch { /* A changed project can start with its default browsing view. */ }
    $("browse-modes").onclick=event=>{
      const control=(event.target as Element).closest<HTMLButtonElement>("[data-browse-mode]");
      if (control) {
        this.mode=control.dataset.browseMode;
        this.draw();
        $("browse-modes").querySelector<HTMLElement>('[aria-pressed="true"]').focus();
      }
    };
    $("browse-directory").onclick=$("browse-step").onclick=event=>{
      if ((event.target as Element).closest("[data-project-changes]")) {
        this.showChanges("git");
        return;
      }
      const control=(event.target as Element).closest<HTMLButtonElement>("[data-open-artifact]");
      const artifact=control && this.artifacts[Number(control.dataset.openArtifact)];
      if (artifact) {
        if (this.openLatest) this.openLatest(artifact);
        else this.open(artifact);
      }
    };
    $("browse-directory").addEventListener("toggle",event=>{
      const group=event.target as HTMLDetailsElement;
      if (group.open && group.dataset.directoryCategory) {
        this.category=group.dataset.directoryCategory;
        this.persist();
      }
    },true);
    $("workspace-tabs").onclick=event=>this.control(event);
    this.desktop.addEventListener("change",()=>this.draw());
    window.addEventListener("pagehide",()=>this.persist());
  }

  private create(artifact:WorkspaceArtifact, state?:WorkspaceTab):WorkspaceTab {
    const content=document.createElement("section");
    content.className="workspace-artifact panel";
    content.dataset.workspaceView=artifact.view;
    content.hidden=true;
    $("workspace-panes").append(content);
    return {artifact,content,pinned:state?.pinned ?? false,scroll:state?.scroll,query:state?.query,selected:state?.selected};
  }

  persist() {
    try {
      sessionStorage.setItem(this.storageKey,JSON.stringify({
        mode:this.mode,category:this.category,step:this.step,split:this.split,active:this.active && artifactId(this.active.artifact),
        tabs:this.tabs.map(({artifact,pinned,scroll,query,selected})=>({artifact,pinned,scroll,query,selected})),
      }));
    } catch { /* Viewing remains available if session storage fills up. */ }
  }

  private label(artifact:WorkspaceArtifact) {
    if (artifact.view==="file") return artifact.path;
    const category=artifact.view==="submitted" ? "" : this.categories.find(c=>c.id===artifact.category);
    const title=artifact.scenarioAvailability==="absent"?t("没有已提交情景","No submitted scenarios"):
      artifact.scenarioAvailability==="unknown"?t("核对已保存情景","Check saved scenarios"):
      workspaceLabels()[artifact.view] || artifact.view;
    return [category && t(category.title,category.english ?? category.title),
      title,artifact.revision && "R"+artifact.revision,
      artifact.view!=="excel" && artifact.key].filter(Boolean).join(" · ");
  }

  private heading(tab:WorkspaceTab) {
    const a=tab.artifact, head=tab.content.querySelector("header");
    if (!head) return;
    head.querySelector("h2").textContent=this.label(a);
    const state=a.view==="file" && a.state==="current"?t("当前文件","Current file"):workspaceStates()[a.state];
    const version=!a.revision && a.digest ? a.digest.slice(0,12) : "";
    const details=head.querySelector("small");
    details.textContent=[state,a.workflow,a.path || a.record,version].filter(Boolean).join(" · ");
    if (a.digest) details.title=a.digest;
  }

  open(artifact:WorkspaceArtifact,text?:string,scenario?:{caseId:string;query?:string}) {
    this.analysis?.remove();
    this.analysis=undefined;
    const same=this.tabs.find(tab=>artifactId(tab.artifact)===artifactId(artifact));
    this.active=same ?? this.create({...artifact});
    if (!same) this.tabs.push(this.active);
    if (same && artifact.view==="file") {
      same.artifact.category=artifact.category;
      same.artifact.step=artifact.step;
    }
    if (same && artifact.key && same.selected!==artifact.key) {
      same.selected=artifact.key;
      same.locateObject?.(artifact.key);
    }
    if (text!==undefined && (!this.active.ready || this.active.failed)) {
      this.active.text=text;
      this.active.ready=false;
      this.active.failed=false;
    }
    if (scenario) {
      this.active.selected=scenario.caseId;
      this.active.query=scenario.query ?? this.active.query;
      const search=this.active.content.querySelector<HTMLInputElement>('input[type="search"]');
      if (search && this.active.query!==undefined) {
        search.value=this.active.query;
        search.dispatchEvent(new Event("input"));
      }
    }
    this.category=artifact.category;
    this.step=artifact.step;
    this.draw();
    if (!dockedCodex.matches && !$("codex").hidden) toggleCodex(false,false);
    $("workspace-tabs").querySelector<HTMLElement>('[data-workspace-action="select"][aria-pressed="true"]')?.focus({preventScroll:true});
  }

  home() { this.analysis?.remove(); this.analysis=undefined; this.active=undefined; this.draw(); }

  showAnalysis(pane:HTMLElement) {
    if (this.analysis===pane) return;
    this.analysis?.remove();
    this.analysis=pane;
    $("workspace-panes").append(pane);
    this.draw();
  }

  closeAnalysis() {
    if (!this.analysis) return;
    this.analysis.remove();
    this.analysis=undefined;
    this.draw();
  }

  openChangesLink(query:URLSearchParams) {
    const expected=query.get("changesVersion"), source=query.get("changes");
    if (!this.changes || query.get("project")!==this.changes.project || !/^[a-f0-9]{64}$/.test(expected) ||
        !(source==="git" || source==="scenarios" && !this.changes.context)) return false;
    this.showChanges(source,query.get("path"),query.get("state"),expected,Number(query.get("offset")) || 0);
    return true;
  }

  showChanges(source:string,path?:string,state?:string,expected?:string,offset?:number) {
    if (this.changes && (source==="git" || source==="scenarios" && !this.changes.context)) {
      const {project,context}=this.changes;
      projectChanges(this,{project,context},source,path,state,expected,offset);
    }
  }

  stepLabel(id:string) { return this.changes?.stepLabel(id) ?? id; }

  get analysisRequest() { return this.analysis?.dataset.analysisTurn; }

  get showingArtifact() { return !this.analysis && !!this.active; }

  get activeArtifact() { return !this.analysis ? this.active?.artifact : undefined; }

  fileDigests(path:string) {
    return this.tabs.filter(tab=>tab.artifact.view==="file" && tab.artifact.path===path && tab.ready && !tab.failed)
      .map(tab=>tab.artifact.digest);
  }

  openCurrentFile(artifact:WorkspaceArtifact,text?:string) {
    for (const tab of this.tabs) {
      if (tab.artifact.view==="file" && tab.artifact.path===artifact.path)
        tab.artifact.state=tab.artifact.digest===artifact.digest?"current":"stale";
    }
    this.open(artifact,text);
  }

  locate(step:string,category:string) {
    this.step=step;
    this.category=category;
    this.mode="steps";
    this.draw();
    $("browse-step").querySelector<HTMLElement>("h3")?.focus();
  }

  findArtifact(stage:number,view:string,revision:number,digest:string) {
    return this.artifacts.find(a=>a.stage===stage&&a.view===view&&a.revision===revision&&a.digest===digest);
  }

  findView(stage:number,view:string) {
    return this.artifacts.find(a=>a.stage===stage && a.view===view);
  }

  selectStep(id:string) {
    this.step=id;
    this.draw();
  }

  evidenceButtons(artifacts:WorkspaceArtifact[]) {
    return artifacts.map(a=>a.scenarioAvailability==="absent"?`<p class="muted">${esc(this.label(a))}</p>`:
      `<p><button type="button" class="link" data-open-artifact="${this.artifacts.indexOf(a)}"
      title="${esc(a.path || this.label(a))}">${esc(this.label(a))}</button>
      <small>${esc(workspaceStates()[a.state])}</small></p>`).join("");
  }

  private control(event:MouseEvent) {
    const control=(event.target as Element).closest<HTMLButtonElement>("[data-workspace-action]");
    if (!control) return;
    const at=Number(control.dataset.tab);
    const tab=this.tabs[at];
    const action=control.dataset.workspaceAction;
    if (action==="home" || action==="select") {
      this.analysis?.remove();
      this.analysis=undefined;
    }
    if (action==="home") this.active=undefined;
    if (action==="select") this.active=tab;
    if (action==="pin" && tab) tab.pinned=!tab.pinned;
    if (action==="split") this.split=!this.split;
    if (action==="close" && tab) {
      if (this.dirty?.(tab) && !confirm(t(
        "此视图有未保存的修改。关闭视图仍保留工作台中的草稿。确定关闭？",
        "This view has unsaved edits. Closing it keeps the draft in the workbench. Close view?"))) return;
      tab.content.remove();
      this.tabs.splice(at,1);
      if (this.active===tab) this.active=this.tabs[at] ?? this.tabs[at-1];
    }
    if (action==="directory" && this.active) {
      this.category=this.active.artifact.category;
      this.mode="directory";
    }
    if (action==="step" && this.active) {
      this.step=this.active.artifact.step;
      this.mode="steps";
    }
    this.draw();
    if (action==="directory") $("browse-directory").querySelector<HTMLElement>("details[open] summary")?.focus();
    else if (action==="step") $("browse-step").querySelector<HTMLElement>("h3")?.focus();
    else $("workspace-tabs").querySelector<HTMLElement>(
      `[data-workspace-action="${action}"]${tab?`[data-tab="${at}"]`:""}`)?.focus({preventScroll:true});
  }

  draw() {
    const modes=$("browse-modes");
    modes.hidden=false;
    modes.innerHTML=`<button data-browse-mode="directory" aria-pressed="${this.mode==="directory"}">${t("工作目录","Directory")}</button>
      <button data-browse-mode="steps" aria-pressed="${this.mode==="steps"}">${t("步骤","Steps")}</button>`;
    const directory=$("browse-directory"), step=$("browse-step");
    directory.hidden=this.mode!=="directory";
    $("steps").hidden=!directory.hidden;
    $("steps").querySelectorAll<HTMLElement>("[data-browse-step]").forEach(button=>
      button.classList.toggle("browse-selected",button.dataset.browseStep===this.step));
    directory.setAttribute("aria-label",t("工作目录","Directory"));
    directory.innerHTML=(this.changes?`<button type="button" data-project-changes>${t("改动","Changes")}</button>`:"")+
      this.categories.map(category=>{
      const artifacts=this.artifacts.filter(a=>a.category===category.id);
      return `<details data-directory-category="${esc(category.id)}"${category.id===this.category?" open":""}>
        <summary>${esc(t(category.title,category.english ?? category.title))}</summary>
        ${artifacts.length?this.evidenceButtons(artifacts):`<p class="muted">${t("尚未生成产物","No artifact yet")}
          ${esc(this.missingCategory(category.id))}</p>`}</details>`;
    }).join("");
    const content=this.step && this.renderStep(this.step);
    step.hidden=this.mode!=="steps" || !content;
    step.innerHTML=content || "";
    const tabs=$("workspace-tabs");
    tabs.hidden=!this.tabs.length && !this.analysis;
    if (this.analysis?.dataset.workspaceView==="changes" && this.analysis.dataset.changesLocale!==studioLocale)
      this.analysis.dispatchEvent(new Event("studio-changes-language"));
    const second=!this.analysis && this.desktop.matches && this.split && this.tabs.find(tab=>tab.pinned && tab!==this.active);
    tabs.innerHTML=`<button data-workspace-action="home" aria-pressed="${!this.analysis && !this.active}">${t("工作流","Workflow")}</button>
      ${this.tabs.map((tab,index)=>{
        const a=tab.artifact;
        const versioned=a.view==="file" && this.tabs.some(other=>other!==tab && other.artifact.path===a.path);
        const label=this.label(a)+(versioned?" · "+a.digest.slice(0,8):"");
        return `<span class="workspace-tab"><button data-workspace-action="select" data-tab="${index}" aria-pressed="${!this.analysis && tab===this.active}">${esc(label)}</button>
          <button data-workspace-action="pin" data-tab="${index}" aria-pressed="${tab.pinned}" aria-label="${esc(t("固定","Pin")+" "+label)}">${tab.pinned?"●":"○"}</button>
          <button data-workspace-action="close" data-tab="${index}" aria-label="${esc(t("关闭","Close")+" "+label)}">×</button></span>`;
      }).join("")}
      ${this.desktop.matches && this.tabs.some(tab=>tab.pinned)?`<button data-workspace-action="split" aria-pressed="${this.split}">${t("并排","Split view")}</button>`:""}
      ${this.active?`<button class="link" data-workspace-action="directory">${t("在目录中定位","Locate in directory")}</button>
        <button class="link" data-workspace-action="step">${t("在步骤中定位","Locate step")}</button>`:""}`;
    $("workspace-panes").classList.toggle("workspace-split",!!second);
    const main=$("main"), wasHidden=main.hidden;
    main.hidden=!!this.active || !!this.analysis;
    if (wasHidden && !main.hidden && live && !data.projectContext) {
      const choice=$<HTMLSelectElement>("artifact-select");
      if (choice) displayPane(choice.value);
    }
    for (const tab of this.tabs) {
      const visible=!this.analysis && (tab===this.active || tab===second);
      tab.content.hidden=!visible;
      tab.content.style.order=tab===second?"1":"0";
      if (visible && !tab.ready) {
        tab.ready=true;
        tab.locale=studioLocale;
        tab.content.innerHTML=`<header class="bar"><div><h2></h2><small data-workspace-version></small></div></header>
          <div class="workspace-content" data-pane="${esc(tab.artifact.view)}"><p>${t("正在加载…","Loading…")}</p></div>`;
        const pending=tab.content.querySelector(".workspace-content > p");
        tab.localize=()=>{pending.textContent=t("正在加载…","Loading…");};
        void this.renderArtifact(tab).catch(error=>{
          tab.failed=true;
          const panel=tab.content.querySelector(".workspace-content");
          tab.localize=()=>{panel.textContent=trStatus(error.message);};
          tab.localize();
          panel.setAttribute("role","alert");
        }).finally(()=>{this.heading(tab);this.persist();});
      }
      if (visible && tab.locale!==studioLocale) {
        tab.locale=studioLocale;
        tab.localize?.();
        tab.content.querySelectorAll("[data-json-more]").forEach(control=>{
          control.textContent=t("继续展开","Show more");
        });
      }
      this.heading(tab);
    }
    this.persist();
  }
}

let workspaceReportNumber=0;

function workspaceMarkdown(panel:HTMLElement,text:string,tab:WorkspaceTab) {
  const article=document.createElement("article");
  article.className="report";
  panel.replaceChildren(article);
  paintPagedReport(article,text.split(/\r?\n/),`workspace-report-${++workspaceReportNumber}-`,tab);
}

function workspaceCases(panel:HTMLElement, inputs:MatrixInput[], cases:MatrixCase[], tab:WorkspaceTab) {
  const draft=tab.artifact.view==="matrix";
  panel.innerHTML=`${draft?`<div class="bar">${button("编辑情景草稿","workspace-editor","matrix")}</div>`:""}
    <label><span></span> <input type="search" value="${esc(tab.query)}"></label><div class="workspace-case-list"></div>`;
  const field=panel.querySelector("input"), list=panel.querySelector<HTMLElement>(".workspace-case-list");
  const filter=()=>{
    tab.query=field.value;
    const shown=cases.filter(row=>row.id.toLowerCase().includes(field.value.trim().toLowerCase()));
    list.replaceChildren();
    const current=workspace.findArtifact(3,tab.artifact.view,tab.artifact.revision,tab.artifact.digest);
    renderCases(list,inputs,shown,current && ["current","draft"].includes(current.state)?
      {view:tab.artifact.view,artifact:tab.artifact,query:tab.query}:undefined);
    for (const [index,row] of [...list.querySelectorAll("tbody tr")].entries()) {
      const name=row.firstElementChild, id=shown[index].id;
      const select=document.createElement("button");
      select.type="button";
      select.className="link";
      select.textContent=id;
      select.setAttribute("aria-pressed",String(tab.selected===id));
      select.onclick=()=>{
        tab.selected=id;
        list.querySelector('[aria-pressed="true"]')?.setAttribute("aria-pressed","false");
        select.setAttribute("aria-pressed","true");
        workspace.persist();
      };
      name.replaceChildren(select);
    }
  };
  field.oninput=filter;
  tab.localize=()=>{
    const scroll=list.scrollTop;
    panel.querySelector("label > span").textContent=t("筛选情景","Filter scenarios");
    if (draft) panel.querySelector('[data-action="workspace-editor"]').textContent=t("编辑情景草稿","Edit scenario draft");
    filter();
    list.scrollTop=scroll;
  };
  tab.localize();
  list.scrollTop=tab.scroll ?? 0;
  list.onscroll=()=>{tab.scroll=list.scrollTop;};
}

async function renderWorkflowArtifact(tab:WorkspaceTab) {
  const a=tab.artifact, panel=tab.content.querySelector<HTMLElement>(".workspace-content");
  if (a.view==="excel") {
    if (!canBrowseExcel() || a.digest!==data.source.workbook_sha256) throw Error(workspaceStates().stale);
    await previewExcel(panel,tab);
    return;
  }
  if (a.view==="graph" || a.view==="overview") {
    if (!model || a.digest!==workspace.findView(3,a.view)?.digest) throw Error(workspaceStates().stale);
    panel.insertAdjacentHTML("beforebegin",`<div class="bar">${button("打开本体编辑器","workspace-editor","graph")}</div>`);
    const editor=panel.previousElementSibling.querySelector<HTMLButtonElement>("button");
    const nameFor=(node:GraphNode)=>displayName(node,false);
    function drawObject(key:string) {
      const node=nodes.get(key) || current;
      tab.selected=node?.key;
      editor.dataset.objectKey=node?.key ?? "";
      paintDependencies(panel,node,nameFor);
      if (a.view==="graph" && node) {
        panel.insertAdjacentHTML("afterbegin",`<div class="pad"><h3>${esc(nameFor(node))}</h3>
          <small>${esc(node.key)} · ${esc(node.sources.join(" · "))}</small>
          <p>${esc(node.base.definition)}</p></div>`);
      }
    }
    tab.locateObject=drawObject;
    tab.localize=()=>{
      const {scrollTop,scrollLeft}=panel;
      editor.textContent=t("打开本体编辑器","Open ontology editor");
      drawObject(tab.selected || a.key);
      panel.scrollTo(scrollLeft,scrollTop);
    };
    tab.localize();
    panel.addEventListener("click",e=>{
      const clicked=(e.target as Element).closest<HTMLElement>("[data-output],[data-action=select]");
      const key=clicked?.dataset.output || clicked?.dataset.value;
      if (!key) return;
      e.stopPropagation();
      drawObject(key);
    });
    return;
  }
  if (a.view==="matrix") {
    const matrix=live?.matrix;
    if (!matrix || matrix.revision!==a.digest || matrix.submitted) throw Error(workspaceStates().stale);
    workspaceCases(panel,matrix.inputs.filter(row=>row.enabled),matrix.cases,tab);
    return;
  }
  const record=a.stage===3 && a.category==="inputs" && a.view!=="submitted" ? data.inputBoundary : stageReport(stagePage(a.stage));
  if (a.scenarioAvailability==="absent") {
    tab.localize=()=>{panel.textContent=t("此版本没有已提交情景。","This version has no submitted scenarios.");};
    tab.localize();
    return;
  }
  if (a.view==="approvals") {
    if (!record || record.jsonSha256!==a.digest) throw Error(workspaceStates().stale);
    tab.localize=()=>{
      const open=[...panel.querySelectorAll("details")].map(item=>item.open), top=panel.scrollTop;
      panel.innerHTML=approvals(record);
      panel.querySelectorAll("details").forEach((item,index)=>item.open=open[index] ?? false);
      panel.scrollTop=top;
    };
    tab.localize();
    return;
  }
  if (a.view==="evidence") {
    if (!record || record.jsonSha256!==a.digest) throw Error(workspaceStates().stale);
    const draw=()=>panel.innerHTML=(["report","json"] as const).map((kind,i)=>{
      const digest=i?record.jsonSha256:record.mdSha256;
      return `<p>${button(workspaceLabels()[kind],"workspace-evidence",JSON.stringify([a.stage,kind,record.revision,digest]),"link")}
        <code>${esc(digest)}</code></p>`;
    }).join("");
    tab.localize=()=>{draw();};
    tab.localize();
    return;
  }
  if (!live) {
    if (a.view==="report" && record?.revision===a.revision && record.mdSha256===a.digest && record.status!=="stale")
      workspaceMarkdown(panel,record.markdown,tab);
    else {
      tab.localize=()=>{
        panel.textContent=t("此版本未包含在离线快照中。","This version is not included in the offline snapshot.");
      };
      tab.localize();
    }
    return;
  }
  const params=new URLSearchParams({stage:String(a.stage),kind:a.view==="report"?"md":"json",sha:a.digest,
    revision:String(a.revision),...(a.view==="submitted"?{view:"submitted"}:{})});
  if (a.view==="report" && record?.revision===a.revision && record.mdSha256===a.digest &&
      record.status!=="stale" && record.markdown) {
    workspaceMarkdown(panel,record.markdown,tab);
    return;
  }
  if (a.view==="report") {
    const cache=reportCacheKey(a.stage,a.revision,a.digest);
    if (!reportPages.has(cache))
      reportPages.set(cache,fetchRecord(params).then(async reply=>(await reply.text()).split(/\r?\n/)));
    try {
      const lines=await reportPages.get(cache);
      if (!panel.isConnected) return;
      const article=document.createElement("article");
      article.className="report";
      panel.replaceChildren(article);
      paintPagedReport(article,lines,`workspace-report-${++workspaceReportNumber}-`,tab);
    } catch (error) { reportPages.delete(cache); throw error; }
  } else {
    const result=await (await fetchRecord(params)).json();
    if (!panel.isConnected) return;
    panel.replaceChildren();
    if (a.view==="submitted") workspaceCases(panel,result.inputs,result.cases,tab);
    else jsonRow(panel,record?.revision===a.revision?record.schemaVersion||"JSON":"JSON",result,true);
  }
}

function setupWorkflowWorkspace() {
  if (!data.workspace) return;
  const catalog=data.workspace;
  workspace=new StudioWorkspace(live?.project || data.fingerprint,catalog.categories,catalog.artifacts,
    renderWorkflowArtifact,id=>{
      const step=catalog.steps.find(row=>row.id===id);
      if (!step) return "";
      const index=stagePage(step.stage), report=stageReport(index);
      const deps=catalog.steps.slice(0,catalog.steps.indexOf(step)).slice(-1);
      const name=(i:number)=>t(i===calculationPage?"计算分类":stageNames[i]);
      const guide=report.guide;
      const items=catalog.artifacts.filter(a=>a.step===id);
      return `<h3 tabindex="-1">${stageNumber(index)} · ${esc(name(index))}</h3>
        ${step.stage===3 && !canBrowseExcel()?designProgress():""}
        ${deps.length?`<p>${t("前置步骤","Prerequisite")} · ${esc(name(stagePage(deps[0].stage)))}</p>`:""}
        ${guide?`<p>${esc(t(guide.title))}</p><p>${esc(t(guide.detail))}</p>`:""}
        ${report.reasons?.length?`<details><summary>${t("状态与证据","Status and evidence")}</summary>
          ${report.reasons.map(reason=>`<p>${esc(trStatus(reason))}</p>`).join("")}</details>`:""}
        ${items.length?workspace.evidenceButtons(items):`<p>${t("此步骤尚未生成产物","This step has no artifact yet")}</p>`}`;
    },category=>catalog.steps.filter(row=>row.category===category || (category==="inputs" && row.stage===3))
      .map(row=>t(row.stage===0?"计算分类":stageNames[stagePage(row.stage)])).join(" · "),
    tab=>(tab.artifact.view==="matrix" || tab.artifact.view==="graph") && !!(pendingDraft||saving),undefined,
    live?.project?{project:live.project,stepLabel:id=>{
      const stage=catalog.steps.find(row=>row.id===id)?.stage;
      return stage===undefined?id:`${stageNumber(stagePage(stage))} · ${t(stage===0?"计算分类":stageNames[stagePage(stage)])}`;
    }}:undefined);
  workspace.draw();
}
