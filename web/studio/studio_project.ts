interface StudioProjectStep {
  id: string; title: string; category: string; after: string[]; tools: string[];
  artifacts: {path: string; available: boolean}[];
}
interface StudioProjectContext {
  id?: string; project: string; title: string; directory: string; error?: string; serviceError?: string;
  revision?:string;
  categories?: {id: string; title: string}[]; steps?: StudioProjectStep[];
  services?: Record<string, {available: boolean; reason?: string}>;
  tools?: Record<string, {available: boolean; reason?: string}>;
}

function setupStudioProject(context: StudioProjectContext) {
  document.body.classList.add("live", "studio-project");
  $("live-controls").hidden = false;
  $("import").hidden = $("export").hidden = $("verify").hidden = true;
  document.querySelector<HTMLElement>('#live-controls [data-action="new-project"]').hidden = true;
  $("file").textContent = context.title;
  document.title = `${context.title} · Studio`;
  $("tools").hidden = true;
  $("open-codex").hidden = !!context.error;
  const form = $<HTMLFormElement>("codex-form");
  form.querySelectorAll<HTMLElement>("#codex-scope, #codex-context, button[value=discover], button[value=review]")
    .forEach(el => el.hidden = true);
  $("chat-history").hidden = true;

  const picker = $<HTMLSelectElement>("project-select");
  picker.replaceChildren(...live.projects.map(name => new Option(name, name, false, name === context.project)));
  const binding = {project: context.project, context: context.id};
  const deepLink=new URLSearchParams(location.search);
  const locationFor = (project: string) => "/?" + new URLSearchParams({project,
    ...(context.id ? {context: context.id} : {})});
  picker.onchange = () => location.assign(locationFor(picker.value));
  if (context.id) {
    history.replaceState(null, "", locationFor(context.project));
    window.addEventListener("pagehide", () => {
      void fetch("/api/project-close", {method: "POST", keepalive: true,
        headers: {"Content-Type": "application/json", "X-Studio-Token": live.token},
        body: JSON.stringify(binding)}).catch(() => {});
    }, {once: true});
  }

  const available = Object.values(context.tools ?? {}).some(tool => tool.available);
  const checkbox = $<HTMLInputElement>("chat-mcp");
  checkbox.checked = false;
  let grantVersion=0;
  $("chat-mcp-option").hidden = !available;
  const input = $<HTMLTextAreaElement>("codex-input");
  const send = form.querySelector<HTMLButtonElement>('button[value="chat"]');
  const nav = $("steps");
  const main = $("main");
  const directory = $("origin");
  const key = `studio.project.step.${context.project}`;
  const steps = context.steps ?? [];
  let selected = steps.find(step => step.id === sessionStorage.getItem(key)) ?? steps[0];
  const artifacts:WorkspaceArtifact[]=steps.flatMap(step=>step.artifacts.map(file=>({
    view:"file",step:step.id,category:step.category,path:file.path,digest:"",
    state:file.available?"current":"missing",
  })));
  type ArtifactReply={text?:string;artifactSha256:string;category:string};
  const latestReads=new Map<string,Promise<ArtifactReply>>();
  let fileOpenRequest=0;
  function fetchFile(a:WorkspaceArtifact,knownArtifactSha256?:string[]) {
    return api<ArtifactReply>("/api/project-artifact",{...binding,step:a.step,path:a.path,
      ...(a.digest?{artifactSha256:a.digest,projectRevision:context.revision}:{knownArtifactSha256})});
  }
  async function openLatest(a:WorkspaceArtifact) {
    const request=++fileOpenRequest, identity=JSON.stringify([a.step,a.path]);
    if (!latestReads.has(identity)) {
      latestReads.set(identity,fetchFile(a,workspace.fileDigests(a.path)).finally(()=>latestReads.delete(identity)));
    }
    try {
      const reply=await latestReads.get(identity);
      if (request===fileOpenRequest)
        workspace.openCurrentFile({...a,digest:reply.artifactSha256,category:reply.category,state:"current"},reply.text);
    } catch (error) { if (request===fileOpenRequest) tell(error.message); }
  }
  const titleOf = (id: string) => steps.find(step => step.id === id)?.title ?? id;
  const reasons = () => ({ notConfigured:t("未配置服务","Service not configured"),
    invalidConfig:t("服务配置有误","Invalid service configuration"),
    offline:t("服务离线","Service offline"), notAvailable:t("没有获准的只读工具","Read-only tool unavailable") });

  function chatLabel() {
    $("chat-context").textContent = (selected?.title ?? context.title) +
      (checkbox.checked ? t(" · 只读查询", " · Read-only access") : "");
  }

  function draw() {
    document.querySelector<HTMLElement>(".shell aside .caption").textContent = t("项目步骤", "Project steps");
    nav.setAttribute("aria-label", t("项目步骤", "Project steps"));
    $("model-caption").textContent = t("项目目录", "Project directory");
    $("model-caption").hidden = !!context.error;
    directory.innerHTML = `<p>${esc(context.directory)}</p>${(context.categories ?? []).map(category =>
      `<section data-category="${esc(category.id)}"><h3>${esc(category.title)}</h3></section>`).join("")}`;
    $("chat-options").querySelector("summary").textContent = t("选项", "Options");
    $("chat-mcp-label").textContent = t("允许 Codex 只读查询此项目", "Allow read-only queries for this project");
    input.placeholder = t("提问，或说明要查看的内容…", "Ask about this project…");
    chatLabel();
    conversationUI?.draw();
    nav.innerHTML = steps.map(step =>
      `<button type="button" data-project-step="${esc(step.id)}" data-browse-step="${esc(step.id)}"${step === selected ? ' class="active" aria-current="step"' : ""}>
      ${esc(step.title)}${step.tools.some(ref => !context.tools[ref].available) ?
        `<small>${esc(t("查询不可用", "Query unavailable"))}</small>` : ""}</button>`).join("");
    const details = selected ? `<p class="muted">${t("仅供导航", "Navigation only")}</p>
      <p id="project-step-category">${t("目录分类", "Directory category")} · ${esc(context.categories.find(
        category => category.id === selected.category)?.title)}</p>
      ${selected.after.length ? `<p>${t("前置步骤", "Prerequisites")} · ${esc(selected.after.map(titleOf).join(" · "))}</p>` : ""}
      ${selected.tools.length ? `<h2>${t("工具", "Tools")}</h2><ul>${selected.tools.map(ref => {
        const tool = context.tools[ref];
        return `<li><code>${esc(ref)}</code> · ${esc(tool.available ? t("可用", "Available") : reasons()[tool.reason as keyof ReturnType<typeof reasons>])}</li>`;
      }).join("")}</ul>` : ""}
      ${selected.artifacts.length ? `<h2>${t("产物", "Artifacts")}</h2><ul>${selected.artifacts.map(item =>
        `<li>${item.available ? `<button type="button" data-project-artifact="${esc(item.path)}">${esc(item.path)}</button>` :
          `${esc(item.path)} · ${t("未找到文件", "File missing")}`}</li>`).join("")}</ul>` : ""}` : "";
    main.innerHTML = `<div class="bar heading"><h1>${esc(selected?.title ?? context.title)}</h1></div>
      ${context.error ? `<p class="warning" role="alert">${esc(context.error)}</p>` :
        `${context.serviceError ? `<p class="warning" role="alert">${esc(context.serviceError)}</p>` : ""}
        ${details ? `<section class="panel pad" id="project-step">${details}</section>` : ""}`}`;
    $("reopen-project").textContent=t("重新打开项目", "Reopen project");
    workspace?.draw();
  }

  $("live-controls").insertAdjacentHTML("beforeend",'<button type="button" id="reopen-project"></button>');
  $("reopen-project").onclick = () => location.reload();
  if (!context.error) workspace=new StudioWorkspace("project."+context.project,context.categories,artifacts,
    async tab=>{
      const a=tab.artifact, panel=tab.content.querySelector<HTMLElement>(".workspace-content");
      if (!steps.some(row=>row.id===a.step && row.artifacts.some(file=>file.path===a.path)))
        throw Error(t("项目定义中没有此产物。","This artifact is absent from the project definition."));
      let content=tab.text;
      delete tab.text;
      if (content===undefined) {
        const reply=await fetchFile(a);
        a.digest=reply.artifactSha256;
        a.category=reply.category;
        content=reply.text;
      }
      if (/\.md$/i.test(a.path)) workspaceMarkdown(panel,content,tab);
      else if (/\.json$/i.test(a.path)) {
        panel.replaceChildren();
        jsonRow(panel,a.path,JSON.parse(content),true);
      } else panel.innerHTML=`<pre class="pad">${esc(content)}</pre>`;
    },id=>{
      const step=steps.find(row=>row.id===id);
      return step?`<h3 tabindex="-1">${esc(step.title)}</h3>
        <p>${esc(context.categories.find(row=>row.id===step.category)?.title)}</p>
        ${step.after.length?`<p>${t("前置步骤","Prerequisites")} · ${esc(step.after.map(titleOf).join(" · "))}</p>`:""}
        ${workspace.evidenceButtons(artifacts.filter(a=>a.step===id))}`:"";
    },category=>steps.filter(step=>step.category===category).map(step=>step.title).join(" · "),undefined,
    artifact=>void openLatest(artifact),{...binding,stepLabel:titleOf});

  nav.onclick = event => {
    const button = (event.target as Element).closest<HTMLElement>("[data-project-step]");
    if (!button) return;
    selected = steps.find(step => step.id === button.dataset.projectStep);
    sessionStorage.setItem(key, selected.id);
    workspace.selectStep(selected.id);
    draw();
    nav.querySelector<HTMLElement>('[aria-current="step"]').focus();
  };
  function openArtifact(step:string,path:string,digest="") {
    const artifact=artifacts.find(row=>row.step===step && row.path===path);
    if (artifact && digest) {fileOpenRequest++;workspace.open({...artifact,digest});}
    else if (artifact) void openLatest(artifact);
    else tell(t("项目定义中没有此产物。","This artifact is absent from the project definition."));
  }
  function locate(query:URLSearchParams) {
    const target=steps.find(row=>row.id===query.get("step") && row.category===query.get("category"));
    if (target) workspace.locate(target.id,target.category);
    else tell(t("步骤链接已失效。","The step link is no longer current."));
  }
  $("codex-messages").addEventListener("click",event=>{
    const link=(event.target as Element).closest<HTMLAnchorElement>("a");
    if (!link) return;
    const url=new URL(link.href), query=url.searchParams;
    if (url.origin!==location.origin || url.pathname!=="/" || query.get("project")!==context.project ||
        !(query.has("artifactSha256") || query.has("category") || query.has("changes"))) return;
    event.preventDefault();
    if (workspace.openChangesLink(query)) return;
    if (query.get("projectRevision")!==context.revision)
      tell(t("产物链接已失效。","The artifact link is no longer current."));
    else if (query.has("artifactSha256")) openArtifact(query.get("step"),query.get("artifact"),query.get("artifactSha256"));
    else locate(query);
  });
  main.onclick = event => {
    const control = (event.target as Element).closest<HTMLElement>("[data-project-artifact]");
    if (control) openArtifact(selected.id,control.dataset.projectArtifact);
  };
  checkbox.onchange = async () => {
    checkbox.disabled = send.disabled = true;
    try {
      const reply = await api<{enabled: boolean; grantVersion:number}>("/api/project-access", {...binding, enabled: checkbox.checked});
      checkbox.checked = reply.enabled;
      grantVersion=reply.grantVersion;
    } catch (error) { checkbox.checked = false; tell(error.message); }
    finally { checkbox.disabled = false; conversationUI?.draw(); chatLabel(); }
  };
  form.onsubmit = event => {
    event.preventDefault();
    $<HTMLDetailsElement>("chat-options").open=false;
    conversationUI?.send(input.value.trim());
  };
  input.onkeydown = event => {
    if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      form.requestSubmit(send);
    }
  };
  $("codex-scrim").onclick = () => toggleCodex(false);
  $("codex").onkeydown = event => { if (event.key === "Escape") toggleCodex(false); };
  studioPreferences(draw);
  const artifact=deepLink.get("artifact"), step=steps.find(row=>row.id===deepLink.get("step"));
  const checksum=deepLink.get("artifactSha256");
  const linked=artifact && step && checksum && deepLink.get("projectRevision")===context.revision &&
      step.artifacts.some(item=>item.path===artifact && item.available);
  if (linked) selected=step;
  if (!context.error) conversationUI=new ConversationUI(binding,()=>({step:selected?.id ?? null,
    configRevision:context.revision,grantVersion}),scope=>scope.stepTitle ?? (scope.step?titleOf(scope.step):context.title),
    false,()=>JSON.stringify([selected?.id,workspace?.activeArtifact,workspace?.analysisRequest,fileOpenRequest]));
  draw();
  if (linked) openArtifact(step.id,artifact,checksum);
  else if (artifact) tell(t("产物链接已失效。","The artifact link is no longer current."));
  else if (deepLink.has("category") && deepLink.get("projectRevision")===context.revision) locate(deepLink);
  else workspace?.openChangesLink(deepLink);
  if (!context.error) toggleCodex(dockedCodex.matches, false);
}
