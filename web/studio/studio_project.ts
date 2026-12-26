interface StudioProjectStep {
  id: string; title: string; category: string; after: string[]; tools: string[];
  artifacts: {path: string; available: boolean}[];
}
interface StudioProjectContext {
  id?: string; project: string; title: string; directory: string; error?: string; serviceError?: string;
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
  $("chat-mcp-option").hidden = !available;
  $("chat-options").hidden = !available;
  const input = $<HTMLTextAreaElement>("codex-input");
  const send = form.querySelector<HTMLButtonElement>('button[value="chat"]');
  const nav = $("steps");
  const main = $("main");
  const directory = $("origin");
  const messages = $("codex-messages");
  const key = `studio.project.step.${context.project}`;
  const steps = context.steps ?? [];
  let selected = steps.find(step => step.id === sessionStorage.getItem(key)) ?? steps[0];
  let working = false;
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
    nav.innerHTML = steps.map(step =>
      `<button type="button" data-project-step="${esc(step.id)}"${step === selected ? ' class="active" aria-current="step"' : ""}>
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
    main.innerHTML = `<div class="bar heading"><h1>${esc(selected?.title ?? context.title)}</h1>
      <button type="button" id="reopen-project">${t("重新打开项目", "Reopen project")}</button></div>
      ${context.error ? `<p class="warning" role="alert">${esc(context.error)}</p>` :
        `${context.serviceError ? `<p class="warning" role="alert">${esc(context.serviceError)}</p>` : ""}
        ${details ? `<section class="panel pad" id="project-step">${details}</section>` : ""}
        <section class="panel pad" id="project-result" aria-live="polite" hidden></section>`}`;
    $("reopen-project").onclick = () => location.reload();
  }

  function result(title: string, content: string, prose = false) {
    const panel = $("project-result");
    panel.innerHTML = `<h2>${esc(title)}</h2>${prose ? markdown(content) : `<pre>${esc(content)}</pre>`}`;
    panel.hidden = false;
  }

  nav.onclick = event => {
    const button = (event.target as Element).closest<HTMLElement>("[data-project-step]");
    if (!button) return;
    selected = steps.find(step => step.id === button.dataset.projectStep);
    sessionStorage.setItem(key, selected.id);
    draw();
    nav.querySelector<HTMLElement>('[aria-current="step"]').focus();
  };
  main.onclick = async event => {
    const control = (event.target as Element).closest<HTMLElement>("[data-project-artifact]");
    if (!control) return;
    const step = selected;
    const path = control.dataset.projectArtifact;
    try {
      const reply = await api<{text: string}>("/api/project-artifact", {...binding, step: step.id, path});
      if (step === selected) result(path, reply.text);
    } catch (error) { tell(error.message); }
  };
  checkbox.onchange = async () => {
    checkbox.disabled = send.disabled = true;
    try {
      const reply = await api<{enabled: boolean}>("/api/project-access", {...binding, enabled: checkbox.checked});
      checkbox.checked = reply.enabled;
    } catch (error) { checkbox.checked = false; tell(error.message); }
    finally { checkbox.disabled = false; send.disabled = working; chatLabel(); }
  };
  form.onsubmit = async event => {
    event.preventDefault();
    const message = input.value.trim();
    if (!message || working || checkbox.disabled) return;
    const step = selected;
    const add = (role: "user" | "assistant", value: string) => {
      const article = document.createElement("article");
      article.className = `message ${role}`;
      article.innerHTML = role === "user" ? `<p>${esc(value)}</p>` : markdown(value);
      messages.append(article);
      messages.scrollTop = messages.scrollHeight;
    };
    working = send.disabled = true;
    input.value = "";
    add("user", message);
    try {
      const {answer} = await api<{answer: string}>("/api/project-chat", {...binding, step: step?.id ?? null,
        message, locale: studioLocale});
      add("assistant", answer);
      if (step === selected) result(message, answer, true);
    } catch (error) { tell(error.message); }
    finally { working = false; send.disabled = checkbox.disabled; }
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
  draw();
  if (!context.error) toggleCodex(dockedCodex.matches, false);
}
