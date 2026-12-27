type ChangeSource="git"|"scenarios";
type ChangeLocation={step:string;category:string};
type ChangeFile={path:string;state:string;code:string;reason?:string;locations:ChangeLocation[]};
type ChangeReply={project:string;source:ChangeSource;status:string;offset:number;total:number;
  snapshot?:string;
  baseline?:{head?:string;submitted?:{revision:number;digest:string};draft?:{revision:string}};
  location?:ChangeLocation;files?:ChangeFile[];file?:ChangeFile;patch?:{status:string;hunks:string[]};
  values?:{case:string;address:string;input:string;submitted:string|number|boolean|null;draft:string|number|boolean|null}[];
};

const changeComparisonLabels=()=>({
  staged:t("已暂存 · HEAD → 暂存区","Staged · HEAD → index"),
  unstaged:t("未暂存 · 暂存区 → 工作区","Unstaged · Index → working tree"),
  untracked:t("未跟踪 · 仅工作区","Untracked · Working tree only"),
  conflicted:t("冲突 · 分段差异不可用","Conflicted · hunks unavailable"),
} as Record<string,string>);

const changeStatusMessages=(source:ChangeSource)=>({
    noGit:t("当前项目没有 Git 仓库。","This project has no Git repository."),
    ignored:t("整个项目被上层 Git 仓库忽略。","The parent Git repository ignores this entire project."),
    queryError:t("比较查询失败，请刷新重试。","The comparison query failed. Refresh to retry."),
    clean:source==="git"?t("可比较范围内没有 Git 改动。","No Git changes in the readable project files."):
      t("已保存情景的标量输入值相同。","The saved scenarios have identical scalar input values."),
    missingSubmitted:t("没有可比较的已提交情景。","There are no comparable submitted scenarios."),
    invalidSubmitted:t("已提交版本或情景证据缺失、已过期或不匹配。","The submitted version or its scenario evidence is missing, stale, or mismatched."),
    missingDraft:t("没有独立保存的情景草稿。","There is no independently saved scenario draft."),
    invalidDraft:t("保存的情景草稿无效，或与当前工作簿和输入来源不匹配。","The saved scenario draft is invalid or does not match the current workbook and input source."),
    binary:t("二进制文件仅显示状态和路径。","Binary files show their path and status only."),
    unavailable:t("此文件或状态没有可读取的分段差异。","No readable hunks are available for this file and state."),
    limited:t("差异超过预览大小，显示可读取的片段。","The diff exceeds the preview limit. Available excerpts are shown."),
    metadata:t("此改动只有文件状态或属性变化。","Only the file status or metadata changed."),
    indeterminate:t("无法确认有 Git 过滤器的工作区文件是否改动。","Changes to worktree files with Git filters could not be confirmed."),
    filterUnavailable:t("未运行 Git 过滤器，无法核验此工作区差异。","Git filters were skipped. This worktree difference could not be verified."),
} as Record<string,string>);

function changeBaseline(reply:ChangeReply) {
  const baseline=reply?.baseline;
  if (!baseline) return "";
  if (reply.source==="git") return `<p>HEAD · <code>${esc(baseline.head ?? t("空树（尚无提交）","Empty tree (no commits)"))}</code></p>`;
  return `<p>${t("已提交","Submitted")} · ${baseline.submitted?
    `<code>R${baseline.submitted.revision} · ${esc(baseline.submitted.digest)}</code>`:"—"}<br>
    ${t("草稿","Draft")} · <code>${esc(baseline.draft?.revision ?? "—")}</code></p>`;
}

function changePatch(reply:ChangeReply,path?:string,state?:string,locations="") {
  if (!reply?.patch) return "";
  const {file,patch}=reply;
  const note=patch.status==="limited" && !patch.hunks.length?
    t("差异超过预览大小，无可显示的片段。","The diff exceeds the preview limit. No excerpts are available."):
    changeStatusMessages(reply.source)[patch.status];
  const heading=`<code>${esc(file?.path ?? path)}</code>`;
  return `<p>${heading} · ${esc(changeComparisonLabels()[file?.state ?? state])} ${locations}</p>
    ${note?`<p role="status">${esc(note)}</p>`:""}
    ${patch.hunks.map(hunk=>`<pre class="pad">${esc(hunk)}</pre>`).join("")}`;
}

function changeValues(reply:ChangeReply) {
  if (!reply?.values?.length) return "";
  const value=(item:string|number|boolean|null)=>esc(item===null?"—":String(item));
  return `<div class="analysis-table"><table><thead><tr>
    <th scope="col">${t("情景","Scenario")}</th><th scope="col">${t("输入","Input")}</th>
    <th scope="col">${t("已提交值","Submitted value")}</th><th scope="col">${t("草稿值","Draft value")}</th>
    </tr></thead><tbody>${reply.values.map(row=>`<tr><th scope="row">${esc(row.case)}</th>
    <td>${esc(row.input)} <code>${esc(row.address)}</code></td><td>${value(row.submitted)}</td><td>${value(row.draft)}</td></tr>`).join("")}
    </tbody></table></div>`;
}

function projectChanges(workspace:StudioWorkspace,binding:{project:string;context?:string},
                        source:ChangeSource,path?:string,state?:string,expected?:string,offset=0) {
  const pane=document.createElement("section");
  pane.className="panel workspace-artifact studio-changes";
  pane.dataset.workspaceView="changes";
  pane.setAttribute("aria-labelledby","project-changes-title");
  let reply:ChangeReply|undefined,reading=false,request=0,error="",changed=false;
  let locations:ChangeLocation[]=[];
  const locate=(location:ChangeLocation)=>{
    const index=locations.push(location)-1;
    return `<button type="button" class="link" data-changes-locate="${index}">${esc(workspace.stepLabel(location.step))}</button>`;
  };

  function draw() {
    pane.dataset.changesLocale=studioLocale;
    locations=[];
    const labels=changeComparisonLabels(), status=changeStatusMessages(source);
    const details=changePatch(reply,path,state,reply?.file?.locations.map(locate).join(" "));
    const files=reply?.files?.length?`<ul>${reply.files.map((file,index)=>`<li>
      ${["staged","unstaged"].includes(file.state)?`<button data-changes-file="${index}" type="button"><code>${esc(file.path)}</code></button>`:
        `<code>${esc(file.path)}</code>`} <small>${esc(labels[file.state])} · ${esc(status[file.reason] ?? file.code)}</small>
      ${file.locations.map(locate).join(" ")}</li>`).join("")}</ul>`:"";
    const count=(reply?.files ?? reply?.values ?? []).length;
    pane.innerHTML=`<header class="bar"><div><h1 id="project-changes-title" tabindex="-1">${t("改动","Changes")}</h1>
      <small>${esc(binding.project)}</small></div><div class="row">
      <button type="button" data-changes-refresh>${t("刷新","Refresh")}</button>
      <button type="button" data-changes-close>${t("返回","Back")}</button></div></header>
      <div class="workspace-content pad">
      <div class="row"><button type="button" data-changes-source="git" aria-pressed="${source==="git"}">${t("Git 文件改动","Git file changes")}</button>
      ${binding.context?"":`<button type="button" data-changes-source="scenarios" aria-pressed="${source==="scenarios"}">${t("已保存情景差异","Saved scenario differences")}</button>`}
      ${path?`<button type="button" data-changes-list>${t("全部文件","All files")}</button>`:""}</div>
      ${reading?`<p role="status">${t("正在比较…","Comparing…")}</p>`:changed?`<p role="alert">${t(
        "此比较的来源已发生变化。选择刷新以读取当前比较。","The captured comparison changed. Refresh to read the current comparison.")}</p>`:
        error?`<p role="alert">${esc(error)}</p>`:
        `${changeBaseline(reply)}${reply?.location?`<p>${locate(reply.location)}</p>`:""}
        ${status[reply?.status]?`<p role="status">${esc(status[reply.status])}</p>`:""}
        ${details}${files}${changeValues(reply)}
        ${!path && reply?.total>count?`<div class="row"><span>${offset+1}–${offset+count} / ${reply.total}</span>
          <button type="button" data-changes-page="previous"${offset===0?" disabled":""}>${t("上一页","Previous")}</button>
          <button type="button" data-changes-page="next"${offset+count>=reply.total?" disabled":""}>${t("下一页","Next")}</button></div>`:""}`}
      </div>`;
  }

  async function load(focus:string) {
    const id=++request;
    reading=true;
    changed=false;
    error="";
    draw();
    pane.querySelector<HTMLElement>(focus)?.focus({preventScroll:true});
    try {
      const result=await api<ChangeReply>("/api/project-changes",{...binding,source,offset,...(path?{path,state}:{})});
      if (id===request) {
        changed=!!expected && result.snapshot!==expected;
        reply=changed?undefined:result;
      }
    } catch (err) { if (id===request) error=err.message; }
    if (id===request && pane.isConnected) {
      const restoreFocus=pane.contains(document.activeElement);
      reading=false;
      draw();
      if (restoreFocus) (pane.querySelector<HTMLElement>(focus) ?? pane.querySelector<HTMLElement>("h1"))?.focus({preventScroll:true});
    }
  }

  pane.onclick=event=>{
    const control=(event.target as Element).closest<HTMLButtonElement>("button");
    if (!control) return;
    if (control.hasAttribute("data-changes-close")) {
      workspace.closeAnalysis();
      document.querySelector<HTMLElement>("[data-project-changes]")?.focus();
    } else if (control.dataset.changesLocate!==undefined) {
      const location=locations[Number(control.dataset.changesLocate)];
      if (location) workspace.locate(location.step,location.category);
    } else if (control.dataset.changesSource) {
      const next=control.dataset.changesSource as ChangeSource;
      if (source===next && !path) return;
      source=next;
      path=state=undefined;
      expected=undefined;
      offset=0;
      void load(`[data-changes-source="${source}"]`);
    } else if (control.hasAttribute("data-changes-refresh")) {
      expected=undefined;
      offset=0;
      void load("[data-changes-refresh]");
    } else if (control.hasAttribute("data-changes-list")) {
      path=state=undefined;
      expected=undefined;
      void load("h1");
    } else if (control.dataset.changesFile!==undefined) {
      ({path,state}=reply.files[Number(control.dataset.changesFile)]);
      expected=undefined;
      void load("h1");
    } else if (control.dataset.changesPage) {
      offset=control.dataset.changesPage==="previous"?Math.max(0,offset-30):offset+30;
      expected=undefined;
      void load("h1");
    }
  };
  pane.addEventListener("studio-changes-language", draw);
  workspace.showAnalysis(pane);
  if (!dockedCodex.matches && !$("codex").hidden) toggleCodex(false,false);
  void load("h1");
}
