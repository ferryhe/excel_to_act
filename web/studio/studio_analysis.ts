type AnalysisKey=string|number;
type AnalysisScalar=AnalysisKey|boolean|null;
type AnalysisRecord=Record<string,unknown>;
type AnalysisLink={url:string;label:string};
type AnalysisData={
  offset?:number;total?:number;source?:string;revision?:AnalysisKey;sourceRevision?:AnalysisKey;workbookSha256?:string;
  inputs?:{address:string;name?:string;base:AnalysisScalar}[];
  cases?:{id:AnalysisKey;values:Record<string,AnalysisScalar>;changedVectors?:Record<string,number>}[];
  object?:AnalysisObject; upstream?:AnalysisPage<AnalysisObject>; downstream?:AnalysisPage<AnalysisObject>;
  sheet?:string; cells?:ExcelCell[]; scope?:string; case_id?:string; caseIds?:string[]; caseTotal?:number;
  status?:string; reason?:string; evidence_reason?:string;
  rows?:AnalysisRecord[]; dependencies?:Record<string,{active_reads?:{addresses:string[]}[]}>;
  text?:string; kind?:string;
} & AnalysisRecord;
type AnalysisObject={key:string;sources:string[];offsets?:number[];fields?:{label?:string}};
type AnalysisPage<T>={offset:number;total:number;items:T[]};
interface AnalysisResult {
  resultId:string;group?:string;service:string;tool:string;component:string;data?:AnalysisData;
  reason?:string;text?:string;version?:AnalysisKey;links?:AnalysisLink[];key?:string;columns?:string[];rows?:string;
  pageable?:boolean;
}
interface AnalysisResponse {
  results:AnalysisResult[];choices?:{result:string;key?:AnalysisKey;reason?:string}[];
  status?:ConversationStatus;expired?:boolean;links?:AnalysisLink[];reason?:string;
}
const analysisValue=(value:unknown)=>value===undefined?"—":JSON.stringify(value);
function analysisReason(reason:string) {
  return ({
    invalidOutput:t("工具输出不符合声明的数据结构。","Tool output does not match its declared schema."),
    invalidSchema:t("工具声明的输出结构无效。","The tool declared an invalid output schema."),
    invalidFields:t("组件缺少字段、字段类型不符或对象键无效。","Required fields, field types or object keys are invalid."),
    invalidRange:t("工具返回的分页范围与记录不一致。","The reported page range disagrees with the returned records."),
    versionMismatch:t("结果来源或版本不一致。请重新查询。","The result source or version differs. Query again."),
    unknownComponent:t("项目配置指定的组件不可用。","The component configured by the project is unavailable."),
    incompatibleComponent:t("助手选择的组件不兼容，已保留原始结果。","The selected component is incompatible. The original result is available."),
    missingPayload:t("执行端没有提供可读的原始结果。","The execution service did not provide a readable original result."),
    toolError:t("工具查询失败。","Tool query failed."),
    pageInterrupted:t("续页未完成，已保留此前结果。","The next page did not complete. Earlier results remain available."),
  } as Record<string,string>)[reason] || "";
}

function analysisTable(columns:string[], rows:string[][], identity:string) {
  return rows.length ? `<div class="analysis-table" data-analysis-scroll="table-${esc(identity)}"><table><thead><tr>
    ${columns.map(name=>`<th scope="col">${esc(name)}</th>`).join("")}</tr></thead>
    <tbody>${rows.map(row=>`<tr>${row.map(value=>`<td>${value}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`
    : `<p>${t("已加载范围内没有记录。","There are no records in the loaded range.")}</p>`;
}

function analysisPages<T>(pages:AnalysisPage<T>[]) {
  const total=pages[0]?.total;
  const entries=new Map<number,T>();
  for (const page of pages) if (page.total===total) {
    page.items.forEach((row,index)=>{if (!entries.has(page.offset+index)) entries.set(page.offset+index,row);});
  }
  return {rows:[...entries].sort(([a],[b])=>a-b).map(([,row])=>row), total};
}

function analysisMore(pages:AnalysisResult[]) {
  const first=pages[0];
  if (!first.group || !first.pageable || first.version===null || first.version===undefined) return false;
  if (first.component==="dependencies") return (["upstream","downstream"] as const).some(side=>{
    const {rows,total}=analysisPages(pages.map(row=>row.data[side]));
    return rows.length<total;
  });
  const field=({table:first.rows,scenarios:"cases",reconciliation:"rows",report:"text"} as Record<string,string>)[first.component];
  if (!field) return false;
  const {rows,total}=analysisPages(pages.map(row=>({offset:row.data.offset,total:row.data.total,
    items:row.component==="report"?Array.from(row.data.text):row.data[field] as unknown[]})));
  return rows.length<total;
}

const analysisComponentId=(row:AnalysisResult)=>row.version==null?row.resultId:row.group || row.resultId;

class StudioAnalysis {
  readonly content=document.createElement("section");
  private results=new Map<string,AnalysisResult>();
  private field?:string;
  private edge?:{trace:string;key:string};
  private selected=new Map<string,string>();
  private state?:AnalysisResponse;
  private pending=false;
  private signature="";
  private scroll=0;
  private openDetails=new Set<string>();
  private renderKey="";
  private localKey:string;

  constructor(private turn:ConversationTurn, private load:(known:string[],more?:string)=>Promise<AnalysisResponse>,
              private workbook:boolean, private grantVersion:()=>number) {
    this.content.className="workspace-artifact panel studio-analysis";
    this.content.dataset.analysisTurn=turn.request;
    this.localKey=`studio.analysis.${turn.project}.${turn.request}`;
    try {
      const saved=JSON.parse(sessionStorage.getItem(this.localKey) || "{}");
      this.field=saved.field;
      this.edge=saved.edge;
      this.scroll=saved.scroll ?? 0;
      this.selected=new Map(saved.selected ?? []);
    } catch { /* Components remain usable without storage. */ }
    this.content.onclick=event=>{
      const link=(event.target as Element).closest<HTMLAnchorElement>("a[data-analysis-link]");
      if (link) {
        const url=new URL(link.href);
        if (url.origin===location.origin && url.pathname==="/" && workspace?.openChangesLink(url.searchParams)) {
          event.preventDefault();
          return;
        }
      }
      if (link && this.workbook) {
        event.preventDefault();
        openConversationSource(link);
        return;
      }
      const control=(event.target as Element).closest<HTMLButtonElement>("button");
      if (!control) return;
      if (control.hasAttribute("data-analysis-close")) return workspace?.closeAnalysis();
      const d=control.dataset;
      if (d.analysisMore) return void this.fetch(d.analysisMore);
      if (d.analysisObject && d.analysisTrace) this.edge={trace:d.analysisTrace,key:d.analysisObject};
      if (d.analysisRecord) this.selected.set(d.analysisResult,d.analysisRecord);
      this.save();
      this.draw();
    };
    this.content.onchange=event=>{
      const field=(event.target as Element).closest<HTMLSelectElement>("[data-analysis-field]");
      if (field) {
        this.field=field.value;
        this.save();
        this.draw();
      }
    };
    this.content.addEventListener("scroll",()=>{
      this.scroll=this.content.scrollTop;
      this.save();
    });
    this.content.addEventListener("toggle",event=>{
      const details=event.target as HTMLDetailsElement;
      if (details.dataset.analysisDetails) {
        if (details.open) this.openDetails.add(details.dataset.analysisDetails);
        else this.openDetails.delete(details.dataset.analysisDetails);
      }
    },true);
  }

  private save() {
    try { sessionStorage.setItem(this.localKey,JSON.stringify({field:this.field,edge:this.edge,scroll:this.scroll,
      selected:[...this.selected]})); }
    catch { /* The current pane still owns its controls. */ }
  }

  update(turn:ConversationTurn) {
    this.turn=turn;
    if (this.content.isConnected) this.refresh();
  }

  refresh() {
    const signature=this.currentSignature();
    if (signature!==this.signature && !this.pending) {
      this.signature=signature;
      void this.fetch();
    }
    const local=JSON.stringify([studioLocale,!!$<HTMLInputElement>("chat-mcp").checked]);
    if (local!==this.renderKey) {
      this.renderKey=local;
      this.draw();
    }
  }

  private currentSignature() {
    const scope=this.workbook?[mcpGrant,live.manifest,version,live.matrix?.revision]:
      [$<HTMLInputElement>("chat-mcp").checked,this.grantVersion()];
    return JSON.stringify([scope,this.turn.status,this.turn.tools.map(tool=>tool.resultId).filter(Boolean)]);
  }

  private async fetch(more?:string) {
    if (this.pending) return;
    this.pending=true;
    const before=this.currentSignature();
    try {
      const reply=await this.load([...this.results.keys()],more);
      this.state=reply;
      if (reply.expired) this.results.clear();
      for (const result of reply.results) this.results.set(result.resultId,result);
    } catch (error) {
      if (error.status===401 || error.status===403) {
        this.state={results:[],expired:true};
        this.results.clear();
      } else {
        this.state={...this.state,results:[],reason:"pageInterrupted"};
        this.signature="";
      }
    } finally {
      this.pending=false;
      if (this.content.isConnected) {
        this.draw();
        if (before!==this.currentSignature()) this.refresh();
      }
    }
  }

  private links(links:AnalysisLink[]=[]){
    return links.map(({url,label})=>`<a data-analysis-link href="${esc(url)}">${esc(inputEvidenceLink(url)?
      t("查看 Excel 逐项实算记录","View Excel calculation records"):t(label,workspaceLabels()[label] || label))}</a>`).join(" · ");
  }

  private range(size:number,total?:number) {
    const active=conversationActive(this.turn.status);
    const incomplete=total===undefined || size<total;
    return `<p class="muted">${esc(t(`已加载 ${size}${total===undefined?"":` / ${total}`}`,
      `Loaded ${size}${total===undefined?"":` / ${total}`}`))}${incomplete && total!==undefined
        ? ` · ${active?t("仍在查询","Query in progress"):this.turn.status==="interrupted"?t("已中断","Interrupted"):
          t("范围未完整","Incomplete range")}`:""}</p>`;
  }

  private groups() {
    const order=this.state?.choices?.map(choice=>choice.result) || [];
    const ranked=Array.from(this.results.values()).sort((a,b)=>
      (order.includes(a.resultId)?order.indexOf(a.resultId):order.length)-
      (order.includes(b.resultId)?order.indexOf(b.resultId):order.length));
    const groups=new Map<string,AnalysisResult[]>();
    for (const row of ranked) {
      if (!row.data && row.component!=="text" && row.component!=="error") continue;
      const id=analysisComponentId(row);
      const prior=groups.get(id);
      if (!prior) groups.set(id,[row]);
      else if (prior[0].version!==null && prior[0].version!==undefined && row.version===prior[0].version &&
               row.component===prior[0].component) prior.push(row);
      else groups.set(row.resultId,[{...row,group:undefined,reason:"versionMismatch"}]);
    }
    return Array.from(groups.values());
  }

  private coverage(groups:AnalysisResult[][]) {
    const sources=groups.filter(rows=>rows[0].component==="scenarios" && !rows[0].reason);
    const drafts=sources.filter(rows=>rows[0].data.source==="draft");
    const submissions=sources.filter(rows=>rows[0].data.source==="submitted");
    if (drafts.length!==1 || submissions.length!==1) return "";
    const [draft,submitted]=[drafts[0],submissions[0]].map(rows=>{
      const inputs=rows[0].data.inputs;
      const {rows:cases,total}=analysisPages(rows.map(row=>({
        offset:row.data.offset,total:row.data.total,items:row.data.cases})));
      const actual=(input:typeof inputs[number],test:typeof cases[number])=>
        Object.hasOwn(test.values,input.address)?test.values[input.address]:input.base;
      const values=new Map<string,Map<string,AnalysisKey[]>>();
      for (const input of inputs) {
        const tested=new Map<string,AnalysisKey[]>();
        for (const test of cases) {
          const token=analysisValue(actual(input,test));
          if (!tested.has(token)) tested.set(token,[]);
          tested.get(token).push(test.id);
        }
        values.set(input.address,tested);
      }
      const combinations=new Map<string,AnalysisKey[]>();
      const fields=[...inputs].sort((a,b)=>a.address.localeCompare(b.address));
      for (const test of cases) {
        const key=JSON.stringify(fields.map(input=>[input.address,actual(input,test)]));
        if (!combinations.has(key)) combinations.set(key,[]);
        combinations.get(key).push(test.id);
      }
      return {values, combinations, cases, total, links:rows[0].links, revision:rows[0].data.sourceRevision};
    });
    const addresses=[...new Set([...draft.values.keys(),...submitted.values.keys()])];
    const partial=draft.cases.length!==draft.total || submitted.cases.length!==submitted.total;
    const vectors=[...draft.cases,...submitted.cases].some(row=>Object.keys(row.changedVectors || {}).length);
    const scoped=this.field?addresses.filter(address=>address===this.field):addresses;
    const detail=scoped.flatMap(address=>{
      const d=draft.values.get(address) || new Map<string,AnalysisKey[]>();
      const s=submitted.values.get(address) || new Map<string,AnalysisKey[]>();
      return [...new Set([...s.keys(),...d.keys()])].filter(value=>!s.has(value) || !d.has(value)).map(value=>[
        `<code>${esc(address)}</code>`,esc(value),esc(s.get(value)?.join(", ") || "—"),esc(d.get(value)?.join(", ") || "—"),
      ]);
    });
    const combinations=[...new Set([...submitted.combinations.keys(),...draft.combinations.keys()])]
      .filter(key=>addresses.length>1 && !this.field && (!submitted.combinations.has(key) || !draft.combinations.has(key)))
      .map(key=>[esc((JSON.parse(key) as [string,AnalysisScalar][]).map(([address,value])=>
        address+" = "+analysisValue(value)).join(" · ")),
        esc(submitted.combinations.get(key)?.join(", ") || "—"),esc(draft.combinations.get(key)?.join(", ") || "—")]);
    return `<section class="panel pad" data-analysis-coverage><h2>${t("情景覆盖差异","Scenario coverage difference")}</h2>
      ${partial?`<p class="warning">${t("两版仅比较已加载情景，未加载范围仍未知。","This comparison covers loaded scenarios. Unloaded coverage is unknown.")}</p>`:""}
      ${vectors?`<p>${t("外部向量只有变更计数，以下比较限于标量输入。","External vectors provide change counts. This comparison covers scalar inputs.")}</p>`:""}
      <p>${t("已提交","Submitted")}${submitted.revision!=null?` · R${esc(String(submitted.revision))}`:""} ·
      ${submitted.cases.length} / ${submitted.total} · ${this.links(submitted.links)}
      <br>${t("草稿","Draft")} · ${draft.cases.length} / ${draft.total} · ${this.links(draft.links)}</p>
      <label>${t("筛选输入","Filter input")} <select data-analysis-field><option value="">${t("全部输入","All inputs")}</option>
      ${addresses.map(address=>`<option value="${esc(address)}"${this.field===address?" selected":""}>${esc(address)}</option>`).join("")}</select></label>
      ${detail.length?analysisTable([t("输入地址","Input address"),t("实际测试值","Tested value"),
        t("已提交情景","Submitted cases"),t("草稿情景","Draft cases")],detail,"scenario-coverage"):
        `<p>${t("已加载范围内未发现测试值差异。","No test-value differences in the loaded scenarios.")}</p>`}
      ${combinations.length?analysisTable([t("输入值组合","Input value combination"),
        t("已提交情景","Submitted cases"),t("草稿情景","Draft cases")],combinations,"scenario-combinations"):""}
    </section>`;
  }

  private component(pages:AnalysisResult[], selected?:{object:AnalysisObject; root:AnalysisObject; workbook?:string}) {
    const first=pages[0], a=first.data;
    const identity=analysisComponentId(first);
    if (first.component==="error" || first.component==="text") return first.text?`<pre>${esc(first.text)}</pre>`:"";
    const raw=()=>`<pre>${esc(JSON.stringify(a,null,2))}</pre>`;
    let body="";
    switch (first.component) {
      case "changes": {
        const comparison=a as unknown as ChangeReply;
        const status=changeStatusMessages(comparison.source), labels=changeComparisonLabels();
        const items=comparison.files ?? [];
        body=`<p>${esc(comparison.project)} · ${comparison.source==="git"?t("Git 文件改动","Git file changes"):
          t("已保存情景差异","Saved scenario differences")}</p>${changeBaseline(comparison)}
          ${status[comparison.status]?`<p>${esc(status[comparison.status])}</p>`:""}`;
        if (comparison.patch) body+=changePatch(comparison);
        else if (items.length) body+=this.range(items.length,comparison.total)+analysisTable(
          [t("文件","File"),t("比较范围","Comparison"),t("状态","Status")],
          items.map(row=>[esc(row.path),esc(labels[row.state]),esc(status[row.reason] ?? row.code)]),identity);
        else if (comparison.values?.length) body+=this.range(comparison.values.length,comparison.total)+changeValues(comparison);
        break;
      }
      case "table": {
        const pagesMade=pages.map(row=>({items:row.data[row.rows] as AnalysisRecord[],offset:row.data.offset ?? 0,
          total:row.data.total ?? (row.data[row.rows] as AnalysisRecord[]).length}));
        const {rows,total}=analysisPages(pagesMade);
        const suggested=this.state?.choices?.find(choice=>pages.some(row=>row.resultId===choice.result))?.key;
        const selectedKey=this.selected.get(identity) ?? (suggested===undefined?undefined:analysisValue(suggested));
        const record=first.key && rows.find(row=>analysisValue(row[first.key])===selectedKey);
        body=this.range(rows.length,a.total===undefined?undefined:total)+analysisTable(first.columns.concat(first.key?[t("记录","Record")]:[]),rows.map(row=>
          first.columns.map(col=>esc(analysisValue(row[col]))).concat(first.key?[
            `<button type="button" data-analysis-result="${esc(identity)}" data-analysis-record="${esc(analysisValue(row[first.key]))}"
              aria-pressed="${row===record}">${esc(analysisValue(row[first.key]))}</button>`]:[])),identity);
        if (record) body+=`<pre data-analysis-record-detail>${esc(JSON.stringify(record,null,2))}</pre>`;
        break;
      }
      case "scenarios": {
        const {rows,total}=analysisPages(pages.map(row=>({items:row.data.cases,offset:row.data.offset,total:row.data.total})));
        const fields=a.inputs.filter(input=>!this.field || this.field===input.address);
        body=`<p>${a.source==="draft"?t("未提交草稿","Unsubmitted draft"):t("已提交情景","Submitted scenarios")}</p>`
          +this.range(rows.length,total)+analysisTable([t("情景","Scenario"),...fields.map(field=>field.address)],
          rows.map(row=>[esc(String(row.id)),...fields.map(field=>esc(analysisValue(
            Object.hasOwn(row.values,field.address)?row.values[field.address]:field.base)))]),identity);
        break;
      }
      case "dependencies": {
        body=`<h3>${esc(a.object.fields?.label || a.object.key)}</h3>
          <p>${t("直接依赖来自公式或本体记录。数值影响仍需实算验证。","Direct dependencies come from formulas or ontology records. Numerical impact requires a verified run.")}</p>`;
        for (const direction of ["upstream","downstream"] as const) {
          const {rows,total}=analysisPages(pages.map(row=>row.data[direction]));
          body+=`<h4>${direction==="upstream"?t("上游输入","Upstream inputs"):t("下游对象","Downstream objects")}</h4>`
            +this.range(rows.length,total)+analysisTable([t("对象","Object"),t("引用地址","Source addresses"),t("行偏移","Row offsets")],
            rows.map(row=>[`<button type="button" data-analysis-trace="${esc(analysisComponentId(first))}" data-analysis-object="${esc(row.key)}"
              aria-pressed="${this.edge?.trace===analysisComponentId(first) && this.edge.key===row.key}">${esc(row.fields?.label || row.key)}</button>`,
            esc(row.sources.join(" · ")),esc(row.offsets.join(" · "))]),identity+"-"+direction);
        }
        break;
      }
      case "cells": {
        const linked=selected?.workbook && selected.workbook===a.workbookSha256;
        const addresses=linked?[...selected.object.sources,...selected.root.sources]:[];
        const cells=linked?a.cells.filter(cell=>addresses.includes(cell.address)):a.cells;
        body=`<p>${esc(a.sheet)} · ${t("保存时的值和封存公式","Saved values and sealed formulas")}</p>`+
          (linked && !cells.length?`<p>${t("此区域没有已选对象的精确地址。","This window has no exact address for the selected object.")}</p>`:"")+
          analysisTable([t("单元格","Cell"),t("公式","Formula"),t("保存值","Saved value")],
          cells.map(cell=>[esc(cell.address),`<code>${esc(cell.formula)}</code>`,esc(cell.value || "—")]),identity);
        break;
      }
      case "report": {
        const {rows,total}=analysisPages(pages.map(row=>({items:Array.from(row.data.text),offset:row.data.offset,total:row.data.total})));
        body=this.range(rows.length,total)+pages.map(row=>
          `<pre data-analysis-scroll="report-${esc(row.resultId)}" data-analysis-offset="${row.data.offset}">${esc(row.data.text)}</pre>`).join("");
        break;
      }
      case "reconciliation": {
        if (a.scope==="case_selection") return `<p>${t("需要选择已有情景。","Select an existing saved case.")} ·
          ${esc(a.caseIds.join(", "))}${a.caseTotal>a.caseIds.length?` · ${a.caseTotal}`:""}</p>`;
        if (a.status==="evidence_missing") {
          const reason=reconciliationMessage(a.evidence_reason || a.reason);
          body=`<p class="warning">${t("此运行缺少可核验的证据。","This run lacks verifiable evidence.")}${a.case_id?` · ${esc(a.case_id)}`:""}
            ${reason?`<br>${esc(reason)}`:""}</p>`;
          break;
        }
        const {rows,total}=analysisPages(pages.map(row=>({items:row.data.rows,offset:row.data.offset,total:row.data.total})));
        if (a.scope==="input_verification") {
          const inputs=!selected?rows:selected.workbook===a.workbookSha256 &&
            selected.root.sources.includes(String(a.targetAddress))?rows.filter(row=>selected.object.sources.includes(String(row.address))):[];
          const status=(row:AnalysisRecord)=>row.valid?(row.changed?t("有变化","Changed"):t("无变化","Unchanged")):
            t("测试无效","Invalid test");
          body=`<p>${t("已保存的 Excel 输入实算","Saved Excel input verification")} · ${esc(String(a.target))} ·
            <code>${esc(String(a.targetAddress))}</code></p>
            <p>${t("基线","Baseline")} ${esc(analysisValue(a.baseline))} ·
              ${t("恢复后","Restored")} ${esc(analysisValue(a.restored))}</p>`+this.range(rows.length,total)+
            (selected && !inputs.length?`<p>${t("已加载回执没有与所选输入和输出匹配的测试。",
              "The loaded receipt has no test matching the selected input and output.")}</p>`:
              analysisTable([t("输入","Input"),t("编号","Case"),t("原值","Base"),t("测试值","Tested value"),
                t("Excel 实算输出","Excel output"),t("结果","Result")],
                inputs.map(row=>[...["address","case"].map(key=>esc(String(row[key]))),
                  ...["base","value","excel"].map(key=>esc(analysisValue(row[key]))),esc(status(row))]),identity));
          break;
        }
        const targetRows=selected?.root.sources.length?rows.filter(row=>
          typeof row.address==="string" && selected.root.sources.includes(row.address)):rows;
        const reads=targetRows.some(row=>a.dependencies[String(row.target)]?.active_reads?.some(read=>
          selected?.object.sources.some(address=>read.addresses.includes(address))));
        body=`<p>${t("已保存的 Excel 实算与模型对账","Saved Excel run and model reconciliation")}${a.case_id?` · ${esc(a.case_id)}`:""}</p>`
          +this.range(rows.length,total)+(selected?`<p>${reads?
            t("此实算记录观察到所选输入被读取。","This run observed a read of the selected input."):
            t("已加载的运行记录未能核实所选输入。","The loaded run records do not verify the selected input.")}</p>`:"")
          +analysisTable([t("输出","Output"),t("来源地址","Source address"),"Excel",t("模型","Model"),t("差异","Difference")],
            targetRows.map(row=>["target","address","excel","python","delta"].map(key=>esc(analysisValue(row[key])))),identity);
        break;
      }
      case "artifact": body=first.links?.length?"":raw(); break;
      default: return raw();
    }
    return body+`<details data-analysis-details="${esc(identity)}"${this.openDetails.has(identity)?" open":""}>
      <summary>${t("原始结果","Original result")}</summary>${pages.map(row=>
        `<pre data-analysis-scroll="raw-${esc(row.resultId)}">${esc(JSON.stringify(row.data,null,2))}</pre>`).join("")}</details>`;
  }

  private draw() {
    const focus=document.activeElement as HTMLElement;
    const control=this.content.contains(focus) && Array.from(focus.attributes).filter(attr=>attr.name.startsWith("data-analysis-"));
    const scrolls=new Map(Array.from(this.content.querySelectorAll<HTMLElement>("[data-analysis-scroll]"),
      node=>[node.dataset.analysisScroll,[node.scrollTop,node.scrollLeft]]));
    const groups=this.groups();
    const choices=this.state?.choices || [];
    if (this.field===undefined) this.field=choices.find(choice=>typeof choice.key==="string" && groups.some(rows=>
      rows[0].component==="scenarios" && rows.some(row=>row.resultId===choice.result) &&
      rows[0].data.inputs.some(input=>input.address===choice.key)))?.key as string | undefined;
    if (!this.edge) for (const choice of choices) {
      const trace=groups.find(rows=>rows[0].component==="dependencies" && rows.some(row=>row.resultId===choice.result) &&
        rows.some(row=>[...row.data.upstream.items,...row.data.downstream.items].some(node=>node.key===choice.key)));
      if (trace && typeof choice.key==="string") {
        this.edge={trace:analysisComponentId(trace[0]),key:choice.key};
        break;
      }
    }
    let selected:{object:AnalysisObject;root:AnalysisObject;workbook?:string};
    const trace=groups.find(rows=>rows[0].component==="dependencies" && analysisComponentId(rows[0])===this.edge?.trace);
    if (trace) {
      const object=trace.flatMap(({data:a})=>[...a.upstream.items,...a.downstream.items]).find(node=>node.key===this.edge.key);
      if (object) selected={object,root:trace[0].data.object,workbook:trace[0].data.workbookSha256};
    }
    const unavailable=this.state?.expired || !$<HTMLInputElement>("chat-mcp").checked;
    this.content.innerHTML=`<header class="bar"><h2>${esc(this.turn.message)}</h2><button type="button" data-analysis-close>
      ${t("返回工作台","Back to workspace")}</button></header>
      <div class="analysis-content pad">
      ${unavailable?`<p class="warning">${t("查询授权或来源版本已变化。重新查询以获取当前证据。","The query grant or source version changed. Query again for current evidence.")}</p>
        <p>${this.links((this.state?.links || this.turn.links).filter(link=>inputEvidenceLink(link.url) ||
          new URL(link.url,location.origin).searchParams.has(this.workbook?"recordRevision":"artifactSha256")))}</p>`:
        `${this.state?.reason?`<p class="warning">${esc(analysisReason(this.state.reason))}</p>`:""}
        ${!groups.length?`<p>${conversationActive(this.turn.status)?t("正在获取工具结果…","Waiting for tool results…"):
          t("没有可读取的原始工具结果。可以在对话中查看答复和可用的来源。","No original tool result is available. The answer and available sources are in the conversation.")}</p>`:""}
        ${this.coverage(groups)}
        ${groups.map(rows=>{
          const first=rows[0], reason=first.reason || choices.find(choice=>choice.result===first.resultId)?.reason;
          return `<section class="panel pad" data-analysis-component="${esc(first.component)}"><h3><code>${esc(first.service)}/${esc(first.tool)}</code></h3>
            <p class="row"><small>${first.version!==null && first.version!==undefined?`${t("来源版本","Source version")} · ${esc(String(first.version))}`:
             t("本次查询范围 · 未提供来源版本","This query only · no source version reported")}</small> ${this.links(first.links)}</p>
            ${reason?`<p class="warning">${esc(analysisReason(reason))}</p>`:""}
            ${this.component(rows,selected)}
            ${!conversationActive(this.turn.status) && analysisMore(rows)
              ?`<button type="button" data-analysis-more="${esc(first.resultId)}">${t("读取下一页","Load next page")}</button>`:""}
            </section>`;
        }).join("")}`}
      </div>`;
    if (control && control.length) {
      const selector=control.map(a=>`[${a.name}="${CSS.escape(a.value)}"]`).join("");
      this.content.querySelector<HTMLElement>(selector)?.focus({preventScroll:true});
    }
    for (const node of this.content.querySelectorAll<HTMLElement>("[data-analysis-scroll]")) {
      const position=scrolls.get(node.dataset.analysisScroll);
      if (position) node.scrollTo(position[1],position[0]);
    }
    if (this.content.scrollTop!==this.scroll) this.content.scrollTop=this.scroll;
  }
}
