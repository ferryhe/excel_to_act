// Run in the private working directory prepared by prepare.py.
import fs from "node:fs/promises";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const data = JSON.parse(await fs.readFile("inputs.json", "utf8"));
if (data.points.length !== 10000) throw Error("Expected 10000 model points");
const wb = Workbook.create();
const font = {name:"Helvetica Neue", size:10, color:"#132f36"};
const amount = '#,##0.00;(#,##0.00);"-"';
const input = {font:{...font,color:"#144fb2"},fill:"#fff4ce"};
function sheet(name, title, end, width=16) {
  const s=wb.worksheets.add(name);
  s.showGridLines=false;
  s.getRange("A1").format.columnWidth=2;
  const r=s.getRange("B2:"+end+"2");
  r.format.columnWidth=width;
  r.format.rowHeight=25;
  r.format.borders={bottom:{style:"thin",color:"#a3c9c6"}};
  s.getRange("B2").values=[[title]];
  s.getRange("B2").format.font={...font,bold:true,size:14,color:"#075348"};
  s.getRange("B3").values=[[name]];
  s.getRange("B3").format.font={...font,color:"#54737a"};
  return s;
}
function header(s,address,labels) {
  const r=s.getRange(address);
  r.values=[labels];
  r.format={fill:"#145452",font:{...font,bold:true,color:"#ffffff"},horizontalAlignment:"center",verticalAlignment:"center",rowHeight:23};
}
function values(s,address,rows,style={font}) {
  const r=s.getRange(address);
  r.values=rows;
  r.format=style;
}
function formulas(s,address,rows,fmt) {
  const r=s.getRange(address);
  r.formulas=rows;
  r.format.font={...font,color:"#000000"};
  if(fmt) r.setNumberFormat(fmt);
}
const summary=sheet("Results","定期寿险现金流与现值","AC",16);
const a=sheet("Assumptions","投影假设与情景倍数","H",20);
const m=sheet("Monthly","月初存续、减员与净现金流","Q",15);
const p=sheet("Policies","保单明细","H",17);
const rates=sheet("Rates","年死亡率与月保费率","M",16);
summary.tabColor="#145452";
a.tabColor="#d0ab53";
header(p,"B5:H5",["保单编号","投保年龄","性别","期间（年）","件数","保额","已有月龄"]);
values(p,"B6:H10005",data.points);
p.getRange("G6:G10005").setNumberFormat("#,##0");
p.freezePanes.freezeRows(5);
header(rates,"B5:H5",["到达年龄","第 1 年","第 2 年","第 3 年","第 4 年","第 5 年","第 6 年起"]);
values(rates,"B6:H108",data.mortality.map((r,i)=>[18+i,...r]));
rates.getRange("C6:H108").setNumberFormat("0.000000%");
header(rates,"J5:M5",["投保年龄","10 年","15 年","20 年"]);
values(rates,"J6:M45",data.rates.map((r,i)=>[20+i,...r]));
rates.getRange("K6:M45").setNumberFormat("0.000000%");
rates.freezePanes.freezeRows(5);
header(a,"B5:D5",["情景","退保倍数","死亡倍数"]);
values(a,"B6:B8",[["基准"],["退保增加 50%"],["死亡增加 15%"]]);
values(a,"C6:D8",data.cases.map(r=>r.slice(1)),input);
a.getRange("C6:D8").setNumberFormat("0.0%");
header(a,"B10:C10",["年度假设","取值"]);
values(a,"B11:B17",[["年折现率"],["年通胀率"],["每件月维持费"],["每件取得费"],["首年退保率"],["每年降幅"],["最低退保率"]]);
values(a,"C11:C17",[[.03],[.01],[5],[300],[.2],[.02],[.02]],input);
for(const addr of ["C11:C12","C15:C17"]) a.getRange(addr).setNumberFormat("0.0%");
values(a,"B19:B21",[["数据来源为 lifelib 的 BasicTerm_ME_for_Cluster 模型，使用原始保单、死亡率和保费率。"],["死亡先于退保，保费和费用按月初存续计。首年佣金等于当期保费。"],["年死亡率按到达年龄及保单年度匹配。年退保率先取下限，再乘情景倍数。"]]);
header(summary,"B7:K7",["保单编号","情景序号","投保年龄","期间（年）","件数","保额","已有月龄","月保费","退保倍数","死亡倍数"]);
values(summary,"B5",[[1]],input);
summary.getRange("B5").dataValidation={rule:{type:"whole",operator:"between",formula1:1,formula2:30000}};
values(summary,"C5",[["输入序号。1 至 10000 为基准，10001 至 20000 为退保情景，20001 至 30000 为死亡情景。"]]);
values(summary,"C6",[["在 B5 切换保单与情景。第 12 行显示当前结果。批量版如需更新全部明细，请按 F9。"]]);
formulas(summary,"B8:K8",[["=MOD(B5-1,10000)+1","=(B5-B8)/10000+1",
  ...["C","E","F","G","H"].map(c=>"=INDEX(Policies!$"+c+"$6:$"+c+"$10005,B8)"),
  "=ROUND(G8*INDEX(Rates!$K$6:$M$45,D8-19,(E8-10)/5+1),2)",
  "=INDEX(Assumptions!$C$6:$C$8,C8)","=INDEX(Assumptions!$D$6:$D$8,C8)"]]);
summary.getRange("G8").setNumberFormat("#,##0");
summary.getRange("I8").setNumberFormat(amount);
summary.getRange("J8:K8").setNumberFormat("0.0%");
header(m,"B5:Q5",["预测月","保单月龄","已满年数","月死亡率","月退保率","月初件数","死亡件数","退保件数","保费","赔款","费用","佣金","净现金流","折现因子","月末件数","新单件数"]);
const n=240;
values(m,"B6:B245",Array.from({length:n},(_,i)=>[i]));
const rows=[];
for(let i=6;i<=245;i++) {
  const start=i===6?"IF(Results!$H$8>0,Results!$F$8,0)":"P"+(i-1);
  rows.push([
    "=Results!$H$8+B@","=(C@-MOD(C@,12))/12",
    "=1-(1-INDEX(Rates!$C$6:$H$108,MIN(Results!$D$8+D@,79)-17,MIN(D@,5)+1)*Results!$K$8)^(1/12)",
    "=1-(1-MAX(Assumptions!$C$15-Assumptions!$C$16*D@,Assumptions!$C$17)*Results!$J$8)^(1/12)",
    "=IF(C@<Results!$E$8*12,"+start+"+Q@,0)","=G@*E@","=(G@-H@)*F@","=G@*Results!$I$8",
    "=H@*Results!$G$8","=Q@*Assumptions!$C$14+G@*Assumptions!$C$13*(1+Assumptions!$C$12)^(B@/12)",
    "=IF(D@=0,J@,0)","=J@-K@-L@-M@","=(1+Assumptions!$C$11)^(-B@/12)","=G@-I@-H@",
    "=IF(C@=0,Results!$F$8,0)"
  ].map(v=>v.replaceAll("@",String(i))));
}
formulas(m,"C6:Q245",rows);
m.getRange("E6:F245").setNumberFormat("0.00000%");
m.getRange("G6:I245").setNumberFormat("0.000000");
m.getRange("J6:N245").setNumberFormat(amount);
m.getRange("O6:Q245").setNumberFormat("0.000000");
m.freezePanes.freezeRows(5);
const years=Array.from({length:20},(_,i)=>i);
header(summary,"B11:AC11",["运行序号","保单编号","情景序号",...years.map(i=>"第 "+(i+1)+" 年净额"),"保费现值","赔款现值","费用现值","佣金现值","净现值"]);
formulas(summary,"C12:AC12",[["=INDEX(Policies!$B$6:$B$10005,B8)","=C8",
  ...years.map(i=>"=SUM(Monthly!N"+(6+12*i)+":N"+(17+12*i)+")"),
  ...["J","K","L","M"].map(c=>"=SUMPRODUCT(Monthly!"+c+"6:"+c+"245,Monthly!O6:O245)"),
  "=Y12-Z12-AA12-AB12"]]);
summary.getRange("E12:AC12").setNumberFormat(amount);
header(summary,"B9:G9",["现值汇总","保费","赔款","费用","佣金","净现金流"]);
values(summary,"B10",[["本次投影"]]);
formulas(summary,"C10:G10",[["=Y12","=Z12","=AA12","=AB12","=AC12"]],amount);
summary.freezePanes.freezeRows(11);
wb.recalculate();
console.log((await wb.inspect({kind:"table",range:"Results!B7:K10",include:"values,formulas",tableMaxRows:4,tableMaxCols:10,maxChars:850})).ndjson);
console.log((await wb.inspect({kind:"match",searchTerm:"#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!",options:{useRegex:true,maxResults:3},maxChars:400})).ndjson);
await (await SpreadsheetFile.exportXlsx(wb)).save("model.xlsx");
for (const [s,end] of [[summary,"K12"],[a,"H21"],[m,"Q10"],[p,"H10"],[rates,"M10"]]) {
  const render=await wb.render({sheetName:s.name,range:"A1:"+end,scale:.8,format:"png"});
  await fs.writeFile(s.name+".png",new Uint8Array(await render.arrayBuffer()));
}
