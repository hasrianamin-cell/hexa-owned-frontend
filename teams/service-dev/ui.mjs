import {CHECKLIST_IDS,validateChecklist} from "./checklist.mjs";
const pages=["Command Center","Dispatch Board","Fleet 360","Technician Mobile","Analytics"];
const now=()=>new Date().toISOString();
export async function mount(doc,api,actor){
const root=doc.querySelector("#view"),message=doc.querySelector("#message"),refresh=doc.querySelector("#reload");
let db,page=0,selected="",busy=false;
const el=(tag,text="",attrs={})=>{const e=doc.createElement(tag);e.textContent=text;for(const [k,v] of Object.entries(attrs))e.setAttribute(k,v);return e;};
const add=(p,...els)=>{p.append(...els);return p;};
const box=(title)=>add(el("article","",{class:"card panel"}),el("h2",title));
const btn=(label,fn)=>{let e=el("button",label,{class:"btn",type:"button"});e.onclick=fn;return e;};
const change=i=>{page=i;render();};
for(const nav of [doc.querySelector("#nav"),doc.querySelector("#mobileNav")])pages.forEach((p,i)=>nav.append(btn(p,()=>change(i))));
function table(parent,rows,cols,action){let t=el("table","",{class:"table"}),h=el("tr");cols.forEach(c=>h.append(el("th",c)));if(action)h.append(el("th","Action"));t.append(h);for(const r of rows){let tr=el("tr");cols.forEach(c=>tr.append(el("td",String(r[c]??"—"))));if(action)tr.append(add(el("td"),action(r)));t.append(tr);}parent.append(add(el("div","",{class:"tableWrap"}),t));}
function choose(r){selected=r.WorkOrderID;change(3);}
function navigate(r){return btn("Open",()=>choose(r));}
function auditList(parent,id){table(parent,db.Audit.filter(x=>!id||x.WorkOrderID===id),["WorkOrderID","Action","Actor","EventAt"]);}
async function load(){db=await api.reload();render();}
async function run(fn,refreshOnly=false){if(busy)return;busy=true;for(const b of root.querySelectorAll("button,input,select"))b.disabled=true;refresh.disabled=true;message.textContent="Saving and verifying SharePoint…";try{await fn();await load();message.textContent=refreshOnly?"SharePoint data refreshed.":"SharePoint readback and audit verified.";}catch(e){message.textContent="Not verified: "+e.message+"; refresh to inspect existing state before retry.";try{await load();}catch{root.replaceChildren();db=null;}}finally{busy=false;refresh.disabled=false;}}
async function audit(id,action){await api.create("Audit",{Title:"SYN "+action,AuditID:"SYN-AUD-"+crypto.randomUUID(),WorkOrderID:id,Action:action,Actor:actor,EventAt:now(),ReviewEvidence:"SYN-DEV"});}
async function ensurePM(w){const key="SYN-PM-"+w.WorkOrderID;if(!w.PMDate||!Number.isFinite(w.PMMeter)||w.PMMeter<0)throw Error("PM date and meter required");const existing=(await api.list("PMRuns")).find(x=>x.PMKey===key||x.WorkOrderID===w.WorkOrderID);if(existing){if(existing.PMKey!==key||existing.FleetNo!==w.FleetNo||existing.WorkOrderID!==w.WorkOrderID||Date.parse(existing.PMDate)!==Date.parse(w.PMDate)||existing.PMMeter!==w.PMMeter)throw Error("PM conflict; review existing record");return;}await api.create("PMRuns",{Title:key,PMKey:key,FleetNo:w.FleetNo,PMDate:w.PMDate,PMMeter:w.PMMeter,WorkOrderID:w.WorkOrderID,ReviewStatus:"Approved"});}
async function patch(row,changes,action){await api.update("WorkOrders",row,changes);await audit(row.WorkOrderID,action);}
function select(options,initial){let s=el("select","",{class:"field"});for(const o of options){let x=el("option",o,{value:o});s.append(x);}s.value=initial??options[0];return s;}
function field(parent,label,input){return parent.append(add(el("label","",{class:"formField"}),el("span",label),input));}
function dispatch(parent){
const form=box("Create synthetic work order"),grid=el("div","",{class:"formGrid"}),fleet=select(db.Assets.map(x=>x.FleetNo)),type=select(["Preventive","Repair","Breakdown","Inspection"]),priority=select(["Normal","High","Critical"]),due=el("input","",{type:"date",class:"field"}),tech=select(["SYN-TECH-1","SYN-TECH-2","SYN-UNASSIGNED"]);
due.value=now().slice(0,10);field(grid,"Fleet",fleet);field(grid,"Type",type);field(grid,"Priority",priority);field(grid,"Due date",due);field(grid,"Synthetic technician",tech);
let create=btn("Create & dispatch",()=>run(async()=>{if(!fleet.value||!due.value)throw Error("Fleet and due date required");const id="SYN-WO-"+crypto.randomUUID();await api.create("WorkOrders",{Title:id,WorkOrderID:id,FleetNo:fleet.value,Status:"Dispatched",WorkType:type.value,Priority:priority.value,DueDate:due.value+"T00:00:00Z",ReceivedAt:now(),DispatchedAt:now(),Technician:tech.value,SafetyFail:false,ChecklistRevision:"SYN-44"});await audit(id,"Dispatched");selected=id;}));form.append(grid,create);parent.append(form);
const list=box("Work queue");table(list,db.WorkOrders,["WorkOrderID","FleetNo","Status","WorkType","Priority","DueDate","Technician"],navigate);parent.append(list);
}
function tech(parent){
const jobs=db.WorkOrders;if(!jobs.length){parent.append(el("p","No work orders."));return;}
let row=jobs.find(x=>x.WorkOrderID===selected)||jobs[0];selected=row.WorkOrderID;const pick=select(jobs.map(x=>x.WorkOrderID),selected);pick.onchange=()=>{selected=pick.value;render();};parent.append(pick);
const p=box(row.WorkOrderID+" · "+row.Status);p.append(el("p",row.FleetNo+" · "+row.Technician));
if(row.Status==="Dispatched"){p.append(btn("Start / Arrive",()=>run(()=>patch(row,{Status:"In Progress",ArrivedAt:now(),StartedAt:now()},"Started"))));}
let previous=[];try{previous=JSON.parse(row.ChecklistAnswersJson||"[]");}catch{}
const inputs=CHECKLIST_IDS.map(id=>{const s=select(["","Pass","Fail","NA"],previous.find(x=>x.itemID===id)?.answer||"");s.disabled=row.Status!=="In Progress";field(p,id+" (synthetic label)",s);return s;});
function answers(){return CHECKLIST_IDS.map((itemID,i)=>({itemID,answer:inputs[i].value}));}
const meter=el("input","",{type:"number",min:"0",class:"field"}),pmDate=el("input","",{type:"date",class:"field"});meter.value=row.PMMeter??"";pmDate.value=row.PMDate?.slice(0,10)||now().slice(0,10);if(row.WorkType==="Preventive"){meter.disabled=pmDate.disabled=row.Status!=="In Progress";field(p,"PM meter",meter);field(p,"PM completion date",pmDate);}
if(row.Status==="In Progress")p.append(btn("Submit 44-item checklist for review",()=>run(async()=>{const a=answers(),v=validateChecklist(a);if(!v.ok)throw Error(v.reason);const changes={Status:"Review",ChecklistAnswersJson:JSON.stringify(a),ChecklistRevision:"SYN-44",SafetyFail:v.safetyFail,FixedAt:now(),ReviewStatus:"Pending"};if(row.WorkType==="Preventive"){if(meter.value===""||!Number.isFinite(Number(meter.value))||Number(meter.value)<0||!pmDate.value)throw Error("PM date and meter required");Object.assign(changes,{PMMeter:Number(meter.value),PMDate:pmDate.value+"T00:00:00Z"});}await patch(row,changes,"Submitted review");})));
if(row.Status==="Review"){p.append(el("p","DEV only: signed-in reviewer approval is recorded. Production reviewer role enforcement remains required."));const evidence=el("input","",{class:"field",placeholder:"SYN-REVIEW reference"}),correction=el("input","",{class:"field",placeholder:"SYN-CORRECTION reference"});field(p,"Synthetic review evidence (SYN-...)",evidence);if(row.SafetyFail)field(p,"Synthetic corrective evidence (SYN-...)",correction);p.append(btn(row.SafetyFail?"Record synthetic corrective approval & review":"Approve synthetic review",()=>run(async()=>{const v=validateChecklist(previous);if(!v.ok)throw Error(v.reason);if(!/^SYN-[A-Za-z0-9-]+$/.test(evidence.value)||v.safetyFail&&!/^SYN-[A-Za-z0-9-]+$/.test(correction.value))throw Error("Explicit synthetic evidence required");const changes={Status:"Approved",Reviewer:actor,ReviewEvidence:evidence.value,ReviewStatus:"Approved"};if(v.safetyFail)Object.assign(changes,{CorrectiveApprovalBy:actor,CorrectiveApprovalAt:now(),CorrectiveApprovalEvidence:correction.value});await patch(row,changes,"Reviewed");})));}
if(row.Status==="Approved"){p.append(btn("Close work order",()=>run(async()=>{const v=validateChecklist(previous);if(!v.ok||!row.ReviewEvidence||!row.Reviewer||row.ReviewStatus!=="Approved"||(v.safetyFail&&(!row.CorrectiveApprovalBy||!row.CorrectiveApprovalAt||!row.CorrectiveApprovalEvidence)))throw Error("Checklist/review/corrective gate blocked");if(row.WorkType==="Preventive")await ensurePM(row);await patch(row,{Status:"Closed",ClosedAt:now()},"Closed");})));}
parent.append(p);let a=box("Audit trail");auditList(a,row.WorkOrderID);parent.append(a);
}
function render(){root.replaceChildren();if(!db)return;root.append(el("h1",pages[page]));if(page===0){let k=el("div","",{class:"grid kpis"});for(const [n,v] of [["Assets",db.Assets.length],["Work orders",db.WorkOrders.length],["Open",db.WorkOrders.filter(x=>x.Status!=="Closed").length],["Closed",db.WorkOrders.filter(x=>x.Status==="Closed").length],["PM runs",db.PMRuns.length]])k.append(add(el("article","",{class:"card kpi"}),el("label",n),el("strong",String(v))));root.append(k);let p=box("Current queue");table(p,db.WorkOrders,["WorkOrderID","FleetNo","Status"],navigate);root.append(p);}
if(page===1)dispatch(root);
if(page===2){let p=box("Fleet assets");table(p,db.Assets,["FleetNo","Serial","ServiceAsset","Site","Contract","MeterReading"]);root.append(p);let q=box("Recorded PM runs");table(q,db.PMRuns,["PMKey","FleetNo","PMDate","PMMeter","WorkOrderID"]);root.append(q);}
if(page===3)tech(root);
if(page===4){let p=box("Service results");p.append(el("p","Synthetic records only. SLA, PM compliance and MTTR are not calculated without verified baselines."));table(p,db.WorkOrders,["WorkOrderID","Status","ReceivedAt","StartedAt","FixedAt","ClosedAt"]);root.append(p);let a=box("Audit");auditList(a);root.append(a);}
}
refresh.onclick=()=>run(async()=>{},true);await load();refresh.disabled=false;message.textContent="Connected to SharePoint DEV · synthetic records only.";
}


