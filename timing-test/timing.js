"use strict";
(() => {
const $=id=>document.getElementById(id), HEAD=["Session ID","Employee","Activity","Work Date (IST)","Start (IST)","End (IST)","Hours","Status","Start UTC","End UTC"], SHEET="Timing Test Log";
let active=null,busy=false,ready=false;
const msg=s=>$("result").textContent=s;
const serial=t=>25569+(t+19800000)/86400000;
const safe=s=>/^[=+@\-]/.test(s)?"'"+s:s;
function render(){ $("start").disabled=!ready||busy||!!active;$("stop").disabled=!ready||busy||!active;$("activity").disabled=!!active||busy;let n=active?Math.floor(Math.max(0,(active.end||Date.now())-active.start)/1000):0;$("clock").textContent=[Math.floor(n/3600),Math.floor(n/60)%60,n%60].map(x=>String(x).padStart(2,"0")).join(":");}
async function identity(){return Excel.run(async c=>{
const sheet=c.workbook.worksheets.getActiveWorksheet(),cell=c.workbook.getSelectedRange();sheet.load("name");cell.load(["rowCount","columnCount","values","formulas"]);await c.sync();
if(sheet.name!=="Identity Test"||cell.rowCount!==1||cell.columnCount!==1||cell.values[0][0]!==""||cell.formulas[0][0]!=="")throw Error("Select a blank cell on Identity Test.");
const marker="Bee Team timing test "+crypto.randomUUID(),comment=c.workbook.comments.add(cell,marker);
await c.sync();let name,time;
try{comment.load(["authorName","creationDate","content"]);await c.sync();name=String(comment.authorName||"").trim();time=new Date(comment.creationDate).getTime();}
finally{comment.load("content");await c.sync();const count=comment.replies.getCount();await c.sync();if(comment.content!==marker||count.value!==0)throw Error("Test comment changed; review manually.");comment.delete();await c.sync();}
if(!name||!Number.isFinite(time))throw Error("Excel identity unavailable.");return {name,time};
});}
async function save(s){return Excel.run(async c=>{
const guard=c.workbook.worksheets.getItemOrNullObject("Identity Test");await c.sync();if(guard.isNullObject)throw Error("Not a disposable test workbook.");
let sheet=c.workbook.worksheets.getItemOrNullObject(SHEET);await c.sync();
if(sheet.isNullObject){sheet=c.workbook.worksheets.add(SHEET);const t=sheet.tables.add("A1:J1",true);t.name="TimingTestSessions";t.getHeaderRowRange().values=[HEAD];t.style="TableStyleLight9";const h=t.getHeaderRowRange();h.format.fill.color="#34483E";h.format.font.color="#FFFFFF";h.format.font.bold=true;sheet.getRange("A:J").format.font.name="Aptos";sheet.getRange("A:J").format.font.size=11;sheet.getRange("A:J").format.rowHeight=22;sheet.getRange("A:J").format.columnWidth=135;sheet.getRange("C:C").format.columnWidth=220;await c.sync();}
const table=sheet.tables.getItem("TimingTestSessions");const header=table.getHeaderRowRange();header.load("values");const count=table.rows.getCount();await c.sync();if(header.values[0].join("|")!==HEAD.join("|"))throw Error("Unexpected log headings.");
if(count.value){const ids=table.columns.getItem("Session ID").getDataBodyRange();ids.load("values");await c.sync();if(ids.values.some(r=>r[0]===s.id))return;}
const row=table.rows.add(null,[[s.id,safe(s.name),s.activity,Math.floor(serial(s.start)),serial(s.start),serial(s.end),(s.end-s.start)/3600000,s.status,new Date(s.start).toISOString(),new Date(s.end).toISOString()]]);
const r=row.getRange();r.getCell(0,3).numberFormat=[["dd-mmm-yyyy"]];r.getCell(0,4).numberFormat=[["dd-mmm-yyyy hh:mm:ss AM/PM"]];r.getCell(0,5).numberFormat=[["dd-mmm-yyyy hh:mm:ss AM/PM"]];r.getCell(0,6).numberFormat=[["0.00"]];await c.sync();
});}
$("start").onclick=async()=>{if(busy||active)return;busy=true;render();try{const i=await identity();active={id:crypto.randomUUID(),name:i.name,start:i.time,activity:$("activity").value};$("employee").textContent="Employee: "+i.name;msg("Started. Keep this pane open.");}catch(e){msg("Start failed: "+e.message);}finally{busy=false;render();}};
$("stop").onclick=async()=>{if(busy||!active)return;busy=true;render();try{if(!active.end){const i=await identity();if(i.name!==active.name)throw Error("Employee name differs from Start.");if(i.time<active.start)throw Error("End precedes Start.");active.end=i.time;active.status=$("status").value;}await save(active);msg("Saved to Timing Test Log: "+active.name+" | "+((active.end-active.start)/3600000).toFixed(2)+" hours");active=null;}catch(e){msg("Stop/save failed: "+e.message+". Retry Stop without closing the pane.");}finally{busy=false;render();}};
Office.onReady(info=>{ready=info.host===Office.HostType.Excel&&Office.context.requirements.isSetSupported("ExcelApi","1.10");msg(ready?"Ready. Select a blank Identity Test cell.":"ExcelApi 1.10 required.");render();});setInterval(render,1000);
})();