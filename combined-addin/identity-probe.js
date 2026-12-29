"use strict";
(() => {
 const button=document.getElementById("identity-test"), output=document.getElementById("identity-result");
 button.onclick=async()=>{
  button.disabled=true;
  output.textContent="Testing Excel identity...";
  let result, created=false, cleaned=false;
  try {
   if(!Office.context.requirements.isSetSupported("ExcelApi","1.10")) throw Error("ExcelApi 1.10 is required.");
   await Excel.run(async c=>{
    const cell=c.workbook.getSelectedRange();
    cell.load(["address","rowCount","columnCount","values","formulas"]); const sheet=c.workbook.worksheets.getActiveWorksheet();sheet.load("name");await c.sync();
    if(sheet.name!=="Identity Test")throw Error("Open the disposable Identity Test worksheet.");
    if(cell.rowCount!==1||cell.columnCount!==1||cell.values[0][0]!==""||cell.formulas[0][0]!=="")throw Error("Select one blank test cell.");
    const marker="Bee Team identity test "+Date.now()+"-"+Math.random().toString(36).slice(2);
    const comment=c.workbook.comments.add(cell,marker);
    await c.sync();created=true;
    try{
     comment.load(["authorName","creationDate","content"]);await c.sync();
     if(comment.content!==marker)throw Error("Unexpected comment content.");
     result={name:String(comment.authorName||"").trim(),time:comment.creationDate};
    }finally{
     comment.load("content");await c.sync();
     if(comment.content!==marker)throw Error("Comment changed; left in place for manual review.");
     const count=comment.replies.getCount();await c.sync();
     if(count.value!==0)throw Error("Comment received replies; left in place for manual review.");
     comment.delete();await c.sync();cleaned=true;
    }
   });
   if(!result.name)throw Error("Excel returned no author name.");
   if(!result.time||!Number.isFinite(new Date(result.time).getTime()))throw Error("Excel returned no valid comment creation date.");
   output.textContent="Name: "+result.name+"\nExcel comment time: "+new Date(result.time).toISOString()+"\nTemporary comment removed. Compare the name with your signed-in account.";
  }catch(e){output.textContent="Test not confirmed: "+(e.message||String(e))+(created&&!cleaned?"\nCheck the selected cell for a remaining test comment.":"");}
  finally{button.disabled=false;}
 };
})();