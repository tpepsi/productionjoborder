import {transaction, liveOutputs, watchProduction} from "./database.js";
import {reviewAllocationChange} from "./fifo-engine.js";
import {readWorkbook, extractWorkbook, workbookMappings, reusableMapping, contentFingerprint, summaries, filterOutputs, sortOutputs, columnFields} from "./excel-import.js";
import {readImportState, mappingSettingsId, inspectImport, commitImport, correctable, resolveImportException} from "./welding-import.js";
import {esc, num, sum, str, fmtDate, field, datalist, selectField, idOptions, formData, table, card, badge, button, options, actionId, guarded, busy, errorIf, notify, exportTables} from "./utils.js";

const outputHeaders=["No.","Date","Product Code","Operator","Qty","Remarks"];
const outputRows=(rows,offset=0)=>rows.map((row,i)=>[offset+i+1,fmtDate(row.date),row.productCode,row.operator,row.qty,row.remarks]);
const dailyHeaders=["Date","Product Code","Operator Breakdown","Total Qty"];
const operatorHeaders=["Operator","Product Code","Total Qty"];
const exceptionHeaders=["File","Sheet","Row","Production Date","Operator","Product Code","Qty","Remarks","Issue","Status","Original Source Values"];
const exceptionRows=rows=>rows.map(row=>[row.workbookName,row.sheetName,row.rowNumber,fmtDate(row.date),row.operator,row.productCode,
  row.qty,row.remarks,row.reason,row.resolvedAt?"Resolved":"Open",JSON.stringify(row.original)]);
const asHtml=rows=>rows.map(row=>row.map(esc));
const pageSize=50;
const qtyBadge=(label,value)=>badge(label+" "+num(value));
function pager(count,page,section){
  const pages=Math.max(1,Math.ceil(count/pageSize));
  if(pages===1) return "";
  return '<div class="actions">'+button("Previous",section+"-prev","bare",page===0?"disabled":"")+
    '<span>Page '+(page+1)+' of '+pages+'</span>'+button("Next",section+"-next","bare",page+1>=pages?"disabled":"")+'</div>';
}
const columnLabels={operator:"Operator Column",product:"Product Code Column",qty:"Quantity Column",type:"Type Column",remarks:"Remarks Column"};
const sortFields={Date:"date","Product Code":"productCode",Operator:"operator",Qty:"qty"};
const uploadHelp="A recognized workbook is saved automatically and updates FIFO.";
const readOutput=()=>transaction(["productionOutputs","productionImports","importExceptions"],"readonly",async tx=>{
  const [productionImports,exceptions]=await Promise.all([tx.all("productionImports"),tx.all("importExceptions")]);
  const active=productionImports.filter(row=>row.status==="Imported");
  const productionOutputs=(await Promise.all(active.map(row=>tx.by("productionOutputs","batchId",row.id)))).flat();
  return {productionImports,productionOutputs,exceptions};
});

function recordDetails(row,index){
  return '<details><summary aria-label="Record Details for row '+index+'">'+index+' <small>Details</small></summary><dl class="record-details">'+
    [["Source File",row.workbookName],["Worksheet",row.sheetName],["Source Row",row.rowNumber],["Type",row.sourceType],
      ...(row.review?.reference?[["Verification Reference",row.review.reference]]:[])].map(([label,value])=>'<dt>'+label+'</dt><dd>'+esc(value??"")+'</dd>').join("")+
    '</dl></details>';
}

export async function mount(root){
  let data=await readOutput(),message=null,pending=null,advanced=false,reviewNext=false;
  let filters={},sort="date",direction="asc",tab="records",page=0,exceptionPage=0,exceptionId="";
  let filtered=[],dailyRows=[],operatorRows=[];
  root.innerHTML='<div id="upload-area"></div><div id="summary-area"></div><div id="filter-area"></div><div id="output-area"></div>';
  const uploadArea=root.querySelector("#upload-area"),summaryArea=root.querySelector("#summary-area");
  const filterArea=root.querySelector("#filter-area"),outputArea=root.querySelector("#output-area");

  function renderUpload(){
    const map=pending?.source.mappings[pending.sheet];
    const manual=map?table(["Worksheet","Detected Layout","Production Date","Valid Rows","Exceptions"],asHtml(pending.preview.sheets.map(row=>[
      row.sheetName,pending.source.mappings[row.sheetName].source,fmtDate(row.date),row.valid,row.invalid
    ])),"No worksheets.","table-scroll")+'<form id="mapping" class="actions"><div class="grid">'+
      selectField("Worksheet","sheet",options(pending.source.book.SheetNames,pending.sheet))+
      field("Header Row","header",map.header??"","number","min=1 step=1")+
      field("Production Date Cell","dateCell",map.dateCell??"","text",'placeholder="K9" pattern="[A-Za-z]{1,3}[1-9][0-9]*"')+
      field("Verified Date Override","dateOverride",map.dateOverride??"","date")+
      columnFields.map(name=>field(columnLabels[name],name,map[name]??"","text",'maxlength="3" pattern="[A-Za-z]{1,3}"')).join("")+
      '</div><label class="checkbox"><input type="checkbox" name="skip" '+(map.skip?"checked":"")+'>Exclude Worksheet</label>'+
      '<button class="secondary">Apply Worksheet Mapping</button></form>':
      '<label class="checkbox"><input type="checkbox" id="review-next" '+(reviewNext?"checked":"")+'>Review the next upload before saving</label>';
    uploadArea.innerHTML=card("Upload Excel",
      '<label class="field">Welding Production Output workbook<input type="file" id="workbook" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></label>'+
      '<p class="muted">'+uploadHelp+'</p><details id="advanced-import" '+(advanced?"open":"")+'><summary>Advanced Import Settings</summary>'+manual+'</details>');
    uploadArea.querySelector("#advanced-import").ontoggle=event=>{
      if(event.currentTarget.isConnected) advanced=event.currentTarget.open;
    };
    const form=uploadArea.querySelector("#mapping");
    if(!form){
      uploadArea.querySelector("#review-next").onchange=event=>{reviewNext=event.target.checked;};
      return;
    }
    form.elements.sheet.onchange=event=>{pending.sheet=event.target.value;renderUpload();};
    form.onsubmit=guarded(async event=>{
      event.preventDefault();
      const values=formData(event.currentTarget),next={source:"Reviewed mapping",header:Number(values.header)||undefined,skip:values.skip==="on",dateOverride:values.dateOverride};
      for(const name of ["dateCell",...columnFields]) next[name]=str(values[name]).toUpperCase();
      const {source,sheet}=pending;
      source.mappings[sheet]=next;
      pending.editedSheets.add(sheet);
      const profile=reusableMapping(source.XLSX,source.book.Sheets[sheet],next);
      if(profile){
        source.profiles=[...(source.profiles??[]).filter(row=>row.signature!==profile.signature),profile];
        const reused=workbookMappings(source.XLSX,source.book,[profile]);
        for(const [name,mapping] of Object.entries(reused)){
          if(mapping.signature&&!pending.editedSheets.has(name)&&!source.mappings[name].skip) source.mappings[name]=mapping;
        }
      }
      await analyzePending();
      renderUpload();renderSummary();
    });
  }
  async function analyzePending(){
    const {source}=pending;
    pending.preview=extractWorkbook(source.XLSX,source.book,source.mappings);
    pending.hash=await contentFingerprint(pending.preview);
    const state=await readImportState();
    pending.decision=inspectImport(state.productionImports,source,pending.preview,pending.hash);
    if(!pending.decision.conflicts.some(batch=>batch.id===pending.choice)) pending.choice="";
  }
  function currentSummary(){
    if(message) return message;
    const batch=[...data.productionImports].sort((a,b)=>b.createdAt.localeCompare(a.createdAt)||b.sequence-a.sequence)[0];
    return batch&&{name:batch.name,status:batch.status,processed:batch.processedSheets??batch.sheets?.filter(row=>row.valid>0||row.invalid>0).length,
      records:batch.validCount,qty:batch.qty,duplicates:0,exceptions:batch.invalidCount};
  }
  function summaryNumbers(result){
    return result?'<p><strong>'+esc(result.name)+'</strong> '+badge(result.status,result.status==="Imported"||result.status==="Replaced workbook imported"?"good":"warn")+'</p>'+
      '<div class="actions">'+[["Worksheets processed",result.processed],["Imported records",result.records],["Imported qty",result.qty],
        ["Duplicate records",result.duplicates],["Exceptions",result.exceptions]].map(([label,value])=>qtyBadge(label,value??0)).join("")+'</div>':
      '<p class="empty">Upload a workbook to see its import summary.</p>';
  }
  function reviewPanel(){
    if(!pending) return "";
    const {source,preview,decision,choice}=pending;
    const selected=decision.conflicts.find(row=>row.id===choice);
    const comparison=selected?'<p>Replace <strong>'+esc(selected.name)+'</strong> ('+num(selected.validCount)+' records, '+num(selected.qty)+' units) with '+num(preview.valid.length)+' records and '+num(preview.validQty)+' units. Saving recalculates current FIFO and may move quantities between Job Orders. Earlier source records, allocations and generated forms are retained.</p>':"";
    const conflict=decision.conflicts.length?'<p>Active imports already cover '+esc(decision.periods.join(", "))+'. Choose the source to replace, or confirm these are separate production records.</p>'+
      selectField("Import action","import-choice",idOptions(decision.conflicts,row=>"Replace "+row.name+" · "+num(row.qty)+" units",choice,"Choose how to proceed")+
        '<option value="separate" '+(choice==="separate"?"selected":"")+'>Keep existing imports and add separate production</option>')+comparison:"";
    return '<div class="notice warn"><h3>Review workbook</h3><p><strong>'+esc(source.name)+'</strong> · '+num(preview.valid.length)+' valid records · '+num(preview.validQty)+' units · '+num(preview.invalid.length)+' exceptions</p>'+
      (preview.unrecognized.length?'<p>Check Advanced Import Settings for '+esc(preview.unrecognized.map(row=>row.sheetName).join(", "))+'. Unmapped rows will be kept as exceptions if you save now.</p>':"")+
      conflict+'<div class="actions">'+button(selected?"Replace Selected Workbook":"Save Reviewed Workbook","save-reviewed","primary",
        (!preview.rows.length||(decision.conflicts.length&&!choice)||decision.duplicate)?"disabled":"")+button("Close Review","close-import","bare")+'</div></div>';
  }
  function exceptionPanel(){
    const rows=[...data.exceptions].sort((a,b)=>b.importedAt.localeCompare(a.importedAt)||a.sheetIndex-b.sheetIndex||a.rowNumber-b.rowNumber);
    if(!rows.length) return "";
    const selected=rows.find(row=>row.id===exceptionId);
    const visible=rows.slice(exceptionPage*pageSize,(exceptionPage+1)*pageSize);
    const list=table([...exceptionHeaders.slice(0,10),"Review"],asHtml(exceptionRows(visible).map(row=>row.slice(0,10))).map((row,i)=>[
      ...row,correctable(visible[i])&&data.productionImports.find(batch=>batch.id===visible[i].batchId)?.status!=="Replaced"?
        button("Review Record","review-exception","mini secondary",actionId(visible[i].id)):""
    ]),"No exceptions.","table-scroll");
    const form=selected?'<form id="exception-form" class="notice"><h3>Verify source row '+esc(selected.rowNumber)+'</h3>'+
      '<p>'+esc(selected.workbookName)+' · '+esc(selected.sheetName)+' · '+esc(selected.reason)+'</p><div class="grid">'+
      field("Verified Production Date","date",selected.date??"","date","required")+
      field("Verified Operator","operator",selected.operator??"","text","required")+
      field("Verified Product Code","productCode",selected.productCode??"","text","required")+
      field("Verified Quantity","qty",selected.qty??"","number","required min=1 step=1")+
      field("Verification Reference","reference","","text","required")+
      '</div><div class="actions"><button class="primary">Save Verified Record</button>'+button("Close Review","close-exception","bare")+'</div></form>':"";
    const open=!!selected||summaryArea.querySelector("#exceptions")?.open;
    return '<details id="exceptions" '+(open?"open":"")+'><summary>Import Exceptions · '+num(rows.filter(row=>!row.resolvedAt).length)+' open</summary>'+
      form+list+pager(rows.length,exceptionPage,"exceptions")+'<div class="actions">'+button("Export Import Exceptions","export-exceptions")+'</div></details>';
  }
  function renderSummary(){
    const imports=[...data.productionImports].sort((a,b)=>b.createdAt.localeCompare(a.createdAt)||b.sequence-a.sequence);
    const historyOpen=summaryArea.querySelector("#import-history")?.open;
    const history=imports.length?'<details id="import-history" '+(historyOpen?"open":"")+'><summary>Import History</summary>'+
      table(["Imported","Workbook","Status","Records","Qty"],imports.map(row=>[
        esc(fmtDate(row.createdAt)),esc(row.name),esc(row.status),num(row.validCount),num(row.qty)
      ]),"","table-scroll")+'</details>':"";
    summaryArea.innerHTML=card("Import Summary",summaryNumbers(currentSummary())+reviewPanel()+exceptionPanel()+history);
    const choice=summaryArea.querySelector('[name="import-choice"]');
    if(choice) choice.onchange=event=>{pending.choice=event.target.value;renderSummary();};
    const form=summaryArea.querySelector("#exception-form");
    if(form) form.onsubmit=guarded(async event=>{
      event.preventDefault();
      const values=formData(event.currentTarget);
      const output=await busy("Saving verified welding output…",()=>reviewAllocationChange(approval=>resolveImportException(exceptionId,values,approval)));
      if(!output) return;
      exceptionId="";message=null;
      await refreshOutput();notify("Verified record saved. FIFO updated.");
    });
  }
  function renderFilters(){
    const all=liveOutputs(data);
    filterArea.innerHTML=card("Filters",'<form id="welding-filters"><div class="grid">'+
      field("Start Date","start",filters.start,"date")+field("End Date","end",filters.end,"date")+
      field("Product Code","product",filters.product,"search",'list="output-products"')+
      field("Operator","operator",filters.operator,"search",'list="output-operators"')+'</div>'+
      datalist("output-products",all.map(row=>row.productCode))+datalist("output-operators",all.map(row=>row.operator))+
      '<div class="actions">'+button("Clear Filters","clear-filters","bare")+'<span id="filter-error" role="status" class="muted"></span></div></form>');
    const form=filterArea.querySelector("form");
    function apply(){
      const next=formData(form);
      const invalid=next.start&&next.end&&next.start>next.end;
      filterArea.querySelector("#filter-error").textContent=invalid?"Start Date must precede End Date.":"";
      if(!invalid){filters=next;page=0;renderOutput();}
    }
    form.oninput=apply;
    form.onsubmit=event=>{event.preventDefault();apply();};
  }
  function renderOutput(){
    filtered=sortOutputs(filterOutputs(liveOutputs(data),filters),sort,direction);
    const summary=summaries(filtered);
    dailyRows=summary.daily.map(row=>[fmtDate(row.date),row.productCode,row.breakdown,row.qty]);
    operatorRows=summary.operators.flatMap(row=>[
      ...row.products.map(product=>[row.operator,product.productCode,product.qty]),[row.operator,"Overall total",row.qty]
    ]);
    const total=tab==="records"?filtered.length:tab==="daily"?dailyRows.length:operatorRows.length;
    page=Math.min(page,Math.max(0,Math.ceil(total/pageSize)-1));
    const start=page*pageSize;
    const controls=[["records","Production Output"],["daily","Daily Product Summary"],["operator","Operator Summary"]]
      .map(([id,label])=>button(label,"view-tab",tab===id?"primary":"secondary",'data-tab="'+id+'" aria-pressed="'+(tab===id)+'"')).join("");
    const headers=outputHeaders.map(label=>{
      const name=sortFields[label];
      return name?button(label+(sort===name?(direction==="asc"?" ↑":" ↓"):""),"sort","mini bare",'data-sort="'+name+'"'):label;
    });
    const rows=filtered.slice(start,start+pageSize);
    const records=asHtml(outputRows(rows,start)).map((row,i)=>[recordDetails(rows[i],start+i+1),...row.slice(1)]);
    const content=tab==="records"?table(headers,records,"No welding output matches the active filters.","table-scroll"):
      tab==="daily"?table(dailyHeaders,asHtml(dailyRows.slice(start,start+pageSize)),"No daily output to summarize.","table-scroll"):
        table(operatorHeaders,asHtml(operatorRows.slice(start,start+pageSize)),"No operator output to summarize.","table-scroll");
    const exports=[["all","Export All Records"],["filtered","Export Filtered Records"],
      ...(tab==="daily"?[["daily","Export Daily Product Summary"]]:tab==="operator"?[["operator","Export Operator Summary"]]:[])];
    outputArea.innerHTML=card(tab==="records"?"Production Output":tab==="daily"?"Daily Product Summary":"Operator Summary",
      '<div class="actions">'+controls+'<span class="spacer"></span>'+qtyBadge("Filtered records",filtered.length)+qtyBadge("Filtered qty",sum(filtered))+'</div>'+
      content+pager(total,page,"output")+'<div class="actions">'+exports.map(([id,label])=>button(label,"export","secondary",'data-export="'+id+'"')).join("")+'</div>');
  }
  async function refreshOutput(){
    data=await readOutput();
    renderSummary();renderFilters();renderOutput();
  }
  function duplicate(batched){
    message={name:pending.source.name,status:"Duplicate workbook",processed:pending.preview.processed,records:0,qty:0,
      duplicates:pending.preview.valid.length||batched.validCount,exceptions:0};
    pending=null;advanced=false;
    renderUpload();renderSummary();
  }
  async function savePending(reviewed=false){
    const {source,preview,hash,decision,choice}=pending;
    const replacementId=choice&&choice!=="separate"?choice:"";
    const review=reviewed?{conflictKey:decision.conflictKey}:undefined;
    const result=await busy("Saving welding output and updating FIFO…",()=>reviewAllocationChange(approval=>
      commitImport(source,preview,hash,{replacementId,review,approval})));
    if(!result){
      message={name:source.name,status:"Import cancelled",processed:preview.processed,records:0,qty:0,duplicates:0,exceptions:0};
      pending=null;advanced=false;renderUpload();renderSummary();return;
    }
    if(result.duplicate){duplicate(result.duplicate);return;}
    if(result.needsReview){
      await analyzePending();
      renderUpload();renderSummary();return;
    }
    const {batch}=result;
    message={name:batch.name,status:batch.replacesId?"Replaced workbook imported":batch.status,processed:batch.processedSheets,
      records:batch.validCount,qty:batch.qty,duplicates:0,exceptions:batch.invalidCount};
    pending=null;advanced=false;
    renderUpload();await refreshOutput();
    notify(batch.validCount?"Welding output saved. FIFO updated.":"Import exceptions saved.");
  }
  uploadArea.addEventListener("change",guarded(async event=>{
    if(event.target.id!=="workbook"||!event.target.files[0]) return;
    const file=event.target.files[0];
    try{
      await busy("Reading and validating the workbook…",async()=>{
        const state=await readImportState();
        const profiles=state.settings.find(row=>row.id===mappingSettingsId)?.profiles??[];
        const source=await readWorkbook(file,profiles);
        pending={source,sheet:source.book.SheetNames.find(name=>!source.mappings[name].skip)??source.book.SheetNames[0],choice:"",editedSheets:new Set()};
        await analyzePending();
      });
      if(pending.decision.duplicate){duplicate(pending.decision.duplicate);return;}
      if(!pending.preview.rows.length){
        message={name:file.name,status:"No production records",processed:pending.preview.processed,records:0,qty:0,duplicates:0,exceptions:0};
        pending=null;advanced=false;renderUpload();renderSummary();return;
      }
      const needsReview=reviewNext||pending.preview.unrecognized.length||pending.decision.conflicts.length;
      reviewNext=false;advanced=false;
      if(needsReview){
        pending.sheet=pending.preview.unrecognized[0]?.sheetName??pending.sheet;
        message=null;renderUpload();renderSummary();
      }else await savePending();
    }catch(error){
      pending=null;advanced=false;
      message={name:file.name,status:"Import failed",records:0,qty:0,duplicates:0,exceptions:0};
      renderUpload();renderSummary();throw error;
    }
  }));
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    const {action,id}=control.dataset;
    if(action==="save-reviewed"){await savePending(true);return;}
    if(action==="close-import"){pending=null;advanced=false;renderUpload();renderSummary();return;}
    if(action==="review-exception"){exceptionId=id;renderSummary();summaryArea.querySelector("#exception-form")?.scrollIntoView({block:"nearest"});return;}
    if(action==="close-exception"){exceptionId="";renderSummary();return;}
    if(action==="exceptions-next"||action==="exceptions-prev"){
      exceptionPage+=action.endsWith("next")?1:-1;renderSummary();return;
    }
    if(action==="output-next"||action==="output-prev"){
      page+=action.endsWith("next")?1:-1;renderOutput();return;
    }
    if(action==="view-tab"){tab=control.dataset.tab;page=0;renderOutput();return;}
    if(action==="sort"){
      const requested=control.dataset.sort;
      direction=requested===sort&&direction==="asc"?"desc":"asc";sort=requested;page=0;renderOutput();return;
    }
    if(action==="clear-filters"){filters={};page=0;renderFilters();renderOutput();return;}
    if(action==="export-exceptions"){
      await exportTables("JUN-welding-exceptions",[{title:"Import Exceptions",headers:exceptionHeaders,rows:exceptionRows(data.exceptions)}]);return;
    }
    if(action==="export"){
      const mode=control.dataset.export;
      const records=mode==="all"?sortOutputs(liveOutputs(data),"date","asc"):filtered;
      const span=mode==="all"?"All active workbooks":[filters.start&&"From "+fmtDate(filters.start),filters.end&&"To "+fmtDate(filters.end),
        filters.product&&"Product "+filters.product,filters.operator&&"Operator "+filters.operator].filter(Boolean).join(" · ")||"All active workbooks";
      const notes=[span,"Output Qty "+num(sum(records))];
      const sheets={all:{title:"Welding Output",headers:outputHeaders,rows:outputRows(records),notes},
        filtered:{title:"Filtered Welding Output",headers:outputHeaders,rows:outputRows(records),notes},
        daily:{title:"Daily Product Summary",headers:dailyHeaders,rows:dailyRows,notes},
        operator:{title:"Operator Summary",headers:operatorHeaders,rows:operatorRows,notes}};
      await exportTables("JUN-welding-"+mode,[sheets[mode]]);
    }
  });
  renderUpload();renderSummary();renderFilters();renderOutput();
  watchProduction(guarded(async()=>{if(!pending&&!exceptionId) await refreshOutput();}));
}

