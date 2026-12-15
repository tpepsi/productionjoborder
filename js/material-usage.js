import {read, transaction, stamped, audit, isMaterialUsageRecord, productionChanged, watchProduction} from "./database.js";
import {fingerprint} from "./excel-import.js";
import {esc, uid, now, str, normalize, parseDate, fmtDate, inRange, group, key, field, selectField, options, datalist, card, table, button, actionId, formData, errorIf, guarded, notify, busy, sheetJS, exportTables} from "./utils.js";

const columns=[
  ["usageDate","Usage Date"],["joNumber","Job Order No."],["name","Raw Material"],["code","Material Code"],
  ["date","Date Received"],["productCode","Product Code"],["remarks","Remarks"],["recordId","Record ID"]
];
const recordStores=["rawMaterialRecords","auditLogs"];
const headerKey=value=>str(value).toLowerCase().replace(/\s+/g," ").replace(/\.$/,"");
const textKey=value=>str(value).toUpperCase();
const dateField=field=>field==="usageDate"||field==="date";
const required=columns.slice(0,5);
const editable=columns.slice(0,-1);

function cleanUsage(input,date1904=false){
  const row=Object.fromEntries(columns.map(([field])=>[field,dateField(field)?parseDate(input[field],{date1904}):str(input[field])]));
  errorIf(required.some(([field])=>!row[field]),"Enter all required fields and use valid Usage Date and Date Received values.");
  return row;
}

function cellInput(value,text){
  return typeof value==="number"&&/^0\d+$/.test(text)?text:value;
}

export function parseUsageWorkbook(XLSX,book){
  const rows=[];
  const date1904=Boolean(book.Workbook?.WBProps?.date1904);
  const requiredHeaders=required.map(([,label])=>headerKey(label));
  const requiredLabels=required.map(([,label])=>label).join(", ");
  for(const name of book.SheetNames){
    const sheet=book.Sheets[name];
    const values=XLSX.utils.sheet_to_json(sheet,{header:1,raw:true,blankrows:true,range:0});
    let incomplete=false;
    const header=values.findIndex(row=>{
      const labels=row.map(headerKey);
      const matches=requiredHeaders.filter(label=>labels.includes(label)).length;
      if(matches>=3) incomplete=true;
      return matches===requiredHeaders.length;
    });
    if(header<0){
      errorIf(incomplete,name+" requires "+requiredLabels+".");
      continue;
    }
    const headings=values[header].map(headerKey);
    const indexes=columns.map(([,label])=>{
      const normalized=headerKey(label);
      errorIf(headings.indexOf(normalized)!==headings.lastIndexOf(normalized),name+" has duplicate "+label+" headings.");
      return headings.indexOf(normalized);
    });
    for(let index=header+1;index<values.length;index++){
      const sourceRow=values[index];
      const input=Object.fromEntries(columns.map(([field],i)=>{
        const col=indexes[i];
        if(col<0) return [field,""];
        const value=sourceRow[col];
        const address=XLSX.utils.encode_cell({r:index,c:col});
        return [field,dateField(field)?value:cellInput(value,sheet[address]?.w)];
      }));
      if(!Object.values(input).some(value=>str(value))) continue;
      try{
        const record=cleanUsage(input,date1904);
        const cells=sourceRow.flatMap((_,col)=>{
          const address=XLSX.utils.encode_cell({r:index,c:col}),cell=sheet[address];
          if(!cell) return [];
          return [{address,header:values[header][col]??"",value:cell.v??null,text:cell.w??"",...(cell.f?{formula:cell.f}:{})}];
        });
        rows.push({...record,sheet:name,rowNumber:index+1,original:{date1904,cells}});
      }catch(error){throw new Error(name+", row "+(index+1)+". "+error.message);}
    }
  }
  errorIf(!rows.length,"No material usage rows found. Use the template with "+requiredLabels+".");
  return rows;
}

const sourceValues=row=>editable.map(([field])=>row[field]??"");
const duplicateKey=row=>key(row.usageDate,textKey(row.joNumber),normalize(row.name),normalize(row.code),row.date);
const version=row=>row.recordVersion??row.updatedAt;

// Earlier drafts included Process between Product Code and Remarks in saved import values.
function previousValues(row){
  const values=row.importValues??[];
  return values.length===8?values.filter((_,index)=>index!==6):values;
}

async function usageContentFingerprint(rows){
  const canonical=rows.map(row=>{
    const process=row.original?.cells.find(cell=>headerKey(cell.header)==="process");
    const values=sourceValues(row);
    values.splice(6,0,str(cellInput(process?.value,process?.text)));
    return key(...values,row.recordId);
  }).sort();
  return fingerprint(new TextEncoder().encode(JSON.stringify(canonical)));
}

export async function importUsage(rows,name,buffer,{allowMatchingWorkbook=false}={}){
  const cleaned=rows.map(row=>({...row,...cleanUsage(row)}));
  errorIf(!cleaned.length,"The workbook has no material usage rows.");
  const sourceId="material-import-file-"+await fingerprint(buffer);
  const contentHash=await usageContentFingerprint(cleaned);
  const contentId="material-import-content-"+contentHash;
  const legacyId="material-import-"+contentHash;
  const result=await transaction([...recordStores,"settings"],"readwrite",async tx=>{
    const [previous,legacy,content]=await Promise.all([
      tx.get("settings",sourceId),tx.get("settings",legacyId),tx.get("settings",contentId)
    ]);
    errorIf(previous||legacy?.name===name,"This material usage workbook has already been imported.");
    const earlier=content??legacy;
    if(earlier&&!allowMatchingWorkbook) return {matchingWorkbook:earlier.name};
    const savedRows=await tx.all("rawMaterialRecords");
    const known=new Map(savedRows.filter(isMaterialUsageRecord).map(row=>[row.recordId||row.id,row]));
    let added=0,existing=0;
    for(const row of cleaned){
      const before=row.recordId&&known.get(row.recordId);
      if(before){
        const values=key(...sourceValues(row));
        errorIf(values!==key(...sourceValues(before))&&values!==key(...previousValues(before)),
          row.sheet+", row "+row.rowNumber+". Record ID "+row.recordId+" already exists with different values. Use Edit to correct the saved record.");
        existing++;
        continue;
      }
      const id=uid();
      const saved=stamped({...row,id,recordId:row.recordId||id,source:"material-usage",recordVersion:uid(),
        importId:sourceId,importFile:name,importValues:sourceValues(row)});
      await tx.add("rawMaterialRecords",saved);
      known.set(saved.recordId,saved);
      added++;
    }
    const createdAt=now();
    await tx.add("settings",{id:sourceId,name,createdAt,added,existing});
    if(!content) await tx.add("settings",{id:contentId,name,createdAt});
    await audit(tx,"Material usage workbook imported",sourceId,{name,added,existing});
    return {added,existing};
  });
  if(!result.matchingWorkbook) productionChanged();
  return result;
}

function usageMatch(row,jo,items){
  if(!jo||(row.joId&&row.joId!==jo.id)) return {matchStatus:"Unmatched",matchReason:"Job Order No. not found."};
  const productKey=normalize(row.productCode);
  if((productKey||row.itemId)&&!items.some(item=>!item.retiredAt&&(!row.itemId||item.id===row.itemId)&&(!productKey||item.productKey===productKey))){
    return {matchStatus:"Unmatched",matchReason:"Product Code not found on this Job Order."};
  }
  return {matchStatus:"Matched",matchReason:""};
}

export async function saveUsage(input,expected){
  const fields=cleanUsage(input);
  const saved=await transaction([...recordStores,"jobOrders","jobOrderItems"],"readwrite",async tx=>{
    const old=expected?await tx.get("rawMaterialRecords",expected.id):null;
    errorIf(expected&&(!isMaterialUsageRecord(old)||old.removedAt||version(old)!==version(expected)),"This usage record changed. Reopen it before saving.");
    const id=old?.id??uid();
    const after=stamped({...old,...fields,id,recordId:old?.recordId||id,source:"material-usage",recordVersion:uid()},old??undefined);
    if(old&&(textKey(old.joNumber)!==textKey(after.joNumber)||normalize(old.productCode)!==normalize(after.productCode))){
      delete after.joId;
      delete after.itemId;
    }
    const jo=await tx.find("jobOrders","numberKey",textKey(after.joNumber));
    Object.assign(after,usageMatch(after,jo,jo?await tx.by("jobOrderItems","joId",jo.id):[]));
    await tx.put("rawMaterialRecords",after);
    await audit(tx,old?"Material usage edited":"Material usage added",id,{before:old,after});
    return after;
  });
  productionChanged();
  return saved;
}

async function removeUsage(expected){
  await transaction(recordStores,"readwrite",async tx=>{
    const old=await tx.get("rawMaterialRecords",expected.id);
    errorIf(!isMaterialUsageRecord(old)||old.removedAt||version(old)!==version(expected),"This usage record changed. Reopen it before removing.");
    const after=stamped({...old,removedAt:now(),recordVersion:uid()},old);
    await tx.put("rawMaterialRecords",after);
    await audit(tx,"Material usage removed",old.id,{before:old,after});
  });
  productionChanged();
}

export function materialSheet(rows){
  return {title:"Raw Material Usage",headers:columns.map(([,label])=>label),rows:rows.map(row=>columns.map(([field])=>row[field]??""))};
}

export async function mount(root){
  let data,draft=null,orders,itemsByOrder;
  root.innerHTML=card("Usage records",'<div class="actions">'+button("Add Record","add","primary")+
    '<label class="field">Excel workbook<input id="usage-file" type="file" accept=".xlsx,.xls"></label>'+button("Import Excel","import")+
    button("Download Template","template")+button("Export All Records","all")+button("Export Filtered Records","filtered")+'</div>'+
    '<div id="usage-editor"></div><form id="usage-filters" class="grid">'+field("Usage from","start","","date")+field("Usage through","end","","date")+
    field("Job Order No.","jo")+field("Material Code","code")+selectField("Show","status",options(["Possible duplicates","Removed"],"","Active records"))+
    '</form><div id="usage-list"></div><details><summary>Modification history</summary><div id="usage-history"></div></details>');
  const editor=root.querySelector("#usage-editor"),filter=root.querySelector("#usage-filters");
  const all=()=>data.rawMaterialRecords.filter(isMaterialUsageRecord);
  const active=()=>all().filter(row=>!row.removedAt);
  const duplicates=()=>new Set([...group(active(),duplicateKey).values()].filter(rows=>rows.length>1).flatMap(rows=>rows.map(row=>row.id)));
  function filtered(repeated=duplicates()){
    const {start,end,jo,code,status}=formData(filter);
    return (status==="Removed"?all().filter(row=>row.removedAt):active()).filter(row=>
      inRange(row.usageDate,start,end)&&textKey(row.joNumber).includes(textKey(jo))&&
      textKey(row.code).includes(textKey(code))&&(status!=="Possible duplicates"||repeated.has(row.id))
    ).sort((a,b)=>b.usageDate.localeCompare(a.usageDate)||a.joNumber.localeCompare(b.joNumber));
  }
  function statusText(row,duplicate){
    if(row.removedAt) return "Removed";
    const jo=orders.get(textKey(row.joNumber));
    const {matchStatus,matchReason}=usageMatch(row,jo,itemsByOrder.get(jo?.id)??[]);
    return [matchStatus,matchReason,duplicate?"Possible duplicate":""].filter(Boolean).join(" · ");
  }
  function list(){
    const repeated=duplicates();
    root.querySelector("#usage-list").innerHTML=table([...columns.map(([,label])=>esc(label)),"Status","Actions"],filtered(repeated).map(row=>[
      ...columns.map(([field])=>esc(dateField(field)?fmtDate(row[field]):row[field])),
      esc(statusText(row,repeated.has(row.id))),
      (row.removedAt?"":'<div class="actions">'+button("Edit","edit","mini secondary",actionId(row.id))+button("Remove","remove","mini danger",actionId(row.id))+'</div>')+
      (row.importId?'<details><summary>Import source</summary><p>'+esc([row.importFile,row.sheet,row.rowNumber?"Row "+row.rowNumber:""].filter(Boolean).join(" / "))+
        '</p><pre style="white-space:pre-wrap">'+esc(JSON.stringify(row.original??row.importValues,null,2))+'</pre></details>':"")
    ]),"No material usage records.","table-scroll");
    const numbers=new Map(all().map(row=>[row.id,row.recordId]));
    root.querySelector("#usage-history").innerHTML=table(["Date","Change","Record ID","Details"],data.auditLogs.filter(row=>row.action?.startsWith("Material usage"))
      .sort((a,b)=>b.createdAt.localeCompare(a.createdAt)).map(row=>[
        esc(fmtDate(row.createdAt)),esc(row.action),esc(numbers.get(row.entityId)),
        '<details><summary>View details</summary><pre style="white-space:pre-wrap">'+esc(JSON.stringify(row.detail,null,2))+'</pre></details>'
      ]),"No changes recorded.");
  }
  function productOptions(){
    const jo=orders.get(textKey(editor.querySelector('[name="joNumber"]').value));
    const items=itemsByOrder.get(jo?.id)??[];
    editor.querySelector("#usage-products").innerHTML=datalist("usage-product-codes",items.map(item=>item.productCode));
  }
  function orderOptions(){
    editor.querySelector("#usage-orders").innerHTML=datalist("usage-jo-numbers",data.jobOrders.map(jo=>jo.number));
    productOptions();
  }
  async function refresh(){
    data=await read(...recordStores,"jobOrders","jobOrderItems");
    orders=new Map(data.jobOrders.map(jo=>[textKey(jo.number),jo]));
    itemsByOrder=group(data.jobOrderItems.filter(item=>!item.retiredAt),item=>item.joId);
    if(draft) orderOptions();
    list();
  }
  function close(){editor.replaceChildren();draft=null;}
  function edit(row){
    draft=row;
    const lists={joNumber:"usage-jo-numbers",productCode:"usage-product-codes"};
    editor.innerHTML='<form><div class="grid">'+editable.map(([name,label],index)=>field(label,name,row[name],dateField(name)?"date":"text",
      (index<5?"required ":"")+(lists[name]?'list="'+lists[name]+'" autocomplete="off"':""))).join("")+
      '</div><div id="usage-orders"></div><div id="usage-products"></div><div class="actions"><button class="primary">Save Record</button>'+button("Cancel","close")+'</div></form>';
    orderOptions();
    editor.querySelector('[name="joNumber"]').oninput=productOptions;
    editor.querySelector("form").onsubmit=guarded(async event=>{
      event.preventDefault();
      const saved=await saveUsage(formData(event.currentTarget),row.id?row:undefined);
      if(draft===row) close();
      await refresh();
      notify(saved.matchReason?"Record saved as Unmatched. "+saved.matchReason:"Material usage record saved.");
    });
    editor.querySelector("input").focus();
  }
  filter.oninput=list;
  filter.onsubmit=event=>event.preventDefault();
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    const {action,id}=control.dataset;
    if(action==="add") edit({});
    if(action==="edit"){
      const row=active().find(row=>row.id===id);
      if(row) edit(row);
    }
    if(action==="close") close();
    if(action==="remove"){
      const row=active().find(row=>row.id===id);
      if(!row||!confirm("Remove this material usage record?")) return;
      await removeUsage(row);
      if(draft?.id===id) close();
      await refresh();
      notify("Material usage record removed.");
    }
    if(action==="template") await exportTables("Raw-Material-Usage-Template",[materialSheet([])]);
    if(action==="all"||action==="filtered"){
      await refresh();
      await exportTables("Raw-Material-Usage"+(action==="filtered"?"-Filtered":""),[materialSheet(action==="all"?active():filtered())]);
    }
    if(action==="import"){
      const input=root.querySelector("#usage-file"),file=input.files[0];
      errorIf(!file||!/\.xlsx?$/i.test(file.name),"Select an Excel workbook.");
      await busy("Importing material usage…",async()=>{
        const XLSX=await sheetJS(),buffer=await file.arrayBuffer();
        const rows=parseUsageWorkbook(XLSX,XLSX.read(buffer,{type:"array"}));
        let result=await importUsage(rows,file.name,buffer);
        if(result.matchingWorkbook){
          if(!confirm("The usage rows match "+result.matchingWorkbook+". Import this as a separate workbook?")) return;
          result=await importUsage(rows,file.name,buffer,{allowMatchingWorkbook:true});
        }
        input.value="";
        await refresh();
        notify(result.added+" added, "+result.existing+" already saved by Record ID.");
      });
    }
  });
  await refresh();
  watchProduction(guarded(refresh));
}
