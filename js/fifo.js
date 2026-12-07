import {fifoStores, fifoSnapshot, transaction, watchProduction} from "./database.js";
import {currentAllocationView} from "./fifo-engine.js";
import {esc, num, fmtDate, sortText, sum, normalize, inRange, table, card, button, field,
  selectField, options, idOptions, formData, guarded, exportTables} from "./utils.js";

const headers=["No.","Date","Operator","Product Code","Qty","Job Order No."];
const columns=["","date","operator","productCode","qty","joNumber"];
const unallocatedOption="unallocated";
const pageSize=50;

export function matchingRows(model,outputs=[]){
  const sources=new Map(outputs.map(row=>[row.id,row]));
  const orders=new Map(model.orders.map(row=>[row.id,row]));
  const items=new Map(model.items.map(row=>[row.id,row]));
  const matched=model.allocations.map(row=>{
    const source=sources.get(row.outputId);
    return {...row,productCode:source?.productCode??row.productCode,
      importSequence:row.importSequence??source?.importSequence,sheetIndex:row.sheetIndex??source?.sheetIndex};
  });
  const unallocated=model.unallocated.map(row=>({...row,outputId:row.id,joId:"",itemId:"",joNumber:"Unallocated"}));
  return [...matched,...unallocated].sort((a,b)=>{
    const source=a.date.localeCompare(b.date)||(a.importSequence??0)-(b.importSequence??0)||(a.sheetIndex??0)-(b.sheetIndex??0)||
      sortText(a.sheetName,b.sheetName)||(a.rowNumber??0)-(b.rowNumber??0)||a.outputId.localeCompare(b.outputId);
    if(source) return source;
    const first=orders.get(a.joId),second=orders.get(b.joId);
    return Number(!first)-Number(!second)||sortText(first?.issueDate,second?.issueDate)||
      (first?.sequence??0)-(second?.sequence??0)||(items.get(a.itemId)?.position??0)-(items.get(b.itemId)?.position??0)||
      sortText(a.itemId,b.itemId);
  });
}

export function filterMatchingRows(rows,filters={}){
  const product=normalize(filters.product);
  return rows.filter(row=>inRange(row.date,filters.start,filters.end)&&
    (!filters.operator||row.operator===filters.operator)&&
    (!product||normalize(row.productCode)===product)&&
    (!filters.order||(filters.order===unallocatedOption?!row.joId:row.joId===filters.order)));
}

export function matchingExport(rows){
  return {title:"FIFO Matching Record",headers,rows:rows.map((row,index)=>[
    index+1,fmtDate(row.date),row.operator,row.productCode,row.qty,row.joNumber
  ]),footer:["Total Qty","","","",sum(rows)]};
}

export async function mount(root){
  let model,rows=[],versions=[],versionId="",filters={},page=0,sort="date",direction="asc";
  let filtered=[],requestId=0;
  root.innerHTML='<div id="fifo-controls"></div><div id="fifo-results"></div>';
  const controls=root.querySelector("#fifo-controls"),results=root.querySelector("#fifo-results");
  async function load(){
    const request=++requestId,chosen=versionId;
    const loaded=await transaction(fifoStores,"readonly",async tx=>{
      const [data,archive]=await Promise.all([fifoSnapshot(tx),tx.all("allocationVersions")]);
      const version=chosen?archive.find(row=>row.id===chosen):null;
      const compact=archive.map(({id,createdAt,reason})=>({id,createdAt,reason}));
      if(!version) return {model:currentAllocationView(data),outputs:data.productionOutputs,versions:compact,versionId:""};
      const allocations=await tx.by("fifoAllocations","versionId",version.id);
      const ids=[...new Set(allocations.map(row=>row.outputId))];
      const outputs=await Promise.all(ids.map(id=>tx.get("productionOutputs",id)));
      return {model:{...version,allocations},outputs:outputs.filter(Boolean),versions:compact,versionId:version.id};
    });
    if(request!==requestId) return;
    ({model,versions,versionId}=loaded);
    rows=matchingRows(model,loaded.outputs);
    renderControls();
    renderResults();
  }
  function renderControls(){
    const historyOpen=versionId||controls.querySelector("#fifo-history")?.open;
    const operators=[...new Set(rows.map(row=>row.operator))].sort(sortText);
    const products=[...new Map(rows.map(row=>[normalize(row.productCode),row.productCode])).values()].sort(sortText);
    const orders=[...model.orders].sort((a,b)=>sortText(a.number,b.number));
    const orderOptions=idOptions(orders,row=>row.number,filters.order,"All Job Orders")+
      '<option value="'+unallocatedOption+'" '+(filters.order===unallocatedOption?"selected":"")+'>Unallocated</option>';
    controls.innerHTML=card("Filters",(model.stale?'<p class="notice warn">Showing the last saved matches. Review changes to confirmed matches in Job Order Form Export.</p>':"")+
      '<form id="fifo-filters"><div class="grid">'+field("Start Date","start",filters.start,"date")+field("End Date","end",filters.end,"date")+
      selectField("Operator","operator",options(operators,filters.operator,"All operators"))+
      selectField("Product Code","product",options(products,filters.product,"All products"))+
      selectField("Job Order No.","order",orderOptions)+'</div>'+
      '<div class="actions">'+button("Clear Filters","clear","bare")+'<span id="fifo-filter-error" role="status" class="muted"></span></div></form>'+
      '<details id="fifo-history" '+(historyOpen?"open":"")+'><summary>Matching history</summary>'+
      selectField("Saved Matches","version",idOptions([...versions].sort((a,b)=>b.createdAt.localeCompare(a.createdAt)),
        row=>fmtDate(row.createdAt)+" "+row.createdAt.slice(11,19)+" UTC · "+row.reason,versionId,"Current matches"))+'</details>');
    const form=controls.querySelector("form");
    function apply(){
      const next=formData(form);
      const invalid=next.start&&next.end&&next.start>next.end;
      form.querySelector("#fifo-filter-error").textContent=invalid?"Start Date must precede End Date.":"";
      if(!invalid){filters=next;page=0;renderResults();}
    }
    filters=formData(form);
    form.oninput=apply;
    form.onsubmit=event=>event.preventDefault();
    controls.querySelector('[name="version"]').onchange=guarded(async event=>{
      versionId=event.target.value;filters={};page=0;
      await load();
    });
  }
  function sorted(records){
    const sign=direction==="desc"?-1:1;
    const compare=sort==="qty"?(a,b)=>a.qty-b.qty:(a,b)=>sortText(a[sort],b[sort]);
    return [...records].sort((a,b)=>sign*compare(a,b));
  }
  function renderResults(){
    filtered=sorted(filterMatchingRows(rows,filters));
    const pages=Math.max(1,Math.ceil(filtered.length/pageSize));
    page=Math.min(page,pages-1);
    const start=page*pageSize;
    const labels=headers.map((label,index)=>index===0?label:button(label+(sort===columns[index]?(direction==="asc"?" ↑":" ↓"):""),
      "sort","mini bare",'data-sort="'+columns[index]+'"'));
    const body=filtered.slice(start,start+pageSize).map((row,index)=>[
      start+index+1,esc(fmtDate(row.date)),esc(row.operator),esc(row.productCode),num(row.qty),
      row.joId?esc(row.joNumber):'<span class="unallocated-text">Unallocated</span>'
    ]);
    const pagination=pages>1?'<div class="actions">'+button("Previous","prev","bare",page===0?"disabled":"")+
      '<span>Page '+(page+1)+' of '+pages+'</span>'+button("Next","next","bare",page+1===pages?"disabled":"")+'</div>':"";
    const suffix=versionId?" Historical Records":" Records";
    results.innerHTML=card(versionId?"Historical Matching Records":"Matching Records",
      '<div class="actions"><strong>Total Qty '+num(sum(filtered))+'</strong><span class="spacer"></span>'+
      button("Export All"+suffix,"export-all")+button("Export Filtered"+suffix,"export-filtered")+'</div>'+
      table(labels,body,"No matching records for these filters.","table-scroll")+pagination);
  }
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    const {action}=control.dataset;
    if(action==="clear"){
      filters={};page=0;renderControls();renderResults();
    }
    if(action==="prev"||action==="next"){
      page+=action==="next"?1:-1;renderResults();
    }
    if(action==="sort"){
      const column=control.dataset.sort;
      direction=sort===column&&direction==="asc"?"desc":"asc";
      sort=column;page=0;renderResults();
    }
    if(action==="export-all"||action==="export-filtered"){
      const all=action==="export-all";
      await exportTables("FIFO-Matching-"+(versionId?"Historical-":"")+(all?"All":"Filtered"),
        [matchingExport(all?sorted(rows):filtered)]);
    }
  });
  await load();
  watchProduction(guarded(async()=>{if(!versionId) await load();}));
}
