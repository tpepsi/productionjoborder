import {fifoStores, fifoSnapshot, transaction, watchProduction} from "./database.js";
import {currentAllocationView, itemAllocation, refreshAllocation, reviewAllocationChange} from "./fifo-engine.js";
import {esc, num, fmtDate, sortText, group, normalize, orderStatus, str, table, card, badge, button, field,
  datalist, selectField, options, idOptions, formData, guarded, notify, exportTables, busy} from "./utils.js";

const itemHeaders=["Job Order No.","Product Code","Planned Qty","Allocated Qty","Outstanding Qty","Operator","Production Start Date","Production End Date","Welding Status"];
const detailHeaders=["Production Date","Operator","Original Output Qty","Allocated Qty","Unallocated Qty","Source File","Worksheet","Source Row"];
const unallocatedHeaders=["Production Date","Product Code","Operator","Original Qty","Unallocated Qty","Source File","Worksheet","Source Row"];
const statuses=["Pending welding","Welding in progress","Welding Completed","Cancelled"];
const pageSize=50;
const pageRows=(rows,page)=>rows.slice(page*pageSize,(page+1)*pageSize);
function pagination(rows,page,target){
  const pages=Math.max(1,Math.ceil(rows.length/pageSize));
  if(pages===1) return "";
  return '<div class="actions">'+button("Previous",target+"-prev","bare",page<=0?"disabled":"")+
    '<span>Page '+(page+1)+' of '+pages+'</span>'+button("Next",target+"-next","bare",page+1>=pages?"disabled":"")+'</div>';
}

export async function mount(root){
  let model,versions=[],versionId="",filters={},itemPage=0,unallocatedPage=0;
  let exportRows=[],exportDetails=[],exportUnallocated=[];
  root.innerHTML='<div id="fifo-controls"></div><div id="fifo-results"></div><div id="fifo-unallocated"></div>';
  const controls=root.querySelector("#fifo-controls"),results=root.querySelector("#fifo-results"),unallocated=root.querySelector("#fifo-unallocated");
  async function load(){
    const loaded=await transaction(fifoStores,"readonly",async tx=>{
      const [snapshot,archive]=await Promise.all([fifoSnapshot(tx),tx.all("allocationVersions")]);
      const version=versionId?archive.find(row=>row.id===versionId):null;
      const view=version?{...version,version,allocations:await tx.by("fifoAllocations","versionId",version.id)}:currentAllocationView(snapshot);
      return {view,versionId:version?.id??"",versions:archive.map(({id,createdAt,reason})=>({id,createdAt,reason}))};
    });
    model=loaded.view;versionId=loaded.versionId;versions=loaded.versions;
  }
  function renderControls(){
    const status=versionId?"Historical version":model.version?"Current allocation":"Awaiting production or Job Orders";
    const date=model.version?fmtDate(model.version.createdAt)+" "+model.version.createdAt.slice(11,16)+" UTC":"";
    controls.innerHTML=card("FIFO Overview",
      '<p>'+badge(status,versionId?"warn":model.version?"good":"")+' '+esc(date)+'</p>'+
      (model.stale?'<p class="notice warn">Saved records have changed since this version. Use Refresh FIFO to reconcile earlier records.</p>':"")+
      '<form id="fifo-filters"><div class="grid">'+
      field("Job Order Number","order",filters.order,"search",'list="fifo-job-orders"')+
      field("Product Code","product",filters.product,"search",'list="fifo-products"')+
      selectField("Welding Status","status",options(statuses,filters.status,"All statuses"))+'</div>'+
      datalist("fifo-job-orders",model.orders.map(row=>row.number))+datalist("fifo-products",model.items.map(row=>row.productCode))+
      '<div class="actions">'+button("Clear Filters","clear","bare")+button("Export FIFO Allocation","export")+'</div></form>'+
      '<details id="fifo-history"><summary>Allocation history and maintenance</summary><div class="actions">'+
      selectField("Saved Version","version",idOptions([...versions].sort((a,b)=>b.createdAt.localeCompare(a.createdAt)),
        row=>fmtDate(row.createdAt)+" "+row.createdAt.slice(11,19)+" UTC · "+row.reason,versionId,"Current allocation"))+
      button("Refresh FIFO","refresh","secondary")+'</div><p class="muted">Allocations track quantities. Use the source records for physical batch verification.</p></details>');
    if(versionId) controls.querySelector("#fifo-history").open=true;
    const form=controls.querySelector("form");
    form.oninput=()=>{filters=formData(form);itemPage=0;renderResults();};
    form.onsubmit=event=>event.preventDefault();
    controls.querySelector('[name="version"]').onchange=guarded(async event=>{
      versionId=event.target.value;itemPage=0;unallocatedPage=0;
      await load();renderControls();renderResults();
    });
  }
  function renderResults(){
    const orders=new Map(model.orders.map(jo=>[jo.id,jo]));
    const byItem=group(model.allocations,row=>row.itemId);
    const remaining=new Map(model.unallocated.map(row=>[row.id,row.qty]));
    const orderQuery=str(filters.order).toUpperCase(),productQuery=normalize(filters.product);
    const sortable=model.items.filter(item=>{
      const jo=orders.get(item.joId);
      return jo&&(!orderQuery||jo.number.toUpperCase().includes(orderQuery))&&(!productQuery||item.productKey.includes(productQuery));
    }).sort((a,b)=>{
      const first=orders.get(a.joId),second=orders.get(b.joId);
      return second.issueDate.localeCompare(first.issueDate)||sortText(first.number,second.number)||a.position-b.position;
    });
    const rows=[];
    let outstanding=0;
    for(const item of sortable){
      const jo=orders.get(item.joId);
      const allocations=byItem.get(item.id)??[];
      const info=itemAllocation(allocations),balance=Math.max(0,item.qty-info.qty);
      const status=orderStatus({...jo,plannedQty:item.qty},info.qty);
      if(filters.status&&status!==filters.status) continue;
      if(!jo.cancelledAt&&!jo.demo) outstanding+=balance;
      const name=jo.number+(jo.demo?" (DEMO)":"");
      rows.push({base:[name,item.productCode,item.qty,info.qty,balance,info.operators.join(", "),fmtDate(info.first),fmtDate(info.last),status],
        details:allocations.map(row=>[fmtDate(row.date),row.operator,row.originalQty,row.qty,remaining.get(row.outputId)??0,
          row.workbookName,row.sheetName,row.rowNumber])});
    }
    exportRows=rows.map(row=>row.base);
    exportDetails=rows.flatMap(({base,details})=>details.map(row=>[base[0],base[1],...row]));
    exportUnallocated=model.unallocated.map(row=>[fmtDate(row.date),row.productCode,row.operator,row.originalQty,row.qty,row.workbookName,row.sheetName,row.rowNumber]);
    itemPage=Math.min(itemPage,Math.max(0,Math.ceil(rows.length/pageSize)-1));
    unallocatedPage=Math.min(unallocatedPage,Math.max(0,Math.ceil(exportUnallocated.length/pageSize)-1));
    const metrics=[["Welding Output",model.outputQty],["Allocated Qty",model.allocatedQty],
      ["Unallocated Qty",model.unallocatedQty],["Outstanding Filtered Demand",outstanding]];
    results.innerHTML='<div class="metrics">'+metrics.map(([label,value])=>'<div class="card metric"><span>'+label+'</span><strong>'+num(value)+'</strong></div>').join("")+'</div>'+
      card("Job Order Allocations",table(itemHeaders,pageRows(rows,itemPage).map(({base,details})=>base.map((value,index)=>{
        if(index===1&&details.length) return '<details><summary>'+esc(value)+'</summary>'+table(detailHeaders,details.map(row=>row.map(esc)))+'</details>';
        if(index===8) return badge(value,value==="Welding Completed"?"good":value==="Cancelled"?"bad":"");
        return esc(value);
      })),"No Job Order items match the active filters.","table-scroll")+pagination(rows,itemPage,"items"));
    unallocated.innerHTML=card("Unallocated Production Output",
      table(unallocatedHeaders,pageRows(exportUnallocated,unallocatedPage).map(row=>row.map(esc)),"No unallocated welding output.","table-scroll")+
      pagination(exportUnallocated,unallocatedPage,"unallocated"));
  }
  root.onclick=guarded(async event=>{
    const action=event.target.closest("button[data-action]")?.dataset.action;
    switch(action){
      case "clear":
        filters={};itemPage=0;renderControls();renderResults();break;
      case "items-prev":
      case "items-next":
        itemPage+=action.endsWith("next")?1:-1;renderResults();break;
      case "unallocated-prev":
      case "unallocated-next":
        unallocatedPage+=action.endsWith("next")?1:-1;renderResults();break;
      case "refresh":{
        const version=await busy("Refreshing FIFO…",()=>reviewAllocationChange(refreshAllocation));
        versionId="";await load();renderControls();renderResults();
        if(version) notify("FIFO refreshed.");
        else notify("Current FIFO version retained.");
        break;
      }
      case "export":
        await exportTables("JUN-FIFO-"+(versionId?"historical":"current"),[
          {title:"Allocation Summary",headers:itemHeaders,rows:exportRows},
          {title:"Allocation Sources",headers:["Job Order No.","Product Code",...detailHeaders],rows:exportDetails},
          {title:"Unallocated Output",headers:unallocatedHeaders,rows:exportUnallocated}
        ]);
        break;
    }
  });
  await load();renderControls();renderResults();
  watchProduction(guarded(async()=>{
    if(versionId) return;
    await load();renderControls();renderResults();
  }));
}

