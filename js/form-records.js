import {isFinalProcess, isWeldingProcess, processesForItem, requiresInspection} from "./routing-revision.js";
import {group, integer, key, parseDate, str, sum, today} from "./utils.js";

const has=value=>Boolean(str(value));
const validDate=value=>Boolean(parseDate(value));

export function checkMissingRecords({jo,allItems,materials,matchedMaterials=[],manual,inspections,allocations,selection=[],mapping={},itemRoutes},asOf=today()){
  const records=[];
  const dueDate=parseDate(jo.target)||parseDate(jo.issueDate);
  const due=!dueDate||asOf>=dueDate;
  const cancelled=Boolean(jo.cancelledAt);
  const matches=group(allocations,row=>row.itemId);
  let productionStarted=allocations.some(row=>row.qty>0);
  function add(type,name,item,complete,present,applicable=true,isDue=true){
    if(complete) return;
    const status=present?"Partial":!applicable?"Not applicable":isDue?"Missing":"Not yet due";
    records.push({type,name,item,status});
  }
  const headers=[["Job Order No.",has(jo.number)],["Issue Date",validDate(jo.issueDate)],
    ["Issued By",has(jo.issuedBy)],["Order Category",has(jo.category)]];
  for(const [name,filled] of headers) add("Job Order",name,"",filled,false);
  add("Job Order","Job Order items","",allItems.length>0,false);
  for(const item of allItems){
    const label="Item "+item.position+" · "+item.productCode;
    add("Job Order","Product Code",label,has(item.productCode),false);
    add("Job Order","Planned Qty",label,integer(item.qty),false);
    add("Routing","Routing snapshot",label,Boolean(item.routingSnapshot),false,!cancelled);
    const processes=processesForItem(item,selection,mapping,itemRoutes);
    if(!processes.length){
      if(item.routingSnapshot||cancelled) add("Production / Inspection","Process records",label,false,false,false);
      else records.push({type:"Production / Inspection",name:"Process records",item:label,status:"Awaiting routing"});
    }
    for(const process of processes){
      const pair=key(item.id,process.id),actual=manual[pair]??{},verification=inspections[pair]??{};
      const welding=isWeldingProcess(process);
      const matched=matches.get(item.id)??[];
      const actualQty=has(actual.qty)&&Number.isFinite(Number(actual.qty))&&Number(actual.qty)>=0;
      const productionComplete=welding?sum(matched)>=item.qty&&matched.some(row=>has(row.operator)&&validDate(row.date)):
        actualQty&&has(actual.operator)&&validDate(actual.date);
      const productionPresent=(welding&&matched.length>0)||["qty","operator","date","result","defect","remarks"].some(field=>has(actual[field]));
      if(productionPresent) productionStarted=true;
      add("Production",process.name,label,productionComplete,productionPresent,!cancelled,due);
      const inspectionRequired=requiresInspection(process);
      const inspectionPresent=["reference","result","release","date"].some(field=>has(verification[field]));
      const inspectionComplete=inspectionRequired&&has(verification.reference)&&has(verification.result)&&
        (!isFinalProcess(process)||(has(verification.release)&&validDate(verification.date)));
      add("Inspection",process.name,label,inspectionComplete,inspectionRequired&&inspectionPresent,inspectionRequired&&!cancelled,due||productionComplete);
    }
  }
  const rawRows=[...matchedMaterials,...materials].filter(row=>has(row.name)||has(row.code)||has(row.date));
  add("Raw Material","Raw material information","",rawRows.length>0&&rawRows.every(row=>has(row.name)&&has(row.code)&&validDate(row.date)),
    rawRows.length>0,!cancelled,due||productionStarted);
  const missing=[...new Set(records.filter(row=>row.status==="Missing").map(row=>row.name))];
  return {records,missing,working:records.some(row=>row.status!=="Not applicable")};
}
