import {confirmed, liveOutputs, stateOf, audit, stamped, fifoStores, fifoSnapshot, transaction, productionChanged} from "./database.js";
import {uid, now, group, sum, key, num} from "./utils.js";

const compareOrder=(a,b)=>a.issueDate.localeCompare(b.issueDate)||a.sequence-b.sequence||a.id.localeCompare(b.id);
const compareOutput=(a,b)=>a.date.localeCompare(b.date)||(a.importSequence??0)-(b.importSequence??0)||(a.sheetIndex??0)-(b.sheetIndex??0)||a.rowNumber-b.rowNumber||a.id.localeCompare(b.id);
export function allocateFIFO(orders,items,outputs){
  const joById=new Map(orders.map(row=>[row.id,row]));
  const queueByProduct=group(items.filter(row=>!row.retiredAt && joById.has(row.joId) && !joById.get(row.joId).cancelledAt && !joById.get(row.joId).demo).sort((a,b)=>compareOrder(joById.get(a.joId),joById.get(b.joId))||a.position-b.position||a.id.localeCompare(b.id)),row=>row.productKey);
  const remainingByItem=new Map(items.map(row=>[row.id,row.qty]));
  const allocationRows=[];
  const unallocated=[];
  const cursor=new Map();
  for(const output of [...outputs].sort(compareOutput)){
    let available=output.qty;
    const queue=queueByProduct.get(output.productKey)??[];
    let index=cursor.get(output.productKey)??0;
    while(available>0 && index<queue.length){
      const item=queue[index];
      const jo=joById.get(item.joId);
      if(jo.issueDate>output.date) break;
      const needed=remainingByItem.get(item.id);
      if(needed<=0){index++;continue;}
      const qty=Math.min(available,needed);
      allocationRows.push({joId:jo.id,joNumber:jo.number,itemId:item.id,outputId:output.id,productKey:output.productKey,
        productCode:item.productCode,plannedQty:item.qty,qty,date:output.date,operator:output.operator,originalQty:output.qty,
        workbookName:output.workbookName,sheetName:output.sheetName,rowNumber:output.rowNumber,
        importSequence:output.importSequence,sheetIndex:output.sheetIndex});
      remainingByItem.set(item.id,needed-qty);
      available-=qty;
      if(needed===qty) index++;
    }
    cursor.set(output.productKey,index);
    if(available) unallocated.push({...output,originalQty:output.qty,qty:available});
  }
  const allocatedQty=sum(allocationRows);
  if(allocatedQty+sum(unallocated)!==sum(outputs)) throw new Error("FIFO quantities failed reconciliation.");
  return {allocations:allocationRows,unallocated,allocatedQty,unallocatedQty:sum(unallocated),outputQty:sum(outputs)};
}
export function allocationPlan(data){
  const state=stateOf(data);
  const items=data.jobOrderItems.filter(row=>!row.retiredAt);
  const result=allocateFIFO(data.jobOrders,items,liveOutputs(data));
  return {...result,inputToken:state.inputToken,baseVersion:state.activeVersion,orders:data.jobOrders.map(row=>({
    id:row.id,number:row.number,issueDate:row.issueDate,plannedQty:row.plannedQty,cancelledAt:row.cancelledAt,demo:row.demo,revision:row.revision
  })),items:items.map(row=>({id:row.id,joId:row.joId,productCode:row.productCode,productKey:row.productKey,qty:row.qty,position:row.position}))};
}
export async function persistAllocation(tx,plan,reason){
  const state=await tx.get("settings","state");
  if(state.inputToken!==plan.inputToken || state.activeVersion!==plan.baseVersion) throw new Error("Saved records changed while matching welding output. Try again.");
  const id=uid(),stamp=now();
  const allocations=plan.allocations.map(row=>({...row,id:uid(),versionId:id,createdAt:stamp}));
  const version={id,reason,createdAt:stamp,inputToken:plan.inputToken,previousVersion:plan.baseVersion,automatic:true,
    outputQty:plan.outputQty,allocatedQty:plan.allocatedQty,unallocatedQty:plan.unallocatedQty,
    orders:plan.orders,items:plan.items,unallocated:plan.unallocated};
  await tx.add("allocationVersions",version);
  await Promise.all(allocations.map(row=>tx.add("fifoAllocations",row)));
  await tx.put("settings",stamped({...state,activeVersion:id},state));
  await audit(tx,"Automatic FIFO matched",id,{reason,previousVersion:plan.baseVersion,allocatedQty:plan.allocatedQty,unallocatedQty:plan.unallocatedQty,changedConfirmedQty:plan.changedConfirmedQty??0});
  return version;
}
export function affectedAllocation(previous,next){
  const allocated=group(next,row=>key(row.itemId,row.outputId));
  const affected=[];
  for(const [id,rows] of group(previous,row=>key(row.itemId,row.outputId))){
    const qty=sum(rows)-sum(allocated.get(id)??[]);
    if(qty>0) affected.push({...rows[0],qty});
  }
  return affected;
}
class AllocationReview extends Error{
  constructor(message,approval){
    super(message);
    this.approval=approval;
  }
}
export async function reviewAllocationChange(attempt){
  let approval;
  while(true){
    try{return await attempt(approval);}
    catch(error){
      if(!(error instanceof AllocationReview)) throw error;
      if(!window.confirm(error.message)) return null;
      approval=error.approval;
    }
  }
}
export async function updateAllocation(tx,previousState,reason,approval,{skipCurrent=false}={}){
  const data=await fifoSnapshot(tx);
  const version=data.allocationVersions[0];
  if(skipCurrent&&version?.inputToken===stateOf(data).inputToken) return null;
  const plan=allocationPlan(data);
  if(skipCurrent&&!version&&!plan.orders.some(jo=>!jo.demo&&!jo.cancelledAt)&&!plan.outputQty) return null;
  const issuedItems=new Set(version?.issuedItems);
  // Legacy versions were recorded as confirmed. Carry that protection and the issued slices forward.
  const protectedRows=confirmed(data).map(row=>({...row,
    qty:!version?.automatic||issuedItems.has(row.itemId)?row.qty:row.protectedQty??0
  })).filter(row=>row.qty>0);
  const affected=affectedAllocation(protectedRows,plan.allocations);
  const requiredApproval=key(previousState.inputToken,previousState.activeVersion,[...issuedItems].sort());
  if(affected.length && approval!==requiredApproval){
    const orders=[...new Set(affected.map(row=>row.joNumber||row.joId))];
    const shown=orders.slice(0,4).join(", ")+(orders.length>4?" and "+(orders.length-4)+" more":"");
    throw new AllocationReview("This change would remove or reassign "+num(sum(affected))+
      " units from confirmed Welding matches for "+shown+". Prior versions and generated forms are kept. Continue?",requiredApproval);
  }
  const protectedBySource=group(protectedRows,row=>key(row.itemId,row.outputId));
  for(const row of plan.allocations){
    const protectedQty=sum(protectedBySource.get(key(row.itemId,row.outputId))??[]);
    if(protectedQty) row.protectedQty=Math.min(row.qty,protectedQty);
  }
  plan.changedConfirmedQty=sum(affected);
  return persistAllocation(tx,plan,reason);
}
async function refreshAllocation(approval){
  const version=await transaction([...fifoStores,"auditLogs"],"readwrite",async tx=>{
    const state=await tx.get("settings","state");
    return updateAllocation(tx,state,"Reconciling saved production",approval,{skipCurrent:true});
  });
  if(version) productionChanged();
  return version;
}
export async function reconcileSavedAllocation({reviewHistorical=false}={}){
  const needed=await transaction(["settings","allocationVersions","jobOrders","productionImports"],"readonly",async tx=>{
    const state=await tx.get("settings","state");
    if(!state.activeVersion) return !!(await tx.count("jobOrders")||await tx.count("productionImports"));
    const version=await tx.get("allocationVersions",state.activeVersion);
    return version?.inputToken!==state.inputToken;
  });
  if(!needed) return;
  if(reviewHistorical) return reviewAllocationChange(refreshAllocation);
  try{await refreshAllocation();}
  catch(error){if(!(error instanceof AllocationReview)) throw error;}
}
export function currentAllocationView(data){
  const state=stateOf(data);
  const allocations=confirmed(data);
  const allocatedByOutput=group(allocations,row=>row.outputId);
  const outputs=liveOutputs(data);
  const unallocated=outputs.map(row=>({...row,originalQty:row.qty,qty:row.qty-sum(allocatedByOutput.get(row.id)??[])})).filter(row=>row.qty>0);
  const version=data.allocationVersions.find(row=>row.id===state.activeVersion);
  return {orders:data.jobOrders,items:data.jobOrderItems.filter(row=>!row.retiredAt),allocations,unallocated,allocatedQty:sum(allocations),unallocatedQty:sum(unallocated),outputQty:sum(outputs),version,stale:!!version && version.inputToken!==state.inputToken};
}
export function itemAllocation(rows){
  const ordered=[...rows].sort((a,b)=>a.date.localeCompare(b.date)||(a.importSequence??0)-(b.importSequence??0)||
    (a.sheetIndex??0)-(b.sheetIndex??0)||a.rowNumber-b.rowNumber||a.operator.localeCompare(b.operator));
  const totals=[...group(ordered,row=>key(row.date,row.operator)).values()].map(entries=>({date:entries[0].date,operator:entries[0].operator,qty:sum(entries)}));
  return {qty:sum(totals),operators:[...new Set(totals.map(row=>row.operator))],first:totals[0]?.date??"",last:totals.at(-1)?.date??"",totals};
}

