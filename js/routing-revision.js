import {transaction, stamped, audit, productionChanged} from "./database.js";
import {uid, now, str, parseDate, errorIf} from "./utils.js";

export const routingStores=["products","processRouting"];

function processKind(name){
  const normalized=str(name).toLowerCase();
  if(normalized==="welding") return "welding";
  if(normalized==="final inspection") return "final";
  return "production";
}

export function routingStep(step,process){
  return {...step,processId:process?.id??"",name:process?.name??"",criteria:process?.criteria??"",kind:processKind(process?.name)};
}

function orderedSteps(steps){
  const used=new Set();
  return steps.map((step,index)=>{
    const candidate=step.recordId||step.processId||step.id;
    const recordId=used.has(candidate)?step.id:candidate;
    used.add(recordId);
    return {...step,recordId,sequence:index+1};
  });
}

export function routingRevisions(route){
  if(!route?.effectiveDate) return [];
  const {revision,revisionNo,effectiveDate,steps,revisedAt}=route;
  return [...(route.previousRevisions??[]),{revision,revisionNo,effectiveDate,steps,revisedAt}].reverse();
}

export async function saveRoutingRevision(draft){
  const effectiveDate=parseDate(draft.effectiveDate);
  errorIf(!effectiveDate||!draft.steps.length,"Enter an effective date and add at least one process step.");
  const saved=await transaction([...routingStores,"productFamilies","processes","auditLogs"],"readwrite",async tx=>{
    const product=await tx.get("products",draft.productId);
    errorIf(!product||!await tx.get("productFamilies",product.familyId),"This product or family is unavailable.");
    const old=await tx.find("processRouting","productId",draft.productId);
    errorIf((old?.revisionVersion??old?.updatedAt)!==(draft.revisionVersion??draft.updatedAt),"The routing changed. Reopen it before saving.");
    errorIf(old?.effectiveDate&&effectiveDate<old.effectiveDate,"The effective date cannot precede the latest saved routing revision.");
    const steps=[];
    for(const step of draft.steps){
      const process=step.processId&&await tx.get("processes",step.processId);
      errorIf(!process,"Select a valid process for each routing step.");
      steps.push(routingStep({id:step.id||uid(),component:step.component,remarks:step.remarks},process));
    }
    const revisionNo=(old?.revisionNo??-1)+1;
    const revision="Rev."+String(revisionNo).padStart(2,"0");
    const revisedAt=now(),revisionVersion=uid();
    const previousRevisions=routingRevisions(old).reverse();
    const saved=stamped({id:old?.id??uid(),productId:product.id,familyId:product.familyId,
      revision,revisionNo,effectiveDate,revisedAt,revisionVersion,steps:orderedSteps(steps),previousRevisions},old);
    await tx.put("processRouting",saved);
    await audit(tx,old?"Routing revised":"Routing created",saved.id,{before:old,after:saved});
    return saved;
  });
  productionChanged();
  return saved;
}

function snapshotOf(revision,route,source){
  return {revision:revision.revision,effectiveDate:revision.effectiveDate,steps:revision.steps,
    routingId:route.id,source,version:uid(),recordedAt:now()};
}

export async function releasedRouting(tx,item,issueDate){
  const products=(await tx.by("products","productKey",item.productKey)).filter(row=>row.active);
  if(products.length!==1) return undefined;
  const route=await tx.find("processRouting","productId",products[0].id);
  const revision=routingRevisions(route).find(row=>row.effectiveDate<=issueDate);
  return revision?snapshotOf(revision,route,"release"):undefined;
}

export async function saveItemRouting(jo,item,draft,reason){
  const revision=str(draft.revision),effectiveDate=parseDate(draft.effectiveDate);
  reason=str(reason);
  errorIf(!revision||!effectiveDate||!reason,"Enter the routing revision, effective date and reason.");
  const steps=draft.steps.map(step=>({...step,id:step.id||uid(),name:str(step.name),criteria:str(step.criteria)}));
  errorIf(steps.some(step=>!step.name),"Enter a name for every routing step.");
  const saved=await transaction(["jobOrders","jobOrderItems","auditLogs"],"readwrite",async tx=>{
    const live=await tx.get("jobOrders",jo.id),before=await tx.get("jobOrderItems",item.id);
    errorIf(!live||live.cancelledAt||live.revision!==jo.revision||!before||before.joId!==jo.id||before.retiredAt||
      before.routingSnapshot?.version!==item.routingSnapshot?.version,"The Job Order or its routing changed. Reopen it before saving.");
    const previous=before.routingSnapshot;
    const issueDate=parseDate(live.issueDate);
    errorIf(!previous&&(!issueDate||effectiveDate>issueDate),"A confirmed historical revision needs a valid Job Order issue date on or after its effective date.");
    const after={revision:previous?.revision??revision,effectiveDate:previous?.effectiveDate??effectiveDate,
      routingId:previous?.routingId??draft.routingId??"",source:previous?.source??"confirmed",
      steps:orderedSteps(steps.map(step=>({...step,kind:step.kind??processKind(step.name)}))),
      version:uid(),recordedAt:previous?.recordedAt??now(),...(previous?{amendedAt:now()}:{})};
    const updated=stamped({...live,revision:live.revision+1},live);
    await tx.put("jobOrders",updated);
    await tx.put("jobOrderItems",stamped({...before,routingSnapshot:after},before));
    await audit(tx,previous?"Job Order routing amended":"Historical Job Order routing confirmed",jo.id,
      {itemId:item.id,revision:updated.revision,reason,before:previous??null,after});
    return {jo:updated,snapshot:after};
  });
  productionChanged();
  return saved;
}

export const isWeldingProcess=process=>process.welding??processKind(process.name)==="welding";
export const isFinalProcess=process=>process.final??processKind(process.name)==="final";
export const requiresInspection=process=>isFinalProcess(process)||(process.routed&&Boolean(str(process.criteriaReference??process.criteria)));

// A form override is valid only for the product and routing revision it was edited against.
export function savedItemRoute(item,itemRoutes){
  const route=itemRoutes?.[item.id];
  if(route && route.version===(item.routingSnapshot?.version??"") && route.productKey===item.productKey) return route;
}

export function processesForItem(item,selection,mapping,itemRoutes){
  const override=savedItemRoute(item,itemRoutes);
  if(override){
    const selected=override.rows.filter(row=>row.selected);
    const welding=selected.find(isWeldingProcess);
    return selected.filter(row=>!isWeldingProcess(row)||row===welding);
  }
  if(item.routingSnapshot){
    let includedWelding=false;
    return item.routingSnapshot.steps.map(step=>{
      const kind=step.kind??processKind(step.name);
      const welding=kind==="welding"&&!includedWelding;
      if(welding) includedWelding=true;
      return {id:step.recordId??step.processId??step.id,name:step.name,criteria:step.criteria??"",routed:true,welding,final:kind==="final"};
    }).filter(process=>!isFinalProcess(process));
  }
  const welding=selection.find(isWeldingProcess);
  return selection.filter(process=>!isFinalProcess(process)&&(isWeldingProcess(process)?process===welding:mapping[process.id]?.includes(item.id)));
}
