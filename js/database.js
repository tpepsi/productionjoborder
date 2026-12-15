import { now, uid, normalize, integer, parseDate, sum, group } from "./utils.js";

export const DB_VERSION = 1;
export const stores = [
  "jobOrders","jobOrderItems","salesOrderReferences","productionOutputs","productionImports",
  "importExceptions","fifoAllocations","allocationVersions","products","productFamilies","components",
  "bomHeaders","bomItems","processes","processRouting","rawMaterialRecords","processRecords",
  "inspectionRecords","formSettings","generatedFormHistory","auditLogs","settings"
];
export const initialFamilies = ["Door Frame","Window Frame","Casement","Sliding","Corner","Fixed Glass","Grille Door","Special Profile Door Frame"];
export const initialProcesses = ["Roll Forming","Cutting Angle","Cutting Joint & Hole","Punching Hidden Hinges Hole","Spot Welding Hinges","Punching Lock & Screw Lock","Cutting","Punching","Laser Cutting","Laser Tube Cutting","Bending","Welding Combine","Welding","Grinding","Painting","Assembly","Final Inspection"];
export const defaults = {
  company:"JUN MANUFACTURING SDN. BHD.", system:"Production Job Order System", title:"Production Record",
  formNumber:"F 01-01", formRevision:"Rev. 04", paper:"A4 Portrait", font:"Times New Roman",
  fontSize:12, blankRows:3, defaultProcesses:[], dateFormat:"DD/MM/YYYY", backupDays:7,
  logo:"", backupAt:""
};
const indexes = {
  jobOrders:[["numberKey",true],["issueDate"],["sequence"]],
  jobOrderItems:[["joId"],["productKey"]],salesOrderReferences:[["itemId"],["joId"]],
  productionOutputs:[["batchId"],["date"],["productKey"],["operator"]],
  productionImports:[["hash",true],["status"]],importExceptions:[["batchId"]],
  fifoAllocations:[["versionId"],["joId"],["itemId"],["outputId"]],
  allocationVersions:[["createdAt"]],products:[["skuKey",true],["productKey"],["familyId"]],
  productFamilies:[["nameKey",true]],components:[["skuKey"]],
  bomHeaders:[["productId"],["revisionKey",true]],bomItems:[["bomId"],["componentId"]],
  processes:[["codeKey",true]],processRouting:[["productId",true],["familyId"]],
  rawMaterialRecords:[["joId"]],processRecords:[["joId"],["itemId"]],
  inspectionRecords:[["joId"],["itemId"]],formSettings:[["joId",true]],generatedFormHistory:[["joId"]],
  auditLogs:[["entityId"],["createdAt"]]
};
let opening;
function open(){
  if(!opening) opening=new Promise((resolve,reject)=>{
    const request=indexedDB.open("jun-production-job-orders",DB_VERSION);
    request.onupgradeneeded=event=>{
      const db=request.result;
      if(event.oldVersion < 1){
        for(const name of stores){
          const store=db.createObjectStore(name,{keyPath:"id"});
          for(const [field,unique=false] of indexes[name]??[]) store.createIndex(field,field,{unique});
        }
        const tx=request.transaction;
        const stamp=now();
        initialFamilies.forEach((name,i)=>tx.objectStore("productFamilies").put({id:"family-"+(i+1),name,nameKey:name.toUpperCase(),createdAt:stamp,updatedAt:stamp}));
        initialProcesses.forEach((name,i)=>{
          const code="P"+String(i+1).padStart(2,"0");
          tx.objectStore("processes").put({id:"process-"+(i+1),code,codeKey:code,name,active:true,createdAt:stamp,updatedAt:stamp});
        });
        tx.objectStore("settings").put({id:"config",...defaults,createdAt:stamp,updatedAt:stamp});
        tx.objectStore("settings").put({id:"state",inputToken:uid(),activeVersion:"",sequence:0,createdAt:stamp,updatedAt:stamp});
      }
    };
    request.onerror=()=>reject(request.error);
    request.onblocked=()=>reject(new Error("Close other JUN app tabs before upgrading the database."));
    request.onsuccess=()=>{
      request.result.onversionchange=()=>{request.result.close();opening=undefined;};
      resolve(request.result);
    };
  }).catch(error=>{opening=undefined;throw error;});
  return opening;
}
const result = request => new Promise((resolve,reject)=>{
  request.onsuccess=()=>resolve(request.result);
  request.onerror=()=>reject(request.error);
});
export async function transaction(names,mode,fn){
  const db=await open();
  const tx=db.transaction(names,mode);
  const completed=new Promise((resolve,reject)=>{
    tx.oncomplete=resolve;
    tx.onabort=()=>reject(tx.error??new Error("Database transaction was cancelled."));
    tx.onerror=()=>reject(tx.error??new Error("Database transaction failed."));
  });
  completed.catch(()=>{});
  const store=name=>tx.objectStore(name);
  const api={
    all:name=>result(store(name).getAll()),get:(name,id)=>result(store(name).get(id)),
    find:(name,index,value)=>result(store(name).index(index).get(value)),
    by:(name,index,value)=>result(store(name).index(index).getAll(value)),
    put:(name,data)=>result(store(name).put(data)),add:(name,data)=>result(store(name).add(data)),
    del:(name,id)=>result(store(name).delete(id)),clear:name=>result(store(name).clear()),
    count:name=>result(store(name).count())
  };
  try{
    const value=await fn(api);
    await completed;
    return value;
  }catch(error){
    try{ tx.abort(); }catch{}
    await completed.catch(()=>{});
    throw error;
  }
}
export const read = (...names)=>transaction(names,"readonly",async tx=>Object.fromEntries(await Promise.all(names.map(async name=>[name,await tx.all(name)]))));
export const get = (name,id)=>transaction([name],"readonly",tx=>tx.get(name,id));
export const config = async()=>({...defaults,...await get("settings","config")});
export const audit = (tx,action,entityId,detail={})=>tx.add("auditLogs",{id:uid(),action,entityId,detail,createdAt:now()});
export const stamped = (record,old={})=>({...record,createdAt:old.createdAt??now(),updatedAt:now()});
export const isMaterialUsageRecord = row=>row?.source==="material-usage";
export const stateOf = dataset => dataset.settings.find(row=>row.id==="state");
export const liveOutputs = dataset => {
  const batches = new Set(dataset.productionImports.filter(row=>row.status==="Imported").map(row=>row.id));
  return dataset.productionOutputs.filter(row=>batches.has(row.batchId));
};
export const confirmed = dataset => dataset.fifoAllocations.filter(row=>row.versionId===stateOf(dataset).activeVersion);
export async function changeInputs(tx,extra={}){
  const state=await tx.get("settings","state");
  const updated=stamped({...state,...extra,inputToken:uid()},state);
  await tx.put("settings",updated);
  return updated;
}
export const fifoStores=["jobOrders","jobOrderItems","productionOutputs","productionImports","fifoAllocations","allocationVersions","settings"];
export async function fifoSnapshot(tx){
  const [state,jobOrders,jobOrderItems,productionImports]=await Promise.all([
    tx.get("settings","state"),tx.all("jobOrders"),tx.all("jobOrderItems"),tx.all("productionImports")
  ]);
  const [outputs,allocations,version]=await Promise.all([
    Promise.all(productionImports.filter(row=>row.status==="Imported").map(row=>tx.by("productionOutputs","batchId",row.id))),
    state.activeVersion?tx.by("fifoAllocations","versionId",state.activeVersion):[],
    state.activeVersion?tx.get("allocationVersions",state.activeVersion):null
  ]);
  return {jobOrders,jobOrderItems,productionImports,productionOutputs:outputs.flat(),
    fifoAllocations:allocations,allocationVersions:version?[version]:[],settings:[state]};
}
export const readFifo=()=>transaction(fifoStores,"readonly",fifoSnapshot);
let productionChannel;
function updates(){
  if(typeof window!=="undefined"&&typeof BroadcastChannel==="function"){
    productionChannel??=new BroadcastChannel("jun-production-updates");
  }
  return productionChannel;
}
export const productionChanged=()=>updates()?.postMessage("production-updated");
export function watchProduction(refresh){
  updates()?.addEventListener("message",refresh);
  window.addEventListener("pageshow",event=>{if(event.persisted) refresh();});
  document.addEventListener("visibilitychange",()=>{if(!document.hidden) refresh();});
}
export function validateBackup(backup){
  if(backup?.format!=="JUN Job Order Backup" || backup.version!==DB_VERSION || !backup.data || typeof backup.data!=="object") throw new Error("Unsupported JUN backup format or schema version.");
  const data=backup.data;
  const ids={};
  for(const store of stores){
    const rows=data[store];
    if(!Array.isArray(rows) || rows.some(row=>!row || typeof row!=="object" || Array.isArray(row) || typeof row.id!=="string" || !row.id)) throw new Error("Invalid backup records in "+store+".");
    ids[store]=new Set(rows.map(row=>row.id));
    if(ids[store].size!==rows.length) throw new Error("Duplicate record IDs in "+store+".");
  }
  const links={
    jobOrderItems:{joId:"jobOrders",bomId:"bomHeaders"},salesOrderReferences:{joId:"jobOrders",itemId:"jobOrderItems"},
    productionOutputs:{batchId:"productionImports",resolvesExceptionId:"importExceptions"},importExceptions:{batchId:"productionImports",resolvedOutputId:"productionOutputs"},
    productionImports:{replacesId:"productionImports",replacedBy:"productionImports"},
    fifoAllocations:{versionId:"allocationVersions",joId:"jobOrders",itemId:"jobOrderItems",outputId:"productionOutputs"},
    products:{familyId:"productFamilies"},components:{productId:"products"},
    bomHeaders:{productId:"products",familyId:"productFamilies",sourceBomId:"bomHeaders"},bomItems:{bomId:"bomHeaders",componentId:"products",processId:"processes"},
    processRouting:{productId:"products",familyId:"productFamilies"},rawMaterialRecords:{joId:"jobOrders"},
    processRecords:{joId:"jobOrders",itemId:"jobOrderItems"},inspectionRecords:{joId:"jobOrders",itemId:"jobOrderItems"},
    formSettings:{joId:"jobOrders"},generatedFormHistory:{joId:"jobOrders",allocationVersion:"allocationVersions"}
  };
  for(const [store,fields] of Object.entries(links)){
    for(const row of data[store]){
      for(const [field,parent] of Object.entries(fields)){
        const optional=(store==="rawMaterialRecords" && isMaterialUsageRecord(row)) ||
          (["bomId","processId","allocationVersion","replacesId","replacedBy","sourceBomId","resolvesExceptionId","resolvedOutputId"].includes(field) && !(store==="bomItems" && field==="bomId"));
        if((row[field] || !optional) && !ids[parent].has(row[field])) throw new Error("Broken "+store+" relationship for "+field+".");
      }
    }
  }
  for(const store of Object.keys(indexes)){
    for(const [field,unique] of indexes[store]){
      if(!unique) continue;
      const values=data[store].filter(row=>row[field]!==undefined).map(row=>row[field]);
      if(new Set(values).size!==values.length) throw new Error("Duplicate "+field+" in "+store+".");
    }
  }
  const state=stateOf(data);
  const config=data.settings.find(row=>row.id==="config");
  if(!config || !state?.inputToken || !Number.isSafeInteger(state.sequence) || state.sequence<0 || (state.activeVersion && !ids.allocationVersions.has(state.activeVersion))) throw new Error("Backup settings or allocation version are invalid.");
  if((config.logo&&!/^data:image\/(?:png|jpeg);base64,[A-Za-z0-9+/=]+$/.test(config.logo)) ||
    !Array.isArray(config.defaultProcesses) || config.defaultProcesses.some(id=>!ids.processes.has(id)) ||
    !Number.isInteger(config.fontSize) || config.fontSize<9 || config.fontSize>20 ||
    !Number.isInteger(config.blankRows) || config.blankRows<0 || config.blankRows>50) throw new Error("Invalid form settings in backup.");
  const items=new Map(data.jobOrderItems.map(row=>[row.id,row]));
  const outputs=new Map(data.productionOutputs.map(row=>[row.id,row]));
  const orders=new Map(data.jobOrders.map(row=>[row.id,row]));
  const outputTotals=new Map();
  const itemTotals=new Map();
  const activeItems=group(data.jobOrderItems.filter(row=>!row.retiredAt),row=>row.joId);
  for(const jo of data.jobOrders){
    const active=activeItems.get(jo.id)??[];
    if(parseDate(jo.issueDate)!==jo.issueDate || !jo.issueDate || jo.plannedQty!==sum(active) || jo.sequence>state.sequence) throw new Error("Invalid Job Order values in backup.");
  }
  for(const item of items.values()){
    if(!integer(item.qty) || !item.productKey || item.productKey!==normalize(item.productCode)) throw new Error("Invalid Job Order item in backup.");
    if(item.bomId){
      const bom=data.bomHeaders.find(row=>row.id===item.bomId);
      if(bom.status!=="Approved" || normalize(bom.productCode)!==item.productKey) throw new Error("Invalid applied BOM revision in backup.");
    }
  }
  for(const output of outputs.values()){
    if(!integer(output.qty) || !output.productKey || output.productKey!==normalize(output.productCode) || !output.operator || !output.date || parseDate(output.date)!==output.date) throw new Error("Invalid welding output in backup.");
  }
  const activeOutputs=new Set(liveOutputs(data).map(row=>row.id));
  for(const allocation of data.fifoAllocations){
    const item=items.get(allocation.itemId);
    const output=outputs.get(allocation.outputId);
    if(!integer(allocation.qty) || item.joId!==allocation.joId || (allocation.productKey??item.productKey)!==output.productKey || allocation.date!==output.date || allocation.operator!==output.operator) throw new Error("Invalid FIFO allocation in backup.");
    const outputKey=JSON.stringify([allocation.versionId,output.id]);
    const itemKey=JSON.stringify([allocation.versionId,item.id]);
    outputTotals.set(outputKey,(outputTotals.get(outputKey)??0)+allocation.qty);
    itemTotals.set(itemKey,(itemTotals.get(itemKey)??0)+allocation.qty);
    if(outputTotals.get(outputKey)>output.qty || itemTotals.get(itemKey)>(allocation.plannedQty??item.qty)) throw new Error("FIFO quantities fail reconciliation in backup.");
    if(allocation.versionId===state.activeVersion && (!activeOutputs.has(output.id) || item.retiredAt || (!orders.get(item.joId).cancelledAt && itemTotals.get(itemKey)>item.qty))) throw new Error("Active FIFO has an inactive source or exceeds current demand.");
  }
  for(const row of [...data.salesOrderReferences,...data.processRecords,...data.inspectionRecords]){
    if(items.get(row.itemId).joId!==row.joId) throw new Error("An item is linked to the wrong Job Order.");
  }
  for(const row of data.processRouting){
    if(!Array.isArray(row.steps) || row.steps.some(step=>!ids.processes.has(step.processId))) throw new Error("A routing step refers to an unknown process.");
  }
  for(const row of data.allocationVersions){
    if(row.previousVersion && !ids.allocationVersions.has(row.previousVersion)) throw new Error("An allocation version refers to missing history.");
  }
  return data;
}

