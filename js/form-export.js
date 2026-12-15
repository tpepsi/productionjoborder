import {transaction, confirmed, stamped, audit, stateOf, watchProduction, isMaterialUsageRecord} from "./database.js";
import {reconcileSavedAllocation} from "./fifo-engine.js";
import {processesForItem, savedItemRoute, requiresInspection, isWeldingProcess, isFinalProcess} from "./routing-revision.js";
import {partLabels, controlItem, weldingDetails, buildFormModel, renderForm, createExcelForm, resolveLogo, itemHeading, formReference} from "./form-document.js";
import {categories, initialRoute, categoryRoute, addProcess, changeProcesses} from "./form-processes.js";
import {checkMissingRecords} from "./form-records.js";
import {esc, uid, key, str, normalize, sum, group, num, fmtDate, parseDate, inRange, orderStatus, card, table, button, actionId, field, selectField, idOptions, options, formData, errorIf, guarded, notify, busy, excelJS, sheetJS, xlsxType, download, fileName, now, today} from "./utils.js";

const formStores=["jobOrderItems","salesOrderReferences","products","processes","rawMaterialRecords","formSettings","processRecords","inspectionRecords"];
const liveStores=["jobOrders","settings","fifoAllocations","allocationVersions","generatedFormHistory"];
const masterStores=["products","processes"];
const actualFields=[["qty","Actual Qty","number","min=0 step=any"],["operator","Operator","text",""],["date","Actual Date","date",""],["result","Output OK/NG","text",""],["defect","Defect","text",""],["remarks","Remarks","textarea",""]];
const inspectionFields=[["reference","Acceptance criteria reference","text"],["result","Actual inspection result","text"],["release","Authorized release","text"],["date","Release date","date"]];
const persistedFields=snapshot=>({
  joId:snapshot.jo.id,selected:snapshot.selected,parts:snapshot.parts,selection:snapshot.selection,
  mapping:snapshot.mapping,custom:snapshot.custom,blankRows:snapshot.blankRows,includeMaster:snapshot.includeMaster,
  includeOrderDetails:snapshot.includeOrderDetails,itemRoutes:snapshot.itemRoutes??{},excludedMaterialIds:snapshot.excludedMaterialIds??[]
});
const activeProcesses=data=>data.processes.filter(row=>row.active).sort((a,b)=>a.code.localeCompare(b.code)).map(({id,name,criteria})=>({id,name,criteria}));
const formParts=()=>Object.keys(partLabels);
const batchSize=5;
const missingSummary=missing=>missing.slice(0,6).join(", ")+(missing.length>6?" and "+(missing.length-6)+" more":"");

const orderKey=value=>str(value).toUpperCase();
// Imported usage may have only the JO number and product code. Keep it separate from editable JO rows.
export async function usageByOrder(tx){
  const records=await tx.all("rawMaterialRecords");
  const usage=records.filter(row=>isMaterialUsageRecord(row)&&!row.removedAt)
    .map(({id,joId,joNumber,itemId,productCode,name,code,date})=>({id,joId,joNumber,itemId,productKey:normalize(productCode),name,code,date}));
  return group(usage,row=>orderKey(row.joNumber));
}
export function matchMaterials(usage,jo,items,selected){
  const included=items.filter(item=>selected.includes(item.id));
  return (usage.get(orderKey(jo.number))??[]).filter(row=>{
    if(row.joId&&row.joId!==jo.id) return false;
    if(!row.itemId&&!row.productKey) return true;
    return included.some(item=>(!row.itemId||item.id===row.itemId)&&(!row.productKey||item.productKey===row.productKey));
  }).map(({id,name,code,date})=>({id,name,code,date}));
}

export function savedFormInput(data,jo,cfg){
  const allItems=data.jobOrderItems.filter(row=>row.joId===jo.id&&!row.retiredAt).sort((a,b)=>a.position-b.position);
  const existing=data.formSettings.find(row=>row.joId===jo.id);
  const ids=new Set(allItems.map(row=>row.id));
  const custom=existing?.custom??[];
  const available=[...activeProcesses(data),...custom];
  const selection=existing?[...existing.selection]:cfg.defaultProcesses.map(id=>available.find(row=>row.id===id)).filter(row=>row&&!isFinalProcess(row));
  const mapping=existing?Object.fromEntries(Object.entries(existing.mapping).map(([id,values])=>[id,values.filter(value=>ids.has(value))])):
    Object.fromEntries(selection.map(row=>[row.id,[...ids]]));
  return {allItems,selected:existing?existing.selected.filter(id=>ids.has(id)):[...ids],parts:existing?[...existing.parts]:formParts(),
    custom,selection,mapping,blankRows:existing?.blankRows??cfg.blankRows,includeMaster:existing?.includeMaster??false,
    includeOrderDetails:existing?.includeOrderDetails??false,itemRoutes:existing?.itemRoutes??{},excludedMaterialIds:existing?.excludedMaterialIds??[],
    materials:data.rawMaterialRecords.filter(row=>row.joId===jo.id&&!isMaterialUsageRecord(row)).sort((a,b)=>a.position-b.position).map(row=>({...row})),
    manual:Object.fromEntries(data.processRecords.filter(row=>row.joId===jo.id).map(row=>[key(row.itemId,row.processId),{...row.values}])),
    inspections:Object.fromEntries(data.inspectionRecords.filter(row=>row.joId===jo.id).map(row=>[key(row.itemId,row.processId),{...row.values}])),
    expectedRevision:existing?.recordVersion??""};
}

async function readBatchForms(ids,cfg,state,allocations,usage){
  return transaction(["jobOrders","settings",...formStores],"readonly",async tx=>{
    const live=await tx.get("settings","state");
    errorIf(live.activeVersion!==state.activeVersion||live.inputToken!==state.inputToken,"Welding allocations changed. Run the batch export again.");
    const [products,processes]=await Promise.all([tx.all("products"),tx.all("processes")]);
    const related=formStores.filter(store=>!masterStores.includes(store));
    return Promise.all(ids.map(async id=>{
      const [jo,rows]=await Promise.all([tx.get("jobOrders",id),Promise.all(related.map(async store=>[store,await tx.by(store,"joId",id)]))]);
      errorIf(!jo,"A selected Job Order is unavailable. Run the batch export again.");
      const data={products,processes,...Object.fromEntries(rows)};
      const input=savedFormInput(data,jo,cfg);
      const selected=input.selected.length||input.parts.length===1&&input.parts.includes("raw")?input.selected:input.allItems.map(row=>row.id);
      return {...input,jo,selected,matchedMaterials:matchMaterials(usage,jo,input.allItems,selected),parts:input.parts.length?input.parts:formParts(),
        products,references:data.salesOrderReferences,allocations:allocations.get(id)??[],allocationVersion:state.activeVersion,inputToken:state.inputToken,cfg};
    }));
  });
}

export async function saveFormData(snapshot,expectedRevision){
  const {jo,materials,manual,inspections,allItems}=snapshot;
  return transaction(["jobOrders","jobOrderItems","formSettings","rawMaterialRecords","processRecords","inspectionRecords","auditLogs"],"readwrite",async tx=>{
    const current=await tx.get("jobOrders",jo.id);
    const previous=await tx.get("formSettings",jo.id);
    errorIf(current?.revision!==jo.revision || (previous?.recordVersion??"")!==expectedRevision,"The order or form settings changed in another tab. Reselect the Job Order and review the saved details.");
    const liveItems=await tx.by("jobOrderItems","joId",jo.id);
    const ids=new Set(liveItems.filter(row=>!row.retiredAt).map(row=>row.id));
    errorIf(snapshot.selected.some(id=>!ids.has(id)),"A selected Job Order item is no longer active.");
    const settings=stamped({id:jo.id,...persistedFields(snapshot),recordVersion:uid()},previous);
    await tx.put("formSettings",settings);
    const oldMaterials=(await tx.by("rawMaterialRecords","joId",jo.id)).filter(row=>!isMaterialUsageRecord(row));
    const materialIds=new Set(materials.map(row=>row.id));
    for(const old of oldMaterials) if(!materialIds.has(old.id)) await tx.del("rawMaterialRecords",old.id);
    for(const [position,row] of materials.entries()){
      const old=oldMaterials.find(item=>item.id===row.id);
      const saved=stamped({...row,joId:jo.id,position},old);
      if(old) await tx.put("rawMaterialRecords",saved);
      else await tx.add("rawMaterialRecords",saved);
    }
    const previousManual=await tx.by("processRecords","joId",jo.id);
    const previousInspections=await tx.by("inspectionRecords","joId",jo.id);
    for(const item of allItems.filter(row=>snapshot.selected.includes(row.id))){
      for(const process of processesForItem(item,snapshot.selection,snapshot.mapping,snapshot.itemRoutes)){
        const pair=key(item.id,process.id);
        const id=pair;
        const actual=manual[pair]??{};
        const existing=previousManual.find(row=>row.id===id);
        const verification=inspections[pair]??{};
        const priorVerification=previousInspections.find(row=>row.id===id);
        const common={id,joId:jo.id,itemId:item.id,processId:process.id,processName:process.originalName??process.name};
        if(manual[pair]&&JSON.stringify(actual)!==JSON.stringify(existing?.values)){
          if(actual.criteria!==undefined||Object.values(actual).some(value=>value!==""&&value!==null)) await tx.put("processRecords",stamped({...common,values:actual},existing));
          else if(existing) await tx.del("processRecords",id);
        }
        if(inspections[pair]&&JSON.stringify(verification)!==JSON.stringify(priorVerification?.values)){
          if(Object.values(verification).some(Boolean)) await tx.put("inspectionRecords",stamped({...common,values:verification},priorVerification));
          else if(priorVerification) await tx.del("inspectionRecords",id);
        }
      }
    }
    await audit(tx,"Job Order form settings and records saved",jo.id,{previous,oldMaterials,previousManual,previousInspections,settings,materials});
    return settings;
  });
}

export async function mount(root,cfg){
  await reconcileSavedAllocation({reviewHistorical:true});
  let data;
  let jo=null,allItems=[],selected=[],parts=[],selection=[],mapping={},custom=[],materials=[],manual={},inspections={},itemRoutes={};
  let editingItem,excludedMaterialIds=[];
  const dirtyRoutes=new Set();
  let expectedRevision="",blankRows=cfg.blankRows,includeMaster=false,includeOrderDetails=false,loadRequest=0;
  let exporting=false;
  const selectedOrders=new Set();
  const catalog=()=>[...activeProcesses(data),...custom,...selection];
  const matchedMaterials=()=>matchMaterials(data.usage,jo,allItems,selected);
  const routeFor=item=>savedItemRoute(item,itemRoutes)??initialRoute(item,selection,mapping,catalog(),manual);
  function editRoute(){
    const route=routeFor(editingItem);
    dirtyRoutes.add(editingItem.id);
    itemRoutes[editingItem.id]=route;
    return route;
  }
  function processSources(){
    const records=[...data.processRecords,...data.inspectionRecords].filter(row=>row.itemId===editingItem.id);
    return [...processesForItem(editingItem,selection,mapping),
      ...records.map(row=>({id:row.processId,name:row.processName})),...catalog(),...routeFor(editingItem).rows];
  }
  function applyCategory(category){
    if(!category) return;
    const warnings=[];
    if(dirtyRoutes.has(editingItem.id)) warnings.push("This will replace unsaved process adjustments.");
    if(editingItem.routingSnapshot) warnings.push("This overrides the approved routing for this form only. The routing snapshot stays unchanged.");
    if(warnings.length&&!confirm([...warnings,"Apply "+category+" to "+itemHeading(editingItem)+"?"].join("\n\n"))) return;
    itemRoutes[editingItem.id]=categoryRoute(routeFor(editingItem),category,processSources());
    dirtyRoutes.delete(editingItem.id);
  }
  root.innerHTML='<div id="form-config"></div><details id="batch-export" class="card"><summary>Batch Job Order Export</summary>'+
    '<p class="muted">Batch exports use saved form settings and records.</p><form id="batch-filters" class="grid">'+
    field("Start Issue Date","start","","date")+field("End Issue Date","end","","date")+field("Job Order No.","search")+
    selectField("Status","status",options(["Pending welding","Welding in progress","Welding Completed","Cancelled"],"","All statuses"))+'</form>'+
    '<label class="checkbox"><input type="checkbox" id="batch-select-all">Select All Matching Job Orders</label><div id="batch-orders"></div>'+
    '<div class="actions">'+button("Export Selected JOs","batch-selected")+button("Export All Job Orders","batch-all")+
    button("Export Filtered Job Orders","batch-filtered")+'<span id="batch-count" class="muted"></span></div></details><div id="preview" hidden></div>';
  const editor=root.querySelector("#form-config"), preview=root.querySelector("#preview");
  const batch=root.querySelector("#batch-export"),batchFilter=batch.querySelector("form"),selectAll=batch.querySelector("#batch-select-all");
  const logoPreview=cfg.logo||"./assets/logo.png";
  async function readLive(id,includeForm=false){
    return transaction(includeForm?[...liveStores,...formStores]:[...liveStores,"rawMaterialRecords"],"readonly",async tx=>{
      const state=await tx.get("settings","state");
      const [jobOrders,fifoAllocations,version,generatedFormHistory,usage,records]=await Promise.all([
        tx.all("jobOrders"),state.activeVersion?tx.by("fifoAllocations","versionId",state.activeVersion):[],
        state.activeVersion?tx.get("allocationVersions",state.activeVersion):null,
        id?tx.by("generatedFormHistory","joId",id):[],
        id?usageByOrder(tx):new Map(),
        includeForm&&id?Promise.all(formStores.map(async store=>[store,await (masterStores.includes(store)?tx.all(store):tx.by(store,"joId",id))])):[]
      ]);
      return {...Object.fromEntries(records),jobOrders,fifoAllocations,allocationVersions:version?[version]:[],generatedFormHistory,usage,settings:[state]};
    });
  }
  async function load(id){
    const request=++loadRequest;
    editor.setAttribute("aria-busy","true");
    let fresh;
    try{fresh=await readLive(id,true);}
    finally{if(request===loadRequest) editor.setAttribute("aria-busy","false");}
    if(request!==loadRequest) return;
    data=fresh;
    jo=data.jobOrders.find(row=>row.id===id)??null;
    preview.hidden=true;
    renderBatch();
    if(!jo){render(true);return;}
    ({allItems,selected,parts,selection,mapping,custom,materials,excludedMaterialIds,manual,inspections,itemRoutes,blankRows,includeMaster,includeOrderDetails,expectedRevision}=savedFormInput(data,jo,cfg));
    dirtyRoutes.clear();
    editingItem=null;
    render(true);
  }
  const sortedOrders=()=>[...data.jobOrders].sort((a,b)=>str(b.issueDate).localeCompare(str(a.issueDate))||b.sequence-a.sequence);
  function batchRows(){
    const {start,end,search,status}=formData(batchFilter);
    const matches=group(confirmed(data),row=>row.joId);
    return sortedOrders().map(row=>({...row,status:orderStatus(row,sum(matches.get(row.id)??[]))})).filter(row=>
      ((!start&&!end)||inRange(row.issueDate,start,end))&&str(row.number).toLowerCase().includes(str(search).toLowerCase())&&(!status||row.status===status));
  }
  function updateBatchSelection(rows){
    const checked=rows.filter(row=>selectedOrders.has(row.id)).length;
    selectAll.disabled=!rows.length;
    selectAll.checked=checked>0&&checked===rows.length;
    selectAll.indeterminate=checked>0&&checked<rows.length;
    batch.querySelector('#batch-count').textContent=selectedOrders.size+" selected";
    batch.querySelector('[data-action="batch-selected"]').disabled=!selectedOrders.size;
    batch.querySelector('[data-action="batch-all"]').disabled=!data.jobOrders.length;
    batch.querySelector('[data-action="batch-filtered"]').disabled=!rows.length;
  }
  function renderBatch(){
    const ids=new Set(data.jobOrders.map(row=>row.id));
    for(const id of selectedOrders) if(!ids.has(id)) selectedOrders.delete(id);
    const rows=batchRows();
    batch.querySelector("#batch-orders").innerHTML=table(["Select","Job Order No.","Issue Date","Status"],rows.map(row=>[
      '<input type="checkbox" aria-label="Select '+esc(row.number||"Job Order without a number")+'" data-batch-jo="'+esc(row.id)+'" '+(selectedOrders.has(row.id)?"checked":"")+'>',
      esc((row.number||"Missing Job Order No.")+(row.demo?" · DEMO":"")),esc(fmtDate(parseDate(row.issueDate))),esc(row.status)
    ]),"No Job Orders match these filters.","table-scroll");
    updateBatchSelection(rows);
  }
  batchFilter.oninput=()=>renderBatch();
  batchFilter.onsubmit=event=>event.preventDefault();
  function snapshot(){
    const materialRows=materials.filter(row=>str(row.name)||str(row.code)||row.date);
    errorIf(materialRows.some(row=>row.date&&!parseDate(row.date)),"Enter valid raw material received dates.");
    for(const item of allItems){
      const route=savedItemRoute(item,itemRoutes);
      errorIf(route?.rows.some(row=>!str(row.name)),"Enter a name for every process on "+itemHeading(item)+".");
    }
    for(const item of allItems.filter(row=>selected.includes(row.id))){
      for(const process of processesForItem(item,selection,mapping,itemRoutes)){
        const pair=key(item.id,process.id),row=manual[pair]??{},inspection=inspections[pair]??{};
        errorIf(row.qty!==""&&row.qty!==undefined&&row.qty!==null&&(!Number.isFinite(Number(row.qty))||Number(row.qty)<0),"Actual Qty must be a nonnegative number.");
        errorIf((row.date&&!parseDate(row.date))||(inspection.date&&!parseDate(inspection.date)),"Enter valid actual production and release dates.");
      }
    }
    errorIf(!Number.isInteger(blankRows)||blankRows<0||blankRows>50,"Enter 0 to 50 raw material handwriting rows.");
    const state=stateOf(data);
    return {jo,allItems,selected,parts,selection,mapping,custom,itemRoutes,manual,inspections,materials:materialRows,matchedMaterials:matchedMaterials(),excludedMaterialIds,blankRows,includeMaster,includeOrderDetails,
      products:data.products,references:data.salesOrderReferences.filter(row=>row.joId===jo.id),
      allocations:confirmed(data).filter(row=>row.joId===jo.id),allocationVersion:state.activeVersion,inputToken:state.inputToken,cfg};
  }
  function validatePreview(snap){
    errorIf(!snap.parts.length,"Select at least one form part.");
    errorIf((snap.parts.includes("info")||snap.parts.includes("process"))&&snap.allItems.length&&!snap.selected.length,"Select at least one Job Order item.");
  }
  function setPreview(model,logo=logoPreview){
    preview.innerHTML=renderForm(model,logo);preview.hidden=false;
  }
  const staleAllocation=()=>data.allocationVersions.length>0&&data.allocationVersions[0].inputToken!==stateOf(data).inputToken;
  const allocationsByItem=()=>group(confirmed(data).filter(row=>row.joId===jo.id),row=>row.itemId);
  function refreshReminder(){
    const target=editor.querySelector("#record-reminder");
    if(!target) return;
    const issues=checkMissingRecords({jo,allItems,materials,matchedMaterials:matchedMaterials(),manual,inspections,selection,mapping,itemRoutes,allocations:confirmed(data).filter(row=>row.joId===jo.id)});
    const open=target.querySelector("details")?.open;
    target.innerHTML=issues.records.length?'<details '+(open?"open":"")+(issues.working?' class="notice warn"':"")+'> <summary>'+
      esc(issues.missing.length?"Missing Records: "+missingSummary(issues.missing):issues.working?"Incomplete working record":"Record status")+
      '</summary>'+table(["Record","Item","Status"],issues.records.map(row=>[esc(row.type+" · "+row.name),esc(row.item),esc(row.status)]))+'</details>':"";
  }
  const suggestedText=qty=>qty?"Suggested from FIFO Welding: "+num(qty)+" pcs (finished-product equivalent)":"";
  function weldingPreview(openPanels){
    const byItem=allocationsByItem();
    const rows=allItems.map(item=>{
      const details=weldingDetails(byItem.get(item.id)??[],jo.issueDate);
      const panel="welding-"+item.id;
      const dates=details.remarks?'<details data-panel="'+esc(panel)+'" '+(openPanels.has(panel)?"open":"")+'><summary>'+
        esc(details.date)+'</summary>'+esc(details.remarks).replaceAll("\n","<br>")+'</details>':"";
      return [esc(item.productCode),num(item.qty),num(details.qty),num(Math.max(0,item.qty-details.qty)),
        esc(details.operator),dates];
    });
    const productKeys=new Set(allItems.map(item=>item.productKey));
    const excess=(data.allocationVersions[0]?.unallocated??[]).filter(row=>productKeys.has(row.productKey));
    return (staleAllocation()?'<p class="notice warn">This preview shows the last saved matches. Review the change to confirmed matches before exporting current Welding figures.</p>':"")+
      table(["Product Code","JO Qty","Matched Qty","Balance Qty","Operator","Date"],rows,"No Job Order items.","table-scroll")+
      (excess.length?'<p class="muted">'+num(sum(excess))+' units of unallocated Welding output for these product codes.</p>':"");
  }
  const checked=value=>value?"checked":"";
  function processEditor(chosen){
    const route=routeFor(editingItem);
    const locked=editingItem.routingSnapshot&&!savedItemRoute(editingItem,itemRoutes);
    const {category,rows}=route;
    const scope=chosen.length>1?selectField("Job Order item","process-item",optionsForItems()):"";
    function optionsForItems(){
      return chosen.map(item=>'<option value="'+esc(item.id)+'" '+(item===editingItem?"selected":"")+'>'+esc(itemHeading(item))+'</option>').join("");
    }
    const categoryPicker='<div class="actions">'+scope+
      selectField("Process Category","process-category",options(categories,category,locked?"Approved routing":"Choose a category"))+
      (category?button("Reset to Default Category","reset-category"):"")+
      (editingItem.routingSnapshot?button(locked?"Customize for this form":"Use approved routing",locked?"customize-route":"restore-route"):"")+'</div>';
    const actions=locked?'<p class="muted">Using approved routing. Changes here apply only to this item’s form.</p>':
      '<div class="actions">'+button("Select All","all-processes")+button("Clear Selection","clear-processes")+
      field("Process name","custom-process","","text","maxlength=80")+button("Add Process","custom")+'</div>';
    return categoryPicker+'<h3>Process Selection</h3>'+actions+
      table(["Select","Process","Control Item","Actions"],rows.map((row,i)=>{
        const id=esc(row.id),attrs=actionId(row.id);
        return [
          '<input type="checkbox" aria-label="Select process '+(i+1)+'" data-process="'+id+'" '+checked(row.selected)+(locked?" disabled":"")+'>',
          locked?esc(row.name):'<input aria-label="Process name '+(i+1)+'" data-process-name="'+id+'" value="'+esc(row.name)+'">',
          locked?esc(row.criteria):'<textarea aria-label="Control Item '+(i+1)+'" rows="2" data-control-item="'+id+'">'+esc(row.criteria)+'</textarea>',
          locked?"":'<div class="actions">'+button("Up","process-up","mini bare",attrs+(i===0?" disabled":""))+
            button("Down","process-down","mini bare",attrs+(i===rows.length-1?" disabled":""))+
            button("Remove","remove-process","mini danger",attrs)+'</div>'
        ];
      }),"Choose a category or add a process.");
  }
  const materialCheckbox=row=>'<input type="checkbox" aria-label="Include '+esc(row.name||"raw material")+' in export" data-include-material="'+esc(row.id)+'" '+checked(!excludedMaterialIds.includes(row.id))+'>';
  function usageTable(){
    const rows=matchedMaterials();
    return rows.length?'<p class="muted">Matched from Raw Material Usage</p>'+
      table(["Select","Raw Material","Code","Date Received"],rows.map(row=>[materialCheckbox(row),esc(row.name),esc(row.code),esc(fmtDate(row.date))])):"";
  }
  const openDetails=()=>new Set([...editor.querySelectorAll("details[data-panel][open]")].map(node=>node.dataset.panel));
  function render(resetPanels=false){
    if(preview.dataset.mode==="current") preview.hidden=true;
    const openPanels=resetPanels?new Set():openDetails();
    const panel=(id,label,body,classes="")=>'<details class="'+classes+'" data-panel="'+esc(id)+'" '+(openPanels.has(id)?"open":"")+
      '><summary>'+esc(label)+'</summary>'+body+'</details>';
    const orderList=sortedOrders();
    const picker=card("Select Job Order",selectField("Job Order","order",idOptions(orderList,row=>(row.number||"Missing Job Order No.")+" · "+fmtDate(parseDate(row.issueDate))+(row.demo?" · DEMO":"")+(row.cancelledAt?" · Cancelled":""),jo?.id,"Choose a saved Job Order")));
    if(!jo){editor.innerHTML=picker;return;}
    const opts=card("Item Selection",'<div class="actions">'+button("Select All","all-items")+button("Clear Selection","clear-items")+'<strong>'+selected.length+' selected · '+num(sum(allItems.filter(row=>selected.includes(row.id))))+' pcs</strong></div><div class="grid">'+
      allItems.map(row=>'<label class="checkbox"><input type="checkbox" data-item="'+esc(row.id)+'" '+checked(selected.includes(row.id))+'>'+esc(itemHeading(row))+' · '+num(row.qty)+' pcs</label>').join("")+'</div>')+
      card("Form Parts Selection",'<div class="actions">'+Object.entries(partLabels).map(([id,label])=>'<label class="checkbox"><input type="checkbox" data-part="'+id+'" '+checked(parts.includes(id))+'>'+esc(label)+'</label>').join("")+'</div>'+
      panel("document","Optional document details",'<div class="grid">'+
        '<label class="checkbox"><input type="checkbox" id="include-order-details" '+checked(includeOrderDetails)+'>Include order category, customer / SO, target date and remarks</label>'+
        '<label class="checkbox"><input type="checkbox" id="include-master" '+checked(includeMaster)+'>Include drawing and material master details</label></div>'));
    const chosen=allItems.filter(item=>selected.includes(item.id));
    if(!chosen.includes(editingItem)) editingItem=chosen[0];
    const routingInfo=table(["Item","Routing Revision","Effective Date","Process Sequence"],chosen.map(item=>{
      const route=item.routingSnapshot;
      return [esc(itemHeading(item)),esc(route?.revision??"Awaiting confirmation"),esc(fmtDate(route?.effectiveDate)),
        esc(route?.steps.map(step=>step.name).join(" → "))];
    }),"Select a Job Order item.");
    const processChooser=card("Production processes",routingInfo+'<p><a href="./job-order.html?routing='+encodeURIComponent(jo.id)+'">View or confirm JO routing</a></p>'+
      (editingItem?processEditor(chosen):""));
    const materialCard=card("Raw Material Information",'<div class="actions">'+button("Select All","all-materials")+button("Clear Selection","clear-materials")+'</div>'+
      '<div id="matched-materials">'+usageTable()+'</div>'+table(["Select","Raw Material","Code","Date Received","Actions"],materials.map((row,i)=>[
      materialCheckbox(row),
      '<input aria-label="Raw Material '+(i+1)+'" data-material="'+i+'" data-value="name" value="'+esc(row.name)+'">',
      '<input aria-label="Material Code '+(i+1)+'" data-material="'+i+'" data-value="code" value="'+esc(row.code)+'">',
      '<input aria-label="Date Received '+(i+1)+'" type="date" data-material="'+i+'" data-value="date" value="'+esc(row.date)+'">',
      button("Remove Raw Material","remove-material","mini danger",actionId(i))
    ]),"No manual raw material entries.")+'<div class="actions">'+button("Add Raw Material","add-material")+field("Blank rows for handwriting","blankRows",blankRows,"number","min=0 max=50 step=1")+'</div>');
    const matches=allocationsByItem();
    const actualCard=panel("actual","Manual process and inspection records",
      allItems.filter(row=>selected.includes(row.id)).map(item=>{
        const applicable=processesForItem(item,selection,mapping,itemRoutes);
        return applicable.length?panel("actual-"+item.id,itemHeading(item),
          applicable.map(process=>{
            const pair=key(item.id,process.id),actual=manual[pair]??{},verification=inspections[pair]??{};
            const welding=isWeldingProcess(process);
            const controls=(welding?actualFields.filter(([f])=>["result","defect"].includes(f)):actualFields).map(([name,label,type,attrs])=>{
              const meta='data-actual="'+esc(pair)+'" data-value="'+name+'"';
              const value=actual[name];
              const suggestion=name==="qty"?'<small class="muted" data-suggested-item="'+esc(item.id)+'">'+esc(suggestedText(sum(matches.get(item.id)??[])))+'</small>':"";
              return '<label class="field">'+esc(label)+(type==="textarea"?'<textarea '+meta+'>'+esc(value)+'</textarea>':'<input '+meta+' type="'+type+'" value="'+esc(value)+'" '+attrs+'>')+suggestion+'</label>';
            }).join("");
            const inspection=requiresInspection(process)||inspections[pair]?'<div class="grid">'+(isFinalProcess(process)?inspectionFields:inspectionFields.slice(0,2)).map(([name,label,type])=>'<label class="field">'+esc(label)+'<input data-inspection="'+esc(pair)+'" data-value="'+name+'" type="'+type+'" value="'+esc(verification[name])+'"></label>').join("")+'</div>':"";
            return '<div class="card"><h3 data-record-name="'+esc(pair)+'">'+esc(process.name)+'</h3><p class="muted">Control Item <span data-record-control="'+esc(pair)+'">'+esc(controlItem(process,actual))+'</span></p>'+
              '<div class="grid">'+controls+'</div>'+inspection+'</div>';
          }).join("")):"";
      }).join("")||'<p class="empty">No applicable process records for the selected items.</p>',"card");
    const history=data.generatedFormHistory.filter(row=>row.joId===jo.id).sort((a,b)=>b.createdAt.localeCompare(a.createdAt));
    const historyCard=panel("history","Generated Form History",'<div id="form-history">'+historyTable(history)+'</div>',"card");
    const matchingCard=card("Welding Matching Preview",'<div id="welding-matching">'+weldingPreview(openPanels)+'</div>');
    editor.innerHTML=picker+opts+materialCard+processChooser+matchingCard+actualCard+'<div id="record-reminder"></div>'+
      '<div class="actions">'+button("Preview Form","preview","secondary")+button("Export Current JO","export","primary")+
      button("Print Form","print","secondary")+button("Save Form Settings","save","secondary")+'</div>'+historyCard;
    refreshReminder();
  }
  function historyTable(rows){
    return table(["Generated","Format","Reference","JO Revision","Saved Form"],rows.map(row=>[
      esc(fmtDate(row.createdAt)+" "+row.createdAt.slice(11,16)+" UTC"),esc(row.format),esc(formReference(row.model.cfg).filter(Boolean).join(" ")),
      esc(row.model.jo.revision),
      '<div class="actions">'+button("Preview Saved Form","preview-saved","mini secondary",actionId(row.id))+
      button("Export Saved Excel","export-saved","mini bare",actionId(row.id))+'</div>'+
      (row.allocationVersion?'<details><summary>Allocation version</summary>'+esc(row.allocationVersion)+'</details>':"")
    ]),"No forms generated for this order.");
  }
  async function refreshLive(){
    const id=jo?.id,request=loadRequest;
    const fresh=await readLive(id);
    if(request!==loadRequest||id!==jo?.id||editor.getAttribute("aria-busy")==="true") return;
    const newest=stateOf(fresh),previous=stateOf(data);
    const usageChanged=jo&&JSON.stringify(data.usage.get(orderKey(jo.number)))!==JSON.stringify(fresh.usage.get(orderKey(jo.number)));
    data={...data,...fresh};
    renderBatch();
    if(!jo){render();return;}
    editor.querySelector("#welding-matching").innerHTML=weldingPreview(openDetails());
    editor.querySelector("#matched-materials").innerHTML=usageTable();
    const matches=allocationsByItem();
    for(const hint of editor.querySelectorAll("[data-suggested-item]")){
      hint.textContent=suggestedText(sum(matches.get(hint.dataset.suggestedItem)??[]));
    }
    refreshReminder();
    const history=editor.querySelector("#form-history");
    if(history) history.innerHTML=historyTable([...data.generatedFormHistory].sort((a,b)=>b.createdAt.localeCompare(a.createdAt)));
    if((usageChanged||newest.activeVersion!==previous.activeVersion||newest.inputToken!==previous.inputToken)&&preview.dataset.mode==="current") preview.hidden=true;
  }
  function toggle(array,id,on){return on?[...new Set([...array,id])]:array.filter(value=>value!==id);}
  root.oninput=event=>{
    const e=event.target,{material,actual,inspection,value,processName,controlItem}=e.dataset;
    if(processName||controlItem){
      const row=editRoute().rows.find(row=>row.id===(processName||controlItem));
      row[processName?"name":"criteria"]=e.value;
      const attr=processName?"data-record-name":"data-record-control";
      const heading=editor.querySelector('['+attr+'="'+CSS.escape(key(editingItem.id,row.id))+'"]');
      if(heading) heading.textContent=e.value;
      if(preview.dataset.mode==="current") preview.hidden=true;
      refreshReminder();
      return;
    }
    if((e.name==="blankRows"||material!==undefined||actual||inspection)&&preview.dataset.mode==="current") preview.hidden=true;
    if(e.name==="blankRows") blankRows=e.value===""?NaN:Number(e.value);
    if(material!==undefined) materials[Number(material)][value]=e.value;
    if(actual) (manual[actual]??={})[value]=e.value;
    if(inspection) (inspections[inspection]??={})[value]=e.value;
    if(material!==undefined||actual||inspection) refreshReminder();
  };
  root.onchange=guarded(async event=>{
    const element=event.target,{item,part,process,includeMaterial}=element.dataset;
    if(element===selectAll){
      const rows=batchRows();
      for(const row of rows){
        if(element.checked) selectedOrders.add(row.id);
        else selectedOrders.delete(row.id);
      }
      renderBatch();return;
    }
    if(element.dataset.batchJo){
      if(element.checked) selectedOrders.add(element.dataset.batchJo);
      else selectedOrders.delete(element.dataset.batchJo);
      updateBatchSelection(batchRows());return;
    }
    if(element.name==="order"){await load(element.value);return;}
    if(includeMaterial){
      excludedMaterialIds=toggle(excludedMaterialIds,includeMaterial,!element.checked);
      if(preview.dataset.mode==="current") preview.hidden=true;
      return;
    }
    if(element.id==="include-master"||element.id==="include-order-details"){
      if(element.id==="include-master") includeMaster=element.checked;
      else includeOrderDetails=element.checked;
      if(preview.dataset.mode==="current") preview.hidden=true;
      return;
    }
    if(item) selected=toggle(selected,item,element.checked);
    else if(part) parts=toggle(parts,part,element.checked);
    else if(element.name==="process-item") editingItem=allItems.find(row=>row.id===element.value);
    else if(element.name==="process-category") applyCategory(element.value);
    else if(process) editRoute().rows.find(row=>row.id===process).selected=element.checked;
    else return;
    render();
  });
  function generationEntry(model,snap){
    return {model,inputToken:snap.inputToken,allocationVersion:snap.allocationVersion,settings:persistedFields(snap),expectedRevision:snap.expectedRevision};
  }
  async function recordGenerations(format,entries){
    const issuedItems=entries.flatMap(({model})=>model.parts.includes("process")?model.items.filter(item=>item.processes.some(row=>row.isWelding&&row.qty>0)).map(item=>item.id):[]);
    await transaction(["jobOrders","settings","formSettings","allocationVersions","generatedFormHistory","auditLogs"],"readwrite",async tx=>{
      const state=await tx.get("settings","state");
      for(const entry of entries){
        const jo=entry.model.jo;
        const live=await tx.get("jobOrders",jo.id);
        const saved=entry.expectedRevision===undefined?undefined:await tx.get("formSettings",jo.id);
        errorIf(live?.revision!==jo.revision||state.activeVersion!==entry.allocationVersion||state.inputToken!==entry.inputToken||
          (entry.expectedRevision!==undefined&&(saved?.recordVersion??"")!==entry.expectedRevision),
          "The Job Order, form settings or allocations changed during generation. Review the updated records and generate the form again.");
      }
      if(issuedItems.length){
        const version=await tx.get("allocationVersions",state.activeVersion);
        const previous=version.issuedItems??[];
        const protectedItems=[...new Set([...previous,...issuedItems])];
        if(protectedItems.length>previous.length){
          await tx.put("allocationVersions",{...version,issuedItems:protectedItems});
        }
      }
      for(const {model,settings} of entries){
        const id=uid(),jo=model.jo;
        await tx.add("generatedFormHistory",{id,joId:jo.id,format,createdAt:now(),allocationVersion:state.activeVersion,model,logo:cfg.logo,settings});
        await audit(tx,"Job Order form generated",jo.id,{formId:id,format,allocationVersion:state.activeVersion,revision:jo.revision});
      }
    });
    await refreshLive();
  }
  async function runExcel(fn){
    if(exporting) return;
    exporting=true;
    try{
      if(navigator.locks){
        await navigator.locks.request("jun-job-order-excel",{ifAvailable:true},async lock=>{
          errorIf(!lock,"A Job Order Excel export is already running in another tab.");
          await fn();
        });
      }else await fn();
    }finally{exporting=false;}
  }
  async function currentForm(action){
    const request=loadRequest;
    await refreshLive();
    if(request!==loadRequest) return;
    if(parts.includes("process")&&staleAllocation()){
      await reconcileSavedAllocation({reviewHistorical:true});
      await refreshLive();
      if(request!==loadRequest||staleAllocation()) return;
    }
    errorIf(data.jobOrders.find(row=>row.id===jo.id)?.revision!==jo.revision,"The Job Order changed. Reselect it before issuing the form.");
    const snap=snapshot();validatePreview(snap);
    const issues=checkMissingRecords(snap);
    if(action!=="preview"&&issues.working&&!confirm((issues.missing.length?"Missing Records: "+missingSummary(issues.missing)+".\n\n":"")+
      "Continue with an incomplete working record?")) return;
    const model=buildFormModel({...snap,working:issues.working});
    preview.dataset.mode="current";
    if(action==="preview"){setPreview(model);preview.scrollIntoView({block:"start",behavior:"smooth"});return;}
    if(action==="print"){
      await recordGenerations("Print preview",[generationEntry(model,snap)]);
      setPreview(model);
      const pageStyle=document.createElement("style");
      pageStyle.textContent="@page{size:"+(cfg.paper==="Letter Portrait"?"letter":"A4")+" portrait;margin:11mm}";
      document.head.append(pageStyle);
      try{window.print();}finally{pageStyle.remove();}
      return;
    }
    await busy("Generating formatted Job Order workbook…",async()=>{
      const Excel=await excelJS();
      let logo;
      try{logo=await resolveLogo(cfg);}catch{notify("Company logo unavailable. The workbook will be generated without it.",true);}
      const buffer=await createExcelForm(Excel,model,logo).xlsx.writeBuffer();
      await recordGenerations("Excel",[generationEntry(model,snap)]);
      download(buffer,"Job-Order-"+fileName(snap.jo.number||snap.jo.id)+".xlsx",xlsxType);
      if(logo) notify("Job Order workbook exported.");
    });
  }
  async function exportBatch(action){
    await refreshLive();
    if(staleAllocation()){
      await reconcileSavedAllocation({reviewHistorical:true});
      await refreshLive();
      if(staleAllocation()) return;
    }
    const rows=action==="batch-filtered"?batchRows():sortedOrders().filter(row=>action==="batch-all"||selectedOrders.has(row.id));
    errorIf(!rows.length,"Choose at least one Job Order to export.");
    errorIf(rows.length>65535,"Too many Job Orders for one ZIP. Export filtered groups.");
    const ids=rows.map(row=>row.id),state=stateOf(data),allocations=group(confirmed(data),row=>row.joId),asOf=today();
    const planning=new Map(),warnings=[];
    const usage=await transaction(["rawMaterialRecords"],"readonly",usageByOrder);
    const progress=message=>document.querySelector("#busy span").textContent=message;
    await busy("Checking Job Order records…",async()=>{
      for(let offset=0;offset<ids.length;offset+=batchSize){
        for(const snap of await readBatchForms(ids.slice(offset,offset+batchSize),cfg,state,allocations,usage)){
          const issues=checkMissingRecords(snap,asOf);
          planning.set(snap.jo.id,{revision:snap.jo.revision,formVersion:snap.expectedRevision,working:issues.working});
          if(issues.working) warnings.push((snap.jo.number||"Job Order without a number")+" — "+(issues.missing.length?missingSummary(issues.missing):"incomplete records"));
        }
      }
      if(warnings.length){
        const shown=warnings.slice(0,12).join("\n")+(warnings.length>12?"\n… and "+(warnings.length-12)+" more":"");
        if(!confirm(warnings.length+" Job Order(s) have incomplete records.\n\n"+shown+"\n\nExport as working records?")) return;
      }
      const Excel=await excelJS();
      const zip=ids.length>1?(await sheetJS()).CFB:null;
      const archive=zip?.utils.cfb_new(),entries=[],names=new Set();
      let logo,buffer,name,totalBytes=0;
      try{logo=await resolveLogo(cfg);}catch{}
      for(let offset=0;offset<ids.length;offset+=batchSize){
        const forms=await readBatchForms(ids.slice(offset,offset+batchSize),cfg,state,allocations,usage);
        for(const snap of forms){
          const planned=planning.get(snap.jo.id);
          errorIf(planned.revision!==snap.jo.revision||planned.formVersion!==snap.expectedRevision,"A Job Order or its saved form settings changed. Run the batch export again.");
          progress("Generating Job Order workbook "+(entries.length+1)+" of "+ids.length+"…");
          const model=buildFormModel({...snap,working:planned.working});
          const base="Job-Order-"+fileName(snap.jo.number||snap.jo.id);
          name=base+".xlsx";
          for(let suffix=2;names.has(name.toLowerCase());suffix++) name=base+"-"+suffix+".xlsx";
          names.add(name.toLowerCase());
          buffer=await createExcelForm(Excel,model,logo).xlsx.writeBuffer();
          if(archive){
            const bytes=buffer instanceof Uint8Array?buffer:new Uint8Array(buffer);
            totalBytes+=bytes.byteLength+2*name.length+100;
            errorIf(totalBytes>=0xffffffff,"The ZIP is too large. Export smaller filtered groups.");
            zip.utils.cfb_add(archive,name,bytes,{unsafe:true});
            buffer=undefined;
          }
          entries.push(generationEntry(model,snap));
        }
        await new Promise(resolve=>setTimeout(resolve,0));
      }
      let type=xlsxType;
      if(archive){
        progress("Preparing ZIP download…");
        const bytes=zip.write(archive,{type:"array",fileType:"zip"});
        buffer=ArrayBuffer.isView(bytes)?bytes:new Uint8Array(bytes);
        name="Job-Orders-"+asOf+".zip";
        type="application/zip";
      }
      await recordGenerations("Excel",entries);
      download(buffer,name,type);
      notify(ids.length+" Job Order workbook"+(ids.length===1?"":"s")+" exported."+(logo?"":" Company logo unavailable."),!logo);
    });
  }
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control||editor.getAttribute("aria-busy")==="true") return;
    const {action,id}=control.dataset;
    if(["batch-selected","batch-all","batch-filtered"].includes(action)){
      await runExcel(()=>exportBatch(action));return;
    }
    if(!jo) return;
    if(action==="save"){
      const existing=await saveFormData(snapshot(),expectedRevision);
      expectedRevision=existing.recordVersion;
      dirtyRoutes.clear();
      notify("Form settings, raw materials and process records saved.");
      return;
    }
    if(action==="preview-saved"||action==="export-saved"){
      const entry=data.generatedFormHistory.find(row=>row.id===id);
      if(!entry) return;
      const logoSource=/^data:image\/(?:png|jpeg);base64,[A-Za-z0-9+/=]+$/.test(entry.logo??"")?entry.logo:"";
      if(action==="preview-saved"){
        preview.dataset.mode="saved";
        setPreview(entry.model,logoSource||"./assets/logo.png");
        preview.scrollIntoView({block:"start",behavior:"smooth"});
      }else await runExcel(()=>busy("Exporting the saved form…",async()=>{
        const Excel=await excelJS();
        let logo;
        try{logo=await resolveLogo({logo:logoSource});}catch{notify("Company logo unavailable.",true);}
        const buffer=await createExcelForm(Excel,entry.model,logo).xlsx.writeBuffer();
        download(buffer,"Saved-Job-Order-"+fileName(entry.model.jo.number)+".xlsx",xlsxType);
      }));
      return;
    }
    if(["preview","export","print"].includes(action)){
      if(action==="export") await runExcel(()=>currentForm(action));
      else await currentForm(action);
      return;
    }
    if(action==="all-items") selected=allItems.map(row=>row.id);
    if(action==="clear-items") selected=[];
    if(action==="all-materials"||action==="clear-materials"){
      const excluded=new Set(excludedMaterialIds);
      for(const row of [...matchedMaterials(),...materials]){
        if(action==="clear-materials") excluded.add(row.id);
        else excluded.delete(row.id);
      }
      excludedMaterialIds=[...excluded];
    }
    if(action==="reset-category") applyCategory(routeFor(editingItem).category);
    if(action==="customize-route"&&confirm("Customize this item for this form only? Its approved routing will stay unchanged.")) editRoute();
    if(action==="restore-route"&&confirm("Replace the form selection with this item’s approved routing?")){
      delete itemRoutes[editingItem.id];
      dirtyRoutes.add(editingItem.id);
    }
    if(action==="custom"){
      const name=editor.querySelector('[name="custom-process"]').value;
      addProcess(editRoute(),name,processSources());
    }
    if(["all-processes","clear-processes","process-up","process-down","remove-process"].includes(action)){
      changeProcesses(editRoute(),action,id);
    }
    if(action==="add-material") materials.push({id:uid(),name:"",code:"",date:""});
    if(action==="remove-material"&&confirm("Remove this raw material entry from the form?")) materials.splice(Number(id),1);
    render();
  });
  await load(new URLSearchParams(location.search).get("jo")??"");
  watchProduction(guarded(refreshLive));
}

