import {read, transaction, confirmed, stamped, audit, stateOf, watchProduction} from "./database.js";
import {partLabels, isWelding, isFinal, weldingDetails, buildFormModel, renderForm, createExcelForm, resolveLogo, itemHeading} from "./form-document.js";
import {esc, uid, key, str, sum, num, fmtDate, parseDate, card, table, button, actionId, field, selectField, idOptions, badge, errorIf, guarded, notify, busy, excelJS, xlsxType, download, fileName, now} from "./utils.js";

const formStores=["jobOrderItems","salesOrderReferences","products","processes","processRouting","rawMaterialRecords","formSettings","processRecords","inspectionRecords"];
const liveStores=["jobOrders","settings","fifoAllocations","allocationVersions","generatedFormHistory"];
const actualFields=[["qty","Actual Qty","number","min=0 step=any"],["operator","Operator","text",""],["date","Actual Date","date",""],["result","Output OK/NG","text",""],["defect","Defect","text",""],["remarks","Remarks","textarea",""]];
const inspectionFields=[["reference","Acceptance criteria reference","text"],["result","Actual inspection result","text"],["release","Authorized release","text"],["date","Release date","date"]];
const persistedFields=snapshot=>({
  joId:snapshot.jo.id,selected:snapshot.selected,parts:snapshot.parts,selection:snapshot.selection,
  mapping:snapshot.mapping,custom:snapshot.custom,blankRows:snapshot.blankRows,includeMaster:snapshot.includeMaster
});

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
    const oldMaterials=await tx.by("rawMaterialRecords","joId",jo.id);
    const materialIds=new Set(materials.map(row=>row.id));
    for(const old of oldMaterials) if(!materialIds.has(old.id)) await tx.del("rawMaterialRecords",old.id);
    for(const [position,row] of materials.entries()){
      const old=oldMaterials.find(item=>item.id===row.id);
      await tx.put("rawMaterialRecords",stamped({...row,joId:jo.id,position},old));
    }
    const previousManual=await tx.by("processRecords","joId",jo.id);
    const previousInspections=await tx.by("inspectionRecords","joId",jo.id);
    for(const process of snapshot.selection){
      for(const item of allItems.filter(row=>snapshot.mapping[process.id]?.includes(row.id)&&snapshot.selected.includes(row.id))){
        const pair=key(item.id,process.id);
        const id=pair;
        const actual=manual[pair]??{};
        const existing=previousManual.find(row=>row.id===id);
        const verification=inspections[pair]??{};
        const priorVerification=previousInspections.find(row=>row.id===id);
        const common={id,joId:jo.id,itemId:item.id,processId:process.id,processName:process.name};
        if(Object.values(actual).some(value=>value!==""&&value!==null)) await tx.put("processRecords",stamped({...common,values:actual},existing));
        else if(existing) await tx.del("processRecords",id);
        if(isFinal(process.name)&&Object.values(verification).some(Boolean)) await tx.put("inspectionRecords",stamped({...common,values:verification},priorVerification));
        else if(priorVerification) await tx.del("inspectionRecords",id);
      }
    }
    await audit(tx,"Job Order form settings and records saved",jo.id,{previous,oldMaterials,previousManual,previousInspections,settings,materials});
    return settings;
  });
}

export async function mount(root,cfg){
  let data=await read(...formStores);
  let jo=null,allItems=[],selected=[],parts=[],selection=[],mapping={},custom=[],materials=[],manual={},inspections={};
  let expectedRevision="",blankRows=cfg.blankRows,includeMaster=false,loadRequest=0;
  const baseProcesses=()=>data.processes.filter(row=>row.active).sort((a,b)=>a.code.localeCompare(b.code)).map(({id,name,criteria})=>({id,name,criteria}));
  const assignedCount=id=>(mapping[id]??[]).filter(itemId=>selected.includes(itemId)).length;
  root.innerHTML='<div id="form-config"></div><div id="preview" hidden></div>';
  const editor=root.querySelector("#form-config"), preview=root.querySelector("#preview");
  const logoPreview=cfg.logo||"./assets/logo.png";
  async function readLive(id){
    return transaction(liveStores,"readonly",async tx=>{
      const state=await tx.get("settings","state");
      const [jobOrders,fifoAllocations,version,generatedFormHistory]=await Promise.all([
        tx.all("jobOrders"),state.activeVersion?tx.by("fifoAllocations","versionId",state.activeVersion):[],
        state.activeVersion?tx.get("allocationVersions",state.activeVersion):null,
        id?tx.by("generatedFormHistory","joId",id):[]
      ]);
      return {jobOrders,fifoAllocations,allocationVersions:version?[version]:[],generatedFormHistory,settings:[state]};
    });
  }
  async function load(id){
    const request=++loadRequest;
    editor.setAttribute("aria-busy","true");
    let fresh;
    try{fresh={...await read(...formStores),...await readLive(id)};}
    finally{if(request===loadRequest) editor.setAttribute("aria-busy","false");}
    if(request!==loadRequest) return;
    data=fresh;
    jo=data.jobOrders.find(row=>row.id===id)??null;
    if(!jo){render();return;}
    allItems=data.jobOrderItems.filter(row=>row.joId===id&&!row.retiredAt).sort((a,b)=>a.position-b.position);
    const existing=data.formSettings.find(row=>row.joId===id);
    const ids=new Set(allItems.map(row=>row.id));
    selected=existing?existing.selected.filter(id=>ids.has(id)):allItems.map(row=>row.id);
    parts=existing?[...existing.parts]:Object.keys(partLabels);
    custom=existing?[...(existing.custom??[])]:[];
    const available=[...baseProcesses(),...custom];
    selection=existing?[...existing.selection]:cfg.defaultProcesses.map(id=>available.find(row=>row.id===id)).filter(Boolean);
    mapping=existing?Object.fromEntries(Object.entries(existing.mapping).map(([id,values])=>[id,values.filter(value=>ids.has(value))])):
      Object.fromEntries(selection.map(row=>[row.id,[...selected]]));
    blankRows=existing?.blankRows??cfg.blankRows;
    includeMaster=existing?.includeMaster??false;
    materials=data.rawMaterialRecords.filter(row=>row.joId===id).sort((a,b)=>a.position-b.position).map(row=>({...row}));
    manual=Object.fromEntries(data.processRecords.filter(row=>row.joId===id).map(row=>[key(row.itemId,row.processId),{...row.values}]));
    inspections=Object.fromEntries(data.inspectionRecords.filter(row=>row.joId===id).map(row=>[key(row.itemId,row.processId),{...row.values}]));
    expectedRevision=existing?.recordVersion??"";
    preview.hidden=true;
    render();
  }
  function suggestions(){
    const products=data.products.filter(row=>row.active);
    const processList=baseProcesses();
    const candidate=new Map();
    for(const item of allItems.filter(row=>selected.includes(row.id))){
      const matching=products.filter(row=>row.productKey===item.productKey);
      if(matching.length!==1) continue;
      const route=data.processRouting.find(row=>row.productId===matching[0].id);
      for(const step of route?.steps??[]){
        const process=processList.find(row=>row.id===step.processId);
        if(process){
          if(!candidate.has(process.id)) candidate.set(process.id,{process,items:[]});
          if(!candidate.get(process.id).items.includes(item.id)) candidate.get(process.id).items.push(item.id);
        }
      }
    }
    return candidate;
  }
  function snapshot(){
    const materialRows=materials.filter(row=>str(row.name)||str(row.code)||row.date);
    errorIf(materialRows.some(row=>row.date&&!parseDate(row.date)),"Enter valid raw material received dates.");
    for(const process of selection){
      for(const id of mapping[process.id]??[]){
        const pair=key(id,process.id),row=manual[pair]??{},inspection=inspections[pair]??{};
        errorIf(row.qty!==""&&row.qty!==undefined&&row.qty!==null&&(!Number.isFinite(Number(row.qty))||Number(row.qty)<0),"Actual Qty must be a nonnegative number.");
        errorIf((row.date&&!parseDate(row.date))||(inspection.date&&!parseDate(inspection.date)),"Enter valid actual production and release dates.");
      }
    }
    errorIf(!Number.isInteger(blankRows)||blankRows<0||blankRows>50,"Enter 0 to 50 raw material handwriting rows.");
    return {jo,allItems,selected,parts,selection,mapping,custom,manual,inspections,materials:materialRows,blankRows,includeMaster,
      products:data.products,references:data.salesOrderReferences.filter(row=>row.joId===jo.id),
      allocations:confirmed(data).filter(row=>row.joId===jo.id),allocationVersion:stateOf(data).activeVersion,cfg};
  }
  function validatePreview(snap){
    errorIf(!snap.parts.length,"Select at least one form part.");
    errorIf((snap.parts.includes("info")||snap.parts.includes("process"))&&!snap.selected.length,"Select at least one Job Order item.");
    errorIf(snap.parts.includes("process")&&snap.selected.some(id=>!snap.selection.some(process=>snap.mapping[process.id]?.includes(id))),"Assign at least one process to each selected item for Part 3.");
  }
  function setPreview(model,logo=logoPreview){
    preview.innerHTML=renderForm(model,logo);preview.hidden=false;
  }
  const weldingLabel=(rows,itemId)=> {
    const details=weldingDetails(rows.filter(row=>row.itemId===itemId),jo.issueDate);
    return details.qty?num(details.qty)+" allocated · "+details.operator+" · "+details.date:"No Welding allocation for this item.";
  };
  const checked=value=>value?"checked":"";
  function render(){
    const orderList=[...data.jobOrders].sort((a,b)=>b.issueDate.localeCompare(a.issueDate)||b.sequence-a.sequence);
    const picker=card("Select Job Order",selectField("Job Order","order",idOptions(orderList,row=>row.number+" · "+fmtDate(row.issueDate)+(row.demo?" · DEMO":"")+(row.cancelledAt?" · Cancelled":""),jo?.id,"Choose a saved Job Order")));
    if(!jo){editor.innerHTML=picker;return;}
    const opts=card("Items and form parts",'<div class="actions">'+button("Select All Items","all-items")+button("Clear Item Selection","clear-items")+'<strong>'+selected.length+' selected · '+num(sum(allItems.filter(row=>selected.includes(row.id))))+' pcs</strong></div><div class="grid">'+
      allItems.map(row=>'<label class="checkbox"><input type="checkbox" data-item="'+esc(row.id)+'" '+checked(selected.includes(row.id))+'>'+esc(itemHeading(row))+' · '+num(row.qty)+' pcs</label>').join("")+
      '</div><div class="actions">'+Object.entries(partLabels).map(([id,label])=>'<label class="checkbox"><input type="checkbox" data-part="'+id+'" '+checked(parts.includes(id))+'>'+esc(label)+'</label>').join("")+
      '<label class="checkbox"><input type="checkbox" id="include-master" '+checked(includeMaster)+'>Include drawing and material details when uniquely matched</label></div>');
    const suggested=suggestions();
    const catalog=[...new Map([...baseProcesses(),...custom,...selection].map(row=>[row.id,row])).values()];
    const processChooser=card("Production processes",'<div class="actions">'+button("Select All Processes","all-processes")+button("Clear Process Selection","clear-processes")+
      (suggested.size?button("Apply Suggested Routing","routing"):"")+(suggested.size?'<span class="muted">'+esc([...suggested.values()].map(row=>row.process.name).join(", "))+'</span>':"")+'</div>'+
      '<div class="grid">'+catalog.map(process=>'<label class="checkbox"><input type="checkbox" data-process="'+esc(process.id)+'" '+checked(selection.some(row=>row.id===process.id))+'>'+esc(process.name)+'</label>').join("")+
      '</div><div class="actions">'+field("Custom process name","custom-process","","text","maxlength=80")+button("Add Custom Process","custom")+'</div>'+
      table(["Sequence","Process","Assign to Items","Actions"],selection.map((process,i)=>[
        esc(i+1),esc(process.name),'<details><summary>'+assignedCount(process.id)+' selected items</summary><div class="actions">'+button("All Selected Items","process-all","mini secondary",actionId(process.id))+button("Clear Assignment","process-clear","mini bare",actionId(process.id))+'</div>'+
        allItems.filter(item=>selected.includes(item.id)).map(item=>'<label class="checkbox"><input type="checkbox" data-assign="'+esc(process.id)+'" data-assigned-item="'+esc(item.id)+'" '+checked(mapping[process.id]?.includes(item.id))+'>'+esc(itemHeading(item))+'</label>').join("<br>")+'</details>',
        '<div class="actions">'+button("Up","process-up","mini bare",actionId(process.id)+(i===0?" disabled":""))+button("Down","process-down","mini bare",actionId(process.id)+(i===selection.length-1?" disabled":""))+'</div>'
      ]),"Select the processes to include in Part 3."));
    const materialCard=card("Raw material information",table(["Raw Material","Code","Date Received","Actions"],materials.map((row,i)=>[
      '<input aria-label="Raw Material '+(i+1)+'" data-material="'+i+'" data-value="name" value="'+esc(row.name)+'">',
      '<input aria-label="Material Code '+(i+1)+'" data-material="'+i+'" data-value="code" value="'+esc(row.code)+'">',
      '<input aria-label="Date Received '+(i+1)+'" type="date" data-material="'+i+'" data-value="date" value="'+esc(row.date)+'">',
      button("Remove Raw Material","remove-material","mini danger",actionId(i))
    ]),"No raw material entries saved for this order.")+'<div class="actions">'+button("Add Raw Material","add-material")+field("Blank rows for handwriting","blankRows",blankRows,"number","min=0 max=50 step=1")+'</div>');
    const allocations=confirmed(data).filter(row=>row.joId===jo.id);
    const state=stateOf(data);
    const version=data.allocationVersions.find(row=>row.id===state.activeVersion);
    const stale=version&&version.inputToken!==state.inputToken?'<p class="notice warn">The current FIFO version predates saved changes. Use Refresh FIFO before issuing a form with updated Welding figures.</p>':"";
    const actualCard=card("Actual process and inspection records",stale+
      allItems.filter(row=>selected.includes(row.id)).map(item=>{
        const applicable=selection.filter(process=>mapping[process.id]?.includes(item.id));
        return applicable.length?'<details><summary>'+esc(itemHeading(item))+'</summary>'+
          applicable.map(process=>{
            const pair=key(item.id,process.id),actual=manual[pair]??{},verification=inspections[pair]??{};
            const welding=isWelding(process.name);
            const controls=(welding?actualFields.filter(([f])=>["result","defect"].includes(f)):actualFields).map(([name,label,type,attrs])=>{
              const meta='data-actual="'+esc(pair)+'" data-value="'+name+'"';
              return '<label class="field">'+esc(label)+(type==="textarea"?'<textarea '+meta+'>'+esc(actual[name])+'</textarea>':'<input '+meta+' type="'+type+'" value="'+esc(actual[name])+'" '+attrs+'>')+'</label>';
            }).join("");
            const inspection=isFinal(process.name)?'<div class="grid">'+inspectionFields.map(([name,label,type])=>'<label class="field">'+esc(label)+'<input data-inspection="'+esc(pair)+'" data-value="'+name+'" type="'+type+'" value="'+esc(verification[name])+'"></label>').join("")+'</div>':"";
            return '<div class="card"><h3>'+esc(process.name)+'</h3>'+(process.criteria?'<p class="muted">Inspection criteria '+esc(process.criteria)+'</p>':"")+
              (welding?'<p class="muted" data-welding-item="'+esc(item.id)+'">'+esc(weldingLabel(allocations,item.id))+'</p>':"")+
              '<div class="grid">'+controls+'</div>'+inspection+'</div>';
          }).join("")+'</details>':"";
      }).join("")+(selection.length?"":'<p class="empty">Select and assign production processes to enter actual records.</p>'));
    const history=data.generatedFormHistory.filter(row=>row.joId===jo.id).sort((a,b)=>b.createdAt.localeCompare(a.createdAt));
    const historyCard=card("Form generation history",'<div id="form-history">'+historyTable(history)+'</div>');
    editor.innerHTML=picker+opts+processChooser+materialCard+actualCard+'<div class="actions">'+button("Save Form Settings","save","secondary")+button("Preview Form","preview","secondary")+button("Export Excel","export","primary")+button("Print Form","print","secondary")+'</div>'+historyCard;
  }
  function historyTable(rows){
    return table(["Generated","Format","Reference","JO Revision","Allocation Version","Saved Form"],rows.map(row=>[
      esc(fmtDate(row.createdAt)+" "+row.createdAt.slice(11,16)+" UTC"),esc(row.format),esc(row.model.cfg.reference),
      esc(row.model.jo.revision),esc(row.allocationVersion||"None"),
      '<div class="actions">'+button("Preview Saved Form","preview-saved","mini secondary",actionId(row.id))+
      button("Export Saved Excel","export-saved","mini bare",actionId(row.id))+'</div>'
    ]),"No forms generated for this order.");
  }
  async function refreshLive(){
    const id=jo?.id;
    const fresh=await readLive(id);
    if(id!==jo?.id) return;
    const newest=stateOf(fresh).activeVersion,previous=stateOf(data).activeVersion;
    data={...data,...fresh};
    if(!jo){render();return;}
    const allocations=confirmed(data).filter(row=>row.joId===id);
    for(const line of editor.querySelectorAll("[data-welding-item]")) line.textContent=weldingLabel(allocations,line.dataset.weldingItem);
    const history=editor.querySelector("#form-history");
    if(history) history.innerHTML=historyTable([...data.generatedFormHistory].sort((a,b)=>b.createdAt.localeCompare(a.createdAt)));
    if(newest!==previous&&preview.dataset.mode==="current") preview.hidden=true;
  }
  function toggle(array,id,on){return on?[...new Set([...array,id])]:array.filter(value=>value!==id);}
  root.oninput=event=>{
    const e=event.target,{material,actual,inspection,value}=e.dataset;
    if(e.name==="blankRows") blankRows=e.value===""?NaN:Number(e.value);
    if(material!==undefined) materials[Number(material)][value]=e.value;
    if(actual) (manual[actual]??={})[value]=e.value;
    if(inspection) (inspections[inspection]??={})[value]=e.value;
  };
  root.onchange=guarded(async event=>{
    const element=event.target,{item,part,process,assign,assignedItem}=element.dataset;
    if(element.name==="order"){await load(element.value);return;}
    if(element.id==="include-master"){includeMaster=element.checked;return;}
    if(item){
      selected=toggle(selected,item,element.checked);
      if(element.checked) for(const row of selection) if(!mapping[row.id]?.length) mapping[row.id]=[item];
    }else if(part) parts=toggle(parts,part,element.checked);
    else if(process){
      if(element.checked){
        const entry=[...baseProcesses(),...custom].find(row=>row.id===process);
        if(entry){selection.push(entry);mapping[entry.id]=[...selected];}
      }else selection=selection.filter(row=>row.id!==process);
    }else if(assign){
      mapping[assign]=toggle(mapping[assign]??[],assignedItem,element.checked);
      element.closest("details").querySelector("summary").textContent=assignedCount(assign)+" selected items";
      root.querySelector("#preview").hidden=true;
      const edited=[...root.querySelectorAll("#form-config details[open]")].map(node=>node.querySelector("summary")?.textContent);
      render();
      for(const node of root.querySelectorAll("#form-config details")) if(edited.includes(node.querySelector("summary")?.textContent)) node.open=true;
      return;
    }else return;
    render();
  });
  async function recordGeneration(format,model,snap){
    await transaction(["jobOrders","settings","generatedFormHistory","auditLogs"],"readwrite",async tx=>{
      const live=await tx.get("jobOrders",snap.jo.id),state=await tx.get("settings","state");
      errorIf(live?.revision!==snap.jo.revision||state.activeVersion!==snap.allocationVersion,"The Job Order or allocation changed during generation. Review the updated records and generate the form again.");
      const id=uid();
      await tx.add("generatedFormHistory",{id,joId:snap.jo.id,format,createdAt:now(),allocationVersion:state.activeVersion,model,logo:cfg.logo,settings:persistedFields(snap)});
      await audit(tx,"Job Order form generated",snap.jo.id,{formId:id,format,allocationVersion:state.activeVersion,revision:snap.jo.revision});
    });
    await refreshLive();
  }
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control||!jo||editor.getAttribute("aria-busy")==="true") return;
    const {action,id}=control.dataset;
    if(action==="save"){
      const existing=await saveFormData(snapshot(),expectedRevision);
      expectedRevision=existing.recordVersion;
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
      }else await busy("Exporting the saved form…",async()=>{
        const Excel=await excelJS();
        let logo;
        try{logo=await resolveLogo({logo:logoSource});}catch{notify("Company logo unavailable.",true);}
        const buffer=await createExcelForm(Excel,entry.model,logo).xlsx.writeBuffer();
        download(buffer,"Saved-Job-Order-"+fileName(entry.model.jo.number)+".xlsx",xlsxType);
      });
      return;
    }
    if(["preview","export","print"].includes(action)){
      await refreshLive();
      errorIf(data.jobOrders.find(row=>row.id===jo.id)?.revision!==jo.revision,"The Job Order changed. Reselect it before issuing the form.");
      const snap=snapshot();validatePreview(snap);
      const version=data.allocationVersions[0];
      const weldingSelected=snap.parts.includes("process")&&snap.selection.some(process=>
        isWelding(process.name)&&snap.mapping[process.id]?.some(itemId=>snap.selected.includes(itemId)));
      errorIf(weldingSelected&&version&&version.inputToken!==stateOf(data).inputToken,
        "Review and refresh FIFO before generating a new form with Welding figures.");
      const model=buildFormModel(snap);
      preview.dataset.mode="current";
      if(action==="preview"){setPreview(model);preview.scrollIntoView({block:"start",behavior:"smooth"});return;}
      if(action==="print"){
        await recordGeneration("Print preview",model,snap);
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
        await recordGeneration("Excel",model,snap);
        download(buffer,"Job-Order-"+fileName(jo.number)+".xlsx",xlsxType);
        if(logo) notify("Job Order workbook exported.");
      });
      return;
    }
    if(action==="all-items"){
      selected=allItems.map(row=>row.id);
      for(const row of selection) if(!mapping[row.id]?.length) mapping[row.id]=[...selected];
    }
    if(action==="clear-items") selected=[];
    if(action==="all-processes"){
      selection=[...new Map([...selection,...baseProcesses(),...custom].map(row=>[row.id,row])).values()];
      for(const row of selection) mapping[row.id]=[...selected];
    }
    if(action==="clear-processes") selection=[];
    if(action==="routing"){
      for(const [pid,result] of suggestions()){
        if(!selection.some(row=>row.id===pid)) selection.push(result.process);
        mapping[pid]=[...new Set([...(mapping[pid]??[]),...result.items])];
      }
    }
    if(action==="custom"){
      const name=str(editor.querySelector('[name="custom-process"]').value);
      errorIf(!name,"Enter a custom process name.");
      errorIf([...baseProcesses(),...custom,...selection].some(row=>row.name.toLowerCase()===name.toLowerCase()),"A process with this name already exists.");
      const process={id:uid(),name,criteria:""};
      custom.push(process);selection.push(process);mapping[process.id]=[...selected];
    }
    if(action==="process-all") mapping[id]=[...selected];
    if(action==="process-clear") mapping[id]=[];
    if(action==="process-up"||action==="process-down"){
      const i=selection.findIndex(row=>row.id===id),j=i+(action==="process-up"?-1:1);
      if(i>=0&&j>=0&&j<selection.length) [selection[i],selection[j]]=[selection[j],selection[i]];
    }
    if(action==="add-material") materials.push({id:uid(),name:"",code:"",date:""});
    if(action==="remove-material"&&confirm("Remove this raw material entry from the form?")) materials.splice(Number(id),1);
    render();
  });
  await load(new URLSearchParams(location.search).get("jo")??"");
  watchProduction(guarded(refreshLive));
}

