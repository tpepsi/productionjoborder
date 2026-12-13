import {transaction, audit, stamped, changeInputs, confirmed, fifoStores, productionChanged, watchProduction} from "./database.js";
import {reviewAllocationChange, updateAllocation} from "./fifo-engine.js";
import {releasedRouting, routingStores} from "./routing-revision.js";
import {mountItemRouting} from "./process-routing.js";
import {esc, uid, now, today, str, normalize, integer, parseDate, sum, num, fmtDate, inRange, orderStatus, field, selectField, textArea, options, datalist, card, table, button, actionId, badge, formData, errorIf, guarded, notify, exportTables, group} from "./utils.js";

export const categories=["Make to Stock","Customer Order","Mixed"];
export const demoNumber="4-11-26-STK";
export const demoItems=[
  ["A1200 x 1200 (Fixed)",200],["A1200 x 600 (Fixed)",200],["A300 x 600 (Fixed)",200],["A600 x 600 (Fixed)",200],
  ["A1500 x 600 (Fixed)",100],["A1800 x 600 (Fixed)",100],["A1200 x 1800 (Fixed)",100],["A600 x 1200 (Fixed)",100]
];
const blankItem=()=>({id:uid(),productCode:"",qty:"",refs:[]});
const blankOrder=()=>({number:"",issueDate:today(),issuedBy:"",category:categories[0],customer:"",target:"",remarks:"",items:[blankItem()]});
export function mergeLines(items){
  return [...group(items,item=>normalize(item.productCode)).values()].map(lines=>({...lines[0],qty:sum(lines),refs:lines.flatMap(item=>item.refs??[])}));
}
export function validateOrder(input){
  errorIf(!str(input.number)||!str(input.issuedBy),"Enter the Job Order number and who issued it.");
  errorIf(!parseDate(input.issueDate)||!categories.includes(input.category),"Enter a valid issue date and order category.");
  errorIf(input.target && (!parseDate(input.target)||input.target<input.issueDate),"Target completion date must be on or after the issue date.");
  errorIf(!input.items.length,"Add at least one Job Order item.");
  const items=input.items.map((item,index)=>{
    errorIf(!str(item.productCode),"Item "+(index+1)+" requires a product code.");
    errorIf(!integer(item.qty),"Enter a positive whole quantity for item "+(index+1)+".");
    const refs=(item.refs??[]).filter(ref=>str(ref.customer)||str(ref.so)||str(ref.qty)).map(ref=>{
      errorIf(!str(ref.customer)&&!str(ref.so),"Enter a customer or SO reference for item "+(index+1)+".");
      errorIf(str(ref.qty)&&!integer(ref.qty),"Reference quantities must be positive integers.");
      return {...ref,customer:str(ref.customer),so:str(ref.so),qty:str(ref.qty)?Number(ref.qty):null};
    });
    errorIf(sum(refs)>Number(item.qty),"Reference quantities exceed the planned quantity on item "+(index+1)+".");
    return {...item,productKey:normalize(item.productCode),qty:Number(item.qty),refs};
  });
  errorIf(!Number.isSafeInteger(sum(items)),"The Job Order total exceeds the supported whole quantity.");
  return {...input,number:str(input.number),issuedBy:str(input.issuedBy),items};
}
export async function saveOrder(input,approval){
  const record=validateOrder(input);
  const numberKey=record.number.toUpperCase();
  const saved=await transaction([...fifoStores,...routingStores,"salesOrderReferences","bomHeaders","auditLogs"],"readwrite",async tx=>{
    const old=record.id ? await tx.get("jobOrders",record.id) : undefined;
    errorIf(record.id && (!old || old.revision!==record.revision),"This Job Order changed. Reopen it before saving.");
    errorIf(old?.cancelledAt,"Cancelled Job Orders are closed for editing.");
    const duplicate=await tx.find("jobOrders","numberKey",numberKey);
    errorIf(duplicate && duplicate.id!==old?.id,"This Job Order number already exists.");
    const id=old?.id??uid();
    const state=await tx.get("settings","state");
    const pastItems=old ? await tx.by("jobOrderItems","joId",id) : [];
    const previous=pastItems.filter(row=>!row.retiredAt);
    const pastRefs=old ? await tx.by("salesOrderReferences","joId",id) : [];
    const itemIds=new Set(record.items.map(item=>item.id));
    errorIf(itemIds.size!==record.items.length,"Job Order item IDs must be unique.");
    for(const oldItem of previous){
      const next=record.items.find(row=>row.id===oldItem.id);
      if(!next) await tx.put("jobOrderItems",stamped({...oldItem,retiredAt:now()},oldItem));
      if(next && oldItem.bomId && next.productKey!==oldItem.productKey) throw new Error("Item "+oldItem.position+" has an applied BOM revision. Add the new product on a separate line.");
      if(next && oldItem.bomId && old.issueDate!==record.issueDate){
        const bom=await tx.get("bomHeaders",oldItem.bomId);
        errorIf(bom && bom.effective>record.issueDate,"Issue date cannot be moved before the BOM revision applied to item "+oldItem.position+".");
      }
    }
    const sequence=old?.sequence??state.sequence+1;
    const {items,...header}=record;
    const jo=stamped({...header,id,numberKey,sequence,revision:(old?.revision??0)+1,plannedQty:sum(items)},old);
    await tx.put("jobOrders",jo);
    await Promise.all(pastRefs.map(ref=>tx.del("salesOrderReferences",ref.id)));
    for(const [i,item] of items.entries()){
      const before=pastItems.find(row=>row.id===item.id);
      errorIf(before?.retiredAt,"A retired item cannot be reused.");
      errorIf(!before && await tx.get("jobOrderItems",item.id),"This item ID already belongs to another order.");
      const {refs,routingSnapshot:_,...fields}=item;
      const routingSnapshot=before?.productKey===item.productKey?before.routingSnapshot:await releasedRouting(tx,item,parseDate(jo.issueDate));
      await tx.put("jobOrderItems",stamped({...fields,joId:id,position:i+1,bomId:before?.bomId??"",
        ...(routingSnapshot?{routingSnapshot}:{})},before));
      for(const ref of refs){
        const beforeRef=pastRefs.find(row=>row.id===ref.id);
        await tx.add("salesOrderReferences",stamped({...ref,id:ref.id||uid(),joId:id,itemId:item.id},beforeRef));
      }
    }
    const inputsChanged=!old || old.issueDate!==jo.issueDate || old.number!==jo.number || previous.length!==items.length || items.some((row,i)=>{
      const before=previous.find(item=>item.id===row.id);
      return !before || before.productCode!==row.productCode || before.qty!==row.qty || before.position!==i+1;
    });
    const action=old?"Job Order updated":"Job Order created";
    if(!jo.demo){
      if(inputsChanged) await changeInputs(tx,{sequence:Math.max(sequence,state.sequence)});
      await updateAllocation(tx,state,action,approval,{skipCurrent:!inputsChanged});
    }else if(sequence>state.sequence){
      await tx.put("settings",stamped({...state,sequence},state));
    }
    await audit(tx,action,id,{revision:jo.revision,previous:old??null,previousItems:previous,previousReferences:pastRefs,saved:jo,items});
    return jo;
  });
  productionChanged();
  return saved;
}
export async function cancelOrder(jo,approval){
  const cancelled=await transaction([...fifoStores,"auditLogs"],"readwrite",async tx=>{
    const old=await tx.get("jobOrders",jo.id);
    errorIf(!old || old.revision!==jo.revision || old.cancelledAt,"Reopen the Job Order before cancelling it.");
    const state=await tx.get("settings","state");
    const updated=stamped({...old,revision:old.revision+1,cancelledAt:now()},old);
    await tx.put("jobOrders",updated);
    if(!old.demo){
      await changeInputs(tx);
      await updateAllocation(tx,state,"Cancelling "+old.number,approval);
    }
    await audit(tx,"Job Order cancelled",jo.id,{before:old,after:updated});
    return updated;
  });
  productionChanged();
  return cancelled;
}
export function navigateJobOrderItems(event,items,appendItem){
  const {target}=event;
  if(event.key!=="Enter"||event.isComposing||!target.matches("[data-item-input]")) return;
  event.preventDefault();
  const index=Number(target.dataset.itemInput);
  if(target.name==="code"+index) items.elements["qty"+index].focus();
  else if(items.elements["code"+(index+1)]) items.elements["code"+(index+1)].focus();
  else appendItem();
}
const summaries=data=>{
  const items=group(data.jobOrderItems.filter(row=>!row.retiredAt),row=>row.joId);
  const allocations=group(confirmed(data),row=>row.joId);
  return data.jobOrders.map(jo=>{
    const allocated=sum(allocations.get(jo.id)??[]);
    return {...jo,count:(items.get(jo.id)??[]).length,allocated,status:orderStatus(jo,allocated)};
  });
};
export async function mount(root){
  let data, draft=blankOrder(), active=0, mode="edit", keyboardAddedItem;
  const refresh=async()=>{
    data=await transaction(["jobOrders","jobOrderItems","salesOrderReferences","fifoAllocations","settings","products","productionOutputs","auditLogs"],"readonly",async tx=>{
      const state=await tx.get("settings","state");
      const [jobOrders,jobOrderItems,salesOrderReferences,fifoAllocations,products,productionOutputs,auditLogs]=await Promise.all([
        tx.all("jobOrders"),tx.all("jobOrderItems"),tx.all("salesOrderReferences"),
        state.activeVersion?tx.by("fifoAllocations","versionId",state.activeVersion):[],
        tx.all("products"),tx.all("productionOutputs"),tx.all("auditLogs")
      ]);
      return {jobOrders,jobOrderItems,salesOrderReferences,fifoAllocations,products,productionOutputs,auditLogs,settings:[state]};
    });
  };
  await refresh();
  root.innerHTML='<div id="editor"></div>'+card("Saved Job Order Listing",'<form id="jo-filters" class="grid">'+field("Start Issue Date","start","","date")+field("End Issue Date","end","","date")+field("Job Order No.","search")+selectField("Status","status",options(["Pending welding","Welding in progress","Welding Completed","Cancelled"],"","All statuses"))+'</form><div id="listing"></div>');
  const editor=root.querySelector("#editor"), filter=root.querySelector("#jo-filters");
  function capture(){
    const form=editor.querySelector("form");
    if(!form || mode==="view") return;
    const inputs=formData(form);
    for(const name of ["number","issueDate","issuedBy","category","customer","target","remarks"]) draft[name]=inputs[name];
    draft.items.forEach((item,i)=>{item.productCode=inputs["code"+i]??"";item.qty=inputs["qty"+i]??"";});
    draft.items[active]?.refs.forEach((ref,i)=>{for(const name of ["customer","so","qty"]) ref[name]=inputs["ref-"+name+i]??"";});
  }
  function totals(){
    editor.querySelector("#jo-totals").textContent=draft.items.length+" items · "+num(sum(draft.items.filter(item=>integer(item.qty))))+" planned";
  }
  function editorView(){
    const item=draft.items[active];
    const refRows=(item?.refs??[]).map((ref,i)=>[
      '<input aria-label="Customer '+(i+1)+'" name="ref-customer'+i+'" value="'+esc(ref.customer)+'">',
      '<input aria-label="SO reference '+(i+1)+'" name="ref-so'+i+'" value="'+esc(ref.so)+'">',
      '<input aria-label="Reference quantity '+(i+1)+'" name="ref-qty'+i+'" type="number" min="1" step="1" value="'+esc(ref.qty)+'">',
      mode==="edit" ? button("Remove","remove-ref","mini danger",actionId(i)):""
    ]);
    const fields='<div class="grid">'+field("Job Order No.","number",draft.number,"text","required")+field("Issue Date","issueDate",draft.issueDate,"date","required")+field("Issued By","issuedBy",draft.issuedBy,"text","required")+selectField("Order Category","category",options(categories,draft.category))+field("Customer / SO Reference","customer",draft.customer)+field("Target Completion Date","target",draft.target,"date")+'</div>'+textArea("Remarks","remarks",draft.remarks);
    const itemRows=draft.items.map((line,i)=>{
      const required=line.id===keyboardAddedItem&&i===draft.items.length-1?"":" required";
      return [
        '<label class="checkbox"><input type="radio" name="activeLine" value="'+i+'" '+(i===active?"checked":"")+' aria-label="Select item '+(i+1)+'">'+String(i+1).padStart(2,"0")+'</label>',
        '<input class="wide" aria-label="Product Code '+(i+1)+'" name="code'+i+'" data-item-input="'+i+'" list="jo-products" value="'+esc(line.productCode)+'"'+required+'>',
        '<input class="jo-item-qty" aria-label="Qty '+(i+1)+'" name="qty'+i+'" data-item-input="'+i+'" type="text" inputmode="numeric" pattern="[0-9]+" value="'+esc(line.qty)+'"'+required+'>'
      ];
    });
    const suggestions=datalist("jo-products",[...data.jobOrderItems,...data.products,...data.productionOutputs].map(row=>row.productCode));
    const history=draft.id?data.auditLogs.filter(row=>row.entityId===draft.id).sort((a,b)=>b.createdAt.localeCompare(a.createdAt)):[];
    const referencePanel=mode==="view"
      ? '<details><summary>Customer / SO references</summary>'+table(["Item","Customer","SO Reference","Qty"],draft.items.flatMap((row,i)=>row.refs.map(ref=>[i+1,ref.customer,ref.so,ref.qty].map(esc))),"No item references.")+'</details>'
      : '<details '+(refRows.length?"open":"")+'><summary>Customer / SO references for item '+(active+1)+'</summary><div class="actions">'+button("Add Customer / SO Reference","add-ref")+'</div>'+table(["Customer","SO Reference","Qty","Actions"],refRows,"No references for this item.")+'</details>';
    editor.innerHTML=card(draft.id ? (mode==="view"?"View ":"Edit ")+draft.number : "New Job Order",
      '<div class="actions">'+button("New Job Order","new")+button("Load Demo Data","demo")+(draft.demo?badge("DEMO","warn"):"")+
      (draft.cancelledAt?badge("Cancelled","bad"):"")+'<span class="spacer"></span><strong id="jo-totals"></strong></div>'+
      (draft.cancelledAt&&str(draft.cancellationReason)?'<p class="notice warn">'+esc(draft.cancellationReason)+'</p>':"")+
      '<form id="jo-form"><fieldset style="border:0;padding:0;margin:0;min-width:0" '+(mode==="view"?'disabled':"")+'>'+fields+
      '<div class="actions"><h3>Job Order items</h3><span class="spacer"></span>'+(mode==="edit"?button("Add Item","add-item")+button("Remove Item","remove-item","danger"):"")+'</div>'+
      table(["No.","Product Code","Qty"],itemRows,"Add a product item.")+suggestions+(mode==="edit"?referencePanel:"")+'</fieldset>'+(mode==="view"?referencePanel:"")+
      '<div class="actions">'+(mode==="edit"?button(draft.id?"Update Job Order":"Save Job Order","save-order","primary")+button("Clear","clear")+button("Cancel","close","bare"):"")+
      (draft.id?button("Export","export","secondary",actionId(draft.id)):"")+'</div></form>'+
      (history.length?'<details><summary>Revision and change history</summary>'+table(["Date","Change","Revision"],history.map(row=>[esc(fmtDate(row.createdAt)),esc(row.action),esc(row.detail.revision??row.detail.after?.revision??"")]))+'</details>':"")+
      (draft.id&&mode==="view"?'<details id="jo-routing"><summary>Item routing snapshots</summary><div></div></details>':""));
    const routing=editor.querySelector("#jo-routing");
    if(routing) routing.ontoggle=guarded(async()=>{
      if(!routing.open||routing.dataset.loaded) return;
      routing.dataset.loaded="true";
      const id=draft.id;
      try{
        await mountItemRouting(routing.querySelector("div"),id,async saved=>{
          if(draft.id===id&&mode==="view") draft.revision=saved.revision;
          await refresh();listing();
        });
      }catch(error){delete routing.dataset.loaded;throw error;}
    });
    totals();
    editor.querySelector("form").oninput=event=>{if(event.target.name!=="activeLine"){capture();totals();}};
    editor.querySelector("form").onchange=event=>{
      if(event.target.name!=="activeLine") return;
      capture();active=Number(event.target.value);editorView();
    };
    const form=editor.querySelector("form");
    form.onsubmit=event=>event.preventDefault();
    form.onkeydown=event=>navigateJobOrderItems(event,form,()=>{
      capture();
      draft.items.push(blankItem());
      active=draft.items.length-1;
      keyboardAddedItem=draft.items[active].id;
      editorView();
      editor.querySelector("form").elements["code"+active].focus();
    });
    const save=form.querySelector('[data-action="save-order"]');
    if(save) save.onclick=guarded(async event=>{
      event.stopPropagation();
      if(!form.reportValidity()) return;
      capture();
      const last=draft.items.at(-1);
      const items=last.id===keyboardAddedItem&&!str(last.productCode)&&!str(last.qty)&&!last.refs.length?draft.items.slice(0,-1):draft.items;
      let record=validateOrder({...draft,items});
      if(new Set(record.items.map(row=>row.productKey)).size!==record.items.length){
        if(confirm("This Job Order contains repeated normalized product codes. Merge identical lines? Choose Cancel to keep the separate lines.")) record={...record,items:mergeLines(record.items)};
        else notify("Repeated product codes will remain on separate lines.");
      }
      const jo=await reviewAllocationChange(approval=>saveOrder(record,approval));
      if(!jo) return;
      await refresh();load(jo.id,"edit");listing();
      notify("Job Order "+jo.number+" saved.");
    });
  }
  function rows(){
    const {start,end,search,status}=formData(filter);
    return summaries(data).filter(row=>inRange(row.issueDate,start,end) && row.number.toLowerCase().includes(str(search).toLowerCase()) && (!status||status===row.status)).sort((a,b)=>b.issueDate.localeCompare(a.issueDate)||b.sequence-a.sequence);
  }
  function listing(){
    root.querySelector("#listing").innerHTML=table(["Job Order No.","Issue Date","Issued By","Order Category","Total Items","Planned Qty","Allocated Welding Qty","Balance Qty","Status","Actions"],rows().map(row=>[
      '<strong>'+esc(row.number)+'</strong>'+(row.demo?' '+badge("DEMO","warn"):""),esc(fmtDate(row.issueDate)),esc(row.issuedBy),esc(row.category),
      num(row.count),num(row.plannedQty),num(row.allocated),num(row.plannedQty-row.allocated),
      badge(row.status,row.cancelledAt?"bad":row.status==="Welding Completed"?"good":""),
      '<div class="actions">'+button("View","view","mini secondary",actionId(row.id))+(!row.cancelledAt?button("Edit","edit","mini secondary",actionId(row.id)):"")+button("Copy","copy","mini bare",actionId(row.id))+button("Export","export","mini bare",actionId(row.id))+(!row.cancelledAt?button("Cancel JO","cancel","mini danger",actionId(row.id)):"")+'</div>'
    ]),"No saved Job Orders match these filters.","table-scroll");
  }
  function load(id,view){
    const jo=data.jobOrders.find(row=>row.id===id);
    if(!jo) throw new Error("Job Order was not found.");
    const items=data.jobOrderItems.filter(row=>row.joId===id&&!row.retiredAt).sort((a,b)=>a.position-b.position).map(row=>({...row,refs:data.salesOrderReferences.filter(ref=>ref.itemId===row.id).map(ref=>({...ref}))}));
    draft={...jo,items};active=0;mode=view;keyboardAddedItem=undefined;
    if(view==="copy"){
      draft={...blankOrder(),issuedBy:jo.issuedBy,category:jo.category,customer:jo.customer,remarks:jo.remarks,demo:jo.demo,items:items.map(row=>({...blankItem(),productCode:row.productCode,qty:row.qty,refs:row.refs.map(ref=>({...ref,id:uid()}))}))};
      mode="edit";
    }
    editorView();
  }
  filter.oninput=listing;
  filter.onsubmit=event=>event.preventDefault();
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    const {action,id}=control.dataset;
    capture();
    if(["view","edit","copy"].includes(action)){
      load(id,action);editor.scrollIntoView({block:"start",behavior:"smooth"});return;
    }
    if(action==="export"){
      const jo=summaries(data).find(row=>row.id===id);
      const items=data.jobOrderItems.filter(row=>row.joId===id&&!row.retiredAt).sort((a,b)=>a.position-b.position);
      const refs=data.salesOrderReferences.filter(row=>row.joId===id);
      await exportTables("JO-"+jo.number,[
        {title:"Job Order",notes:[jo.demo?"DEMONSTRATION DATA":"JUN Production Job Order"],headers:["Job Order No.","Issue Date","Issued By","Category","Customer / SO","Target Date","Remarks","Planned Qty","Status"],rows:[[jo.number,fmtDate(jo.issueDate),jo.issuedBy,jo.category,jo.customer,fmtDate(jo.target),jo.remarks,jo.plannedQty,jo.status]]},
        {title:"Items",headers:["No.","Product Code","Qty"],rows:items.map(row=>[row.position,row.productCode,row.qty])},
        {title:"Customer references",headers:["Item","Customer","SO Reference","Quantity"],rows:refs.map(row=>[items.find(item=>item.id===row.itemId)?.position,row.customer,row.so,row.qty])}
      ]);
      return;
    }
    if(action==="cancel"){
      const jo=data.jobOrders.find(row=>row.id===id);
      if(!confirm("Are you sure you want to cancel this Job Order?")) return;
      const cancelled=await reviewAllocationChange(approval=>cancelOrder(jo,approval));
      if(!cancelled) return;
      await refresh();listing();
      if(draft.id===id) load(id,"view");
      notify("Job Order cancelled. Available welding quantities were reallocated and prior versions were kept.");
      return;
    }
    if(action==="demo"){
      if(!confirm("Save the demonstration Job Order in this browser? The order is marked DEMO and excluded from FIFO.")) return;
      const jo=await saveOrder({...blankOrder(),number:demoNumber,issueDate:"2026-11-04",issuedBy:"DEMONSTRATION",demo:true,items:demoItems.map(([productCode,qty])=>({...blankItem(),productCode,qty}))});
      await refresh();load(jo.id,"view");listing();notify("Demonstration Job Order saved.");return;
    }
    if(["new","clear","close"].includes(action)){
      if(action!=="close" && !confirm("Start a blank entry? Unsaved edits in this form will be cleared.")) return;
      if(action==="close" && !confirm("Discard unsaved changes to this entry?")) return;
      draft=blankOrder();active=0;mode="edit";keyboardAddedItem=undefined;
    }
    if(action==="add-item"){draft.items.push(blankItem());active=draft.items.length-1;}
    if(action==="remove-item"){
      if(draft.items.length<=1) throw new Error("A Job Order needs at least one item.");
      if(!confirm("Remove the selected item from the draft?")) return;
      draft.items.splice(active,1);active=Math.min(active,draft.items.length-1);
    }
    if(action==="add-ref") draft.items[active].refs.push({id:uid(),customer:"",so:"",qty:""});
    if(action==="remove-ref") draft.items[active].refs.splice(Number(id),1);
    editorView();
  });
  const routingOrder=new URLSearchParams(location.search).get("routing");
  if(data.jobOrders.some(row=>row.id===routingOrder)){
    load(routingOrder,"view");
    editor.querySelector("#jo-routing").open=true;
  }else editorView();
  listing();
  watchProduction(guarded(async()=>{await refresh();listing();}));
}

