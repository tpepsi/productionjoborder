import {read, transaction, stamped, audit} from "./database.js";
import {esc, uid, str, today, fmtDate, parseDate, sortText, field, selectField, searchableSelect, textArea, idOptions, options, datalist, card, table, button, actionId, formData, badge, guarded, notify, errorIf} from "./utils.js";
import {routingRevisions, routingStep, saveRoutingRevision, saveItemRouting} from "./routing-revision.js";

const blankProcess=()=>({code:"",name:"",description:"",criteria:"",active:true});
const blankStep=()=>({id:uid(),processId:"",component:"",remarks:""});
export async function mount(root){
  let data,processDraft=blankProcess(),route={productId:"",effectiveDate:today(),steps:[]};
  const refresh=async()=>{data=await read("processes","products","productFamilies","processRouting");};
  await refresh();
  root.innerHTML='<div id="process-master"></div><div id="routing"></div>';
  const processArea=root.querySelector("#process-master"), routing=root.querySelector("#routing");
  const familyName=id=>data.productFamilies.find(row=>row.id===id)?.name??"";
  const productLabel=row=>row.sku+" · "+row.productCode;
  function renderProcess(){
    const items=[...data.processes].sort((a,b)=>sortText(a.code,b.code));
    processArea.innerHTML=card("Process Master",'<form id="process-form"><div class="grid">'+field("Process Code","code",processDraft.code,"text","required")+
      field("Process Name","name",processDraft.name,"text","required")+field("Inspection Criteria Reference","criteria",processDraft.criteria)+
      selectField("Status","active",options(["Active","Inactive"],processDraft.active?"Active":"Inactive"))+'</div>'+textArea("Description","description",processDraft.description)+
      '<div class="actions"><button class="primary">'+(processDraft.id?"Save Process Changes":"Add Process")+'</button>'+button("New Process","new-process","bare")+'</div></form>'+
      table(["Code","Process","Description","Inspection Criteria Reference","Status","Actions"],items.map(row=>[
        esc(row.code),esc(row.name),esc(row.description),esc(row.criteria),badge(row.active?"Active":"Inactive",row.active?"good":"warn"),
        '<div class="actions">'+button("Edit","edit-process","mini secondary",actionId(row.id))+button(row.active?"Deactivate":"Activate","toggle-process","mini bare",actionId(row.id))+'</div>'
      ]),"No processes saved.","table-scroll"));
    processArea.querySelector("form").onsubmit=guarded(async event=>{
      event.preventDefault();
      const form=formData(event.currentTarget),code=str(form.code),name=str(form.name);
      errorIf(!code||!name,"Enter a process code and name.");
      processDraft=await transaction(["processes","auditLogs"],"readwrite",async tx=>{
        const old=processDraft.id?await tx.get("processes",processDraft.id):undefined;
        errorIf(processDraft.id&&old?.updatedAt!==processDraft.updatedAt,"This process changed. Reopen the record.");
        const codeKey=code.toUpperCase(),duplicate=await tx.find("processes","codeKey",codeKey);
        errorIf(duplicate&&duplicate.id!==old?.id,"This process code already exists.");
        const item=stamped({...form,id:old?.id??uid(),name,code,codeKey,active:form.active==="Active"},old);
        await tx.put("processes",item);
        await audit(tx,old?"Process updated":"Process added",item.id,{before:old,after:item});
        return item;
      });
      await refresh();renderProcess();renderRouting();notify("Process saved.");
    });
  }
  function captureRoute(){
    const form=routing.querySelector("#route-form");
    if(!form) return;
    const values=formData(form);
    route.effectiveDate=values.effectiveDate;
    route.steps.forEach((row,i)=>{
      row.processId=values["process-"+i];
      row.component=values["component-"+i];
      row.remarks=values["remarks-"+i];
    });
  }
  function loadRoute(id){
    const saved=data.processRouting.find(row=>row.productId===id);
    route=saved?{...saved,effectiveDate:[today(),saved.effectiveDate??""].sort().at(-1),steps:saved.steps.map(row=>({...row}))}:
      {productId:id,effectiveDate:today(),steps:[]};
  }
  function renderRouting(){
    const product=data.products.find(row=>row.id===route.productId);
    const sorted=[...data.products].sort((a,b)=>sortText(a.sku,b.sku));
    const revisions=routingRevisions(data.processRouting.find(row=>row.productId===route.productId));
    const routeHeaders=["Sequence","Process Name","Applicable Component","Remarks","Actions"];
    routing.innerHTML=card("Item-specific process routing",
      searchableSelect(selectField("Product SKU / Product Code","product",idOptions(sorted,productLabel,route.productId,"Select a product")),sorted.length,"Find product by SKU or code")+
      (product?'<p class="muted">Product Family '+esc(familyName(product.familyId))+'</p><form id="route-form"><div class="grid">'+
      field("New revision effective date","effectiveDate",route.effectiveDate,"date","required")+'</div>'+table(routeHeaders,route.steps.map((row,i)=>[
        esc(i+1),'<select aria-label="Process '+(i+1)+'" name="process-'+i+'" required>'+idOptions(data.processes.filter(item=>item.active||item.id===row.processId),item=>item.code+" · "+item.name+(item.active?"":" (Inactive)"),row.processId)+'</select>',
        '<input aria-label="Applicable Component '+(i+1)+'" name="component-'+i+'" list="routing-components" value="'+esc(row.component)+'">',
        '<input aria-label="Routing Remarks '+(i+1)+'" name="remarks-'+i+'" value="'+esc(row.remarks)+'">',
        '<div class="actions">'+button("Up","step-up","mini bare",actionId(i)+(i===0?" disabled":""))+button("Down","step-down","mini bare",actionId(i)+(i===route.steps.length-1?" disabled":""))+button("Remove","remove-step","mini danger",actionId(i))+'</div>'
      ]),"Add a process step to define a routing.")+datalist("routing-components",sorted.map(row=>row.sku))+
      '<div class="actions">'+button("Add Process Step","add-step")+'<button class="primary">Save Routing</button></div></form>'+
      '<div class="actions">'+selectField("Copy from product","copy-product",idOptions(data.processRouting.filter(row=>row.productId!==route.productId),row=>productLabel(sorted.find(product=>product.id===row.productId)),undefined,"Choose a saved routing"))+button("Copy Routing","copy-route")+'</div>'+
      '<details><summary>Routing revisions</summary>'+table(["Revision","Effective Date","Process Sequence"],revisions.map(row=>[
        esc(row.revision),esc(fmtDate(row.effectiveDate)),esc(row.steps.map(step=>step.sequence+". "+step.name).join(" · "))
      ]),"No dated revisions saved.")+'</details>':'<p class="empty">Select a product to configure its routing.</p>')+
      '<details><summary>Saved routings</summary>'+table(["Product","Family","Steps","Actions"],data.processRouting.map(row=>[
        esc(productLabel(sorted.find(item=>item.id===row.productId))),esc(familyName(row.familyId)),esc(row.steps.length),button("Open","open-route","mini secondary",actionId(row.productId))
      ]),"No product routings saved.")+'</details>');
    routing.querySelector('[name="product"]').onchange=event=>{loadRoute(event.target.value);renderRouting();};
    const form=routing.querySelector("#route-form");
    if(form){
      form.oninput=captureRoute;
      form.onsubmit=guarded(async event=>{
        event.preventDefault();captureRoute();
        const saved=await saveRoutingRevision(route);
        await refresh();loadRoute(product.id);renderRouting();notify("Routing "+saved.revision+" saved.");
      });
    }
  }
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    const {action,id}=control.dataset;
    if(action==="new-process"){processDraft=blankProcess();renderProcess();return;}
    if(action==="edit-process"){processDraft=data.processes.find(row=>row.id===id);renderProcess();processArea.scrollIntoView({behavior:"smooth"});return;}
    if(action==="toggle-process"){
      const initial=data.processes.find(row=>row.id===id);
      if(!confirm((initial.active?"Deactivate ":"Activate ")+initial.name+"? Saved routing and form records are retained.")) return;
      await transaction(["processes","auditLogs"],"readwrite",async tx=>{
        const old=await tx.get("processes",id);
        errorIf(!old||old.updatedAt!==initial.updatedAt,"This process changed. Reopen its record.");
        await tx.put("processes",stamped({...old,active:!old.active},old));
        await audit(tx,"Process status changed",id,{active:!old.active});
      });
      await refresh();
      if(processDraft.id===id) processDraft=data.processes.find(row=>row.id===id);
      renderProcess();renderRouting();return;
    }
    captureRoute();
    const index=Number(id);
    if(action==="add-step") route.steps.push(blankStep());
    if(action==="remove-step"&&confirm("Remove this step from the routing draft?")) route.steps.splice(index,1);
    if(action==="step-up"||action==="step-down"){
      const target=index+(action==="step-up"?-1:1);
      if(target>=0&&target<route.steps.length) [route.steps[index],route.steps[target]]=[route.steps[target],route.steps[index]];
    }
    if(action==="open-route") loadRoute(id);
    if(action==="copy-route"){
      const source=data.processRouting.find(row=>row.id===routing.querySelector('[name="copy-product"]').value);
      errorIf(!source,"Select a routing to copy.");
      if(route.steps.length&&!confirm("Replace the routing draft with the selected steps?")) return;
      route.steps=source.steps.map(row=>({...row,id:uid()}));
    }
    renderRouting();
  });
  renderProcess();renderRouting();
}

export async function mountItemRouting(root,joId,onSave){
  const {jo,items,logs,products,processes,routes}=await transaction(
    ["jobOrders","jobOrderItems","auditLogs","products","processes","processRouting"],"readonly",async tx=>{
      const [jo,items,logs,products,processes,routes]=await Promise.all([
        tx.get("jobOrders",joId),tx.by("jobOrderItems","joId",joId),tx.by("auditLogs","entityId",joId),
        tx.all("products"),tx.all("processes"),tx.all("processRouting")
      ]);
      return {jo,items:items.filter(row=>!row.retiredAt).sort((a,b)=>a.position-b.position),logs,products,processes,routes};
    });
  let order=jo,item,draft,reason="";
  const itemLabel=row=>"Item "+row.position+" · "+row.productCode;
  const clone=source=>({...source,steps:source.steps.map(step=>({...step}))});
  function load(id){
    item=items.find(row=>row.id===id);
    draft=clone(item.routingSnapshot??{revision:"",effectiveDate:"",steps:[]});
    reason="";
    render();
  }
  function candidates(){
    return products.filter(row=>row.productKey===item.productKey).flatMap(product=>{
      const route=routes.find(row=>row.productId===product.id);
      return routingRevisions(route).filter(row=>row.effectiveDate<=parseDate(order.issueDate)).map(row=>
        ({...row,id:route.id+"/"+row.revision,routingId:route.id,sku:product.sku}));
    });
  }
  function capture(){
    const form=root.querySelector("form");
    if(!form) return;
    const values=formData(form);
    reason=values.reason;
    if(!item.routingSnapshot){
      draft.revision=values.revision;
      draft.effectiveDate=values.effectiveDate;
    }
    for(const [i,step] of draft.steps.entries()){
      step.name=values["step-name-"+i];
      step.criteria=values["step-criteria-"+i];
    }
  }
  function render(){
    const changes=logs.filter(row=>row.detail?.itemId===item.id&&row.action.includes("routing"))
      .sort((a,b)=>b.createdAt.localeCompare(a.createdAt));
    const version=item.routingSnapshot;
    const choices=candidates();
    const steps=table(["Sequence","Process Name","Inspection Criteria",...(order.cancelledAt?[]:["Actions"])],draft.steps.map((step,i)=>[
      esc(i+1),order.cancelledAt?esc(step.name):field("Process "+(i+1),"step-name-"+i,step.name,"text","required"),
      order.cancelledAt?esc(step.criteria):field("Criteria "+(i+1),"step-criteria-"+i,step.criteria),
      ...(order.cancelledAt?[]:['<div class="actions">'+button("Up","item-up","mini bare",actionId(i)+(i===0?" disabled":""))+
        button("Down","item-down","mini bare",actionId(i)+(i===draft.steps.length-1?" disabled":""))+
        button("Remove","item-remove","mini danger",actionId(i))+'</div>'])
    ]),"No routing steps for this item.");
    const heading=version?'<p>'+esc(version.revision+" · Effective "+fmtDate(version.effectiveDate)+(version.amendedAt?" · JO-specific changes":""))+'</p>':
      '<p class="notice warn">Routing snapshot missing. Confirm the revision from verified historical information.</p>';
    const revisionFields=version?"":'<div class="grid">'+field("Routing Revision","revision",draft.revision,"text","required")+
      field("Effective Date","effectiveDate",draft.effectiveDate,"date","required")+'</div>';
    const historical=!version&&choices.length?'<div class="actions">'+selectField("Dated revision","historical-revision",idOptions(choices,row=>
      row.sku+" · "+row.revision+" · "+fmtDate(row.effectiveDate),undefined,"Choose a revision to review"))+button("Review Revision","item-review")+'</div>':"";
    root.innerHTML=selectField("Job Order item","routing-item",idOptions(items,itemLabel,item.id))+heading+
      (order.cancelledAt?steps:historical+'<form>'+revisionFields+steps+'<div class="actions">'+
        selectField("Process to add","routing-process",idOptions(processes.filter(row=>row.active),row=>row.name,undefined,"Enter a custom process"))+
        button("Add Process","item-add")+'</div>'+field("Reason / verification reference","reason",reason,"text","required")+
        '<div class="actions"><button class="primary">'+(version?"Save JO Routing Changes":"Confirm Historical Routing")+'</button></div></form>')+
      '<details><summary>Routing modification history</summary>'+table(["Date","Change","Reason","Routing Steps"],changes.map(row=>[
        esc(fmtDate(row.createdAt)),esc(row.action),esc(row.detail.reason),'<details><summary>Before and after</summary>'+[
          ["Before",row.detail.before],["After",row.detail.after]
        ].map(([label,value])=>'<p><strong>'+label+'</strong> '+esc(value?value.revision+" · "+fmtDate(value.effectiveDate):"—")+'</p>'+
          (value?.steps.length?'<ol>'+value.steps.map(step=>'<li>'+esc(step.name+(step.criteria?" · "+step.criteria:""))+'</li>').join("")+'</ol>':"")).join("")+'</details>'
      ]),"No JO-specific routing changes saved.")+'</details>';
    root.querySelector('[name="routing-item"]').onchange=event=>load(event.target.value);
    const form=root.querySelector("form");
    if(form) form.onsubmit=guarded(async event=>{
      event.preventDefault();capture();
      if(!item.routingSnapshot&&!confirm("Confirm this routing as historically applicable to "+itemLabel(item)+"?")) return;
      const result=await saveItemRouting(order,item,draft,reason);
      await onSave(result.jo);
      const refreshed=await transaction(["auditLogs"],"readonly",tx=>tx.by("auditLogs","entityId",joId));
      logs.splice(0,logs.length,...refreshed);
      order=result.jo;
      item.routingSnapshot=result.snapshot;
      load(item.id);
      notify("Job Order routing saved.");
    });
  }
  root.onclick=guarded(event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    event.stopPropagation();
    capture();
    const {action,id}=control.dataset,index=Number(id);
    if(action==="item-review"){
      const revision=candidates().find(row=>row.id===root.querySelector('[name="historical-revision"]').value);
      errorIf(!revision,"Choose a dated revision to review.");
      draft=clone(revision);
    }
    if(action==="item-add"){
      const processId=root.querySelector('[name="routing-process"]').value;
      const process=processes.find(row=>row.id===processId);
      draft.steps.push(process?routingStep({id:uid()},process):{id:uid(),name:"",criteria:""});
    }
    if(action==="item-remove") draft.steps.splice(index,1);
    if(action==="item-up"||action==="item-down"){
      const target=index+(action==="item-up"?-1:1);
      if(target>=0&&target<draft.steps.length) [draft.steps[index],draft.steps[target]]=[draft.steps[target],draft.steps[index]];
    }
    render();
  });
  if(items.length) load(items[0].id);
  else root.textContent="This Job Order has no active items.";
}

