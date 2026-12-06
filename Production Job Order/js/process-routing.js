import {read, transaction, stamped, audit} from "./database.js";
import {esc, uid, str, sortText, field, selectField, searchableSelect, textArea, idOptions, options, datalist, card, table, button, actionId, formData, badge, guarded, notify, errorIf} from "./utils.js";

const blankProcess=()=>({code:"",name:"",description:"",criteria:"",active:true});
const blankStep=()=>({id:uid(),processId:"",component:"",remarks:""});
export async function mount(root){
  let data,processDraft=blankProcess(),route={productId:"",steps:[]};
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
    route.steps.forEach((row,i)=>{
      row.processId=values["process-"+i];
      row.component=values["component-"+i];
      row.remarks=values["remarks-"+i];
    });
  }
  function loadRoute(id){
    const saved=data.processRouting.find(row=>row.productId===id);
    route=saved?{...saved,steps:saved.steps.map(row=>({...row}))}:{productId:id,steps:[]};
  }
  function renderRouting(){
    const product=data.products.find(row=>row.id===route.productId);
    const sorted=[...data.products].sort((a,b)=>sortText(a.sku,b.sku));
    const routeHeaders=["Sequence","Process Name","Applicable Component","Remarks","Actions"];
    routing.innerHTML=card("Item-specific process routing",
      searchableSelect(selectField("Product SKU / Product Code","product",idOptions(sorted,productLabel,route.productId,"Select a product")),sorted.length,"Find product by SKU or code")+
      (product?'<p class="muted">Product Family '+esc(familyName(product.familyId))+'</p><form id="route-form">'+table(routeHeaders,route.steps.map((row,i)=>[
        esc(i+1),'<select aria-label="Process '+(i+1)+'" name="process-'+i+'" required>'+idOptions(data.processes.filter(item=>item.active||item.id===row.processId),item=>item.code+" · "+item.name+(item.active?"":" (Inactive)"),row.processId)+'</select>',
        '<input aria-label="Applicable Component '+(i+1)+'" name="component-'+i+'" list="routing-components" value="'+esc(row.component)+'">',
        '<input aria-label="Routing Remarks '+(i+1)+'" name="remarks-'+i+'" value="'+esc(row.remarks)+'">',
        '<div class="actions">'+button("Up","step-up","mini bare",actionId(i)+(i===0?" disabled":""))+button("Down","step-down","mini bare",actionId(i)+(i===route.steps.length-1?" disabled":""))+button("Remove","remove-step","mini danger",actionId(i))+'</div>'
      ]),"Add a process step to define a routing.")+datalist("routing-components",sorted.map(row=>row.sku))+
      '<div class="actions">'+button("Add Process Step","add-step")+'<button class="primary">Save Routing</button></div></form>'+
      '<div class="actions">'+selectField("Copy from product","copy-product",idOptions(data.processRouting.filter(row=>row.productId!==route.productId),row=>productLabel(sorted.find(product=>product.id===row.productId)),undefined,"Choose a saved routing"))+button("Copy Routing","copy-route")+'</div>':'<p class="empty">Select a product to configure its routing.</p>')+
      '<details><summary>Saved routings</summary>'+table(["Product","Family","Steps","Actions"],data.processRouting.map(row=>[
        esc(productLabel(sorted.find(item=>item.id===row.productId))),esc(familyName(row.familyId)),esc(row.steps.length),button("Open","open-route","mini secondary",actionId(row.productId))
      ]),"No product routings saved.")+'</details>');
    routing.querySelector('[name="product"]').onchange=event=>{loadRoute(event.target.value);renderRouting();};
    const form=routing.querySelector("#route-form");
    if(form){
      form.oninput=captureRoute;
      form.onsubmit=guarded(async event=>{
        event.preventDefault();captureRoute();
        errorIf(!route.steps.length,"Add at least one process step.");
        await transaction(["productFamilies","processes","products","processRouting","auditLogs"],"readwrite",async tx=>{
          const product=await tx.get("products",route.productId);
          errorIf(!product||!await tx.get("productFamilies",product.familyId),"This product or family is unavailable.");
          const old=await tx.find("processRouting","productId",route.productId);
          errorIf((old?.updatedAt??"")!==(route.updatedAt??""),"The routing changed. Reopen it before saving.");
          for(const step of route.steps) errorIf(!step.processId||!await tx.get("processes",step.processId),"Select a valid process for each routing step.");
          const saved=stamped({id:old?.id??uid(),productId:product.id,familyId:product.familyId,steps:route.steps.map((step,i)=>({...step,sequence:i+1}))},old);
          await tx.put("processRouting",saved);
          await audit(tx,old?"Routing revised":"Routing created",saved.id,{before:old,after:saved});
        });
        await refresh();loadRoute(product.id);renderRouting();notify("Routing saved.");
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
      const source=data.processRouting.find(row=>row.productId===routing.querySelector('[name="copy-product"]').value);
      errorIf(!source,"Select a routing to copy.");
      if(route.steps.length&&!confirm("Replace the routing draft with the selected steps?")) return;
      route.steps=source.steps.map(row=>({...row,id:uid()}));
    }
    renderRouting();
  });
  renderProcess();renderRouting();
}

