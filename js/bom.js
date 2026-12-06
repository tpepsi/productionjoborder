import {read, transaction, stamped, audit} from "./database.js";
import {esc, uid, now, str, normalize, integer, parseDate, today, num, fmtDate, sortText, key, field, selectField, searchableSelect, textArea, idOptions, card, table, button, actionId, formData, badge, guarded, notify, errorIf, exportTables} from "./utils.js";

const blankComponent=()=>({id:uid(),componentId:"",name:"",spec:"",qty:"",uom:"",processId:"",remarks:""});
const blankBom=()=>({productId:"",revision:"",effective:today(),remarks:"",status:"Draft",items:[blankComponent()]});
const decimals=/^(?:\d{1,12}(?:\.\d{1,8})?|\.\d{1,8})$/;
const scale=100000000n;
const toUnits=value=>{
  const [whole,fraction=""]=String(value).split(".");
  return BigInt(whole||0)*scale+BigInt(fraction.padEnd(8,"0")||0);
};
const fromUnits=value=>{
  const fraction=(value%scale).toString().padStart(8,"0").replace(/0+$/,"");
  return (value/scale).toString()+(fraction?"."+fraction:"");
};
export function computeRequirements(lines){
  const missing=[], parts=new Map();
  for(const line of lines){
    if(!line.bom){missing.push({productCode:line.productCode,qty:line.qty,reason:line.reason||"BOM Not Defined"});continue;}
    for(const row of line.components){
      const id=key(row.componentSku.toUpperCase(),str(row.spec),row.uom,row.processId??"");
      const existing=parts.get(id);
      const calculated=toUnits(row.qty)*BigInt(line.qty);
      if(existing){existing.required+=calculated;existing.products.add(line.productCode);}
      else parts.set(id,{...row,required:calculated,products:new Set([line.productCode])});
    }
  }
  return {missing,rows:[...parts.values()].map(row=>({...row,required:fromUnits(row.required),products:[...row.products]}))};
}
function eligibleBoms(jo,item,products,headers){
  const productKeys=new Map(products.map(product=>[product.id,product.productKey]));
  return headers.filter(bom=>bom.status==="Approved"&&bom.effective<=jo.issueDate&&
    (bom.productCode?normalize(bom.productCode):productKeys.get(bom.productId))===item.productKey);
}
export function orderBomLines(jo,items,products,headers,components){
  return items.map(item=>{
    const pinned=headers.find(row=>row.id===item.bomId);
    const eligible=eligibleBoms(jo,item,products,headers);
    const ambiguous=new Set(eligible.map(row=>row.productId)).size>1;
    const bom=pinned??(!ambiguous?eligible.sort((a,b)=>b.effective.localeCompare(a.effective)||String(b.updatedAt??"").localeCompare(String(a.updatedAt??""))||a.id.localeCompare(b.id))[0]:undefined);
    return {...item,bom,components:bom?components.filter(row=>row.bomId===bom.id):[],reason:ambiguous&&!pinned?"Multiple SKU matches. Select a specific BOM revision.":"BOM Not Defined"};
  });
}
export async function saveBom(draft,approve=false){
  const revision=str(draft.revision);
  errorIf(!draft.productId||!revision||!parseDate(draft.effective),"Select a finished product SKU and enter a revision and effective date.");
  errorIf(!draft.items.length,"Enter at least one BOM component.");
  const revisionKey=key(draft.productId,revision.toUpperCase());
  return transaction(["products","productFamilies","bomHeaders","bomItems","processes","auditLogs"],"readwrite",async tx=>{
    const old=draft.id?await tx.get("bomHeaders",draft.id):undefined;
    errorIf(draft.id&&(!old||old.updatedAt!==draft.updatedAt),"This revision changed. Reopen it before saving.");
    errorIf(old?.status==="Approved","Approved BOM revisions are locked. Create a new revision to make changes.");
    const product=await tx.get("products",draft.productId);
    errorIf(!product,"Select an existing product SKU.");
    const duplicate=await tx.find("bomHeaders","revisionKey",revisionKey);
    errorIf(duplicate&&duplicate.id!==old?.id,"This revision already exists for the product.");
    const family=await tx.get("productFamilies",product.familyId);
    errorIf(!family,"The product’s family is unavailable.");
    const header=stamped({id:old?.id??uid(),productId:product.id,sku:product.sku,productCode:product.productCode,familyId:family.id,familyName:family.name,
      revision,revisionKey,effective:draft.effective,remarks:draft.remarks,status:approve?"Approved":"Draft",approvedAt:approve?now():"",sourceBomId:draft.sourceBomId??""},old);
    const previousItems=old?await tx.by("bomItems","bomId",old.id):[];
    await tx.put("bomHeaders",header);
    await Promise.all(previousItems.map(row=>tx.del("bomItems",row.id)));
    const items=[];
    for(const [i,row] of draft.items.entries()){
      const component=row.componentId?await tx.get("products",row.componentId):null;
      const process=row.processId?await tx.get("processes",row.processId):null;
      errorIf(!component||component.id===product.id,"Select a valid component SKU on line "+(i+1)+". A product cannot be its own component.");
      errorIf(!str(row.name)||!str(row.uom)||!decimals.test(str(row.qty))||toUnits(row.qty)<=0n,"Enter a name, positive quantity (up to eight decimal places) and UOM on line "+(i+1)+".");
      errorIf(row.processId&&!process,"The applicable process on line "+(i+1)+" is unavailable.");
      const before=previousItems.find(item=>item.id===row.id);
      const saved=stamped({...row,bomId:header.id,componentSku:component.sku,qty:str(row.qty),uom:str(row.uom),spec:str(row.spec),processName:process?.name??"",position:i+1},before);
      await tx.add("bomItems",saved);
      items.push(saved);
    }
    await audit(tx,approve?"BOM revision approved":old?"BOM draft updated":"BOM draft created",header.id,{before:old,previousItems,after:header,items});
    return {...header,items};
  });
}
export async function applyBomRevisions(joId,choices){
  return transaction(["jobOrders","jobOrderItems","products","bomHeaders","auditLogs"],"readwrite",async tx=>{
    const jo=await tx.get("jobOrders",joId);
    errorIf(!jo||jo.cancelledAt||jo.demo,"Choose an active, non-demo Job Order.");
    let count=0;
    for(const [itemId,bomId] of Object.entries(choices)){
      if(!bomId) continue;
      const item=await tx.get("jobOrderItems",itemId);
      const bom=await tx.get("bomHeaders",bomId);
      const product=bom?await tx.get("products",bom.productId):null;
      errorIf(!item||item.joId!==joId||item.retiredAt||!bom||bom.status!=="Approved"||bom.effective>jo.issueDate||!product||normalize(bom.productCode)!==item.productKey,"A selected BOM is no longer eligible for its Job Order item.");
      if(item.bomId){
        errorIf(item.bomId!==bomId,"An applied BOM revision is locked for this item.");
        continue;
      }
      await tx.put("jobOrderItems",stamped({...item,bomId},item));
      await audit(tx,"BOM revision applied to Job Order item",jo.id,{itemId,bomId,revision:bom.revision});
      count++;
    }
    return count;
  });
}
export async function mount(root){
  const names=["products","productFamilies","processes","bomHeaders","bomItems","jobOrders","jobOrderItems"];
  let data=await read(...names),draft=blankBom(),calculator=null;
  root.innerHTML='<div id="bom-editor"></div><div id="bom-history"></div><div id="bom-calc"></div>';
  const editor=root.querySelector("#bom-editor"),history=root.querySelector("#bom-history"),calc=root.querySelector("#bom-calc");
  const productLabel=row=>row.sku+" · "+row.productCode;
  const headerLabel=row=>row.sku+" · "+row.revision+" ("+row.status+")";
  const allProducts=()=>[...data.products].sort((a,b)=>sortText(a.sku,b.sku));
  const headers=["No.","Component SKU","Component Name","Specification / Size","Qty per Finished Product","Unit of Measure","Applicable Process","Remarks"];
  const componentRows=bom=>bom.items.map((row,i)=>[i+1,row.componentSku,row.name,row.spec,row.qty,row.uom,row.processName,row.remarks]);
  function capture(){
    const form=editor.querySelector("#bom-form");
    if(!form||draft.status==="Approved") return;
    const values=formData(form);
    ["productId","revision","effective","remarks"].forEach(name=>{draft[name]=values[name]??draft[name];});
    draft.items.forEach((row,i)=>{for(const name of ["componentId","name","spec","qty","uom","processId","remarks"]) row[name]=values[name+"-"+i]??row[name];});
  }
  function open(id){
    const bom=data.bomHeaders.find(row=>row.id===id);
    errorIf(!bom,"BOM revision was not found.");
    draft={...bom,items:data.bomItems.filter(row=>row.bomId===id).sort((a,b)=>a.position-b.position).map(row=>({...row}))};
  }
  function renderEditor(){
    const products=allProducts(),product=products.find(row=>row.id===draft.productId),locked=draft.status==="Approved";
    const family=locked?draft.familyName:data.productFamilies.find(row=>row.id===product?.familyId)?.name;
    const rows=draft.items.map((row,i)=>{
      if(locked) return componentRows({items:[row]})[0].map((value,index)=>esc(index===0?i+1:value));
      const input=(name,label,attrs="")=>'<input name="'+name+'-'+i+'" aria-label="'+label+" "+(i+1)+'" value="'+esc(row[name])+'" '+attrs+'>';
      return [esc(i+1),searchableSelect('<select name="componentId-'+i+'" aria-label="Component SKU '+(i+1)+'" required>'+idOptions(products.filter(item=>item.id!==draft.productId),item=>item.sku,row.componentId)+'</select>',products.length,"Find component SKU"),
        input("name","Component Name","required"),input("spec","Specification / Size"),input("qty","Qty per Finished Product",'inputmode="decimal" required'),input("uom","Unit of Measure","required"),
        '<select name="processId-'+i+'" aria-label="Applicable Process '+(i+1)+'">'+idOptions(data.processes.filter(item=>item.active||item.id===row.processId),item=>item.name,row.processId,"Any process")+'</select>',
        input("remarks","Remarks"),button("Remove","remove-component","mini danger",actionId(i))];
    });
    const details='<div class="grid">'+searchableSelect(selectField("Finished Product SKU","productId",idOptions(products,productLabel,draft.productId),"required"),locked?0:products.length,"Find finished product")+
      field("BOM Revision","revision",draft.revision,"text","required")+field("Effective Date","effective",draft.effective,"date","required")+'</div>'+
      '<p class="muted">Product Code '+esc(locked?draft.productCode:product?.productCode??"—")+' · Product Family '+esc(family??"—")+'</p>'+textArea("Remarks","remarks",draft.remarks);
    editor.innerHTML=card(locked?"Approved BOM":"BOM editor",'<div class="actions">'+badge(draft.status,locked?"good":"warn")+button("Create BOM","new")+
      (draft.id?button("Create BOM Revision","revise")+button("Export BOM","export"):"")+'</div><form id="bom-form"><fieldset style="border:0;padding:0;margin:0;min-width:0" '+(locked?"disabled":"")+'>'+details+
      table(locked?headers:[...headers,"Actions"],rows,"No components added.")+'</fieldset>'+
      (!locked?'<div class="actions">'+button("Add Component","add-component")+'<button class="primary">Save BOM Draft</button><button class="secondary" name="approve" value="yes">Approve BOM Revision</button></div>':"")+'</form>'+
      '<div class="actions">'+selectField("Source BOM Revision","copy-bom",idOptions(data.bomHeaders,headerLabel,undefined,"Choose a revision"))+button("Copy BOM from Another Product","copy")+'</div>');
    const form=editor.querySelector("#bom-form");
    if(!locked){
      form.onchange=event=>{
        capture();
        if(event.target.name==="productId"){renderEditor();return;}
        if(event.target.name.startsWith("componentId-")){
          const row=draft.items[Number(event.target.name.split("-")[1])];
          const product=data.products.find(item=>item.id===row.componentId);
          if(product){row.name=product.description||product.productCode;row.uom=product.uom;}
          renderEditor();
        }
      };
      form.onsubmit=guarded(async event=>{
        event.preventDefault();capture();
        const approve=event.submitter?.name==="approve";
        if(approve&&!confirm("Approve this BOM revision? Component details will be locked. Changes require a new revision.")) return;
        draft=await saveBom(draft,approve);
        data=await read(...names);renderEditor();renderHistory();renderCalc();
        notify(approve?"BOM revision approved.":"BOM draft saved.");
      });
    }
  }
  function renderHistory(){
    history.innerHTML=card("Saved BOM revisions",table(["Product SKU","Product Code","Product Family","Revision","Effective Date","Status","Actions"],
      [...data.bomHeaders].sort((a,b)=>sortText(a.sku,b.sku)||b.effective.localeCompare(a.effective)).map(row=>[
        esc(row.sku),esc(row.productCode),esc(row.familyName),esc(row.revision),esc(fmtDate(row.effective)),badge(row.status,row.status==="Approved"?"good":"warn"),
        button(row.status==="Draft"?"Edit Draft BOM":"View Revision","open","mini secondary",actionId(row.id))
      ]),"No BOM revisions saved.","table-scroll"));
  }
  const outputs=["Component SKU","Component Name","Specification / Size","Required Qty","UOM","Applicable Process","Products"];
  const calculationRows=result=>result.rows.map(row=>[row.componentSku,row.name,row.spec,row.required,row.uom,row.processName,row.products.join(", ")]);
  function renderCalc(){
    const chosen=calculator?.joId??"";
    const orders=data.jobOrders.filter(row=>!row.cancelledAt&&!row.demo);
    const jo=data.jobOrders.find(row=>row.id===chosen);
    const items=jo?data.jobOrderItems.filter(item=>item.joId===jo.id&&!item.retiredAt).sort((a,b)=>a.position-b.position):[];
    const lines=jo?orderBomLines(jo,items,data.products,data.bomHeaders,data.bomItems):[];
    const revisions=lines.map(row=>{
      const choices=eligibleBoms(jo,row,data.products,data.bomHeaders);
      return [esc(row.productCode),esc(num(row.qty)),row.bomId?esc(headerLabel(row.bom))+' '+badge("Applied","good"):
        '<select aria-label="BOM revision for '+esc(row.productCode)+'" data-bom-item="'+esc(row.id)+'">'+idOptions(choices,headerLabel,calculator?.choices?.[row.id]??row.bom?.id,"BOM Not Defined")+'</select>'];
    });
    const result=calculator?.result;
    calc.innerHTML=card("Calculate required components",'<p>Requirements are planned quantities using the selected BOM revisions.</p><form id="bom-calc-form"><div class="grid">'+
      selectField("Job Order","jo",idOptions(orders,row=>row.number,chosen,"Single BOM calculation"))+
      (!jo?field("Planned Finished Product Qty","qty",calculator?.qty??"1","number","min=1 step=1 required"):"")+
      '</div>'+(jo?table(["Product Code","Planned Qty","BOM Revision"],revisions):'<p class="muted">Single product calculation uses the BOM open in the editor.</p>')+
      '<div class="actions"><button class="primary">Calculate Required Components</button>'+(jo?button("Apply BOM Revisions to Job Order","apply-bom"):"")+(result?button("Export Requirements","export-req"):"")+'</div></form>'+
      (result?table(outputs,calculationRows(result).map(row=>row.map(esc)),"No component requirements were generated."):"")+
      (result?.missing.length?table(["Product Code","Planned Qty","BOM Status"],result.missing.map(row=>[esc(row.productCode),num(row.qty),badge(row.reason,"warn")])):""));
    const form=calc.querySelector("form");
    form.querySelector('[name="jo"]').onchange=event=>{calculator={joId:event.target.value,choices:{}};renderCalc();};
    form.onsubmit=guarded(event=>{
      event.preventDefault();
      if(jo){
        const choices=Object.fromEntries([...calc.querySelectorAll("[data-bom-item]")].map(node=>[node.dataset.bomItem,node.value]));
        const applied=lines.map(row=>{
          if(row.bomId) return row;
          const bom=data.bomHeaders.find(item=>item.id===choices[row.id]);
          return {...row,bom,components:bom?data.bomItems.filter(item=>item.bomId===bom.id):[]};
        });
        calculator={joId:jo.id,choices,result:computeRequirements(applied)};
      }else{
        const qty=formData(form).qty;
        errorIf(!draft.id||!integer(qty),"Save and open a BOM and enter a positive whole planned quantity.");
        const saved=data.bomHeaders.find(row=>row.id===draft.id);
        calculator={joId:"",qty,result:computeRequirements([{qty:Number(qty),productCode:saved.productCode,bom:saved,components:data.bomItems.filter(row=>row.bomId===saved.id)}])};
      }
      renderCalc();
    });
  }
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    capture();
    const {action,id}=control.dataset;
    if(action==="new") draft=blankBom();
    if(action==="open"){open(id);editor.scrollIntoView({behavior:"smooth"});}
    if(action==="add-component") draft.items.push(blankComponent());
    if(action==="remove-component"&&confirm("Remove this component from the BOM draft?")) draft.items.splice(Number(id),1);
    if(action==="revise"){
      draft={...blankBom(),productId:draft.productId,remarks:draft.remarks,sourceBomId:draft.id,items:draft.items.map(row=>({...row,id:uid()}))};
    }
    if(action==="copy"){
      const from=editor.querySelector('[name="copy-bom"]').value;
      errorIf(!from,"Select a BOM revision to copy.");
      if(draft.items.some(row=>row.componentId)&&!confirm("Replace the draft component list with the selected BOM?")) return;
      const target=draft.productId;
      draft={...blankBom(),productId:target,sourceBomId:from,items:data.bomItems.filter(row=>row.bomId===from).sort((a,b)=>a.position-b.position).map(row=>({...row,id:uid()}))};
    }
    if(action==="export"){
      const saved=data.bomHeaders.find(row=>row.id===draft.id);
      const items=data.bomItems.filter(row=>row.bomId===saved.id).sort((a,b)=>a.position-b.position);
      await exportTables("BOM-"+saved.sku+"-"+saved.revision,[{title:"BOM",notes:[saved.sku+" · "+saved.productCode+" · "+saved.familyName,"Revision "+saved.revision+" · "+saved.status+" · Effective "+fmtDate(saved.effective),saved.remarks],headers,rows:componentRows({items})}]);return;
    }
    if(action==="apply-bom"){
      const choices=Object.fromEntries([...calc.querySelectorAll("[data-bom-item]")].map(node=>[node.dataset.bomItem,node.value]));
      errorIf(!Object.values(choices).some(Boolean),"Choose an eligible approved BOM revision to apply.");
      if(!confirm("Apply these BOM revisions permanently to the corresponding Job Order items?")) return;
      const count=await applyBomRevisions(calculator.joId,choices);
      data=await read(...names);calculator={joId:calculator.joId,choices:{}};
      renderCalc();notify(count+" BOM revision(s) applied.");return;
    }
    if(action==="export-req"){
      const result=calculator.result;
      await exportTables("JUN-component-requirements",[{title:"Planned Requirements",headers:outputs,rows:calculationRows(result)},
        {title:"Missing BOM",headers:["Product Code","Qty","Status"],rows:result.missing.map(row=>[row.productCode,row.qty,row.reason])}]);return;
    }
    renderEditor();renderCalc();
  });
  renderEditor();renderHistory();renderCalc();
}

