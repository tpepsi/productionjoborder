import {read, transaction, liveOutputs, stamped, audit} from "./database.js";
import {esc, uid, str, normalize, sortText, group, field, selectField, textArea, idOptions, options, card, table, button, actionId, formData, badge, guarded, notify, errorIf, exportTables} from "./utils.js";

export const itemCategories=["Finished Goods","Semi-Finished Goods","Component","Raw Material","Purchased Part"];
function blank(){return {sku:"",productCode:"",familyId:"",category:itemCategories[0],description:"",drawing:"",drawingRev:"",material:"",uom:"pcs",remarks:"",active:true};}
export async function saveProduct(form,previous){
  const sku=str(form.sku),skuKey=sku.toUpperCase(),productCode=String(form.productCode??"");
  errorIf(!sku||!normalize(productCode)||!str(form.uom),"Enter SKU, product code and unit of measure.");
  errorIf(!itemCategories.includes(form.category),"Select a valid item category.");
  return transaction(["products","components","productFamilies","auditLogs"],"readwrite",async tx=>{
    const old=previous?.id?await tx.get("products",previous.id):undefined;
    errorIf(previous?.id && old?.updatedAt!==previous.updatedAt,"This SKU changed. Reopen it and try again.");
    const family=await tx.get("productFamilies",form.familyId);
    errorIf(!family,"Select a saved product family.");
    const duplicate=await tx.find("products","skuKey",skuKey);
    errorIf(duplicate&&duplicate.id!==old?.id,"This SKU already exists.");
    const item=stamped({...form,id:old?.id??uid(),sku,skuKey,productCode,productKey:normalize(productCode),uom:str(form.uom),active:form.active===true||form.active==="Active"},old);
    await tx.put("products",item);
    if(item.category!=="Finished Goods"||await tx.get("components",item.id)){
      await tx.put("components",stamped({id:item.id,productId:item.id,sku:item.sku,skuKey:item.skuKey,name:item.description||item.productCode,uom:item.uom,active:item.active&&item.category!=="Finished Goods"},await tx.get("components",item.id)));
    }
    await audit(tx,old?"Product updated":"Product created",item.id,{before:old,after:item});
    return item;
  });
}
export async function mount(root){
  let data,draft=blank(),familyDraft=null,filters={},unregisteredOnly=false;
  const refresh=async()=>{data=await read("products","productFamilies","jobOrderItems","productionOutputs","productionImports");};
  await refresh();
  root.innerHTML='<div id="product-edit"></div><div id="family-edit"></div>'+card("Product and SKU register",'<form id="sku-filters" class="grid"></form><div id="products"></div>')+'<div id="unregistered"></div>';
  const editor=root.querySelector("#product-edit"), families=root.querySelector("#family-edit"), filterForm=root.querySelector("#sku-filters"), list=root.querySelector("#products");
  function renderEditor(){
    editor.innerHTML=card(draft.id?"Edit Product":"Add Product",'<form id="sku-form">'+(draft.id?'<p class="muted">Product ID '+esc(draft.id)+'</p>':"")+'<div class="grid">'+
      field("Product SKU","sku",draft.sku,"text","required")+field("Product Code","productCode",draft.productCode,"text","required")+
      selectField("Product Family","familyId",idOptions(data.productFamilies,row=>row.name,draft.familyId),"required")+
      selectField("Item Category","category",options(itemCategories,draft.category))+
      field("Description","description",draft.description)+field("Drawing Number","drawing",draft.drawing)+field("Drawing Revision","drawingRev",draft.drawingRev)+
      field("Raw Material Specification","material",draft.material)+field("Unit of Measure","uom",draft.uom,"text","required")+
      selectField("Status","active",options(["Active","Inactive"],draft.active?"Active":"Inactive"))+'</div>'+textArea("Remarks","remarks",draft.remarks)+
      '<div class="actions"><button class="primary">'+(draft.id?"Save Product Changes":"Add Product")+'</button>'+button("New Product","new","bare")+'</div></form>');
    editor.querySelector("form").onsubmit=guarded(async event=>{
      event.preventDefault();
      draft=await saveProduct(formData(event.currentTarget),draft);
      await refresh();render();notify("Product saved.");
    });
  }
  function renderFamilies(){
    families.innerHTML=card("Product families",'<details '+(familyDraft?"open":"")+'><summary>Manage product families</summary><form id="family-form" class="actions">'+
      field("Family Name","name",familyDraft?.name??"","text","required")+'<button class="primary">'+(familyDraft?"Save Family Changes":"Add Family")+'</button>'+
      (familyDraft?button("Cancel","cancel-family","bare"):"")+'</form>'+table(["Family Name","Actions"],data.productFamilies.map(row=>[
        esc(row.name),button("Edit","edit-family","mini secondary",actionId(row.id))
      ]))+'</details>');
    families.querySelector("form").onsubmit=guarded(async event=>{
      event.preventDefault();const name=str(formData(event.currentTarget).name);
      errorIf(!name,"Enter a product family name.");
      await transaction(["productFamilies","auditLogs"],"readwrite",async tx=>{
        const old=familyDraft?.id?await tx.get("productFamilies",familyDraft.id):undefined;
        errorIf(familyDraft?.id && old?.updatedAt!==familyDraft.updatedAt,"This family changed. Reload the master list.");
        const nameKey=name.toUpperCase(),duplicate=await tx.find("productFamilies","nameKey",nameKey);
        errorIf(duplicate&&duplicate.id!==old?.id,"This product family already exists.");
        const row=stamped({id:old?.id??uid(),name,nameKey},old);
        await tx.put("productFamilies",row);
        await audit(tx,old?"Product family updated":"Product family added",row.id,{before:old,after:row});
      });
      familyDraft=null;await refresh();render();notify("Product family saved.");
    });
  }
  const headers=["Product ID","Product SKU","Product Code","Product Family","Item Category","Description","Drawing Number","Drawing Revision","Raw Material Specification","UOM","Remarks","Status"];
  const dataRows=rows=>rows.map(row=>[row.id,row.sku,row.productCode,data.productFamilies.find(family=>family.id===row.familyId)?.name,row.category,row.description,row.drawing,row.drawingRev,row.material,row.uom,row.remarks,row.active?"Active":"Inactive"]);
  function visible(){
    const query=str(filters.search).toUpperCase();
    return data.products.filter(row=>(!filters.family||row.familyId===filters.family)&&(!filters.category||row.category===filters.category)&&
      (!filters.status||(row.active?"Active":"Inactive")===filters.status)&&(!query||[row.sku,row.productCode,row.description,row.drawing].some(value=>String(value??"").toUpperCase().includes(query)))).sort((a,b)=>sortText(a.sku,b.sku));
  }
  function renderList(){
    const rows=visible();
    list.innerHTML='<div class="actions">'+button("Export Product Master","export")+'<span class="muted">'+rows.length+' matching products</span></div>'+
      table(["Product SKU","Product Code","Product Family","Item Category","Drawing","UOM","Status","Actions"],rows.map(row=>[
        esc(row.sku),esc(row.productCode),esc(data.productFamilies.find(family=>family.id===row.familyId)?.name),esc(row.category),
        esc([row.drawing,row.drawingRev].filter(Boolean).join(" · ")),esc(row.uom),badge(row.active?"Active":"Inactive",row.active?"good":"warn"),
        '<div class="actions">'+button("Edit","edit","mini secondary",actionId(row.id))+button("Copy","copy","mini bare",actionId(row.id))+'</div>'
      ]),"No products match these filters.","table-scroll");
  }
  function render(){
    renderEditor();renderFamilies();
    filterForm.innerHTML=field("Search","search",filters.search,"search")+selectField("Product Family","family",idOptions(data.productFamilies,row=>row.name,filters.family,"All families"))+
      selectField("Item Category","category",options(itemCategories,filters.category,"All categories"))+selectField("Status","status",options(["Active","Inactive"],filters.status,"All statuses"));
    renderList();
    const registered=new Set(data.products.map(row=>row.productKey));
    const observed=[...data.jobOrderItems.filter(row=>!row.retiredAt).map(row=>({...row,origin:"Job Orders"})),...liveOutputs(data).map(row=>({...row,origin:"Welding Output"}))];
    const missing=[...group(observed.filter(row=>!registered.has(row.productKey)),row=>row.productKey).values()].sort((a,b)=>sortText(a[0].productCode,b[0].productCode));
    root.querySelector("#unregistered").innerHTML=card("Unregistered production product codes",'<details '+(unregisteredOnly?"open":"")+'><summary>'+missing.length+' product codes from Job Orders and active imports</summary>'+
      table(["Product Code","Found In","Actions"],missing.map(rows=>[
        esc(rows[0].productCode),esc([...new Set(rows.map(row=>row.origin))].join(", ")),button("Register","register","mini secondary",actionId(rows[0].productCode))
      ]),"All observed product codes have a master entry.","table-scroll")+'</details>');
  }
  filterForm.oninput=()=>{filters=formData(filterForm);renderList();};
  filterForm.onsubmit=event=>event.preventDefault();
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    const {action,id}=control.dataset;
    if(action==="new") draft=blank();
    if(action==="edit"||action==="copy"){
      const item=data.products.find(row=>row.id===id);
      draft=action==="copy"?{...blank(),...Object.fromEntries(Object.keys(blank()).map(key=>[key,item[key]])),sku:""}:{...item};
    }
    if(action==="register"){
      unregisteredOnly=true;
      const casement=/^A1200X600\((?:FIXED|ESCAPE)\)$/.test(normalize(id));
      draft={...blank(),productCode:id,familyId:casement?data.productFamilies.find(family=>family.nameKey==="CASEMENT")?.id??"":""};
    }
    if(action==="edit-family"){familyDraft=data.productFamilies.find(row=>row.id===id);renderFamilies();return;}
    if(action==="cancel-family"){familyDraft=null;renderFamilies();return;}
    if(action==="export"){await exportTables("JUN-product-master",[{title:"Product Master",headers,rows:dataRows(visible())}]);return;}
    renderEditor();editor.scrollIntoView({behavior:"smooth",block:"start"});
  });
  render();
}

