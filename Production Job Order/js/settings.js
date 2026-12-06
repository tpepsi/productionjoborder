import {defaults, read, transaction, audit, stamped} from "./database.js";
import {esc, field, options, selectField, card, formData, guarded, notify, errorIf, button} from "./utils.js";

export function imageData(file){
  return new Promise((resolve,reject)=>{
    if(!file || !["image/png","image/jpeg"].includes(file.type) || file.size>3*1024*1024){
      reject(new Error("Choose a PNG or JPEG logo up to 3 MB."));
      return;
    }
    const reader=new FileReader();
    reader.onerror=()=>reject(new Error("The logo could not be read."));
    reader.onload=()=>{
      const image=new Image();
      image.onerror=()=>reject(new Error("The file is not a readable logo image."));
      image.onload=()=>resolve(reader.result);
      image.src=reader.result;
    };
    reader.readAsDataURL(file);
  });
}
export async function mount(root,cfg){
  const {processes}=await read("processes");
  let logo=cfg.logo;
  root.innerHTML='<form id="settings-form">'+card("Company and document control",'<div class="grid">'+field("Company Name","company",cfg.company,"text","required")+field("System Name","system",cfg.system,"text","required")+field("Form Title","title",cfg.title,"text","required")+field("Form Number","formNumber",cfg.formNumber,"text","required")+field("Form Revision","formRevision",cfg.formRevision,"text","required")+'</div><div class="actions"><img id="logo-preview" width="92" height="55" style="object-fit:contain" alt="Company logo"><label class="field">Company Logo<input type="file" accept="image/png,image/jpeg" id="logo-file"></label>'+button("Use supplied logo","reset-logo")+'</div>')+card("Form defaults",'<div class="grid">'+selectField("Default Paper Size","paper",options(["A4 Portrait","Letter Portrait"],cfg.paper))+field("Default Font","font",cfg.font,"text","required maxlength=64")+field("Default Font Size (pt)","fontSize",cfg.fontSize,"number","required min=9 max=20 step=1")+field("Default Raw Material Blank Rows","blankRows",cfg.blankRows,"number","required min=0 max=50 step=1")+selectField("Date Display Format","dateFormat",options(["DD/MM/YYYY","YYYY-MM-DD","DD MMM YYYY"],cfg.dateFormat))+'</div><details><summary>Default Process List</summary><div class="grid">'+processes.filter(row=>row.active).sort((a,b)=>a.code.localeCompare(b.code)).map(row=>'<label class="checkbox"><input type="checkbox" name="defaultProcess" value="'+esc(row.id)+'" '+(cfg.defaultProcesses.includes(row.id)?"checked":"")+'>'+esc(row.name)+'</label>').join("")+'</div></details>')+card("Backup reminder",field("Remind after this many days (0 disables)","backupDays",cfg.backupDays,"number","required min=0 max=365 step=1"))+'<button class="primary">Save Settings</button></form>';
  const form=root.querySelector("form");
  const preview=root.querySelector("#logo-preview");
  const update=()=>{preview.src=logo || "./assets/logo.png";};
  update();
  root.querySelector("#logo-file").onchange=guarded(async event=>{
    if(!event.target.files[0]) return;
    logo=await imageData(event.target.files[0]);
    update();
  });
  root.querySelector("[data-action=reset-logo]").onclick=()=>{logo="";update();};
  form.onsubmit=guarded(async event=>{
    event.preventDefault();
    const data=formData(form);
    delete data.defaultProcess;
    ["company","system","title","formNumber","formRevision","font"].forEach(key=>{
      data[key]=data[key].trim();
      errorIf(!data[key],"Complete all required settings.");
    });
    for(const key of ["fontSize","blankRows","backupDays"]) data[key]=Number(data[key]);
    data.defaultProcesses=new FormData(form).getAll("defaultProcess");
    data.logo=logo;
    await transaction(["settings","auditLogs"],"readwrite",async tx=>{
      const old=await tx.get("settings","config");
      await tx.put("settings",stamped({...defaults,...old,...data,id:"config"},old));
      await audit(tx,"Settings updated","config");
    });
    notify("Settings saved. Navigation and display settings apply when a page is reopened.");
  });
}

