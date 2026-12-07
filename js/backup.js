import {stores, DB_VERSION, read, transaction, validateBackup, audit, stamped, changeInputs, confirmed, liveOutputs} from "./database.js";
import {esc, num, fmtDate, now, today, download, card, button, guarded, busy, exportTables, notify, actionId} from "./utils.js";

export const warning="Production data is stored locally in this browser. Clearing browser data, changing browser profiles, changing website origins or formatting the computer may result in data loss. Export regular backups.";
const exports=[
  ["jobOrders","Job Order Records"],
  ["productionOutputs","Production Output Records"],
  ["fifoAllocations","FIFO Records"],
  ["products","Product Master"],
  ["bomHeaders","BOM Master"],
  ["productionImports","Import History"]
];
export function registerSheets(name,data){
  const result=[];
  const includes={jobOrders:["jobOrderItems","salesOrderReferences"],bomHeaders:["bomItems"],fifoAllocations:["allocationVersions"],productionImports:["importExceptions"]};
  for(const store of [name,...(includes[name]??[])]){
    const source=data[store];
    const columns=[...new Set(source.flatMap(Object.keys))];
    result.push({title:store,headers:columns.length?columns:["Status"],rows:columns.length?source.map(row=>columns.map(key=>typeof row[key]==="object" && row[key]!==null ? JSON.stringify(row[key]):row[key]??"")):[]});
  }
  return result;
}
export async function mount(root){
  const render=async()=>{
    const data=await read(...stores);
    const cfg=data.settings.find(row=>row.id==="config");
    root.innerHTML='<p class="notice warn">'+esc(warning)+'</p>'+card("Database statistics",'<div class="metrics">'+[
      ["Saved Job Orders",data.jobOrders.length],["Current Job Order items",data.jobOrderItems.filter(row=>!row.retiredAt).length],
      ["Active Welding Output records",liveOutputs(data).length],["Current FIFO allocations",confirmed(data).length],
      ["Products",data.products.length],["BOM revisions",data.bomHeaders.length],["Database version",DB_VERSION],
      ["Last successful backup",cfg.backupAt?fmtDate(cfg.backupAt):"None"]
    ].map(([label,value])=>'<div class="card metric"><span>'+esc(label)+'</span><strong>'+esc(typeof value==="number"?num(value):value)+'</strong></div>').join("")+'</div>')+card("Backup and restore",'<p>Backup reminder '+(cfg.backupDays?'every '+cfg.backupDays+' days':'disabled')+'. <a href="./settings.html">Change reminder settings</a></p><div class="actions">'+button("Backup All Data to JSON","backup","primary")+'<label class="field">Select a JSON backup<input id="backup-file" type="file" accept=".json,application/json"></label>'+button("Restore Data from JSON","restore","danger")+'</div>')+card("Export registers",'<div class="actions">'+exports.map(([id,label])=>button("Export "+label,"export","secondary",actionId(id))).join("")+'</div>');
  };
  await render();
  root.onclick=guarded(async event=>{
    const control=event.target.closest("button[data-action]");
    if(!control) return;
    const {action,id}=control.dataset;
    if(action==="backup"){
      const stamp=now();
      const data=await read(...stores);
      const cfg=data.settings.find(row=>row.id==="config");
      cfg.backupAt=stamp;
      download(JSON.stringify({format:"JUN Job Order Backup",version:DB_VERSION,exportedAt:stamp,data},null,2),"JUN-backup-"+today()+".json","application/json");
      await transaction(["settings","auditLogs"],"readwrite",async tx=>{
        const old=await tx.get("settings","config");
        await tx.put("settings",stamped({...old,backupAt:stamp},old));
        await audit(tx,"Backup generated","config");
      });
      await render();
      notify("Backup download started.");
    }
    if(action==="restore"){
      const file=root.querySelector("#backup-file").files[0];
      if(!file) throw new Error("Select a JSON backup first.");
      let backup;
      try{backup=JSON.parse(await file.text());}catch{throw new Error("The selected file is not valid JSON.");}
      const data=validateBackup(backup);
      if(!confirm("Replace this browser’s JUN database with the selected backup containing "+data.jobOrders.length+" Job Orders? Back up current records first if you need them.")) return;
      await busy("Restoring backup…",()=>transaction(stores,"readwrite",async tx=>{
        for(const name of stores){
          await tx.clear(name);
          await Promise.all(data[name].map(row=>tx.add(name,row)));
        }
        const previous=await tx.get("settings","state");
        const version=await tx.get("allocationVersions",previous.activeVersion);
        const state=await changeInputs(tx);
        if(version?.inputToken===previous.inputToken) await tx.put("allocationVersions",{...version,inputToken:state.inputToken});
        await audit(tx,"Backup restored","config",{file:file.name,exportedAt:backup.exportedAt});
      }));
      await render();
      notify("Backup restored successfully.");
    }
    if(action==="export") await exportTables("JUN-"+id,registerSheets(id,await read(...stores)));
  });
}

