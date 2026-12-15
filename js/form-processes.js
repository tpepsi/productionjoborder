import {controlItem} from "./form-document.js";
import {processesForItem, isFinalProcess, isWeldingProcess} from "./routing-revision.js";
import {errorIf, key, str} from "./utils.js";

const templates={
  "Door Frame":["Roll Forming","Punching","Laser Cutting","Bending","Spot Welding","Welding","Grinding","Assembly","Painting"],
  "Window Frame":["Roll Forming","Punching","Bending","Punching of Round Bar/Pipe","Laser Cutting of Pipe","Welding","Grinding","Assembly & QC","Paint Coating"]
};
const controls={"Roll Forming":"Appearance, Thickness, Length",Welding:"Appearance, Angle","Assembly & QC":"Length, Width"};
export const categories=Object.keys(templates);
const nameKey=name=>str(name).toLowerCase();

function formRow(process,criteria,selected=true){
  return {...process,originalName:process.originalName??process.name,selected,criteria,criteriaReference:process.criteriaReference??process.criteria??"",
    welding:isWeldingProcess(process),final:isFinalProcess(process)};
}

export function initialRoute(item,selection,mapping,catalog,manual){
  const active=processesForItem(item,selection,mapping);
  const choices=new Map(active.map(row=>[row.id,row]));
  if(!item.routingSnapshot){
    for(const row of catalog) if(!choices.has(row.id)&&!isFinalProcess(row)) choices.set(row.id,row);
  }
  const rows=[...choices.values()].map(row=>formRow(row,controlItem(row,manual[key(item.id,row.id)]),active.includes(row)));
  return {version:item.routingSnapshot?.version??"",productKey:item.productKey,category:"",rows};
}

// Keep record IDs from the item's routing and actuals, even for processes outside Process Master.
function findProcess(name,sources){
  return sources.find(row=>nameKey(row.originalName??row.name)===nameKey(name));
}

export function categoryRoute(route,category,sources){
  const rows=templates[category].map(name=>{
    const source=findProcess(name,sources)??{id:"form-"+nameKey(name)};
    return formRow({...source,name},controls[name]??"Appearance");
  });
  return {...route,category,rows};
}

export function addProcess(route,name,sources){
  name=str(name);
  errorIf(!name,"Enter a process name.");
  const existing=route.rows.find(row=>nameKey(row.name)===nameKey(name));
  if(existing){
    errorIf(existing.selected,"This process is already selected.");
    existing.selected=true;
    return;
  }
  const source=findProcess(name,sources)??{id:"form-"+nameKey(name)};
  errorIf(route.rows.some(row=>row.id===source.id),"This process is already in the list under another name.");
  route.rows.push(formRow({...source,name},"Appearance"));
}

export function changeProcesses(route,action,id){
  const rows=route.rows;
  const index=rows.findIndex(row=>row.id===id);
  if(action==="all-processes"||action==="clear-processes"){
    for(const row of rows) row.selected=action==="all-processes";
  }else if(index>=0){
    if(action==="remove-process") rows.splice(index,1);
    if(action==="process-up"&&index>0) rows.splice(index-1,0,...rows.splice(index,1));
    if(action==="process-down"&&index<rows.length-1) rows.splice(index+1,0,...rows.splice(index,1));
  }
}
