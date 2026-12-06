import {config} from "./database.js";
import {esc, setDateFormat, fmtDate, notify} from "./utils.js";
const groups=[
  ["Production Management",[
    ["dashboard","index.html","Dashboard","▦"],
    ["job-order","job-order.html","Batch Job Order","▤"],
    ["welding-output","welding-output.html","Welding Production Output","⚒"],
    ["fifo","fifo-allocation.html","FIFO Allocation","⇄"],
    ["form-export","form-export.html","Job Order Form Export","▧"]
  ]],["Master Data",[
    ["product-master","product-master.html","Product & SKU Master","◇"],
    ["bom","bom-master.html","Item BOM","▥"],
    ["process-routing","process-routing.html","Process Routing","☷"]
  ]],["System",[
    ["backup","data-management.html","Data Management","▣"],
    ["settings","settings.html","Settings","⚙"]
  ]]
];
const descriptions={
  dashboard:"Review job order progress, welding output and allocation activity.",
  "job-order":"Create and manage consolidated production orders with multiple items.",
  "welding-output":"Review monthly workbook imports and analyze daily production records.",
  fifo:"Preview and confirm welding quantity allocations in issue-date order.",
  "form-export":"Prepare the controlled Job Order form for Excel export or printing.",
  "product-master":"Maintain product families, SKU details and drawing references.",
  bom:"Maintain product-specific revisions and calculate planned component requirements.",
  "process-routing":"Define processes and sequence them for individual products.",
  backup:"Back up the browser database, restore records and export register data.",
  settings:"Configure company identity, form defaults and backup reminders."
};
const page=document.body.dataset.page;
const title=groups.flatMap(([,links])=>links).find(link=>link[0]===page)[2];
const shell=document.querySelector("#shell");
shell.addEventListener("input",event=>{
  const search=event.target;
  if(!search.matches("[data-select-search]")) return;
  const select=search.parentElement.querySelector("select");
  const query=search.value.trim().toLowerCase();
  for(const option of select.options) option.hidden=Boolean(option.value&&!option.selected&&!option.textContent.toLowerCase().includes(query));
});
const fallback={company:"JUN MANUFACTURING SDN. BHD.",system:"Production Job Order System",logo:""};
function render(cfg){
  shell.innerHTML='<div class="layout"><aside class="sidebar" id="sidebar"><a class="brand" href="./index.html"><img alt="" src="'+esc(cfg.logo||"./assets/logo.png")+'"><span><strong>'+esc(cfg.company)+'</strong><small>Production management</small></span></a><nav aria-label="Main navigation">'+groups.map(([group,links])=>'<div class="nav-group"><span class="nav-label">'+group+'</span>'+links.map(([id,url,name,icon])=>'<a class="nav-link" href="./'+url+'" aria-label="'+esc(name)+'" title="'+esc(name)+'" '+(id===page?'aria-current="page"':"")+'><span class="icon" aria-hidden="true">'+icon+'</span><span>'+esc(name)+'</span></a>').join("")+'</div>').join("")+'</nav><div class="sidebar-footer">JUN · Version 1</div></aside><header class="topbar"><button id="toggle-nav" type="button" class="bare mini" aria-label="Toggle navigation" aria-controls="sidebar"><span class="icon" aria-hidden="true">☰</span></button><strong>'+esc(cfg.system)+'</strong><span class="local">Browser storage</span></header><main id="content" class="main" tabindex="-1"><div class="page-head"><div><h1>'+esc(title)+'</h1><p>'+esc(descriptions[page])+'</p></div></div><div id="module" aria-busy="true"><p class="empty">Loading records…</p></div></main></div><div id="toast" class="toast" role="status" hidden></div><div id="busy" class="busy" role="status" hidden><span></span></div>';
  const layout=shell.querySelector(".layout");
  const toggle=shell.querySelector("#toggle-nav");
  const mobile=matchMedia("(max-width:760px)");
  try{layout.classList.toggle("collapsed",localStorage.getItem("jun-nav-collapsed")==="true");}catch{}
  const update=()=>toggle.setAttribute("aria-expanded",String(mobile.matches ? layout.classList.contains("mobile-open") : !layout.classList.contains("collapsed")));
  update();
  mobile.addEventListener("change",update);
  toggle.onclick=()=>{
    if(mobile.matches) layout.classList.toggle("mobile-open");
    else {
      layout.classList.toggle("collapsed");
      try{localStorage.setItem("jun-nav-collapsed",String(layout.classList.contains("collapsed")));}catch{}
    }
    update();
  };
  shell.querySelector(".brand img").onerror=event=>{ event.currentTarget.hidden=true; };
  if(cfg.backupDays && page==="dashboard" && (!cfg.backupAt || Date.now()-Date.parse(cfg.backupAt)>cfg.backupDays*86400000)){
    const message=document.createElement("div");
    message.className="notice warn";
    message.innerHTML='Backup reminder. '+(cfg.backupAt?'Last backup '+esc(fmtDate(cfg.backupAt))+'. ':'')+'<a href="./data-management.html">Open Data Management</a>';
    shell.querySelector("#module").before(message);
  }
}
async function start(){
  try{
    const cfg=await config();
    setDateFormat(cfg.dateFormat);
    render(cfg);
    const target=shell.querySelector("#module");
    if(["dashboard","job-order","welding-output","fifo","form-export"].includes(page)){
      const {reconcileSavedAllocation}=await import("./fifo-engine.js");
      await reconcileSavedAllocation();
    }
    const module=await import("./"+page+".js");
    await module.mount(target,cfg);
    target.setAttribute("aria-busy","false");
  }catch(error){
    if(!shell.querySelector("#module")) render(fallback);
    const target=shell.querySelector("#module");
    target.textContent="This page could not load. "+error.message;
    target.setAttribute("aria-busy","false");
    notify(error.message,true);
    console.error(error);
  }
}
start();

