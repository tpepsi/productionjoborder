import {readFifo, liveOutputs, confirmed, stateOf, watchProduction} from "./database.js";
import {esc, fmtDate, num, sum, group, sortText, inRange, orderStatus, field, selectField, options, table, card, badge, empty, button, formData, guarded, errorIf} from "./utils.js";

const months=["January","February","March","April","May","June","July","August","September","October","November","December"];
export function dashboardSummary(data,filter={}){
  const dateMatch=date=>inRange(date,filter.start,filter.end)&&(!filter.year||date.slice(0,4)===filter.year)&&(!filter.month||Number(date.slice(5,7))===months.indexOf(filter.month)+1);
  const allocations=confirmed(data);
  const allByOutput=group(allocations,row=>row.outputId);
  const byJob=group(allocations,row=>row.joId);
  const orders=data.jobOrders.filter(row=>!row.demo&&dateMatch(row.issueDate)).map(jo=>{
    const allocated=sum(byJob.get(jo.id)??[]);
    const outstanding=Math.max(0,jo.plannedQty-allocated);
    return {...jo,allocated,outstanding,status:orderStatus(jo,allocated)};
  });
  const open=orders.filter(row=>!row.cancelledAt);
  const output=liveOutputs(data).filter(row=>dateMatch(row.date));
  return {orders,output,totalOrders:orders.length,planned:sum(open,"plannedQty"),production:sum(output),
    allocated:sum(open,"allocated"),outstanding:sum(open,"outstanding"),
    unallocated:output.reduce((total,row)=>total+Math.max(0,row.qty-sum(allByOutput.get(row.id)??[])),0),
    complete:open.filter(row=>row.status==="Welding Completed").length,pending:open.filter(row=>row.status!=="Welding Completed").length};
}
function chart(rows,field,format,emptyText){
  if(!rows.length) return empty(emptyText);
  const groups=[...group(rows,row=>row[field])].map(([name,items])=>[name,sum(items)]).sort(([a],[b])=>sortText(a,b));
  const highest=Math.max(...groups.map(([,qty])=>qty));
  return '<div class="table-scroll" role="list">'+groups.map(([name,qty])=>'<div class="bar" role="listitem"><span>'+esc(format(name))+'</span><div class="track" aria-hidden="true"><span style="width:'+qty/highest*100+'%"></span></div><strong class="num">'+num(qty)+'</strong></div>').join("")+'</div>';
}
export async function mount(root){
  let data=await readFifo(),applied={};
  const allYears=()=>[...new Set([...data.jobOrders.map(row=>row.issueDate.slice(0,4)),...liveOutputs(data).map(row=>row.date.slice(0,4))])].filter(Boolean).sort().reverse();
  const controls='<form id="dashboard-filters"><div class="grid">'+field("Start Date","start","","date")+field("End Date","end","","date")+
    selectField("Month","month",options(months,"","All months"))+selectField("Year","year",options(allYears(),"","All years"))+
    '</div><div class="actions"><button class="primary">Apply Filters</button>'+button("Clear Filters","clear","bare")+'</div></form>';
  root.innerHTML=card("Reporting period",controls+
    '<p class="muted">Job Order metrics filter by issue date. Welding output and unallocated output filter by production date. Allocation progress uses all confirmed production dates for orders in scope.</p>')+
    '<div id="dashboard-results"></div>';
  const form=root.querySelector("form");
  const result=root.querySelector("#dashboard-results");
  const render=filter=>{
    const summary=dashboardSummary(data,filter);
    const latest=data.allocationVersions[0];
    const notice=latest&&latest.inputToken!==stateOf(data).inputToken?'<p class="notice warn">Saved records have changed since this FIFO version. <a href="./fifo-allocation.html">Review allocation</a>.</p>':"";
    const metrics=[
      ["Total Job Orders",summary.totalOrders,"Includes cancelled orders"],
      ["Total Planned Qty",summary.planned,"Active orders · by issue date"],
      ["Total Welding Output",summary.production,"By production date"],
      ["FIFO Allocated Qty",summary.allocated,"Confirmed · active orders in scope"],
      ["Outstanding Welding Qty",summary.outstanding,"Active orders · planned less allocated"],
      ["Unallocated Welding Output",summary.unallocated,"By production date · after confirmed allocation"],
      ["Welding Completed Job Orders",summary.complete,"Active orders · fully allocated"],
      ["Pending Welding Job Orders",summary.pending,"Active orders · includes partial allocation"]
    ];
    const progress=summary.orders.sort((a,b)=>b.issueDate.localeCompare(a.issueDate)||b.sequence-a.sequence);
    const recent=[...data.jobOrders].sort((a,b)=>b.updatedAt.localeCompare(a.updatedAt)).slice(0,7);
    const imports=[...data.productionImports].sort((a,b)=>b.createdAt.localeCompare(a.createdAt)).slice(0,7);
    result.innerHTML=notice+'<div class="metrics">'+metrics.map(([label,value,scope])=>'<div class="card metric"><span>'+label+'</span><strong>'+num(value)+'</strong><small>'+scope+'</small></div>').join("")+'</div>'+
      card("Job Order Progress",'<p class="muted">Welding progress reflects allocated quantity. Overall production completion and final release are recorded separately.</p>'+
        table(["Job Order No.","Issue Date","Order Category","Planned Qty","Allocated Welding Qty","Outstanding Qty","Welding Completion","Status"],progress.map(row=>{
          const percent=Math.round(100*row.allocated/row.plannedQty)||0;
          return [esc(row.number),esc(fmtDate(row.issueDate)),esc(row.category),num(row.plannedQty),num(row.allocated),num(row.outstanding),
            '<div class="nowrap">'+percent+'% <progress value="'+percent+'" max="100" aria-label="'+esc(row.number)+' welding completion"></progress></div>',badge(row.status,row.cancelledAt?"bad":percent===100?"good":"")];
        }),"No Job Orders for the reporting period.","table-scroll"))+
      '<div class="split">'+card("Welding Output by Operator",chart(summary.output,"operator",value=>value,"No operator output for the reporting period."))+
      card("Daily Welding Output",chart(summary.output,"date",fmtDate,"No daily output for the reporting period."))+'</div>'+
      '<div class="split">'+card("Recent Job Orders",table(["Job Order","Issue Date","Updated"],recent.map(row=>[
        '<a href="./form-export.html?jo='+encodeURIComponent(row.id)+'">'+esc(row.number)+'</a>'+(row.demo?" "+badge("DEMO","warn"):""),esc(fmtDate(row.issueDate)),esc(fmtDate(row.updatedAt))
      ]),"No Job Orders saved."))+card("Recent Import History",table(["Workbook","Status","Records"],imports.map(row=>[
        esc(row.name),badge(row.status,row.status==="Imported"?"good":"warn"),num(row.validCount)
      ]),"No Excel workbooks imported."))+'</div>';
  };
  form.onsubmit=guarded(event=>{
    event.preventDefault();const filter=formData(form);
    errorIf(filter.start&&filter.end&&filter.start>filter.end,"Start Date must precede End Date.");
    applied=filter;render(applied);
  });
  form.querySelector("[data-action=clear]").onclick=()=>{form.reset();applied={};render(applied);};
  render(applied);
  watchProduction(guarded(async()=>{
    data=await readFifo();
    const year=form.elements.year;
    year.innerHTML=options([...new Set([year.value,...allYears()].filter(Boolean))],year.value,"All years");
    render(applied);
  }));
}

