import {readFifo, liveOutputs, confirmed, stateOf, watchProduction} from "./database.js";
import {esc, fmtDate, num, sum, group, sortText, inRange, field, selectField, options, table, card, badge, empty, button, formData, guarded, errorIf} from "./utils.js";

const months=["January","February","March","April","May","June","July","August","September","October","November","December"];
export function dashboardSummary(data,filter={}){
  const dateMatch=date=>inRange(date,filter.start,filter.end)&&(!filter.year||date.slice(0,4)===filter.year)&&(!filter.month||Number(date.slice(5,7))===months.indexOf(filter.month)+1);
  const byJob=group(confirmed(data),row=>row.joId);
  const active=data.jobOrders.filter(row=>!row.demo&&!row.cancelledAt).map(jo=>{
    const matched=sum(byJob.get(jo.id)??[]);
    const balance=Math.max(0,jo.plannedQty-matched);
    return {...jo,matched,balance,complete:balance===0};
  });
  const orders=active.filter(row=>dateMatch(row.issueDate));
  const output=liveOutputs(data).filter(row=>dateMatch(row.date));
  const complete=orders.filter(row=>row.complete).length;
  const recent=active.sort((a,b)=>b.updatedAt.localeCompare(a.updatedAt)||b.sequence-a.sequence).slice(0,7);
  return {orders,output,recent,totalOrders:orders.length,complete,pending:orders.length-complete};
}
function operatorChart(rows){
  if(!rows.length) return empty("No operator output for the reporting period.");
  const totals=[...group(rows,row=>row.operator)].map(([operator,entries])=>[operator,sum(entries)])
    .sort(([a,first],[b,second])=>second-first||sortText(a,b));
  return '<div class="operator-chart" role="list" aria-label="Output quantity by operator" tabindex="0">'+
    totals.map(([operator,qty])=>'<div class="bar" role="listitem"><span>'+esc(operator)+'</span><div class="track" aria-hidden="true"><span style="width:'+
      qty/totals[0][1]*100+'%"></span></div><strong class="num">'+num(qty)+'</strong></div>').join("")+'</div>';
}
function dailyChart(rows){
  if(!rows.length) return empty("No daily output for the reporting period.");
  const totals=[...group(rows,row=>row.date)].sort(([a],[b])=>a.localeCompare(b)).map(([date,entries])=>({date,day:Date.parse(date),qty:sum(entries)}));
  const highest=totals.reduce((max,row)=>Math.max(max,row.qty),1);
  const magnitude=10**Math.floor(Math.log10(highest/4));
  const step=Math.max(1,[1,2,5,10].find(value=>value*magnitude>=highest/4)*magnitude);
  const max=Math.ceil(highest/step)*step;
  const width=560,height=252,left=Math.max(58,num(max).length*7+12),right=509,top=20,bottom=195;
  const first=totals[0].day,last=totals.at(-1).day;
  const points=totals.map(row=>({...row,x:first===last?(left+right)/2:left+(row.day-first)/(last-first)*(right-left),
    y:bottom-row.qty/max*(bottom-top)}));
  const dateTicks=[];
  for(const point of points){
    if(point===points.at(-1)||!dateTicks.length||(point.x-dateTicks.at(-1).x>=93&&right-point.x>=93)) dateTicks.push(point);
  }
  if(dateTicks.length>1&&dateTicks.at(-1).x-dateTicks.at(-2).x<70) dateTicks.splice(-2,1);
  const grid=Array.from({length:Math.round(max/step)+1},(_,i)=>{
    const y=bottom-i*step/max*(bottom-top);
    return '<line x1="'+left+'" x2="'+right+'" y1="'+y+'" y2="'+y+'"/><text x="'+(left-8)+'" y="'+(y+4)+'" text-anchor="end">'+num(i*step)+'</text>';
  }).join("");
  return '<div class="daily-chart"><svg viewBox="0 0 '+width+' '+height+'" role="img" aria-label="Total Welding Output Qty by Production Date">'+
    '<g class="chart-grid">'+grid+'</g><path class="chart-axis" d="M'+left+','+top+' V'+bottom+' H'+right+'"/>'+
    '<text x="'+left+'" y="12">Total Welding Output Qty</text>'+
    dateTicks.map(({date,x})=>'<text x="'+x+'" y="217" text-anchor="middle">'+esc(fmtDate(date))+'</text>').join("")+
    '<text x="'+(left+right)/2+'" y="241" text-anchor="middle">Production Date</text>'+
    '<polyline class="chart-line" points="'+points.map(({x,y})=>x+','+y).join(" ")+'"/>'+
    points.map(({date,qty,x,y})=>{
      const label=esc(fmtDate(date)+" · "+num(qty)+" units");
      return '<circle class="chart-point" cx="'+x+'" cy="'+y+'" r="4" tabindex="0" aria-label="'+label+'"><title>'+label+'</title></circle>';
    }).join("")+'</svg></div>';
}
function progressBar(row){
  const fraction=row.plannedQty?Math.min(100,100*row.matched/row.plannedQty):0;
  const label=row.complete?100:Math.min(99,Math.round(fraction));
  return '<div class="order-progress"><progress class="'+(row.complete?"complete":"pending")+'" value="'+fraction+
    '" max="100" aria-label="'+esc(row.number)+' Welding progress"></progress><span>'+label+'%</span></div>';
}
const status=row=>badge(row.complete?"Completed":"Pending",row.complete?"good":"pending");
export async function mount(root){
  let data=await readFifo(),applied={};
  const allYears=()=>[...new Set([...data.jobOrders.map(row=>row.issueDate.slice(0,4)),...liveOutputs(data).map(row=>row.date.slice(0,4))])].filter(Boolean).sort().reverse();
  const controls='<form id="dashboard-filters"><div class="grid">'+field("Start Date","start","","date")+field("End Date","end","","date")+
    selectField("Month","month",options(months,"","All months"))+selectField("Year","year",options(allYears(),"","All years"))+
    '</div><div class="actions"><button class="primary">Apply Filters</button>'+button("Clear Filters","clear","bare")+'</div></form>';
  root.innerHTML=card("Reporting Period",controls)+
    '<div id="dashboard-results"></div>';
  const form=root.querySelector("form");
  const result=root.querySelector("#dashboard-results");
  const render=filter=>{
    const summary=dashboardSummary(data,filter);
    const latest=data.allocationVersions[0];
    const notice=latest&&latest.inputToken!==stateOf(data).inputToken?'<p class="notice warn">Saved records changed after this allocation version. <a href="./form-export.html">Review confirmed matches in Job Order Form Export</a>.</p>':"";
    const metrics=[
      ["Total Job Orders",summary.totalOrders],
      ["Completed Job Orders",summary.complete],
      ["Pending Job Orders",summary.pending]
    ];
    const progress=summary.orders.sort((a,b)=>b.issueDate.localeCompare(a.issueDate)||b.sequence-a.sequence);
    result.innerHTML=notice+'<div class="metrics dashboard-metrics">'+metrics.map(([label,value])=>'<div class="card metric"><span>'+label+'</span><strong>'+num(value)+'</strong></div>').join("")+'</div>'+
      card("Job Order Progress",'<p class="muted">Based on Welding Output</p>'+
        table(["Job Order No.","Issue Date","JO Qty","Matched Qty","Balance Qty","Progress","Status"],progress.map(row=>[
          esc(row.number),esc(fmtDate(row.issueDate)),num(row.plannedQty),num(row.matched),num(row.balance),progressBar(row),status(row)
        ]),"No active Job Orders for the reporting period.","table-scroll"))+
      '<div class="split dashboard-charts">'+card("Welding Output by Operator",operatorChart(summary.output))+
      card("Daily Welding Output",dailyChart(summary.output))+'</div>'+
      card("Recent Job Order Status",table(["Job Order No.","Issue Date","Status","Progress"],summary.recent.map(row=>[
        '<a href="./form-export.html?jo='+encodeURIComponent(row.id)+'">'+esc(row.number)+'</a>',esc(fmtDate(row.issueDate)),status(row),progressBar(row)
      ]),"No active Job Orders.","table-scroll"));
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

