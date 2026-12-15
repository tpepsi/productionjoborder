import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import {TextEncoder,TextDecoder} from "node:util";
import "fake-indexeddb/auto";
import {normalize, parseDate, integer, sum, key, orderStatus} from "../js/utils.js";
import {demoItems, validateOrder, mergeLines, navigateJobOrderItems, saveOrder, cancelOrder} from "../js/job-order.js";
import {workbookMappings, reusableMapping, extractWorkbook, summaries, filterOutputs, sortOutputs, contentFingerprint} from "../js/excel-import.js";
import {allocateFIFO, affectedAllocation, currentAllocationView} from "../js/fifo-engine.js";
import {matchingRows, filterMatchingRows, matchingExport} from "../js/fifo.js";
import {dashboardSummary} from "../js/dashboard.js";
import {inspectImport} from "../js/welding-import.js";
import {weldingDetails, buildFormModel, createExcelForm, formRows, formReference, infoRows, renderForm, processHeaders} from "../js/form-document.js";
import {computeRequirements, orderBomLines} from "../js/bom.js";
import {validateBackup, defaults, stores, DB_VERSION, transaction, readFifo, confirmed, read} from "../js/database.js";
import {saveFormData, savedFormInput, matchMaterials, usageByOrder} from "../js/form-export.js";
import {initialRoute, categoryRoute, changeProcesses, addProcess} from "../js/form-processes.js";
import {processesForItem} from "../js/routing-revision.js";
import {importUsage, parseUsageWorkbook, saveUsage} from "../js/material-usage.js";
import {checkMissingRecords} from "../js/form-records.js";

const root=new URL("../",import.meta.url);
function library(file){
  const module={exports:{}};
  const context={module,exports:module.exports,console,setTimeout,clearTimeout,setImmediate,clearImmediate,Buffer,TextEncoder,TextDecoder};
  vm.runInNewContext(fs.readFileSync(new URL("vendor/"+file,root),"utf8"),context);
  return module.exports;
}
const XLSX=library("xlsx.full.min.js");
const ExcelJS=library("exceljs.min.js");
test("Item Enter suppresses submission and advances through the row and into the next item",()=>{
  const focused=[];
  const form={elements:Object.fromEntries(["code0","qty0","code1","qty1"].map(name=>[name,{focus:()=>focused.push(name)}]))};
  function press(name,key="Enter"){
    let prevented=false;
    navigateJobOrderItems({key,target:{name,dataset:{itemInput:name.at(-1)},matches:()=>true},preventDefault(){prevented=true;}},form,()=>{
      form.elements.code2={focus:()=>focused.push("code2")};
      form.elements.code2.focus();
    });
    return prevented;
  }
  assert.equal(press("code0"),true);
  assert.equal(press("qty0"),true);
  assert.equal(press("qty1"),true);
  assert.equal(press("qty1","ArrowUp"),false);
  assert.equal(press("qty1","ArrowDown"),false);
  assert.deepEqual(focused,["qty0","code1","code2"]);
});
test("Manually entered item quantities accept positive integer text and reject incomplete or invalid values on save",()=>{
  const input={number:"JO",issuedBy:"Tester",issueDate:"2026-12-01",category:"Make to Stock"};
  const order=qty=>validateOrder({...input,items:[{productCode:"Test product",qty}]});
  assert.equal(order("020").items[0].qty,20);
  for(const qty of ["","0","-1","2.5","2e1","letters","9007199254740992"]){
    assert.throws(()=>order(qty),/positive whole quantity/);
  }
});
test("Cancellation without a reason retains the order and audit trail, and reallocates Welding output",async()=>{
  const input={issuedBy:"Tester",issueDate:"2026-12-01",category:"Make to Stock"};
  const productCode="Cancellation fixture";
  await transaction(["productionImports","productionOutputs"],"readwrite",async tx=>{
    await tx.put("productionImports",{id:"cancel-test-batch",status:"Imported"});
    await tx.put("productionOutputs",{id:"cancel-test-output",batchId:"cancel-test-batch",date:"2026-12-02",productCode,
      productKey:normalize(productCode),qty:20,operator:"Test Welder"});
  });
  const first=await saveOrder({...input,number:"Cancel test 1",items:[{id:"cancel-test-first",productCode,qty:"20"}]});
  const next=await saveOrder({...input,number:"Cancel test 2",items:[{id:"cancel-test-next",productCode,qty:"20"}]});
  const previous=await readFifo();
  assert.equal(confirmed(previous)[0].joId,first.id);
  const version=previous.allocationVersions[0];
  await transaction(["allocationVersions"],"readwrite",tx=>tx.put("allocationVersions",{...version,issuedItems:["cancel-test-first"]}));
  let approval;
  await assert.rejects(cancelOrder(first),error=>{
    approval=error.approval;
    return /remove or reassign 20 units from confirmed Welding matches/.test(error.message);
  });
  assert.ok(approval);
  assert.equal((await readFifo()).jobOrders.find(row=>row.id===first.id).cancelledAt,undefined);
  const cancelled=await cancelOrder(first,approval);
  assert.equal(orderStatus(cancelled,0),"Cancelled");
  assert.ok(cancelled.cancelledAt);
  assert.equal(cancelled.cancellationReason,undefined);
  const current=await readFifo();
  assert.ok(current.jobOrders.find(row=>row.id===first.id)?.cancelledAt);
  assert.deepEqual(confirmed(current).map(row=>[row.joId,row.qty]),[[next.id,20]]);
  const history=await read("allocationVersions","auditLogs");
  assert.ok(history.allocationVersions.some(row=>row.id===previous.allocationVersions[0].id));
  assert.deepEqual(history.auditLogs.filter(row=>row.entityId===first.id).map(row=>row.action).sort(),["Job Order cancelled","Job Order created"]);
});
const issueDate="2026-11-01";
const orders=[
  {id:"j2",number:"JO 02",sequence:2,issueDate},
  {id:"j1",number:"JO 01",sequence:1,issueDate},
  {id:"j3",number:"JO 03",sequence:3,issueDate:"2027-01-01"},
  {id:"j4",number:"JO 04",sequence:4,issueDate}
];
const demand=(id,joId,qty,code)=>({id,joId,position:1,qty,productCode:code,productKey:normalize(code)});
const fixed="A1200 x 600 (Fixed)", escape="A1200 x 600 (Escape)";
const items=[demand("i2","j2",50,fixed),demand("i1","j1",200,fixed),demand("i3","j3",20,fixed),demand("i4","j4",30,escape)];
const output=(id,date,qty,operator,code=fixed,extras={})=>({id,date,qty,operator,productCode:code,productKey:normalize(code),rowNumber:10,workbookName:"Synthetic.xlsx",sheetName:"Production",...extras});
const outputs=[
  output("o1","2026-11-02",80,"A"),
  output("o2","2026-12-01",35,"Y"),
  output("o3","2026-12-01",35,"Y",fixed,{rowNumber:11}),
  output("o4","2026-12-02",110,"HF"),
  output("o5","2026-12-03",10,"MR",escape),
  output("o6","2026-10-01",7,"R"),
  output("o7","2026-12-04",5,"AB","Unplanned product")
];

test("normalization preserves complete specifications and exact matching",()=>{
  assert.equal(normalize(" a1200 × 600 ( fixed ) "),normalize(fixed));
  assert.notEqual(normalize(fixed),normalize(escape));
  assert.notEqual(normalize("(34)x7'(L)"),normalize("(34)x7'(R)"));
  assert.notEqual(normalize("A10 x 20 0.6 mm"),normalize("A10 x 20 0.8 mm"));
  assert.notEqual(normalize("A CW"),normalize("ACW"));
});
test("date parsing rejects unknown, invalid and conflicting date conventions",()=>{
  assert.equal(parseDate(" 01-12-2026 "),"2026-12-01");
  assert.equal(parseDate("021126 ",{sheetName:true}),"2026-11-02");
  assert.equal(parseDate("021126"),"");
  assert.equal(parseDate("31/02/2026"),"");
  assert.equal(parseDate(60),"");
  assert.equal(parseDate(61),"1900-03-01");
  assert.equal(parseDate(0,{date1904:true}),"1904-01-01");
});
test("Job Order quantities, references and optional duplicate merging",()=>{
  const jo={number:"DEMO",issuedBy:"Demo",issueDate,category:"Make to Stock",items:demoItems.map(([productCode,qty])=>({productCode,qty,refs:[]}))};
  assert.equal(sum(validateOrder(jo).items),1200);
  for(const value of ["",0,-1,"1.5","1e3",Infinity]) assert.equal(integer(value),false);
  assert.throws(()=>validateOrder({...jo,items:[{productCode:fixed,qty:10,refs:[{customer:"Example",qty:11}]}]}),/exceed/);
  assert.equal(mergeLines([{productCode:fixed,qty:10},{productCode:"A1200×600 (Fixed)",qty:7},{productCode:escape,qty:2}]).length,2);
});
test("FIFO spans months, honors both tie breakers and preserves excess source output",()=>{
  const result=allocateFIFO(orders,items,outputs);
  assert.equal(result.allocatedQty,260);
  assert.equal(result.unallocatedQty,22);
  assert.equal(result.outputQty,result.allocatedQty+result.unallocatedQty);
  assert.equal(sum(result.allocations.filter(row=>row.itemId==="i1")),200);
  assert.deepEqual(result.allocations.filter(row=>row.outputId==="o4").map(row=>[row.itemId,row.qty]),[["i1",50],["i2",50]]);
  assert.equal(result.allocations.some(row=>row.itemId==="i3"),false);
  assert.equal(result.unallocated.find(row=>row.id==="o4").originalQty,110);
  assert.equal(result.unallocated.find(row=>row.id==="o4").qty,10);
  assert.equal(result.allocations.find(row=>row.outputId==="o5").itemId,"i4");
});
function matchingFixture(){
  const jobOrders=orders.map((row,i)=>({...row,plannedQty:items[i].qty,updatedAt:"2026-11-01T00:00:00Z"}));
  const productionOutputs=outputs.map(row=>({...row,batchId:"live"}));
  const result=allocateFIFO(jobOrders,items,productionOutputs);
  return {jobOrders,jobOrderItems:items,productionOutputs,
    productionImports:[{id:"live",status:"Imported"}],
    fifoAllocations:result.allocations.map(row=>({...row,versionId:"v"})),
    allocationVersions:[{id:"v",inputToken:"now"}],settings:[{id:"state",inputToken:"now",activeVersion:"v"}]};
}
test("FIFO matching records preserve split allocation IDs, sources and quantities",()=>{
  const data=matchingFixture();
  const model=currentAllocationView(data);
  const rows=matchingRows(model,data.productionOutputs);
  assert.equal(rows.length,model.allocations.length+model.unallocated.length);
  assert.deepEqual(rows.filter(row=>row.outputId==="o4").map(row=>[row.joId,row.itemId,row.qty,row.joNumber]),[
    ["j1","i1",50,"JO 01"],["j2","i2",50,"JO 02"],["","",10,"Unallocated"]
  ]);
  assert.ok(rows.filter(row=>row.outputId==="o4").every(row=>row.workbookName==="Synthetic.xlsx"&&row.sheetName==="Production"&&row.rowNumber===10));
  for(const source of data.productionOutputs) assert.equal(sum(rows.filter(row=>row.outputId===source.id)),source.qty);
  assert.equal(sum(rows),model.outputQty);
  assert.equal(rows[0].outputId,"o6");
  assert.deepEqual(rows.filter(row=>row.date==="2026-12-01").map(row=>row.outputId),["o2","o3"]);
});
test("FIFO matching filters combine and XLSX data covers all selected records with a quantity footer",()=>{
  const data=matchingFixture();
  const rows=matchingRows(currentAllocationView(data),data.productionOutputs);
  const filters={start:"2026-12-02",end:"2026-12-02",operator:"HF",product:"A1200 × 600 ( FIXED )",order:"j2"};
  const filtered=filterMatchingRows(rows,filters);
  assert.deepEqual(filtered.map(row=>[row.outputId,row.qty]),[["o4",50]]);
  assert.deepEqual(filterMatchingRows(rows,{...filters,order:"unallocated"}).map(row=>row.qty),[10]);
  assert.equal(filterMatchingRows(rows,{...filters,product:escape}).length,0);
  const many=Array.from({length:7},()=>rows).flat();
  const allSheet=matchingExport(many),filteredSheet=matchingExport(filterMatchingRows(many,filters));
  assert.ok(allSheet.rows.length>50);
  assert.deepEqual(allSheet.headers,["No.","Date","Operator","Product Code","Qty","Job Order No."]);
  assert.equal(allSheet.footer[4],7*sum(rows));
  assert.equal(filteredSheet.rows.length,7);
  assert.deepEqual(filteredSheet.rows[0],[1,"02/12/2026","HF",fixed,50,"JO 02"]);
  assert.deepEqual(filteredSheet.footer,["Total Qty","","","",350]);
});
test("Dashboard counts complete and pending active Job Orders within the reporting period",()=>{
  const data=matchingFixture();
  data.jobOrders.find(row=>row.id==="j4").cancelledAt="2026-11-14";
  data.jobOrders.push({id:"demo",demo:true,plannedQty:1,issueDate,updatedAt:"2026-11-30T00:00:00Z"});
  data.fifoAllocations=data.fifoAllocations.map(row=>row.joId==="j2"?{...row,qty:40}:row);
  const filtered=dashboardSummary(data,{year:"2026",month:"November",start:issueDate,end:"2026-11-30"});
  assert.deepEqual([filtered.totalOrders,filtered.complete,filtered.pending],[2,1,1]);
  assert.equal(filtered.totalOrders,filtered.complete+filtered.pending);
  assert.deepEqual(filtered.orders.map(row=>[row.id,row.matched,row.balance]),[["j2",40,10],["j1",200,0]]);
  assert.deepEqual(filtered.output.map(row=>row.id),["o1"]);
  assert.ok(filtered.recent.every(row=>!row.demo&&!row.cancelledAt));
});
test("cancellation releases current output and flags all affected allocations for review",()=>{
  const initial=allocateFIFO(orders,items,outputs);
  const cancelled=orders.map(row=>row.id==="j1"?{...row,cancelledAt:"2026-12-02"}:row);
  const next=allocateFIFO(cancelled,items,outputs);
  assert.equal(sum(next.allocations.filter(row=>row.joId==="j1")),0);
  assert.equal(sum(next.allocations.filter(row=>row.joId==="j2")),50);
  assert.equal(sum(affectedAllocation(initial.allocations,next.allocations)),250);
  assert.equal(sum(initial.allocations.filter(row=>row.joId==="j1")),200);
});
test("specified November/December orders receive 15 and 20 units with exact Welding form values",()=>{
  const code="A1200 x 1200";
  const jobs=[
    {id:"nov",number:"30-11-STK",sequence:1,issueDate:"2026-11-30",plannedQty:15},
    {id:"dec",number:"1-12-STK",sequence:2,issueDate:"2026-12-01",plannedQty:20}
  ];
  const rows=[output("a","2026-12-01",5,"A",code),output("y","2026-12-02",10,"Y",code),output("hf","2026-12-03",20,"HF",code)];
  const result=allocateFIFO(jobs,[demand("a","nov",15,code),demand("b","dec",20,code)],rows);
  assert.equal(result.outputQty,35);
  assert.equal(result.allocatedQty,35);
  assert.equal(result.unallocatedQty,0);
  const details=jobs.map(row=>weldingDetails(result.allocations.filter(slice=>slice.joId===row.id),row.issueDate));
  assert.deepEqual(details,[
    {qty:15,operator:"A, Y",date:"1/12-2/12",remarks:"A-1/12-5\nY-2/12-10"},
    {qty:20,operator:"HF",date:"3/12",remarks:"HF-3/12-20"}
  ]);
  assert.ok(jobs.every((row,index)=>orderStatus(row,details[index].qty)==="Welding Completed"));
});
test("Welding row rollup reconciles repeated operators and uses full years across calendar years",()=>{
  const rows=allocateFIFO(orders,items,outputs).allocations.filter(row=>row.itemId==="i1");
  assert.deepEqual(weldingDetails(rows,issueDate),{qty:200,operator:"A, Y, HF",date:"2/11-2/12",remarks:"A-2/11-80\nY-1/12-70\nHF-2/12-50"});
  const result=weldingDetails([output("1","2026-12-31",1,"A"),output("2","2027-01-01",2,"A")]);
  assert.equal(result.operator,"A");
  assert.equal(result.date,"31/12/2026-1/1/2027");
  assert.equal(result.remarks.split("\n").reduce((total,row)=>total+Number(row.split("-").at(-1)),0),result.qty);
});
test("JO-041126-STK reconciles 55 imported units to three Welding rows and 5 excess units",async()=>{
  const jo={id:"nov",number:"JO-041126-STK",sequence:1,issueDate:"2026-11-04",plannedQty:50};
  const square="A1200 x 1200 (Fixed)", tall="A1200 x 1800 (Fixed)";
  const lines=[demand("square",jo.id,20,square),demand("short",jo.id,20,fixed),demand("tall",jo.id,10,tall)]
    .map((line,index)=>({...line,position:index+1}));
  const production=[
    output("1","2026-11-04",5,"A",square),
    output("2","2026-11-04",5,"Y",square),
    output("3","2026-11-05",10,"A",square),
    output("4","2026-11-04",5,"Y",square),
    output("5","2026-11-04",8,"HF",tall),
    output("6","2026-11-06",2,"HF",tall),
    output("7","2026-11-04",5,"A"),
    output("8","2026-11-04",5,"Y"),
    output("9","2026-11-05",1,"HF"),
    output("10","2026-11-05",9,"SH")
  ].map((row,index)=>({...row,rowNumber:index+2}));
  const {allocations,unallocated,outputQty,allocatedQty,unallocatedQty}=allocateFIFO([jo],lines,production);
  assert.deepEqual([outputQty,allocatedQty,unallocatedQty,jo.plannedQty-allocatedQty],[55,50,5,0]);
  assert.deepEqual(unallocated.map(({id,qty,originalQty})=>({id,qty,originalQty})),[{id:"3",qty:5,originalQty:10}]);
  assert.equal(production[2].qty,10);
  const second={id:"later",number:"JO-LATER",issueDate:"2026-11-05",sequence:2};
  const next=allocateFIFO([second,jo],[...lines,demand("later-square",second.id,7,square)],production);
  assert.deepEqual(next.allocations.filter(row=>row.outputId==="3").map(row=>[row.itemId,row.qty]),[["square",5],["later-square",5]]);
  assert.equal(next.unallocatedQty,0);

  const model=buildFormModel({jo,allItems:lines,selected:lines.map(row=>row.id),parts:["process"],
    selection:[{id:"w",name:"Welding"},{id:"other-w",name:"Welding"},{id:"p",name:"Painting"}],
    mapping:{w:["square"],p:["short"]},manual:{[key("short","p")]:{qty:"3",operator:"P"}},inspections:{},
    materials:[],blankRows:0,includeMaster:false,products:[],references:[],allocations,cfg:defaults});
  assert.deepEqual(model.items.map(item=>item.processes.map(row=>row.name)),[["Welding"],["Welding","Painting"],["Welding"]]);
  const expected=[
    ["Welding",20,"A, Y","4/11-5/11","","","A-4/11-5\nY-4/11-10\nA-5/11-5"],
    ["Welding",20,"A, Y, HF, SH","4/11-5/11","","","A-4/11-5\nY-4/11-5\nHF-5/11-1\nSH-5/11-9"],
    ["Welding",10,"HF","4/11-6/11","","","HF-4/11-8\nHF-6/11-2"]
  ];
  const previewRows=formRows(model).flatMap(page=>page.filter(row=>row.values[0]==="Welding").map(row=>row.values));
  const expectedWithCriteria=expected.map(row=>[...row.slice(0,4),"Appearance & Angle",...row.slice(4)]);
  assert.deepEqual(previewRows,expectedWithCriteria);
  const buffer=await createExcelForm(ExcelJS,model).xlsx.writeBuffer();
  const workbook=new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  const excelRows=Array.from(workbook.worksheets).flatMap(sheet=>Array.from(sheet.getSheetValues())
    .filter(row=>row?.[1]==="Welding").map(row=>Array.from(row).slice(1)));
  assert.deepEqual(excelRows,expectedWithCriteria);
});
function makeDaily(){
  const sheet=XLSX.utils.aoa_to_sheet([
    ["Operator","Product Code","Qty","Delivered","Remarks"],
    ["HF",fixed,10,10,"Synthetic"],
    ["HF",fixed,10,10,"Synthetic"],
    ["Y",fixed,5,0,""],
    ["",escape,2,2,"Review"],
    ["","Total",27,20,""]
  ]);
  return sheet;
}
test("workbook selection retains legitimate repeats and records reviewed source values",async()=>{
  const workbook=XLSX.utils.book_new();
  for(const name of ["021126","031126","BLANK","Summary"]) XLSX.utils.book_append_sheet(workbook,makeDaily(),name);
  const maps=workbookMappings(XLSX,workbook);
  assert.equal(extractWorkbook(XLSX,workbook,maps).valid.length,0);
  maps["021126"].dateOverride="2026-11-02";
  maps["031126"].dateOverride="2026-11-03";
  const initial=extractWorkbook(XLSX,workbook,maps);
  const corrected=extractWorkbook(XLSX,workbook,maps,{[key("021126",5)]:{operator:"AB",reference:"Synthetic verification"}});
  assert.equal(initial.valid.length,6);
  assert.equal(initial.invalid.length,2);
  assert.equal(initial.validQty,50);
  assert.equal(corrected.validQty,52);
  assert.equal(corrected.valid.find(row=>row.operator==="AB").original.operator,"");
  assert.equal(await contentFingerprint(initial),await contentFingerprint(corrected));
  const filtered=filterOutputs(initial.valid,{start:"2026-11-02",end:"2026-11-02",operator:"HF",product:fixed});
  assert.equal(sum(filtered),20);
  assert.equal(sortOutputs(initial.valid,"qty","asc")[0].qty,5);
  assert.equal(sortOutputs(initial.valid,"qty","desc")[0].qty,10);
  assert.equal(sum(summaries(initial.valid).daily),50);
  assert.equal(sum(summaries(initial.valid).operators),50);
});
test("reviewed worksheet templates reuse column positions without reusing a one-time date",()=>{
  const sheet=date=>XLSX.utils.aoa_to_sheet([["Recorded",date],["Welder Ref","Part Ref","Units"],["AB",fixed,8]]);
  const workbook=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook,sheet("01-12-2026"),"011226");
  XLSX.utils.book_append_sheet(workbook,sheet("02-12-2026"),"021226");
  const map={header:2,dateCell:"B1",dateOverride:"2026-12-01",operator:"A",product:"B",qty:"C"};
  const profile=reusableMapping(XLSX,workbook.Sheets["011226"],map);
  assert.ok(profile);
  assert.equal(profile.dateOverride,undefined);
  const mapped=extractWorkbook(XLSX,workbook,workbookMappings(XLSX,workbook,[profile]));
  assert.equal(mapped.processed,2);
  assert.equal(mapped.validQty,16);
  assert.equal(mapped.valid[1].date,"2026-12-02");
  assert.equal(extractWorkbook(XLSX,workbook,workbookMappings(XLSX,workbook)).unrecognized.length,2);
});
test("duplicate content remains blocked and renamed same-period workbooks require review",()=>{
  const batches=[{id:"one",hash:"a",contentHash:"old",status:"Imported",firstDate:"2026-12-01",lastDate:"2026-12-04"}];
  const preview={valid:[{date:"2026-12-31"}]};
  assert.equal(inspectImport(batches,{name:"renamed.xlsx",hash:"b"},preview,"old").duplicate.id,"one");
  assert.equal(inspectImport(batches,{hash:"c"},preview,"new").conflicts[0].id,"one");
  assert.equal(inspectImport(batches,{hash:"c"},{valid:[{date:"2027-01-01"}]},"new").conflicts.length,0);
});
test("provided workbook ties production rows and exceptions to the original cached sheet totals",t=>{
  const folder=new URL("sample-data/",root);
  const sample=fs.existsSync(folder)&&fs.readdirSync(folder).find(name=>name.endsWith(".xlsx"));
  if(!sample){t.skip("Local sample workbook unavailable");return;}
  const book=XLSX.read(fs.readFileSync(new URL(encodeURIComponent(sample),folder)),{type:"buffer",cellFormula:true});
  const mappings=workbookMappings(XLSX,book);
  const result=extractWorkbook(XLSX,book,mappings);
  assert.ok(result.valid.length>0);
  assert.equal(result.unrecognized.length,0);
  assert.equal(result.processed,book.SheetNames.filter(name=>mappings[name].source==="JUN daily layout").length);
  assert.equal(result.rows.some(row=>row.sheetName.trim().toUpperCase()==="BLANK"),false);
  for(const review of result.sheets.filter(row=>row.valid)){
    const ws=book.Sheets[review.sheetName];
    assert.equal(mappings[review.sheetName].source,"JUN daily layout");
    const total=Object.entries(ws).find(([address,cell])=>/^D\d+$/.test(address)&&String(cell.v).trim()==="Total");
    assert.ok(total);
    assert.equal(sum(result.rows.filter(row=>row.sheetName===review.sheetName)),ws["E"+total[0].slice(1)].v);
  }
});
test("BOM use is revision-specific and consolidation keeps unit, spec and stage distinct",()=>{
  const c={componentSku:"STEEL",name:"Steel",uom:"m",spec:"0.6",processId:"cut",qty:"0.125"};
  const result=computeRequirements([
    {productCode:fixed,qty:3,bom:{id:"r1"},components:[c]},
    {productCode:escape,qty:5,bom:{id:"r2"},components:[c,{...c,uom:"pcs"},{...c,spec:"0.8"},{...c,processId:"punch"}]},
    {productCode:"Unregistered",qty:2}
  ]);
  assert.equal(result.rows[0].required,"1");
  assert.equal(result.rows.length,4);
  assert.equal(result.missing[0].reason,"BOM Not Defined");
  const headers=[{id:"old",productId:"p",status:"Approved",effective:"2026-01-01"},{id:"new",productId:"p",status:"Approved",effective:"2026-02-01"}];
  const lines=orderBomLines({issueDate},[{id:"it",bomId:"old",productKey:normalize(fixed)}],[{id:"p",active:true,productKey:normalize(fixed)}],headers,[]);
  assert.equal(lines[0].bom.id,"old");
});
test("Excel form includes all parts, confirmed Welding values, embedded logo, portrait setup and continuation pages",async()=>{
  const companyLogo=new URL("assets/logo.png",root);
  const png=fs.readFileSync(fs.existsSync(companyLogo)?companyLogo:new URL("fixtures/logo.png",import.meta.url));
  const allocations=allocateFIFO(orders,items,outputs).allocations;
  const jo={...orders[1],revision:1,issuedBy:"Demo",category:"Make to Stock",plannedQty:200};
  const formItems=Array.from({length:24},(_,i)=>({...items[1],id:i?"line"+i:"i1",position:i+1}));
  const model=buildFormModel({jo,allItems:formItems,selected:formItems.map(row=>row.id),parts:["info","raw","process"],
    selection:[{id:"w",name:"Welding"},{id:"p",name:"Painting"},{id:"f",name:"Final Inspection"}],
    mapping:Object.fromEntries(["w","p","f"].map(id=>[id,formItems.map(row=>row.id)])), manual:{},inspections:{},
    materials:[{name:"Synthetic steel",code:"TEST",date:"2026-11-01"}],blankRows:2,includeMaster:false,products:[],references:[],allocations,cfg:defaults});
  assert.equal(model.items[0].processes[0].qty,200);
  assert.equal(model.items[0].processes[1].qty,200);
  assert.equal(model.items[0].processes[1].suggestedQty,200);
  assert.equal(model.items[1].processes[1].qty,undefined);
  assert.equal(model.items[0].processes[0].result,undefined);
  assert.ok(formRows(model).length>1);
  const logo={data:"data:image/png;base64,"+png.toString("base64"),extension:"png",width:png.readUInt32BE(16),height:png.readUInt32BE(20)};
  const book=createExcelForm(ExcelJS,model,logo);
  const buffer=await book.xlsx.writeBuffer();
  const reconstructed=new ExcelJS.Workbook();
  await reconstructed.xlsx.load(buffer);
  assert.ok(reconstructed.worksheets.length>1);
  assert.equal(reconstructed.worksheets[0].pageSetup.orientation,"portrait");
  assert.equal(reconstructed.worksheets[0].pageSetup.paperSize,9);
  assert.equal(reconstructed.worksheets[0].pageSetup.fitToWidth,1);
  assert.equal(reconstructed.worksheets[0].getImages().length,1);
  const headerSheet=reconstructed.worksheets[0];
  assert.equal(headerSheet.getCell("B1").value,defaults.company);
  assert.equal(headerSheet.getCell("B2").value,defaults.title);
  assert.equal(headerSheet.getCell("G1").master.address,"B1");
  assert.equal(headerSheet.getCell("H1").value,"F 01-01");
  assert.equal(headerSheet.getCell("H2").value,"Rev. 04");
  assert.equal(headerSheet.getCell("B1").alignment.horizontal,"center");
  assert.equal(headerSheet.getCell("H1").alignment.horizontal,"right");
  assert.equal(headerSheet.getColumn("A").width,headerSheet.getColumn("H").width);
  assert.equal(headerSheet.getCell("B1").font.name,"Times New Roman");
  assert.ok(headerSheet.getImages()[0].range.tl.col<1);
  const processSheets=reconstructed.worksheets.filter(ws=>ws.getSheetValues().some(row=>row?.includes("Output OK/NG")));
  assert.ok(processSheets.length>1);
  for(const sheet of processSheets){
    assert.match(sheet.pageSetup.printArea,/^A1:H\d+$/);
    const header=sheet.getSheetValues().find(row=>row?.includes("Output OK/NG"));
    assert.deepEqual(Array.from(header).slice(1),["Process","Qty","Operator","Date","Control Item","Output OK/NG","Defect","Remarks"]);
    assert.equal(sheet.getCell("E"+sheet.getSheetValues().findIndex(row=>row?.includes("Output OK/NG"))).alignment.wrapText,true);
  }
  const infoHeader=reconstructed.worksheets[0].getSheetValues().findIndex(row=>row?.includes("Product Code"));
  assert.equal(reconstructed.worksheets[0].getCell("B"+infoHeader).border.left.style,"thin");
  const values=reconstructed.worksheets.flatMap(ws=>ws.getSheetValues().flat());
  assert.ok(values.includes("Part 1: Order Information"));
  assert.ok(values.includes("Part 2: Raw Material Information"));
  assert.ok(values.includes("Part 3: Production Process Output Record"));
  assert.equal(headerSheet.getCell("B2").value,"Production Record");
  assert.equal(headerSheet.getCell("A3").value,"Part 1: Order Information");
  assert.equal(headerSheet.getCell("A6").value,"Issued By");
  assert.equal(headerSheet.getCell("C6").value,jo.issuedBy);
  assert.ok(!values.some(value=>/Issued By \/|Verified By|Final Inspection|____/.test(value)));
  assert.ok(values.includes("A-2/11-80\nY-1/12-70\nHF-2/12-50"));
});
function singleItemForm(overrides={}){
  return buildFormModel({jo:{...orders[1],issuedBy:"Tester",category:"Make to Stock",customer:"Customer A",
    remarks:"Special requirement",plannedQty:200},allItems:[items[1]],selected:["i1"],parts:["info","process"],
    selection:[{id:"w",name:"Welding"}],mapping:{},manual:{},inspections:{},materials:[],blankRows:0,includeMaster:false,
    products:[],references:[{itemId:"i1",so:"SO 31"}],allocations:[],cfg:defaults,...overrides});
}
test("Process suggestions use each item's Welding allocation without selecting Welding, and preserve actuals and Criteria",()=>{
  const allocatedItems=[items[1],{...items[1],id:"second",position:2},{...items[1],id:"third",position:3}];
  const selection=[{id:"p",name:"Painting",criteria:"SOP 1"},{id:"c",name:"Cutting"}];
  const options={
    allItems:allocatedItems,selected:allocatedItems.map(row=>row.id),selection,
    mapping:{p:["i1","second","third"],c:["i1"]},
    allocations:[{itemId:"i1",qty:20,operator:"Welder",date:"2026-11-01"},{itemId:"second",qty:7}],
    manual:{[key("i1","c")]:{qty:"0",criteria:"Check length",operator:"Cutter"}}
  };
  const model=singleItemForm(options);
  assert.deepEqual(model.items.map(item=>item.processes[0].qty),[20,7,undefined]);
  const [painting,cutting]=model.items[0].processes;
  assert.equal(painting.criteria,"Appearance");
  assert.equal(painting.criteriaReference,"SOP 1");
  assert.equal(painting.suggestedQty,20);
  for(const field of ["operator","date","remarks","result","defect"]) assert.equal(painting[field],undefined);
  assert.equal(cutting.qty,0);
  assert.equal(cutting.suggestedQty,undefined);
  assert.equal(cutting.criteria,"Check length");
  assert.equal(cutting.operator,"Cutter");
  const html=renderForm(model);
  assert.match(html,/<th scope="col">Control Item<\/th><th scope="col">Output OK\/NG<\/th>/);
  assert.match(html,/Inspection criteria reference: SOP 1/);
  assert.doesNotMatch(html,/Inspection criteria reference: Appearance/);
  assert.equal(singleItemForm().items[0].processes[0].criteria,"Appearance & Angle");
  assert.equal(singleItemForm({manual:{[key("i1","w")]:{criteria:"Check angle"}}}).items[0].processes[0].criteria,"Check angle");
});
test("Saving form settings stores edited Criteria and actual Qty by item and process without persisting suggestions",async()=>{
  const productCode="Process criteria fixture",itemId="criteria-test-item";
  const jo=await saveOrder({demo:true,number:"Criteria test",issuedBy:"Tester",issueDate:"2026-12-01",category:"Make to Stock",
    items:[{id:itemId,productCode,qty:30}]});
  const pair=key(itemId,"p");
  const snapshot={jo,allItems:[{id:itemId,productCode,qty:30}],selected:[itemId],parts:["process"],
    selection:[{id:"p",name:"Painting"},{id:"c",name:"Cutting"}],mapping:{p:[itemId],c:[itemId]},manual:{[pair]:{criteria:"Check finish",qty:"7"}},
    custom:[],materials:[],inspections:{},blankRows:0,includeMaster:false,products:[],references:[],
    allocations:[{itemId,qty:20}],cfg:defaults};
  assert.equal(buildFormModel(snapshot).items[0].processes[1].suggestedQty,20);
  await saveFormData(snapshot,"");
  const {processRecords}=await read("processRecords");
  const saved=processRecords.filter(row=>row.joId===jo.id);
  assert.equal(saved.length,1);
  assert.equal(saved[0].id,pair);
  assert.deepEqual(saved[0].values,{criteria:"Check finish",qty:"7"});
});
test("Part 1 defaults to essential fields and headers separate Form Number and Revision",()=>{
  const model=singleItemForm();
  assert.deepEqual([model.cfg.formNumber,model.cfg.formRevision],["F 01-01","Rev. 04"]);
  assert.deepEqual(infoRows(model).map(([label])=>label),["Job Order No.","Date","Issued By"]);
  assert.deepEqual(model.items[0].customers,[]);
  const detailed=singleItemForm({includeOrderDetails:true});
  assert.ok(infoRows(detailed).some(([,value])=>value==="Special requirement"));
  assert.deepEqual(detailed.items[0].customers,["SO 31"]);
  assert.match(renderForm(model,"./assets/logo.png"),/class="form-number">F 01-01<\/div><div class="form-revision">Rev\. 04<\/div>/);
  const html=renderForm(singleItemForm({cfg:{...defaults,title:"Incoming Working Record"}}));
  assert.match(html,/<h3>Production Record<\/h3>/);
  assert.match(html,/Job Order No\.<\/strong> JO 01.*Date<\/strong> 01\/11\/2026.*Issued By<\/strong> Tester/);
  assert.equal(html.match(/Issued By/g).length,1);
  assert.doesNotMatch(html,/signatures|Verified By|____|Incoming Working Record/);
  assert.doesNotMatch(renderForm(singleItemForm({parts:["process"]})),/Issued By/);
});
const categoryNames={
  "Door Frame":["Roll Forming","Punching","Laser Cutting","Bending","Spot Welding","Welding","Grinding","Assembly","Painting"],
  "Window Frame":["Roll Forming","Punching","Bending","Punching of Round Bar/Pipe","Laser Cutting of Pipe","Welding","Grinding","Assembly & QC","Paint Coating"]
};
for(const [category,names] of Object.entries(categoryNames)){
  test(category+" selects nine ordered controls, preserves FIFO and wraps Excel cells",async()=>{
    const sources=[{id:"w",name:"Welding"},{id:"f",name:"Final Inspection"}];
    const route=categoryRoute(initialRoute(items[1],[],{},sources,{}),category,sources);
    const expected=names.map(name=>[name,name==="Roll Forming"?"Appearance, Thickness, Length":
      name==="Welding"?"Appearance, Angle":name==="Assembly & QC"?"Length, Width":"Appearance"]);
    assert.deepEqual(route.rows.filter(row=>row.selected).map(row=>[row.name,row.criteria]),expected);
    const model=singleItemForm({itemRoutes:{i1:route},allocations:allocateFIFO(orders,items,outputs).allocations,
      inspections:{[key("i1","w")]:{result:"NG"}}});
    const rows=model.items[0].processes;
    assert.deepEqual(rows.map(row=>[row.name,row.criteria]),expected);
    assert.deepEqual([rows[5].id,rows[5].qty,rows[5].operator,rows[5].result],["w",200,"A, Y, HF","NG"]);
    assert.equal(rows[5].remarks,"A-2/11-80\nY-1/12-70\nHF-2/12-50");
    assert.equal(rows[0].result,undefined);
    const loaded=new ExcelJS.Workbook();
    await loaded.xlsx.load(await createExcelForm(ExcelJS,model).xlsx.writeBuffer());
    const found=[];
    for(const sheet of loaded.worksheets){
      sheet.eachRow(row=>{
        if(!names.includes(row.getCell(1).value)) return;
        const cell=row.getCell(5);
        found.push([row.getCell(1).value,cell.value]);
        assert.ok(cell.alignment.wrapText);
        if(row.getCell(1).value==="Roll Forming") assert.ok(row.height>=45);
      });
    }
    assert.deepEqual(found,expected);
  });
}
test("Form changes are item-specific, retain actuals, and defer to a newer approved snapshot",async()=>{
  const jo=await saveOrder({number:"Form routes",issuedBy:"Original issuer",issueDate,category:"Make to Stock",
    items:[{id:"first-route",productCode:"Frame A",qty:5},{id:"second-route",productCode:"Frame B",qty:10}]});
  const other=await saveOrder({number:"Other routes",issuedBy:"Other",issueDate,category:"Make to Stock",
    items:[{id:"other-route",productCode:"Frame A",qty:6}]});
  const routingSnapshot={version:"approved-1",revision:"Rev.00",steps:[
    {recordId:"p",name:"Punching",criteria:"Gauge",kind:"production"},
    {recordId:"f",name:"Final Inspection",criteria:"Old",kind:"final"}]};
  const itemId="first-route";
  await transaction(["jobOrderItems","processRecords","inspectionRecords"],"readwrite",async tx=>{
    await tx.put("jobOrderItems",{...await tx.get("jobOrderItems",itemId),routingSnapshot});
    for(const processId of ["p","f"]){
      const common={joId:jo.id,itemId,processId,id:key(itemId,processId)};
      await tx.put("processRecords",{...common,values:{qty:"3",operator:"Lin",date:issueDate,criteria:"Original"}});
      await tx.put("inspectionRecords",{...common,values:{result:"NG"}});
    }
  });
  const load=()=>read("jobOrderItems","formSettings","processes","rawMaterialRecords","processRecords","inspectionRecords");
  const before=await load(),input=savedFormInput(before,jo,defaults);
  const [first,second]=input.allItems;
  const original=initialRoute(first,[],{},before.processes,input.manual);
  assert.deepEqual(original.rows.map(row=>row.name),["Punching"]);
  const route=categoryRoute(original,"Door Frame",original.rows);
  changeProcesses(route,"clear-processes");
  assert.ok(route.rows.every(row=>!row.selected));
  changeProcesses(route,"all-processes");
  assert.ok(route.rows.every(row=>row.selected));
  route.rows[0].selected=false;
  route.rows[1].name="Punch";
  route.rows[1].criteria="Appearance\nSize";
  changeProcesses(route,"remove-process",route.rows[2].id);
  addProcess(route,"Deburring",[]);
  const added=route.rows.at(-1);
  assert.equal(added.criteria,"Appearance");
  assert.equal(added.selected,true);
  changeProcesses(route,"process-up",added.id);
  assert.equal(route.rows.at(-2),added);
  input.itemRoutes[first.id]=route;
  input.itemRoutes[second.id]=categoryRoute(initialRoute(second,[],{},[],{}),"Window Frame",[]);
  await saveFormData({...input,jo},"");
  const after=await load(),saved=savedFormInput(after,jo,defaults);
  assert.deepEqual(saved.itemRoutes,input.itemRoutes);
  assert.deepEqual(savedFormInput(after,other,defaults).itemRoutes,{});
  assert.deepEqual(after.processes,before.processes);
  assert.deepEqual(after.jobOrderItems,before.jobOrderItems);
  assert.deepEqual(after.processRecords,before.processRecords);
  assert.deepEqual(after.inspectionRecords,before.inspectionRecords);
  const model=singleItemForm({...saved,jo});
  assert.deepEqual(model.items[0].processes.map(row=>row.name),["Punch","Bending","Spot Welding","Welding","Grinding","Assembly","Deburring","Painting"]);
  const punch=model.items[0].processes[0];
  assert.deepEqual([punch.criteria,punch.operator,punch.qty,punch.date,punch.result],["Appearance\nSize","Lin",3,issueDate,"NG"]);
  assert.deepEqual(model.items[1].processes.map(row=>row.name),categoryNames["Window Frame"]);
  const revised={...first,routingSnapshot:{...routingSnapshot,version:"approved-2"}};
  assert.deepEqual(processesForItem(revised,[],{},saved.itemRoutes).map(row=>row.name),["Punching"]);
  assert.deepEqual(categoryRoute(route,"Door Frame",original.rows).rows.map(row=>row.name),categoryNames["Door Frame"]);
});
test("Raw material workbook usage matches JO number and selected product without copying into manual records",async()=>{
  const book=XLSX.utils.book_new();
  const rows=[["Usage Date","Job Order No.","Raw Material","Material Code","Date Received","Product Code"],
    [issueDate,"jo 01","Coil","C1",issueDate,"A1200×600 (fixed)"],[issueDate,"JO 01","Tube","T2",issueDate,escape],
    [issueDate,"JO 02","Bar","B3",issueDate,fixed]];
  XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet(rows),"Usage");
  const bytes=XLSX.write(book,{type:"buffer",bookType:"xlsx"});
  const parsed=parseUsageWorkbook(XLSX,XLSX.read(bytes,{type:"buffer"}));
  assert.equal((await importUsage(parsed,"usage.xlsx",bytes)).added,3);
  const usage=await transaction(["rawMaterialRecords"],"readonly",usageByOrder);
  const matchedMaterials=matchMaterials(usage,orders[1],[items[1],{...items[3],joId:"j1"}],["i1"]);
  assert.deepEqual(matchedMaterials,[{id:usage.get("JO 01").find(row=>row.code==="C1").id,name:"Coil",code:"C1",date:issueDate}]);
  const model=singleItemForm({parts:["raw"],matchedMaterials});
  assert.match(renderForm(model),/Coil<\/td><td>C1<\/td><td>01\/11\/2026/);
  assert.deepEqual(formRows(model)[0].at(-1).values,["Coil","C1","01/11/2026"]);
});
test("Manual usage retains unmatched values, follows edits and distinguishes Fixed from Escape",async()=>{
  const jo=await saveOrder({number:"Usage test",issuedBy:"Tester",issueDate,category:"Make to Stock",
    items:[{id:"usage-fixed",productCode:fixed,qty:1}]});
  const before=await read("jobOrders","products");
  const fields={usageDate:issueDate,joNumber:"Unknown JO",name:"Sheet",code:"S1",date:issueDate,productCode:escape};
  const unknown=await saveUsage(fields);
  assert.equal(unknown.matchStatus,"Unmatched");
  assert.match(unknown.matchReason,/Job Order No/);
  assert.equal(unknown.joNumber,fields.joNumber);
  const wrongProduct=await saveUsage({...fields,joNumber:jo.number},unknown);
  assert.equal(wrongProduct.matchStatus,"Unmatched");
  assert.match(wrongProduct.matchReason,/Product Code/);
  assert.equal(wrongProduct.productCode,escape);
  const corrected=await saveUsage({...fields,joNumber:jo.number.toLowerCase(),productCode:fixed},wrongProduct);
  assert.equal(corrected.id,unknown.id);
  assert.equal(corrected.matchStatus,"Matched");
  assert.equal(corrected.matchReason,"");
  assert.equal(corrected.productCode,fixed);
  assert.deepEqual(await read("jobOrders","products"),before);
});
test("Saved item, part and material filters restrict preview and Excel without removing usage rows",async()=>{
  const jo=await saveOrder({number:"Material filters",issuedBy:"Tester",issueDate,category:"Make to Stock",
    items:[{id:"filter-a",productCode:fixed,qty:1},{id:"filter-b",productCode:escape,qty:2}]});
  const imported=[fixed,fixed,fixed,fixed,"",escape].map((productCode,index)=>({
    usageDate:issueDate,joNumber:jo.number,name:"Material "+index,code:"Code-"+index,date:issueDate,productCode
  }));
  await importUsage(imported,"filters.xlsx",new TextEncoder().encode("filters"));
  const load=()=>read("jobOrderItems","processes","formSettings","rawMaterialRecords","processRecords","inspectionRecords");
  const before=await load(),input=savedFormInput(before,jo,defaults);
  assert.deepEqual(input.selected,["filter-a","filter-b"]);
  assert.deepEqual(input.parts,["info","raw","process"]);
  assert.deepEqual(input.excludedMaterialIds,[]);
  const usage=await transaction(["rawMaterialRecords"],"readonly",usageByOrder);
  const applicable=ids=>matchMaterials(usage,jo,input.allItems,ids);
  assert.equal(applicable(input.selected).length,6);
  assert.deepEqual(applicable([]).map(row=>row.code),["Code-4"]);
  const selected=["filter-a"],matchedMaterials=applicable(selected);
  assert.equal(matchedMaterials.length,5);
  const excludedMaterialIds=matchedMaterials.filter(row=>["Code-0","Code-2"].includes(row.code)).map(row=>row.id);
  await saveFormData({...input,jo,selected,parts:["raw"],excludedMaterialIds,blankRows:0},"");
  const after=await load(),saved=savedFormInput(after,jo,defaults);
  assert.deepEqual(after.rawMaterialRecords,before.rawMaterialRecords);
  assert.deepEqual(saved.selected,selected);
  assert.deepEqual(saved.parts,["raw"]);
  assert.deepEqual(saved.excludedMaterialIds,excludedMaterialIds);
  const model=singleItemForm({...saved,jo,matchedMaterials:applicable(saved.selected)});
  assert.deepEqual(model.materials.map(row=>row.code).sort(),["Code-1","Code-3","Code-4"]);
  const html=renderForm(model);
  assert.doesNotMatch(html,/Part 1|Part 3|Code-[025]/);
  assert.equal(html.match(/Code-/g).length,3);
  const book=new ExcelJS.Workbook();
  await book.xlsx.load(await createExcelForm(ExcelJS,model).xlsx.writeBuffer());
  const codes=Array.from(book.worksheets[0].getSheetValues()).map(row=>row?.[5]).filter(value=>/^Code-/.test(value));
  assert.deepEqual(codes.sort(),["Code-1","Code-3","Code-4"]);
});
test("Completeness warnings stay in the app and previously issued forms only",async()=>{
  const input={jo:orders[1],allItems:[items[1]],materials:[],manual:{},inspections:{},allocations:[]};
  const issues=checkMissingRecords(input,"2026-12-01");
  assert.ok(issues.working&&issues.missing.length);
  const model=singleItemForm({working:issues.working});
  const row=model.items[0].processes[0];
  for(const field of ["qty","operator","date","result"]) assert.equal(row[field],undefined);
  const warning=/working record|missing records?|allocation|verified by/i;
  assert.doesNotMatch(renderForm(model),warning);
  const book=new ExcelJS.Workbook();
  await book.xlsx.load(await createExcelForm(ExcelJS,model).xlsx.writeBuffer());
  for(const sheet of book.worksheets){
    assert.doesNotMatch(sheet.getSheetValues().flat().join(" "),warning);
    assert.doesNotMatch(sheet.headerFooter.oddFooter,warning);
    assert.match(sheet.headerFooter.oddFooter,/Page 1 of 1/);
  }
  const history={...model,processLayout:3};
  assert.match(renderForm(history),/Incomplete working record/);
  assert.match(createExcelForm(ExcelJS,history).worksheets[0].headerFooter.oddFooter,/Incomplete working record/);
});
test("Existing eight-column history retains its issued layout and saved title",()=>{
  const legacy=singleItemForm();
  legacy.processLayout=2;
  legacy.cfg.title="Job Order";
  const html=renderForm(legacy);
  assert.match(html,/<h3>Job Order<\/h3>/);
  assert.match(html,/<th scope="col">Criteria<\/th>/);
  assert.match(html,/Verified By \/ Date/);
  const rows=formRows(legacy).flat();
  assert.ok(rows.some(row=>row.values.includes("Criteria")));
  assert.match(rows.at(-1).values[0],/^Issued By \/ Date/);
});
test("Historical form snapshots still render and export their stored combined reference and optional details",()=>{
  const {formNumber,formRevision,...cfg}=singleItemForm().cfg;
  const legacy=singleItemForm({includeOrderDetails:true});
  delete legacy.includeOrderDetails;
  delete legacy.processLayout;
  legacy.items[0].processes[0].criteria="Legacy SOP";
  legacy.cfg={...cfg,reference:formNumber+" "+formRevision};
  assert.deepEqual(formReference(legacy.cfg),["F 01-01","Rev. 04"]);
  assert.deepEqual(formReference({reference:"Manual reference"}),["Manual reference",""]);
  assert.deepEqual(formReference({reference:"DOC 3 Rev. B"}),["DOC 3","Rev. B"]);
  assert.match(renderForm(legacy),/Customer A/);
  assert.match(renderForm(legacy),/Inspection criteria reference: Legacy SOP/);
  assert.doesNotMatch(renderForm(legacy),/<th scope="col">Criteria<\/th>/);
  const sheet=createExcelForm(ExcelJS,legacy).worksheets[0];
  assert.equal(sheet.getCell("G1").value,"F 01-01");
  assert.equal(sheet.getCell("G2").value,"Rev. 04");
  assert.equal(sheet.columnCount,7);
});
test("Long Welding Remarks retain every entry in the consolidated cell and print continuations",async()=>{
  const allocations=Array.from({length:86},(_,i)=>({
    itemId:"i1",qty:1,operator:"A",date:new Date(Date.UTC(2026,10,1+i)).toISOString().slice(0,10),rowNumber:i+1
  }));
  const model=singleItemForm({allocations});
  const {qty,remarks}=model.items[0].processes[0];
  assert.equal(qty,86);
  const book=createExcelForm(ExcelJS,model);
  const loaded=new ExcelJS.Workbook();
  await loaded.xlsx.load(await book.xlsx.writeBuffer());
  const rows=loaded.worksheets.flatMap(sheet=>sheet.getSheetValues().filter(Boolean));
  const welding=rows.filter(row=>row[1]==="Welding");
  assert.equal(welding.length,1);
  assert.equal(welding[0][processHeaders.indexOf("Remarks")+1],remarks);
  const printRemarks=rows.filter(row=>/^Remarks \((?:full text|continued)\)\n/.test(String(row[1])))
    .map(row=>row[1].split("\n").slice(1).join("\n")).join("\n");
  assert.equal(printRemarks,remarks);
});
test("backup validation rejects missing stores and broken references",()=>{
  const data=Object.fromEntries(stores.map(name=>[name,[]]));
  data.settings=[{id:"config",...defaults},{id:"state",sequence:0,inputToken:"token",activeVersion:""}];
  const envelope={format:"JUN Job Order Backup",version:DB_VERSION,data};
  assert.equal(validateBackup(envelope),data);
  const external={...data,settings:[{...data.settings[0],logo:"https://example.invalid/logo.png"},data.settings[1]]};
  assert.throws(()=>validateBackup({...envelope,data:external}),/Invalid form settings/);
  data.jobOrderItems.push({id:"orphan",joId:"unknown"});
  assert.throws(()=>validateBackup(envelope),/Broken jobOrderItems/);
  assert.throws(()=>validateBackup({...envelope,version:8}),/Unsupported/);
});

