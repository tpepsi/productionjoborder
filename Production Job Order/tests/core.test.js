import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import {TextEncoder,TextDecoder} from "node:util";
import {normalize, parseDate, integer, sum, key, orderStatus} from "../js/utils.js";
import {demoItems, validateOrder, mergeLines} from "../js/job-order.js";
import {workbookMappings, reusableMapping, extractWorkbook, summaries, filterOutputs, sortOutputs, contentFingerprint} from "../js/excel-import.js";
import {allocateFIFO, affectedAllocation} from "../js/fifo-engine.js";
import {inspectImport} from "../js/welding-import.js";
import {weldingDetails, buildFormModel, createExcelForm, formRows} from "../js/form-document.js";
import {computeRequirements, orderBomLines} from "../js/bom.js";
import {validateBackup, defaults, stores, DB_VERSION} from "../js/database.js";

const root=new URL("../",import.meta.url);
function library(file){
  const module={exports:{}};
  const context={module,exports:module.exports,console,setTimeout,clearTimeout,setImmediate,clearImmediate,Buffer,TextEncoder,TextDecoder};
  vm.runInNewContext(fs.readFileSync(new URL("vendor/"+file,root),"utf8"),context);
  return module.exports;
}
const XLSX=library("xlsx.full.min.js");
const ExcelJS=library("exceljs.min.js");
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
  const png=fs.readFileSync(new URL("assets/logo.png",root));
  const allocations=allocateFIFO(orders,items,outputs).allocations;
  const jo={...orders[1],revision:1,issuedBy:"Demo",category:"Make to Stock",plannedQty:200};
  const formItems=Array.from({length:24},(_,i)=>({...items[1],id:i?"line"+i:"i1",position:i+1}));
  const model=buildFormModel({jo,allItems:formItems,selected:formItems.map(row=>row.id),parts:["info","raw","process"],
    selection:[{id:"w",name:"Welding"},{id:"p",name:"Painting"},{id:"f",name:"Final Inspection"}],
    mapping:Object.fromEntries(["w","p","f"].map(id=>[id,formItems.map(row=>row.id)])), manual:{},inspections:{},
    materials:[{name:"Synthetic steel",code:"TEST",date:"2026-11-01"}],blankRows:2,includeMaster:false,products:[],references:[],allocations,cfg:defaults});
  assert.equal(model.items[0].processes[0].qty,200);
  assert.equal(model.items[0].processes[1].qty,undefined);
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
  const infoHeader=reconstructed.worksheets[0].getSheetValues().findIndex(row=>row?.includes("Product Code"));
  assert.equal(reconstructed.worksheets[0].getCell("B"+infoHeader).border.left.style,"thin");
  const values=reconstructed.worksheets.flatMap(ws=>ws.getSheetValues().flat());
  assert.ok(values.includes("Part 1 — Job Order Information"));
  assert.ok(values.includes("Part 2 — Raw Material Information"));
  assert.ok(values.includes("Part 3 — Production Process Record"));
  assert.ok(values.includes("A-2/11-80\nY-1/12-70\nHF-2/12-50"));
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

