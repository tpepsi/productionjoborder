import {str, normalize, parseDate, integer, sum, group, key, sheetJS} from "./utils.js";

const labels={
  product:/^(product\s*(code|number|no\.?|sku)|item\s*code)$/i,
  operator:/^(operator(\s*(code|name))?|worker(\s*code)?)$/i,
  qty:/^(qty\.?|quantity|output\s*(qty|quantity))$/i,
  type:/^(type|material\s*type)$/i,
  remarks:/^(remark(s)?|notes?)$/i
};
const isTemplate=name=>/^(blank(?:\s+template)?|template|summary(?:\s+.*)?|monthly\s+(summary|total)|operator\s+summary|pivot(?:\s*table)?|index|cover|instructions)$/i.test(str(name));
const isTotal=value=>/^(?:(?:grand|sub|operator|daily|monthly|overall)\s*)?total(?:\s+(?:qty|quantity|output|per\s+worker))?\s*:?$/i.test(str(value));
const cellAt=(sheet,address)=>sheet[address]?.v ?? "";
function getColumns(XLSX,sheet,row,lastCol){
  const mapping={};
  const ambiguous=new Set();
  for(let column=0;column<=lastCol;column++){
    const name=XLSX.utils.encode_col(column);
    const label=str(cellAt(sheet,name+row)).replace(/\s+/g," ");
    for(const [field,pattern] of Object.entries(labels)){
      if(pattern.test(label)){
        if(mapping[field]) ambiguous.add(field);
        else mapping[field]=name;
      }
    }
  }
  for(const field of ambiguous) delete mapping[field];
  return mapping;
}
function dateCells(XLSX,sheet,range,header){
  const hits=[];
  for(let row=range.s.r;row<header-1;row++){
    for(let col=range.s.c;col<=range.e.c;col++){
      const address=XLSX.utils.encode_cell({r:row,c:col});
      const value=str(cellAt(sheet,address));
      if(/^production\s+date\s*:?$|^date\s*:?$/i.test(value)){
        const merge=(sheet["!merges"]??[]).find(item=>item.s.r===row&&item.s.c===col);
        const next=(merge?.e.c??col)+1;
        let column=next;
        while(column<Math.min(range.e.c,next+4) && !str(cellAt(sheet,XLSX.utils.encode_cell({r:row,c:column})))) column++;
        const candidate=XLSX.utils.encode_cell({r:row,c:column});
        if(str(cellAt(sheet,candidate))) hits.push(candidate);
      }
    }
  }
  return [...new Set(hits)];
}
export function detectMapping(XLSX,sheet){
  if(!sheet["!ref"]) return {};
  const range=XLSX.utils.decode_range(sheet["!ref"]);
  const lastCol=Math.min(range.e.c,255);
  const merged=(sheet["!merges"]??[]).some(item=>item.s.r===10&&item.s.c===2&&item.e.r===10&&item.e.c===3);
  const sample=merged && /^product code$/i.test(str(cellAt(sheet,"C11"))) && /^qty$/i.test(str(cellAt(sheet,"E11"))) && /^delivered$/i.test(str(cellAt(sheet,"F11"))) && /^date\s*:/i.test(str(cellAt(sheet,"I9")));
  if(sample) return {header:11,operator:"C",product:"D",qty:"E",type:"B",remarks:"K",dateCell:"K9",source:"JUN daily layout"};
  const candidates=[];
  for(let row=range.s.r+1;row<=Math.min(range.e.r+1,60);row++){
    const columns=getColumns(XLSX,sheet,row,lastCol);
    if(columns.qty && (columns.product || columns.operator)) candidates.push({header:row,...columns});
  }
  const complete=candidates.filter(item=>item.product&&item.operator);
  const mapping=complete.length===1?complete[0]:!complete.length && candidates.length===1?candidates[0]:{};
  if(mapping.header){
    const cells=dateCells(XLSX,sheet,range,mapping.header);
    if(cells.length===1) mapping.dateCell=cells[0];
  }
  return {...mapping,source:"Header detection"};
}
export const columnFields=["operator","product","qty","type","remarks"];
export function mappingSignature(XLSX,sheet,header){
  if(!Number.isInteger(Number(header))||Number(header)<1) return "";
  const row=Number(header)-1;
  const labels=Object.entries(sheet).filter(([address,cell])=>typeof cell?.v==="string"&&str(cell.v)&&/^[A-Z]+\d+$/.test(address))
    .filter(([address])=>XLSX.utils.decode_cell(address).r===row)
    .map(([address,cell])=>[address,str(cell.v).replace(/\s+/g," ").toUpperCase()])
    .sort(([left],[right])=>left.localeCompare(right));
  if(labels.length<2) return "";
  const merges=(sheet["!merges"]??[]).filter(merge=>merge.s.r<=row&&merge.e.r>=row)
    .map(merge=>XLSX.utils.encode_range(merge)).sort();
  return key(Number(header),labels,merges);
}
export function reusableMapping(XLSX,sheet,map){
  const signature=mappingSignature(XLSX,sheet,map.header);
  const columns=columnFields.map(field=>map[field]).filter(Boolean);
  if(!signature||map.skip||!map.dateCell||!["operator","product","qty"].every(field=>map[field])||
    new Set(columns).size!==columns.length) return null;
  const {header,dateCell,operator,product,qty,type,remarks}=map;
  return {signature,header:Number(header),dateCell,operator,product,qty,type,remarks};
}
export function workbookMappings(XLSX,book,profiles=[]){
  return Object.fromEntries(book.SheetNames.map(name=>{
    const sheet=book.Sheets[name];
    if(isTemplate(name)) return [name,{skip:true}];
    const detected=detectMapping(XLSX,sheet);
    const signatures=new Map();
    const matched=profiles.find(profile=>{
      if(!signatures.has(profile.header)) signatures.set(profile.header,mappingSignature(XLSX,sheet,profile.header));
      return signatures.get(profile.header)===profile.signature;
    });
    return [name,matched?{...matched,source:"Saved workbook mapping"}:detected];
  }));
}
export function extractWorkbook(XLSX,book,mappings,reviews={}){
  const rows=[],sheets=[];
  let skipped=0;
  const date1904=Boolean(book.Workbook?.WBProps?.date1904);
  for(const sheetName of book.SheetNames){
    const sheet=book.Sheets[sheetName];
    const map=mappings[sheetName]??{};
    const stats={sheetName,valid:0,invalid:0,skipped:0,qty:0,date:"",note:""};
    sheets.push(stats);
    const range=sheet["!ref"]?XLSX.utils.decode_range(sheet["!ref"]):null;
    const populated=range&&Object.entries(sheet).some(([address,cell])=>/^[A-Z]+\d+$/.test(address)&&str(cell.v));
    if(map.skip || !populated){
      stats.note=map.skip?"Excluded worksheet":"Empty worksheet";
      stats.skipped=range?Math.max(0,range.e.r-(map.header??range.s.r)):0;
      skipped+=stats.skipped;
      continue;
    }
    const read=(column,row)=>column?.match(/^[A-Z]{1,3}$/)? cellAt(sheet,column+row):"";
    const rawDate=cellAt(sheet,str(map.dateCell).toUpperCase());
    const date=parseDate(map.dateOverride || rawDate,{date1904});
    const sheetDate=parseDate(sheetName,{sheetName:true});
    const dateConflict=date&&sheetDate&&date!==sheetDate&&!map.dateOverride;
    stats.date=date;
    const missingColumns=["operator","product","qty"].some(field=>!/^[A-Z]{1,3}$/.test(map[field]??""));
    const mappedColumns=columnFields.map(field=>map[field]).filter(Boolean);
    const repeatedColumns=new Set(mappedColumns).size!==mappedColumns.length;
    const header=Number(map.header);
    if(missingColumns||repeatedColumns||!Number.isInteger(header)||header<1||header>range.e.r+1||(!map.dateCell&&!map.dateOverride)){
      stats.needsMapping=true;
      stats.note="Review the worksheet header, required columns and production date location.";
      const sourceRows=Object.fromEntries(Object.entries(sheet).filter(([address])=>/^[A-Z]+\d+$/.test(address)).map(([address,cell])=>[address,cell.v??null]));
      rows.push({sheetName,rowNumber:Number.isInteger(header)?header:null,date,original:{date:rawDate,sourceRows},validation:"Invalid",reason:stats.note});
      stats.invalid++;
      continue;
    }
    stats.processed=true;
    for(let rowNumber=header+1;rowNumber<=range.e.r+1;rowNumber++){
      const operatorCell=sheet[map.operator+rowNumber],productCell=sheet[map.product+rowNumber];
      const original={date:rawDate,operator:read(map.operator,rowNumber),productCode:read(map.product,rowNumber),qty:read(map.qty,rowNumber),sourceType:read(map.type,rowNumber),remarks:read(map.remarks,rowNumber)};
      const display={
        operator:typeof operatorCell?.v==="number"?operatorCell.w??original.operator:original.operator,
        productCode:typeof productCell?.v==="number"?productCell.w??original.productCode:original.productCode
      };
      const formula=Boolean(sheet[map.qty+rowNumber]?.f);
      const repeatedHeader=labels.product.test(str(original.productCode))&&labels.qty.test(str(original.qty));
      if(isTotal(original.productCode)||isTotal(original.operator)||isTotal(original.sourceType)||repeatedHeader||(!str(original.productCode)&&!str(original.qty)&&!str(original.remarks))){
        stats.skipped++;
        continue;
      }
      const review=reviews[key(sheetName,rowNumber)]??{};
      const reviewed={...original,...display,...review};
      const rowDate=review.date ? parseDate(review.date) : date;
      const reasons=[];
      if(!rowDate) reasons.push("Missing or invalid production date");
      if(dateConflict&&!review.date) reasons.push("Production date disagrees with the dated worksheet name");
      if(!str(reviewed.operator)) reasons.push("Missing operator code");
      if(!normalize(reviewed.productCode)) reasons.push("Missing product code");
      if(!integer(reviewed.qty)) reasons.push("Quantity must be a positive integer");
      if(formula) reasons.push("Formula in production quantity requires source correction");
      const qty=integer(reviewed.qty)?Number(reviewed.qty):null;
      rows.push({sheetName,rowNumber,date:rowDate,original,review,productCode:String(reviewed.productCode),productKey:normalize(reviewed.productCode),
        operator:str(reviewed.operator),qty,sourceType:String(original.sourceType),remarks:String(original.remarks),
        quantityFormula:formula,validation:reasons.length?"Invalid":"Valid",reason:reasons.join(". ")});
      if(reasons.length) stats.invalid++;
      else {stats.valid++;stats.qty+=qty;}
    }
    skipped+=stats.skipped;
    if(!stats.valid&&!stats.invalid) stats.note="No populated production lines";
  }
  const valid=rows.filter(row=>row.validation==="Valid");
  const invalid=rows.filter(row=>row.validation==="Invalid");
  return {rows,sheets,skipped,valid,invalid,qty:sum(rows),validQty:sum(valid),
    processed:sheets.filter(row=>row.processed).length,unrecognized:sheets.filter(row=>row.needsMapping)};
}
export async function fingerprint(buffer){
  if(!globalThis.crypto?.subtle) throw new Error("Workbook fingerprints require HTTPS or Live Server on localhost.");
  const hash=await crypto.subtle.digest("SHA-256",buffer);
  return Array.from(new Uint8Array(hash),value=>value.toString(16).padStart(2,"0")).join("");
}
export async function contentFingerprint(preview){
  return fingerprint(new TextEncoder().encode(JSON.stringify(preview.rows.map(row=>[row.sheetName,row.rowNumber,row.original]))));
}
export async function readWorkbook(file,profiles=[]){
  if(!/\.xlsx$/i.test(file.name)) throw new Error("Select an .xlsx workbook.");
  const XLSX=await sheetJS();
  const buffer=await file.arrayBuffer();
  const hash=await fingerprint(buffer);
  const book=XLSX.read(buffer,{type:"array",cellDates:false,cellFormula:true});
  if(!book.SheetNames.length) throw new Error("The workbook has no worksheets.");
  return {XLSX,book,hash,name:file.name,mappings:workbookMappings(XLSX,book,profiles),reviews:{}};
}
export function summaries(rows){
  const sorted=[...rows].sort((a,b)=>a.date.localeCompare(b.date)||a.productCode.localeCompare(b.productCode));
  const daily=[...group(sorted,row=>key(row.date,row.productKey)).values()].map(groupRows=>({
    date:groupRows[0].date,productCode:groupRows[0].productCode,qty:sum(groupRows),
    breakdown:[...group(groupRows,row=>row.operator)].sort(([a],[b])=>a.localeCompare(b)).map(([operator,lines])=>operator+" = "+sum(lines)).join(", ")
  }));
  const operators=[...group(rows,row=>row.operator)].sort(([a],[b])=>a.localeCompare(b)).map(([operator,lines])=>({
    operator,qty:sum(lines),products:[...group(lines,row=>row.productKey).values()].map(values=>({
      productCode:values[0].productCode,qty:sum(values)
    })).sort((a,b)=>a.productCode.localeCompare(b.productCode))
  }));
  return {daily,operators};
}
export function filterOutputs(rows,filters,allocations=[]){
  const wanted=filters.joId?new Set(allocations.filter(row=>row.joId===filters.joId).map(row=>row.outputId)):null;
  return rows.filter(row=>(!filters.start||row.date>=filters.start)&&(!filters.end||row.date<=filters.end)&&
    (!filters.product||row.productKey===normalize(filters.product))&&
    (!filters.operator||row.operator.toUpperCase()===str(filters.operator).toUpperCase())&&(!wanted||wanted.has(row.id)));
}
export function sortOutputs(rows,field="date",direction="asc"){
  const compare=(a,b)=>field==="qty"?a.qty-b.qty:String(a[field]??"").localeCompare(String(b[field]??""),undefined,{numeric:true});
  return [...rows].sort((a,b)=>(direction==="desc"?-1:1)*compare(a,b)||a.date.localeCompare(b.date)||a.rowNumber-b.rowNumber);
}

