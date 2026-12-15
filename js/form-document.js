import {itemAllocation} from "./fifo-engine.js";
import {defaults} from "./database.js";
import {processesForItem, isWeldingProcess, isFinalProcess} from "./routing-revision.js";
import {fmtDate, parseDate, esc, sum, key, group} from "./utils.js";

const historicalLabels={info:"Part 1 — Job Order Information",raw:"Part 2 — Raw Material Information",process:"Part 3 — Production Process Record"};
export const partLabels={info:"Part 1: Order Information",raw:"Part 2: Raw Material Information",process:"Part 3: Production Process Output Record"};
export const itemHeaders=["No.","Product Code","Qty"];
export const materialHeaders=["Raw Material","Code","Date Received"];
export const processHeaders=["Process","Qty","Operator","Date","Control Item","Output OK/NG","Defect","Remarks"];
export const processFields=["name","qty","operator","date","criteria","result","defect","remarks"];
export const isWelding=name=>name.trim().toLowerCase()==="welding";
export const isFinal=name=>name.trim().toLowerCase()==="final inspection";
export const defaultCriteria=name=>isWelding(name)?"Appearance & Angle":"Appearance";
export const controlItem=(process,actual)=>process.criteriaReference!==undefined?process.criteria:
  actual?.criteria??(process.routed?process.criteria:defaultCriteria(process.name));

export function weldingDetails(allocations,issueDate=""){
  const info=itemAllocation(allocations);
  if(!info.qty) return {qty:0,operator:"",date:"",remarks:""};
  const fullYear=info.first.slice(0,4)!==info.last.slice(0,4) || (issueDate && issueDate.slice(0,4)!==info.first.slice(0,4));
  const short=date=>{
    const [year,month,day]=date.split("-");
    return Number(day)+"/"+Number(month)+(fullYear?"/"+year:"");
  };
  return {
    qty:info.qty,operator:info.operators.join(", "),
    date:info.first===info.last?short(info.first):short(info.first)+"-"+short(info.last),
    remarks:info.totals.map(row=>row.operator+"-"+short(row.date)+"-"+row.qty).join("\n")
  };
}
export function buildFormModel({jo,allItems,selected,parts,selection,mapping,itemRoutes,manual,inspections,materials,matchedMaterials=[],excludedMaterialIds=[],blankRows,
  includeMaster,includeOrderDetails=false,products,references,allocations,cfg,working=false}){
  const allocationsByItem=group(allocations.filter(row=>row.joId===undefined||row.joId===jo.id),row=>row.itemId);
  const items=allItems.filter(row=>selected.includes(row.id)).map(item=>{
    const matching=products.filter(row=>row.productKey===item.productKey);
    const product=matching.length===1?matching[0]:null;
    const master=includeMaster && product?[product.drawing&&"Drawing: "+product.drawing,product.drawingRev&&"Revision: "+product.drawingRev,product.material&&"Material: "+product.material].filter(Boolean):[];
    const customers=includeOrderDetails?references.filter(row=>row.itemId===item.id)
      .map(row=>[row.customer,row.so,row.qty&&"Qty "+row.qty].filter(Boolean).join(" / ")):[];
    const matched=allocationsByItem.get(item.id)??[];
    const matchedQty=sum(matched);
    const processes=processesForItem(item,selection,mapping,itemRoutes).map(process=>{
      const welding=isWeldingProcess(process),final=isFinalProcess(process);
      const actual={...manual[key(item.id,process.id)]};
      const hasActualQty=actual.qty!==undefined&&actual.qty!==null&&actual.qty!=="";
      const suggestedQty=!welding&&!hasActualQty?matchedQty||undefined:undefined;
      const qty=hasActualQty?Number(actual.qty):working?undefined:suggestedQty;
      const verification=inspections[key(item.id,process.id)]??{};
      const generated=welding&&matched.length?weldingDetails(matched,jo.issueDate):{};
      return {...actual,id:process.id,name:process.name,qty,suggestedQty,criteria:controlItem(process,actual),
        criteriaReference:process.criteriaReference??process.criteria??"",...generated,result:actual.result||verification.result,
        acceptance:verification,isWelding:welding,isFinal:final};
    });
    return {...item,master,customers,processes};
  });
  const excluded=new Set(excludedMaterialIds);
  const includedMaterials=[...matchedMaterials,...materials].filter(row=>!excluded.has(row.id));
  return {jo,parts,items,includeOrderDetails,processLayout:4,...(working?{working}:{}),total:sum(items),materials:[...includedMaterials,...Array.from({length:blankRows},()=>({name:"",code:"",date:""}))],
    cfg:{company:cfg.company,title:defaults.title,formNumber:cfg.formNumber,formRevision:cfg.formRevision,paper:cfg.paper,
      font:cfg.font,fontSize:cfg.fontSize,dateFormat:cfg.dateFormat}};
}
export function formReference(cfg){
  if(cfg.formNumber!==undefined||cfg.formRevision!==undefined) return [cfg.formNumber??"",cfg.formRevision??""];
  const reference=cfg.reference??"";
  const legacy=reference.match(/^(.*?)\s+((?:revision|rev)(?:\.\s*|\s+|(?=\d)).+)$/i);
  return legacy?[legacy[1],legacy[2]]:[reference,""];
}
const date=(value,model)=>fmtDate(parseDate(value),model.cfg.dateFormat);
export const itemHeading=item=>"Item "+String(item.position).padStart(2,"0")+": "+(item.productCode??"");
export function infoRows(model){
  const {jo}=model;
  const rows=[["Job Order No.",jo.number],["Date",date(jo.issueDate,model)],["Issued By",jo.issuedBy]];
  if(model.includeOrderDetails!==false) rows.push(["Order Category",jo.category],["Customer / SO Reference",jo.customer],
    ["Target Completion Date",date(jo.target,model)],["Remarks",jo.remarks]);
  return rows.filter(([,value],index)=>value||(model.processLayout>=3&&index<3));
}
const itemDescription=item=>[item.productCode,...item.master,...item.customers.map(value=>"Customer / SO: "+value)].join("\n");
const processCells=(process,fields)=>fields.map(name=>process[name]??"");
function inspectionText(process,current){
  const reference=current?process.criteriaReference:process.criteria;
  return [
    reference&&(!current||reference.trim()!==process.criteria.trim())&&"Inspection criteria reference: "+reference,
    process.isFinal&&"Acceptance criteria reference: "+(process.acceptance?.reference||"____________________"),
    process.isFinal&&"Actual result: "+(process.acceptance?.result||"____________________"),
    process.isFinal&&"Authorized release: "+(process.acceptance?.release||"____________________"),
    process.isFinal&&"Release date: "+(process.acceptance?.date||"____________________"),
    !process.isFinal&&process.acceptance?.reference&&"Acceptance criteria reference: "+process.acceptance.reference,
    !process.isFinal&&process.acceptance?.result&&"Actual result: "+process.acceptance.result
  ].filter(Boolean).join("\n");
}
const cancelledLabel=jo=>"CANCELLED"+(jo.cancellationReason?.trim()?" — "+jo.cancellationReason:"");
const workingLabel="Incomplete working record";
function paperTable(headers,rows,widths,classes=""){
  return '<table'+(classes?' class="'+classes+'"':"")+'><colgroup>'+widths.map(width=>'<col style="width:'+width+'%">').join("")+'</colgroup><thead><tr>'+headers.map(label=>'<th scope="col">'+esc(label)+'</th>').join("")+'</tr></thead><tbody>'+rows.map(row=>'<tr>'+row.map(value=>'<td>'+esc(value)+'</td>').join("")+'</tr>').join("")+'</tbody></table>';
}
export function renderForm(model,logoSrc){
  const {cfg,jo,parts,items,materials}=model;
  const {current,headers,fields,labels,historical,showWorkingLabel}=layoutFor(model);
  const [formNumber,formRevision]=formReference(cfg);
  return '<article class="form-paper" style="font-family:&quot;'+esc(cfg.font.replace(/[^a-zA-Z0-9 ,_-]/g,""))+'&quot;,serif;font-size:'+Number(cfg.fontSize)+'pt"><header class="form-header">'+
    (logoSrc?'<img src="'+esc(logoSrc)+'" alt="Company logo">':"")+'<h2>'+esc(cfg.company)+'</h2><h3>'+esc(cfg.title)+'</h3>'+
    '<div class="form-number">'+esc(formNumber)+'</div><div class="form-revision">'+esc(formRevision)+'</div></header>'+
    (jo.demo?'<p><strong>DEMONSTRATION DATA</strong></p>':"")+(jo.cancelledAt?'<p><strong>'+esc(cancelledLabel(jo))+'</strong></p>':"")+
    (parts.includes("info")?'<section><h3>'+labels.info+'</h3>'+infoRows(model).map(([label,value])=>'<div><strong>'+esc(label)+'</strong> '+esc(value)+'</div>').join("")+
      paperTable(itemHeaders,items.map(row=>[row.position,itemDescription(row),row.qty]),[9,75,16])+'<p><strong>Total Qty '+esc(model.total)+'</strong></p></section>':"")+
    (parts.includes("raw")?'<section><h3>'+labels.raw+'</h3>'+paperTable(materialHeaders,materials.map(row=>[row.name,row.code,date(row.date,model)]),[40,35,25])+'</section>':"")+
    (parts.includes("process")?'<section><h3>'+labels.process+'</h3>'+items.map(item=>
      '<div class="part-heading"><h3>'+esc(itemHeading(item))+'</h3><p>Planned Qty '+esc(item.qty)+' pcs</p></div>'+
      paperTable(headers,item.processes.map(process=>processCells(process,fields)),current?[16,6,10,11,15,12,9,21]:[19,7,11,13,12,11,27],current?"form-process-table":"")+
      item.processes.map(process=>{
        const details=inspectionText(process,current);
        return details?'<p style="white-space:pre-wrap">'+esc(process.name+" — "+details)+'</p>':"";
      }).join("")
    ).join("")+'</section>':"")+
    (historical?'<footer><div class="signatures"><div>Issued By / Date ____________________</div><div>Verified By / Date ____________________</div></div><p>Job Order '+esc(jo.number)+
      (showWorkingLabel?' · '+workingLabel:"")+'</p></footer>':showWorkingLabel?'<p>'+workingLabel+'</p>':"")+'</article>';
}

// Equal outer columns center the document headings while keeping the right-hand Remarks column wide.
function layoutFor(model){
  const version=model.processLayout??1;
  const current=version>=2,historical=version<3;
  const widths=current?[23,6,10,11,15,11,9,23]:[26,7,11,14,12,10,26];
  const last=widths.length;
  return {current,historical,showWorkingLabel:version<4&&model.working,labels:historical?historicalLabels:partLabels,widths,last,allCols:[[1,last]],headerCols:[[2,last-1],[last,last]],
    infoCols:[[1,2],[3,last]],itemCols:[[1,1],[2,last-1],[last,last]],
    rawCols:current?[[1,4],[5,6],[7,8]]:[[1,3],[4,5],[6,7]],
    processCols:widths.map((_,i)=>[i+1,i+1]),
    headers:!historical?processHeaders:current?processHeaders.map(label=>label==="Control Item"?"Criteria":label):processHeaders.filter(label=>label!=="Control Item"),
    fields:current?processFields:processFields.filter(field=>field!=="criteria")};
}
const border={style:"thin",color:{argb:"FF000000"}};
const maxRowHeight=389;
const maxCellLength=32767;
const usableHeight=610;
function limitCell(value){
  if(typeof value!=="string"||value.length<=maxCellLength) return value;
  const note="\n(See print continuation)";
  const limit=maxCellLength-note.length;
  const end=value.lastIndexOf("\n",limit);
  return value.slice(0,end>0?end:limit).replace(/[\uD800-\uDBFF]$/,"")+note;
}
export function formRows(model){
  const {cfg,jo,parts,items,materials}=model;
  const {current,historical,labels,widths,last,allCols,infoCols,itemCols,rawCols,processCols,headers,fields}=layoutFor(model);
  const pages=[];
  let page,height;
  function nextPage(){page=[];pages.push(page);height=0;}
  function charsPerLine([start,end],fontSize=cfg.fontSize){
    const width=widths.slice(start-1,end).reduce((a,b)=>a+b,0);
    return Math.max(5,Math.floor(width*11/fontSize));
  }
  function measure(values,columns,min=0,cap=maxRowHeight){
    const lines=Math.max(1,...values.map((value,i)=>{
      // Allow for cell padding and wider letters in multi-line control items.
      const control=!historical&&columns[i][0]===5&&columns[i][1]===5;
      const available=charsPerLine(columns[i])-(control?1:0);
      return String(value??"").split("\n").reduce((count,line)=>{
        if(!current) return count+Math.max(1,Math.ceil(line.length/available));
        let wrapped=1, used=0;
        for(const word of line.trim().split(/\s+/)){
          if(used&&used+1+word.length>available){wrapped++;used=0;}
          if(used) used+=1;
          used+=word.length;
          const extra=Math.max(0,Math.ceil(used/available)-1);
          wrapped+=extra;
          used-=extra*available;
        }
        return count+wrapped;
      },0);
    }));
    return Math.min(cap,Math.max(min,lines*(cfg.fontSize+3)+6));
  }
  function put(values,columns=allCols,style={}){
    const rowHeight=measure(values,columns,style.min,style.cap);
    page.push({values,columns,...style,height:rowHeight});
    height+=rowHeight;
  }
  function section(part,caption,columns,extra){
    put([labels[part]],allCols,{bold:true,min:25});
    if(extra) extra();
    if(caption) put(caption,columns,{bold:true,grid:true,min:25});
  }
  function ensure(gap,repeat){
    if(height+gap>usableHeight && height){
      nextPage();
      repeat?.();
    }
  }
  nextPage();
  if(jo.demo) put(["DEMONSTRATION DATA"],allCols,{bold:true});
  if(jo.cancelledAt) put([cancelledLabel(jo)],allCols,{bold:true});
  if(parts.includes("info")){
    ensure(52);section("info");
    for(const pair of infoRows(model)){
      ensure(measure(pair,infoCols),()=>section("info"));
      put(pair,infoCols);
    }
    const infoHeader=()=>put(itemHeaders,itemCols,{bold:true,grid:true,min:25});
    ensure(70,()=>section("info"));infoHeader();
    for(const item of items){
      const values=[item.position,itemDescription(item),item.qty];
      ensure(measure(values,itemCols),()=>section("info",itemHeaders,itemCols));
      put(values,itemCols,{grid:true});
    }
    ensure(27,()=>section("info"));
    put(["Total Qty",model.total],[[1,last-1],[last,last]],{grid:true,bold:true});
  }
  if(parts.includes("raw")){
    ensure(80);section("raw",materialHeaders,rawCols);
    for(const row of materials){
      const values=[row.name,row.code,date(row.date,model)];
      ensure(measure(values,rawCols,23),()=>section("raw",materialHeaders,rawCols));
      put(values,rawCols,{grid:true,min:23});
    }
  }
  if(parts.includes("process")){
    const appendices=[];
    for(const item of items){
      const repeat=()=>section("process",headers,processCols,()=>{
        put([itemHeading(item)],allCols,{bold:true});
        put(["Planned Qty "+item.qty+" pcs"]);
      });
      const first=item.processes[0];
      ensure(100+(first?measure(processCells(first,fields),processCols):0));
      repeat();
      for(const process of item.processes){
        const cells=processCells(process,fields);
        ensure(measure(cells,processCols),repeat);
        put(cells.map(limitCell),processCols,{grid:true});
        const details=inspectionText(process,current);
        if(details){
          ensure(measure([details],allCols),repeat);
          put([details]);
        }
        if(measure(cells,processCols,0,Infinity)>maxRowHeight) appendices.push({item,process});
      }
    }
    for(const {item,process} of appendices){
      const label=()=>{put(["Print continuation — "+itemHeading(item)+" / "+process.name],allCols,{bold:true,min:26});};
      const longFields=fields.slice(1).filter((field,i)=>String(process[field]??"").length>maxCellLength||
        measure([process[field]],[processCols[i+1]],0,Infinity)>maxRowHeight);
      ensure(70);label();
      const lineWidth=charsPerLine(allCols[0]);
      const pageLines=Math.floor((maxRowHeight-6)/(cfg.fontSize+3))-2;
      for(const field of longFields){
        const entries=String(process[field]).split("\n").flatMap(line=>{
          const characters=Array.from(line);
          if(!characters.length) return [""];
          const lines=[];
          for(let index=0;index<characters.length;index+=lineWidth) lines.push(characters.slice(index,index+lineWidth).join(""));
          return lines;
        });
        for(let index=0;index<entries.length;index+=pageLines){
          const caption=headers[fields.indexOf(field)]+(index===0?" (full text)":" (continued)");
          const text=caption+"\n"+entries.slice(index,index+pageLines).join("\n");
          ensure(measure([text],allCols),label);
          put([text],allCols,{grid:true});
        }
      }
    }
  }
  if(historical){
    ensure(38);
    put(["Issued By / Date __________________","Verified By / Date __________________"],[[1,4],[5,last]],{min:33});
  }
  return pages;
}
export function createExcelForm(Excel,model,logo){
  const book=new Excel.Workbook();
  book.creator=model.cfg.company;
  const orderNo=String(model.jo.number??"");
  book.title=model.cfg.title+" — "+orderNo;
  const {cfg}=model;
  const {widths,last,headerCols,allCols,historical,showWorkingLabel}=layoutFor(model);
  const [formNumber,formRevision]=formReference(cfg);
  const centerWidth=widths.slice(1,-1).reduce((total,width)=>total+width,0);
  const headerHeight=(value,fontSize,width)=>Math.max(fontSize+8,
    String(value).split("\n").reduce((lines,line)=>lines+Math.max(1,Math.ceil(line.length/(width*11/fontSize))),0)*(fontSize+3)+4);
  const imageId=logo?book.addImage({base64:logo.data,extension:logo.extension}):null;
  const pages=formRows(model);
  for(const [index,rows] of pages.entries()){
    const sheet=book.addWorksheet(index?"Page "+String(index+1).padStart(2,"0"):"Job Order",{
      views:[{showGridLines:false}],
      pageSetup:{paperSize:cfg.paper==="Letter Portrait"?1:9,orientation:"portrait",fitToPage:true,fitToWidth:1,fitToHeight:0,
        showGridLines:false,margins:{left:0.28,right:0.28,top:0.35,bottom:0.4,header:0.15,footer:0.18},printTitlesRow:historical?"1:3":"1:2",horizontalCentered:true},
      headerFooter:{oddFooter:"&LJob Order "+orderNo.replace(/&/g,"&&")+(showWorkingLabel?"&C"+workingLabel:"")+"&RPage "+(index+1)+" of "+pages.length}
    });
    sheet.columns=widths.map(width=>({width}));
    function write(values,columns,style={}){
      const row=sheet.getRow(sheet.rowCount+1);
      row.height=style.height;
      for(const [i,[start,end]] of columns.entries()){
        if(start!==end) sheet.mergeCells(row.number,start,row.number,end);
        const cell=row.getCell(start);
        cell.value=values[i]??"";
        cell.font={name:cfg.font,size:style.fontSizes?.[i]??style.fontSize??cfg.fontSize,bold:!!style.bold,color:{argb:"FF000000"}};
        cell.alignment={vertical:style.vertical??(style.center?"middle":"top"),
          horizontal:style.alignments?.[i]??(style.center?"center":typeof cell.value==="number"?"right":"left"),wrapText:true};
        if(style.grid){
          for(let column=start;column<=end;column++){
            const target=row.getCell(column);
            target.style={...target.style,border:{
              top:border,bottom:border,...(column===start?{left:border}:{}),...(column===end?{right:border}:{})
            }};
          }
        }
      }
    }
    const referenceFont=11;
    const headerStyle={bold:true,alignments:["center","right"],vertical:"middle"};
    const companyHeight=Math.max(headerHeight(cfg.company,14,centerWidth),headerHeight(formNumber,referenceFont,widths.at(-1)));
    const titleHeight=Math.max(headerHeight(cfg.title,16,centerWidth),headerHeight(formRevision,referenceFont,widths.at(-1)));
    write([cfg.company,formNumber],headerCols,{...headerStyle,height:companyHeight,fontSizes:[14,referenceFont]});
    write([cfg.title,formRevision],headerCols,{...headerStyle,height:titleHeight,fontSizes:[16,referenceFont]});
    if(historical) write(["Job Order "+orderNo+(index?" • Continued":"")],allCols,{height:20,bold:true,center:true});
    if(logo){
      const scale=Math.min(96/logo.width,(widths[0]*7-8)/logo.width,((companyHeight+titleHeight)*4/3-4)/logo.height);
      sheet.addImage(imageId,{tl:{col:0.06,row:0.12},ext:{width:logo.width*scale,height:logo.height*scale},editAs:"oneCell"});
    }
    for(const row of rows) write(row.values,row.columns,row);
    sheet.pageSetup.printArea="A1:"+String.fromCharCode(64+last)+sheet.rowCount;
  }
  return book;
}
export async function resolveLogo(cfg){
  let data=cfg.logo;
  if(!data){
    const response=await fetch("./assets/logo.png");
    if(!response.ok) throw new Error("Company logo could not be loaded.");
    const blob=await response.blob();
    data=await new Promise((resolve,reject)=>{
      const reader=new FileReader();
      reader.onload=()=>resolve(reader.result);
      reader.onerror=reject;
      reader.readAsDataURL(blob);
    });
  }
  return new Promise((resolve,reject)=>{
    const img=new Image();
    img.onload=()=>resolve({data,width:img.naturalWidth,height:img.naturalHeight,extension:data.startsWith("data:image/jpeg")?"jpeg":"png"});
    img.onerror=()=>reject(new Error("Company logo could not be loaded."));
    img.src=data;
  });
}

