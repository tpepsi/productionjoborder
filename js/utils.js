export const uid = () => crypto.randomUUID?.() ?? [...crypto.getRandomValues(new Uint8Array(16))].map(value => value.toString(16).padStart(2,"0")).join("");
export const now = () => new Date().toISOString();
export const str = value => String(value ?? "").trim();
export const esc = value => String(value ?? "").replace(/[&<>"']/g, char => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[char]));
export const sum = (rows, key = "qty") => rows.reduce((total, row) => total + (Number(row[key]) || 0), 0);
export const num = value => Number(value ?? 0).toLocaleString("en-MY", {maximumFractionDigits:8});
export const integer = value => /^\d+$/.test(str(value)) && Number.isSafeInteger(Number(value)) && Number(value) > 0;
export const sortText = (a,b) => String(a ?? "").localeCompare(String(b ?? ""), "en", {numeric:true});
export const inRange = (date,start,end) => Boolean(date) && (!start || date >= start) && (!end || date <= end);
export function today(){
  const d = new Date();
  return [d.getFullYear(),String(d.getMonth()+1).padStart(2,"0"),String(d.getDate()).padStart(2,"0")].join("-");
}
export function normalize(code){
  return str(code).toUpperCase().replace(/\s+/g," ")
    .replace(/(?<=[0-9)'"])\s*[X×]\s*(?=[(0-9])/g,"X")
    .replace(/\s*([()])\s*/g,"$1");
}
export function parseDate(value, {date1904=false, sheetName=false} = {}){
  if (value instanceof Date) return Number.isNaN(+value) ? "" : value.toISOString().slice(0,10);
  if (typeof value === "number"){
    if (!Number.isInteger(value) || value < (date1904 ? 0 : 1) || value > 2958465 || (!date1904 && value === 60)) return "";
    const base = date1904 ? Date.UTC(1904,0,1) : value < 60 ? Date.UTC(1899,11,31) : Date.UTC(1899,11,30);
    const result = new Date(base + value * 86400000).toISOString().slice(0,10);
    return /^\d{4}-\d{2}-\d{2}$/.test(result) ? result : "";
  }
  let d,m,y;
  const text = str(value);
  const iso = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const local = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
  const short = sheetName && text.match(/^(\d{2})(\d{2})(\d{2})$/);
  if (iso) [,y,m,d] = iso;
  else if (local) [,d,m,y] = local;
  else if (short) { [,d,m,y] = short; y = "20"+y; }
  else return "";
  const date = new Date(Date.UTC(+y,+m-1,+d));
  return date.getUTCDate() === +d && date.getUTCMonth()+1 === +m && date.getUTCFullYear() === +y ? date.toISOString().slice(0,10) : "";
}
let dateFormat = "DD/MM/YYYY";
export const setDateFormat = value => { dateFormat = value; };
export function fmtDate(date, format=dateFormat){
  if (!date) return "";
  const [y,m,d] = date.slice(0,10).split("-");
  return format === "YYYY-MM-DD" ? [y,m,d].join("-") : format === "DD MMM YYYY" ? new Intl.DateTimeFormat("en-GB",{day:"2-digit",month:"short",year:"numeric",timeZone:"UTC"}).format(new Date(date.slice(0,10)+"T00:00:00Z")) : [d,m,y].join("/");
}
export function group(rows,key){
  const result = new Map();
  for(const row of rows){
    const value = key(row);
    if(!result.has(value)) result.set(value,[]);
    result.get(value).push(row);
  }
  return result;
}
export const key = (...parts) => JSON.stringify(parts);
export const orderStatus = (jo,qty) => jo.cancelledAt ? "Cancelled" : qty >= jo.plannedQty ? "Welding Completed" : qty > 0 ? "Welding in progress" : "Pending welding";
export const idOptions = (rows, label, selected="", placeholder="Select…") => '<option value="">'+esc(placeholder)+'</option>'+rows.map(row=>'<option value="'+esc(row.id)+'" '+(row.id===selected?"selected":"")+'>'+esc(label(row))+'</option>').join("");
export const options = (values, selected="", placeholder=null) => (placeholder===null?"":'<option value="">'+esc(placeholder)+'</option>')+values.map(value=>'<option '+(value===selected?"selected ":"")+'value="'+esc(value)+'">'+esc(value)+'</option>').join("");
export const datalist = (id,values) => '<datalist id="'+id+'">'+[...new Set(values.filter(Boolean))].sort(sortText).map(value=>'<option value="'+esc(value)+'"></option>').join("")+'</datalist>';
export const field = (label,name,value="",type="text",attrs="") => '<label class="field">'+esc(label)+'<input type="'+type+'" name="'+name+'" value="'+esc(value)+'" '+attrs+'></label>';
export const textArea = (label,name,value="") => '<label class="field">'+esc(label)+'<textarea name="'+name+'">'+esc(value)+'</textarea></label>';
export const selectField = (label,name,body,attrs="") => '<label class="field">'+esc(label)+'<select name="'+name+'" '+attrs+'>'+body+'</select></label>';
export function searchableSelect(markup,count,label){
  if(count<15) return markup;
  return '<div class="select-search"><input type="search" data-select-search aria-label="'+esc(label)+'" placeholder="'+esc(label)+'">'+markup+'</div>';
}
export const button = (label,action,kind="secondary",attrs="") => '<button type="button" class="'+kind+'" data-action="'+action+'" '+attrs+'>'+esc(label)+'</button>';
export const actionId = id => 'data-id="'+esc(id)+'"';
export const empty = text => '<p class="empty">'+esc(text)+'</p>';
export const badge = (text,kind="") => '<span class="badge '+kind+'">'+esc(text)+'</span>';
export function table(headers, rows, message="No records found.", extra=""){
  if(!rows.length) return empty(message);
  return '<div class="table-wrap '+extra+'"><table><thead><tr>'+headers.map(label=>'<th scope="col">'+label+'</th>').join("")+'</tr></thead><tbody>'+rows.map(row=>'<tr>'+row.map(value=>'<td>'+value+'</td>').join("")+'</tr>').join("")+'</tbody></table></div>';
}
export const card = (title,body,id="") => '<section class="card" '+(id?'id="'+id+'"':"")+'><div class="card-head"><h2>'+esc(title)+'</h2></div>'+body+'</section>';
export const formData = form => Object.fromEntries(new FormData(form));
export const errorIf = (bad,message) => { if(bad) throw new Error(message); };
export const unique = rows => [...new Set(rows)];
export function download(data, name, type){
  const url = URL.createObjectURL(new Blob([data],{type}));
  const link = Object.assign(document.createElement("a"),{href:url,download:name});
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(()=>URL.revokeObjectURL(url),60000);
}
export const fileName = value => str(value).replace(/[^a-zA-Z0-9._-]+/g,"-").slice(0,110) || "export";
let toastTimer;
export function notify(message, error=false){
  const el = document.querySelector("#toast");
  if(!el) return;
  el.className = "toast"+(error?" error":"");
  el.textContent = message;
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(()=>{el.hidden=true;},5500);
}
export function guarded(fn){
  return async event => {
    try{ await fn(event); }
    catch(error){ console.error(error); notify(error.message || String(error),true); }
  };
}
export async function busy(label, fn){
  const indicator = document.querySelector("#busy");
  if(indicator){ indicator.querySelector("span").textContent=label; indicator.hidden=false; }
  try{
    await new Promise(resolve=>setTimeout(resolve,30));
    return await fn();
  }finally{ if(indicator) indicator.hidden=true; }
}
const libraries = {};
function loadScript(name,file){
  if(globalThis[name]) return Promise.resolve(globalThis[name]);
  if(!libraries[name]) libraries[name] = new Promise((resolve,reject)=>{
    const script = document.createElement("script");
    script.src = "./vendor/"+file;
    script.onload = ()=>globalThis[name] ? resolve(globalThis[name]) : reject(new Error(name+" failed to initialize."));
    script.onerror = ()=>reject(new Error("Spreadsheet library is unavailable. Check vendor/"+file+"."));
    document.head.append(script);
  }).catch(error=>{delete libraries[name];throw error;});
  return libraries[name];
}
export const sheetJS = () => loadScript("XLSX","xlsx.full.min.js");
export const excelJS = () => loadScript("ExcelJS","exceljs.min.js");
export const xlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
export async function exportTables(name,sheets){
  return busy("Preparing Excel export…",async()=>{
    const Excel = await excelJS();
    const book = new Excel.Workbook();
    book.creator = "JUN Production Job Order System";
    for(const {title,headers,rows,notes=[],footer} of sheets){
      const ws = book.addWorksheet(title,{views:[{showGridLines:false}],pageSetup:{paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0}});
      for(const note of notes) ws.addRow([note]);
      const header=ws.addRow(headers);
      header.font={bold:true,color:{argb:"FFFFFFFF"}};
      header.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF0865A3"}};
      rows.forEach(row=>ws.addRow(row));
      ws.autoFilter={from:{row:header.number,column:1},to:{row:footer?ws.rowCount:header.number,column:headers.length}};
      if(footer) ws.addRow(footer).font={bold:true};
      ws.views=[{showGridLines:false,state:"frozen",ySplit:header.number}];
      ws.columns.forEach((column,i)=>{
        column.width=Math.min(65,Math.max(i===0 && notes.length ? 25 : 12, headers[i].length+4,...rows.slice(0,200).map(row=>String(row[i]??"").length+2)));
        column.alignment={vertical:"top",wrapText:true};
      });
    }
    download(await book.xlsx.writeBuffer(),fileName(name)+".xlsx",xlsxType);
  });
}

