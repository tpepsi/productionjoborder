import {fifoStores, read, transaction, stamped, changeInputs, audit, productionChanged} from "./database.js";
import {updateAllocation} from "./fifo-engine.js";
import {uid, now, str, normalize, integer, parseDate, key, errorIf} from "./utils.js";

export const mappingSettingsId="welding-import-mappings";
export const readImportState=()=>read("productionImports","settings");
const months=dates=>[...new Set(dates.filter(Boolean).map(date=>date.slice(0,7)))].sort();
const savedMonths=batch=>Array.isArray(batch.periods)?batch.periods:months([batch.firstDate,batch.lastDate]);

export function inspectImport(batches,source,preview,contentHash){
  const duplicate=batches.find(batch=>batch.hash===source.hash||batch.contentHash===contentHash);
  const periods=months(preview.valid.map(row=>row.date));
  const conflicts=batches.filter(batch=>batch.status==="Imported"&&savedMonths(batch).some(period=>periods.includes(period)))
    .sort((a,b)=>a.id.localeCompare(b.id));
  return {duplicate,periods,conflicts,conflictKey:key(conflicts.map(row=>[row.id,row.updatedAt??""]))};
}
async function saveProfiles(tx,profiles){
  if(!profiles.length) return;
  const previous=await tx.get("settings",mappingSettingsId);
  const unique=new Map((previous?.profiles??[]).map(row=>[row.signature,row]));
  for(const profile of profiles) unique.set(profile.signature,profile);
  await tx.put("settings",stamped({id:mappingSettingsId,profiles:[...unique.values()]},previous));
}
export async function commitImport(source,preview,contentHash,{replacementId="",review,approval}={}){
  const result=await transaction([...fifoStores,"importExceptions","auditLogs"],"readwrite",async tx=>{
    const batches=await tx.all("productionImports");
    const decision=inspectImport(batches,source,preview,contentHash);
    if(decision.duplicate) return {duplicate:decision.duplicate};
    const needsReview=preview.unrecognized.length||decision.conflicts.length;
    if(needsReview&&review?.conflictKey!==decision.conflictKey) return {needsReview:true};
    const replacement=decision.conflicts.find(row=>row.id===replacementId);
    errorIf(replacementId&&!replacement,"The selected import changed. Review the workbook again.");
    errorIf(!preview.rows.length,"No production records were found in this workbook.");
    const state=await tx.get("settings","state");
    const nextSequence=state.sequence+1,sequence=replacement?.sequence??nextSequence;
    const stamp=now(),id=uid();
    const dates=preview.valid.map(row=>row.date).sort();
    const batch=stamped({id,name:source.name,hash:source.hash,contentHash,sequence,status:preview.valid.length?"Imported":"Exceptions only",
      validCount:preview.valid.length,invalidCount:preview.invalid.length,skipped:preview.skipped,qty:preview.validQty,
      processedSheets:preview.processed,periods:decision.periods,firstDate:dates[0]??"",lastDate:dates.at(-1)??"",
      replacesId:replacementId,mappings:source.mappings,sheets:preview.sheets});
    if(replacement) await tx.put("productionImports",stamped({...replacement,status:"Replaced",replacedBy:id},replacement));
    await tx.add("productionImports",batch);
    const sheetIndexes=new Map(source.book.SheetNames.map((name,i)=>[name,i]));
    const withSource=row=>({...row,id:uid(),batchId:id,workbookName:source.name,sheetIndex:sheetIndexes.get(row.sheetName),
      importSequence:sequence,importedAt:stamp,createdAt:stamp,updatedAt:stamp});
    await Promise.all(preview.valid.map(row=>tx.add("productionOutputs",withSource(row))));
    await Promise.all(preview.invalid.map(row=>tx.add("importExceptions",withSource(row))));
    await saveProfiles(tx,source.profiles??[]);
    let version;
    if(preview.valid.length){
      await changeInputs(tx,{sequence:nextSequence});
      version=await updateAllocation(tx,state,replacement?"Replacing "+replacement.name:"Importing "+source.name,approval);
    }else{
      await tx.put("settings",stamped({...state,sequence:nextSequence},state));
    }
    await audit(tx,replacement?"Welding workbook replaced":"Welding workbook imported",id,{
      name:source.name,replacementId,valid:preview.valid.length,invalid:preview.invalid.length,qty:preview.validQty,
      samePeriodImportsReviewed:decision.conflicts.map(row=>row.id),allocationVersion:version?.id
    });
    return {batch,version};
  });
  if(result.batch) productionChanged();
  return result;
}
export const correctable=row=>!row.resolvedAt&&row.rowNumber&&row.productCode!==undefined&&
  !row.quantityFormula&&!row.reason?.includes("Formula in production quantity");

export async function resolveImportException(id,values,approval){
  const date=parseDate(values.date),operator=str(values.operator),productCode=str(values.productCode),reference=str(values.reference);
  const productKey=normalize(productCode);
  errorIf(!date||!operator||!productKey||!integer(values.qty)||!reference,
    "Provide a verified date, operator, product code, positive whole quantity and verification reference.");
  const row=await transaction([...fifoStores,"importExceptions","auditLogs"],"readwrite",async tx=>{
    const exception=await tx.get("importExceptions",id);
    errorIf(!exception||!correctable(exception),"This exception needs a corrected workbook or has already been resolved.");
    const batch=await tx.get("productionImports",exception.batchId);
    errorIf(!batch||batch.status==="Replaced","This source was replaced. Use the active workbook to correct its records.");
    const qty=Number(values.qty),state=await tx.get("settings","state");
    const {id:exceptionId,...source}=exception;
    const output=stamped({...source,id:uid(),date,operator,productCode,productKey,qty,validation:"Valid",
      reason:"",resolvesExceptionId:exceptionId,review:{date,operator,productCode,qty,reference}},exception);
    await tx.add("productionOutputs",output);
    await tx.put("importExceptions",stamped({...exception,resolvedAt:now(),resolvedOutputId:output.id},exception));
    const dates=[batch.firstDate,batch.lastDate,date].filter(Boolean).sort();
    await tx.put("productionImports",stamped({...batch,status:"Imported",firstDate:dates[0],lastDate:dates.at(-1),
      periods:[...new Set([...savedMonths(batch),date.slice(0,7)])].sort(),
      validCount:batch.validCount+1,qty:batch.qty+qty},batch));
    await changeInputs(tx);
    const version=await updateAllocation(tx,state,"Saving a verified welding correction",approval);
    await audit(tx,"Welding exception resolved",exceptionId,{outputId:output.id,reference,allocationVersion:version.id});
    return output;
  });
  productionChanged();
  return row;
}

