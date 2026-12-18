import ExcelJS from 'exceljs';
import type { CellValue, SpecDocument, SpecRow } from '../types/specification';
import { normalize, numeric } from '../utils/normalization';
const aliases:Record<string,string[]>={position:['поз','поз.','номер позиции'],name:['наименование','наименование и техническая характеристика'],type:['тип','марка','обозначение'],mdm:['код мдм','мдм'],unit:['ед измерения','ед. измерения'],quantity:['количество','кол-во','количество, шт']};
function column(headers:string[],key:string):number { const h=headers.map(normalize); for(const a of aliases[key]??[]) { const i=h.findIndex(v=>v===normalize(a)||v.startsWith(normalize(a))); if(i>=0)return i; } return -1; }
function valueOf(v:ExcelJS.CellValue):CellValue {
 if(v===null||v===undefined)return null;
 if(v instanceof Date)return v;
 if(typeof v==='object'&&('formula' in v||'sharedFormula' in v||'result' in v)){
  const formula=v as ExcelJS.CellValue & {result?:unknown;formula?:string};
  if(formula.result!==undefined)return formula.result as CellValue;
  const expression=typeof formula.formula==='string'?(formula.formula.startsWith('=')?formula.formula:`=${formula.formula}`):'';
  return (expression?numeric(expression):null)??(expression||null);
 }
 if(typeof v==='object'&&'text' in v)return String((v as {text:string}).text);
 if(typeof v==='object'&&'richText' in v)return (v as {richText:{text:string}[]}).richText.map(x=>x.text).join('');
 return v as CellValue;
}
export async function readSpecification(file:File):Promise<SpecDocument>{
 const errors:string[]=[],warnings:string[]=[];
 if(!file.name.toLowerCase().endsWith('.xlsx'))throw new Error('Поддерживаются только файлы .xlsx');
 const wb=new ExcelJS.Workbook(); await wb.xlsx.load(await file.arrayBuffer()); const sheet=wb.worksheets[0];
 if(!sheet)throw new Error('В книге отсутствует лист');
 const headers=Array.from({length:sheet.columnCount},(_,i)=>String(valueOf(sheet.getRow(1).getCell(i+1).value)??'').trim());
 if(!headers.some(Boolean))errors.push('В первой строке не найдены заголовки столбцов');
 const qCol=column(headers,'quantity'),nameCol=column(headers,'name');
 if(qCol<0)errors.push('Не удалось определить столбец количества');
 if(nameCol<0)errors.push('Не удалось определить столбец наименования');
 const pCol=column(headers,'position'),mdmCol=column(headers,'mdm');
 if(mdmCol<0)warnings.push('Столбец кода МДМ не обнаружен; сопоставление будет опираться на другие признаки');
 const rows:SpecRow[]=[]; let sectionStack:{name:string;indent:number}[]=[];
 for(let r=2;r<=sheet.rowCount;r++){
  const values=Array.from({length:sheet.columnCount},(_,c)=>valueOf(sheet.getRow(r).getCell(c+1).value));
  const nonempty=values.some(v=>v!==null&&String(v).trim()!=='');
  const name=String(values[nameCol]??'').trim();
  const hasQuantity=qCol>=0&&values[qCol]!==null&&String(values[qCol]).trim()!=='';
  const kind:SpecRow['kind']=!nonempty?'empty':(!hasQuantity&&name&&values.filter(v=>v!==null&&String(v).trim()!=='').length<=2?'section':'item');
  if(kind==='section')sectionStack=[{name:name.trim(),indent:0}];
  const pos=pCol>=0?String(values[pCol]??'').trim():'';
  const mdm=mdmCol>=0?normalize(values[mdmCol]):'';
  rows.push({id:`r${r}`,excelRow:r,values,normalized:values.map(normalize),sectionPath:sectionStack.map(section=>section.name),kind,position:pos,quantity:qCol>=0?numeric(values[qCol]):null,mdm});
 }
 const items=rows.filter(x=>x.kind==='item');
 if(!items.length)errors.push('Не обнаружены строки спецификационных позиций');
 const formulaQuantities=items.filter(x=>qCol>=0&&typeof x.values[qCol]==='string'&&String(x.values[qCol]).startsWith('=')&&x.quantity===null).length;
 if(formulaQuantities)warnings.push(`${formulaQuantities} формул количества не удалось вычислить автоматически`);
 const emptyNames=items.filter(x=>!String(x.values[nameCol]??'').trim()).length;
 if(emptyNames)warnings.push(`${emptyNames} позиций без наименования`);
 const duplicatePositions=new Set(items.map(x=>x.position).filter(Boolean).filter((v,i,a)=>a.indexOf(v)!==i));
 if(duplicatePositions.size)warnings.push(`Повторяющиеся номера позиций: ${[...duplicatePositions].join(', ')}`);
 return {fileName:file.name,sheetName:sheet.name,headers,rows,columnCount:sheet.columnCount,rowCount:sheet.rowCount,quantityColumn:qCol,warnings,errors,columnMap:{position:pCol,name:nameCol,type:column(headers,'type'),mdm:mdmCol,quantity:qCol,unit:column(headers,'unit')}};
}
