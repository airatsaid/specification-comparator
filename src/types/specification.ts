export type CellValue = string | number | boolean | Date | null;
export interface SpecRow { id:string; excelRow:number; values:CellValue[]; normalized:string[]; sectionPath:string[]; kind:'header'|'section'|'item'|'empty'; position:string; quantity:number|null; mdm:string; }
export interface SpecDocument { fileName:string; sheetName:string; headers:string[]; rows:SpecRow[]; columnCount:number; rowCount:number; quantityColumn:number; warnings:string[]; errors:string[]; columnMap:Record<string,number>; }
