import type { SpecDocument, SpecRow } from '../types/specification'; import type { MatchCandidate } from '../types/comparison'; import { normalize, similarity } from '../utils/normalization';
const item=(r:SpecRow)=>r.kind==='item';
export function scorePair(a:SpecRow,b:SpecRow,oldDoc:SpecDocument,newDoc:SpecDocument):MatchCandidate { const matched:string[]=[],different:string[]=[]; let score=0,weight=0;
 const add=(label:string,w:number,s:number)=>{weight+=w;score+=w*s;if(s>=.92)matched.push(label);else if(s<.7)different.push(label);};
 const am=normalize(a.mdm),bm=normalize(b.mdm); if(am&&bm)add('Код МДМ',34,am===bm?1:0);
 const nameA=normalize(a.values[oldDoc.columnMap.name]),nameB=normalize(b.values[newDoc.columnMap.name]); add('Наименование',24,similarity(nameA,nameB));
 const typeA=oldDoc.columnMap.type>=0?normalize(a.values[oldDoc.columnMap.type]):'',typeB=newDoc.columnMap.type>=0?normalize(b.values[newDoc.columnMap.type]):''; if(typeA||typeB)add('Тип / марка',16,typeA===typeB?1:similarity(typeA,typeB));
 const unitA=oldDoc.columnMap.unit>=0?normalize(a.values[oldDoc.columnMap.unit]):'',unitB=newDoc.columnMap.unit>=0?normalize(b.values[newDoc.columnMap.unit]):''; if(unitA||unitB)add('Единица измерения',8,unitA===unitB?1:0);
 const secA=normalize(a.sectionPath.join('/')),secB=normalize(b.sectionPath.join('/')); add('Раздел',10,secA===secB?1:similarity(secA,secB));
 if(a.position&&b.position)add('Номер позиции',5,a.position===b.position?1:0);
 const otherA=a.normalized.filter((v,i)=>v&&i!==oldDoc.quantityColumn&&i!==oldDoc.columnMap.name&&i!==oldDoc.columnMap.mdm),otherB=b.normalized.filter((v,i)=>v&&i!==newDoc.quantityColumn&&i!==newDoc.columnMap.name&&i!==newDoc.columnMap.mdm); if(otherA.length&&otherB.length){const common=otherA.filter(v=>otherB.includes(v)).length;add('Другие поля',3,common/Math.max(otherA.length,otherB.length));}
 return {oldRow:a,newRow:b,confidence:Math.round(weight?score/weight*100:0),matched,different}; }
export function findMatches(oldDoc:SpecDocument,newDoc:SpecDocument,autoThreshold=95,reviewThreshold=75){ const oldRows=oldDoc.rows.filter(item),newRows=newDoc.rows.filter(item); const all:MatchCandidate[]=[]; for(const a of oldRows)for(const b of newRows){const c=scorePair(a,b,oldDoc,newDoc); if(c.confidence>=reviewThreshold)all.push(c);}
 all.sort((a,b)=>b.confidence-a.confidence); const usedOld=new Set<string>(),usedNew=new Set<string>(),automatic:MatchCandidate[]=[],review:MatchCandidate[]=[];
 for(const c of all){if(usedOld.has(c.oldRow.id)||usedNew.has(c.newRow.id))continue; if(c.confidence>=autoThreshold){automatic.push(c);usedOld.add(c.oldRow.id);usedNew.add(c.newRow.id);}else if(c.confidence>=reviewThreshold)review.push(c);}
 return {automatic,review,unmatchedOld:oldRows.filter(r=>!usedOld.has(r.id)&&!review.some(c=>c.oldRow.id===r.id)),unmatchedNew:newRows.filter(r=>!usedNew.has(r.id)&&!review.some(c=>c.newRow.id===r.id))}; }
