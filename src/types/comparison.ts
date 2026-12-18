import type { SpecRow } from './specification';
export type ChangeKind='added'|'removed'|'quantity'|'characteristics'|'multiple';
export interface FieldDifference { column:number; oldValue:unknown; newValue:unknown; }
export interface MatchCandidate { oldRow:SpecRow; newRow:SpecRow; confidence:number; matched:string[]; different:string[]; }
export interface ComparisonChange { kind:ChangeKind; oldRow?:SpecRow; newRow?:SpecRow; quantityDelta?:number; differences:FieldDifference[]; confidence?:number; }
export interface ComparisonStats { checked:number; added:number; removed:number; quantity:number; characteristics:number; multiple:number; uncertain:number; unchanged:number; }
export interface ComparisonResult { changes:ComparisonChange[]; candidates:MatchCandidate[]; stats:ComparisonStats; headers:string[]; warnings:string[]; }
