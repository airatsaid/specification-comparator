import ExcelJS from 'exceljs';
import type { ComparisonChange, ComparisonResult } from '../types/comparison';
import type { SpecDocument } from '../types/specification';
import { normalize, numeric } from '../utils/normalization';

const fills: Record<string, string> = { added: 'E2F3E8', removed: 'FCE4E4', quantity: 'FFF2CC', characteristics: 'DDEBF7', multiple: 'EADCF8' };
const formulaLike = (value: ExcelJS.CellValue): value is ExcelJS.CellValue & Record<string, unknown> =>
  !!value && typeof value === 'object' && ('formula' in value || 'sharedFormula' in value);

function resolvedValue(cell: ExcelJS.Cell, location: string): ExcelJS.CellValue {
  const value = cell.value;
  if (!formulaLike(value)) return value;
  const formulaValue = value as unknown as { formula?: unknown; result?: unknown };
  if (formulaValue.result !== undefined) return formulaValue.result as ExcelJS.CellValue;
  const formula = typeof formulaValue.formula === 'string' ? formulaValue.formula : '';
  const calculated = formula ? numeric(formula.startsWith('=') ? formula : `=${formula}`) : null;
  if (calculated !== null) return calculated;
  throw new Error(`Не удалось получить вычисленное значение формулы в ${location}. Откройте исходный файл в Excel, пересчитайте формулы и сохраните его повторно.`);
}
function materializeFormulas(sheet: ExcelJS.Worksheet, label: string): void {
  for (let r = 1; r <= sheet.rowCount; r++) {
    const row = sheet.getRow(r);
    for (let c = 1; c <= Math.max(sheet.columnCount, row.cellCount); c++) {
      const cell = row.getCell(c);
      if (formulaLike(cell.value)) cell.value = resolvedValue(cell, `${label}, лист «${sheet.name}», ячейка ${cell.address}`);
    }
  }
}
function cloneStyle(source: ExcelJS.Cell, target: ExcelJS.Cell): void {
  target.style = structuredClone(source.style);
  if (source.numFmt) target.numFmt = source.numFmt;
}
function fillRow(sheet: ExcelJS.Worksheet, rowNumber: number, color: string): void {
  const row = sheet.getRow(rowNumber);
  for (let c = 1; c <= sheet.columnCount; c++) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${color}` } };
}
function clearRowFill(sheet: ExcelJS.Worksheet, rowNumber: number): void {
  const row = sheet.getRow(rowNumber);
  for (let c = 1; c <= sheet.columnCount; c++) row.getCell(c).fill = { type: 'pattern', pattern: 'none' };
}
function displayValue(value: unknown): string {
  if (value === null || value === undefined || value === '') return '—';
  if (value instanceof Date) return value.toLocaleDateString('ru-RU');
  return String(value);
}
function changeDescription(change: ComparisonChange, newDoc: SpecDocument): string {
  if (change.kind === 'added') return 'Добавлена в новой версии спецификации';
  if (change.kind === 'removed') return 'Исключена из новой версии спецификации';
  const details: string[] = [];
  if (change.quantityDelta !== undefined && change.oldRow && change.newRow)
    details.push(`Количество: ${displayValue(change.oldRow.quantity)} → ${displayValue(change.newRow.quantity)}`);
  for (const difference of change.differences) {
    if (difference.column === newDoc.quantityColumn) continue;
    const header = newDoc.headers[difference.column] || `Столбец ${difference.column + 1}`;
    details.push(`${header}: ${displayValue(difference.oldValue)} → ${displayValue(difference.newValue)}`);
  }
  return details.join('; ') || 'Обнаружено изменение';
}
function copyOldRow(source: ExcelJS.Row, target: ExcelJS.Row, oldDoc: SpecDocument, newDoc: SpecDocument,
  outputColumn: (zeroBasedColumn: number) => number, label: string): void {
  target.height = source.height;
  for (let oldIndex = 0; oldIndex < oldDoc.headers.length; oldIndex++) {
    const newIndex = newDoc.headers.findIndex(header => normalize(header) === normalize(oldDoc.headers[oldIndex]));
    if (newIndex < 0) continue;
    const sourceCell = source.getCell(oldIndex + 1);
    const targetCell = target.getCell(outputColumn(newIndex));
    targetCell.value = resolvedValue(sourceCell, `${label}, ячейка ${sourceCell.address}`);
    cloneStyle(sourceCell, targetCell);
  }
}
function shiftSourceRows(rowBySource: Map<number, number>, insertAt: number): void {
  for (const [sourceRow, outputRow] of rowBySource) if (outputRow >= insertAt) rowBySource.set(sourceRow, outputRow + 1);
}

export async function createChangeWorkbook(oldFile: File, newFile: File, oldDoc: SpecDocument, newDoc: SpecDocument, result: ComparisonResult): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await newFile.arrayBuffer());
  const sheet = wb.worksheets[0];
  if (!sheet) throw new Error('Не найден лист новой спецификации');
  const oldWb = new ExcelJS.Workbook();
  await oldWb.xlsx.load(await oldFile.arrayBuffer());
  const oldSheet = oldWb.worksheets[0];
  if (!oldSheet) throw new Error('Не найден лист старой спецификации');

  // ExcelJS does not calculate formulas. Materialize all formulas in retained output worksheets.
  for (const worksheet of wb.worksheets) materializeFormulas(worksheet, 'Новая спецификация');

  const noteIndex = newDoc.headers.findIndex(header => normalize(header) === normalize('Примечание'));
  const insertColumnAt = noteIndex >= 0 ? noteIndex + 2 : sheet.columnCount + 1;
  const styleSourceColumn = noteIndex >= 0 ? noteIndex + 1 : Math.max(1, sheet.columnCount);
  sheet.spliceColumns(insertColumnAt, 0, []);
  const changeColumn = insertColumnAt;
  const changeHeader = sheet.getRow(1).getCell(changeColumn);
  cloneStyle(sheet.getRow(1).getCell(styleSourceColumn), changeHeader);
  changeHeader.value = 'Изменения';
  changeHeader.alignment = { ...changeHeader.alignment, vertical: 'middle', wrapText: true };
  sheet.getColumn(changeColumn).width = 44;
  const outputColumn = (zeroBasedColumn: number): number => zeroBasedColumn + 1 + (zeroBasedColumn >= insertColumnAt - 1 ? 1 : 0);

  const rowBySource = new Map<number, number>(newDoc.rows.map(row => [row.excelRow, row.excelRow]));
  const changesByNew = new Map(result.changes.filter(change => change.newRow).map(change => [change.newRow!.id, change]));
  // Keep the full new specification. Unchanged positions have no fill.
  for (const row of newDoc.rows) {
    if (row.kind !== 'item') continue;
    const outputRow = rowBySource.get(row.excelRow);
    if (outputRow === undefined) continue;
    clearRowFill(sheet, outputRow);
    const change = changesByNew.get(row.id);
    const changeCell = sheet.getRow(outputRow).getCell(changeColumn);
    if (!change) { changeCell.value = null; continue; }
    fillRow(sheet, outputRow, fills[change.kind]);
    changeCell.value = changeDescription(change, newDoc);
  }

  // Restore old-only positions in their section, with quantity zero.
  const removed = result.changes.filter(change => change.kind === 'removed' && change.oldRow)
    .sort((a, b) => a.oldRow!.excelRow - b.oldRow!.excelRow);
  const groups = new Map<string, ComparisonChange[]>();
  for (const change of removed) {
    const key = (change.oldRow!.sectionPath ?? []).join('\u001f');
    const group = groups.get(key) ?? [];
    group.push(change);
    groups.set(key, group);
  }
  for (const [sectionKey, group] of groups) {
    const sectionRows = newDoc.rows.filter(row => row.sectionPath.join('\u001f') === sectionKey)
      .map(row => rowBySource.get(row.excelRow)).filter((row): row is number => row !== undefined);
    let cursor: number;
    if (sectionRows.length) cursor = Math.max(...sectionRows) + 1;
    else {
      const oldSection = oldDoc.rows.find(row => row.kind === 'section' && row.sectionPath.join('\u001f') === sectionKey);
      if (oldSection) {
        const headingAt = sheet.rowCount + 1;
        const heading = sheet.insertRow(headingAt, []);
        copyOldRow(oldSheet.getRow(oldSection.excelRow), heading, oldDoc, newDoc, outputColumn, 'Старая спецификация');
        cursor = headingAt + 1;
      } else cursor = sheet.rowCount + 1;
    }
    for (const change of group) {
      const oldRow = change.oldRow!;
      const insertedAt = cursor;
      const target = sheet.insertRow(insertedAt, []);
      copyOldRow(oldSheet.getRow(oldRow.excelRow), target, oldDoc, newDoc, outputColumn, 'Старая спецификация');
      if (newDoc.quantityColumn >= 0) target.getCell(outputColumn(newDoc.quantityColumn)).value = 0;
      target.getCell(changeColumn).value = 'Исключена из новой версии спецификации';
      fillRow(sheet, insertedAt, fills.removed);
      shiftSourceRows(rowBySource, insertedAt);
      cursor++;
    }
  }

  sheet.spliceRows(1, 0, [], []);
  const legend = sheet.getRow(1);
  legend.height = 24;
  legend.getCell(1).value = 'ЛЕГЕНДА ИЗМЕНЕНИЙ';
  legend.getCell(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  legend.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF24232D' } };
  const labels: [string, string][] = [
    ['ДОБАВЛЕНО', fills.added], ['ИСКЛЮЧЕНО', fills.removed], ['ИЗМЕНЕНО КОЛИЧЕСТВО', fills.quantity],
    ['ИЗМЕНЕНЫ ХАРАКТЕРИСТИКИ', fills.characteristics], ['НЕСКОЛЬКО ИЗМЕНЕНИЙ', fills.multiple],
  ];
  let column = 2;
  for (const [label, color] of labels) {
    const cell = legend.getCell(column++);
    cell.value = label;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${color}` } };
    cell.font = { bold: true, size: 9 };
  }
  const header = sheet.getRow(3);
  header.height = 34;
  header.eachCell(cell => {
    cell.font = { ...cell.font, bold: true };
    cell.alignment = { ...cell.alignment, vertical: 'middle', wrapText: true };
  });
  sheet.views = [{ state: 'frozen', ySplit: 3 }];
  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
