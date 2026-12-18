import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import type { ComparisonResult } from '../src/types/comparison';
import type { SpecDocument, SpecRow } from '../src/types/specification';
import { createChangeWorkbook } from '../src/services/excelWriter';

const headers = ['Поз.', 'Наименование', 'Количество', 'Примечание'];
const makeRow = (id: string, excelRow: number, values: (string | number | null)[], quantity: number): SpecRow => ({
  id, excelRow, values, normalized: values.map(value => String(value ?? '').toLowerCase()),
  sectionPath: ['Кабельная продукция'], kind: 'item', position: String(values[0] ?? ''), quantity, mdm: '',
});
const makeDoc = (fileName: string, rows: SpecRow[]): SpecDocument => ({
  fileName, sheetName: 'Лист1', headers, rows, columnCount: headers.length, rowCount: rows.length + 1,
  quantityColumn: 2, warnings: [], errors: [],
  columnMap: { position: 0, name: 1, quantity: 2, unit: -1, type: -1, mdm: -1 },
});
const makeFile = async (rows: Array<(string | number | { formula: string; result?: number } | null)[]>): Promise<File> => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Лист1');
  sheet.addRow(headers);
  rows.forEach(row => sheet.addRow(row as ExcelJS.CellValue[]));
  const buffer = await workbook.xlsx.writeBuffer();
  return new File([buffer], 'fixture.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
};

describe('Excel change workbook', () => {
  it('keeps unchanged rows unfilled, describes changes in a new column and exports removed rows with quantity zero', async () => {
    const oldUnchanged = makeRow('r2', 2, ['1', 'Кабель АВБ', 5, ''], 5);
    const oldChanged = makeRow('r3', 3, ['2', 'Труба ПНД', 1, ''], 1);
    const removed = makeRow('r4', 4, ['3', 'Старый материал', 7, ''], 7);
    const newUnchanged = makeRow('r2', 2, ['1', 'Кабель АВБ', 5, ''], 5);
    const newChanged = makeRow('r3', 3, ['2', 'Труба ПНД', 2, ''], 2);
    const oldDoc = makeDoc('old.xlsx', [oldUnchanged, oldChanged, removed]);
    const newDoc = makeDoc('new.xlsx', [newUnchanged, newChanged]);
    const result: ComparisonResult = {
      headers, candidates: [], warnings: [],
      changes: [
        { kind: 'quantity', oldRow: oldChanged, newRow: newChanged, quantityDelta: 1, differences: [{ column: 2, oldValue: 1, newValue: 2 }] },
        { kind: 'removed', oldRow: removed, differences: [] },
      ],
      stats: { checked: 5, added: 0, removed: 1, quantity: 1, characteristics: 0, multiple: 0, uncertain: 0, unchanged: 1 },
    };

    const oldFile = await makeFile([['1', 'Кабель АВБ', 5, ''], ['2', 'Труба ПНД', 1, ''], ['3', 'Старый материал', 7, '']]);
    const newFile = await makeFile([['1', 'Кабель АВБ', 5, ''], ['2', 'Труба ПНД', 2, '']]);
    const blob = await createChangeWorkbook(oldFile, newFile, oldDoc, newDoc, result);
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await blob.arrayBuffer());
    const sheet = output.worksheets[0]!;

    expect(sheet.getRow(3).getCell(5).value).toBe('Изменения');
    expect(sheet.getRow(4).getCell(1).value).toBe('1');
    expect(sheet.getRow(4).getCell(5).value).toBeNull();
    expect(sheet.getRow(4).getCell(1).fill?.pattern ?? 'none').toBe('none');
    expect(sheet.getRow(5).getCell(3).value).toBe(2);
    expect(String(sheet.getRow(5).getCell(5).value)).toContain('Количество: 1 → 2');
    expect(sheet.getRow(5).getCell(1).fill.fgColor?.argb).toBe('FFFFF2CC');
    const removedRow = [4, 5, 6].find(row => sheet.getRow(row).getCell(2).value === 'Старый материал');
    expect(removedRow).toBeDefined();
    expect(sheet.getRow(removedRow!).getCell(3).value).toBe(0);
    expect(sheet.getRow(removedRow!).getCell(5).value).toBe('Исключена из новой версии спецификации');
    expect(sheet.getRow(removedRow!).getCell(1).fill.fgColor?.argb).toBe('FFFCE4E4');
  });

  it('replaces formulas with calculated values in the exported workbook', async () => {
    const oldRow = makeRow('r2', 2, ['1', 'Расчётная позиция', 1, ''], 1);
    const newRow = makeRow('r2', 2, ['1', 'Расчётная позиция', 2, ''], 2);
    const oldDoc = makeDoc('old.xlsx', [oldRow]);
    const newDoc = makeDoc('new.xlsx', [newRow]);
    const result: ComparisonResult = {
      headers, candidates: [], warnings: [],
      changes: [{ kind: 'quantity', oldRow, newRow, quantityDelta: 1, differences: [{ column: 2, oldValue: 1, newValue: 2 }] }],
      stats: { checked: 2, added: 0, removed: 0, quantity: 1, characteristics: 0, multiple: 0, uncertain: 0, unchanged: 0 },
    };
    const oldFile = await makeFile([['1', 'Расчётная позиция', 1, '']]);
    const newFile = await makeFile([['1', 'Расчётная позиция', { formula: '2/1' }, '']]);
    const blob = await createChangeWorkbook(oldFile, newFile, oldDoc, newDoc, result);
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await blob.arrayBuffer());
    const exportedCell = output.worksheets[0]!.getRow(4).getCell(3).value;
    expect(exportedCell).toBe(2);
    expect(exportedCell && typeof exportedCell === 'object' && 'formula' in exportedCell).toBe(false);
  });
});
