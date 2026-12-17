import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { readTemplate } from '../src/core/readTemplate.ts';
import { readMessy } from '../src/core/readMessy.ts';
import { writeOutput } from '../src/core/writeOutput.ts';
import { applyRules } from '../src/core/applyRules.ts';
import type { Mapping, Row, Rule, Table, TemplateProfile } from '../src/core/types.ts';

describe('Review fixes', () => {
  it('Fix 1: sample rows with same-row formulas are removed and formulas fill down when unmapped', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Satış');
    ws.getRow(1).values = ['Ürün', 'Adet', 'Fiyat', 'Tutar'];
    ws.getRow(2).values = ['Örnek1', 2, 5, { formula: 'B2*C2', result: 10 }];
    ws.getRow(3).values = ['Örnek2', 1, 5, { formula: 'B3*C3', result: 5 }];
    const tplBuf = await wb.xlsx.writeBuffer();

    const tplWb = new ExcelJS.Workbook();
    await tplWb.xlsx.load(tplBuf as ArrayBuffer);
    const profile = readTemplate(tplWb);

    // 3 real rows; Tutar (col 4) is unmapped (null in Row.cells)
    const rows: Row[] = [
      { sourceRow: 2, cells: ['Kalem', 3, 10, null] },
      { sourceRow: 3, cells: ['Defter', 2, 25, null] },
      { sourceRow: 4, cells: ['Silgi', 5, 4, null] },
    ];

    const outBuf = await writeOutput(tplBuf as ArrayBuffer, profile, rows, [], []);
    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.load(outBuf);
    const outWs = outWb.getWorksheet('Satış')!;

    // Sample rows Örnek1/Örnek2 must be gone; only 3 data rows at rows 2..4
    expect(outWs.getRow(2).getCell(1).value).toBe('Kalem');
    expect(outWs.getRow(3).getCell(1).value).toBe('Defter');
    expect(outWs.getRow(4).getCell(1).value).toBe('Silgi');
    expect(outWs.getRow(5).getCell(1).value).toBeNull();

    // Tutar column (col 4) had same-row formula =B2*C2 in sample row and no mapped source value,
    // so it should fill down with adjusted row numbers
    expect(outWs.getRow(2).getCell(4).value).toEqual({ formula: 'B2*C2' });
    expect(outWs.getRow(3).getCell(4).value).toEqual({ formula: 'B3*C3' });
    expect(outWs.getRow(4).getCell(4).value).toEqual({ formula: 'B4*C4' });
  });

  it('Fix 2: split fallback puts unsplit value in first target if empty, or preserves non-empty target with warning including original text', () => {
    const tpl: TemplateProfile = {
      sheetName: 'S',
      headerRow: 1,
      firstDataRow: 2,
      columns: [
        { index: 1, header: 'Ad' },
        { index: 2, header: 'Soyad' },
      ],
    };
    const table: Table = {
      headerRow: 1,
      columns: [
        { index: 1, header: 'Kişi Bilgisi' },
        { index: 2, header: 'Mevcut Ad' },
      ],
      rows: [
        { sourceRow: 2, cells: ['Ali Veli Can', null] }, // overflow -> col 1 empty -> put whole in col 1
        { sourceRow: 3, cells: [12345, null] }, // numeric -> cannot split -> put whole in col 1 + warn
        { sourceRow: 4, cells: ['999', null] }, // formula cell -> cannot split -> put whole in col 1 + warn
        { sourceRow: 5, cells: ['Mehmet Can Demir', 'Zeynep'] }, // overflow -> col 1 non-empty ('Zeynep') -> keep 'Zeynep', warn with 'Mehmet Can Demir'
      ],
      warnings: [
        { sourceRow: 4, column: 'Kişi Bilgisi', code: 'FORMULA_CELL', message: 'Formül' },
      ],
    };
    const mapping: Mapping[] = [
      { source: 1, target: null, confidence: 'none' },
      { source: 2, target: 1, confidence: 'exact' },
    ];
    const rules: Rule[] = [{ kind: 'split', column: 1, delimiter: ' ', targets: [1, 2] }];

    const res = applyRules(table, mapping, tpl, rules);
    expect(res.rows[0].cells[0]).toBe('Ali Veli Can');
    expect(res.rows[0].cells[1]).toBeNull();
    expect(res.warnings.some((w) => w.sourceRow === 2 && w.code === 'SPLIT_OVERFLOW')).toBe(true);

    expect(res.rows[1].cells[0]).toBe(12345);
    expect(res.warnings.some((w) => w.sourceRow === 3 && w.code === 'SPLIT_UNSPLITTABLE')).toBe(true);

    expect(res.rows[2].cells[0]).toBe('999');
    expect(res.warnings.some((w) => w.sourceRow === 4 && w.code === 'SPLIT_UNSPLITTABLE')).toBe(true);

    expect(res.rows[3].cells[0]).toBe('Zeynep');
    const row5Warn = res.warnings.find((w) => w.sourceRow === 5);
    expect(row5Warn).toBeDefined();
    expect(row5Warn?.message).toContain('Mehmet Can Demir');
  });

  it('Fix 3: split never overwrites non-empty target from another source column and records real before value in Change', () => {
    const tpl: TemplateProfile = {
      sheetName: 'S',
      headerRow: 1,
      firstDataRow: 2,
      columns: [
        { index: 1, header: 'Ad' },
        { index: 2, header: 'Soyad' },
      ],
    };
    const table: Table = {
      headerRow: 1,
      columns: [
        { index: 1, header: 'Kişi' },
        { index: 2, header: 'Soyad' },
      ],
      rows: [
        { sourceRow: 2, cells: ['Ali Veli', 'Yılmaz'] }, // Soyad (col 2) non-empty from another source -> do not overwrite!
        { sourceRow: 3, cells: ['Ayşe', 'Demir'] }, // fewer parts (1 < 2), col 1 empty, col 2 untouched ('Demir')!
        { sourceRow: 4, cells: ['Can Öz', null] }, // col 2 empty -> split succeeds, Change.before must be null (target's real previous value)
      ],
      warnings: [],
    };
    const mapping: Mapping[] = [
      { source: 1, target: null, confidence: 'none' },
      { source: 2, target: 2, confidence: 'exact' },
    ];
    const rules: Rule[] = [{ kind: 'split', column: 1, delimiter: ' ', targets: [1, 2] }];

    const res = applyRules(table, mapping, tpl, rules);

    // Row 2: Soyad ('Yılmaz') preserved, unsplit 'Ali Veli' placed in empty Ad (col 1) + warning
    expect(res.rows[0].cells[0]).toBe('Ali Veli');
    expect(res.rows[0].cells[1]).toBe('Yılmaz');
    expect(res.warnings.some((w) => w.sourceRow === 2 && w.code === 'SPLIT_TARGET_CONFLICT')).toBe(true);

    // Row 3: 'Ayşe' has 1 part < 2 targets; Ad gets 'Ayşe', Soyad ('Demir') untouched
    expect(res.rows[1].cells[0]).toBe('Ayşe');
    expect(res.rows[1].cells[1]).toBe('Demir');

    // Row 4: split succeeds; Change.before must be null (target's real previous value), not 'Can Öz'
    expect(res.rows[2].cells[0]).toBe('Can');
    expect(res.rows[2].cells[1]).toBe('Öz');
    const row4Changes = res.changes.filter((c) => c.sourceRow === 4 && c.rule === 'split');
    expect(row4Changes).toHaveLength(2);
    expect(row4Changes[0].before).toBeNull();
    expect(row4Changes[1].before).toBeNull();
  });

  it('Fix 4: readMessy emits POSSIBLE_TOTAL_ROW warning without deleting the row', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Veri');
    ws.getRow(1).values = ['Ad', 'Tutar'];
    ws.getRow(2).values = ['a', 10];
    ws.getRow(3).values = ['b', 20];
    ws.getRow(4).values = ['TOPLAM', 30];

    const table = readMessy(wb);
    // Does not delete the row automatically
    expect(table.rows).toHaveLength(3);
    expect(table.rows[2].sourceRow).toBe(4);
    expect(
      table.warnings.some((w) => w.code === 'POSSIBLE_TOTAL_ROW' && w.sourceRow === 4),
    ).toBe(true);
  });

  it('Fix 5: App.tsx delegates applyRules to a Web Worker and never runs applyRules on the main thread', () => {
    const appSource = fs.readFileSync(
      path.resolve(process.cwd(), 'src', 'ui', 'App.tsx'),
      'utf8',
    );
    expect(appSource).not.toMatch(/from\s+['"]\.\.\/core\/applyRules/);
    expect(appSource).toContain('useApplyRulesWorker');
  });

  it('Fix 6: writeOutput throws a clear Turkish error instead of truncating rows when footer has an image', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Veri');
    ws.getRow(1).values = ['Ad', 'Tutar'];
    ws.getRow(2).values = ['Örnek', 100];
    ws.getRow(3).values = ['Toplam', { formula: 'SUM(B2:B2)', result: 100 }];

    // Add a tiny 1x1 PNG image anchored in the footer row (row 3 -> 0-based row 2)
    const pngBase64 =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
    const imgId = wb.addImage({
      buffer: Buffer.from(pngBase64, 'base64') as unknown as ExcelJS.Buffer,
      extension: 'png',
    });
    ws.addImage(imgId, { tl: { col: 0, row: 2 }, ext: { width: 20, height: 20 } });

    const tplBuf = await wb.xlsx.writeBuffer();
    const tplWb = new ExcelJS.Workbook();
    await tplWb.xlsx.load(tplBuf as ArrayBuffer);
    const profile = readTemplate(tplWb);

    const rows: Row[] = [
      { sourceRow: 2, cells: ['A', 10] },
      { sourceRow: 3, cells: ['B', 20] },
      { sourceRow: 4, cells: ['C', 30] },
    ];

    await expect(writeOutput(tplBuf as ArrayBuffer, profile, rows, [], [])).rejects.toThrow(
      /görsel|taşınamadı|kesilemez/i,
    );
  });
});
