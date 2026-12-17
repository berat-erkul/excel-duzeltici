import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { readTemplate } from '../src/core/readTemplate.ts';
import { readMessy } from '../src/core/readMessy.ts';
import { mapColumns } from '../src/core/mapColumns.ts';
import { applyRules } from '../src/core/applyRules.ts';
import { writeOutput } from '../src/core/writeOutput.ts';
import type { Rule } from '../src/core/types.ts';

describe('Step 4: End-to-end template + messy -> output', () => {
  it('writes cleaned rows into template, preserves logo/styles/totals, and adds Değişiklikler sheet', async () => {
    const templateBuf = fs.readFileSync(path.resolve(process.cwd(), 'fixtures', 'template.xlsx'));
    const messyBuf = fs.readFileSync(path.resolve(process.cwd(), 'fixtures', 'messy.xlsx'));

    const tplWb = new ExcelJS.Workbook();
    await tplWb.xlsx.load(templateBuf as unknown as ArrayBuffer);
    const profile = readTemplate(tplWb);

    const messyWb = new ExcelJS.Workbook();
    await messyWb.xlsx.load(messyBuf as unknown as ArrayBuffer);
    const table = readMessy(messyWb);

    const mapping = mapColumns(table.columns, profile.columns);
    const splitSourceCol = table.columns.find((c) => c.header === 'Ad Soyad / Bölüm')!.index;

    const rules: Rule[] = [
      { kind: 'split', column: splitSourceCol, delimiter: '/', targets: [2, 3] },
      { kind: 'trim', columns: [1, 2, 3] },
      { kind: 'case', columns: [2, 3], mode: 'title' },
      { kind: 'date', columns: [4], order: 'DMY' },
    ];

    const applied = applyRules(table, mapping, profile, rules);
    const allWarnings = [...table.warnings, ...applied.warnings];

    const outBuf = await writeOutput(
      templateBuf as unknown as ArrayBuffer,
      profile,
      applied.rows,
      applied.changes,
      allWarnings,
    );

    // Reopen output workbook and verify everything
    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.load(outBuf);

    const ws = outWb.getWorksheet('Personel');
    expect(ws).toBeDefined();
    if (!ws) return;

    // Logo preserved
    expect(ws.getImages().length).toBeGreaterThanOrEqual(1);

    // Column widths preserved
    expect(ws.getColumn(1).width).toBeCloseTo(14, 1);
    expect(ws.getColumn(2).width).toBeCloseTo(24, 1);

    // Header preserved
    expect(ws.getRow(3).getCell(1).value).toBe('Kod');
    expect(ws.getRow(3).getCell(1).fill?.type).toBe('pattern');

    // 4 messy rows written at rows 4..7
    expect(ws.getRow(4).getCell(1).value).toBe('00123');
    expect(ws.getRow(4).getCell(2).value).toBe('Ahmet Yılmaz');
    expect(ws.getRow(4).getCell(3).value).toBe('Bilgi İşlem');
    expect(ws.getRow(4).getCell(4).value).toEqual(new Date(Date.UTC(2026, 2, 15)));
    expect(ws.getRow(4).getCell(4).numFmt).toBe('dd.mm.yyyy');
    expect(ws.getRow(4).getCell(5).value).toBe(15000);
    expect(ws.getRow(4).getCell(5).numFmt).toBe('#,##0.00');

    expect(ws.getRow(5).getCell(2).value).toBe('Ayşe Kaya');
    expect(ws.getRow(5).getCell(3).value).toBe('İnsan Kaynakları');
    expect(ws.getRow(5).getCell(4).value).toEqual(new Date(Date.UTC(2026, 3, 5)));

    // Row 6 had split overflow (3 parts for 2 targets) -> kept unsplit without discarding text
    expect(ws.getRow(6).getCell(1).value).toBe('00789');
    expect(ws.getRow(6).getCell(2).value).toBe('Mehmet Demir / Muhasebe / Ekstra');
    expect(ws.getRow(6).getCell(3).value).toBeNull();
    expect(ws.getRow(6).getCell(4).value).toEqual(new Date(Date.UTC(2026, 3, 3)));
    expect(allWarnings.some((w) => w.code === 'SPLIT_OVERFLOW')).toBe(true);

    // Row 7 had impossible date 31.02.2026 -> kept as text
    expect(ws.getRow(7).getCell(4).value).toBe('31.02.2026');

    // Totals row moved from row 6 to row 8 (4 data rows at 4..7)
    expect(ws.getRow(8).getCell(1).value).toBe('Toplam');
    expect(ws.model.merges).toContain('A8:D8');
    expect(ws.getRow(8).getCell(5).value).toEqual({ formula: 'SUM(E4:E7)' });

    // Report sheet exists as last sheet named Değişiklikler
    const lastSheet = outWb.worksheets[outWb.worksheets.length - 1];
    expect(lastSheet.name).toBe('Değişiklikler');
    expect(lastSheet.rowCount).toBeGreaterThan(applied.changes.length);
  });
});
