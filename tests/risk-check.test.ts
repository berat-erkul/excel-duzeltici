import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';

describe('Step 1 risk check: ExcelJS template round-trip', () => {
  it('preserves logo, fills, fonts, widths, merges and number formats', async () => {
    const templatePath = path.resolve(process.cwd(), 'fixtures', 'template.xlsx');
    const buf = fs.readFileSync(templatePath);

    const wb1 = new ExcelJS.Workbook();
    await wb1.xlsx.load(buf as unknown as ArrayBuffer);
    const outBuf = await wb1.xlsx.writeBuffer();

    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(outBuf as unknown as ArrayBuffer);

    const ws = wb2.getWorksheet('Personel');
    expect(ws).toBeDefined();
    if (!ws) return;

    // Logo image survives
    const images = ws.getImages();
    expect(images.length).toBeGreaterThanOrEqual(1);
    const imgData = wb2.getImage(Number(images[0].imageId));
    expect(imgData.extension).toBe('png');

    // Column widths survive
    expect(ws.getColumn(1).width).toBeCloseTo(14, 1);
    expect(ws.getColumn(2).width).toBeCloseTo(24, 1);

    // Header fill and font survive
    const headerCell = ws.getRow(3).getCell(1);
    expect(headerCell.value).toBe('Kod');
    expect(headerCell.font?.bold).toBe(true);
    expect(headerCell.font?.color?.argb).toBe('FFFFFFFF');
    expect(headerCell.fill?.type).toBe('pattern');
    if (headerCell.fill?.type === 'pattern') {
      expect(headerCell.fill.fgColor?.argb).toBe('FF1F4E78');
    }

    // Number formats survive
    expect(ws.getRow(4).getCell(4).numFmt).toBe('dd.mm.yyyy');
    expect(ws.getRow(4).getCell(5).numFmt).toBe('#,##0.00');

    // Merges survive
    expect(ws.model.merges).toContain('A6:D6');
  });
});
