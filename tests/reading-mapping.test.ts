import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { readTemplate } from '../src/core/readTemplate.ts';
import { readMessy } from '../src/core/readMessy.ts';
import { mapColumns } from '../src/core/mapColumns.ts';

describe('Step 2: Reading and mapping', () => {
  it('readTemplate detects header below logo and blank rows', async () => {
    const buf = fs.readFileSync(path.resolve(process.cwd(), 'fixtures', 'template.xlsx'));
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf as unknown as ArrayBuffer);

    const profile = readTemplate(wb);
    expect(profile.sheetName).toBe('Personel');
    expect(profile.headerRow).toBe(3);
    expect(profile.firstDataRow).toBe(4);
    expect(profile.columns).toEqual([
      { index: 1, header: 'Kod' },
      { index: 2, header: 'Ad Soyad' },
      { index: 3, header: 'Bölüm' },
      { index: 4, header: 'Başlangıç Tarihi' },
      { index: 5, header: 'Ücret' },
    ]);
  });

  it('readMessy handles shifted header, blank rows, leading-zero codes and formulas', async () => {
    const buf = fs.readFileSync(path.resolve(process.cwd(), 'fixtures', 'messy.xlsx'));
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf as unknown as ArrayBuffer);

    const table = readMessy(wb);
    expect(table.columns.map((c) => c.header)).toEqual([
      'kod',
      'Ad Soyad / Bölüm',
      'Başlangıç Tarihi',
      'Ücret',
      'Notlar',
    ]);
    // Column A was empty, so columns start at index 2
    expect(table.columns[0].index).toBe(2);

    // Row 6 was blank, so 4 data rows: 5, 7, 8, 9
    expect(table.rows.map((r) => r.sourceRow)).toEqual([5, 7, 8, 9]);
    // Leading-zero code preserved as string
    expect(table.rows[0].cells[0]).toBe('00123');
    // Formula cell unwrapped to cached result with warning
    expect(table.rows[0].cells[3]).toBe(15000);
    expect(table.warnings.some((w) => w.code === 'FORMULA_CELL' && w.sourceRow === 5)).toBe(true);
  });

  it('readMessy reads merged cells once, unwraps rich text and hyperlinks, and warns on rows above header', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Test');
    ws.getRow(1).getCell(1).value = 'Rapor Başlığı'; // non-empty row above header
    ws.getRow(3).getCell(1).value = 'Ad';
    ws.getRow(3).getCell(2).value = 'Bağlantı';
    ws.getRow(3).getCell(3).value = 'Not';

    ws.getRow(4).getCell(1).value = {
      richText: [{ text: 'Ali ' }, { text: 'Veli' }],
    };
    ws.getRow(4).getCell(2).value = {
      text: 'Web Sitesi',
      hyperlink: 'https://example.com',
    };
    ws.getRow(4).getCell(3).value = 'Birleşik';
    ws.mergeCells('C4:C5'); // C5 is merged with C4; C5 should be read as null, not repeated

    ws.getRow(5).getCell(1).value = 'Ayşe';
    ws.getRow(5).getCell(2).value = 'Yok';

    const table = readMessy(wb, 'Test', 3);
    expect(table.warnings.some((w) => w.code === 'ROW_ABOVE_HEADER' && w.sourceRow === 1)).toBe(
      true,
    );
    expect(table.rows).toHaveLength(2);
    expect(table.rows[0].cells).toEqual(['Ali Veli', 'Web Sitesi', 'Birleşik']);
    expect(table.rows[1].cells).toEqual(['Ayşe', 'Yok', null]);
  });

  it('mapColumns matches Turkish headers, fuzzy headers, and prevents duplicate targets', () => {
    const template = [
      { index: 1, header: 'İsim Soyisim' },
      { index: 2, header: 'Şehir' },
      { index: 3, header: 'Kod' },
    ];
    const source = [
      { index: 1, header: '  isim-soyisim ' }, // exact after Turkish lowercase + punctuation strip
      { index: 2, header: 'İsim Soyisim' }, // duplicate header -> cannot share target 1
      { index: 3, header: 'Sehir' }, // fuzzy match to Şehir
      { index: 4, header: 'Bilinmeyen' }, // unmatched
    ];

    const mappings = mapColumns(source, template);
    expect(mappings).toEqual([
      { source: 1, target: 1, confidence: 'exact' },
      { source: 2, target: null, confidence: 'none' },
      { source: 3, target: 2, confidence: 'fuzzy' },
      { source: 4, target: null, confidence: 'none' },
    ]);
  });

  it('readMessy returns detected headerRow even when blank rows follow the header', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Veri');
    ws.getRow(2).values = ['Kod', 'Ad'];
    // Row 3 is blank
    ws.getRow(4).values = ['001', 'Ali'];

    const table = readMessy(wb);
    expect(table.headerRow).toBe(2);
    expect(table.rows).toHaveLength(1);
    expect(table.rows[0].sourceRow).toBe(4);
  });
});
