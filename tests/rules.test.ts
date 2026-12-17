import { describe, expect, it } from 'vitest';
import { applyRules } from '../src/core/applyRules.ts';
import type { Mapping, Rule, Table, TemplateProfile } from '../src/core/types.ts';

const template: TemplateProfile = {
  sheetName: 'Personel',
  headerRow: 1,
  firstDataRow: 2,
  columns: [
    { index: 1, header: 'Kod' },
    { index: 2, header: 'Ad Soyad' },
    { index: 3, header: 'Bölüm' },
    { index: 4, header: 'Tarih' },
    { index: 5, header: 'Ücret' },
  ],
};

function makeTable(): Table {
  return {
    headerRow: 1,
    columns: [
      { index: 1, header: 'Kod' },
      { index: 2, header: 'Ad Soyad / Bölüm' },
      { index: 3, header: 'Tarih' },
      { index: 4, header: 'Ücret' },
      { index: 5, header: 'Ekstra' },
    ],
    rows: [
      { sourceRow: 2, cells: ['  00123 ', '  ali veli / bilgi işlem ', '15.03.2026', 15000, 'not'] },
      { sourceRow: 3, cells: ['00456', 'AYŞE KAYA / İNSAN KAYNAKLARI', '03.04.2026', 18000, null] },
      { sourceRow: 4, cells: ['00789', 'mehmet / muhasebe / fazla', '31.02.2026', 20000, null] },
    ],
    warnings: [
      {
        sourceRow: 2,
        column: 'Ücret',
        code: 'FORMULA_CELL',
        message: 'Formül önbellek değeri kullanıldı.',
      },
    ],
  };
}

const baseMapping: Mapping[] = [
  { source: 1, target: 1, confidence: 'exact' },
  { source: 2, target: null, confidence: 'none' },
  { source: 3, target: 4, confidence: 'exact' },
  { source: 4, target: 5, confidence: 'exact' },
  { source: 5, target: null, confidence: 'none' },
];

describe('Step 3: applyRules', () => {
  it('does not mutate input table and warns on unmapped non-empty column', () => {
    const table = makeTable();
    const snapshot = JSON.stringify(table);

    const res = applyRules(table, baseMapping, template, []);
    expect(JSON.stringify(table)).toBe(snapshot);
    expect(res.changes).toHaveLength(0);
    expect(res.warnings.some((w) => w.code === 'UNMAPPED_COLUMN' && w.column === 'Ekstra')).toBe(
      true,
    );
  });

  it('applies split first, then trim, Turkish case, date, and regex', () => {
    const table = makeTable();
    const rules: Rule[] = [
      { kind: 'split', column: 2, delimiter: '/', targets: [2, 3] },
      { kind: 'trim', columns: [1, 2, 3] },
      { kind: 'case', columns: [2, 3], mode: 'title' },
      { kind: 'date', columns: [4], order: null },
      { kind: 'regex', columns: [1], pattern: '^0+', flags: '', replacement: '' },
    ];

    const res = applyRules(table, baseMapping, template, rules);

    // Row 2: split + trim + title + date + regex
    expect(res.rows[0].cells[0]).toBe('123');
    expect(res.rows[0].cells[1]).toBe('Ali Veli');
    expect(res.rows[0].cells[2]).toBe('Bilgi İşlem');
    expect(res.rows[0].cells[3]).toEqual(new Date(Date.UTC(2026, 2, 15)));
    expect(res.rows[0].cells[4]).toBe(15000);

    // Row 3: Turkish İ/I title case + ambiguous date warning
    expect(res.rows[1].cells[1]).toBe('Ayşe Kaya');
    expect(res.rows[1].cells[2]).toBe('İnsan Kaynakları');
    expect(res.rows[1].cells[3]).toBe('03.04.2026');
    expect(res.warnings.some((w) => w.code === 'AMBIGUOUS_DATE' && w.sourceRow === 3)).toBe(true);

    // Row 4: split overflow puts unsplit value in first target (no text lost) and warns + impossible date warns
    expect(res.rows[2].cells[1]).toBe('Mehmet / Muhasebe / Fazla');
    expect(res.rows[2].cells[2]).toBeNull();
    expect(res.rows[2].cells[3]).toBe('31.02.2026');
    expect(res.warnings.some((w) => w.code === 'SPLIT_OVERFLOW' && w.sourceRow === 4)).toBe(true);
    expect(res.warnings.some((w) => w.code === 'INVALID_DATE' && w.sourceRow === 4)).toBe(true);
  });

  it('respects DMY vs MDY date order and UTC dates', () => {
    const table: Table = {
      headerRow: 1,
      columns: [{ index: 1, header: 'Tarih' }],
      rows: [
        { sourceRow: 2, cells: ['03.04.2026'] },
        { sourceRow: 3, cells: ['2026-05-06'] },
      ],
      warnings: [],
    };
    const tpl: TemplateProfile = {
      sheetName: 'S',
      headerRow: 1,
      firstDataRow: 2,
      columns: [{ index: 1, header: 'Tarih' }],
    };
    const map: Mapping[] = [{ source: 1, target: 1, confidence: 'exact' }];

    const dmy = applyRules(table, map, tpl, [{ kind: 'date', columns: [1], order: 'DMY' }]);
    expect(dmy.rows[0].cells[0]).toEqual(new Date(Date.UTC(2026, 3, 3)));
    expect(dmy.rows[1].cells[0]).toEqual(new Date(Date.UTC(2026, 4, 6)));

    const mdy = applyRules(table, map, tpl, [{ kind: 'date', columns: [1], order: 'MDY' }]);
    expect(mdy.rows[0].cells[0]).toEqual(new Date(Date.UTC(2026, 2, 4)));
  });

  it('does not apply rules to formula cells and handles Turkish upper/lower/sentence case', () => {
    const table: Table = {
      headerRow: 1,
      columns: [
        { index: 1, header: 'Metin' },
        { index: 2, header: 'FormülMetin' },
      ],
      rows: [{ sourceRow: 2, cells: ['istanbul IĞDIR. yeni cümle', '  dokunma  '] }],
      warnings: [
        { sourceRow: 2, column: 'FormülMetin', code: 'FORMULA_CELL', message: 'Formül' },
      ],
    };
    const tpl: TemplateProfile = {
      sheetName: 'S',
      headerRow: 1,
      firstDataRow: 2,
      columns: [
        { index: 1, header: 'Metin' },
        { index: 2, header: 'FormülMetin' },
      ],
    };
    const map: Mapping[] = [
      { source: 1, target: 1, confidence: 'exact' },
      { source: 2, target: 2, confidence: 'exact' },
    ];

    const upper = applyRules(table, map, tpl, [{ kind: 'case', columns: [1, 2], mode: 'upper' }]);
    expect(upper.rows[0].cells[0]).toBe('İSTANBUL IĞDIR. YENİ CÜMLE');
    expect(upper.rows[0].cells[1]).toBe('  dokunma  ');

    const sentence = applyRules(table, map, tpl, [{ kind: 'case', columns: [1], mode: 'sentence' }]);
    expect(sentence.rows[0].cells[0]).toBe('İstanbul ığdır. Yeni cümle');
  });
});
