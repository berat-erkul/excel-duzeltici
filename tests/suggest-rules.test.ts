import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { readTemplate } from '../src/core/readTemplate.ts';
import { readMessy } from '../src/core/readMessy.ts';
import { mapColumns } from '../src/core/mapColumns.ts';
import { applyRules } from '../src/core/applyRules.ts';
import { suggestRules } from '../src/core/suggestRules.ts';

describe('Step B1: suggestRules', () => {
  it('detects Turkish upper, Title, and lower case; skips single-letter, no-letter, unclear, and numeric columns', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Test');
    ws.getRow(1).values = ['Üst', 'Başlık', 'Alt', 'TekHarf', 'Kod', 'Karışık', 'Sayı'];
    ws.getRow(2).values = ['İSTANBUL', 'İstanbul', 'ıspanak', 'A', '00123', 'iPhone', 42];

    const profile = readTemplate(wb);
    const suggestions = suggestRules(wb, profile);

    const caseSuggestions = suggestions.filter((s) => s.rule.kind === 'case');
    expect(caseSuggestions).toHaveLength(3);
    expect(caseSuggestions[0].rule).toEqual({ kind: 'case', columns: [1], mode: 'upper' });
    expect(caseSuggestions[1].rule).toEqual({ kind: 'case', columns: [2], mode: 'title' });
    expect(caseSuggestions[2].rule).toEqual({ kind: 'case', columns: [3], mode: 'lower' });

    // Trim covers text columns 1..6 (not numeric column 7)
    const trimSuggestion = suggestions.find((s) => s.rule.kind === 'trim');
    expect(trimSuggestion?.rule).toEqual({ kind: 'trim', columns: [1, 2, 3, 4, 5, 6] });

    // Never suggests regex or split
    expect(suggestions.some((s) => s.rule.kind === 'regex' || s.rule.kind === 'split')).toBe(
      false,
    );
  });

  it('suggests date rule with order: null for real Date or date numFmt', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Tarih');
    ws.getRow(1).values = ['Tarih1', 'Tarih2', 'Tutar'];
    ws.getRow(2).getCell(1).value = new Date(Date.UTC(2026, 0, 15));
    ws.getRow(2).getCell(2).value = '15.01.2026';
    ws.getRow(2).getCell(2).numFmt = 'dd.mm.yyyy';
    ws.getRow(2).getCell(3).value = 1000;
    ws.getRow(2).getCell(3).numFmt = '#,##0.00';

    const profile = readTemplate(wb);
    const suggestions = suggestRules(wb, profile);

    const dateSuggestion = suggestions.find((s) => s.rule.kind === 'date');
    expect(dateSuggestion?.rule).toEqual({ kind: 'date', columns: [1, 2], order: null });
  });

  it('end-to-end: fixture template + messy with all suggestions enabled produces expected case and trimming', async () => {
    const tplBuf = fs.readFileSync(path.resolve(process.cwd(), 'fixtures', 'template.xlsx'));
    const messyBuf = fs.readFileSync(path.resolve(process.cwd(), 'fixtures', 'messy.xlsx'));

    const tplWb = new ExcelJS.Workbook();
    await tplWb.xlsx.load(tplBuf as unknown as ArrayBuffer);
    const profile = readTemplate(tplWb);
    const suggestions = suggestRules(tplWb, profile);

    const messyWb = new ExcelJS.Workbook();
    await messyWb.xlsx.load(messyBuf as unknown as ArrayBuffer);
    const table = readMessy(messyWb);
    const mapping = mapColumns(table.columns, profile.columns);

    const rules = suggestions.map((s) => s.rule);
    const res = applyRules(table, mapping, profile, rules);

    // Row 1 ('00123', '  ahmet yılmaz / bilgi işlem ') -> trimmed and Title Case
    expect(res.rows[0].cells[0]).toBe('00123');
    expect(res.rows[0].cells[1]).toBe('Ahmet Yılmaz / Bilgi İşlem');
    // Unambiguous date '15.03.2026' parsed; ambiguous '03.04.2026' warned (order: null)
    expect(res.rows[0].cells[3]).toEqual(new Date(Date.UTC(2026, 2, 15)));
    expect(res.warnings.some((w) => w.code === 'AMBIGUOUS_DATE')).toBe(true);
  });
});
