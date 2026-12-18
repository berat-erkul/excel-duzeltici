import type ExcelJS from 'exceljs';
import type { Rule, TemplateProfile } from './types.ts';
import { unwrapCell } from './cellUtils.ts';

export type Suggestion = {
  rule: Rule;
  reason: string;
};

function detectCaseMode(sample: string): 'upper' | 'lower' | 'title' | null {
  const letters = sample.match(/\p{L}/gu);
  if (!letters || letters.length <= 1) return null;

  const upper = sample.toLocaleUpperCase('tr-TR');
  const lower = sample.toLocaleLowerCase('tr-TR');

  if (sample === upper && sample !== lower) {
    return 'upper';
  }
  if (sample === lower && sample !== upper) {
    return 'lower';
  }

  const title = lower.replace(
    /(^|\s)(\p{L})/gu,
    (_m, space: string, ch: string) => space + ch.toLocaleUpperCase('tr-TR'),
  );
  if (sample === title) {
    return 'title';
  }

  return null;
}

function isDateNumFmt(numFmt?: string): boolean {
  if (!numFmt || numFmt === 'General' || numFmt === '@') return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '');
  return /(?:d{1,4}.*m{1,4}|m{1,4}.*d{1,4}|y{2,4})/i.test(cleaned);
}

const CASE_MODE_LABELS: Record<'upper' | 'lower' | 'title', string> = {
  upper: 'TÜMÜ BÜYÜK',
  lower: 'tümü küçük',
  title: 'Baş Harfler Büyük',
};

/**
 * Inspects the template's first data row and suggests trim, case, and date rules.
 * Never suggests regex or split rules.
 */
export function suggestRules(workbook: ExcelJS.Workbook, profile: TemplateProfile): Suggestion[] {
  const ws = workbook.getWorksheet(profile.sheetName) ?? workbook.worksheets[0];
  if (!ws) return [];

  const row = ws.getRow(profile.firstDataRow);
  const suggestions: Suggestion[] = [];
  const textColumns: number[] = [];
  const dateColumns: number[] = [];

  for (const col of profile.columns) {
    const cell = row.getCell(col.index);
    const { value } = unwrapCell(cell);

    if (value instanceof Date || isDateNumFmt(cell.numFmt)) {
      dateColumns.push(col.index);
      continue;
    }

    if (typeof value === 'string' && value.trim() !== '') {
      textColumns.push(col.index);
      const mode = detectCaseMode(value.trim());
      if (mode) {
        suggestions.push({
          rule: { kind: 'case', columns: [col.index], mode },
          reason: `"${col.header}" örnek verisi "${CASE_MODE_LABELS[mode]}" biçiminde.`,
        });
      }
    }
  }

  if (dateColumns.length > 0) {
    suggestions.push({
      rule: { kind: 'date', columns: dateColumns, order: null },
      reason: 'Şablonda tarih biçimli sütunlar tespit edildi.',
    });
  }

  if (textColumns.length > 0) {
    suggestions.push({
      rule: { kind: 'trim', columns: textColumns },
      reason: 'Metin sütunlarındaki baş/son boşlukları temizlemek için önerildi.',
    });
  }

  return suggestions;
}
