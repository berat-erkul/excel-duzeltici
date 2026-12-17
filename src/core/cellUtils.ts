import type ExcelJS from 'exceljs';
import type { CellValue } from './types.ts';

export type UnwrappedCell = {
  value: CellValue;
  isFormula: boolean;
  hasCachedResult: boolean;
};

function unwrapRichText(richText: Array<{ text: string }>): string {
  return richText.map((part) => part.text).join('');
}

function normalizeScalar(val: unknown): CellValue {
  if (val === null || val === undefined) return null;
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return val;
  }
  if (val instanceof Date) {
    return Number.isNaN(val.getTime()) ? null : val;
  }
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if (Array.isArray(obj.richText)) {
      return unwrapRichText(obj.richText as Array<{ text: string }>);
    }
    if ('text' in obj && 'hyperlink' in obj) {
      const textVal = obj.text;
      if (typeof textVal === 'string') return textVal;
      if (textVal && typeof textVal === 'object' && Array.isArray((textVal as { richText?: unknown }).richText)) {
        return unwrapRichText((textVal as { richText: Array<{ text: string }> }).richText);
      }
      return String(obj.hyperlink ?? '');
    }
  }
  return String(val);
}

/**
 * Unwraps an ExcelJS cell into a plain CellValue, reading merged cells only at their master cell
 * and extracting cached results from formula cells without evaluating formulas.
 */
export function unwrapCell(cell: ExcelJS.Cell): UnwrappedCell {
  if (cell.isMerged && cell.master && cell.address !== cell.master.address) {
    return { value: null, isFormula: false, hasCachedResult: false };
  }

  const raw = cell.value;
  if (raw === null || raw === undefined) {
    return { value: null, isFormula: false, hasCachedResult: false };
  }

  if (typeof raw === 'object' && !(raw instanceof Date)) {
    const obj = raw as unknown as Record<string, unknown>;
    if ('formula' in obj || 'sharedFormula' in obj) {
      if ('result' in obj && obj.result !== undefined && obj.result !== null) {
        if (typeof obj.result === 'object' && 'error' in (obj.result as Record<string, unknown>)) {
          return { value: null, isFormula: true, hasCachedResult: false };
        }
        return {
          value: normalizeScalar(obj.result),
          isFormula: true,
          hasCachedResult: true,
        };
      }
      return { value: null, isFormula: true, hasCachedResult: false };
    }
    if ('error' in obj) {
      return { value: null, isFormula: false, hasCachedResult: false };
    }
  }

  return {
    value: normalizeScalar(raw),
    isFormula: false,
    hasCachedResult: false,
  };
}

export function isCellEmpty(value: CellValue): boolean {
  if (value === null || value === undefined) return true;
  if (typeof value === 'string') return value.trim() === '';
  return false;
}

export function cellToHeaderString(value: CellValue): string {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  return String(value).trim();
}

export function normalizeHeader(header: string): string {
  return header
    .trim()
    .toLocaleLowerCase('tr-TR')
    .replace(/[\p{P}\p{S}]+/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Checks whether a cell text contains a Turkish or English totals keyword (case-insensitive).
 */
export function hasTotalKeyword(text: string): boolean {
  const lower = text.trim().toLocaleLowerCase('tr-TR');
  if (!lower) return false;
  return /(^|[\s:.,\-/])(genel\s+toplam|ara\s+toplam|alt\s+toplam|toplam|yekün|grand\s+total|subtotal|total)($|[\s:.,\-/])/u.test(
    lower,
  );
}

/**
 * Detects the most likely header row within the top 30 rows of a worksheet.
 * Prefers the row with the most non-empty text cells (tie-breaking by earliest row).
 */
export function detectHeaderRow(ws: ExcelJS.Worksheet): number {
  const maxScan = Math.min(ws.rowCount || 1, 30);
  let bestRow = 1;
  let bestScore = -1;

  for (let r = 1; r <= maxScan; r++) {
    const row = ws.getRow(r);
    let nonEmptyCount = 0;
    let textCount = 0;

    row.eachCell({ includeEmpty: false }, (cell) => {
      const { value } = unwrapCell(cell);
      if (!isCellEmpty(value)) {
        nonEmptyCount++;
        if (typeof value === 'string') {
          textCount++;
        }
      }
    });

    if (nonEmptyCount === 0) continue;

    // Score favors rows with multiple text cells (headers) over single-cell titles or numeric data rows
    const score = textCount * 2 + nonEmptyCount;
    if (score > bestScore && (nonEmptyCount >= 2 || bestScore < 0)) {
      bestScore = score;
      bestRow = r;
    }
  }

  return bestRow;
}
