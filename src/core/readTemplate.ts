import type ExcelJS from 'exceljs';
import type { Column, TemplateProfile } from './types.ts';
import { cellToHeaderString, detectHeaderRow, isCellEmpty, unwrapCell } from './cellUtils.ts';

/**
 * Reads a template workbook and detects its header row, first data row, and columns.
 */
export function readTemplate(workbook: ExcelJS.Workbook, headerRowOverride?: number): TemplateProfile {
  const ws = workbook.worksheets[0];
  if (!ws) {
    throw new Error('Şablon dosyasında çalışma sayfası bulunamadı.');
  }

  const headerRow =
    headerRowOverride !== undefined && headerRowOverride >= 1
      ? headerRowOverride
      : detectHeaderRow(ws);

  const row = ws.getRow(headerRow);
  const columns: Column[] = [];

  row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const { value } = unwrapCell(cell);
    if (!isCellEmpty(value)) {
      const header = cellToHeaderString(value);
      if (header !== '') {
        columns.push({ index: colNumber, header });
      }
    }
  });

  if (columns.length === 0) {
    throw new Error(`${headerRow}. satırda şablon başlığı bulunamadı.`);
  }

  return {
    sheetName: ws.name,
    headerRow,
    firstDataRow: headerRow + 1,
    columns,
  };
}
