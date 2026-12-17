import type ExcelJS from 'exceljs';
import type { CellValue, Column, Row, Table, Warning } from './types.ts';
import {
  cellToHeaderString,
  detectHeaderRow,
  hasTotalKeyword,
  isCellEmpty,
  unwrapCell,
} from './cellUtils.ts';

/**
 * Reads a messy workbook into a normalized Table, skipping fully empty rows and columns,
 * unwrapping rich text and hyperlinks, reading merged cells once, and warning on non-empty rows
 * above the header or formula cells.
 */
export function readMessy(
  workbook: ExcelJS.Workbook,
  sheetName?: string,
  headerRowOverride?: number,
): Table {
  const ws = sheetName ? workbook.getWorksheet(sheetName) : workbook.worksheets[0];
  if (!ws) {
    throw new Error(
      sheetName
        ? `"${sheetName}" adlı çalışma sayfası bulunamadı.`
        : 'Dosyada çalışma sayfası bulunamadı.',
    );
  }

  const warnings: Warning[] = [];
  const headerRow =
    headerRowOverride !== undefined && headerRowOverride >= 1
      ? headerRowOverride
      : detectHeaderRow(ws);

  // Warn if there are non-empty rows above the detected header row
  for (let r = 1; r < headerRow; r++) {
    const row = ws.getRow(r);
    let hasContent = false;
    row.eachCell({ includeEmpty: false }, (cell) => {
      const { value } = unwrapCell(cell);
      if (!isCellEmpty(value)) {
        hasContent = true;
      }
    });
    if (hasContent) {
      warnings.push({
        sourceRow: r,
        code: 'ROW_ABOVE_HEADER',
        message: `${r}. satır başlık satırının (${headerRow}) üstünde olduğu için atlandı.`,
      });
    }
  }

  // Find all physical columns that have a header or at least one non-empty data cell
  const maxCol = Math.max(ws.columnCount || 0, ws.getRow(headerRow).cellCount || 0);
  const activeColIndices: number[] = [];

  for (let c = 1; c <= maxCol; c++) {
    const headerUnwrapped = unwrapCell(ws.getRow(headerRow).getCell(c));
    let hasData = !isCellEmpty(headerUnwrapped.value);

    if (!hasData) {
      for (let r = headerRow + 1; r <= ws.rowCount; r++) {
        const { value } = unwrapCell(ws.getRow(r).getCell(c));
        if (!isCellEmpty(value)) {
          hasData = true;
          break;
        }
      }
    }

    if (hasData) {
      activeColIndices.push(c);
    }
  }

  const columns: Column[] = activeColIndices.map((colIdx) => {
    const { value } = unwrapCell(ws.getRow(headerRow).getCell(colIdx));
    const headerText = cellToHeaderString(value);
    if (headerText === '') {
      const fallback = `Sütun ${colIdx}`;
      warnings.push({
        sourceRow: headerRow,
        column: fallback,
        code: 'EMPTY_HEADER',
        message: `${colIdx}. sütunun başlığı boş olduğu için "${fallback}" olarak adlandırıldı.`,
      });
      return { index: colIdx, header: fallback };
    }
    return { index: colIdx, header: headerText };
  });

  const rows: Row[] = [];
  for (let r = headerRow + 1; r <= ws.rowCount; r++) {
    const wsRow = ws.getRow(r);
    const cells: CellValue[] = [];
    let rowHasValue = false;

    for (let i = 0; i < columns.length; i++) {
      const col = columns[i];
      const cell = wsRow.getCell(col.index);
      const { value, isFormula, hasCachedResult } = unwrapCell(cell);

      if (isFormula) {
        rowHasValue = true;
        if (hasCachedResult) {
          warnings.push({
            sourceRow: r,
            column: col.header,
            code: 'FORMULA_CELL',
            message: `${r}. satır "${col.header}" hücresindeki formülün önbellek değeri kullanıldı; kurallar uygulanmadı.`,
          });
        } else {
          warnings.push({
            sourceRow: r,
            column: col.header,
            code: 'FORMULA_NO_RESULT',
            message: `${r}. satır "${col.header}" hücresindeki formülün önbellek değeri yok; hücre boş bırakıldı.`,
          });
        }
      } else if (!isCellEmpty(value)) {
        rowHasValue = true;
      }

      cells.push(value);
    }

    if (rowHasValue) {
      const hasTotal = cells.some((v) => typeof v === 'string' && hasTotalKeyword(v));
      if (hasTotal) {
        warnings.push({
          sourceRow: r,
          code: 'POSSIBLE_TOTAL_ROW',
          message: `${r}. satır toplam/alt toplam satırı olabilir.`,
        });
      }
      rows.push({ sourceRow: r, cells });
    }
  }

  return { headerRow, columns, rows, warnings };
}
