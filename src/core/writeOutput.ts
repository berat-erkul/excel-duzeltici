import ExcelJS from 'exceljs';
import type { CellValue, Change, Row, TemplateProfile, Warning } from './types.ts';
import { hasTotalKeyword, isCellEmpty, unwrapCell } from './cellUtils.ts';

type CellStyleSnapshot = {
  font?: Partial<ExcelJS.Font>;
  fill?: ExcelJS.Fill;
  border?: Partial<ExcelJS.Borders>;
  alignment?: Partial<ExcelJS.Alignment>;
  numFmt?: string;
};

type FooterCellSnapshot = {
  col: number;
  value: ExcelJS.CellValue;
  style: CellStyleSnapshot;
};

type FooterRowSnapshot = {
  offset: number;
  height?: number;
  cells: FooterCellSnapshot[];
};

type MergeRect = {
  top: number;
  left: number;
  bottom: number;
  right: number;
};

function cloneStyle(cell: ExcelJS.Cell): CellStyleSnapshot {
  return {
    font: cell.font ? structuredClone(cell.font) : undefined,
    fill: cell.fill ? structuredClone(cell.fill) : undefined,
    border: cell.border ? structuredClone(cell.border) : undefined,
    alignment: cell.alignment ? structuredClone(cell.alignment) : undefined,
    numFmt: cell.numFmt,
  };
}

function applyStyle(cell: ExcelJS.Cell, style: CellStyleSnapshot): void {
  if (style.font) cell.font = structuredClone(style.font);
  if (style.fill) cell.fill = structuredClone(style.fill);
  if (style.border) cell.border = structuredClone(style.border);
  if (style.alignment) cell.alignment = structuredClone(style.alignment);
  if (style.numFmt) cell.numFmt = style.numFmt;
}

function parseRangeRef(ref: string): MergeRect | null {
  const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(ref);
  if (!m) return null;
  return {
    left: colLettersToNumber(m[1]),
    top: Number(m[2]),
    right: colLettersToNumber(m[3]),
    bottom: Number(m[4]),
  };
}

function colLettersToNumber(letters: string): number {
  let num = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num;
}

function hasVerticalDataRangeFormula(formula: string, firstDataRow: number, currentRow: number): boolean {
  const rangeRegex = /\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)/gi;
  let match: RegExpExecArray | null;
  while ((match = rangeRegex.exec(formula)) !== null) {
    const startRow = Number(match[1]);
    const endRow = Number(match[2]);
    if (startRow >= firstDataRow && endRow < currentRow && endRow >= startRow) {
      return true;
    }
  }
  return false;
}

function isRowEmpty(ws: ExcelJS.Worksheet, rowNum: number): boolean {
  const row = ws.getRow(rowNum);
  let empty = true;
  row.eachCell({ includeEmpty: false }, (cell) => {
    const { value, isFormula } = unwrapCell(cell);
    if (isFormula || !isCellEmpty(value)) {
      empty = false;
    }
  });
  return empty;
}

function isFooterRow(
  ws: ExcelJS.Worksheet,
  rowNum: number,
  firstDataRow: number,
  sawBlankAfterData: boolean,
): boolean {
  const row = ws.getRow(rowNum);
  let hasKeyword = false;
  let hasRangeFormula = false;
  let hasAnyContent = false;

  row.eachCell({ includeEmpty: false }, (cell) => {
    const val = cell.value;
    if (val !== null && val !== undefined) {
      hasAnyContent = true;
    }
    if (val && typeof val === 'object' && 'formula' in val && typeof val.formula === 'string') {
      if (hasVerticalDataRangeFormula(val.formula, firstDataRow, rowNum)) {
        hasRangeFormula = true;
      }
    }
    if (typeof val === 'string' && hasTotalKeyword(val)) {
      hasKeyword = true;
    }
  });

  if (hasKeyword || hasRangeFormula) return true;
  if (rowNum > firstDataRow && sawBlankAfterData && hasAnyContent) return true;
  return false;
}

function adjustRowFormula(formula: string, templateRow: number, targetRow: number): string {
  return formula.replace(
    /(\$?[A-Z]+)(\$?)(\d+)/gi,
    (_m, colPart: string, rowDollar: string, rowStr: string) => {
      if (rowDollar === '$') return `${colPart}$${rowStr}`;
      if (Number(rowStr) === templateRow) return `${colPart}${targetRow}`;
      return `${colPart}${rowStr}`;
    },
  );
}

function formatReportValue(val: CellValue): string | number | boolean | Date {
  if (val === null || val === undefined) return '';
  return val;
}

function adjustFooterFormula(
  formula: string,
  firstDataRow: number,
  oldLastDataRow: number,
  newLastDataRow: number,
): string {
  if (oldLastDataRow < firstDataRow || newLastDataRow < firstDataRow) return formula;
  const rangeRegex = new RegExp(`([A-Z]+)${firstDataRow}:([A-Z]+)${oldLastDataRow}\\b`, 'g');
  return formula.replace(rangeRegex, `$1${firstDataRow}:$2${newLastDataRow}`);
}

/**
 * Writes cleaned rows into a copy of the template workbook, preserving template styles,
 * logo, widths, and footer/totals rows, and appends a `Değişiklikler` report sheet.
 */
export async function writeOutput(
  templateBuffer: ArrayBuffer | Uint8Array,
  profile: TemplateProfile,
  rows: Row[],
  changes: Change[],
  warnings: Warning[],
): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer as ArrayBuffer);

  const ws = wb.getWorksheet(profile.sheetName) ?? wb.worksheets[0];
  if (!ws) {
    throw new Error('Şablon çalışma sayfası bulunamadı.');
  }

  const outputWarnings: Warning[] = [...warnings];

  // Snapshot first data row style, height, and any same-row formulas
  const sampleFirstRow = ws.getRow(profile.firstDataRow);
  const sampleRowHeight = sampleFirstRow.height;
  const colStyles = new Map<number, CellStyleSnapshot>();
  const colSampleFormulas = new Map<number, string>();
  for (const col of profile.columns) {
    const cell = sampleFirstRow.getCell(col.index);
    colStyles.set(col.index, cloneStyle(cell));
    const v = cell.value;
    if (v && typeof v === 'object' && 'formula' in v && typeof v.formula === 'string') {
      colSampleFormulas.set(col.index, v.formula);
    }
  }

  // Detect footer/totals rows starting at or below firstDataRow
  let footerStartRow: number | null = null;
  let sawBlankAfterData = false;
  for (let r = profile.firstDataRow; r <= ws.rowCount; r++) {
    if (isFooterRow(ws, r, profile.firstDataRow, sawBlankAfterData)) {
      footerStartRow = r;
      break;
    }
    if (r > profile.firstDataRow && isRowEmpty(ws, r)) {
      sawBlankAfterData = true;
    }
  }

  // Check if any image sits in or below footerStartRow (cannot be moved safely)
  let canMoveFooter = true;
  if (footerStartRow !== null) {
    for (const img of ws.getImages()) {
      const tlRow = Math.floor(img.range.tl.row) + 1;
      if (tlRow >= footerStartRow) {
        canMoveFooter = false;
        outputWarnings.push({
          sourceRow: footerStartRow,
          code: 'FOOTER_IMAGE_BLOCKED',
          message: 'Alt bilgi/toplam satırında görsel bulunduğu için satırlar taşınamadı.',
        });
        break;
      }
    }
  }

  // Snapshot footer rows & footer merges
  const footerSnapshots: FooterRowSnapshot[] = [];
  const footerMerges: MergeRect[] = [];
  const existingMerges = [...(ws.model.merges ?? [])];

  if (footerStartRow !== null && canMoveFooter) {
    for (let r = footerStartRow; r <= ws.rowCount; r++) {
      const fRow = ws.getRow(r);
      const cells: FooterCellSnapshot[] = [];
      fRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        if (cell.isMerged && cell.master && cell.address !== cell.master.address) return;
        cells.push({
          col: colNumber,
          value: cell.value,
          style: cloneStyle(cell),
        });
      });
      footerSnapshots.push({
        offset: r - footerStartRow,
        height: fRow.height,
        cells,
      });
    }

    for (const mRef of existingMerges) {
      const rect = parseRangeRef(mRef);
      if (rect && rect.top >= footerStartRow) {
        footerMerges.push(rect);
        ws.unMergeCells(mRef);
      }
    }
  }

  // Determine how many rows to clear (up to ws.rowCount, or footerStartRow - 1 if footer can't move)
  const clearEndRow =
    footerStartRow !== null && !canMoveFooter
      ? footerStartRow - 1
      : Math.max(ws.rowCount, profile.firstDataRow + rows.length - 1);

  for (let r = profile.firstDataRow; r <= clearEndRow; r++) {
    const row = ws.getRow(r);
    row.height = undefined as unknown as number;
    row.eachCell({ includeEmpty: true }, (cell) => {
      cell.value = null;
      cell.style = {};
    });
  }

  // Write data rows using firstDataRow's style and height
  const maxWritableRows =
    footerStartRow !== null && !canMoveFooter
      ? Math.max(0, footerStartRow - profile.firstDataRow)
      : rows.length;

  if (maxWritableRows < rows.length) {
    throw new Error(
      `Alt bilgi/toplam satırında görsel bulunduğu için ${rows.length} satır sığdırılamadı (en fazla ${maxWritableRows} satır). Kesilmiş dosya üretilmedi.`,
    );
  }

  for (let i = 0; i < maxWritableRows; i++) {
    const targetRowNum = profile.firstDataRow + i;
    const wsRow = ws.getRow(targetRowNum);
    if (sampleRowHeight) {
      wsRow.height = sampleRowHeight;
    }

    const rowData = rows[i];
    for (let cIdx = 0; cIdx < profile.columns.length; cIdx++) {
      const col = profile.columns[cIdx];
      const cell = wsRow.getCell(col.index);
      const style = colStyles.get(col.index);
      if (style) applyStyle(cell, style);

      const val = rowData.cells[cIdx];
      if ((val === null || val === undefined) && colSampleFormulas.has(col.index)) {
        const sampleFormula = colSampleFormulas.get(col.index)!;
        cell.value = { formula: adjustRowFormula(sampleFormula, profile.firstDataRow, targetRowNum) };
      } else {
        // Strings starting with =, +, -, @ are written as string cells (ExcelJS writes strings as text, not formulas)
        cell.value = val ?? null;
      }
    }
  }

  // Restore footer rows below the newly written data
  if (footerStartRow !== null && canMoveFooter) {
    const newFooterStart = profile.firstDataRow + rows.length;
    const delta = newFooterStart - footerStartRow;
    const oldLastDataRow = footerStartRow - 1;
    const newLastDataRow = profile.firstDataRow + rows.length - 1;

    for (const snap of footerSnapshots) {
      const destRowNum = newFooterStart + snap.offset;
      const destRow = ws.getRow(destRowNum);
      if (snap.height) destRow.height = snap.height;

      for (const cSnap of snap.cells) {
        const cell = destRow.getCell(cSnap.col);
        applyStyle(cell, cSnap.style);
        const val = cSnap.value;
        if (val && typeof val === 'object' && 'formula' in val && typeof val.formula === 'string') {
          cell.value = {
            formula: adjustFooterFormula(val.formula, profile.firstDataRow, oldLastDataRow, newLastDataRow),
          };
        } else {
          cell.value = val;
        }
      }
    }

    for (const rect of footerMerges) {
      ws.mergeCells(rect.top + delta, rect.left, rect.bottom + delta, rect.right);
    }
  }

  // Add report sheet as the last sheet named `Değişiklikler`
  const existingReport = wb.getWorksheet('Değişiklikler');
  if (existingReport) {
    wb.removeWorksheet(existingReport.id);
  }
  const reportWs = wb.addWorksheet('Değişiklikler');
  reportWs.columns = [
    { header: 'Satır', key: 'row', width: 10 },
    { header: 'Sütun', key: 'col', width: 22 },
    { header: 'Kural', key: 'rule', width: 12 },
    { header: 'Önceki Değer', key: 'before', width: 28 },
    { header: 'Yeni Değer', key: 'after', width: 28 },
  ];
  reportWs.getRow(1).font = { bold: true };

  for (const ch of changes) {
    reportWs.addRow({
      row: ch.sourceRow,
      col: ch.column,
      rule: ch.rule,
      before: formatReportValue(ch.before),
      after: formatReportValue(ch.after),
    });
  }

  if (outputWarnings.length > 0) {
    reportWs.addRow({});
    const warnHeader = reportWs.addRow({
      row: 'Uyarılar',
      col: 'Kod',
      rule: 'Sütun',
      before: 'Satır',
      after: 'Mesaj',
    });
    warnHeader.font = { bold: true };

    for (const w of outputWarnings) {
      reportWs.addRow({
        row: 'Uyarı',
        col: w.code,
        rule: w.column ?? '',
        before: w.sourceRow ?? '',
        after: w.message,
      });
    }
  }

  const out = await wb.xlsx.writeBuffer();
  return out as ArrayBuffer;
}
