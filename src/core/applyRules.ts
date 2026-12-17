import type {
  CellValue,
  Change,
  Column,
  Mapping,
  Row,
  Rule,
  Table,
  TemplateProfile,
  Warning,
} from './types.ts';
import { isCellEmpty } from './cellUtils.ts';

export type ApplyRulesResult = {
  rows: Row[];
  changes: Change[];
  warnings: Warning[];
};

function toTitleCaseTr(input: string): string {
  return input
    .toLocaleLowerCase('tr-TR')
    .replace(/(^|\s)(\p{L})/gu, (_m, space: string, ch: string) => space + ch.toLocaleUpperCase('tr-TR'));
}

function toSentenceCaseTr(input: string): string {
  const lower = input.toLocaleLowerCase('tr-TR');
  return lower.replace(
    /(^\s*|[.!?]\s+)(\p{L})/gu,
    (_m, prefix: string, ch: string) => prefix + ch.toLocaleUpperCase('tr-TR'),
  );
}

function makeUtcDate(year: number, month: number, day: number): Date | null {
  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  const d = new Date(Date.UTC(year, month - 1, day));
  if (
    d.getUTCFullYear() !== year ||
    d.getUTCMonth() !== month - 1 ||
    d.getUTCDate() !== day
  ) {
    return null;
  }
  return d;
}

type DateParseResult =
  | { kind: 'date'; value: Date }
  | { kind: 'ambiguous' }
  | { kind: 'invalid' }
  | { kind: 'unrecognized' };

function parseTextDate(raw: string, order: 'DMY' | 'MDY' | 'YMD' | null): DateParseResult {
  const s = raw.trim();
  if (!s) return { kind: 'unrecognized' };

  // ISO-like: YYYY-MM-DD, YYYY.MM.DD, YYYY/MM/DD
  const isoMatch = /^(\d{4})[./-](\d{1,2})[./-](\d{1,2})$/.exec(s);
  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);
    const d = makeUtcDate(year, month, day);
    return d ? { kind: 'date', value: d } : { kind: 'invalid' };
  }

  // Day/Month/Year or Month/Day/Year: A[./-]B[./-]YYYY
  const dmyMatch = /^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/.exec(s);
  if (dmyMatch) {
    const a = Number(dmyMatch[1]);
    const b = Number(dmyMatch[2]);
    const year = Number(dmyMatch[3]);

    if (a > 12 && b <= 12) {
      const d = makeUtcDate(year, b, a);
      return d ? { kind: 'date', value: d } : { kind: 'invalid' };
    }
    if (b > 12 && a <= 12) {
      const d = makeUtcDate(year, a, b);
      return d ? { kind: 'date', value: d } : { kind: 'invalid' };
    }
    if (a > 12 && b > 12) {
      return { kind: 'invalid' };
    }

    // Both <= 12
    if (a === b) {
      const d = makeUtcDate(year, a, b);
      return d ? { kind: 'date', value: d } : { kind: 'invalid' };
    }

    if (order === 'DMY') {
      const d = makeUtcDate(year, b, a);
      return d ? { kind: 'date', value: d } : { kind: 'invalid' };
    }
    if (order === 'MDY') {
      const d = makeUtcDate(year, a, b);
      return d ? { kind: 'date', value: d } : { kind: 'invalid' };
    }
    return { kind: 'ambiguous' };
  }

  return { kind: 'unrecognized' };
}

function valuesEqual(a: CellValue, b: CellValue): boolean {
  if (a instanceof Date && b instanceof Date) {
    return a.getTime() === b.getTime();
  }
  return a === b;
}

/**
 * Applies mapping and enabled rules to a Table without mutating inputs.
 * Split rules run first on source columns; all other rules run on template columns.
 */
export function applyRules(
  table: Table,
  mapping: Mapping[],
  template: TemplateProfile,
  rules: Rule[],
): ApplyRulesResult {
  const warnings: Warning[] = [];
  const changes: Change[] = [];

  const sourceColPosByIndex = new Map<number, number>();
  const sourceColByIndex = new Map<number, Column>();
  table.columns.forEach((col, pos) => {
    sourceColPosByIndex.set(col.index, pos);
    sourceColByIndex.set(col.index, col);
  });

  const templateColPosByIndex = new Map<number, number>();
  const templateColByIndex = new Map<number, Column>();
  template.columns.forEach((col, pos) => {
    templateColPosByIndex.set(col.index, pos);
    templateColByIndex.set(col.index, col);
  });

  // Identify formula cells from table warnings so rules never modify them
  const formulaKeys = new Set<string>();
  for (const w of table.warnings) {
    if ((w.code === 'FORMULA_CELL' || w.code === 'FORMULA_NO_RESULT') && w.sourceRow && w.column) {
      formulaKeys.add(`${w.sourceRow}::${w.column}`);
    }
  }

  const splitRules = rules.filter((r): r is Extract<Rule, { kind: 'split' }> => r.kind === 'split');
  const splitSourceCols = new Set(splitRules.map((r) => r.column));

  // Warn on unmapped non-empty source columns (excluding split source columns)
  for (const srcCol of table.columns) {
    if (splitSourceCols.has(srcCol.index)) continue;
    const m = mapping.find((item) => item.source === srcCol.index);
    if (!m || m.target === null) {
      const hasData = table.rows.some((row) => {
        const pos = sourceColPosByIndex.get(srcCol.index);
        return pos !== undefined && !isCellEmpty(row.cells[pos]);
      });
      if (hasData) {
        warnings.push({
          column: srcCol.header,
          code: 'UNMAPPED_COLUMN',
          message: `"${srcCol.header}" sütunu eşleştirilmedi; verileri çıktıya aktarılmayacak.`,
        });
      }
    }
  }

  // Track which (rowIdx, templatePos) cells came from formulas
  const lockedFormulaCells = new Set<string>();

  // Step 1: Map source rows to template rows
  const outRows: Row[] = table.rows.map((srcRow, rowIdx) => {
    const cells: CellValue[] = new Array<CellValue>(template.columns.length).fill(null);

    for (const m of mapping) {
      if (m.target === null) continue;
      const srcPos = sourceColPosByIndex.get(m.source);
      const tplPos = templateColPosByIndex.get(m.target);
      if (srcPos === undefined || tplPos === undefined) continue;

      const val = srcRow.cells[srcPos];
      cells[tplPos] = val instanceof Date ? new Date(val.getTime()) : val;

      const srcCol = sourceColByIndex.get(m.source);
      if (srcCol && formulaKeys.has(`${srcRow.sourceRow}::${srcCol.header}`)) {
        lockedFormulaCells.add(`${rowIdx}::${tplPos}`);
      }
    }

    return { sourceRow: srcRow.sourceRow, cells };
  });

  // Step 2: Run split rules first (source column -> template target columns)
  for (const rule of splitRules) {
    const srcPos = sourceColPosByIndex.get(rule.column);
    const srcCol = sourceColByIndex.get(rule.column);
    if (srcPos === undefined || !srcCol || rule.targets.length === 0) continue;

    const firstTargetIndex = rule.targets[0];
    const firstTplPos = templateColPosByIndex.get(firstTargetIndex);
    const firstTplCol = templateColByIndex.get(firstTargetIndex);

    const applySplitFallback = (
      rowIdx: number,
      sourceRow: number,
      rawVal: CellValue,
      code: string,
      reason: string,
    ) => {
      if (firstTplPos !== undefined && firstTplCol && isCellEmpty(outRows[rowIdx].cells[firstTplPos])) {
        const before = outRows[rowIdx].cells[firstTplPos];
        const cloned = rawVal instanceof Date ? new Date(rawVal.getTime()) : rawVal;
        outRows[rowIdx].cells[firstTplPos] = cloned;
        changes.push({
          sourceRow,
          column: firstTplCol.header,
          before,
          after: cloned,
          rule: 'split',
        });
        warnings.push({
          sourceRow,
          column: srcCol.header,
          code,
          message: `${reason} Değer "${firstTplCol.header}" sütununa tek parça olarak yazıldı.`,
        });
      } else {
        const targetLabel = firstTplCol ? `"${firstTplCol.header}"` : 'hedef sütun';
        warnings.push({
          sourceRow,
          column: srcCol.header,
          code,
          message: `${reason} ${targetLabel} dolu olduğu için korundu; orijinal değer: "${String(rawVal)}".`,
        });
      }
    };

    for (let rowIdx = 0; rowIdx < table.rows.length; rowIdx++) {
      const srcRow = table.rows[rowIdx];
      const rawVal = srcRow.cells[srcPos];
      if (isCellEmpty(rawVal)) continue;

      if (formulaKeys.has(`${srcRow.sourceRow}::${srcCol.header}`)) {
        applySplitFallback(
          rowIdx,
          srcRow.sourceRow,
          rawVal,
          'SPLIT_UNSPLITTABLE',
          `${srcRow.sourceRow}. satır "${srcCol.header}" formül hücresi olduğu için bölünemedi.`,
        );
        continue;
      }

      if (typeof rawVal !== 'string') {
        applySplitFallback(
          rowIdx,
          srcRow.sourceRow,
          rawVal,
          'SPLIT_UNSPLITTABLE',
          `${srcRow.sourceRow}. satır "${srcCol.header}" metin olmadığı için bölünemedi.`,
        );
        continue;
      }

      const parts = rawVal.split(rule.delimiter);
      if (parts.length > rule.targets.length) {
        applySplitFallback(
          rowIdx,
          srcRow.sourceRow,
          rawVal,
          'SPLIT_OVERFLOW',
          `${srcRow.sourceRow}. satır "${srcCol.header}" hücresinde ${parts.length} parça var ancak ${rule.targets.length} hedef sütun seçili; satır bölünmedi.`,
        );
        continue;
      }

      // Check if any target that would be written is already non-empty from a different source column
      let conflictingTargetHeader: string | null = null;
      for (let tIdx = 0; tIdx < parts.length; tIdx++) {
        const targetColIndex = rule.targets[tIdx];
        const tplPos = templateColPosByIndex.get(targetColIndex);
        const tplCol = templateColByIndex.get(targetColIndex);
        if (tplPos === undefined || !tplCol) continue;

        const mappedFromOther = mapping.some(
          (m) => m.target === targetColIndex && m.source !== rule.column,
        );
        if (mappedFromOther && !isCellEmpty(outRows[rowIdx].cells[tplPos])) {
          conflictingTargetHeader = tplCol.header;
          break;
        }
      }

      if (conflictingTargetHeader !== null) {
        applySplitFallback(
          rowIdx,
          srcRow.sourceRow,
          rawVal,
          'SPLIT_TARGET_CONFLICT',
          `${srcRow.sourceRow}. satırda "${conflictingTargetHeader}" hedef sütunu başka bir sütundan dolu olduğu için bölünmedi.`,
        );
        continue;
      }

      // Write only the available parts; leave remaining targets untouched
      for (let tIdx = 0; tIdx < parts.length; tIdx++) {
        const targetColIndex = rule.targets[tIdx];
        const tplPos = templateColPosByIndex.get(targetColIndex);
        const tplCol = templateColByIndex.get(targetColIndex);
        if (tplPos === undefined || !tplCol) continue;

        const before = outRows[rowIdx].cells[tplPos];
        const after: CellValue = parts[tIdx];
        if (!valuesEqual(before, after)) {
          outRows[rowIdx].cells[tplPos] = after;
          changes.push({
            sourceRow: srcRow.sourceRow,
            column: tplCol.header,
            before,
            after,
            rule: 'split',
          });
        }
      }
    }
  }

  // Step 3: Run remaining rules on template columns
  const nonSplitRules = rules.filter((r) => r.kind !== 'split');
  for (const rule of nonSplitRules) {
    let compiledRegex: RegExp | null = null;
    if (rule.kind === 'regex') {
      try {
        compiledRegex = new RegExp(rule.pattern, rule.flags);
      } catch {
        warnings.push({
          code: 'INVALID_REGEX',
          message: `Geçersiz regex deseni: "${rule.pattern}"`,
        });
        continue;
      }
    }

    for (const targetColIndex of rule.columns) {
      const tplPos = templateColPosByIndex.get(targetColIndex);
      const tplCol = templateColByIndex.get(targetColIndex);
      if (tplPos === undefined || !tplCol) continue;

      for (let rowIdx = 0; rowIdx < outRows.length; rowIdx++) {
        if (lockedFormulaCells.has(`${rowIdx}::${tplPos}`)) continue;

        const row = outRows[rowIdx];
        const before = row.cells[tplPos];
        if (before === null || before === undefined) continue;

        let after: CellValue = before;

        if (rule.kind === 'trim') {
          if (typeof before === 'string') {
            after = before.trim();
          }
        } else if (rule.kind === 'case') {
          if (typeof before === 'string') {
            if (rule.mode === 'upper') after = before.toLocaleUpperCase('tr-TR');
            else if (rule.mode === 'lower') after = before.toLocaleLowerCase('tr-TR');
            else if (rule.mode === 'title') after = toTitleCaseTr(before);
            else if (rule.mode === 'sentence') after = toSentenceCaseTr(before);
          }
        } else if (rule.kind === 'date') {
          if (before instanceof Date) {
            after = before;
          } else if (typeof before === 'string' && before.trim() !== '') {
            const parsed = parseTextDate(before, rule.order);
            if (parsed.kind === 'date') {
              after = parsed.value;
            } else if (parsed.kind === 'ambiguous') {
              warnings.push({
                sourceRow: row.sourceRow,
                column: tplCol.header,
                code: 'AMBIGUOUS_DATE',
                message: `${row.sourceRow}. satır "${tplCol.header}" değerindeki "${before}" tarihi belirsiz olduğu için değiştirilmedi.`,
              });
            } else if (parsed.kind === 'invalid') {
              warnings.push({
                sourceRow: row.sourceRow,
                column: tplCol.header,
                code: 'INVALID_DATE',
                message: `${row.sourceRow}. satır "${tplCol.header}" değerindeki "${before}" geçersiz bir tarih olduğu için değiştirilmedi.`,
              });
            }
          }
        } else if (rule.kind === 'regex' && compiledRegex) {
          if (typeof before === 'string') {
            after = before.replace(compiledRegex, rule.replacement);
          }
        }

        if (!valuesEqual(before, after)) {
          row.cells[tplPos] = after;
          changes.push({
            sourceRow: row.sourceRow,
            column: tplCol.header,
            before,
            after,
            rule: rule.kind,
          });
        }
      }
    }
  }

  return { rows: outRows, changes, warnings };
}
