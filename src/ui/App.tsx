import { useEffect, useMemo, useState } from 'react';
import type ExcelJS from 'exceljs';
import { readTemplate } from '../core/readTemplate.ts';
import { readMessy } from '../core/readMessy.ts';
import { mapColumns } from '../core/mapColumns.ts';
import { suggestRules, type Suggestion } from '../core/suggestRules.ts';
import type {
  CellValue,
  Mapping,
  Rule,
  Table,
  TemplateProfile,
  Warning,
} from '../core/types.ts';
import { useApplyRulesWorker } from './useApplyRulesWorker.ts';
import { useRegexPreview } from './useRegexPreview.ts';

const MAX_FILE_BYTES = 20 * 1024 * 1024;
const RULES_STORAGE_KEY = 'excel_duzeltici_rules_v1';

type RuleConfigState = {
  trimEnabled: boolean;
  trimColumns: number[];
  caseEnabled: boolean;
  caseMode: 'upper' | 'lower' | 'title' | 'sentence';
  caseColumns: number[];
  dateEnabled: boolean;
  dateOrder: 'DMY' | 'MDY' | 'YMD' | null;
  dateColumns: number[];
  splitEnabled: boolean;
  splitSourceColumn: number | null;
  splitDelimiter: string;
  splitTargets: number[];
  regexEnabled: boolean;
  regexColumns: number[];
  regexPattern: string;
  regexFlags: string;
  regexReplacement: string;
};

const DEFAULT_RULE_CONFIG: RuleConfigState = {
  trimEnabled: false,
  trimColumns: [],
  caseEnabled: false,
  caseMode: 'title',
  caseColumns: [],
  dateEnabled: false,
  dateOrder: null,
  dateColumns: [],
  splitEnabled: false,
  splitSourceColumn: null,
  splitDelimiter: '/',
  splitTargets: [],
  regexEnabled: false,
  regexColumns: [],
  regexPattern: '',
  regexFlags: 'g',
  regexReplacement: '',
};

const REGEX_PRESETS = [
  { label: 'Hazır desen seçin...', pattern: '', flags: 'g', replacement: '' },
  { label: 'Birden fazla boşluğu teke indir', pattern: '\\s+', flags: 'g', replacement: ' ' },
  { label: 'Baştaki sıfırları kaldır', pattern: '^0+', flags: '', replacement: '' },
  { label: 'Rakam dışındakileri sil', pattern: '\\D+', flags: 'g', replacement: '' },
  { label: 'Parantez içini sil', pattern: '\\s*\\([^)]*\\)', flags: 'g', replacement: '' },
];

function loadSavedRules(): RuleConfigState {
  try {
    const raw = localStorage.getItem(RULES_STORAGE_KEY);
    if (!raw) return DEFAULT_RULE_CONFIG;
    const parsed = JSON.parse(raw) as Partial<RuleConfigState>;
    return { ...DEFAULT_RULE_CONFIG, ...parsed };
  } catch {
    return DEFAULT_RULE_CONFIG;
  }
}

function validateFile(file: File): string | null {
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    return `"${file.name}" geçersiz dosya türü. Yalnızca .xlsx dosyaları desteklenir.`;
  }
  if (file.size > MAX_FILE_BYTES) {
    return `"${file.name}" 20 MB sınırını aşıyor.`;
  }
  return null;
}

function formatCell(val: CellValue): string {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    if (Number.isNaN(val.getTime())) return '';
    return val.toISOString().slice(0, 10);
  }
  return String(val);
}

function toggleInList(list: number[], item: number): number[] {
  return list.includes(item) ? list.filter((x) => x !== item) : [...list, item];
}

function applySuggestionToConfig(prev: RuleConfigState, s: Suggestion): RuleConfigState {
  const { rule } = s;
  if (rule.kind === 'trim') {
    if (prev.trimEnabled && prev.trimColumns.length > 0) return prev;
    return { ...prev, trimEnabled: true, trimColumns: [...rule.columns] };
  }
  if (rule.kind === 'case') {
    if (prev.caseEnabled && prev.caseColumns.length > 0) {
      if (prev.caseMode === rule.mode) {
        const merged = Array.from(new Set([...prev.caseColumns, ...rule.columns]));
        return { ...prev, caseColumns: merged };
      }
      return prev;
    }
    return { ...prev, caseEnabled: true, caseMode: rule.mode, caseColumns: [...rule.columns] };
  }
  if (rule.kind === 'date') {
    if (prev.dateEnabled && prev.dateColumns.length > 0) return prev;
    return { ...prev, dateEnabled: true, dateOrder: rule.order, dateColumns: [...rule.columns] };
  }
  return prev;
}

function isSuggestionActive(cfg: RuleConfigState, s: Suggestion): boolean {
  const { rule } = s;
  if (rule.kind === 'trim') {
    return cfg.trimEnabled && rule.columns.every((c) => cfg.trimColumns.includes(c));
  }
  if (rule.kind === 'case') {
    return (
      cfg.caseEnabled &&
      cfg.caseMode === rule.mode &&
      rule.columns.every((c) => cfg.caseColumns.includes(c))
    );
  }
  if (rule.kind === 'date') {
    return cfg.dateEnabled && rule.columns.every((c) => cfg.dateColumns.includes(c));
  }
  return false;
}

export function App() {
  const [templateBuffer, setTemplateBuffer] = useState<ArrayBuffer | null>(null);
  const [templateFileName, setTemplateFileName] = useState<string>('');
  const [templateWb, setTemplateWb] = useState<ExcelJS.Workbook | null>(null);
  const [templateHeaderOverride, setTemplateHeaderOverride] = useState<number | undefined>(undefined);

  const [messyFileName, setMessyFileName] = useState<string>('');
  const [messyWb, setMessyWb] = useState<ExcelJS.Workbook | null>(null);
  const [messySheetNames, setMessySheetNames] = useState<string[]>([]);
  const [messySheetName, setMessySheetName] = useState<string>('');
  const [messyHeaderOverride, setMessyHeaderOverride] = useState<number | undefined>(undefined);

  const [mapping, setMapping] = useState<Mapping[]>([]);
  const [excludedTotalRows, setExcludedTotalRows] = useState<number[]>([]);
  const [ruleConfig, setRuleConfig] = useState<RuleConfigState>(() => loadSavedRules());

  const [loading, setLoading] = useState<boolean>(false);
  const [downloading, setDownloading] = useState<boolean>(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  // Persist only rule configuration in localStorage, never file contents
  useEffect(() => {
    try {
      localStorage.setItem(RULES_STORAGE_KEY, JSON.stringify(ruleConfig));
    } catch {
      // Ignore storage quota errors
    }
  }, [ruleConfig]);

  const templateProfile = useMemo<TemplateProfile | null>(() => {
    if (!templateWb) return null;
    try {
      return readTemplate(templateWb, templateHeaderOverride);
    } catch {
      return null;
    }
  }, [templateWb, templateHeaderOverride]);

  const suggestions = useMemo<Suggestion[]>(() => {
    if (!templateWb || !templateProfile) return [];
    return suggestRules(templateWb, templateProfile);
  }, [templateWb, templateProfile]);

  const templateError = useMemo<string | null>(() => {
    if (!templateWb) return null;
    try {
      readTemplate(templateWb, templateHeaderOverride);
      return null;
    } catch (err) {
      return err instanceof Error ? err.message : 'Şablon okunamadı.';
    }
  }, [templateWb, templateHeaderOverride]);

  const messyTable = useMemo<Table | null>(() => {
    if (!messyWb) return null;
    try {
      return readMessy(messyWb, messySheetName || undefined, messyHeaderOverride);
    } catch {
      return null;
    }
  }, [messyWb, messySheetName, messyHeaderOverride]);

  const messyError = useMemo<string | null>(() => {
    if (!messyWb) return null;
    try {
      readMessy(messyWb, messySheetName || undefined, messyHeaderOverride);
      return null;
    } catch (err) {
      return err instanceof Error ? err.message : 'Bozuk dosya okunamadı.';
    }
  }, [messyWb, messySheetName, messyHeaderOverride]);

  const possibleTotalRows = useMemo<number[]>(() => {
    if (!messyTable) return [];
    return messyTable.warnings
      .filter((w) => w.code === 'POSSIBLE_TOTAL_ROW' && w.sourceRow !== undefined)
      .map((w) => w.sourceRow!);
  }, [messyTable]);

  // Recompute automatic mapping and default-excluded total rows when table changes
  useEffect(() => {
    if (templateProfile && messyTable) {
      setMapping(mapColumns(messyTable.columns, templateProfile.columns));
    } else {
      setMapping([]);
    }
  }, [templateProfile, messyTable]);

  useEffect(() => {
    setExcludedTotalRows(possibleTotalRows);
  }, [possibleTotalRows]);

  const filteredMessyTable = useMemo<Table | null>(() => {
    if (!messyTable) return null;
    if (excludedTotalRows.length === 0) return messyTable;
    const excludedSet = new Set(excludedTotalRows);
    return {
      ...messyTable,
      rows: messyTable.rows.filter((r) => !excludedSet.has(r.sourceRow)),
    };
  }, [messyTable, excludedTotalRows]);

  const activeRules = useMemo<Rule[]>(() => {
    const list: Rule[] = [];
    if (ruleConfig.splitEnabled && ruleConfig.splitSourceColumn !== null && ruleConfig.splitTargets.length > 0) {
      list.push({
        kind: 'split',
        column: ruleConfig.splitSourceColumn,
        delimiter: ruleConfig.splitDelimiter,
        targets: ruleConfig.splitTargets,
      });
    }
    if (ruleConfig.trimEnabled && ruleConfig.trimColumns.length > 0) {
      list.push({ kind: 'trim', columns: ruleConfig.trimColumns });
    }
    if (ruleConfig.caseEnabled && ruleConfig.caseColumns.length > 0) {
      list.push({ kind: 'case', columns: ruleConfig.caseColumns, mode: ruleConfig.caseMode });
    }
    if (ruleConfig.dateEnabled && ruleConfig.dateColumns.length > 0) {
      list.push({ kind: 'date', columns: ruleConfig.dateColumns, order: ruleConfig.dateOrder });
    }
    if (ruleConfig.regexEnabled && ruleConfig.regexColumns.length > 0 && ruleConfig.regexPattern) {
      list.push({
        kind: 'regex',
        columns: ruleConfig.regexColumns,
        pattern: ruleConfig.regexPattern,
        flags: ruleConfig.regexFlags,
        replacement: ruleConfig.regexReplacement,
      });
    }
    return list;
  }, [ruleConfig]);

  // Collect sample strings for regex live preview (first 5 non-empty strings from selected regex columns)
  const regexSampleInputs = useMemo<string[]>(() => {
    if (!messyTable || !templateProfile || ruleConfig.regexColumns.length === 0) return [];
    const samples: string[] = [];
    const targetSet = new Set(ruleConfig.regexColumns);
    const mappedSrcIndices = mapping
      .filter((m) => m.target !== null && targetSet.has(m.target))
      .map((m) => m.source);

    for (const row of messyTable.rows) {
      for (const srcIdx of mappedSrcIndices) {
        const colPos = messyTable.columns.findIndex((c) => c.index === srcIdx);
        if (colPos >= 0) {
          const val = row.cells[colPos];
          if (typeof val === 'string' && val.trim() !== '') {
            samples.push(val);
            if (samples.length >= 5) return samples;
          }
        }
      }
    }
    return samples;
  }, [messyTable, templateProfile, mapping, ruleConfig.regexColumns]);

  const regexPreview = useRegexPreview(
    ruleConfig.regexEnabled,
    ruleConfig.regexPattern,
    ruleConfig.regexFlags,
    ruleConfig.regexReplacement,
    regexSampleInputs,
  );

  const workerRules = useMemo<Rule[]>(() => {
    if (ruleConfig.regexEnabled && regexPreview.error) {
      return activeRules.filter((r) => r.kind !== 'regex');
    }
    return activeRules;
  }, [activeRules, ruleConfig.regexEnabled, regexPreview.error]);

  const rulesWorker = useApplyRulesWorker(
    filteredMessyTable,
    mapping,
    templateProfile,
    workerRules,
  );
  const baselineResult = rulesWorker.baseline;
  const appliedResult = rulesWorker.result;

  const allWarnings = useMemo<Warning[]>(() => {
    if (!messyTable || !appliedResult) return [];
    const excludedWarnings: Warning[] = excludedTotalRows.map((rowNum) => ({
      sourceRow: rowNum,
      code: 'EXCLUDED_TOTAL_ROW',
      message: `${rowNum}. satır olası toplam satırı olduğu için çıktıya dahil edilmedi.`,
    }));
    return [...messyTable.warnings, ...excludedWarnings, ...appliedResult.warnings];
  }, [messyTable, appliedResult, excludedTotalRows]);

  async function handleTemplateUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    const validationErr = validateFile(file);
    if (validationErr) {
      setErrorMsg(validationErr);
      return;
    }
    setErrorMsg(null);
    setLoading(true);
    try {
      const [{ default: ExcelJSRuntime }, buf] = await Promise.all([
        import('exceljs'),
        file.arrayBuffer(),
      ]);
      const wb = new ExcelJSRuntime.Workbook();
      await wb.xlsx.load(buf);
      setTemplateBuffer(buf);
      setTemplateFileName(file.name);
      setTemplateWb(wb);
      setTemplateHeaderOverride(undefined);
    } catch {
      setErrorMsg('Şablon dosyası yüklenirken hata oluştu. Dosyanın bozuk olmadığından emin olun.');
    } finally {
      setLoading(false);
    }
  }

  async function handleMessyUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    const validationErr = validateFile(file);
    if (validationErr) {
      setErrorMsg(validationErr);
      return;
    }
    setErrorMsg(null);
    setLoading(true);
    try {
      const [{ default: ExcelJSRuntime }, buf] = await Promise.all([
        import('exceljs'),
        file.arrayBuffer(),
      ]);
      const wb = new ExcelJSRuntime.Workbook();
      await wb.xlsx.load(buf);
      const names = wb.worksheets.map((s) => s.name);
      setMessyFileName(file.name);
      setMessyWb(wb);
      setMessySheetNames(names);
      setMessySheetName(names[0] ?? '');
      setMessyHeaderOverride(undefined);
    } catch {
      setErrorMsg('Bozuk dosya yüklenirken hata oluştu. Dosyanın bozuk olmadığından emin olun.');
    } finally {
      setLoading(false);
    }
  }

  async function loadSampleFiles() {
    setErrorMsg(null);
    setLoading(true);
    try {
      const [{ default: ExcelJSRuntime }, tplRes, messyRes] = await Promise.all([
        import('exceljs'),
        fetch('/samples/template.xlsx'),
        fetch('/samples/messy.xlsx'),
      ]);
      if (!tplRes.ok || !messyRes.ok) {
        throw new Error('Örnek dosyalar yüklenemedi.');
      }
      const [tplBuf, messyBuf] = await Promise.all([
        tplRes.arrayBuffer(),
        messyRes.arrayBuffer(),
      ]);
      const tplWb = new ExcelJSRuntime.Workbook();
      await tplWb.xlsx.load(tplBuf);
      const mWb = new ExcelJSRuntime.Workbook();
      await mWb.xlsx.load(messyBuf);

      const names = mWb.worksheets.map((s) => s.name);
      setTemplateBuffer(tplBuf);
      setTemplateFileName('template.xlsx');
      setTemplateWb(tplWb);
      setTemplateHeaderOverride(undefined);

      setMessyFileName('messy.xlsx');
      setMessyWb(mWb);
      setMessySheetNames(names);
      setMessySheetName(names[0] ?? '');
      setMessyHeaderOverride(undefined);
    } catch {
      setErrorMsg('Örnek dosyalar yüklenirken hata oluştu.');
    } finally {
      setLoading(false);
    }
  }

  function handleMappingChange(sourceIndex: number, newTarget: number | null) {
    setMapping((prev) =>
      prev.map((m) => {
        if (m.source === sourceIndex) {
          return { source: sourceIndex, target: newTarget, confidence: newTarget ? 'exact' : 'none' };
        }
        // Prevent two sources sharing the same target
        if (newTarget !== null && m.target === newTarget) {
          return { ...m, target: null, confidence: 'none' };
        }
        return m;
      }),
    );
  }

  async function handleDownload() {
    if (!templateBuffer || !templateProfile || !appliedResult) return;
    setDownloading(true);
    setErrorMsg(null);
    try {
      const { writeOutput } = await import('../core/writeOutput.ts');
      const outBuf = await writeOutput(
        templateBuffer,
        templateProfile,
        appliedResult.rows,
        appliedResult.changes,
        allWarnings,
      );
      const blob = new Blob([outBuf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const baseName = messyFileName.replace(/\.xlsx$/i, '') || 'cikti';
      a.download = `${baseName}-duzeltilmis.xlsx`;
      a.click();
      URL.revokeObjectURL(url);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Çıktı dosyası oluşturulurken hata oluştu.');
    } finally {
      setDownloading(false);
    }
  }

  const previewRows = appliedResult ? appliedResult.rows.slice(0, 50) : [];
  const baseRows = baselineResult ? baselineResult.rows.slice(0, 50) : [];

  return (
    <main className="app">
      <header className="header">
        <h1>Excel Düzeltici</h1>
        <p className="subtitle">
          Tüm işlemler tarayıcınızda gerçekleşir; dosya verileri cihazınızdan dışarı çıkmaz.
        </p>
      </header>

      {errorMsg && (
        <div className="banner banner-error" role="alert">
          {errorMsg}
        </div>
      )}
      {rulesWorker.error && (
        <div className="banner banner-error" role="alert">
          {rulesWorker.error}
        </div>
      )}
      {(loading || rulesWorker.loading) && (
        <div className="banner banner-info" role="status">
          {loading ? 'Dosya okunuyor, lütfen bekleyin...' : 'Kurallar uygulanıyor...'}
        </div>
      )}

      {/* 1. File uploads */}
      <section className="card" aria-labelledby="upload-heading">
        <div className="preview-header">
          <h2 id="upload-heading">1. Dosyaları Yükle (.xlsx, en fazla 20 MB)</h2>
          <button
            type="button"
            className="btn-secondary"
            disabled={loading}
            onClick={loadSampleFiles}
          >
            Örnekle dene
          </button>
        </div>
        <div className="grid-2">
          <div className="field">
            <label htmlFor="template-file">Temiz Şablon Dosyası (.xlsx)</label>
            <input
              id="template-file"
              type="file"
              accept=".xlsx"
              onChange={handleTemplateUpload}
            />
            {templateFileName && <span className="file-tag">Yüklendi: {templateFileName}</span>}
            {templateError && <p className="field-error">{templateError}</p>}
          </div>

          <div className="field">
            <label htmlFor="messy-file">Düzeltilecek Dosya (.xlsx)</label>
            <input
              id="messy-file"
              type="file"
              accept=".xlsx"
              onChange={handleMessyUpload}
            />
            {messyFileName && <span className="file-tag">Yüklendi: {messyFileName}</span>}
            {messyError && <p className="field-error">{messyError}</p>}
          </div>
        </div>
      </section>

      {/* Empty state */}
      {(!templateProfile || !messyTable) && (
        <section className="card empty-state">
          <p>Devam etmek için hem şablon dosyasını hem de düzeltilecek dosyayı yükleyin.</p>
        </section>
      )}

      {/* 2. Header row confirmation and column mapping */}
      {templateProfile && messyTable && (
        <>
          <section className="card" aria-labelledby="mapping-heading">
            <h2 id="mapping-heading">2. Başlık Satırı ve Sütun Eşleştirme</h2>

            <div className="grid-3">
              <div className="field">
                <label htmlFor="tpl-header-row">Şablon Başlık Satırı</label>
                <input
                  id="tpl-header-row"
                  type="number"
                  min={1}
                  value={templateHeaderOverride ?? templateProfile.headerRow}
                  onChange={(e) => {
                    const n = Number(e.target.value);
                    setTemplateHeaderOverride(Number.isFinite(n) && n >= 1 ? n : undefined);
                  }}
                />
              </div>

              <div className="field">
                <label htmlFor="messy-sheet">Kaynak Çalışma Sayfası</label>
                <select
                  id="messy-sheet"
                  value={messySheetName}
                  onChange={(e) => setMessySheetName(e.target.value)}
                >
                  {messySheetNames.map((name) => (
                    <option key={name} value={name}>
                      {name}
                    </option>
                  ))}
                </select>
              </div>

              <div className="field">
                <label htmlFor="messy-header-row">Kaynak Başlık Satırı</label>
                <input
                  id="messy-header-row"
                  type="number"
                  min={1}
                  value={messyHeaderOverride ?? messyTable.headerRow}
                  onChange={(e) => {
                    const n = Number(e.target.value);
                    setMessyHeaderOverride(Number.isFinite(n) && n >= 1 ? n : undefined);
                  }}
                />
              </div>
            </div>

            <table className="data-table">
              <thead>
                <tr>
                  <th>Kaynak Sütun</th>
                  <th>Durum</th>
                  <th>Şablon Hedef Sütunu</th>
                </tr>
              </thead>
              <tbody>
                {messyTable.columns.map((srcCol) => {
                  const m = mapping.find((item) => item.source === srcCol.index);
                  const conf = m?.confidence ?? 'none';
                  return (
                    <tr key={srcCol.index} className={conf !== 'exact' ? 'row-needs-confirm' : ''}>
                      <td>{srcCol.header}</td>
                      <td>
                        {conf === 'exact' && <span className="badge badge-ok">Tam Eşleşme</span>}
                        {conf === 'fuzzy' && (
                          <span className="badge badge-warn">Yakın Eşleşme (Onaylayın)</span>
                        )}
                        {conf === 'none' && (
                          <span className="badge badge-muted">Eşleşmedi</span>
                        )}
                      </td>
                      <td>
                        <label className="sr-only" htmlFor={`map-${srcCol.index}`}>
                          {srcCol.header} için hedef sütun
                        </label>
                        <select
                          id={`map-${srcCol.index}`}
                          value={m?.target ?? ''}
                          onChange={(e) =>
                            handleMappingChange(
                              srcCol.index,
                              e.target.value === '' ? null : Number(e.target.value),
                            )
                          }
                        >
                          <option value="">-- Eşleştirme Yok --</option>
                          {templateProfile.columns.map((tCol) => (
                            <option key={tCol.index} value={tCol.index}>
                              {tCol.header}
                            </option>
                          ))}
                        </select>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </section>

          {/* 3. Rules */}
          <section className="card" aria-labelledby="rules-heading">
            <h2 id="rules-heading">3. Düzeltme Kuralları (Varsayılan olarak kapalıdır)</h2>

            {suggestions.length > 0 && (
              <div className="suggestions-box">
                <div className="suggestions-header">
                  <div>
                    <span className="badge badge-ok">Şablondan önerildi</span>
                    <span className="suggestions-subtitle">
                      {' '}
                      Öneriler başlangıçta kapalıdır; tek tıkla etkinleştirebilirsiniz.
                    </span>
                  </div>
                  <button
                    type="button"
                    className="btn-secondary"
                    onClick={() =>
                      setRuleConfig((prev) =>
                        suggestions.reduce((acc, s) => applySuggestionToConfig(acc, s), prev),
                      )
                    }
                  >
                    Önerileri uygula
                  </button>
                </div>
                <ul className="suggestions-list">
                  {suggestions.map((s, idx) => {
                    const active = isSuggestionActive(ruleConfig, s);
                    return (
                      <li key={idx} className="suggestion-item">
                        <span>{s.reason}</span>
                        <button
                          type="button"
                          className="btn-small"
                          disabled={active}
                          onClick={() =>
                            setRuleConfig((prev) => applySuggestionToConfig(prev, s))
                          }
                        >
                          {active ? 'Etkin' : 'Etkinleştir'}
                        </button>
                      </li>
                    );
                  })}
                </ul>
              </div>
            )}

            {/* Split */}
            <div className="rule-box">
              <label className="rule-toggle">
                <input
                  type="checkbox"
                  checked={ruleConfig.splitEnabled}
                  onChange={(e) =>
                    setRuleConfig((c) => ({ ...c, splitEnabled: e.target.checked }))
                  }
                />
                <span>Sütun Ayır (Split)</span>
              </label>
              {ruleConfig.splitEnabled && (
                <div className="rule-body">
                  <div className="grid-2">
                    <div className="field">
                      <label htmlFor="split-source">Kaynak Sütun</label>
                      <select
                        id="split-source"
                        value={ruleConfig.splitSourceColumn ?? ''}
                        onChange={(e) =>
                          setRuleConfig((c) => ({
                            ...c,
                            splitSourceColumn: e.target.value ? Number(e.target.value) : null,
                          }))
                        }
                      >
                        <option value="">Seçin...</option>
                        {messyTable.columns.map((col) => (
                          <option key={col.index} value={col.index}>
                            {col.header}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div className="field">
                      <label htmlFor="split-delim">Ayırıcı Karakter</label>
                      <input
                        id="split-delim"
                        type="text"
                        value={ruleConfig.splitDelimiter}
                        onChange={(e) =>
                          setRuleConfig((c) => ({ ...c, splitDelimiter: e.target.value }))
                        }
                      />
                    </div>
                  </div>
                  <fieldset className="col-checks">
                    <legend>Hedef Şablon Sütunları (sırayla):</legend>
                    {templateProfile.columns.map((tCol) => (
                      <label key={tCol.index} className="check-chip">
                        <input
                          type="checkbox"
                          checked={ruleConfig.splitTargets.includes(tCol.index)}
                          onChange={() =>
                            setRuleConfig((c) => ({
                              ...c,
                              splitTargets: toggleInList(c.splitTargets, tCol.index),
                            }))
                          }
                        />
                        {tCol.header}
                      </label>
                    ))}
                  </fieldset>
                </div>
              )}
            </div>

            {/* Trim */}
            <div className="rule-box">
              <label className="rule-toggle">
                <input
                  type="checkbox"
                  checked={ruleConfig.trimEnabled}
                  onChange={(e) =>
                    setRuleConfig((c) => ({ ...c, trimEnabled: e.target.checked }))
                  }
                />
                <span>Baş/Son Boşlukları Temizle (Trim)</span>
              </label>
              {ruleConfig.trimEnabled && (
                <div className="rule-body">
                  <fieldset className="col-checks">
                    <legend>Uygulanacak Sütunlar:</legend>
                    {templateProfile.columns.map((tCol) => (
                      <label key={tCol.index} className="check-chip">
                        <input
                          type="checkbox"
                          checked={ruleConfig.trimColumns.includes(tCol.index)}
                          onChange={() =>
                            setRuleConfig((c) => ({
                              ...c,
                              trimColumns: toggleInList(c.trimColumns, tCol.index),
                            }))
                          }
                        />
                        {tCol.header}
                      </label>
                    ))}
                  </fieldset>
                </div>
              )}
            </div>

            {/* Case */}
            <div className="rule-box">
              <label className="rule-toggle">
                <input
                  type="checkbox"
                  checked={ruleConfig.caseEnabled}
                  onChange={(e) =>
                    setRuleConfig((c) => ({ ...c, caseEnabled: e.target.checked }))
                  }
                />
                <span>Büyük / Küçük Harf Düzenle (Türkçe uyumlu)</span>
              </label>
              {ruleConfig.caseEnabled && (
                <div className="rule-body">
                  <div className="field">
                    <label htmlFor="case-mode">Biçim</label>
                    <select
                      id="case-mode"
                      value={ruleConfig.caseMode}
                      onChange={(e) =>
                        setRuleConfig((c) => ({
                          ...c,
                          caseMode: e.target.value as RuleConfigState['caseMode'],
                        }))
                      }
                    >
                      <option value="title">Baş Harfler Büyük (Ad Soyad)</option>
                      <option value="upper">TÜMÜ BÜYÜK</option>
                      <option value="lower">tümü küçük</option>
                      <option value="sentence">Cümle düzeni</option>
                    </select>
                  </div>
                  <fieldset className="col-checks">
                    <legend>Uygulanacak Sütunlar:</legend>
                    {templateProfile.columns.map((tCol) => (
                      <label key={tCol.index} className="check-chip">
                        <input
                          type="checkbox"
                          checked={ruleConfig.caseColumns.includes(tCol.index)}
                          onChange={() =>
                            setRuleConfig((c) => ({
                              ...c,
                              caseColumns: toggleInList(c.caseColumns, tCol.index),
                            }))
                          }
                        />
                        {tCol.header}
                      </label>
                    ))}
                  </fieldset>
                </div>
              )}
            </div>

            {/* Date */}
            <div className="rule-box">
              <label className="rule-toggle">
                <input
                  type="checkbox"
                  checked={ruleConfig.dateEnabled}
                  onChange={(e) =>
                    setRuleConfig((c) => ({ ...c, dateEnabled: e.target.checked }))
                  }
                />
                <span>Tarihleri Standartlaştır</span>
              </label>
              {ruleConfig.dateEnabled && (
                <div className="rule-body">
                  <div className="field">
                    <label htmlFor="date-order">Belirsiz Tarih Sırası (ör. 03.04.2026)</label>
                    <select
                      id="date-order"
                      value={ruleConfig.dateOrder ?? ''}
                      onChange={(e) =>
                        setRuleConfig((c) => ({
                          ...c,
                          dateOrder: (e.target.value || null) as RuleConfigState['dateOrder'],
                        }))
                      }
                    >
                      <option value="">Belirsizse dokunma ve uyar</option>
                      <option value="DMY">Gün.Ay.Yıl (DMY)</option>
                      <option value="MDY">Ay.Gün.Yıl (MDY)</option>
                    </select>
                  </div>
                  <fieldset className="col-checks">
                    <legend>Uygulanacak Sütunlar:</legend>
                    {templateProfile.columns.map((tCol) => (
                      <label key={tCol.index} className="check-chip">
                        <input
                          type="checkbox"
                          checked={ruleConfig.dateColumns.includes(tCol.index)}
                          onChange={() =>
                            setRuleConfig((c) => ({
                              ...c,
                              dateColumns: toggleInList(c.dateColumns, tCol.index),
                            }))
                          }
                        />
                        {tCol.header}
                      </label>
                    ))}
                  </fieldset>
                </div>
              )}
            </div>

            {/* Regex */}
            <div className="rule-box">
              <label className="rule-toggle">
                <input
                  type="checkbox"
                  checked={ruleConfig.regexEnabled}
                  onChange={(e) =>
                    setRuleConfig((c) => ({ ...c, regexEnabled: e.target.checked }))
                  }
                />
                <span>Gelişmiş Metin Değiştirme (Regex)</span>
              </label>
              {ruleConfig.regexEnabled && (
                <div className="rule-body">
                  <div className="field">
                    <label htmlFor="regex-preset">Hazır Desenler</label>
                    <select
                      id="regex-preset"
                      value=""
                      onChange={(e) => {
                        const chosen = REGEX_PRESETS.find((p) => p.label === e.target.value);
                        if (chosen && chosen.pattern) {
                          setRuleConfig((c) => ({
                            ...c,
                            regexPattern: chosen.pattern,
                            regexFlags: chosen.flags,
                            regexReplacement: chosen.replacement,
                          }));
                        }
                      }}
                    >
                      {REGEX_PRESETS.map((p) => (
                        <option key={p.label} value={p.label}>
                          {p.label}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div className="grid-3">
                    <div className="field">
                      <label htmlFor="regex-pattern">Desen (Pattern)</label>
                      <input
                        id="regex-pattern"
                        type="text"
                        value={ruleConfig.regexPattern}
                        onChange={(e) =>
                          setRuleConfig((c) => ({ ...c, regexPattern: e.target.value }))
                        }
                      />
                    </div>
                    <div className="field">
                      <label htmlFor="regex-flags">Bayraklar (Flags)</label>
                      <input
                        id="regex-flags"
                        type="text"
                        value={ruleConfig.regexFlags}
                        onChange={(e) =>
                          setRuleConfig((c) => ({ ...c, regexFlags: e.target.value }))
                        }
                      />
                    </div>
                    <div className="field">
                      <label htmlFor="regex-repl">Yeni Değer (Replacement)</label>
                      <input
                        id="regex-repl"
                        type="text"
                        value={ruleConfig.regexReplacement}
                        onChange={(e) =>
                          setRuleConfig((c) => ({ ...c, regexReplacement: e.target.value }))
                        }
                      />
                    </div>
                  </div>

                  {regexPreview.error && (
                    <p className="field-error" role="alert">
                      {regexPreview.error}
                    </p>
                  )}

                  {regexSampleInputs.length > 0 && (
                    <div className="regex-preview">
                      <strong>Canlı Regex Önizleme:</strong>
                      {regexPreview.loading ? (
                        <span> Hesaplanıyor...</span>
                      ) : (
                        <ul>
                          {regexSampleInputs.map((inp, idx) => (
                            <li key={idx}>
                              <code>{inp}</code> → <code>{regexPreview.outputs[idx] ?? inp}</code>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  )}

                  <fieldset className="col-checks">
                    <legend>Uygulanacak Sütunlar:</legend>
                    {templateProfile.columns.map((tCol) => (
                      <label key={tCol.index} className="check-chip">
                        <input
                          type="checkbox"
                          checked={ruleConfig.regexColumns.includes(tCol.index)}
                          onChange={() =>
                            setRuleConfig((c) => ({
                              ...c,
                              regexColumns: toggleInList(c.regexColumns, tCol.index),
                            }))
                          }
                        />
                        {tCol.header}
                      </label>
                    ))}
                  </fieldset>
                </div>
              )}
            </div>
          </section>

          {/* 4. Warnings & Possible total rows */}
          <section className="card" aria-labelledby="warnings-heading">
            <h2 id="warnings-heading">4. Uyarılar ({allWarnings.length})</h2>
            {possibleTotalRows.length > 0 && (
              <div className="rule-box">
                <strong>Olası Toplam Satırları (Varsayılan olarak hariç tutulur):</strong>
                <div className="col-checks">
                  {possibleTotalRows.map((rowNum) => (
                    <label key={rowNum} className="check-chip">
                      <input
                        type="checkbox"
                        checked={excludedTotalRows.includes(rowNum)}
                        onChange={() =>
                          setExcludedTotalRows((prev) => toggleInList(prev, rowNum))
                        }
                      />
                      {rowNum}. satırı çıktıdan hariç tut
                    </label>
                  ))}
                </div>
              </div>
            )}
            {allWarnings.length === 0 ? (
              <p className="muted">Herhangi bir uyarı yok.</p>
            ) : (
              <ul className="warning-list">
                {allWarnings.map((w, idx) => (
                  <li key={idx}>
                    <strong>[{w.code}]</strong> {w.message}
                  </li>
                ))}
              </ul>
            )}
          </section>

          {/* 5. Preview (first 50 rows) & Download */}
          <section className="card" aria-labelledby="preview-heading">
            <div className="preview-header">
              <h2 id="preview-heading">
                5. Önizleme (İlk {previewRows.length} / {appliedResult?.rows.length ?? 0} satır,{' '}
                {appliedResult?.changes.length ?? 0} değişiklik)
              </h2>
              <button
                type="button"
                className="btn-primary"
                disabled={
                  downloading ||
                  rulesWorker.loading ||
                  Boolean(rulesWorker.error) ||
                  !appliedResult ||
                  (ruleConfig.regexEnabled && Boolean(regexPreview.error))
                }
                onClick={handleDownload}
              >
                {downloading ? 'Hazırlanıyor...' : 'Düzeltilmiş Excel İndir (.xlsx)'}
              </button>
            </div>

            <div className="table-scroll">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>Satır</th>
                    {templateProfile.columns.map((col) => (
                      <th key={col.index}>{col.header}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {previewRows.map((row, rIdx) => (
                    <tr key={row.sourceRow}>
                      <td>{row.sourceRow}</td>
                      {row.cells.map((cell, cIdx) => {
                        const beforeVal = baseRows[rIdx]?.cells[cIdx] ?? null;
                        const beforeStr = formatCell(beforeVal);
                        const afterStr = formatCell(cell);
                        const changed = beforeStr !== afterStr;
                        return (
                          <td key={cIdx} className={changed ? 'cell-changed' : ''}>
                            {changed ? (
                              <span className="diff">
                                <del>{beforeStr || '∅'}</del> → <ins>{afterStr || '∅'}</ins>
                              </span>
                            ) : (
                              afterStr
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </>
      )}
    </main>
  );
}
