import { useEffect, useState } from 'react';
import type { ApplyRulesResult } from '../core/applyRules.ts';
import type { Mapping, Rule, Table, TemplateProfile } from '../core/types.ts';
import type {
  ApplyRulesWorkerRequest,
  ApplyRulesWorkerResponse,
} from './applyRulesWorker.ts';

export type ApplyRulesWorkerState = {
  loading: boolean;
  error: string | null;
  baseline: ApplyRulesResult | null;
  result: ApplyRulesResult | null;
};

const DEBOUNCE_MS = 150;
const REGEX_TIMEOUT_MS = 2000;
const DEFAULT_TIMEOUT_MS = 10000;

/**
 * Runs applyRules (and baseline mapping) in a Web Worker with debouncing and timeout termination.
 * Uses a 2-second timeout when any regex rule is active, or 10 seconds otherwise.
 */
export function useApplyRulesWorker(
  table: Table | null,
  mapping: Mapping[],
  template: TemplateProfile | null,
  rules: Rule[],
): ApplyRulesWorkerState {
  const [state, setState] = useState<ApplyRulesWorkerState>({
    loading: false,
    error: null,
    baseline: null,
    result: null,
  });

  useEffect(() => {
    if (!table || !template) {
      setState({ loading: false, error: null, baseline: null, result: null });
      return;
    }

    let cancelled = false;
    let worker: Worker | null = null;
    let timeoutId: number | undefined;

    const hasRegex = rules.some((r) => r.kind === 'regex');
    const timeoutMs = hasRegex ? REGEX_TIMEOUT_MS : DEFAULT_TIMEOUT_MS;

    setState((prev) => ({ ...prev, loading: true, error: null }));

    const debounceId = window.setTimeout(() => {
      if (cancelled) return;

      worker = new Worker(new URL('./applyRulesWorker.ts', import.meta.url), {
        type: 'module',
      });

      timeoutId = window.setTimeout(() => {
        if (!cancelled && worker) {
          worker.terminate();
          worker = null;
          setState({
            loading: false,
            error: hasRegex
              ? 'Regex kuralı 2 saniye içinde tamamlanamadı ve durduruldu. Lütfen deseni düzeltin.'
              : 'Kurallar zaman aşımına uğradı.',
            baseline: null,
            result: null,
          });
        }
      }, timeoutMs);

      worker.onmessage = (event: MessageEvent<ApplyRulesWorkerResponse>) => {
        if (timeoutId !== undefined) window.clearTimeout(timeoutId);
        if (cancelled) return;
        const data = event.data;
        if (data.ok) {
          setState({
            loading: false,
            error: null,
            baseline: data.baseline,
            result: data.result,
          });
        } else {
          setState({
            loading: false,
            error: data.error,
            baseline: null,
            result: null,
          });
        }
        worker?.terminate();
        worker = null;
      };

      worker.onerror = () => {
        if (timeoutId !== undefined) window.clearTimeout(timeoutId);
        if (!cancelled) {
          setState({
            loading: false,
            error: 'Kurallar çalıştırılırken beklenmeyen bir hata oluştu.',
            baseline: null,
            result: null,
          });
        }
        worker?.terminate();
        worker = null;
      };

      const req: ApplyRulesWorkerRequest = {
        id: 1,
        table,
        mapping,
        template,
        rules,
      };
      worker.postMessage(req);
    }, DEBOUNCE_MS);

    return () => {
      cancelled = true;
      window.clearTimeout(debounceId);
      if (timeoutId !== undefined) window.clearTimeout(timeoutId);
      worker?.terminate();
    };
  }, [table, mapping, template, rules]);

  return state;
}
