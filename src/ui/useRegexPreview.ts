import { useEffect, useState } from 'react';
import type { RegexWorkerRequest, RegexWorkerResponse } from './regexWorker.ts';

export type RegexPreviewState = {
  loading: boolean;
  error: string | null;
  outputs: string[];
};

const TIMEOUT_MS = 2000;

/**
 * Runs a user-supplied regex pattern on sample strings inside a Web Worker,
 * terminating the worker if execution exceeds 2 seconds.
 */
export function useRegexPreview(
  enabled: boolean,
  pattern: string,
  flags: string,
  replacement: string,
  inputs: string[],
): RegexPreviewState {
  const [state, setState] = useState<RegexPreviewState>({
    loading: false,
    error: null,
    outputs: inputs,
  });

  useEffect(() => {
    if (!enabled || !pattern) {
      setState({ loading: false, error: null, outputs: inputs });
      return;
    }

    let cancelled = false;
    setState((prev) => ({ ...prev, loading: true, error: null }));

    const worker = new Worker(new URL('./regexWorker.ts', import.meta.url), {
      type: 'module',
    });

    const timer = window.setTimeout(() => {
      if (!cancelled) {
        worker.terminate();
        setState({
          loading: false,
          error: 'Regex deseni 2 saniye içinde tamamlanamadı ve durduruldu.',
          outputs: inputs,
        });
      }
    }, TIMEOUT_MS);

    worker.onmessage = (event: MessageEvent<RegexWorkerResponse>) => {
      window.clearTimeout(timer);
      if (cancelled) return;
      const data = event.data;
      if (data.ok) {
        setState({ loading: false, error: null, outputs: data.outputs });
      } else {
        setState({ loading: false, error: `Geçersiz regex: ${data.error}`, outputs: inputs });
      }
      worker.terminate();
    };

    worker.onerror = () => {
      window.clearTimeout(timer);
      if (!cancelled) {
        setState({
          loading: false,
          error: 'Regex çalıştırılırken beklenmeyen bir hata oluştu.',
          outputs: inputs,
        });
      }
      worker.terminate();
    };

    const req: RegexWorkerRequest = {
      id: 1,
      pattern,
      flags,
      replacement,
      inputs,
    };
    worker.postMessage(req);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
      worker.terminate();
    };
  }, [enabled, pattern, flags, replacement, inputs]);

  return state;
}
