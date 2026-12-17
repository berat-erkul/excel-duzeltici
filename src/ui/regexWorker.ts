export type RegexWorkerRequest = {
  id: number;
  pattern: string;
  flags: string;
  replacement: string;
  inputs: string[];
};

export type RegexWorkerResponse =
  | { id: number; ok: true; outputs: string[] }
  | { id: number; ok: false; error: string };

self.onmessage = (event: MessageEvent<RegexWorkerRequest>) => {
  const { id, pattern, flags, replacement, inputs } = event.data;
  try {
    const re = new RegExp(pattern, flags);
    const outputs = inputs.map((s) => s.replace(re, replacement));
    const resp: RegexWorkerResponse = { id, ok: true, outputs };
    self.postMessage(resp);
  } catch (err) {
    const resp: RegexWorkerResponse = {
      id,
      ok: false,
      error: err instanceof Error ? err.message : 'Geçersiz regex deseni.',
    };
    self.postMessage(resp);
  }
};
