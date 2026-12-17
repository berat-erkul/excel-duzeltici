import { applyRules, type ApplyRulesResult } from '../core/applyRules.ts';
import type { Mapping, Rule, Table, TemplateProfile } from '../core/types.ts';

export type ApplyRulesWorkerRequest = {
  id: number;
  table: Table;
  mapping: Mapping[];
  template: TemplateProfile;
  rules: Rule[];
};

export type ApplyRulesWorkerResponse =
  | {
      id: number;
      ok: true;
      baseline: ApplyRulesResult;
      result: ApplyRulesResult;
    }
  | {
      id: number;
      ok: false;
      error: string;
    };

self.onmessage = (event: MessageEvent<ApplyRulesWorkerRequest>) => {
  const { id, table, mapping, template, rules } = event.data;
  try {
    const baseline = applyRules(table, mapping, template, []);
    const result = rules.length === 0 ? baseline : applyRules(table, mapping, template, rules);
    const resp: ApplyRulesWorkerResponse = { id, ok: true, baseline, result };
    self.postMessage(resp);
  } catch (err) {
    const resp: ApplyRulesWorkerResponse = {
      id,
      ok: false,
      error: err instanceof Error ? err.message : 'Kurallar uygulanırken hata oluştu.',
    };
    self.postMessage(resp);
  }
};
