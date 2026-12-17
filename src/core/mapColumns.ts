import type { Column, Mapping } from './types.ts';
import { normalizeHeader } from './cellUtils.ts';

function levenshtein(a: string, b: string): number {
  if (a === b) return 0;
  if (a.length === 0) return b.length;
  if (b.length === 0) return a.length;

  const prev = new Array<number>(b.length + 1);
  const curr = new Array<number>(b.length + 1);
  for (let j = 0; j <= b.length; j++) prev[j] = j;

  for (let i = 1; i <= a.length; i++) {
    curr[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      curr[j] = Math.min(curr[j - 1] + 1, prev[j] + 1, prev[j - 1] + cost);
    }
    for (let j = 0; j <= b.length; j++) prev[j] = curr[j];
  }

  return prev[b.length];
}

function similarity(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  const maxLen = Math.max(a.length, b.length);
  const dist = levenshtein(a, b);
  const charScore = 1 - dist / maxLen;

  const tokensA = new Set(a.split(' ').filter(Boolean));
  const tokensB = new Set(b.split(' ').filter(Boolean));
  let overlap = 0;
  for (const t of tokensA) {
    if (tokensB.has(t)) overlap++;
  }
  const union = new Set([...tokensA, ...tokensB]).size;
  const tokenScore = union > 0 ? overlap / union : 0;

  return Math.max(charScore, tokenScore);
}

/**
 * Maps source columns to template columns using normalized header matching.
 * Exact matches are assigned first, then fuzzy matches. No two sources may share a target.
 */
export function mapColumns(source: Column[], template: Column[]): Mapping[] {
  const usedTargets = new Set<number>();
  const result: Mapping[] = source.map((s) => ({
    source: s.index,
    target: null,
    confidence: 'none',
  }));

  const normSources = source.map((s) => normalizeHeader(s.header));
  const normTemplates = template.map((t) => normalizeHeader(t.header));

  // Pass 1: Exact matches
  for (let i = 0; i < source.length; i++) {
    const sNorm = normSources[i];
    if (!sNorm) continue;

    for (let j = 0; j < template.length; j++) {
      const tCol = template[j];
      if (usedTargets.has(tCol.index)) continue;
      if (sNorm === normTemplates[j]) {
        result[i] = { source: source[i].index, target: tCol.index, confidence: 'exact' };
        usedTargets.add(tCol.index);
        break;
      }
    }
  }

  // Pass 2: Fuzzy matches for remaining sources
  const FUZZY_THRESHOLD = 0.6;
  for (let i = 0; i < source.length; i++) {
    if (result[i].target !== null) continue;
    const sNorm = normSources[i];
    if (!sNorm) continue;

    let bestTarget: number | null = null;
    let bestScore = FUZZY_THRESHOLD;

    for (let j = 0; j < template.length; j++) {
      const tCol = template[j];
      if (usedTargets.has(tCol.index)) continue;
      const score = similarity(sNorm, normTemplates[j]);
      if (score >= bestScore) {
        bestScore = score;
        bestTarget = tCol.index;
      }
    }

    if (bestTarget !== null) {
      result[i] = { source: source[i].index, target: bestTarget, confidence: 'fuzzy' };
      usedTargets.add(bestTarget);
    }
  }

  return result;
}
