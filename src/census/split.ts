import { createHash } from 'node:crypto';

/** Deterministic held-out split: rank by sha256(seed + repo) and take the first n. Same seed, same split. */
export function heldOut<T extends { repo: string }>(rows: T[], seed: string, n: number): { heldOut: T[]; dev: T[] } {
  const key = (r: T) => createHash('sha256').update(`${seed}\n${r.repo}`).digest('hex');
  const ranked = [...rows].sort((a, b) => key(a).localeCompare(key(b)));
  const ids = new Set(ranked.slice(0, n).map((r) => r.repo));
  return { heldOut: rows.filter((r) => ids.has(r.repo)), dev: rows.filter((r) => !ids.has(r.repo)) };
}

export interface Agreement {
  n: number;
  agree: number;
  /** label -> predicted -> count */
  confusion: Record<string, Record<string, number>>;
  disagreements: { repo: string; label: string; predicted: string }[];
}

export function agreement(labels: Record<string, string>, predicted: Record<string, string>): Agreement {
  const confusion: Agreement['confusion'] = {};
  const disagreements: Agreement['disagreements'] = [];
  let n = 0;
  let agree = 0;
  for (const [repo, label] of Object.entries(labels)) {
    const p = predicted[repo];
    if (p === undefined) continue;
    n++;
    (confusion[label] ??= {})[p] = (confusion[label][p] ?? 0) + 1;
    if (p === label) agree++;
    else disagreements.push({ repo, label, predicted: p });
  }
  return { n, agree, confusion, disagreements };
}
