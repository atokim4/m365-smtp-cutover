/** Minimal client for Sourcegraph's public streaming search (no token needed for public code). */

export interface SgMatch {
  type: string;
  repository: string;
  commit?: string;
  path?: string;
  repoStars?: number;
  language?: string;
}

export async function sgSearch(query: string, opts: { timeoutMs?: number; fetchImpl?: typeof fetch } = {}): Promise<SgMatch[]> {
  const url = `https://sourcegraph.com/.api/search/stream?v=V3&q=${encodeURIComponent(query)}`;
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), opts.timeoutMs ?? 180_000);
  try {
    const res = await (opts.fetchImpl ?? fetch)(url, { headers: { Accept: 'text/event-stream' }, signal: ctrl.signal });
    if (!res.ok) throw new Error(`sourcegraph ${res.status}`);
    return parseEventStream(await res.text());
  } finally {
    clearTimeout(timer);
  }
}

export function parseEventStream(text: string): SgMatch[] {
  const out: SgMatch[] = [];
  for (const block of text.split(/\n\n/)) {
    const lines = block.split('\n');
    if (lines[0] !== 'event: matches') continue;
    const data = lines.filter((l) => l.startsWith('data: ')).map((l) => l.slice(6)).join('\n');
    for (const m of JSON.parse(data) as SgMatch[]) if (m.type === 'content' || m.type === 'path') out.push(m);
  }
  return out;
}

export interface FrameRow {
  repo: string; // owner/name on github.com
  commit: string;
  stars: number;
  hitFiles: string[];
  queries: string[];
}

/** Merges matches from several queries into one row per GitHub repo pinned at the indexed commit. */
export function buildFrame(byQuery: Record<string, SgMatch[]>): FrameRow[] {
  const rows = new Map<string, FrameRow>();
  for (const [q, ms] of Object.entries(byQuery)) {
    for (const m of ms) {
      if (!m.repository.startsWith('github.com/') || !m.commit) continue;
      const repo = m.repository.slice('github.com/'.length);
      const r = rows.get(repo) ?? { repo, commit: m.commit, stars: m.repoStars ?? 0, hitFiles: [], queries: [] };
      if (m.path && !r.hitFiles.includes(m.path)) r.hitFiles.push(m.path);
      if (!r.queries.includes(q)) r.queries.push(q);
      rows.set(repo, r);
    }
  }
  return [...rows.values()].sort((a, b) => a.repo.localeCompare(b.repo));
}
