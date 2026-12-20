#!/usr/bin/env node
import { readFileSync, writeFileSync, appendFileSync, existsSync } from 'node:fs';
import { buildFrame, sgSearch, type FrameRow, type SgMatch } from './sourcegraph.js';
import { scanRepo, type RepoResult } from './scan-repo.js';
import { agreement, heldOut } from './split.js';

const USAGE = `m365-census <command>
  frame  --query <q> [--query <q>...] --out frame.json     search Sourcegraph, one row per repo@commit
  split  --frame frame.json --seed <s> --n 20 --out split.json
  scan   --frame frame.json [--only split.json:heldOut|dev] --out results.jsonl [--concurrency 4] [--cache dir]
  agree  --labels labels.json --results results.jsonl      held-out agreement (labels: {repo: verdict})
  tally  --results results.jsonl [--only split.json:dev]`;

function args(argv: string[]) {
  const o: Record<string, string[]> = {};
  for (let i = 0; i < argv.length; i++) {
    const k = argv[i]!;
    if (k.startsWith('--')) (o[k.slice(2)] ??= []).push(argv[++i] ?? '');
  }
  return o;
}
const one = (a: Record<string, string[]>, k: string, d?: string) => {
  const v = a[k]?.[0] ?? d;
  if (v === undefined) throw new Error(`missing --${k}\n${USAGE}`);
  return v;
};

function only(a: Record<string, string[]>): Set<string> | undefined {
  if (!a.only) return undefined;
  const spec = one(a, 'only');
  const cut = spec.lastIndexOf(':');
  const file = spec.slice(0, cut);
  const part = spec.slice(cut + 1);
  const s = JSON.parse(readFileSync(file, 'utf8')) as Record<string, { repo: string }[] | undefined>;
  const rows = s[part];
  if (!rows) throw new Error(`no "${part}" in ${file}`);
  return new Set(rows.map((r) => r.repo));
}

function readResults(p: string): RepoResult[] {
  return readFileSync(p, 'utf8').split('\n').filter(Boolean).map((l) => JSON.parse(l) as RepoResult);
}

async function main() {
  const [cmd, ...rest] = process.argv.slice(2);
  const a = args(rest);
  if (cmd === 'frame') {
    const byQuery: Record<string, SgMatch[]> = {};
    for (const q of a.query ?? []) {
      byQuery[q] = await sgSearch(q);
      console.error(`${byQuery[q].length} matches  ${q}`);
    }
    const frame = buildFrame(byQuery);
    writeFileSync(one(a, 'out'), JSON.stringify(frame, null, 1));
    console.log(`${frame.length} repos`);
  } else if (cmd === 'split') {
    const frame = JSON.parse(readFileSync(one(a, 'frame'), 'utf8')) as FrameRow[];
    const s = heldOut(frame, one(a, 'seed'), Number(one(a, 'n', '20')));
    writeFileSync(one(a, 'out'), JSON.stringify({ seed: one(a, 'seed'), ...s }, null, 1));
    console.log(`heldOut ${s.heldOut.length}, dev ${s.dev.length}`);
  } else if (cmd === 'scan') {
    const keep = only(a);
    const out = one(a, 'out');
    const done = new Set(existsSync(out) ? readResults(out).filter((r) => r.verdict !== 'error').map((r) => r.repo) : []);
    const todo = (JSON.parse(readFileSync(one(a, 'frame'), 'utf8')) as FrameRow[]).filter((r) => (!keep || keep.has(r.repo)) && !done.has(r.repo));
    let next = 0;
    const worker = async () => {
      while (next < todo.length) {
        const r = todo[next++]!;
        const res = await scanRepo(r.repo, r.commit, { cacheDir: a.cache?.[0] });
        appendFileSync(out, JSON.stringify(res) + '\n');
        console.error(`${res.verdict.padEnd(18)} ${r.repo}${res.error ? '  ' + res.error : ''}`);
      }
    };
    await Promise.all(Array.from({ length: Number(one(a, 'concurrency', '4')) }, worker));
  } else if (cmd === 'agree') {
    const labels = JSON.parse(readFileSync(one(a, 'labels'), 'utf8')) as Record<string, string>;
    const pred = Object.fromEntries(readResults(one(a, 'results')).map((r) => [r.repo, r.verdict]));
    console.log(JSON.stringify(agreement(labels, pred), null, 1));
  } else if (cmd === 'tally') {
    const keep = only(a);
    const latest = new Map<string, RepoResult>();
    for (const r of readResults(one(a, 'results'))) if (!keep || keep.has(r.repo)) latest.set(r.repo, r);
    const t: Record<string, number> = {};
    for (const r of latest.values()) t[r.verdict] = (t[r.verdict] ?? 0) + 1;
    console.log(JSON.stringify({ repos: latest.size, verdicts: t }, null, 1));
  } else {
    console.log(USAGE);
    process.exitCode = cmd ? 1 : 0;
  }
}

main().catch((e) => {
  console.error((e as Error).message);
  process.exit(1);
});
