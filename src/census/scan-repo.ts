import { isScannable, scanFile, type Signal } from '../doctor/rules.js';
import { classify } from '../doctor/classify.js';
import { MAX_FILE, SKIP_DIRS } from '../doctor/scan.js';
import type { Diagnosis } from '../doctor/classify.js';
import { eachTarGzFile } from './tar.js';
import { createReadStream, createWriteStream, existsSync, mkdirSync, renameSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { createGunzip, createGzip } from 'node:zlib';
import { createInterface } from 'node:readline';
import { once } from 'node:events';
import type { SourceFile } from '../doctor/rules.js';

/** Download cap; the stream is never buffered whole, this only bounds time and bandwidth. */
export const MAX_TARBALL = 1024 * 1024 * 1024;

export interface RepoResult {
  repo: string;
  commit: string;
  verdict: Diagnosis['verdict'] | 'error';
  paths: Diagnosis['paths'];
  stacks: Diagnosis['stacks'];
  confidence?: Diagnosis['confidence'];
  filesScanned: number;
  /** rule ids with file:line, no evidence text (census output stays free of config values). */
  signals: string[];
  error?: string;
}

export function wantFile(path: string, size: number): boolean {
  if (size > MAX_FILE) return false;
  if (path.split('/').slice(0, -1).some((d) => SKIP_DIRS.has(d))) return false;
  return isScannable(path);
}

/**
 * What the local cache keeps: wider than wantFile (it ignores SKIP_DIRS other than dependency folders and keeps
 * manifests) so a rule or skip-list change can be re-scored from the cache without downloading again.
 */
const CACHE_VERSION = 'c1';
const CACHE_SKIP = new Set(['node_modules', 'vendor', '.git']);
const MANIFEST_NAME = /(^|\/)(package\.json|composer\.json)$/;
export function cacheFile(path: string, size: number): boolean {
  if (size > MAX_FILE) return false;
  if (path.split('/').slice(0, -1).some((d) => CACHE_SKIP.has(d))) return false;
  return isScannable(path) || MANIFEST_NAME.test(path);
}

async function* readCache(file: string): AsyncGenerator<SourceFile> {
  const rl = createInterface({ input: createReadStream(file).pipe(createGunzip()), crlfDelay: Infinity });
  for await (const line of rl) if (line) yield JSON.parse(line) as SourceFile;
}

export interface ScanRepoOptions {
  fetchImpl?: typeof fetch;
  /** Folder for <owner>__<repo>@<commit>.jsonl.gz caches of the files the doctor may read. */
  cacheDir?: string;
}

/** Diagnoses <repo>@<commit> with the doctor engine: from the cache, or streamed from codeload (size-capped). */
export async function scanRepo(repo: string, commit: string, opts: ScanRepoOptions = {}): Promise<RepoResult> {
  const fetchImpl = opts.fetchImpl ?? fetch;
  const base = { repo, commit, paths: [], stacks: [], filesScanned: 0, signals: [] };
  try {
    if (!/^[\w.-]+\/[\w.-]+$/.test(repo) || repo.split('/').some((p) => /^\.+$/.test(p)) || !/^[0-9a-f]{40}$/.test(commit)) throw new Error('bad repo or commit');
    const signals: Signal[] = [];
    let filesScanned = 0;
    const onFile = (f: SourceFile) => {
      if (!wantFile(f.path, 0)) return; // size was already capped while reading the archive
      filesScanned++;
      signals.push(...scanFile(f));
    };
    const cached = opts.cacheDir ? join(opts.cacheDir, `${repo.replace('/', '__')}@${commit}.${CACHE_VERSION}.jsonl.gz`) : undefined;
    if (cached && existsSync(cached)) {
      for await (const f of readCache(cached)) onFile(f);
      return finish(signals, filesScanned);
    }
    const res = await fetchImpl(`https://codeload.github.com/${repo}/tar.gz/${commit}`, { signal: AbortSignal.timeout(600_000) });
    if (!res.ok || !res.body) throw new Error(`codeload ${res.status}`);
    const body = res.body as unknown as AsyncIterable<Uint8Array>;
    async function* capped() {
      let total = 0;
      for await (const c of body) {
        total += c.length;
        if (total > MAX_TARBALL) throw new Error('tarball over size cap');
        yield c;
      }
    }
    if (!cached) {
      await eachTarGzFile(capped(), { want: wantFile }, onFile);
      return finish(signals, filesScanned);
    }
    mkdirSync(opts.cacheDir!, { recursive: true });
    const tmp = `${cached}.${process.pid}.tmp`;
    const gz = createGzip();
    const sink = gz.pipe(createWriteStream(tmp, { mode: 0o600 }));
    try {
      await eachTarGzFile(capped(), { want: cacheFile }, (f) => {
        gz.write(JSON.stringify(f) + '\n');
        onFile(f);
      });
      gz.end();
      await once(sink, 'finish');
      renameSync(tmp, cached);
    } catch (e) {
      gz.destroy();
      rmSync(tmp, { force: true });
      throw e;
    }
    return finish(signals, filesScanned);
  } catch (e) {
    return { ...base, verdict: 'error', error: (e as Error).message };
  }

  function finish(signals: Signal[], filesScanned: number): RepoResult {
    const d = classify(signals);
    return {
      ...base,
      verdict: d.verdict,
      paths: d.paths,
      stacks: d.stacks,
      confidence: d.confidence,
      filesScanned,
      signals: d.signals.filter((s) => s.kind !== 'smtp-context').map((s) => `${s.rule}@${s.file}:${s.line}`),
    };
  }
}
