import { readdir, readFile, stat } from 'node:fs/promises';
import { join, relative, sep } from 'node:path';
import { classify, type Diagnosis } from './classify.js';
import { isScannable, scanFile, type Signal, type SourceFile } from './rules.js';

export const SKIP_DIRS = new Set(['node_modules', 'vendor', '.git', 'dist', 'build', '.next', '.nuxt', 'coverage', '__pycache__', '.venv', 'venv', 'bin', 'obj', 'storage', 'cache', '.cache', 'fixtures', '__fixtures__', 'testdata', 'l10n', 'locale', 'locales', 'i18n']);
export const MAX_FILE = 512 * 1024;

export interface ScanOptions {
  maxFiles?: number;
}

/** Walks a project directory (no symlinks, skips dependency/build folders) and yields scannable files. */
export async function* walk(root: string, opts: ScanOptions = {}): AsyncGenerator<SourceFile> {
  const max = opts.maxFiles ?? 20_000;
  let seen = 0;
  const stack = [root];
  while (stack.length) {
    const dir = stack.pop()!;
    let entries;
    try {
      entries = await readdir(dir, { withFileTypes: true });
    } catch {
      continue;
    }
    entries.sort((a, b) => a.name.localeCompare(b.name));
    for (const e of entries) {
      const full = join(dir, e.name);
      if (e.isDirectory()) {
        if (!SKIP_DIRS.has(e.name)) stack.push(full);
        continue;
      }
      if (!e.isFile()) continue;
      const rel = relative(root, full).split(sep).join('/');
      if (!isScannable(rel)) continue;
      const st = await stat(full);
      if (st.size > MAX_FILE) continue;
      if (++seen > max) return;
      yield { path: rel, content: await readFile(full, 'utf8') };
    }
  }
}

export function diagnoseFiles(files: Iterable<SourceFile>): Diagnosis {
  const signals: Signal[] = [];
  for (const f of files) signals.push(...scanFile(f));
  return classify(signals);
}

export async function diagnoseDir(root: string, opts: ScanOptions = {}): Promise<Diagnosis & { filesScanned: number }> {
  const signals: Signal[] = [];
  let n = 0;
  for await (const f of walk(root, opts)) {
    n++;
    signals.push(...scanFile(f));
  }
  return { ...classify(signals), filesScanned: n };
}
