import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { gzipSync } from 'node:zlib';
import { afterAll, describe, expect, it } from 'vitest';
import { readTarGz, readTarGzStream } from '../src/census/tar.js';
import { scanRepo, wantFile } from '../src/census/scan-repo.js';
import { agreement, heldOut } from '../src/census/split.js';
import { buildFrame, parseEventStream } from '../src/census/sourcegraph.js';
import { diagnoseFiles } from '../src/doctor/scan.js';

const root = mkdtempSync(join(tmpdir(), 'm365-census-'));
afterAll(() => rmSync(root, { recursive: true, force: true }));

const built = new Map<string, Buffer>();
function tarball(format: 'gnu' | 'pax'): Buffer {
  const hit = built.get(format);
  if (hit) return hit;
  const top = join(root, format, 'shop-abc123');
  const deep = join(top, 'a'.repeat(60), 'b'.repeat(60));
  mkdirSync(deep, { recursive: true });
  mkdirSync(join(top, 'vendor', 'phpmailer'), { recursive: true });
  writeFileSync(join(deep, 'mail.php'), "<?php\n$mail = new PHPMailer(true);\n$mail->Host = 'smtp.office365.com';\n$mail->Password = getenv('P');\n");
  writeFileSync(join(top, 'vendor', 'phpmailer', 'x.php'), "<?php $m->setOAuth($p); // smtp.office365.com\n");
  writeFileSync(join(top, 'README.md'), 'smtp.office365.com\n');
  symlinkSync('/etc/passwd', join(top, 'link.php'));
  const out = join(root, `${format}.tar.gz`);
  execFileSync('tar', ['--format', format, '-czf', out, '-C', join(root, format), 'shop-abc123']);
  built.set(format, readFileSync(out));
  return built.get(format)!;
}

describe('readTarGz', () => {
  for (const format of ['gnu', 'pax'] as const) {
    it(`reads long paths (${format}), strips the top folder, skips symlinks and vendor`, () => {
      const files = readTarGz(tarball(format), { want: wantFile });
      expect(files.map((f) => f.path)).toEqual([`${'a'.repeat(60)}/${'b'.repeat(60)}/mail.php`]);
      expect(diagnoseFiles(files).verdict).toBe('basic-auth');
    });
  }
  for (const format of ['gnu', 'pax'] as const) {
    it(`streaming reader returns the same files (${format}) from 7-byte chunks`, async () => {
      const gz = tarball(format);
      async function* chunks() {
        for (let i = 0; i < gz.length; i += 7) yield gz.subarray(i, i + 7);
      }
      const streamed = await readTarGzStream(chunks(), { want: wantFile });
      expect(streamed).toEqual(readTarGz(gz, { want: wantFile }));
      expect(streamed).toHaveLength(1);
    });
  }
  it('rejects (does not crash the process) when the source fails mid-stream', async () => {
    const gz = tarball('pax');
    async function* failing() {
      yield gz.subarray(0, 100);
      throw new Error('tarball over size cap');
    }
    await expect(readTarGzStream(failing(), { want: wantFile })).rejects.toThrow(/size cap/);
  });
  it('rejects a corrupt header instead of guessing', () => {
    const tar = Buffer.alloc(1024);
    tar.write('x.php', 0);
    tar.write('zzzzzzzzzzz', 124);
    expect(() => readTarGz(gzipSync(tar), { want: () => true })).toThrow(/bad tar number/);
  });
});

describe('split and agreement', () => {
  const rows = Array.from({ length: 50 }, (_, i) => ({ repo: `o/r${i}` }));
  it('is deterministic per seed and disjoint', () => {
    const a = heldOut(rows, 's1', 20);
    const b = heldOut(rows, 's1', 20);
    const c = heldOut(rows, 's2', 20);
    expect(a.heldOut).toEqual(b.heldOut);
    expect(a.heldOut).not.toEqual(c.heldOut);
    expect(a.heldOut.length + a.dev.length).toBe(50);
    expect(a.heldOut.some((r) => a.dev.includes(r))).toBe(false);
  });
  it('counts agreement and a confusion table', () => {
    const r = agreement({ 'o/a': 'basic-auth', 'o/b': 'xoauth2', 'o/c': 'not-m365' }, { 'o/a': 'basic-auth', 'o/b': 'mixed' });
    expect(r).toMatchObject({ n: 2, agree: 1, disagreements: [{ repo: 'o/b', label: 'xoauth2', predicted: 'mixed' }] });
  });
});

describe('sourcegraph frame', () => {
  it('parses the event stream and merges matches per repo@commit', () => {
    const sha = 'a'.repeat(40);
    const text = `event: progress\ndata: {}\n\nevent: matches\ndata: [{"type":"content","repository":"github.com/o/r","commit":"${sha}","path":"a.php","repoStars":3},{"type":"content","repository":"gitlab.com/x/y","commit":"${sha}","path":"b"}]\n\nevent: matches\ndata: [{"type":"content","repository":"github.com/o/r","commit":"${sha}","path":"b.php"}]\n\nevent: done\ndata: {}\n`;
    const frame = buildFrame({ q1: parseEventStream(text) });
    expect(frame).toEqual([{ repo: 'o/r', commit: sha, stars: 3, hitFiles: ['a.php', 'b.php'], queries: ['q1'] }]);
  });
});

describe('scanRepo cache', () => {
  it('second scan reads the cache and never fetches; result is identical', async () => {
    const gz = tarball('pax');
    let fetches = 0;
    const okFetch = (async () => {
      fetches++;
      return new Response(gz);
    }) as unknown as typeof fetch;
    const failFetch = (async () => {
      throw new Error('network used');
    }) as unknown as typeof fetch;
    const cacheDir = join(root, 'cache');
    const sha = 'b'.repeat(40);
    const first = await scanRepo('o/shop', sha, { fetchImpl: okFetch, cacheDir });
    const second = await scanRepo('o/shop', sha, { fetchImpl: failFetch, cacheDir });
    const uncached = await scanRepo('o/shop', sha, { fetchImpl: okFetch });
    expect(first.verdict).toBe('basic-auth');
    expect(second).toEqual(first);
    expect(uncached).toEqual(first);
    expect(fetches).toBe(2);
  });
  it('rejects odd repo names before any request', async () => {
    const r = await scanRepo('../etc', 'c'.repeat(40), { fetchImpl: (async () => new Response('')) as unknown as typeof fetch });
    expect(r).toMatchObject({ verdict: 'error', error: 'bad repo or commit' });
  });
});
