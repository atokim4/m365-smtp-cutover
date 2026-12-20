import { createGunzip, gunzipSync } from 'node:zlib';
import { pipeline, Readable } from 'node:stream';
import type { SourceFile } from '../doctor/rules.js';

export interface TarEntryFilter {
  /** Called with the path inside the archive (top folder stripped); return false to skip the body. */
  want(path: string, size: number): boolean;
}

const BLOCK = 512;

function field(buf: Buffer, off: number, len: number): string {
  const s = buf.subarray(off, off + len);
  const nul = s.indexOf(0);
  return s.subarray(0, nul === -1 ? len : nul).toString('utf8');
}

function octal(buf: Buffer, off: number, len: number): number {
  const s = field(buf, off, len).trim();
  if (!s) return 0;
  if (!/^[0-7]+$/.test(s)) throw new Error(`bad tar number field: ${JSON.stringify(s)}`);
  return parseInt(s, 8);
}

function paxPath(body: Buffer): string | undefined {
  // records: "<len> key=value\n"
  let i = 0;
  let path: string | undefined;
  while (i < body.length) {
    const sp = body.indexOf(0x20, i);
    if (sp === -1) break;
    const len = parseInt(body.subarray(i, sp).toString('ascii'), 10);
    if (!Number.isFinite(len) || len <= 0) break;
    const rec = body.subarray(sp + 1, i + len - 1).toString('utf8');
    const eq = rec.indexOf('=');
    if (eq > 0 && rec.slice(0, eq) === 'path') path = rec.slice(eq + 1);
    i += len;
  }
  return path;
}

/** Drops the first path segment (codeload puts everything under "<repo>-<sha>/"). */
function stripTop(p: string): string {
  const i = p.indexOf('/');
  return i === -1 ? '' : p.slice(i + 1);
}

/**
 * Reads regular files out of a .tar.gz held in memory. Nothing touches the disk, so a hostile archive
 * cannot write outside a folder, plant symlinks or run anything. Handles ustar, GNU long names (L) and pax (x/g).
 */
export function readTarGz(gz: Buffer, filter: TarEntryFilter): SourceFile[] {
  const tar = gunzipSync(gz, { maxOutputLength: 512 * 1024 * 1024 });
  const out: SourceFile[] = [];
  let off = 0;
  let longName: string | undefined;
  let paxName: string | undefined;
  while (off + BLOCK <= tar.length) {
    const h = tar.subarray(off, off + BLOCK);
    if (h.every((b) => b === 0)) break;
    const size = octal(h, 124, 12);
    const type = String.fromCharCode(h[156] || 0x30);
    const body = tar.subarray(off + BLOCK, off + BLOCK + size);
    off += BLOCK + Math.ceil(size / BLOCK) * BLOCK;
    if (type === 'L') {
      longName = field(body, 0, body.length);
      continue;
    }
    if (type === 'x') {
      paxName = paxPath(body);
      continue;
    }
    if (type === 'g') continue;
    const prefix = field(h, 345, 155);
    const name = longName ?? paxName ?? (prefix ? `${prefix}/${field(h, 0, 100)}` : field(h, 0, 100));
    longName = paxName = undefined;
    if (type !== '0' && type !== '\0') continue; // regular files only
    const path = stripTop(name);
    if (!path || path.split('/').includes('..')) continue;
    if (!filter.want(path, size)) continue;
    out.push({ path, content: body.toString('utf8') });
  }
  return out;
}

/** Byte reader over an async stream that can take or skip exact lengths without buffering skipped data. */
class Pull {
  private buf: Buffer = Buffer.alloc(0);
  private done = false;
  constructor(private readonly it: AsyncIterator<Buffer>) {}
  private async fill(n: number): Promise<boolean> {
    while (this.buf.length < n && !this.done) {
      const r = await this.it.next();
      if (r.done) this.done = true;
      else this.buf = this.buf.length ? Buffer.concat([this.buf, r.value]) : r.value;
    }
    return this.buf.length >= n;
  }
  async take(n: number): Promise<Buffer | undefined> {
    if (!(await this.fill(n))) return undefined;
    const out = this.buf.subarray(0, n);
    this.buf = this.buf.subarray(n);
    return out;
  }
  async skip(n: number): Promise<void> {
    while (n > 0) {
      if (!this.buf.length && !(await this.fill(1))) return;
      const k = Math.min(n, this.buf.length);
      this.buf = this.buf.subarray(k);
      n -= k;
    }
  }
}

/**
 * Streaming version of readTarGz: the archive is never held in memory, only the bodies of wanted files
 * (each under the caller's size limit). Same safety rules: regular files only, no "..", nothing written to disk.
 */
export async function readTarGzStream(source: AsyncIterable<Uint8Array>, filter: TarEntryFilter): Promise<SourceFile[]> {
  const out: SourceFile[] = [];
  await eachTarGzFile(source, filter, (f) => void out.push(f));
  return out;
}

/** Calls onFile for every wanted regular file as it streams past; nothing is retained after the callback. */
export async function eachTarGzFile(source: AsyncIterable<Uint8Array>, filter: TarEntryFilter, onFile: (f: SourceFile) => void): Promise<void> {
  const gunzip = createGunzip();
  // pipeline (unlike pipe) forwards a source error into gunzip, so the iterator below rejects instead of crashing.
  pipeline(Readable.from(source), gunzip, () => {});
  const pull = new Pull(gunzip[Symbol.asyncIterator]() as AsyncIterator<Buffer>);
  let longName: string | undefined;
  let paxName: string | undefined;
  try {
    for (;;) {
      const h = await pull.take(BLOCK);
      if (!h || h.every((b) => b === 0)) break;
      const size = octal(h, 124, 12);
      const padded = Math.ceil(size / BLOCK) * BLOCK;
      const type = String.fromCharCode(h[156] || 0x30);
      if (type === 'L' || type === 'x') {
        const body = (await pull.take(padded))?.subarray(0, size);
        if (!body) break;
        if (type === 'L') longName = field(body, 0, body.length);
        else paxName = paxPath(body);
        continue;
      }
      const prefix = field(h, 345, 155);
      const name = longName ?? paxName ?? (prefix ? `${prefix}/${field(h, 0, 100)}` : field(h, 0, 100));
      longName = paxName = undefined;
      const path = stripTop(name);
      const regular = type === '0' || type === '\0';
      if (regular && path && !path.split('/').includes('..') && filter.want(path, size)) {
        const body = await pull.take(padded);
        if (!body) break;
        onFile({ path, content: body.subarray(0, size).toString('utf8') });
      } else await pull.skip(padded);
    }
  } finally {
    gunzip.destroy();
  }
}
