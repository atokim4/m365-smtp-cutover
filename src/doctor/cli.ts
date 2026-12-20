#!/usr/bin/env node
import { resolve } from 'node:path';
import { fixFor, HEADLINES, TIMELINE } from './fixes.js';
import { diagnoseDir } from './scan.js';

const USAGE = `m365-doctor [dir] [--json]

Scans a project (PHP/Laravel/Symfony/WordPress, Node, Python/Django, .NET) for how it sends mail
through Microsoft 365 and prints the fix. Reads files only; nothing is sent anywhere.
Exit code: 2 = password (Basic) SMTP login to Microsoft 365 found, 0 = otherwise, 1 = error.`;

async function main(argv: string[]): Promise<number> {
  if (argv.includes('-h') || argv.includes('--help')) {
    console.log(USAGE);
    return 0;
  }
  const json = argv.includes('--json');
  const dir = resolve(argv.find((a) => !a.startsWith('-')) ?? '.');
  const d = await diagnoseDir(dir);
  const atRisk = d.verdict === 'basic-auth' || d.verdict === 'mixed';
  if (json) {
    console.log(JSON.stringify({ dir, ...d, headline: HEADLINES[d.verdict], fix: fixFor(d) }, null, 2));
    return atRisk ? 2 : 0;
  }
  const out: string[] = [];
  out.push(`m365-doctor: ${dir} (${d.filesScanned} ${d.filesScanned === 1 ? "file" : "files"} scanned)`);
  out.push('');
  out.push(`Verdict: ${d.verdict.toUpperCase()}${d.paths.length > 1 ? `  (paths found: ${d.paths.join(', ')})` : ''}  confidence: ${d.confidence}`);
  out.push(HEADLINES[d.verdict]);
  if (d.stacks.length) out.push(`Stack: ${d.stacks.join(', ')}`);
  const shown = d.signals.filter((s) => s.kind !== 'smtp-context').slice(0, 25);
  if (shown.length) {
    out.push('', 'Evidence:');
    for (const s of shown) out.push(`  ${s.file}:${s.line}  [${s.kind}] ${s.evidence}`);
  }
  if (atRisk || d.verdict === 'm365-unknown-auth') out.push('', TIMELINE);
  const fix = fixFor(d);
  if (fix.length) {
    out.push('', 'Fix:');
    for (const f of fix) out.push(`  ${f}`);
  }
  console.log(out.join('\n'));
  return atRisk ? 2 : 0;
}

main(process.argv.slice(2)).then(
  (code) => process.exit(code),
  (e: unknown) => {
    console.error(`m365-doctor: ${e instanceof Error ? e.message : String(e)}`);
    process.exit(1);
  },
);
