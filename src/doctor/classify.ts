import type { Signal, Stack } from './rules.js';

export type Verdict =
  | 'basic-auth' // password login to smtp.office365.com: breaks with 535 5.7.139 when basic auth is off
  | 'mixed' // password login and a modern path both present (configurable, or half migrated)
  | 'xoauth2' // SMTP with OAuth tokens
  | 'graph' // Microsoft Graph sendMail
  | 'relay' // direct send / connector relay to *.mail.protection.outlook.com (no SMTP AUTH)
  | 'm365-unknown-auth' // M365 host found, no auth evidence either way
  | 'outlook-com' // consumer Outlook.com / Hotmail SMTP, different rules
  | 'not-m365';

export interface Diagnosis {
  verdict: Verdict;
  /** Every path the project shows evidence of. */
  paths: Verdict[];
  /** high = host and password in the same file; medium = spread over files. */
  confidence: 'high' | 'medium' | 'low';
  stacks: Stack[];
  signals: Signal[];
}

const MODERN_KEYWORD = /outlook\.office|office365|microsoft/i;

export function classify(signals: Signal[]): Diagnosis {
  const of = (k: Signal['kind']) => signals.filter((s) => s.kind === k);
  const hosts = of('m365-host');
  const relay = of('relay');
  const graph = of('graph-send');
  const outlookCom = of('outlook-com-host');
  const basic = of('basic-auth');
  const isM365 = hosts.length + relay.length + graph.length > 0;
  // XOAUTH2 evidence counts when the project talks to M365 (Gmail XOAUTH2 on its own does not).
  const xo = isM365 || outlookCom.length ? of('xoauth2') : of('xoauth2').filter((s) => MODERN_KEYWORD.test(s.evidence));

  const paths: Verdict[] = [];
  if (hosts.length && basic.length) paths.push('basic-auth');
  if ((hosts.length || outlookCom.length) && xo.length) paths.push('xoauth2');
  if (graph.length) paths.push('graph');
  if (relay.length) paths.push('relay');
  if (outlookCom.length) paths.push('outlook-com');

  let verdict: Verdict;
  if (hosts.length) {
    const modern = xo.length > 0 || graph.length > 0;
    verdict = basic.length ? (modern ? 'mixed' : 'basic-auth') : xo.length ? 'xoauth2' : graph.length ? 'graph' : relay.length ? 'relay' : 'm365-unknown-auth';
    if (!basic.length && !modern && !relay.length) paths.push('m365-unknown-auth');
  } else if (graph.length) verdict = 'graph';
  else if (relay.length) verdict = 'relay';
  else if (outlookCom.length) verdict = 'outlook-com';
  else verdict = 'not-m365';

  const hostFiles = new Set(hosts.map((s) => s.file));
  const confidence: Diagnosis['confidence'] =
    verdict === 'basic-auth' || verdict === 'mixed' ? (basic.some((b) => hostFiles.has(b.file)) ? 'high' : 'medium') : verdict === 'm365-unknown-auth' ? 'low' : verdict === 'not-m365' ? 'high' : 'high';

  const stacks = [...new Set(signals.filter((s) => s.stack && s.stack !== 'env').map((s) => s.stack!))];
  if (!stacks.length && signals.some((s) => s.stack === 'env')) stacks.push('env');
  const relevant = verdict === 'not-m365' ? [] : signals.filter((s) => s.kind !== 'smtp-context' || stacks.includes(s.stack!));
  return { verdict, paths: paths.length ? paths : [verdict], confidence, stacks, signals: relevant };
}
