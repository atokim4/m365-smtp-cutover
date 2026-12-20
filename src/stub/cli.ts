#!/usr/bin/env node
import { SAMPLE, sampleTenantOptions, startControl, startStubs } from './index.js';
import type { BasicAuthPolicy } from './tenant.js';

/** Runs the three stubs with the sample tenant and prints one JSON line with the endpoints. */
const policy = (process.argv.find((a) => a.startsWith('--basic-auth='))?.split('=')[1] ?? 'disabled-tenant') as BasicAuthPolicy;
const stubs = await startStubs(sampleTenantOptions({ basicAuth: policy }));
const control = await startControl(stubs);
process.stdout.write(
  JSON.stringify({
    ...SAMPLE,
    authorityHost: stubs.authorityHost,
    graphHost: stubs.graphHost,
    smtpHost: '127.0.0.1',
    smtpPort: stubs.smtpPort,
    control: control.url,
    tlsCert: stubs.tlsCert,
  }) + '\n',
);
const stop = async () => {
  await Promise.all([stubs.close(), control.close()]);
  process.exit(0);
};
process.on('SIGTERM', stop);
process.on('SIGINT', stop);
