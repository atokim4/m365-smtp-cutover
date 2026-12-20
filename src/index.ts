export { EntraTokenProvider, EntraTokenError, SMTP_SCOPE, GRAPH_SCOPE, type AccessToken, type EntraTokenProviderOptions } from './node/token-provider.js';
export { provisionCallback, m365SmtpOptions, type M365SmtpOptions, type ProvisionCallback } from './node/nodemailer.js';
export { GraphTransport, GraphSendError, SENDMAIL_LIMIT, LARGE_ATTACHMENT, type GraphTransportOptions } from './node/graph-transport.js';
export { classify, type Diagnosis, type Verdict } from './doctor/classify.js';
export { scanFile, redact, RULES, type Signal, type SourceFile, type Stack } from './doctor/rules.js';
export { diagnoseDir, diagnoseFiles, walk } from './doctor/scan.js';
export { fixFor, HEADLINES, TIMELINE } from './doctor/fixes.js';
