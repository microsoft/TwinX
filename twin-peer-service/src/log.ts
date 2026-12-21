// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

type LogFields = Record<string, unknown>;

const serviceVersion = process.env.npm_package_version ?? '0.1.0';
const buildSha = process.env.PEER_BUILD_SHA ?? 'unknown';
const deploymentId = process.env.PEER_DEPLOYMENT_ID ?? 'unknown';

export const serviceBuild = { serviceVersion, buildSha, deploymentId };

export function errorFields(error: unknown): LogFields {
  if (!(error instanceof Error)) {
    return { errorClass: 'UnknownError', errorMessage: String(error) };
  }
  return {
    errorClass: error.name,
    errorMessage: error.message,
    ...(error.stack ? { errorStack: error.stack.slice(0, 8_192) } : {}),
  };
}

function write(
  level: 'info' | 'warn' | 'error',
  component: string,
  event: string,
  fields: LogFields = {},
): void {
  const line = JSON.stringify({
    ts: new Date().toISOString(),
    level,
    component,
    event,
    serviceVersion,
    buildSha,
    deploymentId,
    ...fields,
  });
  (level === 'info' ? process.stdout : process.stderr).write(`${line}\n`);
}

export const peerLog = {
  info: (component: string, event: string, fields?: LogFields): void =>
    write('info', component, event, fields),
  warn: (component: string, event: string, fields?: LogFields): void =>
    write('warn', component, event, fields),
  error: (component: string, event: string, fields?: LogFields): void =>
    write('error', component, event, fields),
};
