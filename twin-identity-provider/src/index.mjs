// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { ManagedIdentityCredential } from '@azure/identity';
import { createRemoteJWKSet, jwtVerify } from 'jose';
import { readFileSync } from 'node:fs';
import { createApp, entraAudiences, log } from './app.mjs';

function required(name) {
  const value = process.env[name];
  if (!value) throw new Error(`Missing ${name}`);
  return value;
}
const tenantId = required('TWIN_IDP_TENANT_ID');
const audience = required('TWIN_IDP_AUDIENCE');
const providerId = required('TWIN_IDP_PROVIDER_ID');
const serviceClientId = required('TWIN_IDP_SERVICE_CLIENT_ID');
const legacyBotAppId = process.env.TWIN_IDP_BOT_APP_ID;
const allowedCallerOid = required('TWIN_IDP_CALLER_OID');
const { deploymentId } = JSON.parse(readFileSync(new URL('../deploy-marker.json', import.meta.url), 'utf8'));
const jwks = createRemoteJWKSet(new URL(`https://login.microsoftonline.com/${tenantId}/discovery/v2.0/keys`));
const verifyCaller = async (token) => {
  const { payload } = await jwtVerify(token, jwks, {
    issuer: `https://login.microsoftonline.com/${tenantId}/v2.0`,
    audience: entraAudiences(audience),
    algorithms: ['RS256'],
    requiredClaims: ['exp', 'iat', 'oid', 'tid'],
  });
  if (payload.tid !== tenantId) throw new Error('Wrong tenant');
  return payload;
};
const credentials = new Map();
const app = createApp({
  providerId, serviceClientId, tenantId, audience, legacyBotAppId, allowedCallerOid, deploymentId,
  strictAppClaims: true,
  verifyCaller,
  getToken: (botAppId, scope) => {
    let credential = credentials.get(botAppId);
    if (!credential) {
      if (credentials.size >= 1000) credentials.delete(credentials.keys().next().value);
      credential = new ManagedIdentityCredential({ clientId: botAppId });
      credentials.set(botAppId, credential);
    }
    return credential.getToken(scope, { abortSignal: AbortSignal.timeout(20000) });
  },
});
const port = Number(process.env.PORT || 8080);
app.listen(port, '0.0.0.0', () => log.info('boot', {
  deploymentId, providerId, allowedCallerOid, audience, port, authValidator: 'jose',
}));
