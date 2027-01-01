import { inspect } from 'node:util';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import nock from 'nock';
import { connectWithSharePoint } from '../src';

const options = {
  siteHostname: 'contoso.sharepoint.com',
  tenantId: 'tenant',
  refreshToken: 'refresh',
  appCredentials: { clientId: 'id', clientSecret: 'top-secret' },
};

beforeEach(() => {
  nock.disableNetConnect();
  vi.spyOn(console, 'error').mockImplementation(() => {});
});

afterEach(() => {
  nock.cleanAll();
  vi.restoreAllMocks();
});

const tokenEndpoint = () =>
  nock('https://login.microsoftonline.com').post(
    '/tenant/oauth2/v2.0/token',
    (body) => {
      sentBody = body;
      return true;
    }
  );
let sentBody: Record<string, string> = {};

it('throws the Azure AD error without leaking the secret', async () => {
  tokenEndpoint().reply(400, {
    error: 'invalid_grant',
    error_description: 'AADSTS70008: The refresh token has expired.',
  });

  const error = await connectWithSharePoint(options).catch((e) => e);

  expect(error).toBeInstanceOf(Error);
  expect(error.message).toContain('AADSTS70008');
  expect(error.message).toContain('400');
  expect(inspect(error, { depth: null })).not.toContain('top-secret');
});

it('throws when the response has no access token', async () => {
  tokenEndpoint().reply(200, {});
  await expect(connectWithSharePoint(options)).rejects.toThrow(
    'Failed to obtain access token'
  );
});

it('defaults the scope to the configured host and uses the token', async () => {
  tokenEndpoint().reply(200, { access_token: 'abc' });
  nock('https://contoso.sharepoint.com')
    .get('/sites/a/_api/web')
    .matchHeader('Authorization', 'Bearer abc')
    .reply(200, { ok: true });

  const sp = await connectWithSharePoint(options);

  expect(sentBody.scope).toBe('https://contoso.sharepoint.com/.default');
  await expect(sp.api('a', 'web').get()).resolves.toEqual({ ok: true });
});

it('uses an explicit scope when given', async () => {
  tokenEndpoint().reply(200, { access_token: 'abc' });
  await connectWithSharePoint({ ...options, scope: 'custom' });
  expect(sentBody.scope).toBe('custom');
});

it('does not leak the secret on a network failure', async () => {
  tokenEndpoint().replyWithError(new Error('ECONNREFUSED'));
  const error = await connectWithSharePoint(options).catch((e) => e);
  expect(error.message).toContain('ECONNREFUSED');
  expect(inspect(error, { depth: null })).not.toContain('top-secret');
});
