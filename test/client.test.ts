import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import nock from 'nock';
import { connectWithToken } from '../src';

const HOST = 'contoso.sharepoint.com';
const digestBody = (value: string) => ({
  d: { GetContextWebInformation: { FormDigestValue: value } },
});
const spError = (message: string) => ({
  error: { code: '-1', message: { value: message } },
});

beforeEach(() => {
  nock.disableNetConnect();
  vi.spyOn(console, 'warn').mockImplementation(() => {});
});

afterEach(() => {
  nock.abortPendingRequests();
  nock.cleanAll();
  vi.restoreAllMocks();
});

describe('request isolation', () => {
  it('keeps ignore() when another request finishes first', async () => {
    const sp = connectWithToken(HOST, 'token');
    let release = () => {};
    const gate = new Promise<void>((resolve) => (release = resolve));
    nock(`https://${HOST}`)
      .get('/sites/a/_api/slow')
      .reply(async () => {
        await gate;
        return [500, spError('boom')];
      })
      .get('/sites/b/_api/fast')
      .reply(200, { ok: true });

    const ignored = sp.api('a', 'slow').ignore().get();
    await sp.api('b', 'fast').get();
    release();

    await expect(ignored).resolves.toBeNull();
  });

  it('does not apply ignore() to another request', async () => {
    const sp = connectWithToken(HOST, 'token');
    let release = () => {};
    const gate = new Promise<void>((resolve) => (release = resolve));
    nock(`https://${HOST}`)
      .get('/sites/a/_api/slow')
      .reply(async () => {
        await gate;
        return [200, { ok: true }];
      })
      .get('/sites/b/_api/fast')
      .reply(500, spError('boom'));

    const ignored = sp.api('a', 'slow').ignore().get();
    const strict = sp.api('b', 'fast').get();

    await expect(strict).rejects.toThrow('boom');
    release();
    await ignored;
  });

  it('runs a query built before another request completes', async () => {
    const sp = connectWithToken(HOST, 'token');
    nock(`https://${HOST}`)
      .get('/sites/b/_api/other')
      .reply(200, {})
      .get('/sites/a/_api/lists')
      .query({ $select: 'Id' })
      .reply(200, { ok: true });

    const query = sp.api('a', 'lists').select('Id');
    await sp.api('b', 'other').get();

    await expect(query.get()).resolves.toEqual({ ok: true });
  });

  it('does not leak headers from a request that was never run', async () => {
    const sp = connectWithToken(HOST, 'token');
    sp.api('a', 'lists').setHeaders({ 'X-Custom': 'leak' });
    let headers: Record<string, unknown> = {};
    nock(`https://${HOST}`)
      .get('/sites/a/_api/lists')
      .reply((request: Request) => {
        headers = Object.fromEntries(request.headers);
        return [200, {}];
      });

    await sp.api('a', 'lists').get();

    expect(headers['authorization']).toBe('Bearer token');
    expect(headers['x-custom']).toBeUndefined();
  });
});

describe('query string', () => {
  /** Runs a GET and returns the raw request path the server received. */
  async function receivedPath(
    build: (sp: ReturnType<typeof connectWithToken>) => { get(): Promise<any> }
  ) {
    let received = '';
    nock(`https://${HOST}`)
      .get(() => true)
      .reply((request: Request) => {
        received = request.url.replace(`https://${HOST}`, '');
        return [200, {}];
      });
    await build(connectWithToken(HOST, 'token')).get();
    return received;
  }

  it.each(['Title eq \'A&B\'', 'Title eq \'C#\'', 'Title eq \'a+b=50%\'', 'Title eq \'é\''])(
    'delivers the filter %s intact',
    async (filter) => {
      const path = await receivedPath((sp) =>
        sp.api('a', 'lists').filter(filter).top(5)
      );
      const params = new URL(path, `https://${HOST}`).searchParams;
      expect(Object.fromEntries(params)).toEqual({ $filter: filter, $top: '5' });
    }
  );

  it('keeps the literal $ in OData option names', async () => {
    const path = await receivedPath((sp) =>
      sp.api('a', 'lists').select(['Id', 'Title']).rawQuery({ 'a b': 1 })
    );
    expect(path).toBe('/sites/a/_api/lists?$select=Id%2CTitle&a%20b=1');
  });
});

describe('request digest', () => {
  it.each([
    ['site', HOST, '/sites/a'],
    ['admin', 'contoso-admin.sharepoint.com', ''],
  ])('is fetched from the target %s', async (kind, host, sitePath) => {
    const sp = connectWithToken(HOST, 'token');
    const scope = nock(`https://${host}`)
      .post(`${sitePath}/_api/contextinfo`)
      .reply(200, digestBody('digest'))
      .post(`${sitePath}/_api/items`, { Title: 'x' })
      .matchHeader('X-RequestDigest', 'digest')
      .reply(201, { ok: true });

    const request = kind === 'admin' ? sp.adminApi('items') : sp.api('a', 'items');

    await expect(request.post({ Title: 'x' })).resolves.toEqual({ ok: true });
    expect(scope.isDone()).toBe(true);
  });

  it('uses an overridden Authorization, but no other overrides', async () => {
    let digestHeaders: Record<string, string> = {};
    nock('https://contoso-admin.sharepoint.com')
      .post('/_api/contextinfo')
      .reply((request: Request) => {
        digestHeaders = Object.fromEntries(request.headers);
        return [200, digestBody('digest')];
      })
      .post('/_api/items')
      .matchHeader('Authorization', 'Bearer admin')
      .reply(200, { ok: true });

    await connectWithToken(HOST, 'token')
      .adminApi('items')
      .setHeaders({ authorization: 'Bearer admin', 'IF-MATCH': '*' })
      .post({});

    expect(digestHeaders['authorization']).toBe('Bearer admin');
    expect(digestHeaders['if-match']).toBeUndefined();
  });

  it('applies ignore() when the digest call fails', async () => {
    nock(`https://${HOST}`)
      .post(/contextinfo$/)
      .reply(403, spError('denied'));

    await expect(
      connectWithToken(HOST, 'token').api('a', 'items').ignore().post({})
    ).resolves.toBeNull();
  });
});

describe('URLs', () => {
  it.each([
    ['mysite', '/sites/mysite'],
    ['mysite/sub', '/sites/mysite/sub'],
    ['sites/mysite', '/sites/mysite'],
    ['/teams/eng/', '/teams/eng'],
    ['', ''],
    ['/', ''],
  ])('maps site %j to %j', async (site, sitePath) => {
    nock(`https://${HOST}`).get(`${sitePath}/_api/web`).reply(200, { ok: true });
    await expect(
      connectWithToken(HOST, 'token').api(site, 'web').get()
    ).resolves.toEqual({ ok: true });
  });

  it.each([
    [HOST, 'contoso-admin.sharepoint.com'],
    ['contoso.sharepoint.us', 'contoso-admin.sharepoint.us'],
  ])('maps %s to admin host %s', async (host, adminHost) => {
    nock(`https://${adminHost}`).get('/_api/web').reply(200, { ok: true });
    await expect(
      connectWithToken(host, 'token').adminApi('web').get()
    ).resolves.toEqual({ ok: true });
  });

  it('accepts an endpoint with a leading slash', async () => {
    nock(`https://${HOST}`).get('/sites/a/_api/web').reply(200, { ok: true });
    await expect(
      connectWithToken(HOST, 'token').api('a', '/web').get()
    ).resolves.toEqual({ ok: true });
  });
});

it('reports SharePoint error details', async () => {
  nock(`https://${HOST}`).get('/sites/a/_api/web').reply(404, spError('Not here'));
  await expect(connectWithToken(HOST, 'token').api('a', 'web').get()).rejects.toThrow(
    'Microsoft SharePoint API Error at: GET web (Status: 404) (Code: -1) - Not here'
  );
});

describe('setResponseType()', () => {
  const bytes = Buffer.from([0x50, 0x4b, 0x00, 0xff, 0xfe, 0x80]);
  const get = (type: any, body: any = bytes) => {
    nock(`https://${HOST}`).get('/sites/a/_api/file').reply(200, body);
    return connectWithToken(HOST, 'token').api('a', 'file').setResponseType(type).get();
  };

  it('returns binary data intact as a Buffer', async () => {
    const data = await get('arraybuffer');
    expect(Buffer.isBuffer(data)).toBe(true);
    expect(data.equals(bytes)).toBe(true);
  });

  it('returns a Node stream', async () => {
    const stream = await get('stream');
    expect(typeof stream.pipe).toBe('function');
    const chunks: Buffer[] = [];
    for await (const chunk of stream) chunks.push(Buffer.from(chunk));
    expect(Buffer.concat(chunks).equals(bytes)).toBe(true);
  });

  it('does not parse JSON for text', async () => {
    await expect(get('text', '{"a":1}')).resolves.toBe('{"a":1}');
  });

  it('parses JSON for json', async () => {
    await expect(get('json', '{"a":1}')).resolves.toEqual({ a: 1 });
  });

  it('does not affect the next request', async () => {
    await get('text', '{"a":1}');
    await expect(get(undefined, '{"a":1}')).resolves.toEqual({ a: 1 });
  });
});
