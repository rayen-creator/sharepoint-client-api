import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import nock from 'nock';
import { connectWithToken, MicrosoftSharePointWrapper } from '../src';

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

describe('responses', () => {
  const api = () => connectWithToken(HOST, 'token').api('a', 'items');
  const server = () => nock(`https://${HOST}`);
  const digest = () =>
    server().post('/sites/a/_api/contextinfo').reply(200, digestBody('digest'));

  it('returns an empty string for 204', async () => {
    digest();
    server().delete('/sites/a/_api/items').reply(204);
    await expect(api().delete()).resolves.toBe('');
  });

  it('returns text when the body is not JSON', async () => {
    server().get('/sites/a/_api/items').reply(200, 'plain');
    await expect(api().get()).resolves.toBe('plain');
  });

  it('reports the status of a non-JSON error', async () => {
    server().get('/sites/a/_api/items').reply(502, '<html>Bad gateway</html>');
    await expect(api().get()).rejects.toThrow('(Status: 502)');
  });

  it('reports the cause of a network failure', async () => {
    digest();
    server()
      .post('/sites/a/_api/items')
      .replyWithError(new Error('getaddrinfo ENOTFOUND'));
    await expect(api().post({})).rejects.toThrow('ENOTFOUND');
  });

  it('removes a default header overridden with null', async () => {
    let headers: Record<string, string> = {};
    server()
      .get('/sites/a/_api/items')
      .reply((request: Request) => {
        headers = Object.fromEntries(request.headers);
        return [200, {}];
      });
    await api().setHeaders({ Authorization: null }).get();
    expect(headers['authorization']).toBeUndefined();
  });

  it('asks for JSON when no Accept header is set', async () => {
    server()
      .get('/sites/a/_api/items')
      .matchHeader('Accept', /^application\/json/)
      .reply(200, { ok: true });
    const sp = new MicrosoftSharePointWrapper(HOST, { Authorization: 'Bearer t' });
    await expect(sp.api('a', 'items').get()).resolves.toEqual({ ok: true });
  });

  it('applies ignore() to an invalid header value', async () => {
    await expect(
      api().setHeaders({ 'X-T': '日本' }).ignore().get()
    ).resolves.toBeNull();
  });

  it('does not time out a slow response', async () => {
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
    try {
      let release = () => {};
      const gate = new Promise<void>((resolve) => (release = resolve));
      server()
        .get('/sites/a/_api/items')
        .reply(async () => {
          await gate;
          return [200, { ok: true }];
        });
      const result = api().get();
      result.catch(() => {});
      await vi.advanceTimersByTimeAsync(60_000);
      release();
      await expect(result).resolves.toEqual({ ok: true });
    } finally {
      vi.useRealTimers();
    }
  });

  it('lets setHeaders() replace a default whatever its case', async () => {
    server()
      .get('/sites/a/_api/items')
      .matchHeader('Accept', 'application/json;odata=nometadata')
      .reply(200, { ok: true });
    await expect(
      api().setHeaders({ accept: 'application/json;odata=nometadata' }).get()
    ).resolves.toEqual({ ok: true });
  });
});

describe('throttling', () => {
  const api = () => connectWithToken(HOST, 'token').api('a', 'items');
  const server = () => nock(`https://${HOST}`);
  const digest = () =>
    server().post('/sites/a/_api/contextinfo').reply(200, digestBody('digest'));

  it('waits for Retry-After, then retries', async () => {
    server()
      .get('/sites/a/_api/items')
      .reply(429, '', { 'Retry-After': '1' })
      .get('/sites/a/_api/items')
      .reply(200, { ok: true });
    const start = Date.now();
    await expect(api().get()).resolves.toEqual({ ok: true });
    expect(Date.now() - start).toBeGreaterThanOrEqual(950);
  });

  it('retries a POST with its body on 429', async () => {
    digest();
    server()
      .post('/sites/a/_api/items', { Title: 'x' })
      .reply(429)
      .post('/sites/a/_api/items', { Title: 'x' })
      .reply(201, { ok: true });
    await expect(api().post({ Title: 'x' })).resolves.toEqual({ ok: true });
  });

  const failures: [string, (s: nock.Interceptor) => unknown][] = [
    ['503', (s) => s.reply(503)],
    ['a network error', (s) => s.replyWithError('reset')],
  ];
  const writes = ['post', 'put', 'patch', 'delete'] as const;

  it.each(writes.flatMap((m) => failures.map(([name, fail]) => ({ m, name, fail }))))(
    'sends $m only once on $name',
    async ({ m, fail }) => {
      digest();
      let calls = 0;
      fail(
        server()
          .persist()
          .intercept('/sites/a/_api/items', m.toUpperCase(), () => {
            calls += 1;
            return true;
          })
      );
      await expect((m === 'delete' ? api().delete() : api()[m]({}))).rejects.toThrow();
      expect(calls).toBe(1);
    }
  );

  it.each(writes)('retries %s on 429', async (m) => {
    digest();
    server()
      .intercept('/sites/a/_api/items', m.toUpperCase())
      .reply(429)
      .intercept('/sites/a/_api/items', m.toUpperCase())
      .reply(200, { ok: true });
    await expect((m === 'delete' ? api().delete() : api()[m]({}))).resolves.toEqual({ ok: true });
  });

  it('retries the digest call on 503', async () => {
    server().post('/sites/a/_api/contextinfo').reply(503);
    digest();
    server().delete('/sites/a/_api/items').reply(204);
    await expect(api().delete()).resolves.toBe('');
  });

  it.each([
    ['503', (s: nock.Interceptor) => s.reply(503)],
    ['a network error', (s: nock.Interceptor) => s.replyWithError('reset')],
  ])('retries a GET on %s', async (_name, fail) => {
    fail(server().get('/sites/a/_api/items'));
    server().get('/sites/a/_api/items').reply(200, { ok: true });
    await expect(api().get()).resolves.toEqual({ ok: true });
  });

  it('gives up after 2 retries', async () => {
    const scope = server().get('/sites/a/_api/items').times(3).reply(429);
    await expect(api().get()).rejects.toThrow('(Status: 429)');
    expect(scope.isDone()).toBe(true);
  });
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

  it('returns an empty stream for 204', async () => {
    nock(`https://${HOST}`).get('/sites/a/_api/file').reply(204);
    const stream = await connectWithToken(HOST, 'token')
      .api('a', 'file')
      .setResponseType('stream')
      .get();
    for await (const _chunk of stream) throw new Error(`unexpected ${_chunk}`);
  });

  it('returns a Blob', async () => {
    const blob = await get('blob');
    expect(Buffer.from(await blob.arrayBuffer()).equals(bytes)).toBe(true);
  });

  it('still reports SharePoint errors for binary requests', async () => {
    nock(`https://${HOST}`).get('/sites/a/_api/file').reply(404, spError('No file'));
    await expect(
      connectWithToken(HOST, 'token')
        .api('a', 'file')
        .setResponseType('arraybuffer')
        .get()
    ).rejects.toThrow('No file');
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
