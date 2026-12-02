import { describe, expect, it, vi } from 'vitest';
import { WriteOutcomeUnknownError } from '@chrischall/mcp-utils';
import { OutlookClient, DEFAULT_API_BASE, isCredentialFailure } from '../src/client.js';
import { stripBearer } from '../src/auth-fetchproxy.js';

/** A JWT whose `exp` is `secondsFromNow` out. Signature is irrelevant here. */
function jwt(secondsFromNow: number): string {
  const b64 = (o: unknown) =>
    Buffer.from(JSON.stringify(o)).toString('base64url');
  return `${b64({ alg: 'none' })}.${b64({ exp: Math.floor(Date.now() / 1000) + secondsFromNow })}.x`;
}

/**
 * Test env.
 *
 * Every client here gets an EXPLICIT env object, which means `tests/_setup.ts`
 * cannot protect it: the client reads the object it was handed, not
 * `process.env`. Without `OUTLOOK_TOKEN_CACHE: 'false'` the cache defaults to
 * ON and resolves to the developer's real `~/.office-outlook-mcp`, so one test
 * writes a token there and the next silently loads it instead of capturing.
 */
function env(overrides: Record<string, string> = {}): NodeJS.ProcessEnv {
  return { OUTLOOK_TOKEN_CACHE: 'false', ...overrides };
}

/**
 * The `Prefer` header of the nth request.
 *
 * Goes through `init.headers` deliberately. `new Headers(init)` does NOT throw
 * — it treats each own property of the RequestInit as a header, yielding
 * entries named `method`/`headers`/`signal` — so `.get('prefer')` returns null
 * for every call and a `toBeNull()` assertion passes for entirely the wrong
 * reason.
 */
function preferOf(mock: { mock: { calls: unknown[] } }, n: number): string | null {
  const call = mock.mock.calls[n] as [unknown, RequestInit] | undefined;
  if (!call) throw new Error(`no request at index ${n}`);
  return new Headers(call[1]?.headers).get('prefer');
}

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'content-type': 'application/json' },
  });
}

describe('credential configuration', () => {
  it('does not throw when nothing is configured, so the server can still boot', () => {
    expect(
      () => new OutlookClient({ env: env({ OUTLOOK_DISABLE_FETCHPROXY: '1' }) }),
    ).not.toThrow();
  });

  it('defers the config error to the first call, with an actionable hint', async () => {
    const c = new OutlookClient({ env: env({ OUTLOOK_DISABLE_FETCHPROXY: '1' }) });
    await expect(c.get('/me')).rejects.toThrow(/No Outlook credential is configured/);
    await expect(c.get('/me')).rejects.toMatchObject({
      hint: expect.stringContaining('OUTLOOK_ACCESS_TOKEN'),
    });
  });

  it('reports a non-secret token source', () => {
    expect(new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: 'x' }) }).tokenSource).toBe(
      'OUTLOOK_ACCESS_TOKEN',
    );
    expect(new OutlookClient({ env: env() }).tokenSource).toBe('browser capture');
  });

  it('uses the documented API base by default and honours an override', () => {
    expect(new OutlookClient({ env: env() }).apiBase).toBe(DEFAULT_API_BASE);
    expect(
      new OutlookClient({ env: env({ OUTLOOK_API_BASE: 'https://example.test/v9' }) }).apiBase,
    ).toBe('https://example.test/v9');
  });
});

describe('requests', () => {
  it('sends the captured token as a bearer and hits the given path', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ EmailAddress: 'a@b.c' }));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await expect(c.get('/me')).resolves.toMatchObject({ EmailAddress: 'a@b.c' });

    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(String(url)).toBe(`${DEFAULT_API_BASE}/me`);
    const headers = new Headers(init.headers);
    expect(headers.get('authorization')).toMatch(/^Bearer /);
  });

  it('asks for a plain-text body only when requested', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({}));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });

    await c.get('/me/messages/1');
    expect(preferOf(fetchImpl, 0)).toBeNull();

    await c.get('/me/messages/1', { text: true });
    expect(preferOf(fetchImpl, 1)).toBe('outlook.body-content-type="text"');
  });

  it('combines several Prefer values into one header', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({}));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await c.get('/me/events/1', { text: true, prefer: 'outlook.timezone="UTC"' });
    expect(preferOf(fetchImpl, 0)).toBe(
      'outlook.body-content-type="text", outlook.timezone="UTC"',
    );
  });

  it('POSTs a read-only query with a JSON body and Prefer header', async () => {
    // findmeetingtimes and getschedule are POSTs that change nothing; they
    // still need `outlook.timezone`, or every suggested slot comes back in UTC
    // (live 2026-10-08).
    const fetchImpl = vi.fn(async () => jsonResponse({ MeetingTimeSuggestions: [] }));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await c.post('/me/findmeetingtimes', { MaxCandidates: 1 }, {
      prefer: 'outlook.timezone="Eastern Standard Time"',
    });
    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(String(url)).toBe(`${DEFAULT_API_BASE}/me/findmeetingtimes`);
    expect(init.method).toBe('POST');
    expect(JSON.parse(String(init.body))).toEqual({ MaxCandidates: 1 });
    expect(preferOf(fetchImpl, 0)).toBe('outlook.timezone="Eastern Standard Time"');
  });

  it('treats a read-only POST that loses its connection as a plain failure, not an unknown write', async () => {
    // mcp-utils 3 turns a dropped/timed-out non-GET into WriteOutcomeUnknownError
    // ("the write may have happened"). findmeetingtimes/getschedule change
    // nothing, so they must stay safe to retry.
    const fetchImpl = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = await c.post('/me/findmeetingtimes', {}).catch((e: unknown) => e);
    expect(err).not.toBeInstanceOf(WriteOutcomeUnknownError);
    expect(String(err)).toMatch(/Could not reach Outlook at outlook\.office\.com/);
  });

  it('names the host and the cause of a request that never got a response, not a bare "fetch failed"', async () => {
    const cause = Object.assign(new Error('getaddrinfo ENOTFOUND outlook.office.com'), { code: 'ENOTFOUND' });
    const fetchImpl = vi.fn(async () => {
      throw new TypeError('fetch failed', { cause });
    });
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = await c.get('/me/messages', { query: { $top: 5 } }).catch((e: unknown) => e);
    expect(err).toMatchObject({
      kind: 'transport',
      message: expect.stringMatching(/^Could not reach Outlook at outlook\.office\.com \(ENOTFOUND: getaddrinfo/),
      hint: expect.stringMatching(/nslookup outlook\.office\.com/),
    });
    // The host only: never the path or query.
    expect((err as Error).message).not.toMatch(/messages|top/);
  });

  it('still reports a write whose connection fails as outcome-unknown, naming the host', async () => {
    const cause = Object.assign(new Error('read ECONNRESET'), { code: 'ECONNRESET' });
    const fetchImpl = vi.fn(async () => {
      throw new TypeError('fetch failed', { cause });
    });
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = await c.write('POST', '/me/sendmail', {}).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(WriteOutcomeUnknownError);
    expect((err as Error).message).toMatch(/Could not reach Outlook at outlook\.office\.com \(ECONNRESET/);
  });

  it('reports a write that loses its connection as outcome-unknown', async () => {
    const fetchImpl = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await expect(c.write('POST', '/me/sendmail', {})).rejects.toBeInstanceOf(
      WriteOutcomeUnknownError,
    );
  });

  // fleet-audit#1405: a gateway 5xx after the request was SENT does not say the
  // mail was not sent — Graph may have accepted it before the proxy failed — so
  // a resend could deliver it twice. mcp-utils 3.3.1 reports it as
  // outcome-unknown; 3.3.0 reported a hard failure that invited the resend.
  it.each([502, 503, 504])('reports a sendmail answered %i as outcome-unknown, not a failure', async (status) => {
    const fetchImpl = vi.fn(async () =>
      new Response(JSON.stringify({ error: { code: 'ServiceUnavailable', message: 'try later' } }), {
        status,
        headers: { 'content-type': 'application/json' },
      }),
    );
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = await c.write('POST', '/me/sendmail', {}).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it('still reports a sendmail Graph refused (4xx) as a plain failure', async () => {
    const fetchImpl = vi.fn(async () =>
      new Response(JSON.stringify({ error: { code: 'ErrorInvalidRecipients', message: 'bad address' } }), {
        status: 400,
        headers: { 'content-type': 'application/json' },
      }),
    );
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = await c.write('POST', '/me/sendmail', {}).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(Error);
    expect(err).not.toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it('refuses to follow a pagination link off the API origin', async () => {
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: (async () => jsonResponse({})) as unknown as typeof fetch,
    });
    await expect(c.getAbsolute('https://evil.example.com/steal')).rejects.toThrow(
      /Refusing to follow a link/,
    );
  });

  it('follows a same-origin pagination link', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ value: [] }));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await c.getAbsolute(`${DEFAULT_API_BASE}/me/messages?$skip=10`);
    // Exact URL: the link already carries the base path, so it must not be
    // appended to the base a second time (…/api/v2.0/api/v2.0/me/… → 404).
    expect(String((fetchImpl.mock.calls[0] as never[])[0])).toBe(
      `${DEFAULT_API_BASE}/me/messages?$skip=10`,
    );
  });

  it('refuses a same-origin link that leaves the API base path', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ value: [] }));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await expect(c.getAbsolute('https://outlook.office.com/owa/service.svc')).rejects.toThrow(
      /Refusing to follow a link/,
    );
    await expect(
      c.getAbsolute('https://outlook.office.com/api/v2.0evil/me/messages'),
    ).rejects.toThrow(/Refusing to follow a link/);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('builds the query string from the `query` option, skipping unset values', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ value: [] }));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await c.get('/me/messages', {
      query: { $top: 5, $skip: undefined, $search: '', $select: 'Id,Subject' },
    });
    // mcp-utils' buildQueryString percent-encodes keys too, so `$` goes out as
    // `%24` — OData servers decode it the same as a literal `$`.
    expect(String((fetchImpl.mock.calls[0] as never[])[0])).toBe(
      `${DEFAULT_API_BASE}/me/messages?%24top=5&%24select=Id%2CSubject`,
    );
  });

  it('carries Prefer options when following a link', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ value: [] }));
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(3600),
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    await c.getAbsolute(`${DEFAULT_API_BASE}/me/calendarview?$skip=50`, {
      prefer: 'outlook.timezone="UTC"',
    });
    expect(preferOf(fetchImpl, 0)).toBe('outlook.timezone="UTC"');
  });
});

describe('token lifecycle', () => {
  it('captures once and reuses the token across calls', async () => {
    const capture = vi.fn(async () => jwt(3600));
    const c = new OutlookClient({
      env: env(),
      captureToken: capture,
      fetchImpl: (async () => jsonResponse({})) as unknown as typeof fetch,
    });
    await c.get('/me');
    await c.get('/me');
    expect(capture).toHaveBeenCalledTimes(1);
  });

  it('derives expiry from the token rather than guessing', async () => {
    const c = new OutlookClient({
      env: env(),
      captureToken: async () => jwt(7200),
      fetchImpl: (async () => jsonResponse({})) as unknown as typeof fetch,
    });
    await c.get('/me');
    const left = (c.tokenExpiresAt() ?? 0) - Date.now();
    expect(left).toBeGreaterThan(7000_000);
    expect(left).toBeLessThan(7300_000);
  });

  it('falls back to a short TTL for an opaque, non-JWT token', async () => {
    const c = new OutlookClient({
      env: env({ OUTLOOK_ACCESS_TOKEN: 'opaque-not-a-jwt' }),
      fetchImpl: (async () => jsonResponse({})) as unknown as typeof fetch,
    });
    await c.get('/me');
    const left = (c.tokenExpiresAt() ?? 0) - Date.now();
    expect(left).toBeGreaterThan(0);
    expect(left).toBeLessThanOrEqual(10 * 60 * 1000);
  });

  it('never reaches for the browser to refresh a directly-supplied token', async () => {
    // Regression: a 401 used to send OUTLOOK_ACCESS_TOKEN users to the bridge,
    // which silently swaps the operator's chosen credential for whatever
    // account a tab is signed into — and hangs for the capture window on a
    // machine with no bridge at all.
    const capture = vi.fn(async () => jwt(3600));
    const c = new OutlookClient({
      env: env({ OUTLOOK_ACCESS_TOKEN: 'opaque-not-a-jwt' }),
      captureToken: capture,
      fetchImpl: (async () => jsonResponse({ error: 'nope' }, 401)) as unknown as typeof fetch,
    });
    await expect(c.get('/me')).rejects.toThrow();
    expect(capture).not.toHaveBeenCalled();
  });

  it('marks its credential errors so batch tools can stop on them, but not an ordinary HTTP error', async () => {
    const unconfigured = new OutlookClient({ env: env({ OUTLOOK_DISABLE_FETCHPROXY: '1' }) });
    expect(isCredentialFailure(await unconfigured.get('/me').catch((e: unknown) => e))).toBe(true);

    const rejected = new OutlookClient({
      env: env({ OUTLOOK_ACCESS_TOKEN: 'opaque-not-a-jwt' }),
      fetchImpl: (async () => jsonResponse({ error: 'nope' }, 401)) as unknown as typeof fetch,
    });
    expect(isCredentialFailure(await rejected.get('/me').catch((e: unknown) => e))).toBe(true);

    const missing = new OutlookClient({
      env: env({ OUTLOOK_ACCESS_TOKEN: 'opaque-not-a-jwt' }),
      fetchImpl: (async () => jsonResponse({ error: 'gone' }, 404)) as unknown as typeof fetch,
    });
    expect(isCredentialFailure(await missing.get('/me').catch((e: unknown) => e))).toBe(false);
  });
});

describe('stripBearer', () => {
  it('removes a Bearer prefix in any casing and trims', () => {
    expect(stripBearer('Bearer abc')).toBe('abc');
    expect(stripBearer('bearer  abc ')).toBe('abc');
    expect(stripBearer('  abc  ')).toBe('abc');
  });
});

/**
 * Attachment uploads. Mocked fetch only: the upload-session route and the
 * shape of its answer follow Microsoft's Graph v1.0 / Outlook REST beta
 * documentation and were not exercised live when this was written.
 */
describe('attachment upload sessions', () => {
  const token = (claims: Record<string, unknown>) =>
    `${Buffer.from('{"alg":"none"}').toString('base64url')}.${Buffer.from(JSON.stringify({ exp: Math.floor(Date.now() / 1000) + 3600, ...claims })).toString('base64url')}.x`;
  const UPLOAD = "https://outlook.office.com/api/v2.0/Users('u')/Messages('m')/AttachmentSessions('s')?authtoken=abc";

  it('opens a session on v2.0 when v2.0 knows the route', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ UploadUrl: UPLOAD, NextExpectedRanges: ['0-'] }, 201));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl });
    const r = await c.createAttachmentUploadSession('m 1', { AttachmentType: 'File', Name: 'a.zip', Size: 5_000_000 });
    expect(r).toEqual({ uploadUrl: UPLOAD, api: 'v2.0' });
    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe(`${DEFAULT_API_BASE}/me/messages/m%201/attachments/createUploadSession`);
    expect(JSON.parse(String(init.body))).toEqual({ AttachmentItem: { AttachmentType: 'File', Name: 'a.zip', Size: 5_000_000 } });
  });

  it('falls back to the beta API when v2.0 does not know the route', async () => {
    const fetchImpl = vi
      .fn()
      .mockResolvedValueOnce(jsonResponse({ error: { code: 'RequestBroker--ParseUri' } }, 400))
      .mockResolvedValueOnce(jsonResponse({ uploadUrl: UPLOAD }, 201));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl });
    const r = await c.createAttachmentUploadSession('m1', { AttachmentType: 'File', Name: 'a.zip', Size: 5_000_000 });
    expect(r.api).toBe('beta');
    expect(fetchImpl.mock.calls[1][0]).toBe('https://outlook.office.com/api/beta/me/messages/m1/attachments/createUploadSession');
  });

  it('refuses an upload URL that is not on an Outlook host', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ UploadUrl: 'https://evil.example/upload' }, 201));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl });
    await expect(c.createAttachmentUploadSession('m1', { AttachmentType: 'File', Name: 'a', Size: 5 })).rejects.toThrow(/not an Outlook API host/);
  });

  it('PUTs a byte range with Content-Range and no Authorization header', async () => {
    const fetchImpl = vi.fn(async () => new Response(null, { status: 201, headers: { Location: "https://outlook.office.com/api/v2.0/Users('u')/Messages('m')/Attachments('att-9')" } }));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl });
    const r = await c.putAttachmentChunk(UPLOAD, new Uint8Array([1, 2, 3]), 7, 10);
    expect(r).toEqual({ done: true, attachmentId: 'att-9' });
    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe(UPLOAD);
    const headers = new Headers(init.headers);
    expect(init.method).toBe('PUT');
    expect(headers.get('content-range')).toBe('bytes 7-9/10');
    expect(headers.get('authorization')).toBeNull();
  });

  it('reports a refused range with its status', async () => {
    const fetchImpl = vi.fn(async () => new Response('', { status: 403 }));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl });
    await expect(c.putAttachmentChunk(UPLOAD, new Uint8Array([1]), 0, 1)).rejects.toMatchObject({ status: 403 });
  });

  it('reads the token scopes from its scp claim', async () => {
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({ scp: 'Mail.ReadWrite Mail.Send' }) }) });
    expect(await c.tokenScopes()).toEqual(['Mail.ReadWrite', 'Mail.Send']);
    const opaque = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: 'not-a-jwt' }) });
    expect(await opaque.tokenScopes()).toBeUndefined();
  });

  it('refuses a session answer with no upload URL, and does not retry other errors on beta', async () => {
    const none = vi.fn(async () => jsonResponse({}, 201));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl: none });
    await expect(c.createAttachmentUploadSession('m1', { AttachmentType: 'File', Name: 'a', Size: 5 })).rejects.toThrow(/no UploadUrl/);

    const denied = vi.fn(async () => jsonResponse({ error: { code: 'ErrorAccessDenied' } }, 403));
    const d = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl: denied });
    await expect(d.createAttachmentUploadSession('m1', { AttachmentType: 'File', Name: 'a', Size: 5 })).rejects.toMatchObject({ status: 403 });
    expect(denied).toHaveBeenCalledTimes(1);
  });

  it('has no beta fallback when the API base is not a /v2.0 base', async () => {
    const fetchImpl = vi.fn(async () => jsonResponse({ error: { code: 'x' } }, 404));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}), OUTLOOK_API_BASE: 'https://outlook.office.com/api/custom' }), fetchImpl });
    await expect(c.createAttachmentUploadSession('m1', { AttachmentType: 'File', Name: 'a', Size: 5 })).rejects.toMatchObject({ status: 404 });
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('reports a range that never completed, and refuses a malformed upload URL', async () => {
    const fetchImpl = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl });
    await expect(c.putAttachmentChunk(UPLOAD, new Uint8Array([1]), 0, 2)).rejects.toThrow(/stopped at byte 0 of 2/);
    await expect(c.putAttachmentChunk('not a url', new Uint8Array([1]), 0, 1)).rejects.toThrow(/not a URL/);
    const fine = vi.fn(async () => new Response(null, { status: 200 }));
    const f = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl: fine });
    expect(await f.putAttachmentChunk(UPLOAD, new Uint8Array([1]), 0, 2)).toEqual({ done: false });
    const failing = vi.fn(async () => new Response('', { status: 500 }));
    const g = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token({}) }), fetchImpl: failing });
    await expect(g.putAttachmentChunk(UPLOAD, new Uint8Array([1]), 0, 2)).rejects.toMatchObject({ status: 500 });
  });
});

describe('raw downloads (getRaw)', () => {
  const token = `${Buffer.from('{"alg":"none"}').toString('base64url')}.${Buffer.from(JSON.stringify({ exp: Math.floor(Date.now() / 1000) + 3600 })).toString('base64url')}.x`;
  const mime = 'From: a@example.test\r\nSubject: Hello\r\n\r\nbody\r\n';

  it('returns the exact bytes and content type of a GET, asking for any type', async () => {
    const fetchImpl = vi.fn(async () => new Response(mime, { status: 200, headers: { 'content-type': 'message/rfc822' } }));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token }), fetchImpl });
    const r = await c.getRaw('/me/messages/m%201/attachments/a1/$value', { maxBytes: 1000 });
    expect(Buffer.from(r.bytes).toString('utf8')).toBe(mime);
    expect(r).toMatchObject({ contentType: 'message/rfc822', api: 'v2.0' });
    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe(`${DEFAULT_API_BASE}/me/messages/m%201/attachments/a1/$value`);
    expect(new Headers(init.headers).get('accept')).toBe('*/*');
  });

  it('retries on the beta API when v2.0 does not know the route', async () => {
    const fetchImpl = vi
      .fn()
      .mockResolvedValueOnce(jsonResponse({ error: { code: 'RequestBroker--ParseUri' } }, 400))
      .mockResolvedValueOnce(new Response(mime, { status: 200, headers: { 'content-type': 'message/rfc822' } }));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token }), fetchImpl });
    const r = await c.getRaw('/me/messages/m1/attachments/a1/$value', { maxBytes: 1000 });
    expect(r.api).toBe('beta');
    expect(fetchImpl.mock.calls[1][0]).toBe('https://outlook.office.com/api/beta/me/messages/m1/attachments/a1/$value');
  });

  it('refuses a body over maxBytes, and does not retry other errors on beta', async () => {
    const big = vi.fn(async () => new Response('x'.repeat(50), { status: 200, headers: { 'content-type': 'message/rfc822' } }));
    const c = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token }), fetchImpl: big });
    await expect(c.getRaw('/x/$value', { maxBytes: 10 })).rejects.toMatchObject({ kind: 'too_large' });

    const denied = vi.fn(async () => jsonResponse({ error: { code: 'ErrorAccessDenied' } }, 403));
    const d = new OutlookClient({ env: env({ OUTLOOK_ACCESS_TOKEN: token }), fetchImpl: denied });
    await expect(d.getRaw('/x/$value', { maxBytes: 10 })).rejects.toMatchObject({ status: 403 });
    expect(denied).toHaveBeenCalledTimes(1);
  });
});
