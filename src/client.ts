/**
 * The Outlook REST v2.0 client.
 *
 * Auth is a bearer token whose only source is the user's browser (see
 * `auth-fetchproxy.ts`), or an `OUTLOOK_ACCESS_TOKEN` supplied directly. Once
 * held, every request is a plain Node `fetch` — the bridge is never on the hot
 * path.
 */
import {
  createApiClient,
  describeTransportFailure,
  errorKindOf,
  errorStatusOf,
  McpToolError,
  parseBoolEnv,
  readEnvVar,
  type ApiClient,
} from '@chrischall/mcp-utils';
import { createCapturedTokenManager, type TokenManager } from '@chrischall/mcp-utils/session';
import { createTokenCache, reportCacheWriteFailure } from './token-cache.js';

/**
 * Load the bridge bootstrap lazily.
 *
 * `auth-fetchproxy.ts` pulls in `@chrischall/mcp-utils/fetchproxy`, which
 * imports `@fetchproxy/server`. In `dist/bundle.js` that package is INLINED —
 * the bundle script marks only `dotenv` as `--external` — so the `.mcpb`
 * needs no `node_modules` for it, and a top-level import would also work.
 *
 * The dynamic import only DEFERS loading: the bridge module (and, for a plain
 * `npm` install, the package itself) is evaluated on the first capture rather
 * than at boot, so a server running on `OUTLOOK_ACCESS_TOKEN` or a cached token
 * never initialises it.
 */
async function captureTokenLazily(): Promise<string> {
  const mod = await import('./auth-fetchproxy.js');
  return mod.captureTokenViaFetchproxy();
}

/** OData query parameters (`$top`, `$select`, …) for a GET. Unset values are omitted. */
export type QueryParams = Record<string, string | number | undefined>;

/**
 * The API the captured token is minted for.
 *
 * Note this is `outlook.office.com` even when the signed-in tab is on
 * `outlook.cloud.microsoft` — the token's `aud` claim names this host, and it
 * is the host that answers. Verified live 2026-09-20.
 */
export const DEFAULT_API_BASE = 'https://outlook.office.com/api/v2.0';

/** The URL a `fetch` was called with, for naming its host in a transport failure. */
function urlOf(input: Parameters<typeof fetch>[0]): string {
  if (typeof input === 'string') return input;
  return input instanceof URL ? input.href : input.url;
}

export interface OutlookClientOptions {
  env?: NodeJS.ProcessEnv;
  /** Injected for tests so no suite ever touches the real bridge. */
  captureToken?: () => Promise<string>;
  fetchImpl?: typeof fetch;
}

/**
 * Whether `e` is about the credential rather than the request: no token
 * configured, or Outlook refusing the one it was sent. Such a failure is the
 * same for every call that follows, so a batch tool stops on it instead of
 * reporting it once per item.
 */
export function isCredentialFailure(e: unknown): boolean {
  const kind = errorKindOf(e);
  return kind === 'no_credential' || kind === 'credential_rejected' || errorStatusOf(e) === 401;
}

export class OutlookClient {
  readonly #baseUrl: string;
  /**
   * Deferred configuration error.
   *
   * The constructor never throws, so the server still boots (and answers a
   * host's install-time `tools/list` probe) with no credential present; the
   * error surfaces on the first tool call instead.
   */
  readonly #configError: McpToolError | null = null;
  #api: ApiClient | null = null;
  #betaApi: ApiClient | null = null;
  readonly #env: NodeJS.ProcessEnv;
  readonly #capture: () => Promise<string>;
  readonly #fetchImpl: typeof fetch;
  #tokens: TokenManager | null = null;
  #tokenSource = 'unconfigured';

  constructor(opts: OutlookClientOptions = {}) {
    this.#env = opts.env ?? process.env;
    this.#capture = opts.captureToken ?? captureTokenLazily;
    // A receiver-safe wrapper, never the bare global. Storing `fetch` itself
    // and calling it as `this.#fetchImpl(...)` binds `this` to the client, and
    // older undici (Node 18-20, which several MCP hosts still bundle) throws
    // `Illegal invocation` for any receiver that is not `globalThis`.
    const fetchImpl: typeof fetch = opts.fetchImpl ?? ((input, init) => fetch(input, init));
    // undici reports every transport failure (DNS, refused/reset connection,
    // untrusted TLS, a proxy refusing the tunnel) as a bare `TypeError('fetch
    // failed')`; name the host, the cause code and what to check instead. The
    // client still marks it a transport failure, so a sent write whose
    // connection drops stays outcome-unknown.
    this.#fetchImpl = async (input, init) => {
      try {
        return await fetchImpl(input, init);
      } catch (e) {
        throw describeTransportFailure(e, urlOf(input), 'Outlook') ?? e;
      }
    };
    this.#baseUrl = readEnvVar('OUTLOOK_API_BASE', { env: this.#env }) ?? DEFAULT_API_BASE;

    const direct = readEnvVar('OUTLOOK_ACCESS_TOKEN', { env: this.#env });
    const bridgeOff = parseBoolEnv('OUTLOOK_DISABLE_FETCHPROXY', { env: this.#env });
    if (direct === undefined && bridgeOff) {
      this.#configError = new McpToolError(
        'No Outlook credential is configured.',
        {
          hint:
            'Set OUTLOOK_ACCESS_TOKEN, or unset OUTLOOK_DISABLE_FETCHPROXY so the ' +
            'token can be captured from a signed-in Outlook browser tab.',
          kind: 'no_credential',
        },
      );
    }
    this.#tokenSource = direct !== undefined ? 'OUTLOOK_ACCESS_TOKEN' : 'browser capture';
  }

  /** Non-secret description of where the credential comes from. */
  get tokenSource(): string {
    return this.#tokenSource;
  }

  #requireConfigured(): void {
    if (this.#configError) throw this.#configError;
  }

  #tokenManager(): TokenManager {
    const direct = readEnvVar('OUTLOOK_ACCESS_TOKEN', { env: this.#env });
    // Captures on first use (or loads a still-valid cached capture); there is
    // no refresh grant, so a 401 or an expiring token re-captures instead.
    //
    // But a token supplied as OUTLOOK_ACCESS_TOKEN is never cached and never
    // "refreshed" by reaching for the browser: that silently swaps the
    // credential the operator chose for whichever account a tab happens to be
    // signed into, and on a machine with no bridge it just hangs for the
    // capture window on every 401. Say what is wrong instead.
    //
    // A failed cache write must not fail the call that triggered it: the
    // token is in hand and re-capturable, so a read-only data dir should cost
    // the next cold start a capture, not this request.
    this.#tokens ??= createCapturedTokenManager({
      capture: () => this.#capture(),
      direct,
      onDirectRejected: () =>
        new McpToolError('OUTLOOK_ACCESS_TOKEN was rejected by Outlook.', {
          hint:
            'A directly-supplied token cannot be refreshed automatically. Replace ' +
            'OUTLOOK_ACCESS_TOKEN with a current one, or unset it to capture from a ' +
            'signed-in Outlook browser tab instead.',
          status: 401,
          kind: 'credential_rejected',
        }),
      persistence: direct === undefined ? createTokenCache(this.#env) : null,
      onPersistError: reportCacheWriteFailure,
    });
    return this.#tokens;
  }

  #client(): ApiClient {
    if (this.#api) return this.#api;
    this.#api = createApiClient({
      baseUrl: this.#baseUrl,
      tokenManager: this.#tokenManager(),
      serviceName: 'Outlook',
      fetchImpl: this.#fetchImpl,
      timeout: 60_000,
      baseHeaders: { Accept: 'application/json' },
      onUnauthorized: () =>
        new McpToolError('Outlook rejected the access token (401).', {
          hint:
            'The token has expired or been revoked. Open a signed-in Outlook tab ' +
            'and retry — the next call re-captures automatically.',
          status: 401,
          kind: 'credential_rejected',
        }),
    });
    return this.#api;
  }

  /**
   * GET a path relative to the API base.
   *
   * `text` asks Outlook to render message bodies as plain text instead of HTML
   * — measured 9.4x smaller on a real message, and it also normalises a mixed
   * HTML/Text collection to one type. `prefer` sets the `Prefer` header
   * directly, for anything else the API takes there (notably
   * `outlook.timezone="…"`). `query` is serialised by mcp-utils'
   * `buildQueryString`, which drops `undefined`/empty values.
   */
  async get<T>(
    path: string,
    opts: { text?: boolean; prefer?: string; query?: QueryParams } = {},
  ): Promise<T> {
    this.#requireConfigured();
    const prefer = [
      opts.text ? 'outlook.body-content-type="text"' : undefined,
      opts.prefer,
    ].filter((p): p is string => p !== undefined);
    return this.#client().fetchJson<T>('GET', path, {
      headers: prefer.length ? { Prefer: prefer.join(', ') } : undefined,
      ...(opts.query ? { query: opts.query } : {}),
    });
  }

  /**
   * GET an absolute URL — used only to follow `@odata.nextLink`.
   *
   * The link is absolute and already carries the base path
   * (`https://outlook.office.com/api/v2.0/me/messages?$skip=25`), while the
   * underlying client appends every path to that same base. So the base path is
   * stripped here, and a link that is not under it — another origin, or another
   * path on the same host — is refused rather than sent the bearer token.
   */
  async getAbsolute<T>(
    url: string,
    opts: { text?: boolean; prefer?: string } = {},
  ): Promise<T> {
    this.#requireConfigured();
    const base = new URL(this.#baseUrl);
    let target: URL;
    try {
      target = new URL(url);
    } catch {
      throw new McpToolError(`Refusing to follow a link that is not a URL: ${url}`, {
        hint: 'Pass the nextLink value exactly as a previous listing returned it.',
      });
    }
    const prefix = base.pathname.replace(/\/+$/, '');
    if (
      target.origin !== base.origin ||
      !(target.pathname === prefix || target.pathname.startsWith(`${prefix}/`))
    ) {
      throw new McpToolError(`Refusing to follow a link to ${target.origin}${target.pathname}.`, {
        hint: `Pagination links must stay under the Outlook API base (${this.#baseUrl}).`,
      });
    }
    return this.get<T>(target.pathname.slice(prefix.length) + target.search, opts);
  }

  /**
   * GET a path's raw body — the `/$value` of an attached Outlook item, whose
   * answer is MIME (an email), iCalendar (an event) or vCard (a contact), not
   * JSON. The body is refused past `maxBytes` (an error of kind `too_large`).
   *
   * Microsoft documents `/$value` on an item attachment for Graph v1.0 and
   * Outlook REST beta; v2.0 does not document it. So, like
   * `createAttachmentUploadSession`, v2.0 is tried first and the `beta`
   * sibling is asked when v2.0 does not know the route (400 / 404 / 405).
   */
  async getRaw(
    path: string,
    opts: { maxBytes: number },
  ): Promise<{ bytes: Uint8Array; contentType: string | null; api: 'v2.0' | 'beta' }> {
    this.#requireConfigured();
    const req = { headers: { Accept: '*/*' }, maxBytes: opts.maxBytes };
    try {
      const r = await this.#client().fetchRaw('GET', path, req);
      return { bytes: r.bytes, contentType: r.contentType, api: 'v2.0' };
    } catch (e) {
      const status = errorStatusOf(e);
      const beta = this.#betaClient();
      if (!beta || (status !== 400 && status !== 404 && status !== 405)) throw e;
      const r = await beta.fetchRaw('GET', path, req);
      return { bytes: r.bytes, contentType: r.contentType, api: 'beta' };
    }
  }

  /**
   * POST a read-only query — `findmeetingtimes`, `getschedule` — that changes
   * nothing in the mailbox. Kept apart from `write` so a reader can tell the
   * two apart at the call site, and because these take `Prefer` (notably
   * `outlook.timezone`, without which every returned slot is UTC).
   */
  async post<T>(path: string, body: unknown, opts: { prefer?: string } = {}): Promise<T> {
    this.#requireConfigured();
    return this.#client().fetchJson<T>('POST', path, {
      body,
      headers: opts.prefer ? { Prefer: opts.prefer } : undefined,
      // Read-only: a timeout or dropped connection is safe to retry, so keep
      // the plain error rather than mcp-utils' WriteOutcomeUnknownError.
      idempotent: true,
    });
  }

  /**
   * The single write path. Everything mutating goes through here so auth and
   * error shaping stay in one place.
   */
  async write<T>(
    method: 'POST' | 'PATCH' | 'DELETE',
    path: string,
    body?: unknown,
  ): Promise<T> {
    this.#requireConfigured();
    return this.#client().fetchJson<T>(method, path, {
      body: body === undefined ? undefined : body,
    });
  }

  /**
   * Open an upload session for one large file attachment on draft
   * `messageId` (`POST …/me/messages/{id}/attachments/createUploadSession`).
   *
   * The route is documented for Microsoft Graph v1.0 and Outlook REST *beta*;
   * v2.0 does not document it. So v2.0 is tried first and, when v2.0 does not
   * know the route (400 / 404 / 405), the same request goes to the `beta`
   * sibling of the API base, which the same token (aud outlook.office.com)
   * reaches. Neither was exercised live when this was written: see
   * docs/OUTLOOK-API.md. Returns the session's upload URL, which carries its
   * own credential.
   */
  async createAttachmentUploadSession(
    messageId: string,
    item: { AttachmentType: 'File'; Name: string; Size: number },
  ): Promise<{ uploadUrl: string; api: 'v2.0' | 'beta' }> {
    this.#requireConfigured();
    const path = `/me/messages/${encodeURIComponent(messageId)}/attachments/createUploadSession`;
    const body = { AttachmentItem: item };
    const urlOf = (r: { UploadUrl?: string; uploadUrl?: string } | undefined) => r?.UploadUrl ?? r?.uploadUrl;
    let api: 'v2.0' | 'beta' = 'v2.0';
    let reply: { UploadUrl?: string; uploadUrl?: string } | undefined;
    try {
      reply = await this.#client().fetchJson('POST', path, { body });
    } catch (e) {
      const status = errorStatusOf(e);
      const beta = this.#betaClient();
      if (!beta || (status !== 400 && status !== 404 && status !== 405)) throw e;
      api = 'beta';
      reply = await beta.fetchJson('POST', path, { body });
    }
    const uploadUrl = urlOf(reply);
    if (!uploadUrl) {
      throw new McpToolError('Outlook opened no upload session (its answer had no UploadUrl).', {
        hint: 'Nothing was sent. Try again, or attach a file under 3 MB.',
      });
    }
    this.#checkUploadUrl(uploadUrl);
    return { uploadUrl, api };
  }

  /**
   * PUT one byte range of a file to an upload session URL. The URL carries
   * its own short-lived credential (`authtoken=`), so no Authorization header
   * is sent with it (as Microsoft documents for upload sessions). Returns
   * `done: true` on the final range (201), with the attachment id when
   * Outlook names it in a Location header.
   */
  async putAttachmentChunk(
    uploadUrl: string,
    chunk: Uint8Array,
    start: number,
    total: number,
  ): Promise<{ done: boolean; attachmentId?: string }> {
    this.#requireConfigured();
    this.#checkUploadUrl(uploadUrl);
    const end = start + chunk.length - 1;
    let res: Response;
    try {
      res = await this.#fetchImpl(uploadUrl, {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/octet-stream',
          'Content-Range': `bytes ${start}-${end}/${total}`,
        },
        // A copy: fetch wants an ArrayBuffer-backed view, and the chunk is a window on a bigger one.
        body: new Uint8Array(chunk),
        signal: AbortSignal.timeout(60_000),
      });
    } catch (e) {
      throw new McpToolError(`The attachment upload stopped at byte ${start} of ${total}: ${e instanceof Error ? e.message : String(e)}`, {
        hint: 'Nothing was sent. Check the draft in Drafts before trying again.',
        kind: 'transport',
        cause: e,
      });
    }
    if (!res.ok) {
      throw new McpToolError(`Outlook refused part of the attachment (HTTP ${res.status} at byte ${start} of ${total}).`, {
        hint: res.status === 403
          ? 'The token may lack the Mail.ReadWrite permission needed to add attachments. Nothing was sent.'
          : 'Nothing was sent. Check the draft in Drafts before trying again.',
        status: res.status,
      });
    }
    const location = res.headers.get('location') ?? undefined;
    const attachmentId = location ? /Attachments\('([^']+)'\)/i.exec(location)?.[1] : undefined;
    return { done: res.status === 201 || end + 1 >= total, ...(attachmentId ? { attachmentId } : {}) };
  }

  /**
   * The scopes (`scp`) the held token grants, read from its JWT payload, or
   * `undefined` when the token is not a readable JWT. Only used to refuse an
   * attachment send up front with the missing permission named.
   */
  async tokenScopes(): Promise<string[] | undefined> {
    this.#requireConfigured();
    const token = await this.#tokenManager().getAccessToken();
    const part = token.split('.')[1];
    if (!part) return undefined;
    try {
      const claims = JSON.parse(Buffer.from(part, 'base64url').toString('utf8')) as { scp?: unknown };
      return typeof claims.scp === 'string' ? claims.scp.split(' ').filter(Boolean) : undefined;
    } catch {
      return undefined;
    }
  }

  /** The `beta` sibling of a `/v2.0` API base, or `null` when the base is not one. */
  #betaClient(): ApiClient | null {
    if (!/\/v2\.0\/?$/.test(this.#baseUrl)) return null;
    this.#betaApi ??= createApiClient({
      baseUrl: this.#baseUrl.replace(/\/v2\.0\/?$/, '/beta'),
      tokenManager: this.#tokenManager(),
      serviceName: 'Outlook',
      fetchImpl: this.#fetchImpl,
      timeout: 60_000,
      baseHeaders: { Accept: 'application/json' },
    });
    return this.#betaApi;
  }

  /**
   * An upload URL must be https on the API's own host (or Outlook's other
   * REST host): the file's bytes go to it, so a URL anywhere else is refused.
   */
  #checkUploadUrl(url: string): void {
    let u: URL;
    try {
      u = new URL(url);
    } catch {
      throw new McpToolError('Outlook returned an upload URL that is not a URL; nothing was uploaded.');
    }
    const allowed = new Set([new URL(this.#baseUrl).hostname, 'outlook.office.com', 'outlook.office365.com']);
    if (u.protocol !== 'https:' || !allowed.has(u.hostname)) {
      throw new McpToolError(`Refusing to upload an attachment to ${u.protocol}//${u.hostname}: not an Outlook API host.`, {
        hint: 'Nothing was uploaded or sent.',
      });
    }
  }

  /** The API base this client talks to. Non-secret; safe for healthcheck output. */
  get apiBase(): string {
    return this.#baseUrl;
  }

  /**
   * Ensure a usable token is held, capturing or refreshing only if needed.
   *
   * `getAccessToken` is the same call every request makes, so this exercises
   * the real resolution path rather than a re-derivation of it — the thing that
   * makes a passing healthcheck mean real tools work.
   */
  async refreshTokenIfNeeded(): Promise<void> {
    this.#requireConfigured();
    await this.#tokenManager().getAccessToken();
  }

  /** Force a fresh capture, ignoring the cached token. */
  async refreshToken(): Promise<void> {
    this.#requireConfigured();
    await this.#tokenManager().refreshNow();
  }

  /** Epoch ms at which the current token expires, or `null` if none is held. */
  tokenExpiresAt(): number | null {
    return this.#tokens ? this.#tokens.getExpiresAt() : null;
  }
}
