import { AppError, serverMessage } from "./errors";

/** Sign in to XBPM with OAuth 2.0 Authorization Code and PKCE (public client, no secret). */

export const CLIENT_ID = "xbpm-outlook";
export const SCOPES = "processes.read runs.start runs.read";
const TOKEN_PATH = "/api/ext/oauth/token";

export type FetchFn = typeof fetch;

export interface Metadata {
  issuer: string;
  authorization_endpoint: string;
  token_endpoint: string;
  revocation_endpoint?: string;
}

export interface Tokens {
  access_token: string;
  refresh_token: string;
  expires_in: number;
}

/** The address as typed (`xbpm.firma.pl`, with or without `https://`) to an origin; null when it is not an address. */
export function normalizeServer(raw: string): string | null {
  const text = raw.trim();
  if (!text) return null;
  try {
    const url = new URL(/^https?:\/\//i.test(text) ? text : `https://${text}`);
    if (url.username || url.password) return null;
    // plain http only for a developer machine
    const local = url.hostname === "localhost" || url.hostname === "127.0.0.1";
    if (url.protocol !== "https:" && !(local && url.protocol === "http:")) return null;
    return url.origin;
  } catch {
    return null;
  }
}

const trusted = (u: unknown): u is string => {
  if (typeof u !== "string") return false;
  try {
    const url = new URL(u);
    return url.protocol === "https:" || url.hostname === "localhost" || url.hostname === "127.0.0.1";
  } catch {
    return false;
  }
};

/** Reads the authorization server metadata (RFC 8414) of the XBPM the person typed. */
export async function discover(server: string, fetchFn: FetchFn = fetch): Promise<Metadata> {
  let res: Response;
  try {
    res = await fetchFn(`${server}/.well-known/oauth-authorization-server`, {
      headers: { Accept: "application/json" },
      signal: AbortSignal.timeout(15_000),
    });
  } catch {
    // the network, or the server does not allow this page's origin (CORS list in XBPM settings)
    throw new AppError("network", { server: new URL(server).host });
  }
  if (res.status === 404) throw new AppError("disabled");
  if (!res.ok || !(res.headers.get("content-type") ?? "").includes("json")) throw new AppError("notXbpm");
  const meta = (await res.json()) as Partial<Metadata> & { code_challenge_methods_supported?: string[] };
  if (
    !trusted(meta.authorization_endpoint) ||
    !trusted(meta.token_endpoint) ||
    !meta.token_endpoint.endsWith(TOKEN_PATH) ||
    !(meta.code_challenge_methods_supported ?? []).includes("S256")
  ) {
    throw new AppError("notXbpm");
  }
  return {
    issuer: String(meta.issuer ?? ""),
    authorization_endpoint: meta.authorization_endpoint,
    token_endpoint: meta.token_endpoint,
    revocation_endpoint: trusted(meta.revocation_endpoint) ? meta.revocation_endpoint : undefined,
  };
}

/** Address of the XBPM API: the token endpoint without its path (through the bridge it is the public address). */
export const apiBase = (meta: Metadata): string => meta.token_endpoint.slice(0, -TOKEN_PATH.length);

export function authorizeUrl(meta: Metadata, redirectUri: string, state: string, challenge: string): string {
  const url = new URL(meta.authorization_endpoint);
  url.search = new URLSearchParams({
    response_type: "code",
    client_id: CLIENT_ID,
    redirect_uri: redirectUri,
    scope: SCOPES,
    state,
    code_challenge: challenge,
    code_challenge_method: "S256",
  }).toString();
  return url.href;
}

async function tokenCall(meta: Metadata, form: Record<string, string>, fetchFn: FetchFn): Promise<Tokens> {
  let res: Response;
  try {
    res = await fetchFn(meta.token_endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded", Accept: "application/json" },
      body: new URLSearchParams(form).toString(),
      signal: AbortSignal.timeout(20_000),
    });
  } catch {
    throw new AppError("network", { server: new URL(meta.token_endpoint).host });
  }
  if (!res.ok) {
    const err = await serverMessage(res);
    if (err?.code === "invalid_grant" || res.status === 401) throw new AppError("signedOut");
    if (res.status === 404) throw new AppError("disabled");
    throw new AppError("http", { status: String(res.status) });
  }
  const body = (await res.json()) as Partial<Tokens>;
  if (typeof body.access_token !== "string" || typeof body.refresh_token !== "string") throw new AppError("notXbpm");
  return { access_token: body.access_token, refresh_token: body.refresh_token, expires_in: Number(body.expires_in) || 900 };
}

export const exchange = (meta: Metadata, code: string, verifier: string, redirectUri: string, fetchFn: FetchFn = fetch) =>
  tokenCall(
    meta,
    { grant_type: "authorization_code", code, code_verifier: verifier, redirect_uri: redirectUri, client_id: CLIENT_ID },
    fetchFn,
  );

export const refresh = (meta: Metadata, refreshToken: string, fetchFn: FetchFn = fetch) =>
  tokenCall(meta, { grant_type: "refresh_token", refresh_token: refreshToken, client_id: CLIENT_ID }, fetchFn);

/** Tells XBPM to forget the refresh token (sign out). Errors are ignored: the token is dropped locally anyway. */
export async function revoke(meta: Metadata, refreshToken: string, fetchFn: FetchFn = fetch): Promise<void> {
  if (!meta.revocation_endpoint) return;
  try {
    await fetchFn(meta.revocation_endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ token: refreshToken, client_id: CLIENT_ID }).toString(),
      signal: AbortSignal.timeout(10_000),
    });
  } catch {
    // offline: the grant can still be removed in XBPM, Connected apps
  }
}
