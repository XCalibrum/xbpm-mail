import { AppError } from "../core/errors";
import { exchange, authorizeUrl, discover, normalizeServer, type FetchFn, type Tokens } from "../core/oauth";
import { challengeFor, createState, createVerifier } from "../core/pkce";

/**
 * The sign in dialog is one page used twice: first with `?server=` (it builds the PKCE pair, remembers it in the
 * dialog's own session storage and goes to XBPM), then as the redirect address (`?code=&state=`), where it
 * exchanges the code and hands the tokens to the task pane.
 */

const KEY = "xbpm.pending";

export interface Pending {
  verifier: string;
  state: string;
  server: string;
}

export type DialogResult = { ok: true; server: string; tokens: Tokens } | { ok: false; code: string };

export async function begin(search: string, redirectUri: string, store: Storage, fetchFn: FetchFn = fetch): Promise<string> {
  const server = normalizeServer(new URLSearchParams(search).get("server") ?? "");
  if (!server) throw new AppError("badServer");
  const meta = await discover(server, fetchFn);
  const pending: Pending = { verifier: createVerifier(), state: createState(), server };
  store.setItem(KEY, JSON.stringify(pending));
  return authorizeUrl(meta, redirectUri, pending.state, await challengeFor(pending.verifier));
}

export async function finish(search: string, redirectUri: string, store: Storage, fetchFn: FetchFn = fetch): Promise<DialogResult> {
  const query = new URLSearchParams(search);
  const raw = store.getItem(KEY);
  store.removeItem(KEY); // a code is used once, whatever comes next
  if (!raw) return { ok: false, code: "login" };
  const pending = JSON.parse(raw) as Pending;
  const code = query.get("code");
  if (query.get("state") !== pending.state || !code) return { ok: false, code: "login" };
  try {
    const meta = await discover(pending.server, fetchFn);
    return { ok: true, server: pending.server, tokens: await exchange(meta, code, pending.verifier, redirectUri, fetchFn) };
  } catch (err) {
    return { ok: false, code: err instanceof AppError ? err.code : "unknown" };
  }
}

/** True when the page was opened by XBPM sending the person back. */
export const isReturn = (search: string): boolean => {
  const q = new URLSearchParams(search);
  return q.has("state") && (q.has("code") || q.has("error"));
};
