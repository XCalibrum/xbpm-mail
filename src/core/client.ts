import { AppError, serverMessage } from "./errors";
import { apiBase, refresh, revoke, type FetchFn, type Metadata, type Tokens } from "./oauth";

/** Where the refresh token lives (browser storage of the add-in, memory in tests). */
export interface TokenVault {
  load(): string | null;
  save(token: string | null): void;
}

export interface ProcessField {
  key: string;
  label: string;
  type: string;
  required: boolean;
  help?: string;
  options?: { key: string; label: string }[];
  default?: unknown;
}

export interface MailProcess {
  id: string;
  name: string;
  description: string;
  /** Message part (`subject`, `body`, `sender`, `attachments`) → input key it fills. */
  mail: Record<string, string> | null;
  show_result: boolean;
  inputs: ProcessField[];
}

export interface MailPayload {
  subject: string;
  body: string;
  sender: string;
  attachments: string[];
}

export interface Run {
  id: string;
  name: string;
  status: string;
  summary: string | null;
  waiting_for_human: boolean;
  error: string | null;
  url: string;
  result?: string;
}

export const finished = (status: string): boolean => ["succeeded", "failed", "cancelled"].includes(status);

/** Renew the access token this long before it expires. */
const EARLY_MS = 60_000;

/**
 * XBPM external API (`/api/ext/v1`) for the signed in person. The access token stays in memory only. XBPM rotates the
 * refresh token and treats a reused one as theft (the grant is removed), so one renewal runs at a time and every
 * caller waits for it.
 */
export class XbpmClient {
  private access: { token: string; expiresAt: number } | null = null;
  private renewing: Promise<string> | null = null;
  private readonly base: string;

  constructor(
    readonly meta: Metadata,
    private readonly vault: TokenVault,
    private readonly fetchFn: FetchFn = (...a) => fetch(...a),
    private readonly now: () => number = Date.now,
  ) {
    this.base = `${apiBase(meta)}/api/ext/v1`;
  }

  get signedIn(): boolean {
    return this.vault.load() !== null;
  }

  accept(tokens: Tokens): void {
    this.vault.save(tokens.refresh_token);
    this.access = { token: tokens.access_token, expiresAt: this.now() + tokens.expires_in * 1000 };
  }

  async signOut(): Promise<void> {
    const token = this.vault.load();
    this.forget();
    if (token) await revoke(this.meta, token, this.fetchFn);
  }

  private async token(): Promise<string> {
    if (this.access && this.access.expiresAt - EARLY_MS > this.now()) return this.access.token;
    return this.renew();
  }

  private renew(): Promise<string> {
    this.renewing ??= (async () => {
      const current = this.vault.load();
      if (!current) throw new AppError("signedOut");
      try {
        const tokens = await refresh(this.meta, current, this.fetchFn);
        this.accept(tokens);
        return tokens.access_token;
      } catch (err) {
        if (err instanceof AppError && err.code === "signedOut") this.forget();
        throw err;
      }
    })().finally(() => {
      this.renewing = null;
    });
    return this.renewing;
  }

  private forget(): void {
    this.access = null;
    this.vault.save(null);
  }

  private async send(method: string, path: string, body: unknown, token: string): Promise<Response> {
    try {
      return await this.fetchFn(`${this.base}${path}`, {
        method,
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: "application/json",
          ...(body === undefined ? {} : { "Content-Type": "application/json" }),
        },
        body: body === undefined ? undefined : JSON.stringify(body),
        signal: AbortSignal.timeout(30_000),
      });
    } catch {
      throw new AppError("network", { server: new URL(this.base).host });
    }
  }

  async request<T>(method: string, path: string, body?: unknown): Promise<T> {
    let res = await this.send(method, path, body, await this.token());
    if (res.status === 401) {
      // refused (consent taken back, password changed): one renewal decides
      this.access = null;
      res = await this.send(method, path, body, await this.renew());
      if (res.status === 401) {
        this.forget();
        throw new AppError("signedOut");
      }
    }
    if (!res.ok) {
      const err = await serverMessage(res);
      if (err?.message) throw new AppError("server.message", { message: err.message });
      throw new AppError("http", { status: String(res.status) });
    }
    return (await res.json()) as T;
  }

  async processes(): Promise<MailProcess[]> {
    return (await this.request<{ items: MailProcess[] }>("GET", "/processes")).items;
  }

  start(processId: string, mail: MailPayload, values: Record<string, unknown>): Promise<Run> {
    return this.request<Run>("POST", "/runs", { process_id: processId, mail, values });
  }

  run(id: string): Promise<Run> {
    return this.request<Run>("GET", `/runs/${encodeURIComponent(id)}`);
  }
}
