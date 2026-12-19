import { describe, expect, it, vi } from "vitest";
import { XbpmClient, type TokenVault } from "./client";
import { AppError } from "./errors";
import { authorizeUrl, discover, normalizeServer, type Metadata } from "./oauth";
import { challengeFor } from "./pkce";
import { filterProcesses, formFields, parseValue } from "../taskpane/logic";
import { begin, finish, isReturn } from "../auth/flow";

const meta: Metadata = {
  issuer: "https://x.example",
  authorization_endpoint: "https://x.example/oauth/authorize",
  token_endpoint: "https://x.example/api/ext/oauth/token",
};
const json = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
const memory = (): TokenVault & { value: string | null } => ({
  value: "r1",
  load() {
    return this.value;
  },
  save(t) {
    this.value = t;
  },
});

describe("pkce", () => {
  it("matches the RFC 7636 example", async () => {
    expect(await challengeFor("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk")).toBe("E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM");
  });
});

describe("normalizeServer", () => {
  it("accepts a bare host and refuses plain http and credentials", () => {
    expect(normalizeServer("xbpm.firma.pl")).toBe("https://xbpm.firma.pl");
    expect(normalizeServer("http://xbpm.firma.pl")).toBeNull();
    expect(normalizeServer("http://localhost:8100")).toBe("http://localhost:8100");
    expect(normalizeServer("https://a:b@x.pl")).toBeNull();
    expect(normalizeServer("")).toBeNull();
  });
});

describe("discover", () => {
  it("refuses metadata without S256", async () => {
    const f = vi.fn().mockResolvedValue(json({ ...meta, code_challenge_methods_supported: ["plain"] }));
    await expect(discover("https://x.example", f)).rejects.toMatchObject({ code: "notXbpm" });
  });
  it("reads good metadata", async () => {
    const f = vi.fn().mockResolvedValue(json({ ...meta, code_challenge_methods_supported: ["S256"] }));
    expect((await discover("https://x.example", f)).token_endpoint).toBe(meta.token_endpoint);
  });
});

describe("authorizeUrl", () => {
  it("asks for the Outlook client with PKCE", () => {
    const u = new URL(authorizeUrl(meta, "https://p.example/auth.html", "st", "ch"));
    expect(u.searchParams.get("client_id")).toBe("xbpm-outlook");
    expect(u.searchParams.get("code_challenge_method")).toBe("S256");
    expect(u.searchParams.get("redirect_uri")).toBe("https://p.example/auth.html");
  });
});

describe("XbpmClient", () => {
  it("renews once for parallel calls (a reused refresh token would remove the grant)", async () => {
    const vault = memory();
    const refreshCalls: string[] = [];
    const f = vi.fn(async (url: string | URL | Request, init?: RequestInit) => {
      const u = String(url);
      if (u.endsWith("/oauth/token")) {
        refreshCalls.push(String(init?.body));
        await new Promise((r) => setTimeout(r, 10));
        return json({ access_token: "a2", refresh_token: "r2", expires_in: 900 });
      }
      return json({ items: [] });
    }) as unknown as typeof fetch;
    const c = new XbpmClient(meta, vault, f);
    await Promise.all([c.processes(), c.processes(), c.processes()]);
    expect(refreshCalls).toHaveLength(1);
    expect(vault.value).toBe("r2");
  });

  it("forgets the token when the server refuses the renewal", async () => {
    const vault = memory();
    const f = (async () => json({ error: { code: "invalid_grant", message: "x" } }, 400)) as unknown as typeof fetch;
    const c = new XbpmClient(meta, vault, f);
    await expect(c.processes()).rejects.toBeInstanceOf(AppError);
    expect(vault.value).toBeNull();
  });
});

describe("process form", () => {
  const p = {
    id: "1",
    name: "Odpowiedz",
    description: "Szkic odpowiedzi",
    mail: { subject: "temat", body: "tresc" },
    show_result: true,
    inputs: [
      { key: "temat", label: "T", type: "text", required: true },
      { key: "ton", label: "Ton", type: "choice", required: false },
      { key: "rek", label: "R", type: "record", required: false },
    ],
  };
  it("skips inputs the message fills and types it cannot show", () => {
    expect(formFields(p).map((f) => f.key)).toEqual(["ton"]);
  });
  it("searches without accents", () => {
    expect(filterProcesses([p], "ODPOWIEDZ")).toHaveLength(1);
    expect(filterProcesses([p], "faktura")).toHaveLength(0);
  });
  it("parses numbers with a comma", () => {
    expect(parseValue("number", "1,5")).toBe(1.5);
    expect(parseValue("number", "abc")).toBeUndefined();
  });
});

describe("dialog flow", () => {
  it("goes to XBPM, then exchanges the code once and only with the right state", async () => {
    const store = (() => {
      const m = new Map<string, string>();
      return { getItem: (k: string) => m.get(k) ?? null, setItem: (k: string, v: string) => void m.set(k, v), removeItem: (k: string) => void m.delete(k) } as unknown as Storage;
    })();
    const f = vi.fn(async (url: string | URL | Request) =>
      String(url).includes("well-known")
        ? json({ ...meta, code_challenge_methods_supported: ["S256"] })
        : json({ access_token: "a", refresh_token: "r", expires_in: 900 }),
    ) as unknown as typeof fetch;
    const go = await begin("?server=x.example", "https://p.example/auth.html", store, f);
    const state = new URL(go).searchParams.get("state")!;
    expect(isReturn(`?code=c&state=${state}`)).toBe(true);
    const bad = await finish("?code=c&state=zzz", "https://p.example/auth.html", store, f);
    expect(bad).toEqual({ ok: false, code: "login" });
    // the pending pair is gone after the first try
    expect(await finish(`?code=c&state=${state}`, "https://p.example/auth.html", store, f)).toEqual({ ok: false, code: "login" });
    await begin("?server=x.example", "https://p.example/auth.html", store, f);
    const st2 = JSON.parse(store.getItem("xbpm.pending")!).state as string;
    const ok = await finish(`?code=c&state=${st2}`, "https://p.example/auth.html", store, f);
    expect(ok).toMatchObject({ ok: true, server: "https://x.example" });
  });
});
