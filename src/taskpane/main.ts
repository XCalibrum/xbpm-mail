import { XbpmClient, finished, type MailPayload, type MailProcess, type ProcessField, type Run } from "../core/client";
import { AppError } from "../core/errors";
import { langFrom, translate, type Lang } from "../core/i18n";
import { discover, normalizeServer } from "../core/oauth";
import type { DialogResult } from "../auth/flow";
import { readMessage, replyWith } from "./mail";
import { filterProcesses, formFields, parseValue } from "./logic";


const lang: Lang = langFrom(Office.context?.displayLanguage ?? navigator.language);
const t = (key: string, params?: Record<string, string>) => translate(lang, key, params);
const app = document.getElementById("app") as HTMLElement;

const SERVER = "xbpm.server";
const REFRESH = "xbpm.refresh";
const vault = {
  load: () => localStorage.getItem(REFRESH),
  save: (token: string | null) => (token === null ? localStorage.removeItem(REFRESH) : localStorage.setItem(REFRESH, token)),
};

let client: XbpmClient | null = null;
let processes: MailProcess[] | null = null;
let error = "";
let serverText = localStorage.getItem(SERVER) ?? "";

type Child = Node | string | null | false | undefined;
function h<K extends keyof HTMLElementTagNameMap>(tag: K, props: Record<string, unknown> = {}, ...kids: Child[]): HTMLElementTagNameMap[K] {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k.startsWith("on") && typeof v === "function") el.addEventListener(k.slice(2).toLowerCase(), v as EventListener);
    else if (v !== undefined && v !== false) (el as unknown as Record<string, unknown>)[k] = v;
  }
  for (const kid of kids) if (kid) el.append(kid);
  return el;
}

const show = (...nodes: Child[]) => {
  app.replaceChildren(...nodes.filter((n): n is Node | string => Boolean(n)).map((n) => (typeof n === "string" ? document.createTextNode(n) : n)));
};

function fail(err: unknown): void {
  const e = err instanceof AppError ? err : null;
  error = e ? t(`error.${e.code}`, e.params) : t("error.unknown");
  if (e?.code === "signedOut") client = null;
  void render();
}

async function connect(server: string): Promise<XbpmClient> {
  return new XbpmClient(await discover(server), vault);
}

function signIn(): void {
  const server = normalizeServer(serverText);
  if (!server) return fail(new AppError("badServer"));
  localStorage.setItem(SERVER, server);
  serverText = server;
  const url = new URL("../auth/auth.html", location.href);
  url.searchParams.set("server", server);
  Office.context.ui.displayDialogAsync(url.href, { height: 70, width: 35 }, (res) => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) return fail(new AppError("login"));
    const dialog = res.value;
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
      dialog.close();
      try {
        const result = JSON.parse((arg as { message: string }).message) as DialogResult;
        if (!result.ok) throw new AppError(result.code);
        client = await connect(result.server);
        client.accept(result.tokens);
        error = "";
        processes = null;
        await render();
      } catch (err) {
        fail(err);
      }
    });
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => fail(new AppError("login")));
  });
}

function loginView(): void {
  const input = h("input", { type: "text", value: serverText, placeholder: "xbpm.company.com", autocomplete: "off", spellcheck: false });
  input.addEventListener("input", () => (serverText = input.value));
  input.addEventListener("keydown", (e) => e.key === "Enter" && signIn());
  show(
    h("label", {}, t("server.label"), input, h("span", { className: "hint" }, t("server.hint"))),
    h("div", { className: "row" }, h("button", { onClick: signIn }, t("signin"))),
    error && h("p", { className: "error", role: "alert" }, error),
  );
}

async function listView(c: XbpmClient, message: MailPayload | null): Promise<void> {
  processes ??= await c.processes();
  const list = h("div", { className: "row", style: "display:grid;gap:6px" });
  const search = h("input", { type: "search", placeholder: t("search"), ariaLabel: t("search") });
  const draw = () => {
    list.replaceChildren(
      ...filterProcesses(processes ?? [], search.value).map((p) =>
        h("button", { className: "item ghost", onClick: () => formView(c, p, message!) }, h("strong", {}, p.name), p.description && h("small", {}, p.description)),
      ),
    );
  };
  search.addEventListener("input", draw);
  draw();
  show(
    h("div", { className: "row" }, h("button", { className: "ghost", onClick: () => void c.signOut().then(() => ((processes = null), render())) }, t("signout"))),
    !message && h("p", { className: "muted" }, t("nomsg")),
    message && processes.length === 0 && h("p", { className: "muted" }, t("empty")),
    message && processes.length > 0 && search,
    message && list,
    error && h("p", { className: "error", role: "alert" }, error),
  );
}

function fieldInput(f: ProcessField): { node: HTMLElement; read: () => unknown } {
  const id = `f-${f.key}`;
  let control: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;
  if (f.type === "textarea") control = h("textarea", { id, rows: 4 });
  else if (f.type === "choice" && f.options) {
    control = h("select", { id }, h("option", { value: "" }, ""), ...f.options.map((o) => h("option", { value: o.key }, o.label)));
  } else if (f.type === "boolean") control = h("input", { id, type: "checkbox", style: "width:auto" });
  else control = h("input", { id, type: f.type === "number" || f.type === "amount" ? "number" : f.type === "date" ? "date" : "text" });
  if (f.default !== undefined && f.type !== "boolean") control.value = String(f.default);
  const node = h("label", {}, f.label + (f.required ? " *" : ""), control, f.help && h("span", { className: "hint" }, f.help));
  return { node, read: () => (control instanceof HTMLInputElement && control.type === "checkbox" ? control.checked : parseValue(f.type, control.value)) };
}

function formView(c: XbpmClient, p: MailProcess, message: MailPayload): void {
  const fields = formFields(p).map((f) => ({ f, ...fieldInput(f) }));
  const go = async () => {
    const values: Record<string, unknown> = {};
    for (const { f, read } of fields) {
      const v = read();
      if (v !== undefined && v !== "") values[f.key] = v;
    }
    if (fields.some(({ f }) => f.required && f.type !== "boolean" && values[f.key] === undefined)) {
      error = t("required");
      return formView(c, p, message);
    }
    error = "";
    try {
      await followRun(c, p, await c.start(p.id, message, values));
    } catch (err) {
      fail(err);
    }
  };
  if (fields.length === 0) return void go();
  show(
    h("strong", {}, p.name),
    ...fields.map((x) => x.node),
    error && h("p", { className: "error", role: "alert" }, error),
    h("div", { className: "row" }, h("button", { onClick: go }, t("run")), h("button", { className: "ghost", onClick: () => ((error = ""), void render()) }, t("back"))),
  );
}

async function followRun(c: XbpmClient, p: MailProcess, first: Run): Promise<void> {
  let run = first;
  while (!finished(run.status) && !run.waiting_for_human) {
    show(h("strong", {}, p.name), h("p", { role: "status" }, t("running")));
    await new Promise((r) => setTimeout(r, 2000));
    run = await c.run(run.id);
  }
  const text = run.result || run.summary || "";
  const copy = h("button", { className: "ghost" }, t("copy"));
  copy.addEventListener("click", () => void navigator.clipboard.writeText(text).then(() => (copy.textContent = t("copied"))));
  show(
    h("strong", {}, p.name),
    h("p", { role: "status" }, run.error ? `${t("failed")}: ${run.error}` : run.waiting_for_human ? t("waiting") : t("done")),
    p.show_result && text && h("pre", {}, text),
    h(
      "div",
      { className: "row" },
      text && h("button", { onClick: () => replyWith(text) }, t("reply")),
      text && copy,
      h("a", { href: run.url, target: "_blank", rel: "noopener noreferrer" }, t("open")),
      h("button", { className: "ghost", onClick: () => void render() }, t("back")),
    ),
  );
}

async function render(): Promise<void> {
  try {
    if (!client && vault.load() && serverText) client = await connect(serverText);
    if (!client?.signedIn) return loginView();
    await listView(client, await readMessage());
  } catch (err) {
    fail(err);
  }
}

Office.onReady(() => {
  Office.context.mailbox?.addHandlerAsync(Office.EventType.ItemChanged, () => void render());
  void render();
});
