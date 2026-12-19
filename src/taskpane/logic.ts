import type { MailProcess, ProcessField } from "../core/client";

/** Processes whose name or description contains the typed text (case and accents ignored). */
export function filterProcesses(items: MailProcess[], query: string): MailProcess[] {
  const fold = (s: string) => s.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase();
  const q = fold(query.trim());
  return q ? items.filter((p) => fold(`${p.name} ${p.description}`).includes(q)) : items;
}

const FORM_TYPES = new Set(["text", "textarea", "number", "date", "boolean", "choice", "amount"]);

/** Inputs the person fills in: those the message does not fill already, of a type a small form can show. */
export function formFields(p: MailProcess): ProcessField[] {
  const mapped = new Set(Object.values(p.mail ?? {}));
  return p.inputs.filter((f) => !mapped.has(f.key) && FORM_TYPES.has(f.type));
}

export function parseValue(type: string, raw: string): unknown {
  if (raw === "") return undefined;
  if (type === "number" || type === "amount") {
    const n = Number(raw.replace(",", "."));
    return Number.isFinite(n) ? n : undefined;
  }
  return raw;
}
