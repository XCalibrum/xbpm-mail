import type { MailPayload } from "../core/client";

/** The open message, read with Office.js (read mode). Null when no message is open. */
export async function readMessage(): Promise<MailPayload | null> {
  const item = Office.context.mailbox?.item as Office.MessageRead | undefined;
  if (!item || typeof item.subject !== "string") return null;
  const body = await new Promise<string>((resolve) => {
    item.body.getAsync(Office.CoercionType.Text, (r) => resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : ""));
  });
  const from = item.from;
  return {
    subject: item.subject,
    body,
    sender: from ? (from.displayName && from.displayName !== from.emailAddress ? `${from.displayName} <${from.emailAddress}>` : from.emailAddress) : "",
    attachments: (item.attachments ?? []).map((a) => a.name),
  };
}

/** Opens a reply form with the result as its text (the person reviews and sends it). */
export function replyWith(text: string): void {
  const item = Office.context.mailbox.item as Office.MessageRead | undefined;
  item?.displayReplyForm(text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/\n/g, "<br>"));
}
