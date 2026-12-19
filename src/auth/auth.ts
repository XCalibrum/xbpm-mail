import { translate, langFrom } from "../core/i18n";
import { AppError } from "../core/errors";
import { begin, finish, isReturn, type DialogResult } from "./flow";

const lang = langFrom(navigator.language);
const msg = document.getElementById("msg") as HTMLElement;

function send(result: DialogResult): void {
  Office.context.ui.messageParent(JSON.stringify(result));
}

Office.onReady(async () => {
  const redirect = `${location.origin}${location.pathname}`;
  try {
    if (isReturn(location.search)) {
      msg.textContent = "…";
      send(await finish(location.search, redirect, sessionStorage));
    } else {
      location.replace(await begin(location.search, redirect, sessionStorage));
    }
  } catch (err) {
    const code = err instanceof AppError ? err.code : "unknown";
    msg.textContent = translate(lang, `error.${code}`);
    send({ ok: false, code });
  }
});
