/** Two languages. To add one: put its code in `LANGS` and add its table. */
export const LANGS = ["pl", "en"] as const;
export type Lang = (typeof LANGS)[number];

const TABLES: Record<Lang, Record<string, string>> = {
  en: {
    "server.label": "XBPM address",
    "server.hint": "The address you open XBPM at, for example xbpm.company.com",
    "signin": "Sign in",
    "signout": "Sign out",
    "search": "Search processes",
    "empty": "No process is available in Outlook. Ask your XBPM administrator.",
    "nomsg": "Open a message to run a process on it.",
    "run": "Run",
    "back": "Back",
    "running": "Working…",
    "done": "Done",
    "failed": "The run failed",
    "waiting": "Waiting for a decision in XBPM",
    "open": "Open in XBPM",
    "reply": "Reply with the result",
    "copy": "Copy",
    "copied": "Copied",
    "required": "Required",
    "yes": "Yes",
    "error.network": "Cannot reach {server}. Check the address, or ask the administrator to allow this add-in in XBPM settings.",
    "error.disabled": "The XBPM API for applications is switched off.",
    "error.notXbpm": "This address does not look like XBPM.",
    "error.badServer": "Type the address of your XBPM.",
    "error.signedOut": "Sign in again.",
    "error.http": "The server answered with an error ({status}).",
    "error.server.message": "{message}",
    "error.login": "Sign in was not completed.",
    "error.unknown": "Something went wrong.",
  },
  pl: {
    "server.label": "Adres XBPM",
    "server.hint": "Adres, pod którym otwierasz XBPM, na przykład xbpm.firma.pl",
    "signin": "Zaloguj",
    "signout": "Wyloguj",
    "search": "Szukaj procesu",
    "empty": "Żaden proces nie jest dostępny w Outlooku. Zapytaj administratora XBPM.",
    "nomsg": "Otwórz wiadomość, żeby uruchomić na niej proces.",
    "run": "Uruchom",
    "back": "Wstecz",
    "running": "Pracuję…",
    "done": "Gotowe",
    "failed": "Przebieg zakończył się błędem",
    "waiting": "Czeka na decyzję w XBPM",
    "open": "Otwórz w XBPM",
    "reply": "Odpowiedz wynikiem",
    "copy": "Kopiuj",
    "copied": "Skopiowano",
    "required": "Wymagane",
    "yes": "Tak",
    "error.network": "Nie można połączyć z {server}. Sprawdź adres albo poproś administratora o dopuszczenie dodatku w ustawieniach XBPM.",
    "error.disabled": "API XBPM dla aplikacji jest wyłączone.",
    "error.notXbpm": "Ten adres nie wygląda na XBPM.",
    "error.badServer": "Wpisz adres swojego XBPM.",
    "error.signedOut": "Zaloguj się ponownie.",
    "error.http": "Serwer odpowiedział błędem ({status}).",
    "error.server.message": "{message}",
    "error.login": "Logowanie nie zostało dokończone.",
    "error.unknown": "Coś poszło nie tak.",
  },
};

export function langFrom(tag: string | undefined | null): Lang {
  return (tag ?? "").toLowerCase().startsWith("pl") ? "pl" : "en";
}

export function translate(lang: Lang, key: string, params: Record<string, string> = {}): string {
  const text = TABLES[lang][key] ?? TABLES.en[key] ?? key;
  return text.replace(/\{(\w+)\}/g, (_m, name: string) => params[name] ?? "");
}
