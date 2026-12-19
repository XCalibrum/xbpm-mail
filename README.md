# XBPM Mail

Run an [XBPM](https://xbpm.calibrum.pl) process on the message you have open in Outlook. The add-in lists the processes
your XBPM administrator marked "Available in applications → Mail", sends the subject, text, sender and attachment names
of the open message, follows the run and shows the result. "Reply with the result" opens a reply draft.

Works in new Outlook, Outlook on the web and classic Outlook (Mailbox requirement set 1.8). Gmail is planned in the
same repository.

## Install (Microsoft 365 administrator, once)

1. Download [`manifest.xml`](manifest.xml) (the same file for every company, it holds no server address).
2. Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps → Office Add-in → upload the file and
   choose who gets it.

A person can also add it for themselves (Outlook → Get Add-ins → My add-ins → Add a custom add-in → From file) when
the company allows it.

## Set up on the XBPM side (XBPM administrator)

1. Settings → System → External applications: switch the API on and the "Mail" channel on.
2. Add `https://xcalibrum.github.io/xbpm-mail/auth/auth.html` to the return addresses of the Outlook client and
   `https://xcalibrum.github.io` to the allowed CORS origins.
3. In a process, open "Available in applications", tick Mail and map the message parts to inputs.

The first time, each person types the address of their XBPM in the panel and signs in (browser dialog, OAuth 2.0 with
PKCE, no secret in the add-in). Access can be taken back in XBPM, "Connected applications".

## Privacy

The message goes only to the XBPM server the person typed, never to Calibrum or anyone else. The add-in has no
telemetry. The refresh token stays in the add-in's browser storage, the access token only in memory.

## Develop

```
npm install
npm run lint && npm test
npm run build     # static pages in dist/ (GitHub Pages)
```

Pushing to `main` builds and publishes the pages (`.github/workflows/pages.yml`). Sideload `manifest.xml` for tests.

## License

Apache License 2.0, see [LICENSE](LICENSE) and [NOTICE](NOTICE).
