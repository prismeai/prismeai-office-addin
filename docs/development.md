# Development

> Run the task pane locally, test it, and find your way in the code.

```bash
npm run certs      # once: install a trusted localhost certificate
npm run manifest   # manifests pointing at https://localhost:3100
npm run serve      # serve the task pane over HTTPS on port 3100
npm run check      # syntax check
npm test           # unit tests (Node's built-in runner, no dependency)
npm run validate   # validate the manifests against Microsoft's schema
```

Then sideload `dist/manifest.xml` (see [Step 4](admin-guide/installation.md#step-4--pilot-with-one-user)),
or run `npx office-addin-debugging start dist/manifest.xml` for Office desktop.

There is no build step: the task pane is plain HTML and JavaScript.

Served from `localhost` or `127.0.0.1`, or with `debug=1` added to the task
pane URL, the pane runs in debug mode: each tool result carries a `diag` entry
with the time spent in Office. It is off on a production host.

Layout:

- `taskpane.html`, `taskpane.js` — the pane: connection form, sign-in, the chat
  iframe, the document context pushed to the agent, and the reception of the
  agent's tool calls (one at a time, with a time limit).
- `tools/` — what the tools do, one file per application (`word.js`,
  `excel.js`, `powerpoint.js`, `outlook.js`), `office.js` for what they share
  and `index.js` for the tools common to all applications and the table of
  every tool by name. Plain scripts loaded by `taskpane.html`, in that order.
- `scripts/manifest.mjs` — generates both XML manifests.
- `test/` — unit tests. `harness.mjs` loads the pane's scripts against in-memory
  documents that behave like the Office hosts (data only after `load` and
  `sync`, a rejected PowerPoint batch, a host that stops answering) and counts
  what is pulled out of the document, so a test can check that a tool stays
  cheap on a large file, not only that its answer is right.
- `vendor/` — `@azure/msal-browser` 5.26.0, unmodified: `lib/msal-browser.min.js`,
  `lib/popup-relay/msal-popup-relay.min.js` and
  `lib/redirect-bridge/msal-redirect-bridge.min.js` from the npm package, all
  three of the same version (licence alongside). Loaded only when single
  sign-on is enabled.
- `popup-relay.html`, `popup-relay.js`, `auth-redirect.html`, `auth-redirect.js` — sign-in on
  Office on the web, where Office does not broker it. A popup opened by the
  task pane's iframe cannot hand Microsoft's answer back (browsers partition
  its storage, and Microsoft's pages isolate their opener), so MSAL opens the
  relay page top-level, which opens Microsoft's window and relays the answer
  to the pane. `auth-redirect.html` is the redirect URI of that window.
- [`PREREQUIS.md`](../PREREQUIS.md) — internal design notes (French).
