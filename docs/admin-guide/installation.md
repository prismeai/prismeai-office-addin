# Installation

> Host the task pane, prepare the instance, generate the manifests, pilot, then deploy to your organization.

This guide is for administrators installing the add-in against a Prisme.ai
instance. Check the [Requirements](requirements.md) first.

## Step 1 — Host the task pane

The task pane is a set of static files. Use the copy that Prisme.ai serves on
its public CDN, or host your own.

### Default: the Prisme.ai CDN

Prisme.ai serves the task pane at:

```
https://cdn-assets.prisme.ai/office/cdn/taskpane.html
```

Nothing to host or update on your side. Use these values in the next steps:

| Where | Value |
|---|---|
| `--host` option of the manifests (Step 3) | `https://cdn-assets.prisme.ai/office/cdn` |
| Task pane origin in `CORS_ADDITIONAL_ALLOWED_ORIGINS` and `EMBED_ALLOWED_ORIGINS` (Step 2) | `https://cdn-assets.prisme.ai` |
| Allowed domains for anonymous access (Step 2) | `cdn-assets.prisme.ai` |
| Redirect URIs of the Entra app registration, single sign-on only ([Single sign-on](single-sign-on.md)) | `brk-multihub://cdn-assets.prisme.ai`<br>`https://cdn-assets.prisme.ai/office/cdn/auth-redirect.html` |
| Network allowlist of user devices ([Requirements](requirements.md)) | `cdn-assets.prisme.ai` |

The files on the CDN and the `office-mcp` workspace of your instance must be of
the same version ([Troubleshooting](troubleshooting.md)). If your instance does
not keep `office-mcp` up to date, or your security policy requires the task
pane on your own domain, host your own copy.

### Alternative: your own host

Publish these files from this repository, unchanged, at the root of your HTTPS
host:

```
taskpane.html
taskpane.js
tools/office.js  word.js  excel.js  powerpoint.js  outlook.js  index.js
icons/icon-16.png  icon-32.png  icon-64.png  icon-80.png  icon-128.png
popup-relay.html  popup-relay.js  auth-redirect.html  auth-redirect.js
vendor/msal-browser.min.js  msal-popup-relay.min.js  msal-redirect-bridge.min.js
```

The last two lines are used by single sign-on only: Microsoft's sign-in
library, and the sign-in windows of Office on the web.

`npm run package` builds a zip containing exactly these files in `dist/`. An
instance that has the `office-mcp` workspace also publishes them, at the version
of that workspace:
`https://api.your-company.com/v2/workspaces/office-mcp/assets/dist/public/office/<file>`
(its `VERSION.json` gives the commit of this repository).

Host them **outside the Prisme.ai instance**: the instance does not serve the
task pane, and its pages and workspace files refuse to be framed by Office. A
task pane on another origin than the chat also keeps the user's Prisme.ai
session out of its reach.

Server requirements:

- **HTTPS only**, with a certificate trusted by user devices. Office refuses
  plain HTTP and untrusted certificates.
- **Do not send `X-Frame-Options`**, and do not send a
  `Content-Security-Policy` with a restrictive `frame-ancestors`. Office on the
  web loads the pane inside an iframe.
- **Icons must be cacheable**: no `Cache-Control: no-cache` or `no-store` on
  `/icons/`.
- Do not cache `taskpane.html`, `taskpane.js` and `tools/` for long, so updates reach
  users quickly.

Example nginx server block:

```nginx
server {
  listen 443 ssl;
  server_name office.your-company.com;
  ssl_certificate     /etc/ssl/office.your-company.com.crt;
  ssl_certificate_key /etc/ssl/office.your-company.com.key;

  root /var/www/prismeai-office-addin;

  location /icons/ { add_header Cache-Control "public, max-age=86400"; }
  location /       { add_header Cache-Control "no-cache"; }
}
```

Check it:

```bash
curl -sI https://office.your-company.com/taskpane.html
# Expect: HTTP 200, no X-Frame-Options header
curl -sI https://office.your-company.com/icons/icon-32.png
# Expect: HTTP 200, content-type: image/png
```

## Step 2 — Prepare the Prisme.ai instance

1. **Agent access.** For single sign-on, confirm your users have access to the
   agent. For anonymous sign-in, all of the following must be true:

   - The agent is **published** and its visibility is **Public**.
   - **Anonymous access is enabled on the agent's organization**, with a role.
     Note the organization slug: it is the `--org` option in Step 3. Without
     it, the anonymous visitor belongs to no organization and the agent is
     refused.
   - If the organization restricts anonymous access to a list of **allowed
     domains**, that list contains the task pane host
     (`cdn-assets.prisme.ai` with the Prisme.ai CDN). The instance checks the
     host of the page that embeds the chat, which is the task pane.

2. **Framing.** The chat page `/embed/chat` must be allowed to load inside the
   task pane. Check what your console currently sends:

   ```bash
   curl -sI https://studio.your-company.com/embed/chat | grep -i content-security-policy
   ```

   - `frame-ancestors *` (the default): nothing to do.
   - `frame-ancestors 'self' …`: your instance sets `EMBED_ALLOWED_ORIGINS` on
     the console (platform) service. Add the task pane host **and** the Office
     on the web origins, because the browser checks every page in the framing
     chain, not only the task pane:

     ```
     EMBED_ALLOWED_ORIGINS=https://cdn-assets.prisme.ai,https://*.officeapps.live.com,https://*.office.com,https://*.cloud.microsoft,https://outlook.office.com,https://outlook.office365.com,https://your-tenant.sharepoint.com,https://your-tenant-my.sharepoint.com
     ```

     Restart the console service after changing it. The Microsoft origins above
     are a starting point: if the chat stays blank in Office on the web, the
     browser console names the exact origin that was refused (see
     [Troubleshooting](troubleshooting.md)). Office desktop only needs the task
     pane host.

3. **Single sign-on only: allow the task pane host on the API.** The task pane
   exchanges the Microsoft token itself, from its own origin. Add that origin
   (`https://cdn-assets.prisme.ai` with the Prisme.ai CDN) to
   `CORS_ADDITIONAL_ALLOWED_ORIGINS` on the api-gateway and restart it (on a
   Prisme.ai SaaS instance, ask Prisme.ai). See
   [Single sign-on](single-sign-on.md). Anonymous sign-in needs nothing.

4. **Document tools (optional).** For the agent to read beyond the beginning
   of a long document, search it, compute over a sheet and write into the
   document, install the `office-mcp` workspace on the instance and attach it
   to the agent (slug `slug:office-mcp`). See [Agent tools](agent-setup.md).
   Without it, the add-in is a chat that knows the beginning of the open
   document.

## Step 3 — Generate the manifests

From a clone of this repository:

```bash
npm run manifest -- \
  --host https://cdn-assets.prisme.ai/office/cdn \
  --instance https://studio.your-company.com \
  --api https://api.your-company.com/v2 \
  --agent <agent-id>

npm run validate
```

This writes `dist/manifest.xml` and `dist/manifest-outlook.xml`, and validates
both against Microsoft's schema. Both commands must end without error.

| Option | Required | Meaning |
|---|---|---|
| `--host` | Yes | HTTPS address of the folder serving the task pane: `https://cdn-assets.prisme.ai/office/cdn` with the Prisme.ai CDN, or your own host (Step 1). |
| `--instance` | Recommended | Platform URL. |
| `--api` | Recommended | API URL. |
| `--agent` | Recommended | Agent ID. |
| `--org` | No | Org slug, if anonymous access requires it. |
| `--tools` | No | Office tools workspace slug. Omit to disable the document tools. |
| `--auth` | No | `anonymous` (default) or `sso`. |
| `--sso-provider` | With `--auth sso` | Slug of the Entra ID SSO provider on the instance. |
| `--sso-client-id` | With `--auth sso` | Application (client) ID of the Entra app. |
| `--sso-tenant` | With `--auth sso` | Directory (tenant) ID. |
| `--name` | No | Display name in Office (default `Prisme.ai`). |
| `--version` | No | Manifest version, four numbers, `1.0.0.0` or higher. |

The instance options are written into the task pane URL inside the manifest.
They pre-fill the connection form and **lock** it for every user. If you omit
them, each user is asked for the Platform URL, API URL and Agent ID on first
launch.

> These values are readable by every user the add-in is assigned to. **Never
> put a token, password or API key in them.**


## Optional — Single sign-on

With single sign-on, users are identified by the Microsoft account they use in
Office, and the agent runs with their own identity and permissions. It needs an
Entra ID app registration, a setting on the instance's SSO provider, and extra
options in Step 3. Follow [Single sign-on](single-sign-on.md), then come back to
Step 4.

## Step 4 — Pilot with one user

Deploy to yourself first, using the same procedure as
[Step 5](#step-5--deploy-to-the-organization) with only your own account as the
audience. Then run the checks in [Step 6](#step-6--verify) in each application
your users rely on, on desktop and on the web.

The manifests always carry the same add-in ID. If the add-in is already
deployed, uploading another manifest in **Integrated apps** replaces it for
every user it is assigned to. To pilot a different setup next to it (another
host or instance, for example), give the generated manifest a new `<Id>` (any
new GUID) and a different `--name`.

To try a manifest without an admin deployment, sideload it yourself. The
procedure below uses Office on the web, which needs nothing installed. The
task pane must be reachable from your browser (your hosted URL, or
`npm run serve` for a local manifest).

### Word, Excel and PowerPoint

These three applications share one file: `dist/manifest.xml`.

1. Open a document in Word on the web, a workbook in Excel on the web, or a
   presentation in PowerPoint on the web.
2. On the **Home** tab, select **Add-ins → More Add-ins → My Add-ins → Upload
   My Add-in**.
3. Choose `dist/manifest.xml`.
4. The **Prisme.ai** button appears on the **Home** tab.

Repeat these steps **in each application**: a manifest uploaded in Word is not
available in Excel or PowerPoint. The upload is kept in the browser, so it has
to be done again in another browser or after clearing site data.

### Outlook

Outlook uses its own file: `dist/manifest-outlook.xml`.

1. Open <https://aka.ms/olksideload>. Outlook on the web opens with the
   **Add-Ins for Outlook** dialog.
2. Select **My add-ins → Custom Addins → Add a custom add-in → Add from File**.
3. Choose `dist/manifest-outlook.xml`.
4. Open an email: the **Prisme.ai** button is in the message ribbon, or under
   **Apps**.

This requires an Exchange Online mailbox (Microsoft 365). It does not work with
IMAP or POP accounts.

### What to try in each application

| Application | Document context | Agent tools |
|---|---|---|
| Word | *"Summarize this document."* | *"Give me the outline of this document"*, *"Where is the penalty clause?"*, then *"Add a conclusion at the end."* |
| Excel | *"Summarize this sheet."* | *"Which sheets does this workbook contain?"*, *"What is the total amount per region?"*, then *"Write this table starting at B2."* |
| PowerPoint | *"Summarize this presentation."* | *"What is on slide 2?"*, *"Rewrite the title of slide 2"*, then *"Add a slide after slide 2 with the same design."* |
| Outlook, reading an email | *"What is this email about?"* | *"Prepare a reply"*, then *"Create a meeting tomorrow at 10 with the sender"*: an unsent form must open each time. |
| Outlook, writing an email | Select some text, then the **quote** button. | *"Insert a closing sentence."* |

In every application, also select some text or cells, select the **quote**
button at the top of the pane, and check the selection appears in the message
box.

Keep in mind while testing:

- **Keep the pane open** while a tool runs. Otherwise the agent waits 30 seconds,
  then reports that no add-in is attached.
- **In Outlook, pin the pane.** Otherwise the agent keeps answering about the
  previous email when you open another one.
- **The agent tools need the `office-mcp` workspace** (see
  [Agent tools](agent-setup.md)). If the document context works but a tool
  fails, check first that `office-mcp` is imported on the instance and added to
  the agent as an MCP server.
- **In PowerPoint, name the slide** ("slide 4"): the add-in cannot tell which
  slide is on screen.
- Only these four applications are supported. The pane behaves as a plain chat
  in any other Office application, and the Office mobile apps are not
  supported.

For the desktop applications, follow Microsoft's guides:
[sideload an Office Add-in](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)
and
[sideload an Outlook add-in](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing).
The wording of these menus changes over time; Microsoft's guides are the
reference.

## Step 5 — Deploy to the organization

Do this **twice**: once with `manifest.xml`, once with `manifest-outlook.xml`.

1. Sign in to the [Microsoft 365 admin center](https://admin.microsoft.com).
2. Go to **Settings → Integrated apps**.
3. Select **Upload custom apps**, and choose **Office Add-in** as the app type.
4. Choose the option to upload a manifest file from your device, and select
   the file. Upload the file rather than giving its URL.
5. Choose who gets the add-in: yourself only, specific users or groups, or the
   entire organization.
6. Review the summary and finish the deployment.

The wording of these screens changes over time; Microsoft's reference is
[Get started with the integrated apps portal](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/test-and-deploy-microsoft-365-apps).

The add-in can take **up to 24 hours** to reach every assigned user. Users may
need to restart the Office application.

**Sovereign and government clouds** (GCC, GCC High, DoD, 21Vianet) do not have
the Integrated apps page. Use **Settings → Add-ins → Deploy Add-in → Upload
custom apps** instead
([Centralized Deployment](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-of-add-ins)).

## Step 6 — Verify

As an assigned user:

1. **Word, Excel or PowerPoint** — open a document. A **Prisme.ai** button
   appears on the **Home** tab. Select it: the pane opens and shows the chat
   (or the connection form, if the manifest carries no instance options).
2. Ask *"Summarize this document."* The answer must reflect the content of the
   open file.
3. Select some text, select the **quote** button at the top of the pane, and
   check the selection appears in the message box.
4. **Outlook** — open an email, select the **Prisme.ai** button in the message
   ribbon (or under **Apps**), and ask *"What is this email about?"*
5. If single sign-on is enabled, the chat opens without any sign-in prompt
   (Microsoft may ask for consent once), and the conversation appears under the
   user's own account on the instance.
6. If the document tools are enabled, ask the agent to insert a sentence at the
   cursor and confirm it appears in the document.

