# Requirements

> Supported Office clients, and everything to collect before you install the add-in.

## Compatibility

| Client | Supported |
|---|---|
| Word, Excel, PowerPoint on the web | Yes |
| Word, Excel, PowerPoint on Windows (Microsoft 365 subscription, version 1704 or later) | Yes |
| Word, Excel, PowerPoint on Mac (version 15.34 or later) | Yes |
| Outlook on the web, new Outlook and classic Outlook on Windows, Outlook on Mac (Microsoft 365 subscription, Exchange Online mailbox) | Yes |
| Office 2016 / 2019 perpetual or volume-licensed | No |
| Outlook with POP3 / IMAP accounts, or Exchange on-premises mailboxes | No |
| Office and Outlook mobile apps | No |

The add-in has been validated against Microsoft's manifest schema. Test it in
your own environment with a pilot user ([Step 4](installation.md#step-4--pilot-with-one-user))
before a wide rollout.


## Before you begin

Collect or confirm every item below. Each one maps to a failure described in
[Troubleshooting](troubleshooting.md).

**Prisme.ai instance**

- [ ] **Platform URL**, e.g. `https://studio.your-company.com`
- [ ] **API URL**, e.g. `https://api.your-company.com/v2`
      (both are shown in the console under **Settings → Access Tokens**)
- [ ] **Agent ID** of the agent users will talk to (on the agent's page)
- [ ] A sign-in mode:
      - **Anonymous** — the agent accepts anonymous access. If your
        organization restricts it, note the **org slug**.
      - **Single sign-on** — users are identified by their Microsoft account.
        Requires that your instance already signs users in with Microsoft
        Entra ID through an OIDC provider. See
        [Optional — Single sign-on](single-sign-on.md).

**Hosting**

By default, the task pane is served by the Prisme.ai CDN
(`https://cdn-assets.prisme.ai/office/cdn`): nothing to host. To host it
yourself:

- [ ] An **HTTPS host** for the task pane, with a certificate trusted by user
      devices, e.g. `https://office.your-company.com`. Any static web server
      works. The host name must be **stable**: it is written into the manifest.

**Microsoft 365 tenant**

- [ ] An admin account with **Global Administrator**, or **Exchange
      Administrator** plus **Application Administrator**. The role must be
      permanently active: roles activated through Privileged Identity
      Management (PIM) are not recognized by the Integrated apps page.
- [ ] Users have a licence that includes **Exchange Online** and an active
      mailbox: Microsoft 365 Business Basic / Standard / Premium, Office 365
      E1 / E3 / E5 / F3, Microsoft 365 E3 / E5 / F3, or the Education /
      Government equivalents. Microsoft 365 Apps for business / enterprise
      alone are not enough.
- [ ] The directory is in, or federated to, **Microsoft Entra ID**.
- [ ] Target groups are **top-level** groups. Nested groups and
      non-mail-enabled security groups are not supported by Microsoft's
      deployment service.

**Network** — from every user device, over HTTPS (443):

- [ ] `appsforoffice.microsoft.com` (Microsoft's Office.js runtime)
- [ ] the task pane host (`cdn-assets.prisme.ai` with the Prisme.ai CDN)
- [ ] the Platform URL and the API URL, including WebSocket connections

**Workstation used to generate the manifests**

- [ ] Node.js 18 or later

