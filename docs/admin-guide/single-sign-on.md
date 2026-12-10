# Single sign-on

> Identify users by the Microsoft account they use in Office, through your instance's Entra ID provider.

With single sign-on, the add-in uses the Microsoft account the user is already
signed in with in Office. In desktop Office there is no sign-in window: Office
hands the add-in a Microsoft ID token. In Office on the web, clicking
**Connect** opens a small Prisme.ai window: the user clicks **Continue**, and
Microsoft's sign-in window opens (it closes by itself if the user is already
signed in to Microsoft). The sign-in is then reused as long as the browser tab
stays open. Your instance exchanges the ID token for a
Prisme.ai session for that user, and the agent runs with the user's own
identity and permissions.

## Requirements

- Your instance has an **OIDC** SSO provider that points at **Microsoft Entra
  ID**, in the tenant your users sign in to Office with. It is declared in AI
  Governance or in the api-gateway's `authProviders.config.yml`. If users sign
  in to your instance another way (another identity provider, even one that
  federates Entra ID, SAML, or the Azure sign-in configured through the
  api-gateway's `AZURE_AD_*` environment variables), add a provider for the
  add-in: see
  [If your instance does not sign in with Entra ID](#if-your-instance-does-not-sign-in-with-entra-id).
- The **api-gateway** can reach `https://login.microsoftonline.com`, directly or
  through a proxy: it downloads Entra ID's signing keys from there to check the
  tokens the add-in sends.
- A Prisme.ai version that provides the token exchange endpoint
  (`POST /v2/login/token-exchange`) and the **Allow Token Exchange** option on
  SSO providers.
- An up-to-date Microsoft 365 build of Office. Single sign-on relies on
  Office's Nested App Authentication; on a build without it, the pane reports
  that Office must be updated.

## 1. Entra ID — extend the app registration your instance already uses

Use the **same app registration** as the instance's SSO provider. Entra issues
a different user identifier to each app registration, and your instance matches
users on that identifier first: with a separate registration, users would only
be found by their email address. If the instance does not sign in with Entra
ID, use the app registration of the provider you add for the add-in
([below](#if-your-instance-does-not-sign-in-with-entra-id)).

1. In the [Microsoft Entra admin center](https://entra.microsoft.com), open
   **App registrations** and select the application used by Prisme.ai SSO.
2. Under **Authentication**, add the platform **Single-page application** with
   these two redirect URIs — the task pane host, without `https://` for desktop
   Office, and the sign-in landing page for Office on the web:

   ```
   brk-multihub://cdn-assets.prisme.ai
   https://cdn-assets.prisme.ai/office/cdn/auth-redirect.html
   ```

   These are the values for the Prisme.ai CDN. With your own host, use its
   host name and the address of its `auth-redirect.html`, for example
   `brk-multihub://office.your-company.com` and
   `https://office.your-company.com/auth-redirect.html`.

   They must be of type **Single-page application**, not **Web**.

3. Under **API permissions**, confirm the Microsoft Graph delegated permissions
   **User.Read**, **openid** and **profile** are present, and grant admin
   consent. Without it, users are prompted, or blocked with "Need admin
   approval" in tenants where users cannot consent themselves.
4. Under **Token configuration**, add the optional **ID** token claims
   `email`, `given_name` and `family_name` if they are not there yet. Your
   instance reads the user's email and name from the ID token.
5. Note the **Application (client) ID** and the **Directory (tenant) ID**.

## 2. Prisme.ai — allow token exchange on the SSO provider

Open the SSO provider where it is declared: in the console (AI Governance →
SSO), or in the api-gateway's `authProviders.config.yml`, under the provider's
`config`. A change to the file takes effect when the api-gateway restarts.

1. Check that the issuer (**Issuer** in the console, `issuer` in the file) is
   `https://login.microsoftonline.com/<tenant-id>/v2.0`, with your tenant ID.
   This is the issuer of the ID tokens the add-in obtains. If your provider is
   configured with a different issuer (for example the older
   `https://sts.windows.net/<tenant-id>/`), do not change it on a production
   instance without testing web sign-in first: contact Prisme.ai.
2. Turn on **Allow Token Exchange** (`allowTokenExchange: true` in the file).
   The issuer is then required: in the console the provider cannot be saved
   without it, and a provider in the file is skipped at startup, which also
   stops web sign-in through it.
3. Leave the token exchange audiences empty (no `tokenExchangeAudiences` in the
   file): the provider's own client ID is accepted, which is the app
   registration above.
4. Note the provider's **slug** (in the file, its key under `providers:`).

See [Token Exchange](https://docs.prisme.ai/self-hosting/entreprise/authentication#token-exchange-headless-clients)
in the Prisme.ai documentation.

## 3. API gateway — allow the task pane host to call the API

The exchange is called from the task pane, so its origin must be allowed by
the API. Add it to the `CORS_ADDITIONAL_ALLOWED_ORIGINS` environment variable
of the **api-gateway** service (comma-separated), then restart the service:

```
CORS_ADDITIONAL_ALLOWED_ORIGINS=https://cdn-assets.prisme.ai
```

This is the origin of the Prisme.ai CDN; with your own host, use its origin
(for example `https://office.your-company.com`). Keep the values already in
the variable. On a Prisme.ai SaaS instance, ask Prisme.ai.

The api-gateway also calls `https://login.microsoftonline.com` to download
Entra ID's signing keys (and, for browser sign-in through the provider, to
redeem the sign-in code). If it reaches the internet through a proxy, set
`HTTPS_PROXY` on the api-gateway, with the internal hosts it must reach
directly in `NO_PROXY`. A proxy that only serves internal resources is not
enough: it must also forward `login.microsoftonline.com`.

## 4. Generate the manifests with the SSO options

```bash
npm run manifest -- \
  --host https://cdn-assets.prisme.ai/office/cdn \
  --instance https://studio.your-company.com \
  --api https://api.your-company.com/v2 \
  --agent <agent-id> \
  --auth sso \
  --sso-provider <provider-slug> \
  --sso-client-id <application-client-id> \
  --sso-tenant <directory-tenant-id>
```

None of these values is a secret.

## If your instance does not sign in with Entra ID

Office only ever gives the add-in an **Entra ID** token, and the instance checks
it against the provider named in the manifest. If that provider is another
identity provider, for example a corporate one, even one that federates Entra ID
behind it, the check cannot succeed: the token is not signed by that provider.
Add a second OIDC provider that points at Entra ID, used by the add-in. Users
keep signing in to the instance as they do today.

```yaml
providers:
  <existing-provider>:
    # … unchanged
  entra-addin:                     # any slug: it is the one passed to --sso-provider
    name: Microsoft                # label of its button on the sign-in page
    type: oidc
    config:
      client_id: "<application-client-id>"
      authorization_endpoint: "https://login.microsoftonline.com/<tenant-id>/oauth2/v2.0/authorize"
      token_endpoint: "https://login.microsoftonline.com/<tenant-id>/oauth2/v2.0/token"
      jwks_uri: "https://login.microsoftonline.com/<tenant-id>/discovery/v2.0/keys"
      issuer: "https://login.microsoftonline.com/<tenant-id>/v2.0"
      allowTokenExchange: true
    attributesMapping:
      email: preferred_username
```

- **Accounts.** The first time a user connects from the add-in, the instance
  looks for an account with the same email and links their Entra ID identity
  to it, so they find their conversations and organizations. Without an
  `email` claim in the ID token (Step 1), `attributesMapping` takes the email
  from `preferred_username`, the user's Entra sign-in name. Check on one user
  that it equals the email of their account on the instance: otherwise every
  user gets a new, empty account. If it differs, add the `email` optional claim
  (Step 1) and remove `attributesMapping`.
- **New users.** A provider in `authProviders.config.yml` adds no one to an
  organization. If users without an account yet must join one, declare this
  provider in AI Governance → SSO instead.
- **Sign-in page.** Every enabled provider without `domains` is shown as a
  button on the sign-in page, so this one is too. For that button to work,
  add the **Web** redirect URI `https://api.your-company.com/v2/login/callback`
  to the app registration and a `client_secret` to the provider. The add-in
  itself needs neither. Do not give this provider `domains` that match your
  users' email domains: users who type their email on the sign-in page would
  be sent to it instead of the usual provider.

## Single sign-on refused: read the api-gateway log

When the instance refuses the sign-in, the pane only shows "Invalid
subject_token". The reason is in the api-gateway log, in the warning just
before the `POST /v2/login/token-exchange` request answered `401`:

```bash
kubectl logs deploy/prismeai-api-gateway --since=10m | grep -E "Could not verify JWT|JWKS"
```

| Warning | Cause | What to do |
|---|---|---|
| `Could not verify JWT` with `jwt audience invalid` | The ID token was issued for another app registration than the provider's `client_id` | Use the provider's client ID in `--sso-client-id`, or the other way round. |
| `Could not verify JWT` with `jwt issuer invalid` | The provider's `issuer` is not exactly the token's | Set `https://login.microsoftonline.com/<tenant-id>/v2.0`: tenant ID rather than domain name, `v2.0`, no trailing `/`. |
| `Could not verify JWT` with `jwt expired` or `jwt not active` | The api-gateway server's clock is wrong | Synchronize its clock. |
| `does not have specified kid`, alone | The provider is not Entra ID, or its `jwks_uri` points at another tenant | Add a provider for the add-in ([If your instance does not sign in with Entra ID](#if-your-instance-does-not-sign-in-with-entra-id)), or fix `jwks_uri`. |
| `Error raised while loading IdP JWKS`, followed by `does not have specified kid` | The api-gateway cannot reach `login.microsoftonline.com` | Allow it, directly or through the proxy ([Step 3 of single sign-on](#3-api-gateway--allow-the-task-pane-host-to-call-the-api)). |
| `Error raised while loading IdP JWKS` with `wrong version number` | The api-gateway goes through a proxy that answers in several parts, for example tinyproxy chained to another proxy. The api-gateway's proxy support misreads that answer, while `curl` works. | On the api-gateway, replace `HTTP_PROXY`, `HTTPS_PROXY` and `NO_PROXY` with the same variables in lowercase (`http_proxy`, `https_proxy`, `no_proxy`), add `NODE_USE_ENV_PROXY=1` (Node.js 22.21 or later in the image), and restart it. Node.js's own proxy support then reads the answer correctly. If an error remains, it now names the proxy's answer: most often the proxy refuses `login.microsoftonline.com`. |

To read the ID token itself, open the browser developer tools in Office on the
web, select the `token-exchange` request, and decode its `subject_token` with a
JWT decoder that runs in the browser, such as `jwt.ms`. Compare `aud` with the
provider's `client_id` and `iss` with its `issuer`. The token is a credential
until it expires: do not share it.

The same log shows browser sign-in through the provider failing at
`/v2/login/callback` with `AADSTS7000218` when the provider has no
`client_secret`. The add-in does not need one; browser sign-in does.

