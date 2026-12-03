# Troubleshooting

> Symptoms, likely causes and fixes, from deployment to the agent tools.

| Symptom | Likely cause | What to do |
|---|---|---|
| The Prisme.ai button does not appear | Propagation delay | Wait up to 24 hours, then restart the Office application. |
| | User not eligible | Check the user has a supported licence, an Exchange Online mailbox, and is assigned directly or through a top-level group. |
| | Add-ins disabled in the tenant | In Exchange Online PowerShell, `Get-OrganizationConfig \| fl AppsForOfficeEnabled` must return `True`. |
| | Unsupported Office version | See [Compatibility](requirements.md#compatibility). |
| Deployment fails in Integrated apps | Admin role activated through PIM | Use an account whose role is permanently active. |
| The pane opens but is blank, or shows "add-in error" | Task pane host unreachable or certificate not trusted | Open `https://<addin-host>/taskpane.html` in a browser on the same device. Fix the network path or certificate. |
| | `X-Frame-Options` on the task pane host (Office on the web) | Remove the header ([Step 1](installation.md#step-1--host-the-task-pane)). |
| The pane shows the header buttons but the chat area is blank | The instance refuses to be framed | Open the browser developer tools (Office on the web) and look for a `frame-ancestors` error. Add the refused origin to `EMBED_ALLOWED_ORIGINS` ([Step 2](installation.md#step-2--prepare-the-prismeai-instance)). |
| | Platform URL wrong or unreachable | Open `<platform-url>/embed/chat` in a browser on the same device. |
| The chat loads but messages fail | API URL wrong or blocked, or WebSocket blocked by a proxy | Check the API URL and the proxy rules. |
| | Agent not available anonymously | Check that the agent is published and Public, and the `--org` slug. |
| The message is sent and nothing comes back (anonymous) | The instance refused the anonymous session, and this version of the chat does not display the refusal | In the browser developer tools, read the response of the `messages/stream` and `login/anonymous` requests. Most often the task pane host is missing from the organization's allowed domains for anonymous access. |
| The pane returns to the connection form with "Could not reach the Prisme.ai API" (SSO) | The task pane host is not allowed by the API | Add it to `CORS_ADDITIONAL_ALLOWED_ORIGINS` on the api-gateway and restart it. |
| "The Prisme.ai instance refused the sign-in" (SSO) | Token exchange not enabled, wrong provider slug, or issuer mismatch | Check **Allow Token Exchange**, the slug, and that the provider's issuer is exactly `https://login.microsoftonline.com/<tenant-id>/v2.0`. |
| | "Invalid subject_token": the instance could not verify the Microsoft ID token | The api-gateway log gives the reason: see [Single sign-on refused: read the api-gateway log](single-sign-on.md#single-sign-on-refused-read-the-api-gateway-log). |
| | The ID token comes from another app registration | Use the client ID of the app registration configured on the SSO provider. |
| "This version of Office does not support single sign-on" | Office build without Nested App Authentication | Update Office, or use Office on the web. |
| Microsoft shows an error about the redirect URI or the application (SSO) | The `brk-multihub://` or `auth-redirect.html` redirect URI is missing, does not match the task pane host, or is declared under **Web** | Fix the Single-page application redirect URIs on the app registration. |
| "Error opening popup window" (SSO, Office on the web) | The browser blocks the sign-in windows | Allow pop-ups for the Office site and the task pane host, then click **Connect** again. |
| "interaction_in_progress" (SSO) | An earlier sign-in did not finish: a window was closed or blocked, the pane was reloaded during the sign-in, or **Connect** was clicked again while a sign-in was open. Reloading the pane does not clear it. | Close the browser tab of the document (Office on the web) or quit the Office application (desktop), open the document again, and click **Connect** once. |
| "Office.js did not load" (SSO) | `appsforoffice.microsoft.com` is blocked by a proxy or firewall | Open `https://appsforoffice.microsoft.com/lib/1/hosted/office.js` on the same device and allow it. |
| Users are signed in but appear as new, empty accounts (SSO) | The client ID belongs to a different app registration than the SSO provider's, or the ID token has no `email` claim | Use the provider's app registration and add the optional claims. |
| | With a provider for the add-in, the email it reads differs from the email of the users' accounts | Compare `preferred_username` (or `email`) in a user's ID token with their account's email, and adjust `attributesMapping` ([If your instance does not sign in with Entra ID](single-sign-on.md#if-your-instance-does-not-sign-in-with-entra-id)). |
| The connection form appears although the manifest was configured | The manifest was generated without `--agent` | Regenerate with the instance options and a higher `--version`. |
| The agent does not know the document | Empty document, or content not loaded yet | Click in the document, then ask again. Context is refreshed when the selection changes. |
| The agent answers about the previous email | The pane is not pinned (Outlook) | Pin the pane so it follows the selected message. |
| The agent says it cannot edit the document | No tools workspace configured | Install it on the instance and regenerate the manifests with `--tools`. |
| The agent does not use a tool added to `office-mcp`, or calls one that no longer exists | The agent keeps the tool list of an MCP server in a cache | Save the agent again in Agent Creator, then start a new conversation. |
| A tool fails with "unknown tool" or "Tool not found" | The task pane files and the `office-mcp` workspace are not from the same version | Update both: the files on the task pane host, and the workspace on the instance. |
| "No Office add-in attached" | The pane was closed, reloaded or still loading when the tool was called | Open the pane, wait for the chat, and ask again. |
| PowerPoint slides come back flagged `incomplete`, or a read is slow, right after opening a long presentation | PowerPoint on the web is still loading the far slides | Ask again a moment later. |
| PowerPoint on the web shows another slide for a moment while the agent reads | The read brings a slide PowerPoint has not loaded yet on screen, so that it loads | Nothing to do: the slides the user had selected are selected back once the read is done. |
| Users still see an old version after an update | Office cached the manifest or the pane | Check the manifest version was raised. Then [clear the Office cache](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/clear-cache) on the device. |
| A new conversation starts every time the pane is opened | The chat runs in a third-party iframe, and browsers isolate or clear its storage | Can happen in this version, depending on the browser or webview. |

On Windows, the pane runs in Microsoft Edge WebView2; on Mac, in Safari's
WebKit. On a device where WebView2 is managed by Windows Information Protection,
`msedgewebview2.exe` must be on the protected apps list.

For a refused single sign-on, the api-gateway log gives the exact reason: see
[Single sign-on refused: read the api-gateway log](single-sign-on.md#single-sign-on-refused-read-the-api-gateway-log).
