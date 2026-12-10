# Prisme.ai for Microsoft 365

> Status: **Preview** (v0.x).

A Microsoft 365 add-in that opens a Prisme.ai agent in a pane next to the
document or email you are working on, in **Word, Excel, PowerPoint and
Outlook** (Windows, Mac and web). The agent knows the open document, the
selection or the open message, and — when its tools are enabled — works in it:
find a passage in a long document, compute over a large sheet, rewrite a
paragraph or a slide, fill an Excel range, prepare a reply or a meeting.

[![Video: the Prisme.ai agent at work in Word, Excel, PowerPoint and Outlook](docs/media/usage-video.png)](docs/media/usage-video-en.mp4)

▶ **[Watch the usage video](docs/media/usage-video-en.mp4)** (under two minutes, in English) ·
[Version française](docs/media/usage-video-fr.mp4)

## Documentation

| | |
|---|---|
| **[User guide](docs/user-guide/overview.md)** | Open the pane, ask about your document, work in [Word](docs/user-guide/word.md), [Excel](docs/user-guide/excel.md), [PowerPoint](docs/user-guide/powerpoint.md) and [Outlook](docs/user-guide/outlook.md). [FAQ](docs/user-guide/faq.md). |
| **[Administrator guide](docs/admin-guide/overview.md)** | [Requirements](docs/admin-guide/requirements.md), [installation](docs/admin-guide/installation.md) against a Prisme.ai instance, [single sign-on](docs/admin-guide/single-sign-on.md), [troubleshooting](docs/admin-guide/troubleshooting.md). |
| **[Agent builder guide](docs/admin-guide/agent-setup.md)** | Instructions, the `office-mcp` document tools, permissions, [tools reference](docs/admin-guide/tools-reference.md). |
| **[Security](docs/admin-guide/security.md)** | What the add-in reads, where it goes, what it can change. [Known limitations](docs/admin-guide/limitations.md). |
| **[Development](docs/development.md)** | Run the task pane locally, tests, code layout. |

All pages: [docs/](docs/README.md).

## How it works

```
Office (Word / Excel / PowerPoint / Outlook)
 └─ task pane ── https://<addin-host>/taskpane.html      static files, this repo
     └─ iframe ── https://<platform-url>/embed/chat      your Prisme.ai instance
                     └─ API calls ── https://<api-url>   your Prisme.ai instance
```

The task pane is a thin shell of static files: it reads the document through
Office.js, hands that context to the Prisme.ai chat loaded from your instance,
and runs the agent's tools in the document. The add-in has no backend of its
own and sends nothing to third parties. See the
[technical overview](docs/admin-guide/overview.md).

## Compatibility

| Client | Supported |
|---|---|
| Word, Excel, PowerPoint on the web, Windows and Mac (Microsoft 365) | Yes |
| Outlook on the web, new and classic Outlook on Windows, Outlook on Mac (Exchange Online mailbox) | Yes |
| Office 2016 / 2019 perpetual, IMAP / POP or on-premises Exchange mailboxes | No |
| Mobile apps, Teams | No |

Details: [Requirements](docs/admin-guide/requirements.md).

## Quick start for administrators

```bash
npm run manifest -- \
  --host https://cdn-assets.prisme.ai/office/cdn \
  --instance https://studio.your-company.com \
  --api https://api.your-company.com/v2 \
  --agent <agent-id>
npm run validate                      # dist/manifest.xml + dist/manifest-outlook.xml
```

The task pane is served by the Prisme.ai CDN. To host it yourself, build the
files with `npm run package` and pass your host to `--host`
([Step 1](docs/admin-guide/installation.md#step-1--host-the-task-pane)).

Then pilot the manifests with one user and deploy them from the Microsoft 365
admin center: follow [Installation](docs/admin-guide/installation.md).

## License

See [LICENSE](LICENSE).
