# Technical overview

> How the add-in is built, what you deploy, and the path from a Prisme.ai instance to users chatting in Office.

> [!WARNING]
> **Preview** (v0.x). Pilot the add-in with a few users
> ([Installation, Step 4](installation.md#step-4--pilot-with-one-user)) before
> a wide rollout.

This part of the documentation is for the people who deploy and run the
add-in:

| Role | Reads |
|---|---|
| **Microsoft 365 administrator** | [Requirements](requirements.md), [Installation](installation.md) (steps 3 to 6), [Update and remove](updating.md) |
| **Prisme.ai administrator** (self-hosted instance) | [Installation](installation.md) (steps 1 and 2), [Single sign-on](single-sign-on.md), [Troubleshooting](troubleshooting.md) |
| **Agent builder** | [Configure the agent](agent-setup.md), [Tools reference](tools-reference.md) |
| **Security reviewer** | [Security and data flow](security.md), [Known limitations](limitations.md) |
| **Developer** | [Development](../development.md) |

## How it works

An Office add-in is two things: a **manifest**, an XML file that tells Office
where to load the pane from, and a **web page** served over HTTPS.

```
Office (Word / Excel / PowerPoint / Outlook)
 └─ task pane ── https://<addin-host>/taskpane.html      static files, this repo
     └─ iframe ── https://<platform-url>/embed/chat      your Prisme.ai instance
                     └─ API calls ── https://<api-url>   your Prisme.ai instance
                         └─ agent ── office-mcp          MCP server on your instance (optional)
                                       └─ tool calls relayed back to the task pane
```

- The **task pane** is a thin shell. It reads the document through Office.js,
  passes that context to the chat, and executes the agent's tools in the
  document.
- The **chat** is the hosted Prisme.ai widget, loaded in an iframe from your
  instance. The session token stays inside that iframe; the task pane never
  sees it.
- The **`office-mcp` workspace** (optional) is an MCP server on your instance.
  It publishes the document tools to the agent and relays each call to the
  user's task pane, which runs it on the open document. Without it, the agent
  only knows the beginning of the document.
- Nothing is sent to Prisme.ai SAS or to any third party. The add-in has no
  backend of its own.

You deploy **two manifests**: `manifest.xml` (Word, Excel, PowerPoint) and
`manifest-outlook.xml` (Outlook requires its own).

## What a message carries

Each message the user sends is completed with:

- the **beginning of the open document**, about 8,000 characters: the first
  paragraphs in Word, the top of the active sheet in Excel, the first slides in
  PowerPoint;
- the **current selection**;
- in Outlook, the **open message**: subject, sender, recipients, body.

The context is refreshed when the selection changes, and in Outlook when the
user selects another message in a pinned pane.

## Sign-in modes

| Mode | Who the user is on the instance | Requires |
|---|---|---|
| **Anonymous** (default) | A short-lived anonymous session in the agent's organization | A **Public** agent, and anonymous access enabled on its organization |
| **Single sign-on** | The user's own Prisme.ai account, found from their Microsoft account | An OIDC provider pointing at Microsoft Entra ID, with token exchange allowed. See [Single sign-on](single-sign-on.md) |

## Configuration

The instance, the agent and the sign-in mode are written into the task pane URL
inside the manifest by `npm run manifest`. They pre-fill the pane's connection
form and lock it for every user. Without them, each user types the Platform
URL, API URL and Agent ID on first launch.

These values are readable by every user the add-in is assigned to: never put a
token, password or API key in them.

## Deployment at a glance

1. **Host** the static task pane files: use the Prisme.ai CDN, or your own
   stable HTTPS host.
2. **Prepare the instance**: agent access, framing of `/embed/chat`, and
   optionally the `office-mcp` workspace.
3. **Configure the agent** in Agent Creator: instructions, the `office-mcp`
   MCP server, tool permissions.
4. **Generate** the two manifests with your instance, agent and sign-in mode.
5. **Pilot** with one user, in each application, on desktop and on the web.
6. **Deploy** both manifests from the Microsoft 365 admin center.

Start with the [Requirements](requirements.md), then follow
[Installation](installation.md).
