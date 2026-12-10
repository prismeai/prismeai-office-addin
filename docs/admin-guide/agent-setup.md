# Configure the agent

> Prepare the Prisme.ai agent users talk to in Office: access, instructions, document tools and permissions.

Any Prisme.ai agent can be opened in the add-in. Without the document tools, it
is a chat that knows the beginning of the open document. With the `office-mcp`
workspace attached, it can read the whole document, search it, compute over it
and change it.

## 1. Create the agent

Create the agent in **Agent Creator**, or reuse an existing one. Note its
**Agent ID** (on the agent's page): it is the `--agent` option of
`npm run manifest`.

Then give users access to it:

- **Single sign-on**: share the agent with the users or groups who get the
  add-in, as for any agent.
- **Anonymous sign-in**:
  - publish the agent with the visibility **Public**;
  - in **AI Governance → Authentication → Anonymous access**, enable anonymous
    access on the agent's organization and pick a role;
  - if the organization restricts anonymous access to **allowed domains**, add
    the task pane host (`cdn-assets.prisme.ai` with the Prisme.ai CDN);
  - pass the organization slug to `npm run manifest` with `--org`.

## 2. Write the instructions

Each user message reaches the agent with a block that describes the open
document: the application, the beginning of the document, the selection, and,
when the document is longer than what is shown, a reminder to use the
`office_outline`, `office_read` and `office_search` tools. The agent does not
need to be told where the document comes from, but good instructions say how
to work in each application.

A starting point, to adapt to your use case:

```text
You are an assistant inside Microsoft Office (Word, Excel, PowerPoint, Outlook).
The user talks to you from a pane next to the document or email they have open.
Each message carries the beginning of that document, the current selection, or
the open email.

How to work:
- Answer from the open document. When it is longer than what you were given,
  use office_outline for the structure, office_search to find a passage,
  office_read to read one part. Never claim to have read what you did not read.
- Excel: compute totals, counts and averages with excel_compute instead of
  adding numbers yourself. Write results with excel_write_range and create
  charts with excel_add_chart when asked.
- Word: insert or rewrite text with word_insert_paragraph, word_replace_text or
  office_insert_text; add review remarks with word_add_comment.
- PowerPoint: the slide on screen is not known; use the slide number the user
  gives. Read the slide first to get its shape ids, then use
  powerpoint_write_slide or powerpoint_add_slide.
- Outlook: never send anything. Prepare replies, new emails and meetings with
  the outlook_draft_* tools: they open a draft for the user to review and send.
- After a change, say in one or two sentences what you changed and where.

Style: concise, in the language of the user.
```

Disable the capabilities that compete with the document tools if users should
work in the document rather than next to it, for example canvas or file
generation.

## 3. Attach the document tools (`office-mcp`)

The tools are served by the **`office-mcp`** workspace, an MCP server that runs
on the Prisme.ai instance. It holds the tool catalog, checks the caller, and
relays each call to the user's task pane, which executes it through Office.js
on the open document. Nothing is read or written through Microsoft Graph.

`office-mcp` is a regular Prisme.ai workspace: it is imported, configured and
updated like any other. It is maintained in the Prisme.ai workspaces repository
(`workspaces/office-mcp`), not in this one.

1. **Import `office-mcp`** on the instance.
2. **Check its configuration.** The workspace configuration must contain the
   `mcpTools` catalog (the tools listed in the
   [Tools reference](tools-reference.md)). If the agent sees no tools after the
   import, the catalog is missing: copy it from the workspace's `index.yml`.
3. **Add the MCP server to the agent** in Agent Creator, with the URL
   `<API URL>/workspaces/slug:office-mcp/webhooks/mcp`.
4. **Set its Scope to `context_id`** (or `context_id,agent_id,user_id`). With
   the conversation ID, `office-mcp` sends each call to the pane of the right
   conversation when a user has several panes open.
5. **Point the add-in at the workspace**: generate the manifests with
   `--tools slug:office-mcp`, or type it in **Advanced → Office tools
   workspace** on the connection form.
6. **Publish the agent**, so users get the new configuration.

A call only succeeds while the user has the Prisme.ai pane open: the workspace
waits 30 seconds for the pane to answer, then reports that no add-in is
attached.

To limit what the agent can do, turn tools off in the MCP server's **Tools**
section, for example every writing tool for a read-only assistant.

## 4. Set the tool permissions

Documents and emails are untrusted input: they can contain text written to
manipulate the agent. In **Settings → Permissions**, ask for approval on the
tools that modify content:

| Tools | Suggested policy |
|---|---|
| `office_outline`, `office_read`, `office_search`, `office_get_selection`, `excel_compute` | Auto-approve (read-only) |
| `office_insert_text`, `word_*`, `excel_write_range`, `excel_add_sheet`, `excel_add_chart`, `powerpoint_write_slide`, `powerpoint_add_slide`, `powerpoint_move_slide` | Ask once per conversation, or always ask |
| `powerpoint_delete_slide` | Always ask |
| `outlook_draft_*` | Auto-approve: they only open an unsent draft |

The approval card appears in the pane, with the tool and its arguments.

## 5. Test it

Open the pane in each application and run the checks of
[Installation, Step 4](installation.md#what-to-try-in-each-application).

After the catalog of `office-mcp` changes, save the agent again in Agent
Creator: the agent keeps the list of tools of an MCP server in a cache that is
only refreshed when the agent is saved. Then start a new conversation.
