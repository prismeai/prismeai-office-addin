# Tools reference

> Every tool of the office-mcp workspace: arguments, positions, limits.

The `office-mcp` workspace publishes these tools to the agent, and the user's
task pane runs them on the open document. To attach them to an agent, see
[Configure the agent](agent-setup.md). The task pane files and the workspace
must come from the same version: a tool missing on either side fails with
"unknown tool".

## Reading: three tools, the same in every application

A document can be a three-hundred-page contract or a workbook of several
hundred thousand rows, so no tool returns "the document". The agent works the
way one works on a large file: look at the structure, read one part, search.

| Tool | Arguments | What it returns |
|---|---|---|
| `office_outline` | `{ from? }` | What the document is made of and how big it is, without its content. Word: number of paragraphs and the headings with their position. Excel: each worksheet with its used range, size and first row. PowerPoint: number of slides and the title of each. Outlook: subject, sender, recipients, length. |
| `office_read` | `{ target? }` | One part of the document, from the start when `target` is omitted. |
| `office_search` | `{ query, in?, limit? }` | The number of matches and, for the first ones (20 by default, 50 at most), their position and the surrounding text, or the whole row in Excel. Plain text, case-insensitive. |

A position is a short string, returned by one tool and accepted as is by the
others:

| Application | Position | Meaning |
|---|---|---|
| Word | `p:120`, `p:120-180` | Paragraph number, or a span of paragraphs |
| Excel | `Sales!A1:L50`, `A1:C20`, `Sales` | A range on a sheet, a range on the active sheet, the top of a sheet |
| PowerPoint | `slide:12`, `slide:12-20` | Slide number, or a span of slides |
| Outlook | `c:12001` | Character position in the body of the email |

Every answer is bounded: a read returns about 12,000 characters of content at
most, and no tool result exceeds 40,000 characters. When there is more, the
result carries `next`, the position to pass to the same tool to continue. A
search or an aggregation that runs out of time returns what it has, flagged
`partial`, with the position to resume from.

## Selection and writing

| Tool | Arguments | Applications |
|---|---|---|
| `office_get_selection` | — | All (Outlook: compose mode only) |
| `office_insert_text` | `{ text, location?: 'replace' \| 'start' \| 'end' }` | All (`location` applies to Word; elsewhere the selection is replaced) |
| `word_replace_text` | `{ search, replace, paragraph?, all? }` — `search` is the exact text, one line of 255 characters at most; `paragraph` limits the change to that paragraph | Word |
| `word_insert_paragraph` | `{ text, after_paragraph?, after?, heading? }` — after a paragraph number, after the paragraph containing `after`, or at the end | Word |
| `word_add_comment` | `{ anchor, comment, paragraph? }` | Word |
| `excel_compute` | `{ op, value?, group_by?, filter?, sheet? }` — `op` is sum, count, average, min or max; columns are named by header or by letter; `filter` is `{ column, equals }`. Computes over the whole table without handing its rows to the agent | Excel |
| `excel_write_range` | `{ address, values, sheet? }` — `address` is the top-left cell, `values` a 2D array | Excel |
| `excel_add_sheet` | `{ name }` | Excel |
| `excel_add_chart` | `{ address, type?, title?, sheet? }` — `type` is column, bar, line, pie, area or scatter; the chart is placed to the right of the used range of the sheet, level with the source's first row, so that it hides no data | Excel |
| `powerpoint_write_slide` | `{ text, slide, shape? }` — `shape` is a shape `id` (from `office_read` or `office_search`) whose text is replaced; without it a new text box is added | PowerPoint |
| `powerpoint_add_slide` | `{ like?, position?, duplicate? }` — adds an empty slide with the layout of slide `like` (or a full copy with `duplicate`), at slide number `position` (defaults to the end); returns the new slide's shapes | PowerPoint |
| `powerpoint_delete_slide` | `{ slide }` | PowerPoint |
| `powerpoint_move_slide` | `{ slide, position }` | PowerPoint |
| `outlook_draft_reply` | `{ body, replyAll? }` — opens an unsent draft | Outlook (read mode) |
| `outlook_draft_new` | `{ body, to?, cc?, subject? }` — opens an unsent new message | Outlook |
| `outlook_draft_meeting` | `{ subject, attendees?, optional?, start?, end?, location?, body? }` — opens an unsent meeting; `start` and `end` are local times such as `2026-10-14T10:00` | Outlook |

After the catalog of `office-mcp` changes, save the agent again in Agent
Creator: the agent keeps the list of tools of an MCP server in a cache that is
only refreshed when the agent is saved.

