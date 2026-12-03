# Known limitations

> What the add-in does not do yet, and the behaviors to expect.

- **Single sign-on works with Microsoft Entra ID only** (OIDC provider on the
  instance). With any other identity provider, users are anonymous to the
  instance.
- **The Office tools workspace (`office-mcp`) is not shipped in this
  repository.** It lives in the Prisme.ai workspaces repository and is deployed
  separately; the add-in and the workspace must expose the same list of tools.
- **Text only.** The tools read and write text, cell values and formulas.
  Images, charts, tables in slides, speaker notes, formatting, headers, footers
  and footnotes are not read. In Word, the cells of a table are read as
  paragraphs.
- **Large documents are read in parts**, never as a whole: about 12,000
  characters per read. The agent is given the beginning of the document as
  context and uses the outline, read and search tools for the rest.
- **Search is plain text**: case-insensitive, no wildcard, no regular
  expression, one line of 255 characters at most. In Word and PowerPoint a
  match cannot span two paragraphs or two shapes.
- **`excel_compute` handles one table per sheet**: the first row of the used
  range is taken as the headers, the filter is a single equality, and the 50
  largest groups are returned.
- **A tool call has 25 seconds.** A search or an aggregation that needs more
  returns a partial result with the position to resume from. Timings depend on
  the host: PowerPoint on the web is the slowest, at a few hundred
  milliseconds per round trip.
- **PowerPoint: the slide on screen is not detected.** Writing takes a slide
  number; the user has to name the slide ("slide 12").
- **PowerPoint: a long presentation that was just opened is read slowly at
  first.** For a few minutes PowerPoint on the web can refuse the text of the
  far slides (observed past slide 100 of a 150-slide deck), or list no shape
  at all for them. In the second case, a read or an outline brings the first
  such slide on screen for a moment (PowerPointApi 1.5) so that PowerPoint
  loads it, reads again, then selects the user's slides back. Slides still not
  loaded come back flagged `incomplete` and read normally a moment later.
- **PowerPoint on the web: a blank slide looks like a slide not loaded yet.**
  It is flagged `incomplete` too, and a read that covers it takes about
  1.5 s more. Desktop clients load every slide: a blank slide is just blank.
- **The tools have been tested on Office on the web.** The desktop clients load the same code;
  pilot them before a rollout ([Step 4](installation.md#step-4--pilot-with-one-user)).
- **Word paragraph numbers shift when paragraphs are inserted or deleted**:
  after such a change, the agent has to read or search again before using a
  position.
- **Outlook works on the open message only**: no search across the mailbox, no
  reading of the calendar (a meeting can be prepared, but free slots are not
  looked up). PDF and image attachments are not read.
- **Several panes open at once** (Word, Excel and PowerPoint side by side):
  each pane answers the tool calls of its own conversation only, from the
  second message of that conversation on. During the first message of a new
  conversation a pane cannot tell yet: a tool of another application is left
  to the right pane, but a tool shared by all applications (`office_read`,
  `office_outline`, `office_search`) can be answered by another open pane, from
  another document. Close the panes that are not in use, or send a first
  message before asking about the document.
- **Not available in Teams.** Teams does not load Office add-ins; it needs its
  own app package.
- **No mobile clients.**
