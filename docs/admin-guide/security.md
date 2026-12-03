# Security and data flow

> What the add-in reads, where it goes, and what it can change.

- **What the add-in reads**: as context for each message, the beginning of the
  open document (about 8,000 characters: the first paragraphs in Word, the top
  of the active sheet in Excel, the first slides in PowerPoint), the current
  selection, and in Outlook the open message (subject, sender, recipients,
  body). When the tools are enabled, also any part of the open document the
  agent asks for, including the other worksheets of the workbook. It does not
  read other files, other mailbox folders, or the calendar.
- **Where it goes**: only to the Prisme.ai instance in the manifest: the
  context when the user sends a message, and the result of a tool when the
  agent calls one. The task pane host serves static files and receives no
  document content.
- **Permissions requested from Office**: `ReadWriteDocument` (Word, Excel,
  PowerPoint) and `ReadWriteItem` (Outlook, the open item only). The add-in
  does not use Microsoft Graph to read content. With anonymous sign-in it needs
  no Entra app registration.
- **Single sign-on**: the Microsoft ID token is obtained through Office and
  sent only to your instance's API, which verifies its signature, issuer and
  audience before opening a session. The resulting session token is passed to
  the chat iframe and kept in memory only. No client secret is involved.
- **Writing**: document edits happen only when the agent calls a tool, under
  the tool permissions configured on the agent. The add-in never sends an
  email or an invitation: a reply, a new email or a meeting is opened in
  Outlook's own form for the user to review and send.
- **Untrusted content**: a document or email can contain text written to
  manipulate the agent. Keep confirmation enabled on the agent for tools that
  modify content, and have users review changes.
