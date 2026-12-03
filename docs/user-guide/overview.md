# Prisme.ai for Microsoft 365

> Chat with your Prisme.ai agent next to the document or email you are working on, in Word, Excel, PowerPoint and Outlook.

> [!WARNING]
> **Preview.** The add-in is an early preview. Expect rough edges, and report
> anything odd to your administrator or on
> [GitHub](https://github.com/prismeai/prismeai-office-addin/issues).

The Prisme.ai add-in opens a pane on the side of Word, Excel, PowerPoint or
Outlook. In that pane you chat with an agent chosen by your organization. The
agent always knows what you have open: the document, what you selected, or the
email you are reading. You don't copy or paste anything.

![The Prisme.ai pane next to a contract in Word, with the agent's summary of the termination clause](../images/user-overview-word.png)

▶ **See it in under two minutes:** [usage video](../media/usage-video-en.mp4) —
find a clause in a contract, total a large sheet and chart it, shorten a slide
title, prepare an email reply ([en français](../media/usage-video-fr.mp4)).

## What you can do

| In | Ask the agent to… |
|---|---|
| **Word** | Summarize a document, find a clause in a long contract, rewrite a paragraph, add a conclusion, leave review comments. |
| **Excel** | Explain a sheet, compute totals and averages over a large table, write a table into the sheet, add a chart. |
| **PowerPoint** | Summarize a deck, rewrite the title or the text of a slide, add or reorder slides. |
| **Outlook** | Explain an email, prepare a reply, draft a new email, prepare a meeting with the sender. |

See what works in each application: [Word](word.md), [Excel](excel.md),
[PowerPoint](powerpoint.md), [Outlook](outlook.md).

## What the agent sees

Each time you send a message, the add-in gives the agent:

- **the beginning of the open document**: the first paragraphs in Word, the
  top of the active sheet in Excel, the first slides in PowerPoint;
- **your selection**, when you selected text or cells;
- in Outlook, **the open email**: subject, sender, recipients and body.

When your organization has enabled the **document tools**, the agent can also
read any other part of the document, search it and compute over it, then make
the changes you ask for. Without them, the agent only knows the beginning of
the document and answers in the chat.

The add-in never reads other files, your other emails, or your calendar. See
[Privacy and safety](working-with-the-agent.md#privacy-and-safety).

## Where it works

| | Word, Excel, PowerPoint | Outlook |
|---|---|---|
| **On the web** (office.com, outlook.office.com) | Yes | Yes |
| **Windows** (Microsoft 365) | Yes | Yes, new and classic Outlook |
| **Mac** (Microsoft 365) | Yes | Yes |
| **Phone and tablet apps** | No | No |
| **Teams** | No | No |

Your administrator decides who gets the add-in. If you don't see it, see
[FAQ](faq.md#i-dont-see-the-prismeai-button).

## Next steps

- [Get started](getting-started.md): open the pane and ask your first question.
- [Work with the agent](working-with-the-agent.md): selection, new
  conversations, approvals, privacy.
- [FAQ](faq.md): what to do when something doesn't work.
