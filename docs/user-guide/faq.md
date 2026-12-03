# FAQ

> What to do when the add-in doesn't behave as expected.

If your problem is not listed here, contact your administrator with the
application you use (Word, Excel…), whether it runs on the web, Windows or Mac,
and the exact message shown. Administrators have a more detailed guide:
[Troubleshooting](../admin-guide/troubleshooting.md).

## I don't see the Prisme.ai button

- The add-in can take **up to 24 hours** to appear after your administrator
  deployed it. Restart the Office application.
- In Word, Excel and PowerPoint, look at the end of the **Home** tab. In
  Outlook, open an email first, then look in the message toolbar, under
  **Apps**, or under **…**.
- The add-in is not available in the phone and tablet apps, in Teams, or with
  an IMAP or POP mailbox in Outlook.
- If it still isn't there, ask your administrator whether the add-in is
  assigned to you.

## The pane is blank or shows an error

Close the pane and open it again. If it stays blank, open Office on the web
(office.com) and try there. Report it to your administrator, who can check the
network and the platform settings.

## I am asked to sign in, or the sign-in fails

| Message | What to do |
|---|---|
| *Click Connect to sign in with your Microsoft account* | Select **Connect**, then **Continue** in the window that opens. |
| *Error opening popup window* | Your browser blocked the sign-in window. Allow pop-ups for the Office site, then select **Connect** again. |
| *interaction_in_progress* | An earlier sign-in didn't finish. Close the browser tab of the document (or quit the Office application), open the document again, and select **Connect** once. |
| *This version of Office does not support single sign-on* | Update Office, or use Office on the web. |
| *Need admin approval* | Your organization must approve the add-in in Microsoft 365: contact your administrator. |
| *Could not reach the Prisme.ai API* or *The Prisme.ai instance refused the sign-in* | Contact your administrator: the platform settings need a change. |

## The agent doesn't know my document

- Click in the document, then ask again. The add-in refreshes what the agent
  sees when the selection changes.
- An empty or brand-new document has nothing to share yet.
- The agent receives only the beginning of a long document. If your
  organization has not enabled the document tools, it cannot read further:
  select the passage and use **Quote the selection**.

## The agent answers about the previous email

Pin the pane in Outlook (pin icon at the top of the pane), then select the
email again.

## The agent says it cannot change the document

Your organization has not enabled the document tools for this agent. The agent
can still answer and propose text that you copy yourself. Ask your
administrator if you need the changes made for you.

## "No Office add-in attached"

The pane was closed, reloaded or still loading while the agent worked in the
document. Open the pane, wait for the chat to appear, and ask again.

## PowerPoint says some slides could not be read yet

PowerPoint on the web loads a long presentation gradually. Wait a moment and
ask again.

## A new conversation starts every time I open the pane

Depending on your browser and Office version, the pane cannot always keep the
conversation once it is closed. Keep the pane open while you work on a task.
