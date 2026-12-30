# Claude-office user guide

[Tiếng Việt](../HDSD_VN.md)

**Claude-office** is a chat pane inside Word, Excel and PowerPoint. Say what you want, and Claude reads the open document and edits it in place, with no copying back and forth.

It suits you if you use a Mac, have a paid Claude plan and want an AI assistant in Office. To install it, you only need to open Terminal and paste a few commands.

![The Claude-office pane: the welcome screen in PowerPoint and a result in Excel](images/overview.png)

**Contents**

1. [How it works](#1-how-it-works)
2. [What you need](#2-what-you-need)
3. [Install](#3-install)
4. [Open the pane](#4-open-the-pane)
5. [The pane at a glance](#5-the-pane-at-a-glance)
6. [Using it](#6-using-it)
7. [Tips for good results](#7-tips-for-good-results)
8. [Safety and privacy](#8-safety-and-privacy)
9. [Troubleshooting](#9-troubleshooting)
10. [Questions](#10-questions)
11. [Update and uninstall](#11-update-and-uninstall)

## 1. How it works

![Your document, the chat pane, the small server on your computer, and Claude](images/how-it-works.png)

1. You type a request in the pane.
2. The server on your computer passes it to Claude, using your own Claude account.
3. Claude sends back **steps**, such as "read the table" and then "add a total row". The pane runs each one in the document.
4. Claude reads the result back and tells you what changed.

So the pane works only while the server is running.

## 2. What you need

| Need | Check | If you do not have it |
|---|---|---|
| A Mac | | The setup script does not support Windows or Linux yet |
| Word, Excel or PowerPoint | | Desktop or web both work; newer versions can do more |
| Node.js 22 or later | `node --version` | Download from [nodejs.org](https://nodejs.org) |
| Git | `git --version` | macOS offers to install it when you run this |
| Claude Code | `claude --version` | `curl -fsSL https://claude.ai/install.sh \| bash` |
| A paid Claude plan | | Pro, Max, Team or Enterprise; the free plan does not work |

After installing Claude Code, run `claude` once and sign in through the browser. Then check:

```sh
claude auth status
```

You are ready when it shows `"loggedIn": true`.

> Each person installs this on their own computer and signs in with their own Claude account. Do not share one account or one server.
>
> On a work computer, or with work documents, ask IT first whether you may install your own add-in and use Claude with those documents.

## 3. Install

You do this once. Open **Terminal** (press `⌘ + Space` and type `Terminal`), then run:

```sh
git clone https://github.com/trongvanphan/claude-addin-office.git
cd claude-addin-office
npm install
npm run setup
```

The last command asks for your Mac password, so that your computer trusts the pane's certificate. A good result looks like this (the first line appears only the first time):

```
Created a certificate in certs/
macOS will ask for your password to trust the certificate...
Certificate is trusted.
Word: add-in installed
Excel: add-in installed
Powerpoint: add-in installed

Done. Now run "npm run autostart", then quit and reopen Office.
```

`not found, skipped` means that app is not installed or has never been opened. Open it once and run `npm run setup` again. If you only use Office on the web, ignore this message.

## 4. Open the pane

### Step 1: start the server

In Terminal, in the `claude-addin-office` folder, run this once:

```sh
npm run autostart
```

When it says `Claude-office is running`, you can close Terminal. The server now also starts each time you log in, and restarts by itself if it crashes. macOS may show a message that a background item was added; it can appear under the name **node**.

It runs from a copy of about 350 MB in your Library folder. To turn it off, run `npm run autostart off`; this also removes the copy.

**Prefer to start it by hand?** Run `npm start` each time instead and keep that window open. Press `Ctrl + C` to stop it. Use one way or the other, not both.

### Step 2a: Office on your Mac

1. The first time only, quit the app with `⌘ + Q` and reopen it.
2. Open a document.
3. Go to **Home > Add-ins** and choose **Claude-office**.

After that, use the **Claude-office** button on the Home tab.

### Step 2b: Office on the web

1. Open a document in the browser. Go to **Home > Add-ins** and open the add-in management option to reach the **Office Add-ins** window. Menu names vary by version.
2. Follow the numbers: **(1)** click **Upload My Add-in**, **(2)** click **Browse** and choose `manifest.xml` in the `claude-addin-office` folder, **(3)** click **Upload**.

![Upload Add-in window with three numbered steps](images/upload.png)

3. If the browser asks to access your local network, allow it. The pane is on your own computer, so it needs this.

If there is no **Upload My Add-in**, your organization may have turned it off. Ask IT.

## 5. The pane at a glance

![The pane with parts numbered 1 to 7](images/tour.png)

| No. | Part | What it does |
|---|---|---|
| 1 | Suggestions | Click one to run a common task. They change with the app |
| 2 | Message box | Type a request. `Enter` sends, `Shift + Enter` adds a line |
| 3 | **+** | Starts a new chat and removes the old one from the pane. Claude forgets it |
| 4 | Paperclip | [Attaches files and pictures](#attach-files-and-pictures) |
| 5 | Model | Sonnet 5.6 (already chosen), Opus 5.6 or Haiku 5.5. The pane remembers your choice |
| 6 | When to ask | Whether Claude waits for your approval, see [Approve steps](#approve-steps) |
| 7 | Send / Stop | While Claude works, this becomes a square that stops it |

In Word there is also a [**Track changes**](#review-changes-in-word) option.

You can write in any language. Claude replies in the same one.

## 6. Using it

### Send a request and follow along

![Left: Claude working. Right: Claude asks before it deletes a column, with Allow and Skip buttons](images/steps.png)

*Left: Claude working. Right: a step waiting for your approval.*

Click a step to see its code. **✓** means done. **✗** means the step failed or was skipped; Claude usually tries another way, so you do not have to do anything.

Each step has up to 180 seconds. After that it is stopped, and Claude tries again with a smaller one.

### Approve steps

The menu under the message box decides when Claude waits for you:

| Choice | What happens |
|---|---|
| **Ask before risky steps** (default) | Reading and normal edits run by themselves. You are asked before Claude deletes or clears something, replaces a lot at once, switches **Track changes** or contacts a web site |
| **Ask before every step** | You are asked each time, also before Claude reads. Good for important files and files from other people |
| **Never ask** | Everything runs by itself |

The question looks like the right side of the picture above. **Allow** runs the step. **Skip** leaves it out, and Claude asks what you want instead. Click the step's name to see its code.

You are asked less when a change is easy to take back: deleting text in Word while **Track changes** is on, or a shape on a slide that can be restored. Deleting a whole slide always asks.

The check looks at what Claude says and at the code of the step. It can miss something, so do not rely on it for a file you cannot lose.

### Check the result

![Left: Claude reports a total row in Excel. Right: Claude lists the suggestions it made in Word](images/result.png)

Claude says what it changed and where. In PowerPoint it also gets a picture of every slide it changed, up to 4 per step, with a list of shapes that overlap or leave the slide. It uses these to fix its own mistakes before it answers. This needs a recent PowerPoint or PowerPoint on the web.

Look at the document yourself before you save or send it.

### Attach files and pictures

Click the paperclip, drop files onto the pane, or paste a screenshot with `⌘ + V`. Then say what to do with them, for example "make 5 slides from this PDF" or "redraw the diagram in this picture".

![Two attached files above the message box](images/attach.png)

| File | What Claude gets |
|---|---|
| Pictures (PNG, JPEG, GIF, WebP) | The picture. Claude can also place it in your document |
| PDF | Text and pages as pictures, so scans work too. Up to 100 pages, or 600 with some models; no password |
| Word, Excel, PowerPoint (docx, xlsx, pptx) | Text only, without pictures, charts or layout. Save it as PDF if those matter |
| Text (txt, md, csv, json, code) | The text |

One message can hold up to 20 files, 20 MB together. Attached files are sent to Anthropic with your message.

### Review changes in Word

**Track changes** under the message box is on by default. Claude's edits then show up as suggestions under your name, and you accept or reject each one on Word's **Review** tab.

- An empty document is filled without marks, because a new text full of them is hard to read.
- If you already track changes yourself, your setting stays as it is. Otherwise Word goes back to normal after each step, so your own typing is not tracked.
- Turn the option off to let Claude edit directly.
- If you close the pane while Claude is editing a document that was never saved, tracking can stay on. Turn it off on the **Review** tab.

### Undo a change

**PowerPoint:** after a request that changed slides, a **Restore slides** button appears under the answer. It puts those slides back as they were before the request and removes the slides Claude added.

![The Restore slides button under Claude's answer](images/restore.png)

- Only the latest request that changed slides can be restored. The button is gone once a newer request changes slides, or when you start a new chat or close the pane.
- Your own edits to the same slides after the request are lost too. Slides you added yourself stay, unless you added them at the very moment Claude was adding slides too.
- **Comments on a restored slide are lost,** because PowerPoint leaves them out of the copy that comes back. Embedded objects, such as an Excel sheet or a think-cell chart, may be lost too. If a slide has any of these, go back with the version history of the file instead, or save a copy before you start.
- Only the slides that Claude names before a step are copied. Afterwards the pane lists the numbers of the slides it restored, for example `Slides restored: 2, 5.` If another slide changed too, use Undo or the version history of the file.
- If PowerPoint cannot copy a slide beforehand, the pane asks before Claude deletes something on it, and tells you when that slide cannot be restored.
- It needs a recent PowerPoint or PowerPoint on the web.

**Word:** reject the suggestions, see [Review changes in Word](#review-changes-in-word). **Excel:** press `⌘ + Z`, several times if Claude ran several steps. Excel cannot undo deleting or copying a whole sheet, nor anything done before that, so save a copy first.

### Draw diagrams in PowerPoint

Describe the content, or ask Claude to turn a slide's text into a diagram. The add-in does the layout itself, so boxes line up, nothing overlaps and the colours come from your theme.

![Four diagrams: a flow with a decision, a layered architecture, a timeline and a before/after comparison](images/diagrams.png)

| Type | Good for |
|---|---|
| Flow | Processes, decisions, how systems call each other, org charts |
| Layers | Architecture with levels, such as clients, API, services and data |
| Timeline | Plans and milestones |
| Comparison | Before and after, or two to four options |

The result is made of normal PowerPoint shapes, so you can still edit the text, colours and positions. The arrows are attached to the boxes and are meant to follow when you move one.

- To draw on an existing slide, Claude puts a copy with the diagram in its place and removes the original. **Comments on that slide are lost**, so ask for a new slide if you need to keep them.
- Drawing on an existing slide needs a recent PowerPoint or PowerPoint on the web. Older versions can still add a new slide with a diagram.

### Requests to try

| App | Request |
|---|---|
| Excel | `Add a total row to this table with SUM formulas` |
| Excel | `Add a column with each month's share of the total` |
| Excel | `Find unusual numbers in column D and explain them` |
| Word | `Summarize this document in 5 points` |
| Word | `Make the selected text shorter and more formal` |
| Word | `Turn the three selected paragraphs into a comparison table` |
| Any, with a file | `Summarize this PDF in the open document` |
| PowerPoint, with a picture | `Redraw the diagram in this picture on a new slide` |
| PowerPoint | `Turn the text on this slide into a flowchart` |
| PowerPoint | `Add a slide with our architecture: web and mobile call an API gateway, which calls Orders and Payments` |
| PowerPoint | `Make slide 5 more visual, in the style of slide 4` |
| PowerPoint | `Add a final slide that summarizes slides 1 to 20` |
| PowerPoint | `Add a slide with a column chart: Jan=100, Feb=250, Mar=175` |

## 7. Tips for good results

- **Say where.** "Slide 12", "the table on the Revenue sheet", or select something and say "this".
- **Say what to keep.** For example: "keep the numbers and colours, change only the layout".
- **Split large jobs.** In a long deck, work on a few slides at a time.
- **Follow up in the same chat.** Claude remembers what it just did, so "make the text a bit larger" is enough.
- **Start a new chat for a new task,** so the old one does not get in the way.
- **Match the model to the job.** Haiku for quick tasks, Opus for hard ones such as slide design.

## 8. Safety and privacy

- **Save a copy before large edits.** [Undo](#undo-a-change) does not bring back everything.
- **What Claude reads, and every file you attach, is sent to Anthropic** under your account. Do not use this with documents you may not send outside.
- **Chat history stays on your computer** and can include document content. The chats shown in the pane, for the last 200 files, are in `~/Library/Application Support/claude-office`. Press **+** to delete the one of the open file. Claude Code keeps its own copy in `~/.claude/projects`.
- **Claude in the pane works only on the open document.** Apart from the files you attach, it cannot read other files. It cannot run commands or use connectors.
- **Do not use it on a Mac that you share.** While the server runs, other accounts on the same Mac could reach it and use your Claude plan. Other computers cannot.
- **Be careful with files you do not trust.** A document can contain text meant to trick an AI into changing it or sending its text to a web site. The pane blocks the usual ways to do that, but not every way. Choose **Ask before every step**, and skip a step that you do not expect.

## 9. Troubleshooting

![Cannot reach the server error](images/server-down.png)

| What you see | What to do |
|---|---|
| `Cannot reach the server` | The server is not running. Run `npm run autostart` in the `claude-addin-office` folder and send again |
| `The server restarted` | Close the pane and open it again |
| `Unknown model` | The program was updated while the server was running. Restart the server, then close and reopen the pane |
| `Port 52391 is in use` | The server already runs, at login or in another Terminal window. You do not need to start it again |
| `Claude did not start within a minute` | Check your internet connection, and answer any question that macOS shows |
| An update changed nothing | Run `npm run autostart` again, because the server runs a copy |
| `No certificate yet` | Run `npm run setup` |
| Blank pane or a security warning | Check that the server is running, run `npm run setup` again, then quit and reopen Office |
| No **Claude-office** in the menu | On a Mac, quit the app with `⌘ + Q` and reopen it. On the web, upload `manifest.xml` again |
| Old name or icon on the web | Upload `manifest.xml` again and reload the page |
| `Claude Code is not signed in` or `Claude does not accept your sign-in` | Run `claude` in Terminal and sign in again |
| `Your Claude usage limit is reached until …` | Claude goes on by itself at that time. Press Stop if you do not want to wait |
| `No connection to Claude. Trying again` | Check your internet connection or VPN |
| Claude says your Office version lacks something | Update Office, or open the file in Office on the web |
| A step takes too long | Press Stop, then ask for a smaller part |

Still stuck? Open an [issue](https://github.com/trongvanphan/claude-addin-office/issues) with your Office version and the text from the `npm start` window, or from the file `~/Library/Logs/claude-office.log` if you use autostart. Remove private information first.

## 10. Questions

**Does it cost extra?** Claude-office is free, but it uses the limits of your Claude plan. How usage counts can change, so check Anthropic's plan page.

**Do I need an API key?** Not if you use it alone with your own Claude account.

**Can I run one server for my whole team?** No. Anthropic does not allow offering your sign-in or plan limits to other people. Each person installs their own copy, or the team switches to an API key.

**Is this an official add-in?** No. It is a personal project, not affiliated with Anthropic or Microsoft. Anthropic offers [Claude for Microsoft 365](https://claude.com/claude-for-excel); if your organization allows it, use that instead.

**Can it read my email, Teams or SharePoint?** No, only the open document.

**Do I lose the chat when I close the pane?** No. Each file keeps its own chat: open the pane in the same file and go on where you stopped. Three things do not come back: the **Restore slides** button, attached pictures that Claude wanted to place, and the chat of a file that was never saved. If you rename or move the file, it counts as a new file.

## 11. Update and uninstall

**Update:** in the `claude-addin-office` folder run:

```sh
git pull
npm install
npm run setup
npm run autostart
```

If you start the server by hand, stop it first and end with `npm start` instead.

Then reopen the pane. On the web, upload `manifest.xml` again if the name or icon changed.

**Uninstall:**

1. Run `npm run autostart off`, or stop the server with `Ctrl + C`.
2. Remove the add-in from Office on your Mac:
   ```sh
   rm ~/Library/Containers/com.microsoft.{Word,Excel,Powerpoint}/Data/Documents/wef/claude-addin-office.xml
   ```
3. Open **Keychain Access**, search for `localhost` and delete the certificate whose organization is `claude-addin-office`.
4. Delete the `claude-addin-office` folder, and the saved chats:
   ```sh
   rm -r ~/Library/Application\ Support/claude-office
   ```

The pictures show sample requests and answers, so yours will differ.
