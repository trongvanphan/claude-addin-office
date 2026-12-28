# Claude-office

[Tiếng Việt](README.vi.md)

A chat pane in Word, Excel and PowerPoint that lets Claude read and edit the open document. It runs on your computer and uses the Claude account signed in to Claude Code.

> For personal use only. Anthropic does not allow offering Claude sign-in or subscription limits to other people through your own app. To share this with a team, switch to an API key.

A personal project, not affiliated with Anthropic or Microsoft.

## Setup (macOS, once)

You need Node 22 or later, and Claude Code signed in (`claude auth status`).

```sh
npm install
npm run setup   # macOS asks for your password to trust the localhost certificate
```

## Daily use

1. Run `npm start` and keep that window open.
2. Open Word, Excel or PowerPoint. The first time, quit the app fully and reopen it.
3. Go to **Home > Add-ins** and choose **Claude-office**. After that, a **Claude-office** button appears on the Home tab.

**Office on the web:** choose `manifest.xml` in the *Upload My Add-in* dialog. The browser may ask to access your local network. Allow it, because the pane is served from `localhost`.

## Good to know

- Each step has 180 seconds. A step that runs longer is stopped, and Claude tries again with a smaller one.
- Office on the web keeps its own copy of `manifest.xml`. After the name or icon changes, upload the file again.
- Claude edits the document by running JavaScript (Office.js) in the pane. Turn on **Approve steps** to review each step first, especially with files from other people.
- Save a copy before large edits. Not every change can be undone.
- Whatever Claude reads is sent to Anthropic under your account. Chat history is kept in `~/.claude/projects`.
- Inside the add-in, Claude cannot run commands, read files on your computer or use connectors.
- Older PowerPoint versions lack some APIs. For example, Claude can only look at a picture of a slide with PowerPointApi 1.8.

## Uninstall

```sh
rm ~/Library/Containers/com.microsoft.{Word,Excel,Powerpoint}/Data/Documents/wef/claude-addin-office.xml
```

Then open Keychain Access and delete the `localhost` certificate whose organization is `claude-addin-office`.

## Layout

- `src/server.js`: HTTPS server that listens on `127.0.0.1` only.
- `src/agent.js`: the prompt, the `run_office_js` tool and the Agent SDK call.
- `public/`: the chat pane.
- `scripts/setup.js`: creates the certificate and installs the manifest.
- `npm test`: server tests.

## License

[MIT](LICENSE)
