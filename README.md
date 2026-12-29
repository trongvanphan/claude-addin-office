# Claude-office

A chat pane in Word, Excel and PowerPoint that lets Claude read and edit the open document. It runs on your computer and uses the Claude account signed in to Claude Code.

**[User guide](docs/GUIDE.md)** · **[Hướng dẫn tiếng Việt](HDSD_VN.md)**

![The Claude-office pane: the welcome screen in PowerPoint and a result in Excel](docs/images/overview.png)

## Quick start (macOS)

You need Node 22 or later, and Claude Code signed in to a paid plan.

```sh
git clone https://github.com/trongvanphan/claude-addin-office.git
cd claude-addin-office
npm install
npm run setup       # once; macOS asks for your password to trust the localhost certificate
npm run autostart   # starts the server now and at every login
```

Quit and reopen Word, Excel or PowerPoint, then choose **Home > Add-ins > Claude-office**. For Office on the web, upload `manifest.xml`; the [guide](docs/GUIDE.md#step-2b-office-on-the-web) shows how.

To start the server by hand instead, use `npm start` and keep its window open. `npm run autostart off` turns the login start off.

## Before you use it

- Each person runs their own copy with their own Claude account. Anthropic does not allow offering Claude sign-in or subscription limits to other people through your app; for that, switch to an API key.
- Whatever Claude reads in the document, and every file you attach, is sent to Anthropic under your account.
- Claude edits by running JavaScript (Office.js) in the pane. By default it asks you before risky steps, such as deleting; choose **Ask before every step** for files you do not trust.

This is a personal project, not affiliated with Anthropic or Microsoft.

## Layout

- `src/server.js`: HTTPS server that listens on `127.0.0.1` only.
- `src/history.js`: keeps the chat of each file on this computer.
- `src/agent.js`: the prompt, the `run_office_js` tool and the Agent SDK call.
- `public/`: the chat pane. `runner.js` runs each step with a time limit, `files.js` reads attached files, `slides.js` reads slides and takes pictures of the changed ones, `tracking.js` turns on Track Changes in Word, `risk.js` decides which steps to ask about, `diagram.js` lays out diagrams and writes them as slide XML.
- `scripts/setup.js`: creates the certificate and installs the manifest.
- `scripts/autostart.js`: starts the server at login. It runs a copy in `~/Library/Application Support/claude-office`, because macOS keeps login items out of folders such as Documents.
- `npm test`: tests. The pane tests open the real pane in headless Chrome, with stand-ins for Claude and Office; they are skipped if Chrome is not installed. The end-to-end tests also run the real server and the real Claude Code, with a stand-in for the Claude API.
- `npm run e2e`: the end-to-end tests once more, plus two with the real Claude. They use your sign-in and a little of your usage limit. Office is still a stand-in, so try a release in the real apps too.

## License

[MIT](LICENSE)
