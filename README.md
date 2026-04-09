# Unlawc AI Word Add-in

Unlawc AI is a Microsoft Word add-in for legal drafting, review, proofreading, risk analysis, translation, and selected-text assistance powered by Anthropic Claude.

## Requirements

1. Node.js 18 or later
2. npm 9 or later
3. Microsoft Word desktop
4. An Anthropic API key

## Project Structure

1. `taskpane.html` and `taskpane.js` contain the Word add-in UI
2. `server.js` runs the local HTTPS server and proxies requests to Anthropic
3. `manifest.xml` is the Office add-in manifest used for sideloading
4. `config.js` stores local configuration such as the Anthropic API key

## Important Port Note

The current project files do not use the same local port.

1. `server.js` is set to port `4000`
2. `manifest.xml` currently points to `https://localhost:3000`

Before running the project, make sure these match. You can do either of the following:

1. Change `PORT` in `server.js` from `4000` to `3000`
2. Or update all `https://localhost:3000` URLs in `manifest.xml` to `https://localhost:4000`

The add-in will not load correctly until the server port and manifest URLs match.

## Configure the API Key

Create or update `config.js` in the project root and add your Anthropic API key.

Example:

```js
const CONFIG = {
    ANTHROPIC_API_KEY: "your-api-key-here",
    ANTHROPIC_MODEL: "claude-sonnet-4-20250514",
    MAX_TOKENS: 4096,
    API_ENDPOINT: "https://api.anthropic.com/v1/messages"
};

window.CONFIG = CONFIG;
```

Do not commit real API keys to source control.

## Windows Setup

1. Open PowerShell in the project folder.
2. Install dependencies:

```powershell
npm install
```

3. Ensure the manifest port and `server.js` port match.
4. Start the local HTTPS server:

```powershell
npm run serve
```

5. In a second PowerShell window, sideload the Word add-in:

```powershell
npm run start
```

6. Open Microsoft Word desktop and allow the add-in to load.
7. If prompted to trust the local development certificate, accept it.

## macOS Setup

1. Open Terminal in the project folder.
2. Install dependencies:

```bash
npm install
```

3. Ensure the manifest port and `server.js` port match.
4. Start the local HTTPS server:

```bash
npm run serve
```

5. In a second Terminal window, sideload the Word add-in:

```bash
npm run start
```

6. Open Microsoft Word desktop for Mac and allow the add-in to load.
7. If macOS asks you to trust the local certificate, approve it.

## Running the Project

Use two terminals while developing.

Terminal 1:

```bash
npm run serve
```

Terminal 2:

```bash
npm run start
```

## Stop the Add-in

```bash
npm run stop
```

## Validate the Manifest

```bash
npm run validate
```

## Typical Development Flow

1. Start the server with `npm run serve`
2. Sideload the add-in with `npm run start`
3. Open Word and launch the Unlawc AI task pane
4. Select text in the document or ask questions about the full document
5. Refresh the add-in after UI or script changes if needed

## Troubleshooting

### The add-in does not open

1. Verify that the port in `server.js` matches the URLs in `manifest.xml`
2. Confirm the local server is running
3. Make sure Word desktop is being used, not Word on the web

### API requests fail

1. Check that `config.js` contains a valid Anthropic API key
2. Restart the server after changing `config.js`
3. Look at the terminal running `npm run serve` for error details

### HTTPS or certificate errors

1. Run `npm run start` again so Office development tooling can set up trust
2. Accept any certificate prompts from Windows or macOS

### The AI output still contains Markdown-like formatting

1. Restart the local server so the latest `server.js` prompt rules are active
2. Reload the task pane after changes to `taskpane.js`

## Notes

1. Keep `npm run serve` running while using the add-in
2. Restart the server whenever you change `server.js` or `config.js`
3. Reload Word or re-sideload the manifest if manifest changes do not appear immediately
