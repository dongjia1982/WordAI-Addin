# Word AI Add-in

This is a Word Office Add-in that uses the native Word ribbon and task pane, without VBA.

## What it does

- Adds a `Word AI` group to Word's built-in `Add-ins` tab.
- Provides quick action buttons for rewrite, translate, summarize, expand, fix, and formal tone.
- Opens a task pane with the same actions plus a custom prompt box.
- Sends text to the local Ollama server and replaces the current selection with the result.

## Run locally

```bash
cd /Users/dongjia/Documents/WordAI-Addin
WORDAI_PROVIDER=ollama node server.js
```

The server listens on `https://localhost:3000`.

## Providers

The add-in supports two backends:

- `ollama`: local fast mode
- `codex`: Codex CLI mode

Use environment variables to switch:

```bash
cd /Users/dongjia/Documents/WordAI-Addin
WORDAI_PROVIDER=ollama node server.js
```

```bash
cd /Users/dongjia/Documents/WordAI-Addin
WORDAI_PROVIDER=codex node server.js
```

Optional Codex settings:

- `WORDAI_CODEX_BIN`: path to the Codex CLI binary
- `WORDAI_CODEX_MODEL`: model name to pass to `codex exec --model`
- `WORDAI_CODEX_WORKDIR`: working directory used by Codex CLI
- `WORDAI_CODEX_TIMEOUT_MS`: timeout for each Codex request

Optional Ollama settings:

- `WORDAI_OLLAMA_URL`: Ollama chat endpoint
- `WORDAI_OLLAMA_MODEL`: Ollama model name

## Sideload in Word

1. Start the local server:

```bash
cd /Users/dongjia/Documents/WordAI-Addin
WORDAI_PROVIDER=ollama node server.js
```

2. Open `https://localhost:3000` in a browser once and trust the localhost certificate if prompted.
3. Open Microsoft Word.
4. Open `Home > Add-ins > More Add-ins > My Add-ins > Upload My Add-in`.
5. Select [`manifest.xml`](/Users/dongjia/Documents/WordAI-Addin/manifest.xml).
6. The `Word AI` group appears on the Word ribbon and the task pane can be opened from there.

## Install Notes

- The add-in uses `https://localhost:3000`, so the local server must be running before Word loads the task pane.
- If Word or Chrome says the connection is not private, trust the developer CA certificate from `~/.office-addin-dev-certs/ca.crt`.
- The task pane supports both `Ollama` and `Codex` providers from the same UI.
- For custom prompts, if there is no selection, the add-in automatically uses the empty-page writing flow.

## Auto Start On macOS

The repo includes a LaunchAgent setup so the local server can start automatically after login:

- Script: [`launch-wordai.sh`](/Users/dongjia/Documents/WordAI-Addin/launch-wordai.sh)
- LaunchAgent: `~/Library/LaunchAgents/com.dongjia.wordai.plist`

If already installed, reload it with:

```bash
launchctl kickstart -k gui/$(id -u)/com.dongjia.wordai
```

## Troubleshooting

- `localhost:3000` does not open:
  Use `https://localhost:3000`, not `http://localhost:3000`.
- Word shows an old page:
  Fully quit Word and reopen it. Word caches task pane content aggressively.
- Empty page writing does not respond:
  Use the custom prompt box. Quick action buttons still require selected text.
- `Codex` feels slow:
  This is expected. `Ollama` is better for fast local rewriting; `Codex` is better for heavier prompts.
- The add-in loads but the browser warns about certificates:
  Import and trust `~/.office-addin-dev-certs/ca.crt` in your login keychain.

## Notes

- Make sure Ollama is running locally.
- You can override the Ollama endpoint with `WORDAI_OLLAMA_URL`.
- You can override the model with `WORDAI_OLLAMA_MODEL`.
