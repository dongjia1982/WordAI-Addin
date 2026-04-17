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
node server.js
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

1. Open Word.
2. Sideload `manifest.xml` from `/Users/dongjia/Documents/WordAI-Addin/manifest.xml`.
3. The `Word AI` group appears on the `Add-ins` tab.

## Notes

- Make sure Ollama is running locally.
- You can override the Ollama endpoint with `WORDAI_OLLAMA_URL`.
- You can override the model with `WORDAI_OLLAMA_MODEL`.
