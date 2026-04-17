#!/usr/bin/env node
const https = require("https");
const http = require("http");
const { spawn } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { URL } = require("url");

const ROOT = __dirname;
const PORT = Number(process.env.WORDAI_PORT || 3000);
const PROTOCOL = (process.env.WORDAI_PROTOCOL || "https").toLowerCase();
const PROVIDER = (process.env.WORDAI_PROVIDER || "ollama").toLowerCase();
const OLLAMA_URL = process.env.WORDAI_OLLAMA_URL || "http://localhost:11434/api/chat";
const OLLAMA_MODEL = process.env.WORDAI_OLLAMA_MODEL || "gemma4:latest";
const CODEX_MODEL = process.env.WORDAI_CODEX_MODEL || "";
const CODEX_WORKDIR = process.env.WORDAI_CODEX_WORKDIR || ROOT;
const CODEX_TIMEOUT_MS = Number(process.env.WORDAI_CODEX_TIMEOUT_MS || 120000);
const DEV_CERT_DIR = process.env.WORDAI_CERT_DIR || path.join(os.homedir(), ".office-addin-dev-certs");
const CERT_PATH = process.env.WORDAI_CERT_PATH || path.join(DEV_CERT_DIR, "localhost.crt");
const KEY_PATH = process.env.WORDAI_KEY_PATH || path.join(DEV_CERT_DIR, "localhost.key");
const CODEX_BIN = resolveCodexBin();

const MIME_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".xml": "application/xml; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".ico": "image/x-icon",
};

const PROMPTS = {
  rewrite: "改写优化以下文字，让它更流畅自然，只返回改写后的文字：",
  translate_en: "将以下文字翻译成英文，只返回翻译结果：",
  translate_zh: "将以下英文翻译成中文，只返回翻译结果：",
  summarize: "总结以下内容，用3-5句话，只返回总结：",
  expand: "扩写以下文字，增加细节，只返回扩写后的文字：",
  fix: "修正以下文字的语法和用词错误，只返回修正后的文字：",
  formal: "将以下文字改写为正式商务风格，只返回改写结果：",
};

const DOCUMENT_MODES = new Set(["selection", "compose"]);

function sendJson(res, statusCode, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(statusCode, {
    "Content-Type": "application/json; charset=utf-8",
    "Content-Length": Buffer.byteLength(body),
    "Access-Control-Allow-Origin": "*",
    "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
    Pragma: "no-cache",
    Expires: "0",
  });
  res.end(body);
}

function sendText(res, statusCode, contentType, body) {
  res.writeHead(statusCode, {
    "Content-Type": contentType,
    "Content-Length": Buffer.byteLength(body),
    "Access-Control-Allow-Origin": "*",
    "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
    Pragma: "no-cache",
    Expires: "0",
  });
  res.end(body);
}

function safeJoin(base, targetPath) {
  const resolved = path.normalize(path.join(base, targetPath));
  if (!resolved.startsWith(base)) {
    throw new Error("Invalid path");
  }
  return resolved;
}

function getDocumentMode(value) {
  const mode = String(value || "selection").toLowerCase();
  if (!DOCUMENT_MODES.has(mode)) {
    throw new Error(`Unsupported document mode: ${mode}`);
  }
  return mode;
}

function buildPrompt(action, text, customInstruction, documentMode) {
  const trimmedText = String(text || "").trim();
  if (action === "custom") {
    const instruction = (customInstruction || "").trim() || "改写";
    if (!trimmedText) {
      const composeLead =
        documentMode === "selection"
          ? "请根据以下要求直接输出可插入到 Word 文档中的结果，只返回正文，不要解释："
          : "请根据以下要求直接写出可放入 Word 文档的正文内容，只返回正文，不要解释：";
      return `${composeLead}\n\n${instruction}`.trim();
    }
    return `请根据用户要求处理下面的文本，只返回最终结果，不要解释：\n\n用户要求：${instruction}\n\n参考文本：\n${trimmedText}`.trim();
  }

  const instruction = PROMPTS[action] || PROMPTS.rewrite;
  return `${instruction}\n\n${trimmedText}`.trim();
}

async function readRequestBody(req) {
  const chunks = [];
  for await (const chunk of req) {
    chunks.push(chunk);
  }
  const raw = Buffer.concat(chunks).toString("utf8");
  return raw ? JSON.parse(raw) : {};
}

function resolveCodexBin() {
  const preferred = process.env.WORDAI_CODEX_BIN;
  if (preferred) {
    return preferred;
  }

  const bundledCodex = "/Applications/Codex.app/Contents/Resources/codex";
  if (fs.existsSync(bundledCodex)) {
    return bundledCodex;
  }

  return "codex";
}

function getProvider(requestProvider) {
  const provider = String(requestProvider || PROVIDER || "ollama").toLowerCase();
  if (provider !== "ollama" && provider !== "codex") {
    throw new Error(`Unsupported provider: ${provider}`);
  }
  return provider;
}

function getModel(provider, requestedModel) {
  if (requestedModel && String(requestedModel).trim()) {
    return String(requestedModel).trim();
  }
  return provider === "codex" ? CODEX_MODEL : OLLAMA_MODEL;
}

function buildCodexPrompt(action, text, customInstruction, documentMode) {
  const trimmedText = String(text || "").trim();
  const instruction =
    action === "custom"
      ? (customInstruction || "").trim() || "改写"
      : PROMPTS[action] || PROMPTS.rewrite;

  const prompt = [
    "你是 Word AI 的文本处理引擎。",
    "请严格按照要求处理文本。",
    "只输出最终处理后的文本。",
    "不要解释，不要添加标题、引号、项目符号、代码块或额外说明。",
    "",
    "处理要求：",
    instruction,
  ];

  if (!trimmedText) {
    prompt.push(
      "",
      documentMode === "selection"
        ? "当前没有选中文本。请直接根据要求输出可插入到 Word 文档中的结果。"
        : "请直接生成可写入 Word 文档的正文内容。"
    );
    return prompt.join("\n");
  }

  prompt.push("", "原文：", trimmedText);
  return prompt.join("\n");
}

async function transformWithOllama({ action, text, customInstruction, model, documentMode }) {
  const prompt = buildPrompt(action, text, customInstruction, documentMode);
  const response = await fetch(OLLAMA_URL, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model: getModel("ollama", model),
      messages: [{ role: "user", content: prompt }],
      stream: false,
    }),
  });

  if (!response.ok) {
    const body = await response.text();
    throw new Error(`Ollama returned ${response.status}: ${body}`);
  }

  const payload = await response.json();
  const result = payload?.message?.content?.trim();
  if (!result) {
    throw new Error("Ollama returned an empty result.");
  }

  return result;
}

async function transformWithCodex({ action, text, customInstruction, model, documentMode }) {
  const prompt = buildCodexPrompt(action, text, customInstruction, documentMode);
  const outputDir = fs.mkdtempSync(path.join(os.tmpdir(), "wordai-codex-"));
  const outputFile = path.join(outputDir, "last-message.txt");
  const args = [
    "exec",
    "--skip-git-repo-check",
    "--ephemeral",
    "--color",
    "never",
    "--output-last-message",
    outputFile,
  ];
  const resolvedModel = getModel("codex", model);

  if (resolvedModel) {
    args.push("--model", resolvedModel);
  }

  args.push("-");

  try {
    await new Promise((resolve, reject) => {
      const child = spawn(CODEX_BIN, args, {
        cwd: CODEX_WORKDIR,
        env: process.env,
        stdio: ["pipe", "pipe", "pipe"],
      });

      let stdout = "";
      let stderr = "";
      const timeout = setTimeout(() => {
        child.kill("SIGTERM");
      }, CODEX_TIMEOUT_MS);

      child.stdout.on("data", (chunk) => {
        stdout += chunk.toString("utf8");
      });

      child.stderr.on("data", (chunk) => {
        stderr += chunk.toString("utf8");
      });

      child.on("error", (error) => {
        clearTimeout(timeout);
        reject(error);
      });

      child.on("close", (code, signal) => {
        clearTimeout(timeout);
        if (signal) {
          return reject(new Error(`Codex was terminated by signal ${signal}.`));
        }
        if (code !== 0) {
          const details = [stderr.trim(), stdout.trim()].filter(Boolean).join("\n").slice(-4000);
          return reject(new Error(`Codex exited with code ${code}.${details ? `\n${details}` : ""}`));
        }
        return resolve();
      });

      child.stdin.end(prompt);
    });

    const result = fs.readFileSync(outputFile, "utf8").trim();
    if (!result) {
      throw new Error("Codex returned an empty result.");
    }
    return result;
  } finally {
    fs.rmSync(outputDir, { recursive: true, force: true });
  }
}

async function transformText(body) {
  const provider = getProvider(body.provider);
  const documentMode = getDocumentMode(body.documentMode);
  const request = { ...body, documentMode };
  if (provider === "codex") {
    return transformWithCodex(request);
  }
  return transformWithOllama(request);
}

const requestHandler = async (req, res) => {
  try {
    const url = new URL(req.url, `${PROTOCOL}://${req.headers.host}`);

    if (req.method === "OPTIONS") {
      res.writeHead(204, {
        "Access-Control-Allow-Origin": "*",
        "Access-Control-Allow-Methods": "GET,POST,OPTIONS",
        "Access-Control-Allow-Headers": "Content-Type",
      });
      return res.end();
    }

    if (url.pathname === "/health") {
      return sendJson(res, 200, { ok: true, provider: PROVIDER });
    }

    if (url.pathname === "/api/transform" && req.method === "POST") {
      const body = await readRequestBody(req);
      const documentMode = getDocumentMode(body.documentMode);
      const hasText = Boolean(String(body.text || "").trim());
      const action = String(body.action || "rewrite");

      if (action !== "custom" && !hasText) {
        return sendJson(res, 400, { error: "这个快捷动作需要选中文本；如果你想直接输入需求，请使用自定义输入框。" });
      }

      const provider = getProvider(body.provider);
      const result = await transformText({ ...body, documentMode, action });
      return sendJson(res, 200, {
        ok: true,
        action,
        documentMode,
        provider,
        result,
      });
    }

    let pathname = url.pathname;
    if (pathname === "/") {
      pathname = "/src/taskpane/taskpane.html";
    }

    const filePath = safeJoin(ROOT, pathname);
    const stat = fs.existsSync(filePath) ? fs.statSync(filePath) : null;
    if (!stat || !stat.isFile()) {
      return sendText(res, 404, "text/plain; charset=utf-8", "Not found");
    }

    const ext = path.extname(filePath).toLowerCase();
    const contentType = MIME_TYPES[ext] || "application/octet-stream";
    const body = fs.readFileSync(filePath);
    res.writeHead(200, {
      "Content-Type": contentType,
      "Content-Length": body.length,
      "Access-Control-Allow-Origin": "*",
      "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
      Pragma: "no-cache",
      Expires: "0",
    });
    return res.end(body);
  } catch (error) {
    return sendJson(res, 500, { error: error.message || String(error) });
  }
};

const server =
  PROTOCOL === "https"
    ? https.createServer({
        key: fs.readFileSync(KEY_PATH),
        cert: fs.readFileSync(CERT_PATH),
      }, requestHandler)
    : http.createServer(requestHandler);

server.listen(PORT, "127.0.0.1", () => {
  console.log(`Word AI add-in server running at ${PROTOCOL}://localhost:${PORT}`);
});
