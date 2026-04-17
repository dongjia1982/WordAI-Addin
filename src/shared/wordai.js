(() => {
  const REQUEST_TIMEOUT_MS = 90000;
  const PROVIDERS = {
    ollama: {
      label: "Ollama",
      description: "本机快速模式",
    },
    codex: {
      label: "Codex",
      description: "Codex CLI 模式",
    },
  };
  const PROVIDER_STORAGE_KEY = "wordai.provider";
  const DOCUMENT_MODES = {
    selection: {
      label: "选中改写",
      description: "处理当前选中的文字",
    },
    compose: {
      label: "空白页直写",
      description: "不依赖选区，按指令直接写内容",
    },
  };
  const DOCUMENT_MODE_STORAGE_KEY = "wordai.documentMode";

  const ACTIONS = {
    rewrite: {
      label: "改写优化",
      description: "让文字更流畅自然。",
    },
    translate_en: {
      label: "翻译成英文",
      description: "把选区翻译成英文。",
    },
    translate_zh: {
      label: "翻译成中文",
      description: "把英文选区翻译成中文。",
    },
    summarize: {
      label: "总结",
      description: "用简洁方式概括内容。",
    },
    expand: {
      label: "扩写",
      description: "补充细节并拉长内容。",
    },
    fix: {
      label: "修正语法",
      description: "修正语法和用词错误。",
    },
    formal: {
      label: "商务风格",
      description: "改写成更正式商务风格。",
    },
  };

  function getServerBaseUrl() {
    return window.location.origin;
  }

  function normalizeProvider(value) {
    const provider = String(value || "ollama").toLowerCase();
    return PROVIDERS[provider] ? provider : "ollama";
  }

  function getProvider() {
    try {
      return normalizeProvider(window.localStorage.getItem(PROVIDER_STORAGE_KEY));
    } catch (_error) {
      return "ollama";
    }
  }

  function setProvider(provider) {
    const normalized = normalizeProvider(provider);
    try {
      window.localStorage.setItem(PROVIDER_STORAGE_KEY, normalized);
    } catch (_error) {
      // Ignore storage issues and continue using the normalized value in-memory.
    }
    return normalized;
  }

  function providerLabel(provider) {
    return PROVIDERS[normalizeProvider(provider)].label;
  }

  function normalizeDocumentMode(value) {
    const mode = String(value || "selection").toLowerCase();
    return DOCUMENT_MODES[mode] ? mode : "selection";
  }

  function getDocumentMode() {
    try {
      return normalizeDocumentMode(window.localStorage.getItem(DOCUMENT_MODE_STORAGE_KEY));
    } catch (_error) {
      return "selection";
    }
  }

  function setDocumentMode(mode) {
    const normalized = normalizeDocumentMode(mode);
    try {
      window.localStorage.setItem(DOCUMENT_MODE_STORAGE_KEY, normalized);
    } catch (_error) {
      // Ignore storage issues and continue using the normalized value in-memory.
    }
    return normalized;
  }

  function documentModeLabel(mode) {
    return DOCUMENT_MODES[normalizeDocumentMode(mode)].label;
  }

  function getEffectiveDocumentMode(action, text) {
    if (action === "custom" && !String(text || "").trim()) {
      return "compose";
    }
    return getDocumentMode();
  }

  async function getSelectionText() {
    return Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();
      return (selection.text || "").trim();
    });
  }

  async function replaceSelectionText(text) {
    return Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.insertText(text, Word.InsertLocation.replace);
      await context.sync();
    });
  }

  async function fetchTransform(action, text, customInstruction) {
    const effectiveDocumentMode = getEffectiveDocumentMode(action, text);
    const controller = new AbortController();
    const timeout = window.setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);
    const response = await fetch(`${getServerBaseUrl()}/api/transform`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        action,
        text,
        customInstruction,
        model: window.WordAIModel || undefined,
        provider: getProvider(),
        documentMode: effectiveDocumentMode,
      }),
      signal: controller.signal,
    }).finally(() => {
      window.clearTimeout(timeout);
    });

    let payload;
    try {
      payload = await response.json();
    } catch (_error) {
      payload = null;
    }

    if (!response.ok || !payload?.ok) {
      throw new Error(payload?.error || `Request failed with ${response.status}`);
    }
    return payload.result;
  }

  async function generateAction(action, customInstruction) {
    const text = await getSelectionText();
    if (action !== "custom" && !text) {
      throw new Error("这个快捷动作需要选中文本；如果你想直接输入需求，请使用自定义输入框。");
    }

    try {
      return await fetchTransform(action, text, customInstruction);
    } catch (error) {
      if (error?.name === "AbortError") {
        throw new Error("请求超时了。请再试一次，或先切回 Ollama。");
      }
      throw error;
    }
  }

  async function applyAction(action, customInstruction) {
    const result = await generateAction(action, customInstruction);
    await replaceSelectionText(result);
    return result;
  }

  function actionLabel(action) {
    return ACTIONS[action]?.label || action;
  }

  window.WordAI = {
    ACTIONS,
    DOCUMENT_MODES,
    PROVIDERS,
    actionLabel,
    applyAction,
    documentModeLabel,
    fetchTransform,
    generateAction,
    getEffectiveDocumentMode,
    getDocumentMode,
    getSelectionText,
    getProvider,
    providerLabel,
    replaceSelectionText,
    setDocumentMode,
    setProvider,
  };
})();
