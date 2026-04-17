function setStatus(message) {
  const status = document.getElementById("status");
  status.textContent = message;
}

function summarizeResult(text) {
  const content = String(text || "").trim().replace(/\s+/g, " ");
  if (!content) {
    return "模型返回了空结果。";
  }
  if (content.length <= 120) {
    return content;
  }
  return `${content.slice(0, 120)}...`;
}

function currentProviderLabel() {
  return WordAI.providerLabel(WordAI.getProvider());
}

function currentDocumentModeLabel() {
  return WordAI.documentModeLabel(WordAI.getDocumentMode());
}

function setSelection(text) {
  const selection = document.getElementById("selection");
  selection.textContent = text || "未选中文本。先回到 Word 里选一段，再回来点按钮。";
}

function syncDocumentModeUi() {
  const mode = WordAI.getDocumentMode();
  const modeSelect = document.getElementById("documentModeSelect");
  const modeHint = document.getElementById("documentModeHint");
  const customInstruction = document.getElementById("customInstruction");
  const customRun = document.getElementById("customRun");
  const quickActionsHint = document.getElementById("quickActionsHint");

  modeSelect.value = mode;

  if (mode === "compose") {
    modeHint.textContent = "空白页直写更偏向直接生成内容。没有选区时，自定义输入会直接在光标处写入结果。";
    customInstruction.placeholder = "例如：写一封给客户的项目周报邮件，语气专业，分三段。";
    customRun.textContent = "发送并写入文档";
    quickActionsHint.textContent = "快捷操作仍然可用，但它们需要有选中文本；自定义输入在有无选区时都能工作。";
    return;
  }

  modeHint.textContent = "选中改写更偏向处理当前选区。没有选区时，自定义输入也一样可以直接生成内容。";
  customInstruction.placeholder = "例如：把这段话改成更像给客户发的邮件。";
  customRun.textContent = "发送并写入文档";
  quickActionsHint.textContent = "这些按钮也会出现在 Word 的原生 Add-ins 标签页里。";
}

function syncProviderUi() {
  const provider = WordAI.getProvider();
  const providerSelect = document.getElementById("providerSelect");
  const providerHint = document.getElementById("providerHint");
  providerSelect.value = provider;
  providerHint.textContent = `${WordAI.providerLabel(provider)} 已启用。快捷按钮和 Ribbon 按钮都会使用这个后端。`;
}

function makeInputFriendly(element) {
  const focusElement = () => {
    window.setTimeout(() => element.focus(), 0);
  };

  element.addEventListener("mousedown", focusElement);
  element.addEventListener("touchstart", focusElement, { passive: true });
  element.addEventListener("click", focusElement);
  element.addEventListener("keydown", (event) => {
    event.stopPropagation();
  });
}

async function refreshSelection(options = {}) {
  const { preserveStatus = false } = options;
  try {
    const text = await WordAI.getSelectionText();
    setSelection(text ? text : "");
    if (!preserveStatus) {
      setStatus(text ? `已读取 ${text.length} 个字符。当前模式：${currentDocumentModeLabel()}。当前后端：${currentProviderLabel()}。` : `没有检测到选区。当前模式：${currentDocumentModeLabel()}。当前后端：${currentProviderLabel()}。`);
    }
  } catch (error) {
    setStatus(error.message || String(error));
  }
}

async function runAction(action, customInstruction) {
  const label = WordAI.actionLabel(action);
  const providerLabel = currentProviderLabel();
  try {
    const selectedText = await WordAI.getSelectionText();
    const effectiveModeLabel = WordAI.documentModeLabel(
      WordAI.getEffectiveDocumentMode(action, selectedText)
    );

    setStatus(`正在通过 ${providerLabel} 执行：${label}。当前模式：${effectiveModeLabel}…`);
    const result = await WordAI.generateAction(action, customInstruction);
    setStatus(`已收到 ${providerLabel} 回复：${summarizeResult(result)}`);

    try {
      await WordAI.replaceSelectionText(result);
      setStatus(`已完成：${label}。当前模式 ${effectiveModeLabel}，当前后端 ${providerLabel}，结果长度 ${result.length} 个字符。\n回复预览：${summarizeResult(result)}`);
    } catch (insertError) {
      setStatus(`模型已经回复，但写入 Word 失败：${insertError.message || String(insertError)}\n回复预览：${summarizeResult(result)}`);
    }

    await refreshSelection({ preserveStatus: true });
  } catch (error) {
    setStatus(error.message || String(error));
  }
}

function renderActions() {
  const container = document.getElementById("quick-actions");
  container.innerHTML = "";

  const actions = [
    "rewrite",
    "translate_en",
    "translate_zh",
    "summarize",
    "expand",
    "fix",
    "formal",
  ];

  for (const action of actions) {
    const button = document.createElement("button");
    button.className = "btn btn-accent";
    button.textContent = WordAI.actionLabel(action);
    button.addEventListener("click", () => runAction(action));
    container.appendChild(button);
  }
}

Office.onReady(() => {
  renderActions();
  syncProviderUi();
  syncDocumentModeUi();
  makeInputFriendly(document.getElementById("providerSelect"));
  makeInputFriendly(document.getElementById("documentModeSelect"));
  makeInputFriendly(document.getElementById("customInstruction"));
  refreshSelection();

  document.getElementById("providerSelect").addEventListener("change", (event) => {
    const provider = WordAI.setProvider(event.target.value);
    syncProviderUi();
    setStatus(`已切换到 ${WordAI.providerLabel(provider)}。后续操作都会使用这个后端。`);
  });
  document.getElementById("documentModeSelect").addEventListener("change", (event) => {
    const mode = WordAI.setDocumentMode(event.target.value);
    syncDocumentModeUi();
    setStatus(`已切换到 ${WordAI.documentModeLabel(mode)}。`);
    refreshSelection();
  });
  document.getElementById("refreshSelection").addEventListener("click", refreshSelection);
  document.getElementById("customRun").addEventListener("click", async () => {
    const instruction = document.getElementById("customInstruction").value.trim();
    if (!instruction) {
      setStatus("请输入自定义指令。");
      return;
    }
    await runAction("custom", instruction);
  });
});
