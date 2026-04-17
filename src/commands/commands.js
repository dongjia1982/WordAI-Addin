function finish(event) {
  if (event && typeof event.completed === "function") {
    event.completed();
  }
}

function runCommand(action) {
  return async (event) => {
    try {
      await WordAI.applyAction(action);
    } catch (error) {
      console.error(error);
      alert(error.message || String(error));
    } finally {
      finish(event);
    }
  };
}

Office.onReady(() => {
  Office.actions.associate("rewrite", runCommand("rewrite"));
  Office.actions.associate("translate_en", runCommand("translate_en"));
  Office.actions.associate("translate_zh", runCommand("translate_zh"));
  Office.actions.associate("summarize", runCommand("summarize"));
  Office.actions.associate("expand", runCommand("expand"));
  Office.actions.associate("fix", runCommand("fix"));
  Office.actions.associate("formal", runCommand("formal"));
});
