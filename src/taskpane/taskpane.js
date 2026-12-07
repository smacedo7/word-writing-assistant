/* global document, Office, Word, fetch */

const API_URL = "https://localhost:3001/correct";
let pending = null;
let busy = false;

function element(id) {
  return document.getElementById(id);
}
function message(text) {
  element("status").textContent = text;
}
function showSuggestion(original, corrected) {
  element("original").textContent = original;
  element("suggestion").textContent = corrected;
  element("result").hidden = false;
  element("apply").disabled = original === corrected;
}
// Um Range "rastreado" continua apontando para o mesmo trecho entre chamadas de Word.run,
// mesmo que o usuário mude a seleção. Quando não for mais usado, precisa ser liberado.
async function releaseRange(range) {
  try {
    await Word.run(range, async (context) => {
      range.untrack();
      await context.sync();
    });
  } catch {
    // O trecho pode já não existir; não há o que liberar.
  }
}
function clearSuggestion() {
  if (pending) releaseRange(pending.range);
  pending = null;
  element("result").hidden = true;
  element("apply").disabled = true;
}
// O Word separa parágrafos com "\r"; a API e a página usam "\n".
function normalize(text) {
  return text.replace(/\r\n?/g, "\n");
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) return;
  element("sideload-msg").hidden = true;
  element("app-body").hidden = false;
  element("correct").onclick = run;
  element("apply").onclick = applySuggestion;
});

async function run() {
  if (busy) return;
  clearSuggestion();
  busy = true;
  element("correct").disabled = true;
  message("Lendo a seleção...");
  let captured = null;
  try {
    captured = await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.load("text");
      await context.sync();
      range.track();
      await context.sync();
      return { range, snapshot: range.text };
    });
    const original = normalize(captured.snapshot);
    if (!original.trim()) {
      message("Selecione um texto no Word antes de corrigir.");
      return;
    }
    if (original.length > 10000) {
      message("Selecione até 10.000 caracteres.");
      return;
    }
    message("Consultando a API local...");
    const response = await fetch(API_URL, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text: original }),
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || `Erro HTTP ${response.status}`);
    if (data.original !== original || typeof data.corrected !== "string") {
      throw new Error("Resposta inesperada da API.");
    }
    pending = { ...captured, original, corrected: data.corrected };
    showSuggestion(original, data.corrected);
    message(
      original === data.corrected
        ? "Nenhuma mudança sugerida."
        : "Revise a sugestão antes de aplicar."
    );
  } catch (error) {
    clearSuggestion();
    message(`Não foi possível corrigir: ${error.message}. Verifique se a API HTTPS está aberta.`);
  } finally {
    // Se a sugestão não foi guardada, o trecho rastreado não será mais usado.
    if (captured && !pending) releaseRange(captured.range);
    busy = false;
    element("correct").disabled = false;
  }
}

async function applySuggestion() {
  if (!pending || busy) return;
  const { range, snapshot, corrected } = pending;
  busy = true;
  element("apply").disabled = true;
  element("correct").disabled = true;
  try {
    // Passar o Range para Word.run reutiliza o contexto em que ele foi criado.
    await Word.run(range, async (context) => {
      range.load("text");
      range.inlinePictures.load("items");
      await context.sync();
      if (range.text !== snapshot) {
        throw new Error("O trecho original foi alterado. Selecione-o e corrija novamente.");
      }
      if (range.inlinePictures.items.length) {
        throw new Error("O trecho contém imagens, que seriam apagadas. Selecione apenas texto.");
      }
      // Substitui o trecho analisado, não a seleção atual, e o seleciona para conferência.
      range.insertText(corrected, Word.InsertLocation.replace).select();
      await context.sync();
    });
    message("Sugestão aplicada ao trecho analisado.");
  } catch (error) {
    message(`Não foi possível aplicar: ${error.message}`);
  } finally {
    clearSuggestion();
    busy = false;
    element("correct").disabled = false;
  }
}
