/* global document, Office, Word, fetch, window */

const API_URL = "https://localhost:3001/correct";
let pending = null;
let busy = false;

function element(id) { return document.getElementById(id); }
function message(text) { element("status").textContent = text; }
function showSuggestion(original, corrected) {
  element("original").textContent = original;
  element("suggestion").textContent = corrected;
  element("result").hidden = false;
  element("apply").disabled = original === corrected;
}
function clearSuggestion() {
  pending = null;
  element("result").hidden = true;
  element("apply").disabled = true;
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) return;
  element("sideload-msg").hidden = true;
  element("app-body").hidden = false;
  if (!Office.context.requirements.isSetSupported("WordApi", "1.3")) {
    message("Este Word não oferece a API necessária para comparar a posição da seleção.");
    return;
  }
  element("correct").onclick = run;
  element("apply").onclick = applySuggestion;
});

async function run() {
  if (busy) return;
  clearSuggestion();
  busy = true;
  element("correct").disabled = true;
  message("Lendo a seleção...");
  try {
    const selection = await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.load("text");
      await context.sync();
      return range.text;
    });
    if (!selection.trim()) { message("Selecione um texto no Word antes de corrigir."); return; }
    if (selection.length > 10000) { message("Selecione até 10.000 caracteres."); return; }
    message("Consultando a API local...");
    const response = await fetch(API_URL, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text: selection }),
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || `Erro HTTP ${response.status}`);
    if (data.original !== selection || typeof data.corrected !== "string") throw new Error("Resposta inesperada da API.");
    pending = { original: selection, corrected: data.corrected };
    showSuggestion(selection, data.corrected);
    message(selection === data.corrected ? "Nenhuma mudança sugerida." : "Revise a sugestão antes de aplicar.");
  } catch (error) {
    clearSuggestion();
    message(`Não foi possível corrigir: ${error.message}. Verifique se a API HTTPS está aberta.`);
  } finally {
    busy = false;
    element("correct").disabled = false;
  }
}

async function applySuggestion() {
  if (!pending || busy) return;
  const { original, corrected } = pending;
  if (!window.confirm(`Aplicar esta sugestão ao texto selecionado?\n\n${corrected}`)) return;
  busy = true;
  element("apply").disabled = true;
  element("correct").disabled = true;
  try {
    await Word.run(async (context) => {
      const selected = context.document.getSelection();
      selected.load("text");
      await context.sync();
      if (selected.text !== original) throw new Error("A seleção mudou. Selecione o trecho original e corrija novamente.");


      const matches = context.document.body.search(original, { matchCase: true, matchWholeWord: false });
      matches.load("items");
      await context.sync();
      if (matches.items.length !== 1) throw new Error("Há trechos iguais no documento. Corrija um trecho único para aplicar com segurança.");
      const relation = selected.compareLocationWith(matches.items[0]);
      await context.sync();
      if (relation.value !== Word.LocationRelation.equal) throw new Error("A seleção mudou de posição. Corrija novamente.");
      selected.insertText(corrected, Word.InsertLocation.replace);
      await context.sync();
    });
    clearSuggestion();
    message("Sugestão aplicada ao documento.");
  } catch (error) {
    clearSuggestion();
    message(`Não foi possível aplicar: ${error.message}`);
  } finally {
    busy = false;
    element("correct").disabled = false;
  }
}
