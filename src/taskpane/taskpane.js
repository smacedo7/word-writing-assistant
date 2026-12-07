/* global document, Office, Word, fetch, AbortController, setTimeout, clearTimeout */

const API_URL = "https://localhost:3001/correct";
let pending = null;
let busy = false;
let request = null; // AbortController da requisição em andamento
const REQUEST_TIMEOUT_MS = 15000;
const STATUS_LABELS = {
  applied: "incluída na sugestão",
  conflict: "não incluída: conflita com outra",
  no_replacement: "sem alternativa automática",
};

function element(id) {
  return document.getElementById(id);
}
// state: "loading", "success", "error" ou vazio (informação neutra).
function message(text, state = "") {
  const status = element("status");
  status.textContent = text;
  if (state) status.dataset.state = state;
  else delete status.dataset.state;
}
function showSuggestion(original, corrected) {
  element("original").textContent = original;
  element("suggestion").value = corrected;
  element("result").hidden = false;
  updateApplyButton();
}
// Só permite aplicar se a sugestão (talvez editada) não for vazia nem igual ao original.
function updateApplyButton() {
  const value = element("suggestion").value;
  element("apply").disabled = !pending || !value.trim() || value === pending.original;
}
function showMatches(original, matches) {
  element("matches-title").hidden = matches.length === 0;
  element("matches").replaceChildren(
    ...matches.map(({ offset, length, message: reason, replacements, status }) => {
      const item = document.createElement("li");
      const excerpt = original.slice(offset, offset + length);
      const options = replacements.slice(0, 3).join(", ");
      // textContent nunca interpreta HTML vindo do documento ou da API.
      item.textContent =
        `“${excerpt}”: ${reason}` +
        (options ? ` Alternativas: ${options}.` : "") +
        ` (${STATUS_LABELS[status]})`;
      return item;
    })
  );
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
  element("suggestion").oninput = updateApplyButton;
  element("discard").onclick = () => {
    clearSuggestion();
    message("Sugestão descartada. O documento não foi alterado.");
  };
  element("cancel").onclick = () => request?.abort();
});

async function run() {
  if (busy) return;
  clearSuggestion();
  busy = true;
  element("correct").disabled = true;
  message("Lendo a seleção...", "loading");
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
      message("Selecione um texto no Word antes de corrigir.", "error");
      return;
    }
    if (original.length > 10000) {
      message("Selecione até 10.000 caracteres.", "error");
      return;
    }
    message("Analisando o texto...", "loading");
    const data = await requestCorrection(original);
    pending = { ...captured, original };
    showSuggestion(original, data.corrected);
    showMatches(original, data.matches);
    if (original === data.corrected) {
      message("Nenhuma mudança automática sugerida.", "success");
    } else {
      message("Revise a sugestão antes de aplicar.", "success");
    }
  } catch (error) {
    clearSuggestion();
    if (error.name === "AbortError") message("Análise cancelada ou sem resposta a tempo.");
    else message(`Não foi possível corrigir: ${error.message}`, "error");
  } finally {
    // Se a sugestão não foi guardada, o trecho rastreado não será mais usado.
    if (captured && !pending) releaseRange(captured.range);
    busy = false;
    element("correct").disabled = false;
  }
}

async function requestCorrection(text) {
  request = new AbortController();
  const timer = setTimeout(() => request.abort(), REQUEST_TIMEOUT_MS);
  element("cancel").hidden = false;
  try {
    let response;
    try {
      response = await fetch(API_URL, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ text }),
        signal: request.signal,
      });
    } catch (error) {
      if (error.name === "AbortError") throw error;
      throw new Error("A API local não respondeu. Verifique se ela está rodando em HTTPS.");
    }
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(data.error || `Erro HTTP ${response.status}`);
    if (
      data.original !== text ||
      typeof data.corrected !== "string" ||
      !Array.isArray(data.matches)
    ) {
      throw new Error("Resposta inesperada da API.");
    }
    return data;
  } finally {
    clearTimeout(timer);
    element("cancel").hidden = true;
    request = null;
  }
}

async function applySuggestion() {
  if (!pending || busy) return;
  const { range, snapshot } = pending;
  const corrected = element("suggestion").value; // inclui edições manuais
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
    message("Sugestão aplicada ao trecho analisado.", "success");
  } catch (error) {
    message(`Não foi possível aplicar: ${error.message}`, "error");
  } finally {
    clearSuggestion();
    busy = false;
    element("correct").disabled = false;
  }
}
