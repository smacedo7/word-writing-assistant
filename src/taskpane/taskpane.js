/* global document, Office, Word, fetch, AbortController, setTimeout, clearTimeout */

const API_URL = "https://localhost:3001/correct";
let pending = null;
let busy = false;
let request = null; // AbortController da requisição em andamento
const REQUEST_TIMEOUT_MS = 40000; // maior que o limite de 30 s do servidor

function element(id) {
  return document.getElementById(id);
}
// state: "loading", "success", "warning", "error" ou vazio (informação neutra).
function message(text, state = "") {
  const status = element("status");
  status.textContent = text;
  if (state) status.dataset.state = state;
  else delete status.dataset.state;
}
function showSuggestion(original, suggestion, warnings) {
  const suspicious = warnings.length > 0;
  element("warning").hidden = !suspicious;
  element("confirm-row").hidden = !suspicious;
  element("warning-reasons").textContent = warnings.join(" ");
  element("confirm-risk").checked = false;
  element("result").dataset.suspicious = String(suspicious);
  element("original").textContent = original;
  element("suggestion").value = suggestion;
  element("result").hidden = false;
  updateApplyButton();
}
// Exige sugestão (talvez editada) não vazia e diferente do original e, se houver alerta,
// a confirmação extra do usuário.
function updateApplyButton() {
  const value = element("suggestion").value;
  const confirmed = !pending?.suspicious || element("confirm-risk").checked;
  element("apply").disabled = !pending || !value.trim() || value === pending.original || !confirmed;
}
// A confirmação vale para o texto que o usuário viu: editar exige confirmar de novo.
function onSuggestionEdited() {
  element("confirm-risk").checked = false;
  updateApplyButton();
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
  element("suggestion").oninput = onSuggestionEdited;
  element("confirm-risk").onchange = updateApplyButton;
  element("discard").onclick = () => {
    // Durante a aplicação o trecho ainda está em uso e não pode ser liberado.
    if (busy) return;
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
    if (!data.changed) {
      message("Nenhuma correção sugerida.", "success");
      return;
    }
    pending = { ...captured, original, suspicious: data.warnings.length > 0 };
    showSuggestion(original, data.suggestion, data.warnings);
    if (pending.suspicious) message("Sugestão de maior risco. Veja o alerta abaixo.", "warning");
    else message("Sugestão gerada com sucesso. Revise antes de aplicar.", "success");
  } catch (error) {
    clearSuggestion();
    if (error.name === "AbortError") message("Análise cancelada ou sem resposta a tempo.");
    else message(`Não foi possível obter uma sugestão. ${error.message}`, "error");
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
    // Um corpo que não é JSON vira {}, mas o cancelamento precisa continuar sendo cancelamento.
    const data = await response.json().catch((error) => {
      if (error.name === "AbortError") throw error;
      return {};
    });
    if (!response.ok) throw new Error(data.error || `Erro HTTP ${response.status}`);
    const complete = typeof data.suggestion === "string" && Array.isArray(data.warnings);
    if (data.original !== text || (data.changed && !complete)) {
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
  updateApplyButton(); // garante as regras mesmo que o botão seja acionado por outro meio
  if (element("apply").disabled || busy) return;
  const { range, snapshot } = pending;
  const corrected = element("suggestion").value; // inclui edições manuais
  busy = true;
  element("apply").disabled = true;
  element("discard").disabled = true;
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
    element("discard").disabled = false;
    element("correct").disabled = false;
  }
}
