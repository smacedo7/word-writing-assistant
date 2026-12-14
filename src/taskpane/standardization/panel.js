// Abas do painel e interface do verificador de padronização.
/* global document, Office, require */
const { analyzeDocument } = require("./detectors");
const { readParagraphs, selectIssue, applyFixes } = require("./documentActions");

const TABS = ["correction", "standard"];
let snapshot = []; // textos dos parágrafos na última verificação
let issues = [];
let busy = false;

function element(id) {
  return document.getElementById(id);
}

function showTab(name) {
  TABS.forEach((tab) => {
    const active = tab === name;
    element(`tab-${tab}`).setAttribute("aria-selected", String(active));
    element(`panel-${tab}`).hidden = !active;
  });
}

function message(text, state = "") {
  const status = element("standard-status");
  status.textContent = text;
  if (state) status.dataset.state = state;
  else delete status.dataset.state;
}

function plural(count, one, many) {
  return `${count} ${count === 1 ? one : many}`;
}

function summary() {
  if (!snapshot.some((text) => text.trim())) return "O documento está vazio.";
  if (!issues.length) return "Nenhum problema encontrado.";
  return `${plural(issues.length, "problema encontrado", "problemas encontrados")}.`;
}

function createElement(tag, className, text = "") {
  const node = document.createElement(tag);
  if (className) node.className = className;
  node.textContent = text;
  return node;
}

function createButton(label, className, onClick) {
  const button = createElement("button", className, label);
  button.type = "button";
  button.onclick = onClick;
  return button;
}

function createExcerpt({ before, match, after }) {
  const excerpt = createElement("p", "excerpt");
  // Mostra os espaços do trecho com "·" para que o problema fique visível.
  const highlight = createElement(
    "mark",
    "",
    match.replace(/ {2,}|^ /g, (s) => "·".repeat(s.length))
  );
  excerpt.append(before, highlight, after);
  return excerpt;
}

function createCard(issue) {
  const card = createElement("li", "issue");
  const actions = createElement("div", "actions");
  actions.append(createButton("Localizar", "secondary", () => locate(issue)));
  if (issue.fix) actions.append(createButton("Corrigir", "", () => fix([issue])));
  card.append(
    createElement("h2", "", issue.type),
    createExcerpt(issue.excerpt),
    createElement("p", "", issue.explanation),
    createElement("p", "suggestion-text", `Sugestão: ${issue.suggestion}`),
    actions
  );
  return card;
}

function render() {
  element("issues").replaceChildren(...issues.map(createCard));
  const fixable = issues.filter((issue) => issue.fix).length;
  element("fix-all").hidden = !fixable;
  element("fix-all").textContent = `Corrigir tudo (${fixable})`;
}

function setBusy(value) {
  busy = value;
  element("verify").disabled = value;
  element("fix-all").disabled = value;
  element("issues")
    .querySelectorAll("button")
    .forEach((button) => {
      button.disabled = value;
    });
}

// Executa uma ação por vez e trata os erros em um só lugar.
async function runExclusive(loadingText, errorText, action) {
  if (busy) return;
  setBusy(true);
  message(loadingText, "loading");
  try {
    await action();
  } catch (error) {
    message(`${errorText} ${error.message}`, "error");
  } finally {
    setBusy(false);
  }
}

async function refresh() {
  snapshot = [];
  issues = [];
  render(); // uma falha na leitura não pode deixar resultados antigos na tela
  snapshot = await readParagraphs();
  issues = analyzeDocument(snapshot);
  render();
}

function verify() {
  return runExclusive(
    "Lendo o documento...",
    "Não foi possível verificar o documento.",
    async () => {
      await refresh();
      message(summary(), issues.length ? "warning" : "success");
    }
  );
}

function locate(issue) {
  return runExclusive("Localizando o trecho...", "Não foi possível localizar.", async () => {
    const exact = await selectIssue(snapshot, issue);
    message(
      exact ? "Trecho selecionado no documento." : "O parágrafo do trecho foi selecionado.",
      "success"
    );
  });
}

function fix(targets) {
  return runExclusive("Corrigindo...", "Não foi possível corrigir.", async () => {
    const count = await applyFixes(snapshot, targets);
    const done = plural(count, "correção aplicada", "correções aplicadas");
    await refresh().catch(() => {
      throw new Error(`Houve ${done}, mas a nova leitura falhou. Verifique novamente.`);
    });
    message(`${done}. ${summary()}`, "success");
  });
}

function startPanel() {
  TABS.forEach((tab) => {
    element(`tab-${tab}`).onclick = () => showTab(tab);
  });
  element("verify").onclick = verify;
  element("fix-all").onclick = () => fix(issues);
}

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) startPanel();
});
