// Testa a lógica do painel com um Word e uma página simulados.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = readFileSync(path.join(__dirname, "../src/taskpane/taskpane.js"), "utf8");

function setup({ text = "uma caza", corrected = "uma casa", pictures = [], fetch } = {}) {
  const elements = {};
  const getElementById = (id) =>
    (elements[id] ||= { hidden: false, disabled: false, textContent: "", value: "" });
  const word = { inserted: [], tracked: 0 };
  const range = {
    text,
    inlinePictures: { items: pictures, load() {} },
    load() {},
    track: () => (word.tracked += 1),
    untrack: () => (word.tracked -= 1),
    insertText(value) {
      word.inserted.push(value);
      return { select() {} };
    },
  };
  const context = { document: { getSelection: () => range }, sync: async () => {} };
  vm.runInNewContext(source, {
    document: { getElementById },
    Office: { HostType: { Word: "Word" }, onReady: (start) => start({ host: "Word" }) },
    Word: {
      InsertLocation: { replace: "Replace" },
      run: (...args) => args.at(-1)(context),
    },
    fetch:
      fetch ||
      (async (_url, { body }) =>
        Response.json({ original: JSON.parse(body).text, corrected, matches: [] })),
    AbortController,
    setTimeout,
    clearTimeout,
  });
  return { get: getElementById, range, word };
}

const settle = () => new Promise((resolve) => setImmediate(resolve));

test("não altera o documento antes de clicar em Aplicar", async () => {
  const { get, word } = setup();
  await get("correct").onclick();
  assert.deepEqual(word.inserted, []);
  await get("apply").onclick();
  await settle();
  assert.deepEqual(word.inserted, ["uma casa"]);
  assert.equal(word.tracked, 0);
});

test("recusa aplicar se o trecho original foi alterado", async () => {
  const { get, range, word } = setup();
  await get("correct").onclick();
  range.text = "outro texto";
  await get("apply").onclick();
  assert.deepEqual(word.inserted, []);
  assert.match(get("status").textContent, /foi alterado/);
});

test("recusa aplicar se o trecho contém imagem", async () => {
  const { get, word } = setup({ pictures: [{}] });
  await get("correct").onclick();
  await get("apply").onclick();
  assert.deepEqual(word.inserted, []);
});

test("seleção vazia não chama a API", async () => {
  const { get, word } = setup({ text: "  ", fetch: () => assert.fail("não deveria chamar") });
  await get("correct").onclick();
  await settle();
  assert.match(get("status").textContent, /Selecione um texto/);
  assert.equal(word.tracked, 0);
});

test("erro HTTP é exibido e libera o trecho", async () => {
  const { get, word } = setup({
    fetch: async () => Response.json({ error: "Serviço fora." }, { status: 502 }),
  });
  await get("correct").onclick();
  await settle();
  assert.match(get("status").textContent, /Serviço fora/);
  assert.equal(word.tracked, 0);
});
