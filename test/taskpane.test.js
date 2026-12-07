// Testa a lógica do painel com um Word e uma página simulados.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = readFileSync(path.join(__dirname, "../src/taskpane/taskpane.js"), "utf8");

function setup(options = {}) {
  const { text = "uma caza", suggestion = "uma casa", pictures = [], fetch } = options;
  const { warnings = [] } = options;
  const elements = {};
  const getElementById = (id) =>
    (elements[id] ||= {
      hidden: false,
      disabled: false,
      textContent: "",
      value: "",
      dataset: {},
    });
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
        Response.json({
          original: JSON.parse(body).text,
          suggestion,
          changed: suggestion !== null,
          warnings,
        })),
    AbortController,
    setTimeout,
    clearTimeout,
  });
  return { get: getElementById, range, word, context };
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

test("aplica a sugestão editada pelo usuário", async () => {
  const { get, word } = setup();
  await get("correct").onclick();
  get("suggestion").value = "uma casinha";
  get("suggestion").oninput();
  await get("apply").onclick();
  assert.deepEqual(word.inserted, ["uma casinha"]);
});

test("sem correção, informa o usuário e libera o trecho", async () => {
  const { get, word } = setup({ suggestion: null });
  await get("correct").onclick();
  await settle();
  assert.match(get("status").textContent, /Nenhuma correção/);
  assert.equal(word.tracked, 0);
});

test("parágrafos do Word não contam como mudança", async () => {
  const { get } = setup({ text: "um\rdois", suggestion: "um\ndois" });
  await get("correct").onclick();
  assert.equal(get("apply").disabled, true);
});

test("descartar e cancelar não alteram o documento", async () => {
  const discarded = setup();
  await discarded.get("correct").onclick();
  discarded.get("discard").onclick();
  await discarded.get("apply").onclick();
  assert.deepEqual(discarded.word.inserted, []);

  const cancelled = setup({
    fetch: (_url, { signal }) =>
      new Promise((_resolve, reject) => {
        signal.onabort = () => reject(new DOMException("cancelado", "AbortError"));
      }),
  });
  const running = cancelled.get("correct").onclick();
  await settle();
  cancelled.get("cancel").onclick();
  await running;
  await settle();
  assert.match(cancelled.get("status").textContent, /cancelada/);
  assert.equal(cancelled.word.tracked, 0);
});

test("mudar a seleção não faz a sugestão atingir outro trecho", async () => {
  const { get, word, context } = setup();
  await get("correct").onclick();
  context.document.getSelection = () => ({
    insertText: () => assert.fail("não pode alterar a nova seleção"),
  });
  await get("apply").onclick();
  assert.deepEqual(word.inserted, ["uma casa"]);
});

test("falha de rede é tratada na interface", async () => {
  const { get, word } = setup({ fetch: () => Promise.reject(new TypeError("offline")) });
  await get("correct").onclick();
  await settle();
  assert.match(get("status").textContent, /Não foi possível obter uma sugestão/);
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

test("cada trecho rastreado é liberado quando deixa de ser usado", async () => {
  const { get, range, word } = setup();
  await get("correct").onclick();
  assert.equal(word.tracked, 1); // sugestão pendente

  await get("correct").onclick(); // nova análise libera a anterior
  await settle();
  assert.equal(word.tracked, 1);

  get("discard").onclick();
  await settle();
  assert.equal(word.tracked, 0);

  await get("correct").onclick();
  range.text = "outro texto"; // aplicação recusada também libera
  await get("apply").onclick();
  await settle();
  assert.equal(word.tracked, 0);
});

test("descartar durante a aplicação é ignorado", async () => {
  const { get, word, context } = setup();
  await get("correct").onclick();
  let resume;
  context.sync = () => new Promise((resolve) => (resume = resolve));
  const applying = get("apply").onclick();
  get("discard").onclick();
  assert.equal(word.tracked, 1);
  assert.doesNotMatch(get("status").textContent, /descartada/);

  context.sync = async () => {};
  resume();
  await applying;
  await settle();
  assert.deepEqual(word.inserted, ["uma casa"]);
  assert.equal(word.tracked, 0);
});

test("sugestão suspeita é exibida, mas exige confirmação para aplicar", async () => {
  const { get, word } = setup({ warnings: ["Uma negação foi adicionada ou removida."] });
  await get("correct").onclick();
  assert.equal(get("result").hidden, false);
  assert.equal(get("warning").hidden, false);
  assert.equal(get("suggestion").value, "uma casa");
  assert.match(get("warning-reasons").textContent, /negação/);
  assert.equal(get("apply").disabled, true);
  await get("apply").onclick();
  assert.deepEqual(word.inserted, []);

  get("confirm-risk").checked = true;
  get("confirm-risk").onchange();
  get("suggestion").oninput(); // editar desfaz a confirmação
  assert.equal(get("apply").disabled, true);

  get("confirm-risk").checked = true;
  get("confirm-risk").onchange();
  await get("apply").onclick();
  assert.deepEqual(word.inserted, ["uma casa"]);
});

test("aplica duas correções em sequência, sem deixar trechos rastreados", async () => {
  const { get, range, word } = setup();
  await get("correct").onclick();
  await get("apply").onclick();
  await settle();

  range.text = "outra caza";
  await get("correct").onclick();
  assert.equal(word.tracked, 1);
  await get("apply").onclick();
  await settle();
  assert.equal(word.inserted.length, 2);
  assert.equal(word.tracked, 0);
});

test("o alerta de uma sugestão não passa para a seguinte", async () => {
  const warnings = ["Uma negação foi adicionada ou removida."];
  const { get } = setup({ warnings });
  await get("correct").onclick();
  get("confirm-risk").checked = true;
  get("confirm-risk").onchange();

  await get("correct").onclick(); // nova análise exige nova confirmação
  assert.equal(get("confirm-risk").checked, false);
  assert.equal(get("apply").disabled, true);

  warnings.length = 0;
  await get("correct").onclick();
  assert.equal(get("warning").hidden, true);
  assert.equal(get("confirm-row").hidden, true);
  assert.equal(get("apply").disabled, false);
});

test("cancelar durante a leitura da resposta conta como cancelamento", async () => {
  const { get, word } = setup({
    fetch: async () => ({
      ok: true,
      json: () => Promise.reject(new DOMException("cancelado", "AbortError")),
    }),
  });
  await get("correct").onclick();
  await settle();
  assert.match(get("status").textContent, /cancelada/);
  assert.equal(word.tracked, 0);
});
