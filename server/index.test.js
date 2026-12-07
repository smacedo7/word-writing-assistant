const { test } = require("node:test");
const assert = require("node:assert/strict");
const { app } = require("./index");
const { buildSuggestion } = require("./languagetool");

async function withServer(callback) {
  const server = app.listen(0, "127.0.0.1");
  try {
    await new Promise((resolve) => server.once("listening", resolve));
    return await callback(`http://127.0.0.1:${server.address().port}`);
  } finally {
    delete app.locals.fetch;
    await new Promise((resolve) => server.close(resolve));
  }
}

const match = (offset, length, ...values) => ({
  offset,
  length,
  message: "teste",
  replacements: values.map((value) => ({ value })),
});

const post = (url, body) =>
  fetch(`${url}/correct`, {
    method: "POST",
    headers: { "Content-Type": "application/json", Origin: "https://localhost:3000" },
    body,
  });

test("aplica a primeira alternativa mesmo quando o tamanho muda", () => {
  const { corrected } = buildSuggestion("Nos vai a escola.", [
    match(8, 1, "à"),
    match(0, 7, "Nós vamos", "Nós iremos"),
  ]);
  assert.equal(corrected, "Nós vamos à escola.");
});

test("não aplica sugestões sobrepostas, vazias ou fora do texto", () => {
  const { corrected, matches } = buildSuggestion("abcdef", [
    match(0, 3, "X"),
    match(2, 2, "Y"),
    match(4, 1),
    match(5, 10, "Z"),
  ]);
  assert.equal(corrected, "abcdef");
  assert.deepEqual(
    matches.map((item) => item.status),
    ["conflict", "conflict", "no_replacement"]
  );
});

test("índices continuam corretos depois de emoji", () => {
  assert.equal(buildSuggestion("😀 caza", [match(3, 4, "casa")]).corrected, "😀 casa");
});

test("GET / responde", () =>
  withServer(async (url) => {
    const response = await fetch(url);
    assert.equal(response.status, 200);
    assert.equal((await response.json()).mode, "languagetool");
  }));

test("POST /correct valida a entrada", () =>
  withServer(async (url) => {
    for (const text of [null, "", " ", 1, "x".repeat(10001)]) {
      assert.equal((await post(url, JSON.stringify({ text }))).status, 400);
    }
    assert.equal((await post(url, "{")).status, 400);
  }));

test("POST /correct envia o formulário e interpreta a resposta", () =>
  withServer(async (url) => {
    app.locals.fetch = async (_url, options) => {
      assert.equal(options.method, "POST");
      assert.equal(options.body.get("language"), "pt-BR");
      assert.equal(options.body.get("text"), "uma caza");
      return Response.json({ matches: [match(4, 4, "casa")] });
    };
    const response = await post(url, JSON.stringify({ text: "uma caza" }));
    assert.equal(response.status, 200);
    assert.equal(response.headers.get("access-control-allow-origin"), "https://localhost:3000");
    const data = await response.json();
    assert.equal(data.corrected, "uma casa");
    assert.equal(data.matches[0].status, "applied");
  }));

test("falhas do LanguageTool viram erros HTTP legíveis", () =>
  withServer(async (url) => {
    const cases = [
      [async () => new Response("", { status: 429 }), 429],
      [async () => new Response("", { status: 500 }), 502],
      [async () => new Response("não é json"), 502],
      [async () => Response.json({}), 502],
      [() => Promise.reject(new TypeError("sem rede")), 502],
      [() => Promise.reject(new DOMException("lento", "TimeoutError")), 504],
    ];
    for (const [fakeFetch, status] of cases) {
      app.locals.fetch = fakeFetch;
      const response = await post(url, JSON.stringify({ text: "texto" }));
      assert.equal(response.status, status);
      assert.ok((await response.json()).error);
    }
  }));

test("preflight CORS", () =>
  withServer(async (url) => {
    const response = await fetch(`${url}/correct`, { method: "OPTIONS" });
    assert.equal(response.status, 204);
  }));
