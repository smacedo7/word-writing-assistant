const { test } = require("node:test");
const assert = require("node:assert/strict");
const { app } = require("./index");

async function withServer(callback) {
  const server = app.listen(0, "127.0.0.1");
  try {
    await new Promise((resolve) => server.once("listening", resolve));
    return await callback(`http://127.0.0.1:${server.address().port}`);
  } finally {
    delete app.locals.llmClient;
    await new Promise((resolve) => server.close(resolve));
  }
}

const post = (url, body) =>
  fetch(`${url}/correct`, {
    method: "POST",
    headers: { "Content-Type": "application/json", Origin: "https://localhost:3000" },
    body,
  });

// Cliente falso da OpenAI: devolve sempre o mesmo texto "corrigido".
const fakeClient = (corrected) => ({
  responses: {
    create: async () => ({ status: "completed", output_text: JSON.stringify({ corrected }) }),
  },
});

test("GET / responde", () =>
  withServer(async (url) => {
    const response = await fetch(url);
    assert.equal(response.status, 200);
    assert.equal((await response.json()).mode, "llm");
  }));

test("POST /correct valida a entrada", () =>
  withServer(async (url) => {
    for (const text of [null, "", " ", 1, "x".repeat(10001)]) {
      assert.equal((await post(url, JSON.stringify({ text }))).status, 400);
    }
    assert.equal((await post(url, "{")).status, 400);
  }));

test("POST /correct devolve a sugestão", () =>
  withServer(async (url) => {
    app.locals.llmClient = fakeClient("Meu nome é Samuel.");
    const response = await post(url, JSON.stringify({ text: "Meul nome é samuel." }));
    assert.equal(response.status, 200);
    assert.equal(response.headers.get("access-control-allow-origin"), "https://localhost:3000");
    assert.deepEqual(await response.json(), {
      original: "Meul nome é samuel.",
      suggestion: "Meu nome é Samuel.",
      changed: true,
      suspicious: false,
      warnings: [],
    });
  }));

test("POST /correct não devolve sugestão idêntica", () =>
  withServer(async (url) => {
    app.locals.llmClient = fakeClient("Meu nome é Samuel.");
    const response = await post(url, JSON.stringify({ text: "Meu nome é Samuel." }));
    assert.deepEqual(await response.json(), {
      original: "Meu nome é Samuel.",
      suggestion: null,
      changed: false,
      suspicious: false,
      warnings: [],
    });
  }));

test("falha do serviço vira erro HTTP e o servidor continua de pé", (t) =>
  withServer(async (url) => {
    t.mock.method(console, "error", () => {});
    app.locals.llmClient = { responses: { create: () => Promise.reject(new Error("falhou")) } };
    const response = await post(url, JSON.stringify({ text: "texto" }));
    assert.equal(response.status, 502);
    assert.ok((await response.json()).error);
    assert.equal((await fetch(url)).status, 200);
  }));

test("sem chave, a rota responde 503 com instrução clara", () =>
  withServer(async (url) => {
    const saved = process.env.OPENAI_API_KEY;
    delete process.env.OPENAI_API_KEY;
    try {
      const response = await post(url, JSON.stringify({ text: "texto" }));
      assert.equal(response.status, 503);
      assert.match((await response.json()).error, /OPENAI_API_KEY no \.env/);
    } finally {
      if (saved !== undefined) process.env.OPENAI_API_KEY = saved;
    }
  }));

test("falha do provedor não registra a chave nem o texto", (t) =>
  withServer(async (url) => {
    const log = t.mock.method(console, "error", () => {});
    const failure = new Error("chave sk-ficticia-123 recusada para o texto segredo");
    app.locals.llmClient = { responses: { create: () => Promise.reject(failure) } };
    const response = await post(url, JSON.stringify({ text: "texto segredo" }));
    const everything = JSON.stringify([
      log.mock.calls.map((c) => c.arguments),
      await response.json(),
    ]);
    assert.equal(response.status, 502);
    assert.doesNotMatch(everything, /sk-ficticia|segredo/);
  }));

test("preflight CORS", () =>
  withServer(async (url) => {
    const response = await fetch(`${url}/correct`, { method: "OPTIONS" });
    assert.equal(response.status, 204);
  }));
