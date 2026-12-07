const { test } = require("node:test");
const assert = require("node:assert/strict");
const { app, correctText } = require("./index");

async function withServer(callback) {
  const server = app.listen(0, "127.0.0.1");
  try {
    await new Promise((resolve) => server.once("listening", resolve));
    return await callback(`http://127.0.0.1:${server.address().port}`);
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }
}

test("correção simulada preserva conteúdo e ajusta pontuação", () => {
  assert.equal(correctText("ola  , mundo. tudo bem? sim!"), "Ola, mundo. Tudo bem? Sim!");
});
test("GET / informa modo simulado", () => withServer(async (url) => {
  const response = await fetch(url);
  assert.equal(response.status, 200);
  assert.equal((await response.json()).mode, "simulado");
}));
test("POST /correct valida e corrige", () => withServer(async (url) => {
  for (const text of [null, "", " ", 1, "x".repeat(10001)]) {
    const response = await fetch(`${url}/correct`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ text }) });
    assert.equal(response.status, 400);
  }
  const response = await fetch(`${url}/correct`, { method: "POST", headers: { "Content-Type": "application/json", Origin: "https://localhost:3000" }, body: JSON.stringify({ text: "ola  , mundo." }) });
  assert.equal(response.status, 200);
  assert.equal(response.headers.get("access-control-allow-origin"), "https://localhost:3000");
  assert.deepEqual(await response.json(), { original: "ola  , mundo.", corrected: "Ola, mundo.", mode: "simulado" });
}));
test("JSON inválido e preflight", () => withServer(async (url) => {
  const bad = await fetch(`${url}/correct`, { method: "POST", headers: { "Content-Type": "application/json" }, body: "{" });
  assert.equal(bad.status, 400);
  const options = await fetch(`${url}/correct`, { method: "OPTIONS", headers: { Origin: "https://localhost:3000", "Access-Control-Request-Method": "POST" } });
  assert.equal(options.status, 204);
}));
