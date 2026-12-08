const { test } = require("node:test");
const assert = require("node:assert/strict");
const OpenAI = require("openai");
const { correctText, validateSuggestion } = require("./llm");

const answering = (corrected, extra = {}) => ({
  responses: {
    create: async () => ({
      status: "completed",
      output_text: JSON.stringify({ corrected }),
      ...extra,
    }),
  },
});

test("devolve a sugestão e pede saída estruturada sem armazenamento", async () => {
  let sent;
  const client = {
    responses: {
      create: async (body) => {
        sent = body;
        return { status: "completed", output_text: '{"corrected":"Meu nome é Samuel."}' };
      },
    },
  };
  assert.deepEqual(await correctText("Meul nome é samuel.", client), {
    suggestion: "Meu nome é Samuel.",
    warnings: [],
  });
  assert.equal(sent.input, "Meul nome é samuel.");
  assert.equal(sent.store, false);
  assert.equal(sent.text.format.strict, true);
});

test("texto sem mudança devolve null", async () => {
  assert.equal(await correctText("Meu nome é Samuel.", answering("Meu nome é Samuel.")), null);
});

test("preserva os espaços das pontas da seleção", () => {
  assert.equal(
    validateSuggestion(" Os documento \n", "Os documentos").suggestion,
    " Os documentos \n"
  );
  assert.equal(validateSuggestion("certo ", "certo"), null);
});

test("aceita correções de concordância", () => {
  const suggestion = "Os documentos foram analisados ontem.";
  assert.equal(
    validateSuggestion("Os documento foi analisado ontem.", suggestion).suggestion,
    suggestion
  );
});

test("saída vazia é erro", () => {
  for (const corrected of ["", "  ", undefined]) {
    assert.throws(() => validateSuggestion("texto", corrected), { status: 502 });
  }
});

test("saída muito diferente ou com outra estrutura é devolvida com alerta", () => {
  const original = "A reunião fictícia foi remarcada para a próxima semana.";
  for (const corrected of [
    "Claro! Posso ajudar com outra coisa?",
    "A reunião fictícia foi remarcada\npara a próxima semana.",
  ]) {
    const result = validateSuggestion(original, corrected);
    assert.equal(result.suggestion, corrected);
    assert.ok(result.warnings.length > 0);
  }
});

test("resposta incompleta, recusada ou fora do formato é rejeitada", async () => {
  for (const extra of [{ status: "incomplete" }, { output_text: "" }, { output_text: "oi" }]) {
    await assert.rejects(correctText("texto", answering("texto", extra)), { status: 502 });
  }
});

test("erros do provedor viram status HTTP apropriados", async (t) => {
  t.mock.method(console, "error", () => {});
  const apiError = (status, code) =>
    OpenAI.APIError.generate(status, { error: { code } }, "x", new Headers());
  const cases = [
    [new OpenAI.APIConnectionTimeoutError(), 504],
    [new OpenAI.APIConnectionError({ message: "sem rede" }), 502],
    [apiError(429, "rate_limit_exceeded"), 429],
    [apiError(429, "insufficient_quota"), 503],
    [apiError(401), 502],
    [apiError(404), 502],
    [apiError(500), 502],
  ];
  for (const [error, status] of cases) {
    const client = { responses: { create: () => Promise.reject(error) } };
    await assert.rejects(correctText("texto", client), { status }, error.constructor.name);
  }
});

test("sem chave de API o erro é controlado", async () => {
  const saved = process.env.OPENAI_API_KEY;
  delete process.env.OPENAI_API_KEY;
  try {
    await assert.rejects(correctText("texto"), { status: 503, message: /não configurada/ });
  } finally {
    if (saved !== undefined) process.env.OPENAI_API_KEY = saved;
  }
});
