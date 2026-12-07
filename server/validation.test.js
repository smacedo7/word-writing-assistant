const { test } = require("node:test");
const assert = require("node:assert/strict");
const { findWarnings } = require("./validation");
const { validateSuggestion } = require("./llm");

// Todos os textos são fictícios.
const ACCEPTED = [
  ["Meul nome é samuel.", "Meu nome é Samuel."],
  ["Os documento foi analisado ontem.", "Os documentos foram analisados ontem."],
  ["eu gosto muito desse projeto", "Eu gosto muito desse projeto."],
  ["A REUNIÃO FICTÍCIA FOI ADIADA PARA SEXTA.", "A reunião fictícia foi adiada para sexta."],
  ["vc tb vai hj? pq n me avisou", "Você também vai hoje? Por que não me avisou?"],
  ["Corra, se não vai perder.", "Corra, senão vai perder."],
  ["Eu nao sei.", "Eu não sei."],
  ["caza", "casa"],
  ["nois vai", "Nós vamos"],
];

const SUSPECT = [
  [
    "O relatório foi aprovado.",
    "O relatório foi rejeitado por diversas irregularidades encontradas durante a auditoria.",
    /tamanho/,
  ],
  ["Eu não concordo com a proposta.", "Eu concordo com a proposta.", /negação/],
  ["Eu concordo com a proposta.", "Eu não concordo com a proposta.", /negação/],
  ["Sim.", "Não, jamais.", /negação/],
  ["O relatório foi aprovado.", "O prédio foi demolido.", /reescrita/],
  [
    "A equipe fictícia revisou o cronograma e confirmou a entrega para o fim do mês.",
    "A entrega foi confirmada.",
    /tamanho/,
  ],
];

test("aceita correções legítimas", () => {
  for (const [original, suggestion] of ACCEPTED) {
    assert.deepEqual(validateSuggestion(original, suggestion), { suggestion, warnings: [] });
  }
});

test("considera suspeitas as mudanças de negação, tamanho ou conteúdo", () => {
  for (const [original, suggestion, reason] of SUSPECT) {
    const result = validateSuggestion(original, suggestion);
    assert.equal(result.suggestion, suggestion); // continua visível para o usuário
    assert.match(result.warnings.join(" "), reason, suggestion);
  }
});

test("texto sem alteração não gera sugestão", () => {
  assert.equal(validateSuggestion("Meu nome é Samuel.", "Meu nome é Samuel."), null);
});

test("em texto longo, tolera correções espalhadas mas não um parágrafo a mais", () => {
  const sentence = "os relatorio ficticio foi entregue ontem a tarde. ";
  const original = sentence.repeat(20);
  const fixed = "Os relatórios fictícios foram entregues ontem à tarde. ".repeat(20);
  assert.deepEqual(findWarnings(original, fixed), []);
  assert.match(findWarnings(original, original + sentence.repeat(6)).join(" "), /tamanho/);
});

// Documenta o limite da validação: ela compara a forma, não o sentido.
test("uma troca de palavra que inverte o sentido NÃO é detectada", () => {
  assert.deepEqual(findWarnings("O relatório foi aprovado.", "O relatório foi rejeitado."), []);
});
