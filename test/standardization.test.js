// Testa a detecção (funções puras) e as ações no documento com um Word simulado.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const detectors = require("../src/taskpane/standardization/detectors");
const actions = require("../src/taskpane/standardization/documentActions");

const {
  LIMITS,
  analyzeDocument,
  findDiscouragedTerms,
  findDoubleSpaces,
  findLongParagraph,
  findRepeatedWords,
  findSpaceBeforePunctuation,
  findUnexplainedAcronyms,
} = detectors;

const matched = (issues) => issues.map((issue) => issue.excerpt.match);

test("espaços duplicados só entre palavras, com correção limitada", () => {
  const issues = findDoubleSpaces("  Um  texto      alinhado.  ", 0);
  assert.equal(issues.length, 2);
  assert.equal(issues[0].fix.replacement, " ");
  assert.equal(issues[1].fix, null); // pode ser alinhamento manual
});

test("espaço antes de pontuação", () => {
  const issues = findSpaceBeforePunctuation("Olá , mundo  . Fim ?", 0);
  assert.deepEqual(matched(issues), [" ,", "  .", " ?"]);
  assert.ok(issues.every((issue) => issue.fix.replacement === ""));
  assert.deepEqual(findSpaceBeforePunctuation("Use .NET, versão .5 :)", 0), []);
});

test("o mesmo espaço não é apontado duas vezes", () => {
  assert.equal(analyzeDocument(["Olá  , mundo."]).length, 1);
});

test("sigla sem explicação é apontada uma vez", () => {
  const issues = findUnexplainedAcronyms(["A API caiu.", "As APIs voltaram."]);
  assert.deepEqual(matched(issues), ["API"]);
});

test("sigla explicada antes ou na primeira ocorrência não é apontada", () => {
  const paragraphs = [
    "Interface de Programação de Aplicações (API) e a API.",
    "O INSS (Instituto Nacional do Seguro Social) respondeu.",
    "Depois o INSS confirmou o item II.",
    "RELATÓRIO FINAL DO PROJETO",
    "Veja https://exemplo.com/ABC agora.",
  ];
  assert.deepEqual(findUnexplainedAcronyms(paragraphs), []);
});

test("explicação posterior não vale e parêntese comum não explica", () => {
  assert.equal(findUnexplainedAcronyms(["Use SQL.", "Linguagem (SQL)."]).length, 1);
  assert.equal(findUnexplainedAcronyms(["A ONU (ver o anexo) decidiu."]).length, 1);
});

test("termos não recomendados respeitam limites de palavra", () => {
  const issues = findDiscouragedTerms("Pra mim, a compra tá a nível de teste.", 0);
  assert.deepEqual(matched(issues).sort(), ["Pra", "a nível de", "tá"]);
  assert.ok(issues.every((issue) => !issue.fix));
  assert.deepEqual(findDiscouragedTerms("Comprou 2 TB em protótipos.", 0), []);
});

test("parágrafo muito longo", () => {
  const limit = "a ".repeat(LIMITS.longParagraphWords);
  assert.deepEqual(findLongParagraph(limit, 0), []);
  const [issue] = findLongParagraph(`${limit}fim`, 0);
  assert.equal(issue.locate, null);
});

test("repetição de palavras próximas", () => {
  const issues = findRepeatedWords("O sistema abre. O sistema fecha. O Sistema reinicia.", 0);
  assert.deepEqual(matched(issues), ["Sistema"]);
  const spread = `sistema ${"x ".repeat(30)}sistema ${"x ".repeat(30)}sistema`;
  assert.deepEqual(findRepeatedWords(spread, 0), []);
  assert.deepEqual(findRepeatedWords("para um, para dois, para três", 0), []);
  assert.equal(findRepeatedWords("sistema ".repeat(100), 0).length, 1);
});

test("texto correto e documento vazio não geram problemas", () => {
  assert.deepEqual(analyzeDocument(["Este texto está correto.", ""]), []);
  assert.deepEqual(analyzeDocument([]), []);
});

// Word mínimo: parágrafos com busca, seleção, substituição e remoção.
function fakeWord(texts) {
  const state = { texts: [...texts], selected: null };
  // Todos os trechos criados, para que suas posições acompanhem as edições, como no Word.
  const ranges = texts.map(() => []);
  const paragraph = (index) => ({
    get text() {
      return state.texts[index];
    },
    select: () => (state.selected = { index }),
    search(query) {
      const edits = [];
      let from = state.texts[index].indexOf(query);
      while (from !== -1) {
        edits.push({ start: from, length: query.length });
        from = state.texts[index].indexOf(query, from + query.length);
      }
      ranges[index].push(...edits);
      const replace = (range, value) => {
        const text = state.texts[index];
        state.texts[index] =
          text.slice(0, range.start) + value + text.slice(range.start + range.length);
        ranges[index].forEach((other) => {
          if (other.start > range.start) other.start += value.length - range.length;
        });
      };
      return {
        load() {},
        items: edits.map((range) => ({
          select: () => (state.selected = { index, query, start: range.start }),
          insertText: (value) => replace(range, value),
          delete: () => replace(range, ""),
        })),
      };
    },
  });
  global.Word = {
    InsertLocation: { replace: "Replace" },
    run: (callback) =>
      callback({
        sync: async () => {},
        document: {
          body: { paragraphs: { load() {}, items: state.texts.map((_t, i) => paragraph(i)) } },
        },
      }),
  };
  return state;
}

test("corrigir tudo aplica apenas as correções seguras", async () => {
  const texts = ["Um  dois  três , pra      fim .", "Sem  problema aqui ."];
  const word = fakeWord(texts);
  const snapshot = await actions.readParagraphs();
  const count = await actions.applyFixes(snapshot, analyzeDocument(snapshot));
  assert.equal(count, 6);
  assert.deepEqual(word.texts, ["Um dois três, pra      fim.", "Sem problema aqui."]);
});

test("corrigir um item não altera os outros", async () => {
  const word = fakeWord(["a  b  c"]);
  const snapshot = await actions.readParagraphs();
  await actions.applyFixes(snapshot, [analyzeDocument(snapshot)[1]]);
  assert.deepEqual(word.texts, ["a  b c"]);
});

test("recusa corrigir se o parágrafo mudou, sem alterar nada", async () => {
  const word = fakeWord(["a  b", "c  d"]);
  const snapshot = await actions.readParagraphs();
  const issues = analyzeDocument(snapshot);
  word.texts[1] = "editado  depois";
  await assert.rejects(actions.applyFixes(snapshot, issues), /mudou/);
  assert.deepEqual(word.texts, ["a  b", "editado  depois"]);
});

test("localizar seleciona a ocorrência certa ou o parágrafo inteiro", async () => {
  const word = fakeWord(["pra um e pra dois", "a ".repeat(LIMITS.longParagraphWords + 1)]);
  const snapshot = await actions.readParagraphs();
  const issues = analyzeDocument(snapshot);
  assert.equal(await actions.selectIssue(snapshot, issues[1]), true);
  assert.deepEqual(word.selected, { index: 0, query: "pra", start: 9 });
  assert.equal(await actions.selectIssue(snapshot, issues[2]), true);
  assert.deepEqual(word.selected, { index: 1 });
});
