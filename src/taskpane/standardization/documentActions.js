// Ponte entre os resultados da verificação e o documento (Office.js).
/* global Word, module */

const MAX_SEARCH_LENGTH = 255; // limite da busca do Word
const CHANGED = "O documento mudou desde a verificação. Clique em Verificar documento novamente.";

async function loadParagraphs(context) {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load("items/text");
  await context.sync();
  return paragraphs.items;
}

async function readParagraphs() {
  return Word.run(async (context) => (await loadParagraphs(context)).map((item) => item.text));
}

// Usa a posição original; se parágrafos foram inseridos ou removidos, só aceita um texto único.
function findParagraph(items, snapshot, index) {
  const expected = snapshot[index];
  if (items[index]?.text === expected) return items[index];
  const matches = items.filter((item) => item.text === expected);
  if (matches.length === 1) return matches[0];
  throw new Error(CHANGED);
}

// Posições de um trecho no parágrafo, sem sobreposição, como na busca do Word.
function occurrencesOf(text, piece) {
  const positions = [];
  let from = text.indexOf(piece);
  while (from !== -1) {
    positions.push(from);
    from = text.indexOf(piece, from + piece.length);
  }
  return positions;
}

// O Word não cria trechos por posição: é preciso buscar o texto e escolher a ocorrência certa.
function prepareSearch(paragraph, text, { start, length }) {
  const piece = text.slice(start, start + length);
  const positions = occurrencesOf(text, piece);
  const occurrence = positions.indexOf(start);
  // Na busca do Word, "^" inicia um código especial.
  const query = piece.replace(/\^/g, "^^");
  if (occurrence === -1 || !query || query.length > MAX_SEARCH_LENGTH) return null;
  const results = paragraph.search(query, { matchCase: true });
  results.load("items");
  return { results, occurrence, expected: positions.length };
}

// Só confia no resultado se o Word encontrou as mesmas ocorrências que a verificação.
function pickRange(search) {
  if (!search || search.results.items.length !== search.expected) return null;
  return search.results.items[search.occurrence];
}

// Seleciona o trecho. Devolve false quando só foi possível selecionar o parágrafo.
async function selectIssue(snapshot, issue) {
  return Word.run(async (context) => {
    const items = await loadParagraphs(context);
    const paragraph = findParagraph(items, snapshot, issue.paragraphIndex);
    const text = snapshot[issue.paragraphIndex];
    const search = issue.locate && prepareSearch(paragraph, text, issue.locate);
    if (search) await context.sync();
    const range = pickRange(search);
    (range || paragraph).select();
    await context.sync();
    return Boolean(range) || !issue.locate;
  });
}

// Aplica somente os problemas com correção segura. Confere tudo antes de alterar o documento.
async function applyFixes(snapshot, issues) {
  return Word.run(async (context) => {
    const items = await loadParagraphs(context);
    const pending = issues
      .filter((issue) => issue.fix)
      .map((issue) => {
        const paragraph = findParagraph(items, snapshot, issue.paragraphIndex);
        const search = prepareSearch(paragraph, snapshot[issue.paragraphIndex], issue.fix);
        return { search, replacement: issue.fix.replacement };
      });
    await context.sync();
    const edits = pending.map(({ search, replacement }) => {
      const range = pickRange(search);
      if (!range) {
        throw new Error("Não foi possível localizar o trecho com segurança. Nada foi alterado.");
      }
      return { range, replacement };
    });
    edits.forEach(({ range, replacement }) => {
      if (replacement) range.insertText(replacement, Word.InsertLocation.replace);
      else range.delete();
    });
    await context.sync();
    return edits.length;
  });
}

module.exports = { readParagraphs, selectIssue, applyFixes };
