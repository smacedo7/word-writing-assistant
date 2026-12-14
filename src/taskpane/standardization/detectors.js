// Verificações de padronização. Funções puras: recebem o texto dos parágrafos e não usam o Word.
/* global require, module */
const { DISCOURAGED_TERMS, IGNORED_ACRONYMS, STOPWORDS } = require("./terms");

const LIMITS = {
  longParagraphWords: 120,
  repetitionWindow: 30, // em palavras, dentro do mesmo parágrafo
  repetitionCount: 3,
  maxAutoFixSpaces: 3, // sequências maiores podem ser alinhamento manual
};

const WORD = /[\p{L}\p{N}]+(?:-[\p{L}\p{N}]+)*/gu;
const WORD_CHAR = /[\p{L}\p{N}]/u;
const URL_OR_EMAIL = /(?:https?:\/\/|www\.)\S+|\S+@\S+\.\S+/g;
const EXCERPT_CONTEXT = 30;

function matchAll(text, regex) {
  const global = new RegExp(regex.source, regex.flags);
  const matches = [];
  let match = global.exec(text);
  while (match) {
    matches.push(match);
    match = global.exec(text);
  }
  return matches;
}

// Troca links e e-mails por espaços, preservando as posições dos demais caracteres.
function maskLinks(text) {
  return text.replace(URL_OR_EMAIL, (link) => " ".repeat(link.length));
}

function makeExcerpt(text, start, length) {
  const end = start + length;
  const from = Math.max(0, start - EXCERPT_CONTEXT);
  const to = Math.min(text.length, end + EXCERPT_CONTEXT);
  return {
    before: (from > 0 ? "…" : "") + text.slice(from, start),
    match: text.slice(start, end),
    after: text.slice(end, to) + (to < text.length ? "…" : ""),
  };
}

// Estende um trecho até as palavras vizinhas, para que o destaque no Word fique visível.
// Para em tabulações e quebras manuais, que a busca do Word não aceita.
function widenToWords(text, start, length) {
  const left = /[^ \t\v\f\r\n]{0,30}$/.exec(text.slice(0, start))[0].length;
  const right = /^[^ \t\v\f\r\n]{0,30}/.exec(text.slice(start + length))[0].length;
  return { start: start - left, length: left + length + right };
}

function createIssue(text, paragraphIndex, data) {
  const { start, length } = data;
  return {
    type: data.type,
    paragraphIndex,
    start,
    excerpt: makeExcerpt(text, start, length),
    explanation: data.explanation,
    suggestion: data.suggestion,
    // locate nulo significa "selecionar o parágrafo inteiro".
    locate: data.locate === undefined ? { start, length } : data.locate,
    fix: data.fix || null,
  };
}

function findSpaceBeforePunctuation(text, paragraphIndex) {
  // A pontuação precisa encerrar algo, para não atingir ".NET", ".5" ou ":)".
  return matchAll(text, /(\S)( +)([,.;:!?]+)(?=\s|$|["”’»])/g).map((match) => {
    const start = match.index + match[1].length;
    const spaces = match[2].length;
    return createIssue(text, paragraphIndex, {
      type: "Espaço antes de pontuação",
      start,
      length: spaces + match[3].length,
      explanation: "Não se usa espaço antes de sinais de pontuação.",
      suggestion: `Remova o espaço antes de “${match[3]}”.`,
      locate: widenToWords(text, start, spaces + match[3].length),
      fix: { start, length: spaces, replacement: "" },
    });
  });
}

function findDoubleSpaces(text, paragraphIndex, handled = new Set()) {
  return matchAll(text, /(\S)( {2,})(?=\S)/g)
    .map((match) => ({ start: match.index + match[1].length, length: match[2].length }))
    .filter(({ start }) => !handled.has(start)) // já apontado como espaço antes de pontuação
    .map(({ start, length }) => {
      const safe = length <= LIMITS.maxAutoFixSpaces;
      return createIssue(text, paragraphIndex, {
        type: "Espaços duplicados",
        start,
        length,
        explanation: `Há ${length} espaços seguidos entre duas palavras.`,
        suggestion: safe
          ? "Use um único espaço."
          : "Se não for um alinhamento proposital, use um único espaço ou uma tabulação.",
        locate: widenToWords(text, start, length),
        fix: safe ? { start, length, replacement: " " } : null,
      });
    });
}

// "Nome por extenso (SIGLA)" ou "SIGLA (Nome por extenso)".
function isExplained(text, start, end, acronym) {
  const before = text.slice(0, start);
  const after = text.slice(end);
  if (/\p{L}{3,}[^()]*\(\s*$/u.test(before) && /^\s*[),;–—-]/.test(after)) return true;
  const expansion = /^\s*\(([^)]+)\)/.exec(after)?.[1].trim();
  if (!expansion || expansion.split(/\s+/).length < 2) return false;
  return expansion[0].toLocaleUpperCase("pt-BR") === acronym[0];
}

function findUnexplainedAcronyms(paragraphs) {
  const seen = new Set(); // siglas já explicadas ou já apontadas
  const issues = [];
  paragraphs.forEach((text, paragraphIndex) => {
    if (!/\p{Ll}/u.test(text)) return; // título todo em maiúsculas
    matchAll(maskLinks(text), WORD).forEach((match) => {
      // Cada parte de "API-REST" é analisada separadamente.
      let start = match.index;
      match[0].split("-").forEach((part) => {
        const acronym = /^(\p{Lu}{2,}\p{N}*)s?$/u.exec(part)?.[1];
        const end = start + part.length;
        if (acronym && !IGNORED_ACRONYMS.has(acronym) && !seen.has(acronym)) {
          seen.add(acronym);
          if (!isExplained(text, start, end, acronym)) {
            issues.push(
              createIssue(text, paragraphIndex, {
                type: "Sigla sem explicação",
                start,
                length: part.length,
                explanation: `“${acronym}” aparece sem o nome por extenso antes.`,
                suggestion: `Na primeira vez, escreva “Nome por extenso (${acronym})”.`,
              })
            );
          }
        }
        start = end + 1;
      });
    });
  });
  return issues;
}

function findDiscouragedTerms(text, paragraphIndex) {
  const masked = maskLinks(text);
  const issues = [];
  Object.keys(DISCOURAGED_TERMS).forEach((term) => {
    matchAll(masked, new RegExp(term, "giu")).forEach((match) => {
      const start = match.index;
      const found = match[0];
      const end = start + found.length;
      const insideWord =
        WORD_CHAR.test(masked[start - 1] || "") || WORD_CHAR.test(masked[end] || "");
      // Tudo em maiúsculas é tratado como sigla (ex.: "TB" de terabyte).
      if (insideWord || found === found.toLocaleUpperCase("pt-BR")) return;
      issues.push(
        createIssue(text, paragraphIndex, {
          type: "Termo não recomendado",
          start,
          length: found.length,
          explanation: `“${found}” é informal ou desaconselhado em documentos.`,
          suggestion: `Prefira “${DISCOURAGED_TERMS[term]}”.`,
        })
      );
    });
  });
  return issues;
}

function findLongParagraph(text, paragraphIndex) {
  const words = matchAll(text, WORD).length;
  if (words <= LIMITS.longParagraphWords) return [];
  return [
    createIssue(text, paragraphIndex, {
      type: "Parágrafo muito longo",
      start: 0,
      length: Math.min(text.length, 60),
      explanation: `O parágrafo tem ${words} palavras (limite: ${LIMITS.longParagraphWords}).`,
      suggestion: "Divida em parágrafos menores, um para cada ideia.",
      locate: null,
    }),
  ];
}

// Agrupa as posições (em número de palavras) de cada palavra relevante do parágrafo.
function groupRelevantWords(text) {
  const groups = new Map();
  matchAll(maskLinks(text), WORD).forEach((match, position) => {
    const word = match[0].toLocaleLowerCase("pt-BR");
    const isAcronym = match[0] === match[0].toLocaleUpperCase("pt-BR");
    if (word.length < 4 || isAcronym || STOPWORDS.has(word)) return;
    if (!groups.has(word)) groups.set(word, []);
    groups.get(word).push({ position, start: match.index, length: match[0].length });
  });
  return groups;
}

// Um aviso por palavra em cada parágrafo, no primeiro ponto em que a repetição fica excessiva.
function findRepeatedWords(text, paragraphIndex) {
  const { repetitionWindow, repetitionCount } = LIMITS;
  const issues = [];
  groupRelevantWords(text).forEach((occurrences, word) => {
    const clusters = occurrences.map((first, index) =>
      occurrences
        .slice(index)
        .filter(({ position }) => position < first.position + repetitionWindow)
    );
    const close = clusters.find((cluster) => cluster.length >= repetitionCount);
    if (!close) return;
    const { start, length } = close[repetitionCount - 1];
    issues.push(
      createIssue(text, paragraphIndex, {
        type: "Repetição de palavras",
        start,
        length,
        explanation: `“${word}” aparece ${close.length} vezes em até ${repetitionWindow} palavras.`,
        suggestion: "Use um sinônimo, um pronome ou reescreva a frase.",
      })
    );
  });
  return issues;
}

function analyzeParagraph(text, paragraphIndex) {
  const punctuation = findSpaceBeforePunctuation(text, paragraphIndex);
  const handled = new Set(punctuation.map((issue) => issue.start));
  return [
    ...punctuation,
    ...findDoubleSpaces(text, paragraphIndex, handled),
    ...findDiscouragedTerms(text, paragraphIndex),
    ...findLongParagraph(text, paragraphIndex),
    ...findRepeatedWords(text, paragraphIndex),
  ];
}

// Recebe os textos dos parágrafos e devolve os problemas na ordem do documento.
function analyzeDocument(paragraphs) {
  return [...paragraphs.flatMap(analyzeParagraph), ...findUnexplainedAcronyms(paragraphs)].sort(
    (a, b) => a.paragraphIndex - b.paragraphIndex || a.start - b.start
  );
}

module.exports = {
  LIMITS,
  analyzeDocument,
  findDiscouragedTerms,
  findDoubleSpaces,
  findLongParagraph,
  findRepeatedWords,
  findSpaceBeforePunctuation,
  findUnexplainedAcronyms,
};
