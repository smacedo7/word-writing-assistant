// Camada de segurança sobre a resposta da LLM. Compara apenas a FORMA dos textos:
// não garante que o sentido foi preservado. O usuário sempre precisa revisar.

// Limites por tamanho: quanto menor o texto, maior a proporção que pode mudar.
const TIERS = [
  { upTo: 60, edits: 0.4, size: 0.6 },
  { upTo: 300, edits: 0.3, size: 0.35 },
  { upTo: Infinity, edits: 0.2, size: 0.2 },
];
// Folgas mínimas, para que textos de poucas letras ainda possam ser corrigidos.
const MIN_EDITS = 4;
const MIN_SIZE_CHANGE = 8;

// Palavras de negação, já sem acento. "n" e "naum" são abreviações de "não";
// "senao" entra para que a correção "senão" <-> "se não" não conte como mudança.
const NEGATIONS = new Set(
  "nao n naum senao nem nunca jamais nenhum nenhuma nenhuns nenhumas ninguem nada".split(" ")
);

// Um número com o que muda o seu valor: sinal, moeda, porcentagem ou "mil/milhão/bilhão".
// Os separadores . , / : - no meio cobrem decimais, milhares, datas, horas e intervalos.
const NUMBER =
  /(?:(?<![\p{L}\p{N}])[-−])?(?:(?:R\$|US\$|\$|€|£)\s*)?(?:(?<![\p{L}\p{N}])[-−])?\d+(?:[.,/:-]\d+)*(?:\s*%|\s+por cento|\s+(?:mil|milhão|milhões|bilhão|bilhões|trilhão|trilhões)(?!\p{L}))?/giu;

// Ignora só diferenças de escrita: espaços, ponto de milhar e singular/plural da escala.
function canonicalNumber(token) {
  return token
    .toLowerCase()
    .replace(/por cento/, "%")
    .replace(/\s+/g, "")
    .replace(/−/g, "-")
    .replace(/(?<=\d)\.(?=\d{3}(?!\d))/g, "")
    .replace(/(milh|bilh|trilh)(ão|ões)/, "$1");
}

// Compara na ordem em que aparecem, para também notar números trocados de lugar.
function findNumberChange(original, suggestion) {
  const before = original.match(NUMBER) || [];
  const after = suggestion.match(NUMBER) || [];
  for (let i = 0; i < Math.max(before.length, after.length); i++) {
    if (i >= after.length) return `Um número ou valor foi removido: “${before[i]}”.`;
    if (i >= before.length) return `Um número ou valor foi adicionado: “${after[i]}”.`;
    if (canonicalNumber(before[i]) !== canonicalNumber(after[i])) {
      return `Um número ou valor mudou: “${before[i]}” → “${after[i]}”.`;
    }
  }
  return null;
}

// Remove o que deve pesar pouco: maiúsculas, acentos, pontuação, símbolos e espaços repetidos.
function simplify(text) {
  return text
    .normalize("NFD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim();
}

const countLineBreaks = (text) => (text.match(/[\n\v]/g) || []).length;

const countNegations = (simplified) =>
  simplified.split(" ").filter((word) => NEGATIONS.has(word)).length;

// Distância de edição (Levenshtein): menor número de caracteres inseridos, removidos ou trocados.
// Calcula só até "limit", para não pesar em textos longos.
function editDistance(a, b, limit) {
  if (Math.abs(a.length - b.length) > limit) return limit + 1;
  let previous = Array.from({ length: b.length + 1 }, (_, j) => (j <= limit ? j : limit + 1));
  for (let i = 1; i <= a.length; i++) {
    const current = new Array(b.length + 1).fill(limit + 1);
    if (i <= limit) current[0] = i;
    const end = Math.min(b.length, i + limit);
    for (let j = Math.max(1, i - limit); j <= end; j++) {
      const substitution = previous[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1);
      current[j] = Math.min(substitution, previous[j] + 1, current[j - 1] + 1);
    }
    previous = current;
  }
  return Math.min(previous[b.length], limit + 1);
}

// Devolve os motivos de suspeita. Lista vazia significa que a sugestão passou.
function findWarnings(original, suggestion) {
  const before = simplify(original);
  const after = simplify(suggestion);
  const tier = TIERS.find(({ upTo }) => before.length <= upTo);
  const warnings = [];

  if (countLineBreaks(original) !== countLineBreaks(suggestion)) {
    warnings.push("As quebras de linha mudaram.");
  }
  if (countNegations(before) !== countNegations(after)) {
    warnings.push("Uma negação foi adicionada ou removida.");
  }
  const numberChange = findNumberChange(original, suggestion);
  if (numberChange) warnings.push(numberChange);
  const sizeLimit = Math.max(MIN_SIZE_CHANGE, Math.round(before.length * tier.size));
  // Proporção sobre o texto mais longo, para não punir abreviações escritas por extenso.
  const longest = Math.max(before.length, after.length);
  const editLimit = Math.max(MIN_EDITS, Math.round(longest * tier.edits));
  if (Math.abs(after.length - before.length) > sizeLimit) {
    warnings.push("O tamanho do texto mudou muito.");
  } else if (editDistance(before, after, editLimit) > editLimit) {
    warnings.push("Grande parte do texto foi reescrita.");
  }
  return warnings;
}

module.exports = { findWarnings };
