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

// Remove o que deve pesar pouco: maiúsculas, acentos, pontuação, símbolos e espaços repetidos.
function simplify(text) {
  return text
    .normalize("NFD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim();
}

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

// Devolve o motivo da suspeita, ou null se a sugestão passou.
function findSuspicion(original, suggestion) {
  const before = simplify(original);
  const after = simplify(suggestion);
  const tier = TIERS.find(({ upTo }) => before.length <= upTo);

  if (countNegations(before) !== countNegations(after)) {
    return "A sugestão adicionou ou removeu uma negação e foi descartada.";
  }
  const sizeLimit = Math.max(MIN_SIZE_CHANGE, Math.round(before.length * tier.size));
  if (Math.abs(after.length - before.length) > sizeLimit) {
    return "A sugestão mudou demais o tamanho do texto e foi descartada.";
  }
  // Proporção sobre o texto mais longo, para não punir abreviações escritas por extenso.
  const longest = Math.max(before.length, after.length);
  const editLimit = Math.max(MIN_EDITS, Math.round(longest * tier.edits));
  if (editDistance(before, after, editLimit) > editLimit) {
    return "A sugestão ficou muito diferente do original e foi descartada.";
  }
  return null;
}

module.exports = { findSuspicion };
