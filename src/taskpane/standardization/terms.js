// Listas locais usadas pelas verificações. Edite aqui para ajustar o padrão do documento.
/* global module */

// Termo (em minúsculas) → substituição recomendada.
const DISCOURAGED_TERMS = {
  pra: "para",
  pras: "para as",
  pro: "para o",
  pros: "para os",
  tá: "está",
  tô: "estou",
  né: "não é",
  vc: "você",
  vcs: "vocês",
  tb: "também",
  tbm: "também",
  pq: "porque",
  blz: "está bem",
  "tipo assim": "por exemplo",
  "um monte de": "muitos",
  "a nível de": "no âmbito de",
  "enquanto que": "enquanto",
  "elo de ligação": "elo",
  "anos atrás": "anos (sem “atrás”, se a frase já usa “há”)",
};

// Palavras comuns que aparecem em maiúsculas por ênfase e numerais romanos.
const IGNORED_ACRONYMS = new Set(
  (
    "II III IV VI VII VIII IX XI XII XIII XIV XV XVI XVII XVIII XIX XX XXI " +
    "OK NÃO SIM ATENÇÃO IMPORTANTE NOTA OBS AVISO URGENTE"
  ).split(" ")
);

// Palavras frequentes que não contam como repetição.
const STOPWORDS = new Set(
  (
    "para pela pelas pelo pelos como mais menos muito muita muitos muitas entre sobre " +
    "quando onde porque pois também ainda cada seus suas esse essa esses essas este esta " +
    "estes estas isso isto aquele aquela qual quais será serão seria estão estava foram " +
    "sendo pode podem deve devem após antes desde então assim todo toda todos todas " +
    "outro outra outros outras mesmo mesma quem nosso nossa você vocês eles elas dele " +
    "dela deles delas numa nesse nessa neste nesta desse dessa deste desta apenas"
  ).split(" ")
);

module.exports = { DISCOURAGED_TERMS, IGNORED_ACRONYMS, STOPWORDS };
