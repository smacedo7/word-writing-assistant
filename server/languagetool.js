// Integração com a API pública do LanguageTool.
// Limites do plano gratuito: 20 requisições/min, 75 KB/min e 20 KB por requisição.

const LANGUAGETOOL_URL = "https://api.languagetool.org/v2/check";
const TIMEOUT_MS = 12000;

// Erro com o status HTTP e a mensagem que a nossa API deve devolver ao suplemento.
class ServiceError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

async function checkText(text, fetchImpl = fetch) {
  let response;
  let data;
  try {
    response = await fetchImpl(LANGUAGETOOL_URL, {
      method: "POST",
      // URLSearchParams envia o corpo como application/x-www-form-urlencoded.
      body: new URLSearchParams({ text, language: "pt-BR" }),
      signal: AbortSignal.timeout(TIMEOUT_MS),
    });
    if (response.ok) data = await response.json();
  } catch (error) {
    if (error.name === "TimeoutError") {
      throw new ServiceError(504, "O LanguageTool demorou demais para responder.");
    }
    throw new ServiceError(502, "Não foi possível obter resposta do LanguageTool.");
  }
  if (response.status === 429) {
    throw new ServiceError(429, "Limite de uso do LanguageTool atingido. Aguarde um minuto.");
  }
  if (!response.ok) {
    throw new ServiceError(502, `O LanguageTool respondeu com erro ${response.status}.`);
  }
  if (!Array.isArray(data?.matches)) {
    throw new ServiceError(502, "Resposta inesperada do LanguageTool.");
  }
  return data.matches;
}

function overlaps(a, b) {
  // Duas ocorrências no mesmo ponto de partida também competem entre si.
  return a.offset === b.offset || (a.offset < b.offset + b.length && b.offset < a.offset + a.length);
}

// Monta o texto corrigido sem aplicar sugestões ambíguas.
// "offset" e "length" contam unidades UTF-16, as mesmas das strings do JavaScript.
function buildSuggestion(text, rawMatches) {
  const matches = rawMatches
    .filter(
      ({ offset, length }) =>
        Number.isInteger(offset) &&
        Number.isInteger(length) &&
        offset >= 0 &&
        length >= 0 &&
        offset + length <= text.length
    )
    .map((match) => ({
      offset: match.offset,
      length: match.length,
      message: String(match.message || ""),
      ruleId: match.rule?.id || null,
      replacements: (match.replacements || [])
        .map((replacement) => replacement.value)
        .filter((value) => typeof value === "string"),
    }))
    .sort((a, b) => a.offset - b.offset);

  const replaceable = matches.filter((match) => match.replacements.length > 0);
  for (const match of matches) {
    if (!match.replacements.length) match.status = "no_replacement";
    else if (replaceable.some((other) => other !== match && overlaps(match, other))) {
      match.status = "conflict";
    } else match.status = "applied";
  }

  // De trás para frente: trocar um trecho não desloca os índices dos anteriores.
  const corrected = matches
    .filter((match) => match.status === "applied")
    .reduceRight(
      (result, { offset, length, replacements }) =>
        result.slice(0, offset) + replacements[0] + result.slice(offset + length),
      text
    );

  return { corrected, matches };
}

module.exports = { checkText, buildSuggestion, ServiceError };
