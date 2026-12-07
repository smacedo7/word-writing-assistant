const express = require("express");
const https = require("node:https");

const app = express();
const host = "localhost";
const port = Number(process.env.PORT || 3001);
const allowedOrigin = "https://localhost:3000";

app.use((request, response, next) => {
  response.setHeader("Access-Control-Allow-Origin", allowedOrigin);
  response.setHeader("Vary", "Origin");
  response.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
  response.setHeader("Access-Control-Allow-Headers", "Content-Type");
  if (request.method === "OPTIONS") return response.sendStatus(204);
  next();
});
app.use(express.json({ limit: "16kb" }));

app.get("/", (_request, response) => {
  response.json({ message: "API de correção funcionando!", mode: "simulado" });
});

function correctText(text) {
  return text
    .replace(/\s+([,.;!?])/g, "$1")
    .replace(/ {2,}/g, " ")
    .replace(/(^|[.!?]\s+)([a-záàâãéêíóôõúç])/g, (_match, prefix, letter) => prefix + letter.toUpperCase());
}

app.post("/correct", (request, response) => {
  const { text } = request.body || {};
  if (typeof text !== "string" || !text.trim() || text.length > 10000) {
    return response.status(400).json({ error: "Envie 'text' como texto não vazio de até 10.000 caracteres." });
  }
  response.json({ original: text, corrected: correctText(text), mode: "simulado" });
});

app.use((error, _request, response, next) => {
  if (error instanceof SyntaxError && error.status === 400) {
    return response.status(400).json({ error: "JSON inválido." });
  }
  if (error.status === 413) return response.status(413).json({ error: "Requisição muito grande." });
  next(error);
});

async function start() {
  const devCerts = require("../node_modules/office-addin-dev-certs");
  const cert = await devCerts.getHttpsServerOptions();
  return https.createServer({ key: cert.key, cert: cert.cert, ca: cert.ca }, app)
    .listen(port, host, () => console.log(`API disponível em https://${host}:${port}`));
}

if (require.main === module) start().catch((error) => { console.error(error); process.exitCode = 1; });
module.exports = { app, correctText, start };
