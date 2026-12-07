// Teste manual com o modelo REAL (usa a chave do .env e consome créditos).
// Os textos são fictícios. Execute com: npm run llm:smoke

const path = require("node:path");
const { correctText } = require("./llm");

const CASES = [
  ["Meul nome é samuel.", "Meu nome é Samuel."],
  ["Os documento foi analisado ontem.", "Os documentos foram analisados ontem."],
  ["Meu nome é Samuel.", null], // null: nenhuma correção esperada
];

async function main() {
  try {
    process.loadEnvFile(path.join(__dirname, "..", ".env"));
  } catch (error) {
    if (error.code !== "ENOENT") throw error;
  }
  for (const [text, expected] of CASES) {
    const result = await correctText(text);
    const suggestion = result?.suggestion ?? null;
    const ok = suggestion === expected;
    if (!ok) process.exitCode = 1;
    console.log(
      `${ok ? "OK   " : "DIFERE"} ${JSON.stringify(text)} -> ${JSON.stringify(suggestion)} ${result?.warnings.join(" ") ?? ""}`
    );
  }
}

main().catch((error) => {
  console.error(error.message);
  process.exitCode = 1;
});
