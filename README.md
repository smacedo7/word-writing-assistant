# Word Writing Assistant

Suplemento (add-in) do Microsoft Word que sugere correções ortográficas e gramaticais em português
brasileiro. Você seleciona um trecho do documento, uma LLM propõe uma versão corrigida e você decide,
no painel lateral, se quer aplicá-la.

A ideia é revisar um texto sem copiá-lo para outra ferramenta e colar de volta, mantendo o controle
sobre o que muda. A inteligência artificial apenas **sugere**: a resposta do modelo passa por
verificações automáticas, pode ser editada e só altera o documento depois da sua confirmação.

A integração com o Word é feita com [Office.js](https://learn.microsoft.com/office/dev/add-ins/), e a
chamada à [OpenAI API](https://platform.openai.com/docs) fica em um pequeno backend local, para que a
chave nunca chegue ao navegador. É um projeto de estudo e portfólio, **não uma solução de produção**.

> **Privacidade:** o texto selecionado é enviado à OpenAI. Use textos fictícios. Veja
> [Segurança e privacidade](#segurança-e-privacidade).

## Funcionalidades

- Leitura do texto selecionado no Word (até 10.000 caracteres).
- Correção ortográfica e gramatical em português brasileiro com uma LLM.
- Texto original e sugestão lado a lado no painel, antes de qualquer alteração.
- Edição manual da sugestão.
- Substituição somente após confirmação; é possível descartar ou cancelar a análise.
- Rastreamento do trecho analisado, mesmo que a seleção mude.
- Alerta e confirmação adicional para sugestões suspeitas.
- Mensagens claras para seleção vazia, falhas de rede, do provedor e de configuração.
- Execução no Word Online.
- [Verificador de padronização](#verificador-de-padronização) do documento inteiro, sem IA.

## Verificador de padronização

A aba **Padronização** do painel lê os parágrafos do corpo do documento (inclusive os de tabelas) e
lista os problemas encontrados. A análise roda no próprio painel: **não usa IA, não precisa do
backend nem de chave e não envia o texto a lugar nenhum**.

| Verificação               | Regra                                                                | Correção automática |
| ------------------------- | -------------------------------------------------------------------- | ------------------- |
| Espaços duplicados        | 2 ou mais espaços entre duas palavras                                | Sim, até 3 espaços  |
| Espaço antes de pontuação | espaço antes de `, . ; : ! ?`                                        | Sim                 |
| Sigla sem explicação      | primeira ocorrência sem “Nome por extenso (SIGLA)” antes ou no local | Não                 |
| Termo não recomendado     | lista local de termos informais e substituições                      | Não                 |
| Parágrafo muito longo     | mais de 120 palavras                                                 | Não                 |
| Repetição de palavras     | a mesma palavra 3 vezes em até 30 palavras do parágrafo              | Não                 |

Cada resultado mostra o tipo, o trecho, a explicação e a sugestão. **Localizar** seleciona o trecho
no Word (ou o parágrafo inteiro, quando não dá para isolar o trecho). **Corrigir** e **Corrigir
tudo** atuam somente nas correções da tabela acima, e o documento é verificado de novo em seguida.
Antes de alterar, o painel confere se os parágrafos ainda são os mesmos; se algum mudou, nada é
alterado.

Os termos, as siglas ignoradas e as palavras que não contam como repetição ficam em
`src/taskpane/standardization/terms.js`. Os limites numéricos estão em `LIMITS`, em `detectors.js`.

### Como testar no Word

Só o frontend é necessário (`npm run dev-server`). Cole em um documento de teste, incluindo os
espaços repetidos:

```text
A equipe  revisou a API , pra entregar hoje.
O sistema abre. O sistema salva. O sistema fecha.
O Instituto Nacional do Seguro Social (INSS) respondeu .
```

| Faça                                        | Esperado                                        |
| ------------------------------------------- | ----------------------------------------------- |
| Abrir **Padronização** e verificar          | Lista os problemas; nada muda no documento      |
| Clicar em **Localizar**                     | O trecho é selecionado no Word                  |
| Clicar em **Corrigir** nos espaços          | Só aquele ponto muda e a lista é atualizada     |
| Clicar em **Corrigir tudo**                 | Só os espaços mudam; os demais avisos continuam |
| Editar o parágrafo e corrigir sem verificar | Operação recusada, pedindo nova verificação     |
| Verificar um documento vazio                | Mensagem de documento vazio                     |

“INSS” não deve ser apontado, pois está explicado; “API” deve.

## Arquitetura

```text
Microsoft Word
      ↓
Office.js          lê a seleção e rastreia o trecho (range.track())
      ↓
Task Pane          https://localhost:3000
      ↓            POST /correct
Express API        https://localhost:3001
      ↓
OpenAI API         gera a sugestão
      ↓
Validação          procura mudanças arriscadas
      ↓
Sugestão           você revisa, edita e confirma
      ↓
Office.js          relê o trecho original e o substitui
      ↓
Documento
```

| Camada      | Onde                            | Responsabilidade                                    |
| ----------- | ------------------------------- | --------------------------------------------------- |
| Office.js   | `src/taskpane/`                 | Ler, rastrear e substituir trechos do documento     |
| Verificador | `src/taskpane/standardization/` | Regras, ações no documento e aba Padronização       |
| Task Pane   | `src/taskpane/`                 | Interface: original, sugestão, alertas e botões     |
| API         | `server/index.js`               | Validar a entrada, responder HTTP e restringir CORS |
| LLM         | `server/llm.js`                 | Chamar a OpenAI e tratar erros do provedor          |
| Validação   | `server/validation.js`          | Marcar sugestões suspeitas                          |

## Como funciona

### 1. Do clique à sugestão

1. O painel lê a seleção com `context.document.getSelection()` e chama `range.track()`.
2. O texto é enviado para `POST /correct`.
3. O servidor chama o modelo (`gpt-6-luna` por padrão) pela Responses API, com:
   - `instructions`: as regras de revisão, separadas do texto do usuário;
   - `input`: somente o texto selecionado;
   - `text.format`: um JSON Schema estrito, `{ "corrected": string }`, para não vir explicação;
   - `store: false`: pede que a resposta não fique armazenada para consulta posterior.
4. O servidor recoloca os espaços das pontas, rejeita respostas vazias e anota os alertas.

### 2. Validação da resposta

O sistema não confia cegamente na LLM. Uma sugestão é considerada suspeita quando:

- um número muda, some, aparece ou troca de lugar, incluindo valores monetários, porcentagens,
  decimais, datas, horas, sinal e "mil/milhão" (diferenças de espaço, ponto de milhar e
  singular/plural da escala são ignoradas);
- muda a quantidade de negações (`não`, `nem`, `nunca`, `nenhum` etc.);
- mudam as quebras de linha;
- o texto cresce ou encolhe demais, ou grande parte dele é reescrita.

Para medir tamanho e reescrita, os textos são comparados sem maiúsculas,
acentos e pontuação, pela distância de edição (Levenshtein) em caracteres:

| Tamanho do original | Edições permitidas | Mudança de tamanho |
| ------------------- | ------------------ | ------------------ |
| até 60 caracteres   | 40%                | 60%                |
| até 300             | 30%                | 35%                |
| acima de 300        | 20%                | 20%                |

Há folgas mínimas de 4 edições e 8 caracteres. São limites heurísticos, ajustados com poucos exemplos.

Uma sugestão suspeita **não é escondida**: o painel mostra um alerta com os motivos e só libera
**Aplicar sugestão** depois que você marca a confirmação. Editar o texto desmarca a confirmação.

### 3. Da sugestão ao documento

No Office.js, um `Range` normalmente só vale dentro do `Word.run` que o criou. `range.track()` o
mantém válido enquanto a LLM responde e você revisa. Ao aplicar, o painel:

1. relê o trecho rastreado e compara com o texto analisado;
2. recusa a operação se o conteúdo mudou ou se há imagens em linha;
3. substitui esse trecho com `insertText(..., Word.InsertLocation.replace)` e o seleciona.

A seleção atual não é usada na substituição: clicar em outro ponto do documento não muda o destino.
O trecho é liberado com `untrack()` após aplicar ou descartar, ao iniciar outra análise, em caso de
erro ou cancelamento e quando não há correção.

## Tecnologias

- JavaScript, HTML e CSS (sem framework de interface)
- Office.js (Word JavaScript API)
- Node.js e Express
- OpenAI API, com o SDK oficial `openai`
- Webpack e Babel
- `node:test`, o executor de testes nativo do Node.js
- Projeto iniciado com o Yeoman Office Add-in Generator (`generator-office`)

## Estrutura do projeto

```text
word-writing-assistant/
├── assets/                 ícones do suplemento
├── server/
│   ├── index.js            API Express (GET / e POST /correct)
│   ├── llm.js              chamada à OpenAI
│   ├── validation.js       regras de segurança das sugestões
│   ├── smoke.js            verificação manual com o modelo real
│   └── *.test.js           testes do backend
├── src/
│   ├── taskpane/           painel lateral (HTML, CSS e JavaScript)
│   │   └── standardization/  verificador de padronização
│   └── commands/           arquivo de comandos herdado do modelo inicial
├── test/
│   ├── taskpane.test.js    testes do painel com Word simulado
│   └── standardization.test.js  testes do verificador
├── .env.example            modelo de configuração, sem chave
├── manifest.xml            descrição do suplemento para o Word
├── webpack.config.js
└── package.json
```

## Configuração

**Pré-requisitos:** Node.js 22.18 ou mais novo na linha 22, ou 24.11 em diante; uma conta Microsoft
com acesso ao Word Online; e uma [chave da OpenAI](https://platform.openai.com/api-keys).

Na raiz do projeto:

```bash
npm install
npx office-addin-dev-certs install   # cria e confia no certificado HTTPS local
cp -n .env.example .env              # -n não sobrescreve um .env existente
```

Edite o `.env` e acrescente a sua chave depois do sinal de igual:

```text
OPENAI_API_KEY=
```

- O `.env` está no `.gitignore` e **não deve ser enviado ao Git**.
- A chave é lida somente pelo backend. Nunca a coloque no frontend, no `manifest.xml` ou no
  `.env.example`.
- A OpenAI API é cobrada à parte: uma assinatura do ChatGPT não inclui créditos de API.
- Opcional: `OPENAI_MODEL` troca o modelo, que precisa aceitar saída estruturada e
  `reasoning.effort`.

## Executando

O suplemento usa dois processos, cada um em um terminal:

```bash
npm run api          # backend:  https://localhost:3001
```

```bash
npm run dev-server   # frontend: https://localhost:3000
```

A API não recarrega sozinha: depois de editar `server/` ou o `.env`, pare e inicie de novo.

Para encerrar, use `Ctrl+C` em cada terminal. Se uma porta continuar ocupada (macOS/Linux):

```bash
lsof -nP -iTCP:3000 -iTCP:3001 -sTCP:LISTEN   # mostra o PID
kill PID                                      # troque PID pelo número exibido
```

## Testando a API

Verificar se o backend está no ar:

```bash
curl --cacert ~/.office-addin-dev-certs/ca.crt \
  https://localhost:3001/
```

```json
{ "message": "API de correção funcionando!", "mode": "llm", "apiKeyConfigured": true }
```

`apiKeyConfigured` indica que a chave foi lida, não que ela é válida.

Pedir uma correção (usa a chave e créditos):

```bash
curl --cacert ~/.office-addin-dev-certs/ca.crt \
  https://localhost:3001/correct \
  -H "Content-Type: application/json" \
  -d '{"text":"Meul nome é samuel."}'
```

Exemplo de resposta (a sugestão depende do modelo):

```json
{
  "original": "Meul nome é samuel.",
  "suggestion": "Meu nome é Samuel.",
  "changed": true,
  "suspicious": false,
  "warnings": []
}
```

Sem nada a corrigir, `suggestion` é `null` e `changed` é `false`. Em uma sugestão suspeita,
`suspicious` é `true` e `warnings` traz os motivos.

| Status | Significado                                          |
| ------ | ---------------------------------------------------- |
| 200    | Análise concluída                                    |
| 400    | Texto ausente, vazio, grande demais ou JSON inválido |
| 413    | Corpo da requisição grande demais                    |
| 429    | Limite de uso da OpenAI atingido                     |
| 500    | Erro interno                                         |
| 502    | Falha da OpenAI, chave recusada ou resposta inválida |
| 503    | Chave não configurada ou conta sem créditos          |
| 504    | O modelo demorou mais de 30 segundos                 |

## Usando no Word Online

Com o backend e o frontend rodando:

1. No mesmo navegador, abra `https://localhost:3000/taskpane.html` e `https://localhost:3001/` e
   confirme que não há aviso de certificado.
2. Abra um documento **de teste** no Word Online (<https://office.com>).
3. Vá em **Página Inicial**.
4. Clique em **Suplementos**.
5. Clique em **Mais Configurações**.
6. Escolha **Carregar Meu Suplemento**.
7. Selecione o `manifest.xml` da raiz do projeto.
8. Abra **Show Task Pane** na guia Página Inicial.

Os nomes dos menus podem variar conforme o idioma e a versão. O manifesto fica no armazenamento do
navegador: se limpar os dados ou trocar de navegador, carregue-o de novo. Se o navegador pedir
permissão para acessar a rede local, permita.

## Testes

```bash
npm test            # testes automatizados
npm run lint        # estilo e problemas comuns
npm run build       # compila o frontend para dist/
npm run validate    # valida o manifest.xml
npm run llm:smoke   # consulta o modelo real
```

Há três níveis de verificação, que não se substituem:

| Nível                  | O que prova                                        | Usa chave? |
| ---------------------- | -------------------------------------------------- | ---------- |
| `npm test` (com mocks) | A lógica da API, da validação e do painel          | Não        |
| `npm run llm:smoke`    | O modelo real corrige três frases fictícias        | Sim        |
| Roteiro manual no Word | O Office.js se comporta como esperado no documento | Sim        |

Os testes automatizados simulam a OpenAI e o Word: não usam a rede para consultar o modelo nem abrem
um documento. No `llm:smoke`, `DIFERE` significa que a resposta não foi idêntica à esperada, e ela
ainda pode estar correta.

### Roteiro manual

| Faça                                         | Esperado                             |
| -------------------------------------------- | ------------------------------------ |
| Clicar em Corrigir sem selecionar nada       | Pede para selecionar um texto        |
| Corrigir uma frase com erro                  | Sugestão aparece; documento não muda |
| Editar a sugestão e aplicar                  | O texto editado entra no documento   |
| Clicar em outro lugar e aplicar              | Só o trecho original muda            |
| Alterar o trecho original e aplicar          | Operação recusada                    |
| Descartar                                    | Documento não muda                   |
| Aplicar duas correções em sequência          | Cada uma muda só o seu trecho        |
| Corrigir duas frases iguais, uma de cada vez | Só a que foi selecionada muda        |
| Parar a API e corrigir                       | Mensagem de erro legível             |
| Corrigir trecho com uma palavra em negrito   | Observar o que acontece à formatação |
| Corrigir dois parágrafos                     | Conferir quebras e estilos           |

## Segurança e privacidade

- **O texto sai do seu computador.** Cada análise envia o trecho selecionado à OpenAI.
- **Não use documentos confidenciais, pessoais ou institucionais** sem autorização. Durante o
  desenvolvimento, use apenas textos fictícios.
- Segundo a OpenAI, dados enviados à API não são usados para treinamento por padrão, mas podem ficar
  até 30 dias em registros de monitoramento de abuso. Consulte a
  [política atual](https://platform.openai.com/docs/guides/your-data).
- A chave fica apenas no backend, e o servidor não registra a chave nem o texto enviado.
- A API local não tem autenticação. Ela escuta só em `localhost`; não a exponha na rede.
- **Revise toda sugestão**, com ou sem alerta.

## Limitações atuais

- **O verificador usa regras simples** e pode gerar falsos positivos ou deixar passar problemas. Ele
  não analisa cabeçalhos, rodapés, notas de rodapé nem caixas de texto, e ignora siglas em
  parágrafos escritos só em maiúsculas.

- **A LLM pode errar**, mudar o estilo, "corrigir" algo certo ou responder de formas diferentes para
  o mesmo texto.
- **A validação não garante o significado.** Antônimos ("aprovado" por "rejeitado"), nomes trocados e
  números por extenso podem passar sem alerta.
- **Há alertas desnecessários**, como ao transformar "três" em "3" ou "10.5" em "10,5".
- **Edições manuais não são revalidadas:** os alertas se referem à sugestão do modelo.
- **A formatação pode se perder**, pois o trecho inteiro é substituído (negrito, itálico, links).
- **Elementos complexos não têm suporte completo:** notas de rodapé, comentários, tabelas, listas e
  vários parágrafos podem ser afetados. Apenas imagens em linha bloqueiam a aplicação.
- **Textos longos** podem estourar o tempo limite.
- **Ambiente:** o foco é o Word Online; outras versões do Word não foram testadas sistematicamente.
- **Somente desenvolvimento:** os endereços são `localhost`. Publicar exige hospedagem HTTPS e
  ajustes no manifesto, no CORS, na URL da API e na autenticação.

## Roadmap

Ideias para evoluções futuras, ainda não implementadas:

- [ ] Preservar melhor a formatação, substituindo apenas o que mudou
- [ ] Tratar comentários e notas de rodapé
- [ ] Comparação visual das diferenças
- [ ] Aceitar ou rejeitar cada alteração individualmente
- [ ] Histórico de sugestões
- [ ] Testes de ponta a ponta no Word
- [ ] Integração com uma LLM institucional
- [ ] Avaliar o Microsoft 365 Copilot, quando autorizado

## Aprendizados

- **Office Add-ins:** um suplemento é uma página web, descrita por um manifesto e exibida dentro do
  Word.
- **Office.js:** as operações são enfileiradas e só executadas em `context.sync()`; é preciso usar
  `load()` antes de ler propriedades.
- **Word Range:** `track()` e `untrack()` controlam referências a trechos entre chamadas assíncronas.
- **APIs REST e Express:** contrato JSON, códigos de status, CORS e HTTPS local.
- **async/await:** cancelamento com `AbortController`, tempo limite e estados concorrentes na tela.
- **Integração com LLM:** saída estruturada, chave protegida no backend e tratamento de falhas.
- **Programação defensiva:** a resposta da IA é uma entrada não confiável, que precisa ser validada e
  revisada por uma pessoa.
