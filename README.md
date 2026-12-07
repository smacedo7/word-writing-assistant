# Word Writing Assistant

Suplemento de estudo para o Word: você seleciona um trecho, recebe uma sugestão de correção feita por
uma LLM (OpenAI), revisa no painel lateral e decide se aplica.

> **Privacidade:** o texto selecionado é enviado à OpenAI. Use apenas textos fictícios. Nunca envie
> documentos reais, institucionais ou sigilosos.

## Como funciona

```
Word (documento)
   ↕ Office.js
Painel lateral          https://localhost:3000   src/taskpane/
   ↕ POST /correct (JSON)
API Express             https://localhost:3001   server/index.js
   ↕ Responses API (SDK oficial, chave no .env)  server/llm.js
OpenAI
```

### Do clique à sugestão

1. O painel lê a seleção com `context.document.getSelection()` e chama `range.track()`. Um trecho
   rastreado continua apontando para o mesmo lugar do documento depois que o `Word.run` termina.
2. O texto vai para `POST /correct`.
3. `correctText` chama o modelo (`gpt-6-luna` por padrão) com:
   - `instructions`: as regras de revisão, separadas do texto do usuário;
   - `input`: somente o texto selecionado;
   - `text.format`: um JSON Schema estrito, `{ "corrected": string }`, para não vir explicação;
   - `store: false`: a resposta não fica armazenada para consulta posterior.
4. `validateSuggestion` não confia na saída: recoloca os espaços das pontas, rejeita respostas vazias
   e anota alertas para as suspeitas (veja abaixo).
5. A API responde:

```json
{
  "original": "A taxa é 5%.",
  "suggestion": "A taxa é 50%.",
  "changed": true,
  "suspicious": true,
  "warnings": ["Um número ou valor mudou: “5%” → “50%”."]
}
```

Sem nada a corrigir, `suggestion` é `null` e `changed` é `false`.

### Validação da sugestão (`server/validation.js`)

Uma sugestão suspeita **não é descartada**: o painel a mostra com um alerta e os motivos, e só libera
**Aplicar sugestão** depois que você marca a confirmação. Editar a sugestão desmarca a confirmação.

Ela é suspeita quando:

- um número muda, some, aparece ou troca de lugar. São comparados sinal, moeda, `%`, "mil/milhão",
  decimais, datas e horas; só espaços, ponto de milhar e singular/plural da escala são ignorados;
- muda o número de negações (`não`, `nem`, `nunca`, `nenhum` etc.);
- mudam as quebras de linha;
- o texto cresce ou encolhe demais, ou exige edições demais (distância de Levenshtein, em caracteres).

Para tamanho e edições, os dois textos perdem antes as maiúsculas, os acentos e a pontuação, para que
essas correções não pesem.

| Tamanho do original | Edições permitidas | Mudança de tamanho |
| ------------------- | ------------------ | ------------------ |
| até 60 caracteres   | 40%                | 60%                |
| até 300             | 30%                | 35%                |
| acima de 300        | 20%                | 20%                |

Há folgas mínimas de 4 edições e 8 caracteres. Esses números são uma heurística, ajustada com poucos
exemplos. A validação compara a forma, **não garante o sentido**: "aprovado" trocado por "rejeitado"
passa. Ela vale só para a resposta do modelo, não para as suas edições no painel.

### Da sugestão ao documento

Nada muda até você clicar em **Aplicar sugestão**. Nesse momento o painel:

1. relê o trecho rastreado e compara com o texto analisado;
2. recusa a operação se o trecho foi alterado ou contém imagens em linha;
3. substitui **o trecho analisado** com `insertText(..., Word.InsertLocation.replace)` e o seleciona.

Se você apenas clicar em outro ponto do documento enquanto revisa, a sugestão continua indo para o
trecho original, não para a nova seleção.

O trecho rastreado é liberado com `untrack()` quando deixa de ser usado: após aplicar (com sucesso ou
não), descartar, iniciar outra análise, ou quando a análise falha, é cancelada ou não há correção.

## Como iniciar

Na primeira vez, na raiz do projeto:

```bash
npm install
npx office-addin-dev-certs install   # cria e confia no certificado HTTPS local
cp -n .env.example .env              # -n não sobrescreve um .env existente
```

É preciso Node 22 ou mais novo. Crie uma chave em <https://platform.openai.com/api-keys> (a API é
paga e exige créditos) e edite o arquivo `.env`, escrevendo a chave
depois do sinal de igual:

```text
OPENAI_API_KEY=
```

A chave é lida somente pelo servidor. O `.env` é ignorado pelo Git. Nunca coloque a chave no `.env.example`, no frontend ou no manifesto.
Para usar outro modelo, defina `OPENAI_MODEL`; ele precisa aceitar saída estruturada e
`reasoning.effort`.

Depois, em dois terminais:

```bash
npm run api          # terminal 1: API em https://localhost:3001
```

```bash
npm run dev-server   # terminal 2: painel em https://localhost:3000
```

A API não recarrega sozinha: depois de editar `server/` ou o `.env`, pare e inicie de novo.

Para encerrar, use `Ctrl+C` em cada terminal. Se uma porta continuar ocupada:

```bash
lsof -nP -iTCP:3000 -iTCP:3001 -sTCP:LISTEN   # mostra o PID
kill PID
```

## Testar a API pelo terminal

```bash
curl --cacert ~/.office-addin-dev-certs/ca.crt https://localhost:3001/
```

```bash
curl --cacert ~/.office-addin-dev-certs/ca.crt https://localhost:3001/correct \
  -H "Content-Type: application/json" \
  -d '{"text":"Os documento foi analisado ontem."}'
```

`GET /` mostra `"apiKeyConfigured": true` quando a chave foi lida (não garante que ela seja válida).

| Status | Significado                                          |
| ------ | ---------------------------------------------------- |
| 200    | Análise concluída                                    |
| 400    | Texto ausente, vazio, grande demais ou JSON inválido |
| 429    | Limite de uso da OpenAI atingido                     |
| 502    | Falha da OpenAI, chave recusada ou resposta inválida |
| 503    | Chave não configurada ou conta sem créditos          |
| 504    | O modelo demorou mais de 30 segundos                 |

## Testar no Word Online

1. Deixe a API e o dev-server rodando.
2. No navegador que você vai usar, abra `https://localhost:3000/taskpane.html` e
   `https://localhost:3001/`. Não deve haver aviso de certificado.
3. Em <https://office.com>, abra um documento do Word **de teste**.
4. Vá em **Página Inicial > Suplementos > Mais Configurações > Carregar Meu Suplemento** e escolha o
   `manifest.xml` da raiz do projeto. Os nomes podem variar conforme o idioma e a versão.
5. Clique em **Show Task Pane** na guia Página Inicial.

O manifesto fica guardado no armazenamento do navegador: se limpar os dados ou trocar de navegador,
carregue de novo. Para encerrar o teste, feche o painel e pare os dois processos. Se o navegador pedir permissão para acessar a rede local, permita.

### Roteiro de verificação

| Faça                                         | Esperado                             |
| -------------------------------------------- | ------------------------------------ |
| Clicar em Corrigir sem selecionar nada       | Pede para selecionar um texto        |
| Corrigir uma frase com erro                  | Sugestão aparece; documento não muda |
| Editar a sugestão e aplicar                  | O texto editado entra no documento   |
| Clicar em outro lugar e aplicar              | Só o trecho original muda            |
| Alterar o trecho original e aplicar          | Operação recusada                    |
| Descartar                                    | Documento não muda                   |
| Aplicar duas correções em sequência          | Cada uma muda só o seu trecho        |
| Parar a API e corrigir                       | Mensagem de erro legível             |
| Corrigir duas frases iguais, uma de cada vez | Só a que foi selecionada muda        |
| Corrigir trecho com uma palavra em negrito   | Observar o que acontece à formatação |
| Corrigir dois parágrafos                     | Conferir quebras e estilos           |

## Testes automatizados e build

```bash
npm test         # API (com OpenAI simulada) e painel (com Word simulado)
npm run llm:smoke # três frases fictícias no modelo real (usa a chave e créditos)
npm run lint
npm run build
npm run validate # valida o manifesto
```

`npm test` não usa a rede nem a chave, e não abre o Word de verdade; o roteiro acima continua necessário.

## Limitações conhecidas

- **Formatação:** o trecho inteiro é substituído. Negrito, itálico, links, notas de rodapé ou
  comentários dentro dele podem ser perdidos ou espalhados. Prefira trechos curtos e use desfazer se
  precisar. Imagens em linha bloqueiam a aplicação.
- **Parágrafos, listas e tabelas:** selecionar vários pode alterar estilos ou a estrutura.
- **Qualidade:** a LLM pode errar, mudar o estilo ou "corrigir" algo certo, e respostas podem variar
  entre chamadas. A validação não percebe antônimos, nomes trocados nem números escritos por extenso.
  Revise sempre, com ou sem alerta.
- **Alertas desnecessários:** transformar "três" em "3" ou "10.5" em "10,5" gera alerta.
- **Custo e privacidade:** cada análise é cobrada. Segundo a OpenAI, dados da API não são usados para
  treinamento por padrão, mas podem ficar até 30 dias em registros de monitoramento de abuso.
- **API local sem autenticação:** só escuta em `localhost`; não a exponha na rede.
- **Tamanho:** até 10.000 caracteres; trechos longos podem estourar o tempo limite.
- **Somente desenvolvimento:** os endereços são `localhost`; publicar exige hospedagem HTTPS e
  ajustes no manifesto, no CORS e na URL da API.
- **Próxima melhoria possível:** substituir só as palavras alteradas, para preservar a formatação, e
  destacar no painel o que mudou.
