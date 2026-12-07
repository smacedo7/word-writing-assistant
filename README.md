# Word Writing Assistant

Suplemento de estudo para o Word: você seleciona um trecho, recebe uma sugestão de correção do
[LanguageTool](https://languagetool.org), revisa no painel lateral e decide se aplica.

> **Privacidade:** o texto selecionado é enviado à API pública do LanguageTool. Use apenas textos
> fictícios. Nunca envie documentos reais, institucionais ou sigilosos.

## Como funciona

```
Word (documento)
   ↕ Office.js
Painel lateral          https://localhost:3000   src/taskpane/
   ↕ POST /correct (JSON)
API Express             https://localhost:3001   server/index.js
   ↕ POST /v2/check (x-www-form-urlencoded)
LanguageTool                                     server/languagetool.js
```

### Do clique à sugestão

1. O painel lê a seleção com `context.document.getSelection()` e chama `range.track()`. Um trecho
   rastreado continua apontando para o mesmo lugar do documento depois que o `Word.run` termina.
2. O texto vai para `POST /correct`. O servidor o repassa ao LanguageTool com `language=pt-BR`.
3. O LanguageTool devolve `matches`, cada um com `offset` (posição), `length` (tamanho) e
   `replacements` (alternativas).
4. `buildSuggestion` usa a primeira alternativa de cada ocorrência, **de trás para frente**, para
   que uma troca não desloque os índices das anteriores. Cada ocorrência recebe um `status`:
   - `applied`: incluída na sugestão;
   - `conflict`: sobrepõe outra, então nenhuma das duas é aplicada;
   - `no_replacement`: o LanguageTool apontou o problema sem oferecer alternativa.

### Da sugestão ao documento

Nada muda até você clicar em **Aplicar sugestão**. Nesse momento o painel:

1. relê o trecho rastreado e compara com o texto analisado;
2. recusa a operação se o trecho foi alterado ou contém imagens;
3. substitui **o trecho analisado** com `insertText(..., Word.InsertLocation.replace)` e o seleciona.

Se você apenas clicar em outro ponto do documento enquanto revisa, a sugestão continua indo para o
trecho original, não para a nova seleção.

## Como iniciar

Na primeira vez, na raiz do projeto:

```bash
npm install
npx office-addin-dev-certs install   # cria e confia no certificado HTTPS local
```

Depois, em dois terminais:

```bash
npm run api          # terminal 1: API em https://localhost:3001
```

```bash
npm run dev-server   # terminal 2: painel em https://localhost:3000
```

A API não recarrega sozinha: depois de editar `server/`, pare com `Ctrl+C` e inicie de novo.

## Testar a API pelo terminal

```bash
curl --cacert ~/.office-addin-dev-certs/ca.crt https://localhost:3001/
```

```bash
curl --cacert ~/.office-addin-dev-certs/ca.crt https://localhost:3001/correct \
  -H "Content-Type: application/json" \
  -d '{"text":"A menina estava muinto feliz ."}'
```

| Status | Significado                                      |
| ------ | ------------------------------------------------ |
| 200    | Análise concluída                                |
| 400    | Texto ausente, vazio, grande demais ou JSON ruim |
| 429    | Limite do LanguageTool atingido                  |
| 502    | LanguageTool indisponível ou resposta inesperada |
| 504    | LanguageTool demorou demais                      |

## Testar no Word Online

1. Deixe a API e o dev-server rodando.
2. No navegador que você vai usar, abra `https://localhost:3000/taskpane.html` e
   `https://localhost:3001/`. Não deve haver aviso de certificado.
3. Em <https://office.com>, abra um documento do Word **de teste**.
4. Vá em **Página Inicial > Suplementos > Mais Configurações > Carregar Meu Suplemento** e escolha o
   `manifest.xml` da raiz do projeto. Os nomes podem variar conforme o idioma e a versão.
5. Clique em **Show Task Pane** na guia Página Inicial.

O manifesto fica guardado no armazenamento do navegador: se limpar os dados ou trocar de navegador,
carregue de novo. Se o navegador pedir permissão para acessar a rede local, permita.

### Roteiro de verificação

| Faça                                                    | Esperado                               |
| ------------------------------------------------------- | -------------------------------------- |
| Clicar em Corrigir sem selecionar nada                  | Pede para selecionar um texto          |
| Corrigir uma frase com erro                             | Sugestão aparece; documento não muda   |
| Editar a sugestão e aplicar                             | O texto editado entra no documento     |
| Clicar em outro lugar e aplicar                         | Só o trecho original muda              |
| Alterar o trecho original e aplicar                     | Operação recusada                      |
| Descartar                                               | Documento não muda                     |
| Parar a API e corrigir                                  | Mensagem de erro legível               |
| Corrigir duas frases iguais, uma de cada vez            | Só a que foi selecionada muda          |
| Corrigir trecho com uma palavra em negrito              | Observar o que acontece à formatação   |
| Corrigir dois parágrafos                                | Conferir quebras e estilos             |

## Testes automatizados e build

```bash
npm test         # API (com LanguageTool simulado) e painel (com Word simulado)
npm run lint
npm run build
npm run validate # valida o manifesto
```

Os testes não abrem o Word de verdade; o roteiro acima continua necessário.

## Limitações conhecidas

- **Formatação:** o trecho inteiro é substituído. Negrito, itálico, links, notas de rodapé ou
  comentários dentro dele podem ser perdidos ou espalhados. Prefira trechos curtos e use desfazer se
  precisar. Imagens em linha bloqueiam a aplicação.
- **Parágrafos, listas e tabelas:** selecionar vários pode alterar estilos ou a estrutura.
- **Qualidade:** o LanguageTool deixa passar erros e às vezes sugere a palavra errada. Ao selecionar
  o meio de uma frase, ele pode sugerir maiúscula inicial. Revise sempre.
- **Limites gratuitos:** 20 requisições e 75 KB por minuto, 20 KB por requisição, e sugestões para
  no máximo 30 palavras com erro ortográfico. O painel aceita até 10.000 caracteres. Veja as
  [condições de uso](https://dev.languagetool.org/public-http-api.html), que proíbem requisições
  automatizadas.
- **Somente desenvolvimento:** os endereços são `localhost`; publicar exige hospedagem HTTPS e
  ajustes no manifesto, no CORS e na URL da API.
- **Próxima melhoria possível:** substituir só as palavras alteradas, para preservar a formatação, e
  permitir aceitar ou rejeitar cada ocorrência.
