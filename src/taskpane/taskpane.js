/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, Word */

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = run;
  }
});

export async function run() {
  return Word.run(async (context) => {
    /**
     * Insert your Word code here
     */

    const selectedRange = context.document.getSelection();  // obter o range da selecao
    selectedRange.load("text"); // carregar o texto do range
    await context.sync(); // sincronizar o contexto para obter o texto carregado
    
    document.getElementById("item-subject").textContent = selectedRange.text; // exibir o texto selecionado no console
    // encontra um espaco que ja existe no painel do word e o text content insere o texto ali 

    if (!selectedRange.text.trim()) {  // .trim() remove os espaços em branco do inicio e do fim da string, se o texto selecionado for vazio ou apenas espaços em branco, exibe a mensagem "Nenhum texto selecionado."
      document.getElementById("item-subject").textContent = "Nenhum texto selecionado.";
    }

    await context.sync();
  });
}
