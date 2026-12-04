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

    // insert a paragraph at the end of the document.
    const paragraph = context.document.body.insertParagraph("Hello World", Word.InsertLocation.end);

    // change the paragraph color to blue.
    paragraph.font.color = "blue";

    await context.sync();
  });
}
