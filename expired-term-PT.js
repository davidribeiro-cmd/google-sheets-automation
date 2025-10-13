/**
 * 📌 Projeto: Automação de Planilha com Google Apps Script
 * 📅 Função: adiciona prazo expirado automaticamente caso não tenha feito a devida entrega
 * 👨‍💻 Autor: David Ribeiro Dias
 * 🧰 Tecnologias: Google Sheets + Apps Script (JavaScript)
 */

function prazoExpiradoSemVendaGescom() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = planilha.getSheetByName("SEM VENDA GESCOM");

  if (!sheet) {
    Logger.log("A aba 'SEM VENDA GESCOM' não foi encontrada.");
    return;
  }

  const dados = sheet.getDataRange().getValues();
  const agora = new Date();
  const hojeFormatado = Utilities.formatDate(agora, "GMT-3", "dd/MM/yy");
  const horaAtual = agora.getHours();

  for (let i = 0; i < dados.length && i < 111; i++) {
    const dataReferente = dados[i][2]; // Coluna C: D.REFERENTE
    const statusEntrega = String(dados[i][3]).toUpperCase(); // Coluna D: SEM VENDA
    const statusPrazoExpirado = dados[i][4]; // Coluna E: PRAZO EXPIRADO

    // FUNCIONALIDADE: Se for "ENTREGUE" e a coluna E tiver "EXPIRADO", limpa
    if (statusEntrega === "ENTREGUE" && statusPrazoExpirado === "EXPIRADO") {
      sheet.getRange(i + 1, 5).clearContent(); // Limpa coluna E
      continue;
    }

    // Se tiver data válida na coluna C
    if (dataReferente instanceof Date) {
      const dataLimite = new Date(dataReferente);
      dataLimite.setDate(dataLimite.getDate() + 4);

      const dataLimiteFormatada = Utilities.formatDate(dataLimite, "GMT-3", "dd/MM/yy");

      // Se chegou o dia da data limite e passou do meio-dia
      if (dataLimiteFormatada === hojeFormatado && horaAtual >= 12) {
        if (
          (!statusPrazoExpirado || statusPrazoExpirado === "") &&
          statusEntrega !== "ENTREGUE" &&
          statusEntrega !== "PENDENTE"
        ) {
          sheet.getRange(i + 1, 5).setValue("EXPIRADO"); // Escreve na coluna E
        }
      }
    }
  }
}
