/**
 * 📌 Projeto: Automação de Planilha com Google Apps Script
 * 📅 Função: conversão de valores positivos para valores negativos automaticamente
 * 👨‍💻 Autor: David Ribeiro Dias
 * 🧰 Tecnologias: Google Sheets + Apps Script (JavaScript)
 */

function valoresNegativos() {
    // abas/colunas onde os valores serão aplicados
  const configuracoes = [
    { aba: "SEM VENDA GESCOM", coluna: 6, limite: 111 }, // Coluna F
    { aba: "SEM VENDA SGP", coluna: 5, limite: 81 },      // Coluna E
    { aba: "NEGATIVO", coluna: 4, limite: 81 },             // Coluna D
    { aba: "NEGATIVO", coluna: 6, limite: 81 }            // Coluna F
  ];

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  configuracoes.forEach(config => {
    const sheet = ss.getSheetByName(config.aba);
    if (!sheet) return;

    const totalLinhas = config.limite - 1; // Ignora cabeçalho (linha 1)
    const range = sheet.getRange(2, config.coluna, totalLinhas); // Da linha 2 até o limite
    const valores = range.getValues();

    for (let i = 0; i < valores.length; i++) {
      const valorOriginal = valores[i][0];
      if (!valorOriginal) continue;

      let limpo = String(valorOriginal).trim().replace(",", ".");
      let valorNumerico = parseFloat(limpo);

      if (!isNaN(valorNumerico)) {
        let negativo = -Math.abs(valorNumerico);
        if (valorNumerico !== negativo) {
          range.getCell(i + 1, 1).setValue(negativo);
        }
      }
    }
  });
}