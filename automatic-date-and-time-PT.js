/**
 * 📌 Projeto: Automação de Planilha com Google Apps Script
 * 📅 Função: adiciona data e hora automaticamente (apenas aba NEGATIVO)
 * 👨‍💻 Autor: David Ribeiro Dias
 * 🧰 Tecnologias: Google Sheets + Apps Script (JavaScript)
 */

function onEdit(e) {
  if (!e) return;

  const aba = e.range.getSheet();
  const nomeAba = aba.getName();
  const linha = e.range.getRow();
  const coluna = e.range.getColumn();
  const valor = e.value ? e.value.toString().trim().toUpperCase() : "";

  // ===== REGRAS PARA A ABA "SEM VENDA SGP" =====
  if (nomeAba === "SEM VENDA SGP") {
    const colunaStatus = 4; // Coluna D → status
    const colunaDataHora = 6; // Coluna F → data/hora

    if (coluna === colunaStatus && linha > 1) {
      if (valor === "ENTREGUE" || valor === "PENDENTE") {
        aba.getRange(linha, colunaDataHora).setValue(new Date());
      } else {
        aba.getRange(linha, colunaDataHora).clearContent();
      }
    }
  }

  // ===== REGRAS PARA A ABA "NEGATIVO" =====
  if (nomeAba === "NEGATIVO") {
    const colunasMonitoradas = {
      4: 5, // Coluna D → registra data em E
      6: 7 // Coluna F → registra data em G
    };

    if (colunasMonitoradas[coluna] && linha > 1 && linha <= 81) {
      const destinoColuna = colunasMonitoradas[coluna];
      let valorNumerico = parseFloat(
        e.value ? e.value.toString().trim().replace(",", ".") : ""
      );

      if (!isNaN(valorNumerico)) {
        aba.getRange(linha, destinoColuna).setValue(new Date());
      } else {
        aba.getRange(linha, coluna).clearContent();
        aba.getRange(linha, destinoColuna).clearContent();
      }
    }
  }
}