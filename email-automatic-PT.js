/**
 * 📌 Projeto: Automação de Planilha com Google Apps Script
 * 📅 Função: Envio automático de e-mails, controle de prazos e formatação condicional
 * 👨‍💻 Autor: David Ribeiro Dias
 * 🧰 Tecnologias: Google Sheets + Apps Script (JavaScript)
 */

function enviarAvisosEAtualizarPlanilha() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const aba = planilha.getActiveSheet();
  const dados = aba.getDataRange().getValues();

  const hoje = new Date();
  hoje.setHours(0, 0, 0, 0); // Zera as horas para comparar só o dia

  // Adiciona os email para aonde sera enviado o aviso
  const setoresEmails = {
    "FLV": "email,",
    "SALSICHARIA": "email",
    "AÇOUGUE": "email",
    "PADARIA": "email",
    "ROTISSEIRA": "email",
    
  };

  const blocos = [
    {descricao: 1, dataRef: 2, abc: 3, quebra: 6},   // colunas B, C, D, G
    {descricao: 10, dataRef: 11, abc: 12, quebra: 15}, // colunas K, L, M, P
    {descricao: 19, dataRef: 20, abc: 21, quebra: 24} // colunas T, U, V, Y
  ];

  for (let i = 1; i < dados.length; i++) {
    blocos.forEach(b => {
      const setor = dados[i][b.descricao];
      let dataRef = dados[i][b.dataRef];
      const abc = dados[i][b.abc];
      const quebra = dados[i][b.quebra];

      // Converter dataRef para objeto Date, se necessário
      if (!(dataRef instanceof Date)) {
        dataRef = new Date(dataRef);
      }
      if (isNaN(dataRef.getTime())) {
        return; // pula se a data for inválida
      }

      dataRef.setHours(0, 0, 0, 0);

      const prazoEntrega = new Date(dataRef);
      prazoEntrega.setDate(prazoEntrega.getDate() + 1);

      const dataVerificacao = new Date(dataRef);
      dataVerificacao.setDate(dataVerificacao.getDate() + 2);

      // Envio de e-mail no dia da data de referência
      if (hoje.getTime() === dataRef.getTime()) {
        const email = setoresEmails[setor];
        if (email) {
          MailApp.sendEmail({
            to: email,
            subject: `Prazo de entrega - ${setor}`,
            body: `Prezado setor ${setor},\n\n` +
            `O setor ${setor} deve entregar o ABC e a Quebra referente à data ${formatarDataBR(dataRef)} até ${formatarDataBR(prazoEntrega)}..\n\n` +
            `Por favor, não perca o prazo.\n\n` +
            `---\n` +
            `*Este é um lembrete automático gerado por script interno do setor de controle. Não é necessário responder a esta mensagem. Caso os dados já tenham sido entregues, favor desconsiderar este aviso. Agradecemos pela colaboração.*`
          });
          Logger.log(`E-mail enviado para ${setor} (${email}) em ${formatarDataBR(hoje)}`);
        }
      }

    });
  }
}

// Função auxiliar para formatar datas no padrão brasileiro
function formatarDataBR(data) {
  const dia = String(data.getDate()).padStart(2, '0');
  const mes = String(data.getMonth() + 1).padStart(2, '0');
  const ano = data.getFullYear();
  return `${dia}/${mes}/${ano}`;
}