/**
 * Papel Personalizado PPM - Comercial — envio automático do modelo aprovado ao Renan.
 * Google Apps Script publicado como "App da Web" (executar como: eu; quem pode acessar: qualquer pessoa).
 * O destinatário é fixo (o Renan): a página só escolhe o conteúdo, nunca para quem vai.
 */
const PARA = 'marketing@papelparamechas.com.br';   // e-mail do Renan
const COPIA = '';                                  // opcional: outro e-mail em cópia (vazio = sem cópia)
const PASTA_ID = '';                               // opcional: ID de uma pasta do Drive para guardar uma cópia de cada PDF (vazio = não guarda)
const LIMITE_MB = 10;

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const nome = String(d.arquivo || '').replace(/[\\/:*?"<>|]/g, '-').slice(0, 150);
    if (!/\.pdf$/i.test(nome)) throw new Error('arquivo inválido');
    const bytes = Utilities.base64Decode(String(d.pdf || ''));
    if (!bytes.length || bytes.length > LIMITE_MB * 1024 * 1024) throw new Error('tamanho inválido');
    const pdf = Utilities.newBlob(bytes, 'application/pdf', nome);
    if (String.fromCharCode.apply(null, bytes.slice(0, 4)) !== '%PDF') throw new Error('não é PDF');

    const linhas = (Array.isArray(d.linhas) ? d.linhas : []).slice(0, 12)
      .map(l => [String(l[0] || '').slice(0, 60), String(l[1] || '').slice(0, 600)]);
    const assunto = String(d.assunto || 'Modelo aprovado').slice(0, 150);
    const esc = s => s.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const texto = 'Olá, Renan.\n\nSegue o modelo aprovado pelo cliente para encaminhar à clicheria.\n\n' +
      linhas.map(l => l[0] + ': ' + l[1]).join('\n') + '\n\nO PDF do modelo aprovado está em anexo.\nEnviado pelo módulo Papel Personalizado PPM - Comercial.';
    const html = '<p>Olá, Renan.</p><p>Segue o modelo aprovado pelo cliente para encaminhar à clicheria.</p><table cellpadding="4" style="border-collapse:collapse">' +
      linhas.map(l => '<tr><td style="color:#555">' + esc(l[0]) + '</td><td><b>' + esc(l[1]).replace(/\n/g, '<br>') + '</b></td></tr>').join('') +
      '</table><p>O PDF do modelo aprovado está em anexo.</p><p style="color:#777;font-size:12px">Enviado pelo módulo Papel Personalizado PPM - Comercial.</p>';

    const opc = { htmlBody: html, attachments: [pdf], name: 'Papel Personalizado PPM - Comercial' };
    if (COPIA) opc.cc = COPIA;
    MailApp.sendEmail(PARA, assunto, texto, opc);
    if (PASTA_ID) DriveApp.getFolderById(PASTA_ID).createFile(pdf);
    return resposta({ ok: true });
  } catch (err) {
    return resposta({ ok: false, erro: String(err && err.message || err) });
  }
}

function doGet() { return resposta({ ok: true, servico: 'Papel Personalizado PPM - Comercial' }); }

function resposta(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Rode uma vez pelo editor para autorizar o envio de e-mail (manda um teste para você mesmo). */
function testeAutorizar() {
  MailApp.sendEmail(Session.getActiveUser().getEmail(), '[TESTE] Envio automático do módulo Comercial', 'Teste de autorização do envio automático. Pode apagar.');
}
