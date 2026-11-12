/**
 * Piera Design | Calculadora de orçamento -> aba Comercial
 * Planilha: Gestão Financeira Piera Design
 *
 * Escreve só nas colunas A a K da aba Comercial.
 * A coluna L (Mês de entrada) é ARRAYFORMULA no cabeçalho: nunca é tocada.
 */
const SPREADSHEET_ID = '1qZ7I1lhM89ceEzyRWySNikA5Gn7AFZdJPt7iSNjRxJg';
const ABA = 'Comercial';
const AVISO_EMAIL = ''; // opcional: e-mail para receber aviso de novo lead

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');

    // Antispam: campo invisível preenchido = robô
    if (d.site) return json_({ ok: true });
    if (!d.nome || !d.whats) return json_({ ok: false, erro: 'dados incompletos' });

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(ABA);
    const hoje = new Date();
    hoje.setHours(0, 0, 0, 0);

    const valor = Number(d.mensal) || Number(d.unico) || '';
    const obs = [
      'Calculadora',
      'WhatsApp ' + formataFone_(d.whats),
      d.insta ? 'Instagram ' + d.insta : '',
      'Mensal R$ ' + (Number(d.mensal) || 0),
      'Único R$ ' + (Number(d.unico) || 0),
      d.extras ? 'Sob consulta: ' + d.extras : '',
      'Início: ' + (d.inicio || '')
    ].filter(String).join(' | ');

    const linha = [
      hoje,                                   // A Data de entrada
      limpa_(d.nome),                          // B Nome
      limpa_(d.profissao),                     // C Profissão ou nicho
      d.origem || 'Site',                      // D Origem
      limpa_(d.campanha) || 'Calculadora de orçamento', // E Campanha ou anúncio
      'Novo lead',                             // F Etapa
      limpa_(d.servicos),                      // G Serviço de interesse
      valor,                                   // H Valor da proposta (R$)
      hoje,                                    // I Próximo contato (hoje: lead quente)
      '',                                      // J Motivo da perda
      obs                                      // K Observação
    ];

    // Próxima linha vazia pela coluna A (ignora a ARRAYFORMULA da coluna L)
    const colA = sh.getRange('A:A').getValues();
    let ultima = 1;
    for (let i = colA.length - 1; i >= 0; i--) {
      if (colA[i][0] !== '') { ultima = i + 1; break; }
    }
    sh.getRange(ultima + 1, 1, 1, 11).setValues([linha]);

    lock.releaseLock();

    if (AVISO_EMAIL) {
      MailApp.sendEmail(AVISO_EMAIL, 'Novo lead da calculadora: ' + d.nome,
        d.nome + ' (' + d.profissao + ')\n' + d.servicos + '\n' + obs);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  }
}

// Teste manual: rode esta função no editor para criar uma linha de teste
function teste() {
  doPost({ postData: { contents: JSON.stringify({
    nome: 'TESTE calculadora (apagar)', whats: '43999999999', insta: '@teste',
    profissao: 'Médica', inicio: 'Ainda este mês', servicos: 'Social media Plano 003 + Identidade visual',
    mensal: 634, unico: 847, extras: '', origem: 'Site', campanha: 'Calculadora de orçamento'
  }) } });
}

function limpa_(v) {
  // evita fórmula injetada pela página
  return String(v || '').replace(/^[=+\-@]/, "'$&").slice(0, 300);
}
function formataFone_(n) {
  n = String(n).replace(/\D/g, '');
  return n.length >= 10 ? '(' + n.slice(0, 2) + ') ' + n.slice(2, -4) + '-' + n.slice(-4) : n;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
