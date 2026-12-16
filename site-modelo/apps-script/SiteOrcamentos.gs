/**
 * SiteOrcamentos.gs — recebe os pedidos de orçamento do site novo da NChaves.
 * Projeto: NChaves SaaS (Apps Script). Arquivo novo, não altera nada do que já existe.
 *
 * Como ligar:
 * 1. Se o projeto JÁ tiver uma função doPost, não crie outra: chame siteOrcamentoReceber_(e) de dentro dela.
 * 2. Implantar > Gerenciar implantações > editar a implantação /exec > Nova versão.
 *    "Quem pode acessar" precisa permitir o envio do site (Qualquer pessoa). Se a implantação
 *    for só do domínio nchaves.com.br, crie uma segunda implantação /exec só para este recebimento.
 * 3. No site (/nchaves/site/index.html), preencha ORCAMENTO_URL com a URL /exec que recebe o POST.
 * 4. Opcional: Propriedades do script > SITE_PLANILHA_ID (planilha de pedidos) e SITE_EMAIL_AVISO.
 */

const SITE_ORC = {
  ABA: 'Pedidos do site',
  EMAIL_PADRAO: 'info@nchaves.com.br',
  CAMPOS: ['nome', 'empresa', 'email', 'telefone', 'servico', 'mensagem', 'origem'],
  LIMITE_TEXTO: 2000
};

function doPost(e) {
  return siteOrcamentoReceber_(e);
}

function siteOrcamentoReceber_(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const dados = siteOrcamentoLer_(e);
    if (!dados.nome || !dados.email) return siteOrcamentoResposta_({ ok: false, erro: 'Nome e e-mail são obrigatórios.' });
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(dados.email)) return siteOrcamentoResposta_({ ok: false, erro: 'E-mail inválido.' });

    const aba = siteOrcamentoAba_();
    const protocolo = 'ORC-' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyyMMdd-HHmmss');
    aba.appendRow([
      protocolo, new Date(), dados.nome, dados.empresa, dados.email, dados.telefone,
      dados.servico, dados.mensagem, dados.origem || 'site', 'Novo', 'Consentimento LGPD no formulário'
    ]);
    siteOrcamentoAvisar_(protocolo, dados);
    return siteOrcamentoResposta_({ ok: true, protocolo: protocolo });
  } catch (err) {
    console.error('SiteOrcamentos: ' + err);
    return siteOrcamentoResposta_({ ok: false, erro: 'Falha ao registrar o pedido.' });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function siteOrcamentoLer_(e) {
  let bruto = {};
  try {
    if (e && e.postData && e.postData.contents) bruto = JSON.parse(e.postData.contents);
    else if (e && e.parameter) bruto = e.parameter;
  } catch (_) {
    bruto = (e && e.parameter) || {};
  }
  const limpo = {};
  SITE_ORC.CAMPOS.forEach(function (c) {
    limpo[c] = String(bruto[c] || '').replace(/[\u0000-\u001F]/g, ' ').trim().slice(0, SITE_ORC.LIMITE_TEXTO);
  });
  // Evita fórmulas injetadas na planilha
  Object.keys(limpo).forEach(function (c) { if (/^[=+\-@]/.test(limpo[c])) limpo[c] = "'" + limpo[c]; });
  return limpo;
}

function siteOrcamentoAba_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SITE_PLANILHA_ID');
  let planilha;
  if (id) {
    planilha = SpreadsheetApp.openById(id);
  } else {
    planilha = SpreadsheetApp.create('NChaves – Pedidos do site');
    props.setProperty('SITE_PLANILHA_ID', planilha.getId());
  }
  let aba = planilha.getSheetByName(SITE_ORC.ABA);
  if (!aba) {
    aba = planilha.insertSheet(SITE_ORC.ABA);
    aba.appendRow(['Protocolo', 'Recebido em', 'Nome', 'Empresa', 'E-mail', 'Telefone', 'Serviço', 'Mensagem', 'Origem', 'Status', 'Base legal']);
    aba.setFrozenRows(1);
    aba.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#0E3B2A').setFontColor('#FFFFFF');
  }
  return aba;
}

function siteOrcamentoAvisar_(protocolo, d) {
  const para = PropertiesService.getScriptProperties().getProperty('SITE_EMAIL_AVISO') || SITE_ORC.EMAIL_PADRAO;
  const esc = function (s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const html =
    '<div style="font-family:Arial,sans-serif;font-size:14px;color:#12201A">' +
    '<h2 style="color:#04A752;margin:0 0 12px">Novo pedido de orçamento – ' + esc(protocolo) + '</h2>' +
    '<p><b>Nome:</b> ' + esc(d.nome) + '<br><b>Empresa:</b> ' + esc(d.empresa) +
    '<br><b>E-mail:</b> ' + esc(d.email) + '<br><b>Telefone:</b> ' + esc(d.telefone) +
    '<br><b>Serviço:</b> ' + esc(d.servico) + '</p>' +
    '<p><b>Mensagem:</b><br>' + esc(d.mensagem).replace(/\n/g, '<br>') + '</p>' +
    '<p style="color:#6D6E70;font-size:12px">Recebido pelo site da NChaves. Tratar conforme a Política de Privacidade (LGPD).</p></div>';
  MailApp.sendEmail({ to: para, subject: 'Site NChaves – pedido ' + protocolo, htmlBody: html, replyTo: d.email, name: 'Site NChaves' });
}

function siteOrcamentoResposta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Teste manual pelo editor: Executar > siteOrcamentoTeste */
function siteOrcamentoTeste() {
  const r = siteOrcamentoReceber_({ postData: { contents: JSON.stringify({ nome: 'Teste Axia', empresa: 'Axia', email: 'contato@axiasuporte.com.br', telefone: '(11) 93088-5099', servico: 'NTEP e FAP', mensagem: 'Teste do formulário do site.', origem: 'teste' }) } });
  console.log(r.getContent());
}
