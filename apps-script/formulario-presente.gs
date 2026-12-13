/**
 * Formulário do conto de presente (/atravesseasuaponte/presente)
 *
 * Este código roda no Google Apps Script, ligado à planilha do formulário.
 * Ele não faz parte do site: é guardado aqui só como cópia de segurança.
 *
 * O que ele faz a cada envio do formulário:
 *   1. Grava uma linha na planilha.
 *   2. Envia um e-mail para a pessoa com o conto "Afie o Seu Machado" em anexo
 *      (se não conseguir anexar, manda o link do Drive no texto do e-mail).
 *   3. Marca na coluna "E-mail enviado?" se deu certo ("Sim") ou não ("Erro").
 */

// ======= CONFIGURAÇÃO: só mexa aqui =======

// Cole entre as aspas o link do PDF no Google Drive.
var LINK_DO_CONTO = 'COLE O LINK AQUI';

// Nome da aba da planilha onde as respostas ficam. Deixe vazio para usar a primeira aba.
var NOME_DA_ABA = '';

// Só preencha se este código NÃO foi aberto pela planilha (Extensões > Apps Script).
// Nesse caso, cole aqui o código da planilha (o trecho entre /d/ e /edit no endereço dela).
var ID_DA_PLANILHA = '';

// ===========================================

var ASSUNTO = 'Seu conto de presente: Afie o Seu Machado';
var LINK_DO_LIVRO = 'https://ocaminholivros.com.br/atravesseasuaponte/';

// Colunas da planilha. Se a planilha já tiver cabeçalhos, o código procura cada
// coluna pelo nome (qualquer um da lista); a que não existir é criada no fim.
var COLUNAS = [
  { campo: 'data',     titulo: 'Data',                  nomes: ['data', 'data/hora', 'data e hora', 'carimbo de data/hora', 'timestamp', 'enviado em'] },
  { campo: 'nome',     titulo: 'Nome',                  nomes: ['nome'] },
  { campo: 'email',    titulo: 'E-mail',                nomes: ['e-mail', 'email'] },
  { campo: 'whatsapp', titulo: 'WhatsApp',              nomes: ['whatsapp', 'telefone', 'celular'] },
  { campo: 'livro',    titulo: 'Número do livro',       nomes: ['número do livro', 'numero do livro', 'livro', 'número', 'numero'] },
  { campo: 'aceite',   titulo: 'Aceite',                nomes: ['aceite', 'aceitou', 'concordou'] },
  { campo: 'enviado',  titulo: 'E-mail enviado?',       nomes: ['e-mail enviado?', 'email enviado?', 'e-mail enviado', 'email enviado'] }
];

function doGet() {
  return ContentService.createTextOutput('Formulário O Caminho: no ar.');
}

function doPost(e) {
  var p = (e && e.parameter) || {};

  // Proteção contra robôs: o campo-armadilha "site" fica invisível para pessoas.
  // Se vier preenchido, responde "ok" e não grava nem envia nada.
  if (p.site) return responder({ ok: true });

  var dados = {
    data: new Date(),
    nome: limpar(p.nome, 120),
    email: limpar(p.email, 160),
    whatsapp: limpar(p.whatsapp, 30),
    livro: limpar(p.livro, 20),
    aceite: p.aceite ? 'sim' : ''
  };

  // Mesmas regras do formulário do site: sem nome, e-mail válido, número do livro e aceite, não grava.
  if (!dados.nome || !emailValido(dados.email) || !dados.livro || !dados.aceite) {
    return responder({ ok: false, erro: 'dados incompletos' });
  }

  // 1. Grava a linha (com trava, para dois envios ao mesmo tempo não se atropelarem)
  var aba, mapa, linha;
  var trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    aba = pegarAba();
    mapa = mapearColunas(aba);
    var valores = [];
    for (var i = 0; i < mapa.total; i++) valores.push('');
    COLUNAS.forEach(function (c) {
      if (c.campo !== 'enviado') valores[mapa[c.campo]] = dados[c.campo];
    });
    valores[mapa.enviado] = 'Enviando...';
    aba.appendRow(valores);
    linha = aba.getLastRow();
    SpreadsheetApp.flush();
  } finally {
    trava.releaseLock();
  }

  // 2. Envia o e-mail; 3. marca o resultado
  var resultado;
  try {
    enviarConto(dados.nome, dados.email);
    resultado = 'Sim';
  } catch (erro) {
    console.error('Falha ao enviar e-mail para ' + dados.email + ': ' + erro);
    resultado = 'Erro';
  }
  aba.getRange(linha, mapa.enviado + 1).setValue(resultado);

  return responder({ ok: true, email: resultado });
}

function enviarConto(nome, email) {
  var primeiroNome = nome.split(/\s+/)[0];
  var anexo = null;
  try {
    anexo = DriveApp.getFileById(idDoArquivo(LINK_DO_CONTO)).getBlob();
    if (!/\.pdf$/i.test(anexo.getName())) anexo.setName('Afie o Seu Machado.pdf');
  } catch (erro) {
    console.warn('Não consegui anexar o PDF, vou mandar o link: ' + erro);
  }

  var ondeEsta = anexo
    ? 'Como prometido, o conto "Afie o Seu Machado" está em anexo neste e-mail.'
    : 'Como prometido, o conto "Afie o Seu Machado" está neste link: ' + LINK_DO_CONTO;
  var ondeEstaHtml = anexo
    ? 'Como prometido, o conto <strong>Afie o Seu Machado</strong> está em anexo neste e-mail.'
    : 'Como prometido, o conto <strong>Afie o Seu Machado</strong> está neste link: <a href="' +
      LINK_DO_CONTO + '">abrir o conto</a>.';

  var texto =
    'Olá, ' + primeiroNome + '!\n\n' +
    'Que bom que o bilhete chegou até você. ' + ondeEsta + '\n\n' +
    'Ele é um presente, de coração. Leia com calma, no seu tempo. Quem sabe esta pequena história seja o primeiro passo da sua travessia.\n\n' +
    'Se você gostar, vai gostar também do livro Atravesse a Sua Ponte, de onde ele nasceu: ' + LINK_DO_LIVRO + '\n\n' +
    'Um abraço,\nEri Isidoro';

  var html =
    '<div style="font-family:Georgia,serif;font-size:16px;line-height:1.6;color:#2b2622;max-width:560px">' +
    '<p>Olá, ' + escaparHtml(primeiroNome) + '!</p>' +
    '<p>Que bom que o bilhete chegou até você. ' + ondeEstaHtml + '</p>' +
    '<p>Ele é um presente, de coração. Leia com calma, no seu tempo. Quem sabe esta pequena história seja o primeiro passo da sua travessia.</p>' +
    '<p>Se você gostar, vai gostar também do livro <a href="' + LINK_DO_LIVRO + '">Atravesse a Sua Ponte</a>, de onde ele nasceu.</p>' +
    '<p>Um abraço,<br>Eri Isidoro</p>' +
    '</div>';

  var mensagem = { to: email, subject: ASSUNTO, body: texto, htmlBody: html, name: 'Eri Isidoro' };
  if (anexo) mensagem.attachments = [anexo];
  MailApp.sendEmail(mensagem);
}

// ----- auxiliares -----

function pegarAba() {
  var planilha = ID_DA_PLANILHA
    ? SpreadsheetApp.openById(ID_DA_PLANILHA)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!planilha) throw new Error('Planilha não encontrada: preencha ID_DA_PLANILHA.');
  var aba = NOME_DA_ABA ? planilha.getSheetByName(NOME_DA_ABA) : planilha.getSheets()[0];
  if (!aba) throw new Error('Aba "' + NOME_DA_ABA + '" não encontrada.');
  return aba;
}

// Descobre em que coluna fica cada campo; cria cabeçalhos que faltarem.
function mapearColunas(aba) {
  var ultimaColuna = aba.getLastColumn();
  var cabecalho = ultimaColuna ? aba.getRange(1, 1, 1, ultimaColuna).getValues()[0] : [];
  var normal = cabecalho.map(function (t) { return String(t).trim().toLowerCase(); });
  var mapa = {};
  COLUNAS.forEach(function (c) {
    var achou = -1;
    for (var i = 0; i < normal.length && achou < 0; i++) {
      if (c.nomes.indexOf(normal[i]) >= 0) achou = i;
    }
    if (achou < 0) {
      achou = cabecalho.length;
      cabecalho.push(c.titulo);
      normal.push(c.titulo.toLowerCase());
      aba.getRange(1, achou + 1).setValue(c.titulo);
    }
    mapa[c.campo] = achou;
  });
  mapa.total = cabecalho.length;
  return mapa;
}

function idDoArquivo(link) {
  var m = String(link).match(/\/d\/([\w-]{20,})/) || String(link).match(/[?&]id=([\w-]{20,})/);
  if (!m) throw new Error('Link do Drive inválido: ' + link);
  return m[1];
}

function limpar(valor, max) {
  var t = String(valor || '').trim().slice(0, max);
  // Evita que a planilha interprete o texto como fórmula
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function emailValido(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function escaparHtml(t) {
  return String(t).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Rode esta função uma vez pelo editor (botão "Executar") para o Google pedir as
// autorizações de planilha, Drive e e-mail. Ela não envia nada.
function autorizar() {
  pegarAba();
  try { DriveApp.getFileById(idDoArquivo(LINK_DO_CONTO)).getName(); } catch (e) { console.warn(String(e)); }
  console.log('E-mails que ainda podem ser enviados hoje: ' + MailApp.getRemainingDailyQuota());
}
