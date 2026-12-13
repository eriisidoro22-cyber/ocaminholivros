/**
 * Recebe os dados do formulário "Receba o seu conto de presente"
 * (/atravesseasuaponte/presente), grava uma linha por resposta na planilha
 * e envia o conto "Afie o Seu Machado" por e-mail para a pessoa.
 *
 * Este código roda no Google Apps Script, ligado à planilha.
 * A cópia no GitHub fica sem o link do conto, porque o repositório é público.
 */

// Cole entre as aspas o link do PDF no Google Drive.
var LINK_DO_CONTO = 'COLE O LINK AQUI';

var NOME_DA_ABA = 'Respostas';
var CABECALHO = ['Data/hora', 'Nome', 'E-mail', 'WhatsApp', 'Número do livro', 'E-mail enviado?'];
var COLUNA_ENVIADO = 6; // posição de "E-mail enviado?" no cabeçalho acima

var ASSUNTO = 'Seu conto de presente: Afie o Seu Machado';
var LINK_DO_LIVRO = 'https://ocaminholivros.com.br/atravesseasuaponte/';

function doPost(e) {
  var p = (e && e.parameter) ? e.parameter : {};

  // Proteção contra robôs: o campo-armadilha "site" é invisível para pessoas.
  // Se vier preenchido, responde "ok" e não grava nem envia nada.
  if (p.site) return resposta({ ok: true });

  // Validação básica (o site já valida, aqui é uma segunda barreira)
  var nome = limpar(p.nome);
  var email = limpar(p.email);
  var whatsapp = limpar(p.whatsapp);
  var livro = limpar(p.livro);
  if (!nome || !email || !livro || p.aceite !== 'sim' ||
      !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) {
    return resposta({ ok: false, erro: 'dados_invalidos' });
  }

  // 1. Grava a linha (com trava, para não misturar linhas se duas pessoas enviarem juntas)
  var aba, linha;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    var planilha = SpreadsheetApp.getActiveSpreadsheet();
    aba = planilha.getSheetByName(NOME_DA_ABA) || planilha.insertSheet(NOME_DA_ABA);
    if (aba.getLastRow() === 0) {
      aba.appendRow(CABECALHO);
      aba.setFrozenRows(1);
    }
    // Planilha que já existia antes do envio de e-mail: cria o título da coluna nova
    if (aba.getRange(1, COLUNA_ENVIADO).getValue() === '') {
      aba.getRange(1, COLUNA_ENVIADO).setValue(CABECALHO[COLUNA_ENVIADO - 1]);
    }
    aba.getRange(1, 1, 1, CABECALHO.length).setFontWeight('bold');

    // Data e hora no fuso da própria planilha, como texto
    var agora = Utilities.formatDate(new Date(), planilha.getSpreadsheetTimeZone(), 'dd/MM/yyyy HH:mm:ss');
    aba.appendRow([agora, nome, email, whatsapp, livro, 'Enviando...']);
    linha = aba.getLastRow();
    SpreadsheetApp.flush();
  } catch (erro) {
    return resposta({ ok: false, erro: String(erro) });
  } finally {
    lock.releaseLock();
  }

  // 2. Envia o e-mail e 3. marca o resultado na coluna "E-mail enviado?"
  var enviado;
  try {
    enviarConto(nome, email);
    enviado = 'Sim';
  } catch (erro) {
    console.error('Falha ao enviar e-mail para ' + email + ': ' + erro);
    enviado = 'Erro: ' + String((erro && erro.message) || erro).substring(0, 300);
  }
  aba.getRange(linha, COLUNA_ENVIADO).setValue(enviado);

  return resposta({ ok: true, email: enviado });
}

// Abrir o endereço no navegador mostra esta mensagem (serve para conferir que está no ar)
function doGet() {
  return ContentService.createTextOutput('Formulário O Caminho: no ar.');
}

// Monta e envia o e-mail. Tenta anexar o PDF; se não conseguir, manda o link do Drive.
function enviarConto(nome, email) {
  var primeiroNome = nome.replace(/^'/, '').split(/\s+/)[0];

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

// Pega o código do arquivo dentro do link do Drive
function idDoArquivo(link) {
  var m = String(link).match(/\/d\/([\w-]{20,})/) || String(link).match(/[?&]id=([\w-]{20,})/);
  if (!m) throw new Error('Link do Drive inválido: ' + link);
  return m[1];
}

// Corta espaços, limita o tamanho e impede que um texto começando com = + - @ vire fórmula na planilha
function limpar(valor) {
  var t = String(valor || '').trim().substring(0, 200);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

function escaparHtml(t) {
  return String(t).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

function resposta(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}

// Rode esta função uma vez pelo editor (botão "Executar") para o Google pedir as
// autorizações de planilha, Drive e e-mail. Ela não envia nada.
function autorizar() {
  SpreadsheetApp.getActiveSpreadsheet().getName();
  try {
    console.log('PDF encontrado: ' + DriveApp.getFileById(idDoArquivo(LINK_DO_CONTO)).getName());
  } catch (e) {
    console.warn('Não achei o PDF pelo link (o e-mail vai mandar o link no lugar do anexo): ' + e);
  }
  console.log('E-mails que ainda podem ser enviados hoje: ' + MailApp.getRemainingDailyQuota());
}
