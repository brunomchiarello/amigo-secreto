/**
 * Amigo Secreto da Família Chiarello Schnoor — planilha de controle
 *
 * Registra quem já revelou o amigo secreto e guarda o registro de
 * auditoria do sorteio (criptografado com a senha do organizador).
 *
 * Instalação: Extensões > Apps Script, cole este código, salve e
 * Implantar > Nova implantação > App da Web
 *   Executar como: Eu
 *   Quem pode acessar: Qualquer pessoa
 */

var ABA_REVELACOES = 'Revelações';
var ABA_SORTEIOS = 'Sorteios';

function aba_(nome, cabecalho) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(cabecalho);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cabecalho.length).setFontWeight('bold');
  }
  return sh;
}

function limpa_(v, max) {
  return String(v == null ? '' : v).slice(0, max || 200);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.tipo === 'revelou') {
      aba_(ABA_REVELACOES, ['Data/hora', 'Sorteio', 'Participante', 'Ação'])
        .appendRow([new Date(), limpa_(d.sorteio, 20), limpa_(d.nome, 80), limpa_(d.acao, 30)]);
    } else if (d.tipo === 'sorteio') {
      aba_(ABA_SORTEIOS, ['Data/hora', 'Sorteio', 'Participantes', 'Auditoria (criptografada)'])
        .appendRow([new Date(), limpa_(d.sorteio, 20), limpa_(d.participantes, 5000), limpa_(d.auditoria, 45000)]);
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var id = String((e.parameter && e.parameter.sorteio) || '');
  var out = { revelacoes: [], auditoria: null };
  var ss = SpreadsheetApp.getActive();

  var r = ss.getSheetByName(ABA_REVELACOES);
  if (r && r.getLastRow() > 1) {
    r.getRange(2, 1, r.getLastRow() - 1, 4).getValues().forEach(function (row) {
      if (String(row[1]) === id) out.revelacoes.push({ quando: row[0], nome: row[2], acao: row[3] });
    });
  }
  var s = ss.getSheetByName(ABA_SORTEIOS);
  if (s && s.getLastRow() > 1) {
    s.getRange(2, 1, s.getLastRow() - 1, 4).getValues().forEach(function (row) {
      if (String(row[1]) === id) out.auditoria = row[3];
    });
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
