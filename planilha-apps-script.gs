/**
 * Amigo Secreto da Família Chiarello Schnoor — planilha de controle
 *
 * Aba "Revelações": quem já abriu o link e viu quem tirou.
 * Aba "Sorteios": cada sorteio feito. A coluna "Pacote" guarda os links
 * e a auditoria, criptografados com a senha do organizador.
 *
 * Instalação: Extensões > Apps Script, cole este código, salve e
 * Implantar > Nova implantação > App da Web
 *   Executar como: Eu
 *   Quem pode acessar: Qualquer pessoa
 */

var ABA_REVELACOES = 'Revelações';
var ABA_SORTEIOS = 'Sorteios';
var ABA_DESEJOS = 'Desejos';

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
    } else if (d.tipo === 'desejo') {
      var sh = aba_(ABA_DESEJOS, ['Data/hora', 'Sorteio', 'Participante', 'Lista de desejos']);
      var sid = limpa_(d.sorteio, 20), nome = limpa_(d.nome, 80), texto = limpa_(d.texto, 500);
      var achou = 0;
      if (sh.getLastRow() > 1) {
        var vals = sh.getRange(2, 2, sh.getLastRow() - 1, 2).getValues();
        for (var i = 0; i < vals.length; i++) {
          if (String(vals[i][0]) === sid && String(vals[i][1]) === nome) { achou = i + 2; break; }
        }
      }
      if (achou) sh.getRange(achou, 1, 1, 4).setValues([[new Date(), sid, nome, texto]]);
      else sh.appendRow([new Date(), sid, nome, texto]);
    } else if (d.tipo === 'sorteio') {
      aba_(ABA_SORTEIOS, ['Data/hora', 'Sorteio', 'Participantes', 'Pacote (criptografado)', 'ts'])
        .appendRow([new Date(), limpa_(d.sorteio, 20), limpa_(d.participantes, 5000), limpa_(d.pacote, 49000), Number(d.ts) || 0]);
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var id = String((e.parameter && e.parameter.sorteio) || '');
  var out = { sorteio: id, revelacoes: [], ultimo: null };
  var ss = SpreadsheetApp.getActive();

  var para = String((e.parameter && e.parameter.para) || '');
  if (para) {
    var w = ss.getSheetByName(ABA_DESEJOS), desejo = '';
    if (w && w.getLastRow() > 1) {
      w.getRange(2, 2, w.getLastRow() - 1, 3).getValues().forEach(function (row) {
        if (String(row[0]) === id && String(row[1]) === para) desejo = String(row[2]);
      });
    }
    return ContentService.createTextOutput(JSON.stringify({ desejo: desejo }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var s = ss.getSheetByName(ABA_SORTEIOS);
  if (s && s.getLastRow() > 1) {
    s.getRange(2, 1, s.getLastRow() - 1, 5).getValues().forEach(function (row) {
      var ts = Number(row[4]) || 0;
      if (!out.ultimo || ts > out.ultimo.ts) {
        out.ultimo = { sorteio: String(row[1]), ts: ts, pacote: String(row[3]) };
      }
    });
  }
  var r = ss.getSheetByName(ABA_REVELACOES);
  if (id && r && r.getLastRow() > 1) {
    r.getRange(2, 1, r.getLastRow() - 1, 4).getValues().forEach(function (row) {
      if (String(row[1]) === id) out.revelacoes.push({ quando: row[0], nome: row[2], acao: row[3] });
    });
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
