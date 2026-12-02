/**
 * Mesa Potência SAJ — Recebedor da etapa final de seleção
 * Cole este código em Extensões → Apps Script da planilha de respostas
 * e publique como App da Web (Executar como: Eu · Acesso: Qualquer pessoa).
 */

var ABA = 'Respostas';

var CAMPOS = [
  ['recebido',    'Data e hora'],
  ['triagem',     'Triagem automática'],
  ['nome',        'Nome'],
  ['whatsapp',    'WhatsApp'],
  ['empresa',     'Empresa / Instagram'],
  ['negocio',     'O que faz e tempo de mercado'],
  ['equipe',      'Pessoas no time'],
  ['faturamento', 'Faturamento mensal'],
  ['lucro',       'Sobra por mês (lucro)'],
  ['desafio',     'Maior desafio (palavras da pessoa)'],
  ['mentoria',    'Investiria em mentoria em 2027'],
  ['jaFez',       'Já fez mentoria/consultoria'],
  ['agenda',      'Reserva a manhã de 04/12'],
  ['lgpd',        'Consentimento LGPD'],
  ['origem',      'Origem do link'],
  ['ligou',       'Liguei? (SDR)'],
  ['confirmou',   'Confirmou presença? (SDR)'],
  ['obs',         'Observações (SDR)']
];

var CORES = {
  'Ligar para confirmar': '#DDF0DD',
  'Exceção (Kleison decide)': '#FFF1CC',
  'BPE 2027': '#EEEEEE',
  'BPE 2027 (sem agenda)': '#EEEEEE'
};

/** Regra combinada com o time: o que paga a parcela do Club (12x R$ 5 mil) é o lucro. */
function triagem(d) {
  if (d.agenda === 'Não') return 'BPE 2027 (sem agenda)';
  if (d.mentoria === 'Não') return 'BPE 2027';
  if (d.lucro === 'Até R$ 10 mil') return 'BPE 2027';
  if (d.faturamento === 'Até R$ 50 mil') return 'BPE 2027';
  if (d.lucro === 'De R$ 10 a 20 mil' || d.faturamento === 'De R$ 50 a 100 mil') return 'Exceção (Kleison decide)';
  return 'Ligar para confirmar';
}

function aba_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    var titulos = CAMPOS.map(function (c) { return c[1]; });
    sh.getRange(1, 1, 1, titulos.length).setValues([titulos])
      .setBackground('#0B1530').setFontColor('#FFFFFF').setFontWeight('bold').setWrap(true);
    sh.getRange(1, 2).setBackground('#C9A24A').setFontColor('#0B1530');
    sh.getRange(1, 16, 1, 3).setBackground('#C9A24A').setFontColor('#0B1530');
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 42);
    sh.getRange('D:D').setNumberFormat('@'); // telefone como texto
    sh.setColumnWidth(2, 170); sh.setColumnWidth(6, 240); sh.setColumnWidth(10, 280); sh.setColumnWidth(18, 260);
  }
  return sh;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var d = JSON.parse(e.postData.contents || '{}');
    if (!d.nome || !d.whatsapp) return json_({ ok: false, erro: 'campos obrigatórios' });
    d.recebido = new Date();
    d.triagem = triagem(d);
    d.lgpd = d.lgpd ? 'Sim' : 'Não';
    var linha = CAMPOS.map(function (c) { return d[c[0]] == null ? '' : String(d[c[0]]); });
    linha[0] = d.recebido;
    var sh = aba_();
    sh.appendRow(linha);
    var r = sh.getLastRow();
    sh.getRange(r, 2).setBackground(CORES[d.triagem] || '#FFFFFF').setFontWeight('bold');
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, servico: 'Mesa Potência SAJ — seleção' });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
