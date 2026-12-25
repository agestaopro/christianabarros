/**
 * E-mail diário — Christiana Barros · Licitações
 * Cole este código em Extensões > Apps Script da planilha "Base Licitações".
 * Depois rode UMA VEZ a função ativarEmailDiario (autorize quando pedir).
 * Para testar na hora, rode enviarResumoDiario.
 */

const FASES = ['Preparatória', 'Divulgação do edital', 'Propostas e lances', 'Julgamento', 'Habilitação', 'Recursal', 'Homologação'];

function ativarEmailDiario() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'enviarResumoDiario')
    .forEach(t => ScriptApp.deleteTrigger(t));
  const hora = String(config_().hora_email || '06:30').split(':');
  ScriptApp.newTrigger('enviarResumoDiario').timeBased()
    .everyDays(1).atHour(+hora[0] || 6).nearMinute(+hora[1] || 30).create();
  Logger.log('E-mail diário ativado.');
}

function enviarResumoDiario() {
  const cfg = config_();
  const para = cfg.email_resumo;
  if (!para) { Logger.log('Preencha email_resumo na aba Config.'); return; }

  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const fimSemana = somaDias_(hoje, 7);
  const atrasados = [], semana = [];

  // Prazos das fases (licitações em andamento)
  aba_('Licitacoes').forEach(l => {
    if (!l.id || l.resultado) return;
    for (let i = 0; i < 7; i++) {
      const k = ['f1_preparatoria', 'f2_edital', 'f3_propostas', 'f4_julgamento', 'f5_habilitacao', 'f6_recursal', 'f7_homologacao'][i];
      const d = data_(l[k], tz), ok = String(l['f' + (i + 1) + '_ok']).trim() === 'Sim';
      if (!d || ok) continue;
      const item = { data: d, txt: '<b>' + FASES[i] + '</b> · ' + (l.numero || '') + ' — ' + (l.orgao || ''), cli: l.cliente };
      if (d < hoje) atrasados.push(item); else if (d <= fimSemana) semana.push(item);
    }
  });

  // Certidões e balanço
  aba_('Certidoes').forEach(c => {
    const d = data_(c.validade, tz);
    if (!d) return;
    const item = { data: d, txt: '<b>Vence:</b> ' + (c.nome || c.tipo || 'Certidão'), cli: c.cliente };
    if (d < hoje) atrasados.push(Object.assign(item, { txt: '<b>Vencida:</b> ' + (c.nome || c.tipo || 'Certidão') }));
    else if (d <= somaDias_(hoje, 15)) semana.push(item);
  });

  // Compromissos da agenda
  aba_('Agenda').forEach(a => {
    const d = data_(a.data, tz);
    if (!d || d < hoje || d > fimSemana) return;
    semana.push({ data: d, txt: (a.hora ? (a.hora instanceof Date ? Utilities.formatDate(a.hora, tz, 'HH:mm') : String(a.hora)) + ' · ' : '') + '<b>' + (a.assunto || '') + '</b>' + (a.local ? ' — ' + a.local : ''), cli: a.cliente });
  });

  const ord = (a, b) => a.data < b.data ? -1 : a.data > b.data ? 1 : 0;
  atrasados.sort(ord); semana.sort(ord);
  if (!atrasados.length && !semana.length) return; // nada a avisar

  const br = d => d.slice(8, 10) + '/' + d.slice(5, 7);
  const lista = (itens, cor) => itens.map(x =>
    '<tr><td style="padding:6px 10px;color:' + cor + ';white-space:nowrap;vertical-align:top"><b>' + br(x.data) + (x.data === hoje ? ' (hoje)' : '') + '</b></td>' +
    '<td style="padding:6px 10px">' + x.txt + (x.cli ? '<br><span style="color:#888;font-size:12px">' + x.cli + '</span>' : '') + '</td></tr>').join('');

  let html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;max-width:620px">' +
    '<div style="border-bottom:2px solid #b8913d;padding-bottom:8px;margin-bottom:14px">' +
    '<span style="font-family:Georgia,serif;font-size:18px;color:#8a6a22">CHRISTIANA BARROS</span><br>' +
    '<span style="font-size:12px;color:#888">Resumo de licitações · ' + br(hoje) + '</span></div>';
  if (atrasados.length) html += '<h3 style="color:#c62828;margin:12px 0 4px">⚠ Atrasados (' + atrasados.length + ')</h3><table style="border-collapse:collapse;width:100%;background:#fdecea">' + lista(atrasados, '#c62828') + '</table>';
  if (semana.length) html += '<h3 style="color:#8a6a22;margin:18px 0 4px">Próximos 7 dias (' + semana.length + ')</h3><table style="border-collapse:collapse;width:100%;background:#f6efe0">' + lista(semana, '#8a6a22') + '</table>';
  if (cfg.link_painel) html += '<p style="margin-top:18px"><a href="' + cfg.link_painel + '" style="color:#8a6a22">Abrir o painel</a></p>';
  html += '</div>';

  MailApp.sendEmail({
    to: para,
    subject: 'Licitações · ' + br(hoje) + (atrasados.length ? ' · ' + atrasados.length + ' atrasado(s)' : '') + ' · ' + semana.length + ' na semana',
    htmlBody: html,
    name: 'Christiana Barros · Licitações'
  });
  Logger.log('E-mail enviado para ' + para);
}

// ---------- apoio ----------
function aba_(nome) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues(), cab = v.shift().map(String);
  return v.map(r => Object.fromEntries(cab.map((c, i) => [c.trim(), r[i]])));
}
function config_() {
  const o = {};
  aba_('Config').forEach(r => { const k = Object.values(r); if (k[0]) o[String(k[0]).trim()] = k[1]; });
  return o;
}
function data_(v, tz) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  return m ? m[3] + '-' + m[2] + '-' + m[1] : '';
}
function somaDias_(iso, n) {
  const d = new Date(iso + 'T12:00:00'); d.setDate(d.getDate() + n);
  return Utilities.formatDate(d, 'GMT', 'yyyy-MM-dd');
}
