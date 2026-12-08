/**
 * MAPU · Atividades — sistema de inscrições (independente).
 *
 * Planilha Google + Apps Script. O MAPU administra tudo pela planilha:
 *   CONFIG, ATIVIDADES (catálogo), SAIDAS (datas livres), RESERVAS, PARTICIPANTES.
 * Nada aqui depende de datas fixas nem de um coordenador específico.
 *
 * Passo a passo no README.md.
 */

const SHEETS = { cfg: 'CONFIG', act: 'ATIVIDADES', dep: 'SAIDAS', ord: 'RESERVAS', par: 'PARTICIPANTES' };
const ROWS_FORMULA = 500;

// ───────────────────────── páginas / API ─────────────────────────
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('MAPU · Atividades')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function ss_() { return SpreadsheetApp.getActive(); }
function sh_(n) { return ss_().getSheetByName(n); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }
function ymd_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function clp_(v) { return 'CLP ' + Math.round(v).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function yes_(v) { return /^(sim|yes|s|y|true)$/i.test(String(v).trim()); }

function cfg_(key) {
  const ws = sh_(SHEETS.cfg); if (!ws) return '';
  const rows = ws.getRange(1, 1, Math.max(ws.getLastRow(), 1), 2).getValues();
  for (const r of rows) if (String(r[0]).trim() === key) return r[1];
  return '';
}

function activities_() {
  const ws = sh_(SHEETS.act); if (ws.getLastRow() < 2) return [];
  return ws.getRange(2, 1, ws.getLastRow() - 1, 17).getValues().filter(r => r[0]).map(r => ({
    id: String(r[0]).trim(), cat: r[1],
    name: { pt: r[2], en: r[3] || r[2] }, desc: { pt: r[4], en: r[5] || r[4] },
    dur: r[6], diff: Number(r[7]) || 0, minAge: Number(r[8]) || 0, maxKg: r[9] === '' ? 0 : Number(r[9]),
    price: Number(r[10]) || 0,
    inc: { pt: r[11], en: r[12] || r[11] }, req: { pt: r[13], en: r[14] || r[13] }, meet: { pt: r[15], en: r[16] || r[15] }
  }));
}

// coluna R (18) = "Ativa" — lida à parte para manter a leitura simples
function activeMap_() {
  const ws = sh_(SHEETS.act); const m = {};
  if (ws.getLastRow() < 2) return m;
  ws.getRange(2, 1, ws.getLastRow() - 1, 18).getValues().forEach(r => { if (r[0]) m[String(r[0]).trim()] = yes_(r[17]); });
  return m;
}

function bookedMap_() {
  const ws = sh_(SHEETS.par), m = {};
  if (ws.getLastRow() < 2) return m;
  ws.getRange(2, 1, ws.getLastRow() - 1, 7).getValues().forEach(r => {
    if (r[0] && String(r[6]).trim() !== 'Cancelado') m[r[4]] = (m[r[4]] || 0) + 1;
  });
  return m;
}

function departures_() {
  const ws = sh_(SHEETS.dep); if (ws.getLastRow() < 2) return [];
  const booked = bookedMap_();
  const today = ymd_(new Date());
  const out = [];
  ws.getRange(2, 2, ws.getLastRow() - 1, 8).getValues().forEach(r => {
    // B data, C atividade, D horário, E vagas, F aberta
    if (!(r[0] instanceof Date) || !r[1]) return;
    const day = ymd_(r[0]), act = String(r[1]).trim();
    const time = r[2] instanceof Date ? Utilities.formatDate(r[2], tz_(), 'HH:mm') : String(r[2] || '');
    const id = act + '-' + day.replace(/-/g, '') + (time ? '-' + time.slice(0, 5).replace(':', '') : '');
    const cap = Number(r[3]) || 0;
    out.push({ id, act, day, time, cap, open: yes_(r[4]), free: Math.max(0, cap - (booked[id] || 0)), past: day < today });
  });
  return out;
}

/** Tudo o que a página precisa ao abrir. */
function getCatalog() {
  const act = activities_(), on = activeMap_();
  const deps = departures_().filter(d => d.open && !d.past);
  const list = act.filter(a => on[a.id]).map(a => ({
    id: a.id, cat: a.cat, name: a.name, desc: a.desc, dur: a.dur, diff: a.diff, minAge: a.minAge, maxKg: a.maxKg,
    price: a.price, inc: a.inc, req: a.req, meet: a.meet,
    deps: deps.filter(d => d.act === a.id).sort((x, y) => (x.day + x.time).localeCompare(y.day + y.time))
  })).filter(a => a.deps.length);
  return {
    open: !/^(não|nao|no)$/i.test(String(cfg_('Inscrições abertas')).trim()),
    contact: { email: cfg_('E-mail MAPU'), whatsapp: cfg_('WhatsApp MAPU') },
    place: cfg_('Destino'),
    pay: { pt: cfg_('Instruções de pagamento (PT)'), en: cfg_('Instruções de pagamento (EN)') },
    policy: { pt: cfg_('Política de reserva (PT)'), en: cfg_('Política de reserva (EN)') },
    payLinks: payLinks_(),
    activities: list
  };
}

function payLinks_() {
  return [['Mercado Pago', cfg_('Link de pagamento (Mercado Pago)')], ['PayPal', cfg_('Link de pagamento (PayPal)')]]
    .filter(x => /^https?:\/\//.test(String(x[1]))).map(x => ({ label: x[0], url: String(x[1]) }));
}

// ───────────────────────── reserva ─────────────────────────
function ageOn_(dob, ref) {
  let a = ref.getFullYear() - dob.getFullYear();
  const m = ref.getMonth() - dob.getMonth();
  if (m < 0 || (m === 0 && ref.getDate() < dob.getDate())) a--;
  return a;
}
function parseDate_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}
function firstEmptyRows_(ws, count) {
  const n = Math.max(ws.getLastRow(), 1);
  const ids = ws.getRange(1, 1, n, 1).getValues();
  let last = 1; ids.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
  const out = []; for (let i = 0; i < count; i++) out.push(last + 1 + i);
  return out;
}

/** payload: {lang, lead:{name,email,whatsapp,lodge}, people:[{name,dob,kg}], picks:[{p, dep}], accepted} */
function submitBooking(payload) {
  const lang = payload && payload.lang === 'en' ? 'en' : 'pt';
  const T = (pt, en) => (lang === 'pt' ? pt : en);
  const fail = msg => ({ ok: false, msg });
  try {
    if (/^(não|nao|no)$/i.test(String(cfg_('Inscrições abertas')).trim())) return fail(T('As inscrições estão encerradas.', 'Bookings are closed.'));
    const lead = payload.lead || {};
    if (!lead.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(lead.email || '') || !lead.whatsapp)
      return fail(T('Preencha nome, e-mail válido e WhatsApp.', 'Please fill in name, a valid email and WhatsApp.'));
    if (!payload.accepted) return fail(T('Aceite a política de reserva.', 'Please accept the booking policy.'));
    const people = payload.people || [], picks = payload.picks || [];
    if (!people.length || !picks.length) return fail(T('Escolha pelo menos uma atividade.', 'Choose at least one activity.'));

    const lock = LockService.getScriptLock(); lock.waitLock(30000);
    try {
      const acts = {}; activities_().forEach(a => (acts[a.id] = a));
      const on = activeMap_();
      const deps = {}; departures_().forEach(d => (deps[d.id] = d));
      const need = {}, perDay = {}, lines = [];
      for (const k of picks) {
        const d = deps[k.dep], p = people[k.p], a = d && acts[d.act];
        if (!d || !p || !a || !on[a.id]) return fail(T('Seleção inválida. Recarregue a página.', 'Invalid selection. Please reload the page.'));
        if (!d.open || d.past) return fail(T(`${a.name.pt} (${d.day}) não está disponível.`, `${a.name.en} (${d.day}) is not available.`));
        const dob = parseDate_(p.dob), dayDate = parseDate_(d.day);
        if (!p.name || !dob) return fail(T('Nome e data de nascimento são obrigatórios para todos.', 'Name and date of birth are required for everyone.'));
        if (a.minAge && ageOn_(dob, dayDate) < a.minAge) return fail(T(`${p.name} não tem a idade mínima para ${a.name.pt}.`, `${p.name} is under the minimum age for ${a.name.en}.`));
        if (a.maxKg && !(Number(p.kg) > 0 && Number(p.kg) <= a.maxKg)) return fail(T(`${a.name.pt}: peso de ${p.name} deve ser informado (máx. ${a.maxKg} kg).`, `${a.name.en}: weight up to ${a.maxKg} kg is required for ${p.name}.`));
        const dk = k.p + '|' + d.day;
        if (perDay[dk]) return fail(T(`${p.name} tem duas atividades no mesmo dia.`, `${p.name} has two activities on the same day.`));
        perDay[dk] = 1;
        need[d.id] = (need[d.id] || 0) + 1;
        lines.push({ person: p.name, dob, kg: p.kg || '', dep: d, act: a });
      }
      for (const id in need) if (need[id] > deps[id].free)
        return fail(T(`Restam só ${deps[id].free} vaga(s) em ${acts[deps[id].act].name.pt} (${deps[id].day}).`, `Only ${deps[id].free} spot(s) left for ${acts[deps[id].act].name.en} (${deps[id].day}).`));

      const wo = sh_(SHEETS.ord), wp = sh_(SHEETS.par);
      const prefix = String(cfg_('Prefixo das reservas') || 'MAPU');
      let max = 0;
      wo.getRange(1, 1, Math.max(wo.getLastRow(), 1), 1).getValues().forEach(r => {
        const m = new RegExp('^' + prefix + '-(\\d+)$').exec(String(r[0])); if (m) max = Math.max(max, Number(m[1]));
      });
      const id = prefix + '-' + String(max + 1).padStart(3, '0');
      const now = new Date();
      const total = lines.reduce((s, l) => s + l.act.price, 0);
      const orow = firstEmptyRows_(wo, 1)[0], prows = firstEmptyRows_(wp, lines.length);
      wo.getRange(orow, 1, 1, 10).setValues([[id, now, lead.name, lead.email, lead.whatsapp, lang.toUpperCase(), String(lead.lodge || '').slice(0, 80), total, 'Pendente', '']]);
      lines.forEach((l, i) => wp.getRange(prows[i], 1, 1, 8).setValues([[id, l.person, l.dob, l.kg, l.dep.id, l.act.price, 'Confirmado', '']]));
      SpreadsheetApp.flush();
      try { sendReceived_(id, lang, lead, lines, total); } catch (e) { console.error(e); }
      return { ok: true, id, total };
    } finally { lock.releaseLock(); }
  } catch (err) {
    console.error(err);
    return { ok: false, msg: T('Erro no servidor. Tente de novo ou fale com o MAPU.', 'Server error. Please try again or contact MAPU.') };
  }
}

// ───────────────────────── e-mails ─────────────────────────
function dayLabel_(ymd, lang) {
  const d = Number(ymd.slice(8, 10)), m = Number(ymd.slice(5, 7)), y = ymd.slice(0, 4);
  return lang === 'en' ? ['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][m] + ' ' + d + ', ' + y : d + '/' + m + '/' + y;
}
function contactLine_() { return 'MAPU · ' + esc_(cfg_('E-mail MAPU')) + ' · ' + esc_(cfg_('WhatsApp MAPU')); }

function table_(lines, lang, total) {
  const T = (pt, en) => (lang === 'pt' ? pt : en);
  const rows = lines.map(l => `<tr><td>${dayLabel_(l.dep.day, lang)}${l.dep.time ? ' · ' + esc_(l.dep.time) : ''}</td><td>${esc_(l.act.name[lang])}</td><td>${esc_(l.person)}</td><td style="text-align:right">${clp_(l.act.price)}</td></tr>`).join('');
  return `<table cellpadding="6" style="border-collapse:collapse;width:100%;font-size:14px" border="0">
    <tr style="background:#16211b;color:#fff"><th align="left">${T('Data', 'Date')}</th><th align="left">${T('Atividade', 'Activity')}</th><th align="left">${T('Participante', 'Participant')}</th><th align="right">${T('Preço', 'Price')}</th></tr>
    ${rows}<tr><td colspan="3"><b>Total</b></td><td style="text-align:right"><b>${clp_(total)}</b></td></tr></table>`;
}

function sendReceived_(id, lang, lead, lines, total) {
  const T = (pt, en) => (lang === 'pt' ? pt : en);
  const mapu = cfg_('E-mail MAPU');
  const html = `<div style="font-family:Helvetica,Arial,sans-serif;color:#16211b;max-width:620px">
    <p style="color:#c4692b;font-weight:bold;letter-spacing:2px;font-size:12px">MAPU · ${T('ATIVIDADES', 'ACTIVITIES')}</p>
    <h2>${T('Reserva recebida', 'Booking received')} · ${id}</h2>
    <p>${T('Olá', 'Hi')} ${esc_(lead.name)},<br>${T('recebemos sua reserva. As vagas ficam seguradas enquanto o pagamento está pendente.', 'we received your booking. Your spots are held while payment is pending.')}</p>
    ${lead.lodge ? `<p style="font-size:14px">${T('Hospedagem', 'Staying at')}: <b>${esc_(lead.lodge)}</b></p>` : ''}
    ${table_(lines, lang, total)}
    <p><b>${T('Pagamento', 'Payment')}:</b> ${esc_(cfg_(T('Instruções de pagamento (PT)', 'Instruções de pagamento (EN)')))}</p>
    <p>${payLinks_().map(l => `<a href="${esc_(l.url)}" style="display:inline-block;background:#c4692b;color:#fff;text-decoration:none;font-weight:bold;padding:10px 18px;border-radius:20px;margin:0 8px 8px 0">${T('Pagar com', 'Pay with')} ${esc_(l.label)} · ${clp_(total)}</a>`).join('')}</p>
    <p style="font-size:13px">${T('Na descrição do pagamento, escreva o número da reserva', 'In the payment description, write your booking number')}: <b>${id}</b></p>
    <p style="font-size:13px;color:#555">${esc_(cfg_(T('Política de reserva (PT)', 'Política de reserva (EN)')))}</p>
    <p style="font-size:13px">${contactLine_()}</p></div>`;
  MailApp.sendEmail({ to: lead.email, replyTo: mapu, name: 'MAPU Atividades', subject: T('Reserva recebida', 'Booking received') + ' · ' + id, htmlBody: html });
  if (mapu) MailApp.sendEmail({ to: mapu, replyTo: lead.email, name: 'MAPU Atividades (site)', subject: `Nova reserva ${id} · ${lead.name} · ${clp_(total)}`,
    htmlBody: `<p>${esc_(lead.name)} · ${esc_(lead.email)} · WhatsApp ${esc_(lead.whatsapp)} · ${esc_(lead.lodge || '')}</p>` + html });
}

// ───────────────────────── administração (menu da planilha) ─────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('MAPU Atividades')
    .addItem('1ª vez: configurar planilha', 'setup')
    .addSeparator()
    .addItem('Adicionar saídas (datas) a uma atividade…', 'addDeparturesPrompt')
    .addItem('Confirmar pagamento e enviar confirmação…', 'confirmPaymentPrompt')
    .addToUi();
}

function addDeparturesPrompt() {
  const ui = SpreadsheetApp.getUi();
  const ids = activities_().map(a => a.id).join(', ');
  const a = ui.prompt('Código da atividade', 'Códigos: ' + ids, ui.ButtonSet.OK_CANCEL); if (a.getSelectedButton() !== ui.Button.OK) return;
  const d = ui.prompt('Datas (AAAA-MM-DD, separadas por vírgula)', 'Ex.: 2027-01-05, 2027-01-06', ui.ButtonSet.OK_CANCEL); if (d.getSelectedButton() !== ui.Button.OK) return;
  const t = ui.prompt('Horário (ex.: 09:00–13:00)', '', ui.ButtonSet.OK_CANCEL); if (t.getSelectedButton() !== ui.Button.OK) return;
  const v = ui.prompt('Vagas por saída', '', ui.ButtonSet.OK_CANCEL); if (v.getSelectedButton() !== ui.Button.OK) return;
  const act = a.getResponseText().trim().toUpperCase();
  if (!activities_().some(x => x.id === act)) { ui.alert('Código de atividade não encontrado: ' + act); return; }
  const dates = d.getResponseText().split(',').map(s => parseDate_(s.trim())).filter(Boolean);
  if (!dates.length) { ui.alert('Nenhuma data válida.'); return; }
  const ws = sh_(SHEETS.dep);
  const n = Math.max(ws.getLastRow(), 1);
  const col = ws.getRange(1, 2, n, 1).getValues(); let last = 1; col.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
  dates.forEach((dt, i) => ws.getRange(last + 1 + i, 2, 1, 5).setValues([[dt, act, t.getResponseText().trim(), Number(v.getResponseText()) || 0, 'Sim']]));
  ui.alert(dates.length + ' saída(s) adicionada(s).');
}

function confirmPaymentPrompt() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Número da reserva (ex.: MAPU-001)', '', ui.ButtonSet.OK_CANCEL); if (r.getSelectedButton() !== ui.Button.OK) return;
  const id = r.getResponseText().trim();
  const wo = sh_(SHEETS.ord), wp = sh_(SHEETS.par);
  const orders = wo.getRange(1, 1, Math.max(wo.getLastRow(), 1), 10).getValues();
  const oi = orders.findIndex(o => String(o[0]) === id);
  if (oi < 1) { ui.alert('Reserva não encontrada: ' + id); return; }
  const o = orders[oi], lang = String(o[5]).toLowerCase() === 'en' ? 'en' : 'pt';
  const acts = {}; activities_().forEach(a => (acts[a.id] = a));
  const deps = {}; departures_().forEach(d => (deps[d.id] = d));
  const lines = wp.getRange(1, 1, Math.max(wp.getLastRow(), 1), 8).getValues()
    .filter(p => String(p[0]) === id && String(p[6]) !== 'Cancelado' && deps[p[4]])
    .map(p => ({ person: p[1], dep: deps[p[4]], act: acts[deps[p[4]].act] }));
  const T = (pt, en) => (lang === 'pt' ? pt : en);
  const html = `<div style="font-family:Helvetica,Arial,sans-serif;color:#16211b;max-width:620px">
    <p style="color:#c4692b;font-weight:bold;letter-spacing:2px;font-size:12px">MAPU · ${T('ATIVIDADES', 'ACTIVITIES')}</p>
    <h2>${T('Pagamento confirmado', 'Payment confirmed')} · ${id}</h2>
    <p>${T('Olá', 'Hi')} ${esc_(o[2])},<br>${T('seu pagamento foi confirmado. Apresente este e-mail (no celular) no ponto de encontro de cada atividade.', 'your payment is confirmed. Please show this email (on your phone is fine) at each activity meeting point.')}</p>
    ${table_(lines, lang, lines.reduce((s, l) => s + l.act.price, 0))}
    ${lines.map(l => `<p style="font-size:13px"><b>${esc_(l.act.name[lang])}</b> — ${T('Ponto de encontro', 'Meeting point')}: ${esc_(l.act.meet[lang])}<br>${T('O que levar', 'What to bring')}: ${esc_(l.act.req[lang])}</p>`).join('')}
    <p style="font-size:13px">${contactLine_()}</p></div>`;
  MailApp.sendEmail({ to: o[3], replyTo: cfg_('E-mail MAPU'), name: 'MAPU Atividades', subject: T('Pagamento confirmado', 'Payment confirmed') + ' · ' + id, htmlBody: html });
  wo.getRange(oi + 1, 9).setValue('Pago');
  ui.alert('Confirmação enviada para ' + o[3] + ' e reserva marcada como Pago.');
}

// ───────────────────────── configuração inicial ─────────────────────────
function setup() {
  const ss = ss_(); ss.setSpreadsheetTimeZone('America/Santiago');
  const mk = (n, headers) => {
    let ws = ss.getSheetByName(n), fresh = false;
    if (!ws) { ws = ss.insertSheet(n); fresh = true; }
    if (fresh || ws.getLastRow() === 0) {
      ws.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#16211b').setFontColor('#ffffff');
      ws.setFrozenRows(1); fresh = true;
    }
    return { ws, fresh };
  };

  const c = mk(SHEETS.cfg, ['Chave', 'Valor']);
  if (c.fresh) {
    const rows = [
      ['E-mail MAPU', 'hola@mapuchile.com'],
      ['WhatsApp MAPU', '+56958642354'],
      ['Destino', 'Futaleufú, Patagônia'],
      ['Inscrições abertas', 'Sim'],
      ['Prefixo das reservas', 'MAPU'],
      ['Instruções de pagamento (PT)', 'Transferência bancária ou cartão. Envie o comprovante para o e-mail do MAPU informando o número da reserva.'],
      ['Instruções de pagamento (EN)', 'Bank transfer or credit card. Send the receipt to MAPU by email with your booking number.'],
      ['Link de pagamento (Mercado Pago)', ''],
      ['Link de pagamento (PayPal)', ''],
      ['Política de reserva (PT)', 'A reserva só é confirmada após o pagamento integral. Cancelamentos não têm reembolso; o MAPU pode tentar remarcar a atividade com o mesmo operador, conforme disponibilidade. Reservas de última hora podem não ter vaga.'],
      ['Política de reserva (EN)', 'A booking is confirmed only once paid in full. Cancellations are non-refundable; MAPU may try to move the activity to another date with the same operator, subject to availability. Last-minute bookings may not have availability.']
    ];
    c.ws.getRange(2, 1, rows.length, 2).setValues(rows); c.ws.setColumnWidth(1, 260); c.ws.setColumnWidth(2, 620);
  }

  const a = mk(SHEETS.act, ['Código', 'Categoria', 'Nome (PT)', 'Name (EN)', 'Descrição (PT)', 'Description (EN)', 'Duração', 'Dificuldade (1-4)', 'Idade mínima (anos, 0 = todas)', 'Peso máx. (kg, vazio = sem limite)', 'Preço por pessoa (CLP)', 'Incluído (PT)', 'Included (EN)', 'O que levar / requisitos (PT)', 'What to bring / requirements (EN)', 'Ponto de encontro (PT)', 'Meeting point (EN)', 'Ativa (Sim/Não)']);
  if (a.fresh) a.ws.getRange(2, 1, SEED.length, 18).setValues(SEED);

  const dp = mk(SHEETS.dep, ['ID (automático)', 'Data', 'Atividade (código)', 'Horário', 'Vagas', 'Aberta (Sim/Não)', 'Reservadas', 'Livres', 'Nota']);
  if (dp.fresh) {
    const f = [], R = ROWS_FORMULA;
    for (let r = 2; r < R + 2; r++) f.push([
      `=IF(B${r}="","",C${r}&"-"&TEXT(B${r},"yyyymmdd")&IF(D${r}="","","-"&SUBSTITUTE(LEFT(D${r},5),":","")))`]);
    dp.ws.getRange(2, 1, R, 1).setFormulas(f);
    const g = []; for (let r = 2; r < R + 2; r++) g.push([`=IF(A${r}="","",COUNTIFS(PARTICIPANTES!E:E,A${r},PARTICIPANTES!G:G,"<>Cancelado"))`, `=IF(A${r}="","",E${r}-G${r})`]);
    dp.ws.getRange(2, 7, R, 2).setFormulas(g);
    dp.ws.getRange(2, 2, R, 1).setNumberFormat('dd/mm/yyyy');
    dp.ws.getRange(2, 6, R, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Sim', 'Não'], true).build());
    dp.ws.getRange(2, 3, R, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(a.ws.getRange('A2:A200'), true).build());
    dp.ws.setColumnWidths(1, 9, 140);
  }

  const o = mk(SHEETS.ord, ['Reserva', 'Recebida em', 'Nome', 'E-mail', 'WhatsApp', 'Idioma', 'Hospedagem', 'Total (CLP)', 'Status', 'Notas']);
  if (o.fresh) {
    o.ws.getRange('I2:I1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Pendente', 'Pago', 'Cancelado'], true).build());
    o.ws.getRange('B2:B1000').setNumberFormat('dd/mm/yyyy HH:mm');
  }
  const p = mk(SHEETS.par, ['Reserva', 'Participante', 'Nascimento', 'Peso (kg)', 'Saída (ID)', 'Preço (CLP)', 'Status', 'Notas']);
  if (p.fresh) {
    p.ws.getRange('G2:G2000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Confirmado', 'Cancelado'], true).build());
    p.ws.getRange('C2:C2000').setNumberFormat('dd/mm/yyyy');
  }
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Página1') || ss.getSheetByName('Planilha1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  try { SpreadsheetApp.getUi().alert('Planilha configurada. Cadastre as saídas (datas) na aba SAIDAS ou pelo menu MAPU Atividades. Depois, publique o app (Implantar > Nova implantação > App da Web).'); } catch (e) {}
}

// Atividades-modelo (editáveis na aba ATIVIDADES). Preços e regras vieram do guia de atividades anterior: confirme antes de publicar.
const SEED = [
  ['RAFTING', 'Rio', 'Rafting "Puente a Puente"', 'Rafting "Puente a Puente"', 'Aventura, adrenalina e experiência no rio (um dos melhores), atividade em grupo.', 'Adventure and adrenaline on the river (one of the best), a group activity.', '4 h', 4, 14, '', 92250,
    'Roupa de neoprene, sapatilhas, colete salva-vidas, capacete, lanche, traslado cidade–rio', 'Wetsuit, booties, life jacket, helmet, snack, town–river transfer',
    'Corredeiras classe III e IV. Bom preparo físico; é preciso saber nadar. Roupa de banho ou bermuda e toalha.', 'Class III and IV rapids. Good fitness; swimming required. Swimsuit or shorts and a towel.',
    'Traslado incluído a partir de Futaleufú', 'Transfer included from Futaleufú', 'Sim'],
  ['FLUT-LIMITE', 'Rio', 'Flutuação El Límite', 'El Límite River Float', 'Uma descida tranquila por rios de águas cristalinas, cercada de fauna, flora nativa e silêncio.', 'A gentle float down crystal-clear rivers, surrounded by wildlife, native flora and silence.', '3 h', 1, 2, '', 55350,
    'Colete salva-vidas, sapatilhas, lanche, traslado', 'Life jacket, booties, snack, transfer', 'Roupa de banho ou bermuda e toalha', 'Swimsuit or shorts and a towel', 'Traslado incluído a partir de Futaleufú', 'Transfer included from Futaleufú', 'Sim'],
  ['FLUT-ESPOLON', 'Rio', 'Flutuação Rio Espolón', 'Espolón River Float', 'Uma descida tranquila por rios de águas cristalinas, cercada de fauna, flora nativa e silêncio.', 'A gentle float down crystal-clear rivers, surrounded by wildlife, native flora and silence.', '3 h', 1, 2, '', 55350,
    'Colete salva-vidas, sapatilhas, lanche, traslado', 'Life jacket, booties, snack, transfer', 'Roupa de banho ou bermuda e toalha', 'Swimsuit or shorts and a towel', 'Traslado incluído a partir de Futaleufú', 'Transfer included from Futaleufú', 'Sim'],
  ['DUCKY', 'Rio', 'Ducky Rio Azul', 'Ducky Rio Azul', 'Aventura e adrenalina, remando sozinho em um caiaque inflável.', 'Adventure and adrenaline, paddling solo in an inflatable kayak.', '4 h', 4, 16, 95, 110700,
    'Roupa de neoprene, sapatilhas, colete salva-vidas, capacete, lanche, traslado cidade–rio', 'Wetsuit, booties, life jacket, helmet, snack, town–river transfer',
    'Corredeiras classe III. Peso máximo 95 kg. É preciso saber nadar; bom preparo físico. Roupa de banho ou bermuda e toalha.', 'Class III rapids. Maximum weight 95 kg. Swimming required; good fitness. Swimsuit or shorts and a towel.',
    'Traslado incluído a partir de Futaleufú', 'Transfer included from Futaleufú', 'Sim'],
  ['PANORAMICO', 'Cultura', 'Passeio panorâmico pelos arredores', 'Scenic tour of the surroundings', 'Cultura e paisagens.', 'Culture and landscapes.', '2,5 h', 1, 0, '', 24600,
    'Passeio guiado com explicação dos pontos e histórias locais', 'Guided tour with explanations of the sights and local stories', 'Leve seus lanches, água e câmera', 'Bring your snacks, water and a camera', 'Traslado incluído a partir de Futaleufú', 'Transfer included from Futaleufú', 'Sim'],
  ['TREK-RESERVA', 'Trekking', 'Trekking Reserva', 'Reserva Trek', 'Atividade física, mirantes e paisagens (Cordilheira dos Andes, na fronteira com a Argentina).', 'Physical activity, viewpoints and landscapes (Andes, on the Argentine border).', '3,5 h', 3, 3, '', 30750,
    'Trekking com guia profissional, explicando a flora, a fauna e a geografia da região', 'Trek with a professional guide explaining the flora, fauna and geography of the region',
    'Boa mobilidade, calçado firme, boné, protetor solar, água e lanche próprios, mochila pequena', 'Good mobility, sturdy shoes, cap, sunscreen, your own water and snack, small backpack',
    'Sem transporte. Ponto de encontro na entrada da reserva', 'No transport. Meet at the reserve entrance', 'Sim'],
  ['TREK-PINILLA', 'Trekking', 'Trekking Laguna Pinilla / Toro', 'Laguna Pinilla / Toro Trek', 'Um trekking mais exigente por diferentes florestas nativas, até um lago cristalino com geleira e montanhas ao fundo.', 'A more demanding trek through native forests to a crystal-clear lake with a glacier and mountains behind.', '8 h', 4, 12, '', 61500,
    'Almoço de trilha', 'Trail lunch', 'Subidas íngremes, cerca de 3 h de subida. Tênis de trekking, roupa quente, mochila pequena. Leve garrafa de água.', 'Steep climbs, about 3 h uphill. Trekking shoes, warm clothes, small backpack. Bring a water bottle.',
    'Ponto de encontro no restaurante da família Toro', 'Meet at the Toro family restaurant', 'Sim'],
  ['CAVALGADA', 'Cavalgada', 'Cavalgada', 'Horseback ride', 'No caminho, mirantes naturais privilegiados, floresta nativa com árvores jovens e centenárias e cachoeiras incríveis, enquanto os guias contam histórias, mitos e lendas locais.', 'Along the way: natural viewpoints, native forest with young and centuries-old trees and incredible waterfalls, while guides tell local stories, myths and legends.', '3,5 h', 2, 3, '', 61500,
    'Cavalgada guiada', 'Guided horseback ride', 'Calça comprida, tênis de trekking ou botas, mochila pequena, água, boné. Crianças pequenas cavalgam no mesmo cavalo com um dos pais.', 'Long pants, trekking shoes or boots, small backpack, water, cap. Small children ride on the same horse as a parent.',
    'Ponto de encontro conforme o guia / setor reservado', 'Meeting point as arranged with the guide', 'Sim'],
  ['CANOPY', 'Aventura', 'Canopy (tirolesa)', 'Canopy (zip line)', 'A tirolesa é a favorita de crianças e adultos que querem deslizar e se sentir livres no ar, de um lado ao outro por um cabo de aço.', 'The zip line is a favorite of kids and adults who want to glide and feel free in the air, from one side to the other on a steel cable.', '3 h', 2, 6, '', 30750,
    'Guia, equipamento', 'Guide, equipment', '', '', 'Ponto de encontro na praça da cidade', 'Meet at the town square', 'Sim'],
  ['FLY-FISHING', 'Pesca', 'Fly Fishing (El Límite a Los Maitenes)', 'Fly Fishing (El Límite to Los Maitenes)', 'Um ponto com grande potencial para fisgar peixes lindos, com uma vista espetacular.', 'A spot with great potential for hooking beautiful fish, with a spectacular view.', '4 h', 3, 12, '', 369000,
    'Transporte, guia bilíngue, equipamento de pesca, licença de pesca, lanche (meio período)', 'Transport, bilingual guide, fishing gear, fishing license, snack (half day)',
    '2 pescadores por guia; protetor solar, óculos de sol', '2 anglers per guide; sunscreen, sunglasses', 'Ponto de encontro na praça da cidade', 'Meet at the town square', 'Sim'],
  ['VELEIRO', 'Lago', 'Passeio de veleiro — Lonconao', 'Sailing — Lonconao', 'Velejar no Lago Lonconao.', 'Sailing on Lake Lonconao.', '1 h', 1, 2, '', 30750,
    'Passeio guiado de veleiro no lago, até 6 pessoas', 'Guided sailing trip on the lake, up to 6 people', 'Chapéu ou boné, óculos de sol, protetor solar e toalha, se quiser nadar no lago', 'Hat or cap, sunglasses, sunscreen and a towel if you want to swim in the lake',
    'Ponto de encontro em Lonconao', 'Meet at Lonconao', 'Sim']
];
