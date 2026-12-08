/**
 * MAPU · Atividades — sistema de reservas (independente de qualquer outro sistema).
 *
 * Funciona ligado à planilha "MAPU Atividades - Reservas" (Extensões > Apps Script).
 * Abas usadas:
 *   Reservas       uma linha por atividade reservada (a página grava aqui)
 *   Atividades     catálogo: o que aparece para o cliente escolher
 *   Configuração   e-mail e WhatsApp do MAPU, pagamento, política
 *
 * Passo a passo no README.md.
 */

const SH = { res: 'Reservas', act: 'Atividades', cfg: 'Configuração' };
// Reservas: A Data, B Atividade, C Horário, D Nº pessoas, E Nome, F E-mail, G WhatsApp,
//           H Hospedagem, I Status, J Pagamento, K Observações, L Data do pedido
// Atividades: A Atividade, B Duração, C Dificuldade, D Idade mínima, E Preço (USD), F Ativa,
//             G Descrição (PT), H Description (EN), I Descripción (ES)

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('MAPU · Atividades')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

const SHEET_ID = '1CX-DxRESVQyEqotrqLmDAwKWclVzc6q88bFUZaX_y28';
// Funciona ligado à planilha (Extensões > Apps Script) ou como projeto avulso em script.google.com.
function ss_() { return SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID); }
function sh_(n) { return ss_().getSheetByName(n); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }
function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function usd_(v) { return 'USD ' + (Math.round(v * 100) / 100).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function yes_(v) { return /^(sim|yes|si|sí|s|y|true)$/i.test(String(v).trim()); }
function no_(v) { return /^(não|nao|no|n|false)$/i.test(String(v).trim()); }

function cfg_(key) {
  const ws = sh_(SH.cfg); if (!ws || ws.getLastRow() < 1) return '';
  const rows = ws.getRange(1, 1, ws.getLastRow(), 2).getValues();
  for (const r of rows) if (String(r[0]).trim() === key) return r[1];
  return '';
}

function activities_() {
  const ws = sh_(SH.act); if (!ws || ws.getLastRow() < 2) return [];
  return ws.getRange(2, 1, ws.getLastRow() - 1, 9).getValues()
    .filter(r => String(r[0]).trim() && yes_(r[5]))
    .map(r => ({
      name: String(r[0]).trim(), dur: String(r[1] || ''), diff: String(r[2] || ''), minAge: Number(r[3]) || 0,
      price: Number(r[4]) || 0,
      desc: { pt: String(r[6] || ''), en: String(r[7] || r[6] || ''), es: String(r[8] || r[6] || '') }
    }));
}

/** O que a página precisa ao abrir. */
function getCatalog() {
  return {
    open: !no_(cfg_('Inscrições abertas')),
    today: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'),
    contact: { email: String(cfg_('E-mail MAPU')), whatsapp: String(cfg_('WhatsApp MAPU')) },
    pay: { pt: String(cfg_('Instruções de pagamento (PT)')), en: String(cfg_('Instruções de pagamento (EN)')), es: String(cfg_('Instruções de pagamento (ES)') || cfg_('Instruções de pagamento (EN)')) },
    activities: activities_()
  };
}

function parseDate_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}
function label_(d, lang) { return Utilities.formatDate(d, tz_(), 'dd/MM/yyyy'); }

/** payload: {lang, lead:{name,email,whatsapp,lodge,notes}, items:[{activity, date:'YYYY-MM-DD', time, people}]} */
function submitBooking(payload) {
  const lang = ['pt', 'en', 'es'].indexOf(payload && payload.lang) >= 0 ? payload.lang : 'pt';
  const T = (pt, en, es) => (lang === 'pt' ? pt : lang === 'en' ? en : es);
  const fail = msg => ({ ok: false, msg });
  try {
    if (no_(cfg_('Inscrições abertas'))) return fail(T('As reservas estão fechadas.', 'Bookings are closed.', 'Las reservas están cerradas.'));
    const lead = payload.lead || {}, items = payload.items || [];
    if (!lead.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(lead.email || '') || !lead.whatsapp)
      return fail(T('Preencha nome, e-mail válido e WhatsApp.', 'Please fill in name, a valid email and WhatsApp.', 'Completa nombre, email válido y WhatsApp.'));
    if (!items.length) return fail(T('Escolha pelo menos uma atividade.', 'Choose at least one activity.', 'Elige al menos una actividad.'));

    const acts = {}; activities_().forEach(a => (acts[a.name] = a));
    const today = parseDate_(Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'));
    const lines = [];
    for (const it of items) {
      const a = acts[String(it.activity || '').trim()], d = parseDate_(it.date), n = Math.floor(Number(it.people));
      if (!a) return fail(T('Atividade inválida. Recarregue a página.', 'Invalid activity. Please reload the page.', 'Actividad inválida. Recarga la página.'));
      if (!d) return fail(T('Escolha a data de cada atividade.', 'Pick a date for each activity.', 'Elige la fecha de cada actividad.'));
      if (d < today) return fail(T('A data não pode estar no passado.', 'The date cannot be in the past.', 'La fecha no puede ser pasada.'));
      if (!(n >= 1 && n <= 30)) return fail(T('Informe o número de pessoas.', 'Enter the number of people.', 'Indica el número de personas.'));
      lines.push({ a, d, n, time: String(it.time || '').slice(0, 40) });
    }

    const lock = LockService.getScriptLock(); lock.waitLock(30000);
    try {
      const ws = sh_(SH.res), now = new Date();
      // A coluna A só é preenchida em linhas de reserva; achamos a primeira linha vazia.
      const colA = ws.getRange(1, 1, Math.max(ws.getLastRow(), 1), 1).getValues();
      let last = 1; colA.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
      const rows = lines.map(l => [l.d, l.a.name, l.time, l.n, String(lead.name).slice(0, 80), String(lead.email), "'" + String(lead.whatsapp).slice(0, 30),
        String(lead.lodge || '').slice(0, 80), 'Pendente', 'Pendente', String(lead.notes || '').slice(0, 300), now]);
      ws.getRange(last + 1, 1, rows.length, 12).setValues(rows);
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }

    const total = lines.reduce((s, l) => s + l.a.price * l.n, 0);
    try { sendReceived_(lang, lead, lines, total); } catch (e) { console.error(e); }
    return { ok: true, total };
  } catch (err) {
    console.error(err);
    return { ok: false, msg: T('Erro no servidor. Tente de novo ou fale com o MAPU.', 'Server error. Please try again or contact MAPU.', 'Error del servidor. Inténtalo de nuevo o contacta a MAPU.') };
  }
}

// ───────────────────────── e-mails ─────────────────────────
function table_(lines, lang, total) {
  const T = (pt, en, es) => (lang === 'pt' ? pt : lang === 'en' ? en : es);
  const rows = lines.map(l => `<tr><td>${label_(l.d, lang)}${l.time ? ' · ' + esc_(l.time) : ''}</td><td>${esc_(l.a.name)}</td><td align="center">${l.n}</td><td align="right">${l.a.price ? usd_(l.a.price * l.n) : '-'}</td></tr>`).join('');
  return `<table cellpadding="6" style="border-collapse:collapse;width:100%;font-size:14px" border="0">
    <tr style="background:#16211b;color:#fff"><th align="left">${T('Data', 'Date', 'Fecha')}</th><th align="left">${T('Atividade', 'Activity', 'Actividad')}</th><th>${T('Pessoas', 'People', 'Personas')}</th><th align="right">${T('Preço', 'Price', 'Precio')}</th></tr>
    ${rows}${total ? `<tr><td colspan="3"><b>Total</b></td><td align="right"><b>${usd_(total)}</b></td></tr>` : ''}</table>`;
}

function sendReceived_(lang, lead, lines, total) {
  const T = (pt, en, es) => (lang === 'pt' ? pt : lang === 'en' ? en : es);
  const mapu = String(cfg_('E-mail MAPU'));
  const pay = String(cfg_(T('Instruções de pagamento (PT)', 'Instruções de pagamento (EN)', 'Instruções de pagamento (ES)')) || '');
  const contact = 'MAPU · ' + esc_(mapu) + ' · ' + esc_(cfg_('WhatsApp MAPU'));
  const html = `<div style="font-family:Helvetica,Arial,sans-serif;color:#16211b;max-width:620px">
    <p style="color:#c4692b;font-weight:bold;letter-spacing:2px;font-size:12px">MAPU · ${T('ATIVIDADES', 'ACTIVITIES', 'ACTIVIDADES')}</p>
    <h2>${T('Pedido de reserva recebido', 'Booking request received', 'Solicitud de reserva recibida')}</h2>
    <p>${T('Olá', 'Hi', 'Hola')} ${esc_(lead.name)},<br>${T('recebemos seu pedido. O MAPU vai confirmar a disponibilidade e responder em breve.', 'we received your request. MAPU will confirm availability and reply shortly.', 'recibimos tu solicitud. MAPU confirmará la disponibilidad y te responderá pronto.')}</p>
    ${lead.lodge ? `<p style="font-size:14px">${T('Hospedagem', 'Staying at', 'Alojamiento')}: <b>${esc_(lead.lodge)}</b></p>` : ''}
    ${table_(lines, lang, total)}
    ${pay ? `<p style="font-size:14px"><b>${T('Pagamento', 'Payment', 'Pago')}:</b> ${esc_(pay)}</p>` : ''}
    <p style="font-size:13px">${contact}</p></div>`;
  MailApp.sendEmail({ to: lead.email, replyTo: mapu, name: 'MAPU Atividades', subject: T('Pedido de reserva recebido', 'Booking request received', 'Solicitud de reserva recibida') + ' · MAPU', htmlBody: html });
  if (mapu) MailApp.sendEmail({ to: mapu, replyTo: lead.email, name: 'MAPU Atividades (site)', subject: `Nova reserva · ${lead.name} · ${lines.length} atividade(s)`,
    htmlBody: `<p>${esc_(lead.name)} · ${esc_(lead.email)} · WhatsApp ${esc_(lead.whatsapp)} · ${esc_(lead.lodge || '')}</p>${lead.notes ? '<p>' + esc_(lead.notes) + '</p>' : ''}` + table_(lines, 'pt', total) });
}

// ───────────────────────── administração (menu da planilha) ─────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('MAPU Atividades')
    .addItem('Confirmar reserva da linha selecionada e avisar o cliente', 'confirmSelected')
    .addToUi();
}

/** Marca a linha selecionada em Reservas como Confirmada e envia e-mail ao cliente. */
function confirmSelected() {
  if (!SpreadsheetApp.getActive()) return; // o menu só existe quando o script está ligado à planilha
  const ui = SpreadsheetApp.getUi(), ws = ss_().getActiveSheet();
  if (ws.getName() !== SH.res) { ui.alert('Selecione uma linha na aba Reservas.'); return; }
  const row = ws.getActiveCell().getRow();
  if (row < 2) { ui.alert('Selecione uma linha de reserva.'); return; }
  const r = ws.getRange(row, 1, 1, 12).getValues()[0];
  if (!(r[0] instanceof Date) || !r[5]) { ui.alert('Esta linha não tem data e e-mail.'); return; }
  const ok = ui.alert('Confirmar', `Confirmar ${r[1]} em ${label_(r[0])} para ${r[4]} e enviar e-mail para ${r[5]}?`, ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const mapu = String(cfg_('E-mail MAPU'));
  const html = `<div style="font-family:Helvetica,Arial,sans-serif;color:#16211b;max-width:620px">
    <p style="color:#c4692b;font-weight:bold;letter-spacing:2px;font-size:12px">MAPU · ATIVIDADES / ACTIVITIES / ACTIVIDADES</p>
    <h2>Reserva confirmada · Booking confirmed · Reserva confirmada</h2>
    <p>${esc_(r[4])},<br><b>${esc_(r[1])}</b> · ${label_(r[0])}${r[2] ? ' · ' + esc_(r[2]) : ''} · ${r[3]} p.</p>
    <p style="font-size:13px">MAPU · ${esc_(mapu)} · ${esc_(cfg_('WhatsApp MAPU'))}</p></div>`;
  MailApp.sendEmail({ to: r[5], replyTo: mapu, name: 'MAPU Atividades', subject: 'Reserva confirmada · Booking confirmed · MAPU', htmlBody: html });
  ws.getRange(row, 9).setValue('Confirmada');
  ui.alert('Confirmação enviada para ' + r[5] + '.');
}
