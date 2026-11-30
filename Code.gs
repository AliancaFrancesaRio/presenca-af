// Presença nos eventos da Aliança Francesa. Cole em Extensões > Apps Script de uma Google Planilha NOVA.
// 1) Implantar > Nova implantação > App da Web (Executar como: eu / Quem pode acessar: Qualquer pessoa).
// 2) Copie a URL /exec para o index.html.
// 3) Rode a função configurarEventos uma vez (botão Executar) para preparar a aba "Eventos".
// 4) Antes de cada evento, preencha a aba "Eventos": A = data, B = nome, C/D = início e fim (opcionais),
//    E = caixa "Encerrar" para fechar na hora. As respostas caem numa aba com o nome do evento.

const CAB = ['Data e Hora', 'Nome', 'É aluno(a) da AF Rio?', 'Como ficou sabendo do evento?', 'Aceita receber a newsletter?', 'E-mail'];
const CANAIS = ['Newsletter', 'Instagram', 'Facebook', 'Canal do WhatsApp', 'Outros'];

function doPost(e) {
  let r;
  try { r = rota(JSON.parse(e.postData.contents)); }
  catch (err) { r = { ok: false, erro: String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

const planilha = () => SpreadsheetApp.getActiveSpreadsheet();

function estilizar(s) {
  s.setFrozenRows(1);
  const n = s.getLastColumn();
  for (let i = 1; i <= n; i++) s.setColumnWidth(i, 175);
  s.getDataRange().setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  s.getRange(1, 1, 1, n).setBackground('#12307f').setFontColor('#ffffff').setFontWeight('bold');
}

function seguro(s) { // evita fórmulas injetadas na planilha
  s = String(s || '').trim().slice(0, 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function configurarEventos() { // rode UMA vez no editor para preparar (ou atualizar) a aba "Eventos"
  const s = planilha().getSheetByName('Eventos') || planilha().insertSheet('Eventos');
  s.getRange(1, 1, 1, 5).setValues([['Data', 'Nome do evento', 'Início (opcional)', 'Fim (opcional)', 'Encerrar']]);
  s.getRange('A2:A1000').setNumberFormat('dd/MM/yyyy');
  s.getRange('C2:D1000').setNumberFormat('HH:mm');
  s.getRange(2, 5, 999, 1).insertCheckboxes();
  estilizar(s);
}

function agenda(agora) { // eventos de hoje (e os que viram a meia-noite), com o estado de cada um
  const s = planilha().getSheetByName('Eventos');
  if (!s) { configurarEventos(); return []; }
  agora = agora || new Date();
  const tz = planilha().getSpreadsheetTimeZone(), fmt = (d, p) => Utilities.formatDate(new Date(d), tz, p);
  const min = t => { const m = /(\d{1,2})\s*[:h]\s*(\d{2})?\s*(am|pm)?/i.exec(t || ''); if (!m) return null; let h = +m[1]; if (m[3]) h = h % 12 + (/pm/i.test(m[3]) ? 12 : 0); return h * 60 + (+m[2] || 0); };
  const hm = n => Math.floor(n / 60) + 'h' + (n % 60 ? String(n % 60).padStart(2, '0') : '');
  const agoraMin = min(fmt(agora, 'HH:mm')), hoje = fmt(agora, 'yyyy-MM-dd'), ontem = fmt(new Date(agora.getTime() - 864e5), 'yyyy-MM-dd');
  const rg = s.getDataRange(), v = rg.getValues(), disp = rg.getDisplayValues(), out = [];
  for (let i = 1; i < v.length; i++) {
    const nome = String(v[i][1]).trim();
    if (!(v[i][0] instanceof Date) || !nome) continue;
    const dia = fmt(v[i][0], 'yyyy-MM-dd'), ini = min(disp[i][2]), fim = min(disp[i][3]);
    const virada = ini !== null && fim !== null && fim <= ini; // termina depois da meia-noite
    const enc = v[i][4] === true;
    let motivo = '';
    if (dia === hoje) {
      if (enc) motivo = 'encerrado';
      else if (ini !== null && agoraMin < ini) motivo = 'antes';
      else if (fim !== null && !virada && agoraMin > fim) motivo = 'depois';
    } else if (dia === ontem && virada) {
      if (enc || agoraMin > fim) continue; // já terminou: não aparece
    } else continue;
    out.push({ nome, aberto: !motivo, motivo, abre: ini !== null ? hm(ini) : '' });
  }
  return out;
}

function rota(d) {
  if (d.acao === 'info') { const a = agenda(); return { ok: true, eventos: a.filter(e => e.aberto).map(e => e.nome), fechados: a.filter(e => !e.aberto) }; }
  if (d.acao === 'registrar') return registrar(d);
  return { ok: false, erro: 'acao' };
}

function registrar(d) {
  const hoje = agenda().filter(e => e.aberto).map(e => e.nome);
  const ev = hoje.includes(d.evento) ? d.evento : (hoje.length === 1 ? hoje[0] : null);
  if (!ev) return { ok: false, erro: 'evento' };

  const nome = seguro(d.nome), email = String(d.email || '').trim().toLowerCase();
  const news = d.news === 'sim', aluno = d.aluno === 'Oui' ? 'Oui' : 'Non';
  if (!nome || !CANAIS.includes(d.canal) || (news && !/^\S+@\S+\.\S+$/.test(email))) return { ok: false, erro: 'dados' };
  const canal = d.canal === 'Outros' && d.outro ? 'Outros: ' + seguro(d.outro) : d.canal;

  const cache = CacheService.getScriptCache(), k = 'p' + String(d.uid).slice(0, 60);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (cache.get(k)) return { ok: true }; // reenvio do mesmo formulário (conexão instável)
    const nomeAba = ev.replace(/[\[\]*?:\/\\]/g, ' ').slice(0, 90);
    let aba = planilha().getSheetByName(nomeAba);
    if (!aba) { // primeiro registro do evento: cria a aba
      aba = planilha().insertSheet(nomeAba);
      aba.appendRow(CAB);
      aba.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
      aba.getRange('F:F').setNumberFormat('@'); // e-mail como texto
      estilizar(aba);
    }
    aba.appendRow([new Date(), nome, aluno, canal, news ? 'sim' : 'não', news ? seguro(email) : '']);
    aba.getRange(aba.getLastRow(), 1, 1, CAB.length).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    cache.put(k, '1', 900);
    return { ok: true };
  } finally { lock.releaseLock(); }
}