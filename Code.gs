// Presença nos eventos da Aliança Francesa. Cole em Extensões > Apps Script de uma Google Planilha NOVA.
// 1) Implantar > Nova implantação > App da Web (Executar como: eu / Quem pode acessar: Qualquer pessoa).
// 2) Copie a URL /exec para o index.html.
// 3) Antes de cada evento, preencha a aba "Eventos": coluna A = data do evento, coluna B = nome do evento.
//    No dia, as respostas caem sozinhas numa aba com o nome do evento (criada na primeira confirmação).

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

function eventosDeHoje() { // nomes dos eventos cuja data na aba "Eventos" é hoje
  let s = planilha().getSheetByName('Eventos');
  if (!s) {
    s = planilha().insertSheet('Eventos');
    s.appendRow(['Data', 'Nome do evento']);
    s.getRange('A:A').setNumberFormat('dd/MM/yyyy');
    estilizar(s);
    return [];
  }
  const tz = planilha().getSpreadsheetTimeZone(), f = d => Utilities.formatDate(new Date(d), tz, 'yyyy-MM-dd');
  const hoje = f(new Date());
  return s.getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[1] && f(r[0]) === hoje)
    .map(r => String(r[1]).trim());
}

function rota(d) {
  if (d.acao === 'info') return { ok: true, eventos: eventosDeHoje() };
  if (d.acao === 'registrar') return registrar(d);
  return { ok: false, erro: 'acao' };
}

function registrar(d) {
  const hoje = eventosDeHoje();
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