// Backend da lista de presença. Cole em Extensões > Apps Script de uma Google Planilha NOVA.
// 1) Troque a senha abaixo. 2) Implantar > Nova implantação > App da Web
//    (Executar como: eu / Quem pode acessar: Qualquer pessoa). 3) Copie a URL /exec para o index.html.

const CHAVE_ADMIN = 'TROQUE_ESTA_SENHA';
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

function lista() {
  let s = planilha().getSheetByName('eventos');
  if (!s) { s = planilha().insertSheet('eventos'); s.appendRow(['slug', 'nome', 'criado', 'encerrado']); estilizar(s); }
  return s;
}

function evento(slug) {
  const v = lista().getDataRange().getValues().slice(1).find(r => r[0] === slug);
  return v ? { slug: v[0], nome: v[1], encerrado: Boolean(v[3]) } : null;
}

function seguro(s) { // evita fórmulas injetadas na planilha
  s = String(s || '').trim().slice(0, 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function rota(d) {
  if (d.acao === 'info') { const ev = evento(d.slug); return ev ? { ok: true, nome: ev.nome, encerrado: ev.encerrado } : { ok: false }; }
  if (d.acao === 'registrar') return registrar(d);
  if (d.chave !== CHAVE_ADMIN) return { ok: false, erro: 'senha' };

  const l = lista();
  if (d.acao === 'eventos') {
    return { ok: true, eventos: l.getDataRange().getValues().slice(1).map(r => ({ slug: r[0], nome: r[1], encerrado: Boolean(r[3]) })) };
  }
  if (d.acao === 'criar') {
    if (!/^[a-z0-9-]{2,50}$/.test(d.slug) || !d.nome) return { ok: false, erro: 'dados' };
    if (evento(d.slug)) return { ok: false, erro: 'existe' };
    l.appendRow([d.slug, seguro(d.nome), new Date(), '']);
    const aba = planilha().insertSheet('ev_' + d.slug);
    aba.appendRow(CAB);
    aba.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
    aba.getRange('F:F').setNumberFormat('@'); // e-mail como texto
    estilizar(aba);
    return { ok: true };
  }

  const ev = evento(d.slug), aba = planilha().getSheetByName('ev_' + d.slug);
  if (!ev || !aba) return { ok: false, erro: 'evento' };

  if (d.acao === 'toggle_encerrar') {
    const v = l.getDataRange().getValues(), i = v.findIndex(r => r[0] === d.slug);
    l.getRange(i + 1, 4).setValue(v[i][3] ? '' : 'sim');
    return { ok: true };
  }
  if (d.acao === 'presencas') {
    return {
      ok: true,
      rows: aba.getDataRange().getValues().slice(1).map(r => ({
        data: r[0] ? Utilities.formatDate(new Date(r[0]), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : '',
        nome: r[1], aluno: r[2], canal: r[3], news: r[4], email: r[5]
      }))
    };
  }
  return { ok: false, erro: 'acao' };
}

function registrar(d) {
  const ev = evento(d.slug), aba = planilha().getSheetByName('ev_' + d.slug);
  if (!ev || !aba || ev.encerrado) return { ok: false, erro: 'evento' };

  const nome = seguro(d.nome), email = String(d.email || '').trim().toLowerCase();
  const news = d.news === 'sim', aluno = d.aluno === 'Oui' ? 'Oui' : 'Non';
  if (!nome || !CANAIS.includes(d.canal) || (news && !/^\S+@\S+\.\S+$/.test(email))) return { ok: false, erro: 'dados' };
  const canal = d.canal === 'Outros' && d.outro ? 'Outros: ' + seguro(d.outro) : d.canal;

  const cache = CacheService.getScriptCache(), k = 'p' + d.slug + String(d.uid).slice(0, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (cache.get(k)) return { ok: true }; // reenvio do mesmo formulário (conexão instável)
    aba.appendRow([new Date(), nome, aluno, canal, news ? 'sim' : 'não', news ? seguro(email) : '']);
    aba.getRange(aba.getLastRow(), 1, 1, CAB.length).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    cache.put(k, '1', 900);
    return { ok: true };
  } finally { lock.releaseLock(); }
}
