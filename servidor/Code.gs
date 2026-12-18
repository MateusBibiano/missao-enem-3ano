/**
 * Missão ENEM · Curso G9 — servidor das trilhas do 3º ano
 * Contas de aluno (nome + turma + PIN), progresso salvo na nuvem, ranking ao vivo
 * e configuração da turma (semana atual). Os dados ficam nesta planilha.
 *
 * COMO INSTALAR (uma vez só):
 * 1. Troque o texto da linha CHAVE_PROFESSOR pela senha da Área do professor das trilhas.
 * 2. Salve (ícone de disquete).
 * 3. Implantar > Nova implantação > tipo "App da Web":
 *      Executar como: Eu  ·  Quem pode acessar: Qualquer pessoa
 * 4. Autorize o acesso quando o Google pedir e copie o endereço que termina em /exec.
 */
const CHAVE_PROFESSOR = 'COLOQUE_AQUI_A_SENHA_DA_AREA_DO_PROFESSOR';

const ABAS = {
  contas: ['Contas', ['usuario', 'nome', 'turma', 'pin', 'criado', 'ultimo_acesso', 'falhas', 'bloqueado_ate']],
  progresso: ['Progresso', ['usuario', 'projeto', 'dados', 'atualizado']],
  ranking: ['Ranking', ['projeto', 'id', 'nome', 'turma', 'xp', 'nivel', 'questoes', 'de_primeira', 'estrelas', 'medalhas', 'onde_esta', 'por_fase', 'concluiu', 'ultimo', 'aparelho']],
  eventos: ['Eventos', ['quando', 'projeto', 'id', 'nome', 'turma', 'questao', 'fase', 'resultado', 'tentativa', 'xp']],
  config: ['Config', ['projeto', 'fases', 'semana']],
};
const MAX_TENTATIVAS = 5;
const PAUSA_MS = 10 * 60 * 1000;

/* ---------------- utilidades ---------------- */
function aba_(k) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nome = ABAS[k][0];
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(ABAS[k][1]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ABAS[k][1].length).setFontWeight('bold');
  }
  return sh;
}
function valores_(sh) { return sh.getDataRange().getValues(); }
function acha_(v, pred) { for (let i = 1; i < v.length; i++) if (pred(v[i])) return i + 1; return 0; }
function segredo_() {
  const pr = PropertiesService.getScriptProperties();
  let s = pr.getProperty('SEGREDO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('SEGREDO', s); }
  return s;
}
function sha_(t) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8)
    .map((b) => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function norm_(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function prof_(c) { return CHAVE_PROFESSOR.indexOf('COLOQUE') !== 0 && norm_(c) === norm_(CHAVE_PROFESSOR); }
function saida_(o, cb) {
  const t = JSON.stringify(o);
  if (cb && /^[\w$.]{1,60}$/.test(cb)) return ContentService.createTextOutput(cb + '(' + t + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.JSON);
}
const ok_ = (o) => Object.assign({ ok: true }, o || {});
const erro_ = (e, o) => Object.assign({ ok: false, erro: e }, o || {});
const usuarioOk_ = (u) => /^[a-z0-9-]{3,70}$/.test(String(u || ''));
const projetoOk_ = (p) => /^[a-z0-9_-]{1,40}$/i.test(String(p || ''));

/* ---------------- entrada ---------------- */
function doGet(e) {
  const q = (e && e.parameter) || {};
  const cb = q.callback;
  try {
    if (q.acao === 'ping') return saida_(ok_({ contas: true, versao: 2, agora: Date.now() }), cb);
    if (q.acao === 'config') return saida_(ok_(config_(q.p)), cb);
    if (q.acao === 'ranking') return saida_(prof_(q.chave) ? ranking_(q.p) : erro_('chave'), cb);
    return saida_(ok_({ contas: true }), cb);
  } catch (err) { return saida_(erro_(String(err)), cb); }
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return saida_(erro_('json')); }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    if (d.v === 1 && d.s) return saida_(foto_(d));
    switch (d.acao) {
      case 'conta': return saida_(conta_(d));
      case 'carregar': return saida_(carregar_(d));
      case 'salvar': return saida_(salvar_(d));
      case 'fases': if (!prof_(d.chave)) return saida_(erro_('chave')); setConfig_(d.p, { fases: JSON.stringify(d.fases || {}) }); return saida_(ok_());
      case 'semana': if (!prof_(d.chave)) return saida_(erro_('chave')); setConfig_(d.p, { semana: Number(d.semana) || 0 }); return saida_(ok_());
      case 'remover': if (!prof_(d.chave)) return saida_(erro_('chave')); return saida_(remover_(d));
      case 'resetpin': if (!prof_(d.chave)) return saida_(erro_('chave')); return saida_(resetPin_(d));
      default: return saida_(erro_('acao'));
    }
  } catch (err) {
    return saida_(erro_(String(err)));
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- contas ---------------- */
function pinGuardado_(h) { return sha_(segredo_() + ':pin:' + h); }
function token_(u, pin) { return sha_(segredo_() + ':tok:' + u + ':' + pin); }
function dadosDe_(u) {
  const v = valores_(aba_('progresso'));
  const out = {};
  for (let i = 1; i < v.length; i++) if (v[i][0] === u) { try { out[v[i][1]] = JSON.parse(v[i][2]); } catch (x) { /* linha corrompida */ } }
  return out;
}
function entrou_(u, pin, nome, turma, novoPin) {
  return ok_({ token: token_(u, pin), nome: nome, turma: turma, dados: dadosDe_(u), novoPin: !!novoPin });
}
function conta_(d) {
  const u = String(d.usuario || '');
  const h = String(d.h || '');
  if (!usuarioOk_(u) || !/^[0-9a-f]{64}$/.test(h)) return erro_('dados');
  const sh = aba_('contas');
  const v = valores_(sh);
  const i = acha_(v, (r) => r[0] === u);
  const agora = Date.now();
  const pin = pinGuardado_(h);
  if (d.op === 'criar') {
    if (i && v[i - 1][3]) return erro_('ja_existe');
    const nome = String(d.nome || '').slice(0, 60);
    const turma = String(d.turma || '').slice(0, 10);
    if (i) sh.getRange(i, 2, 1, 7).setValues([[nome, turma, pin, v[i - 1][4] || new Date(), new Date(), 0, 0]]);
    else sh.appendRow([u, nome, turma, pin, new Date(), new Date(), 0, 0]);
    return entrou_(u, pin, nome, turma, !!i);
  }
  if (!i) return erro_('nao_existe');
  const r = v[i - 1];
  if ((Number(r[7]) || 0) > agora) return erro_('bloqueado', { ate: Number(r[7]) });
  if (!r[3]) { // PIN redefinido pelo professor: o próximo PIN digitado vira o novo
    sh.getRange(i, 4, 1, 5).setValues([[pin, r[4], new Date(), 0, 0]]);
    return entrou_(u, pin, r[1], r[2], true);
  }
  if (r[3] !== pin) {
    const n = (Number(r[6]) || 0) + 1;
    const trava = n >= MAX_TENTATIVAS;
    sh.getRange(i, 7, 1, 2).setValues([[trava ? 0 : n, trava ? agora + PAUSA_MS : 0]]);
    return trava ? erro_('bloqueado', { ate: agora + PAUSA_MS }) : erro_('pin', { restam: MAX_TENTATIVAS - n });
  }
  sh.getRange(i, 6, 1, 3).setValues([[new Date(), 0, 0]]);
  return entrou_(u, pin, r[1], r[2], false);
}
function sessaoOk_(d) {
  const u = String(d.usuario || '');
  if (!usuarioOk_(u)) return false;
  const v = valores_(aba_('contas'));
  const i = acha_(v, (r) => r[0] === u);
  return !!(i && v[i - 1][3] && token_(u, v[i - 1][3]) === String(d.token || ''));
}
function carregar_(d) {
  if (!sessaoOk_(d)) return erro_('token');
  if (!projetoOk_(d.p)) return erro_('dados');
  return ok_({ dados: dadosDe_(String(d.usuario))[d.p] || null });
}
function salvar_(d) {
  if (!sessaoOk_(d)) return erro_('token');
  if (!projetoOk_(d.p) || !d.dados || typeof d.dados !== 'object') return erro_('dados');
  const txt = JSON.stringify(d.dados);
  if (txt.length > 49000) return erro_('grande');
  const sh = aba_('progresso');
  const v = valores_(sh);
  const u = String(d.usuario);
  const i = acha_(v, (r) => r[0] === u && r[1] === d.p);
  if (i) sh.getRange(i, 3, 1, 2).setValues([[txt, new Date()]]);
  else sh.appendRow([u, d.p, txt, new Date()]);
  return ok_();
}
function resetPin_(d) {
  const u = String(d.usuario || '');
  const sh = aba_('contas');
  const v = valores_(sh);
  const i = acha_(v, (r) => r[0] === u);
  if (!i) return erro_('nao_existe');
  sh.getRange(i, 4).setValue('');
  sh.getRange(i, 7, 1, 2).setValues([[0, 0]]);
  return ok_();
}

/* ---------------- ranking e atividade ---------------- */
function foto_(d) {
  const s = d.s || {};
  if (!projetoOk_(d.p) || !s.id) return erro_('dados');
  const sh = aba_('ranking');
  const v = valores_(sh);
  const linha = [d.p, String(s.id).slice(0, 80), String(s.nome || '').slice(0, 60), String(s.turma || '').slice(0, 10), Number(s.xp) || 0, String(s.nivel || ''),
    Number(s.q) || 0, Number(s.ft) || 0, Number(s.estrelas) || 0, Number(s.medalhas) || 0, String(s.fase || '').slice(0, 80), JSON.stringify(s.fases || []),
    Number(s.concluiu) || 0, Date.now(), String(d.dev || '').slice(0, 20)];
  const i = acha_(v, (r) => r[0] === d.p && String(r[1]) === String(s.id));
  if (i) sh.getRange(i, 1, 1, linha.length).setValues([linha]);
  else sh.appendRow(linha);
  const evs = (d.ev || []).slice(0, 60).map((x) => [new Date(Number(x.t) || Date.now()), d.p, linha[1], linha[2], linha[3],
    String(x.q || '').slice(0, 120), String(x.fase || '').slice(0, 80), String(x.res || '').slice(0, 40), Number(x.tent) || 0, Number(x.xp) || 0]);
  if (evs.length) { const se = aba_('eventos'); se.getRange(se.getLastRow() + 1, 1, evs.length, evs[0].length).setValues(evs); }
  return ok_();
}
function ranking_(p) {
  const v = valores_(aba_('ranking'));
  const alunos = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (r[0] !== p) continue;
    let fases = [];
    try { fases = JSON.parse(r[11] || '[]'); } catch (x) { /* ok */ }
    alunos.push({ id: String(r[1]), nome: r[2], turma: r[3], xp: r[4], nivel: r[5], q: r[6], ft: r[7], estrelas: r[8], medalhas: r[9], fase: r[10], fases: fases, concluiu: Number(r[12]) || 0, ultimo: Number(r[13]) || 0 });
  }
  const se = aba_('eventos');
  const n = se.getLastRow();
  const eventos = [];
  if (n > 1) {
    const ini = Math.max(2, n - 400);
    const ev = se.getRange(ini, 1, n - ini + 1, 10).getValues();
    for (let i = ev.length - 1; i >= 0 && eventos.length < 60; i--) {
      const r = ev[i];
      if (r[1] !== p) continue;
      eventos.push({ t: r[0] instanceof Date ? r[0].getTime() : Number(r[0]) || 0, nome: r[3], turma: r[4], q: r[5], fase: r[6], res: r[7], tent: r[8], xp: r[9] });
    }
  }
  return ok_(Object.assign({ agora: Date.now(), alunos: alunos, eventos: eventos, planilha: SpreadsheetApp.getActiveSpreadsheet().getUrl() }, config_(p)));
}
function remover_(d) {
  const sh = aba_('ranking');
  const v = valores_(sh);
  const i = acha_(v, (r) => r[0] === d.p && String(r[1]) === String(d.id));
  if (i) sh.deleteRow(i);
  return ok_();
}

/* ---------------- configuração da turma ---------------- */
function config_(p) {
  const v = valores_(aba_('config'));
  const i = acha_(v, (r) => r[0] === p);
  if (!i) return { fases: null, semana: 0 };
  let fases = null;
  try { fases = v[i - 1][1] ? JSON.parse(v[i - 1][1]) : null; } catch (x) { /* ok */ }
  return { fases: fases, semana: Number(v[i - 1][2]) || 0 };
}
function setConfig_(p, o) {
  if (!projetoOk_(p)) return;
  const sh = aba_('config');
  const v = valores_(sh);
  const i = acha_(v, (r) => r[0] === p);
  const atual = i ? v[i - 1] : [p, '', 0];
  const linha = [p, o.fases != null ? o.fases : atual[1], o.semana != null ? o.semana : atual[2]];
  if (i) sh.getRange(i, 1, 1, 3).setValues([linha]);
  else sh.appendRow(linha);
}

/** Rode uma vez pelo editor (opcional): cria as abas e testa a planilha. */
function prepararPlanilha() { Object.keys(ABAS).forEach(aba_); segredo_(); }
