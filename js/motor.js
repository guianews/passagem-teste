/* AMBIENTE DE TESTE · lógica do servidor da Passagem de Turno v14 (cópia higienizada: sem IDs, e-mails nem PIN reais) */
window.MOTOR_TESTE=function(G){const {console,SpreadsheetApp,PropertiesService,CacheService,LockService,Session,ScriptApp,UrlFetchApp,HtmlService,Utilities}=G;
/**
 * PASSAGEM DE TURNO · Mandalog (todos os clientes)  (app separado da Roteirização)
 * Mesma planilha (cópia) da Roteirização. Grava só em PASSAGEM_BASTAO e PASSAGEM_COMENTARIOS.
 * Lê USUARIOS, VEICULOS e (leve) a cauda da aba CAFÉ-GRU da planilha do app para autopreencher placa e avisar pendências.
 */
const PLANILHA_ID = "APP-TESTE"; 
const CFG = { ABA_USUARIOS: 'USUARIOS', ABA_DADOS: 'CAFÉ-GRU', DOMINIO: 'teste', CACHE_SEG: 300, LINHAS_CAUDA: 4000, DIAS: 60 };
let _SS = null;
function SS_() { return _SS || (_SS = SpreadsheetApp.openById(PLANILHA_ID)); }


/* ================= LOGIN POR E-MAIL + PIN (sem conta Google) =================
 * PIN inicial de todos: 0000. No 1º login com 0000 a pessoa é obrigada a criar um PIN pessoal.
 * Guardamos só o hash SHA-256 com sal (Propriedade do script PIN_SALT). PIN e hash nunca vão para o navegador.
 * Sessão: token aleatório em Propriedades do script (TK_<token>) com validade de 12 h. */
const PIN_PADRAO = '0000';
const SESSAO_MS = 12 * 3600 * 1000, TENTATIVAS_MAX = 5, BLOQUEIO_MS = 10 * 60 * 1000;
let _U = null; // usuário da chamada atual (para logErro_)
function usuariosLinhas_() {
  let linhas = cacheGet_('usuarios');
  if (!linhas) {
    const sh = SS_().getSheetByName(CFG.ABA_USUARIOS);
    linhas = sh ? sh.getDataRange().getDisplayValues().slice(1) : [];
    cachePut_('usuarios', linhas);
  }
  return linhas;
}
function emailAdmin_(email) {
  email = norm_(email).toLowerCase(); if (!email) return null;
  return usuariosLinhas_().find(r => norm_(r[0]).toLowerCase() === email && !/^N(A|Ã)O$/.test(norm_(r[3]).toUpperCase())) || null;
}
function salt_() {
  const pr = PropertiesService.getScriptProperties();
  let s = pr.getProperty('PIN_SALT');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('PIN_SALT', s); }
  return s;
}
function hashPin_(pid, pin) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt_() + '|' + pid + '|' + pin, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function usuarioDePessoa_(p) {
  const ehAdm = p.area === 'GESTÃO' || !!emailAdmin_(p.email);
  return { id: p.id, nome: p.nome, email: p.email || '', perfil: ehAdm ? 'ADMIN' : p.area };
}
function sessaoLer_(token) {
  token = String(token || '').replace(/[^A-Za-z0-9-]/g, '');
  if (!token) return null;
  const pr = PropertiesService.getScriptProperties(), raw = pr.getProperty('TK_' + token);
  if (!raw) return null;
  let s; try { s = JSON.parse(raw); } catch (e) { return null; }
  if (!s || s.exp < Date.now()) { pr.deleteProperty('TK_' + token); return null; }
  s.token = token; return s;
}
function sessaoCriar_(dados) {
  const pr = PropertiesService.getScriptProperties(), agora = Date.now();
  // limpeza de sessões vencidas
  try { const all = pr.getProperties(); Object.keys(all).forEach(k => { if (k.indexOf('TK_') === 0) { try { if (JSON.parse(all[k]).exp < agora) pr.deleteProperty(k); } catch (e) { pr.deleteProperty(k); } } }); } catch (e) {}
  const token = Utilities.getUuid() + '-' + Utilities.getUuid().slice(0, 8);
  dados.exp = agora + SESSAO_MS;
  pr.setProperty('TK_' + token, JSON.stringify(dados));
  return token;
}
/** Resolve o usuário pelo token. Lança SESSAO_EXPIRADA (o navegador volta ao login) ou TROCAR_PIN. */
function usuarioPorToken_(token, permiteTroca) {
  const s = sessaoLer_(token);
  if (!s) throw new Error('SESSAO_EXPIRADA: Sua sessão expirou. Entre de novo com seu e-mail e PIN.');
  let u;
  if (s.pid) {
    const p = pessoasLer_().find(x => x.id === s.pid);
    if (!p || !p.ativo) { PropertiesService.getScriptProperties().deleteProperty('TK_' + s.token); throw new Error('SESSAO_EXPIRADA: Seu cadastro está inativo. Fale com a gestão.'); }
    if (!p.pinDefinido && !s.admGoogle && !permiteTroca) throw new Error('TROCAR_PIN: Crie seu PIN pessoal para continuar.');
    u = usuarioDePessoa_(p);
  } else if (s.admEmail) { // rede de segurança: admin via sessão Google, sem cadastro em Pessoas
    const r = emailAdmin_(s.admEmail);
    if (!r) throw new Error('SESSAO_EXPIRADA: Acesso de administrador não encontrado.');
    u = { id: 'U:' + s.admEmail, nome: norm_(r[1]) || s.admEmail.split('@')[0], email: s.admEmail, perfil: 'ADMIN' };
  } else throw new Error('SESSAO_EXPIRADA: Sessão inválida.');
  _U = u; return u;
}
/** Rede de segurança (único uso de Session): quem está logado no Google com e-mail ativo em USUARIOS recebe token de admin. */
function bootstrapGoogle_() {
  let email = '';
  try { email = (Session.getActiveUser().getEmail() || '').toLowerCase().trim(); } catch (e) {}
  if (!email || !emailAdmin_(email)) return null;
  const p = pessoasLer_().find(x => x.ativo && x.email === email);
  return sessaoCriar_(p ? { pid: p.id, admGoogle: true } : { admEmail: email });
}
/** Público. Abertura do app: valida o token salvo. Sem sessão NÃO devolve nenhum dado de pessoas (o login é por e-mail digitado). */
function apiSessao(token) {
  let s = sessaoLer_(token), novo = '';
  if (!s) { novo = bootstrapGoogle_() || ''; if (novo) s = sessaoLer_(novo); }
  if (s) {
    try { const u = usuarioPorToken_(s.token, true), p = s.pid ? pessoasLer_().find(x => x.id === s.pid) : null;
      return { ok: true, token: s.token, usuario: u, trocarPin: !!(p && !p.pinDefinido && !s.admGoogle) }; } catch (e) {}
  }
  return { ok: false };
}
const MSG_LOGIN = 'E-mail ou PIN inválido';
const EMAIL_RE = /^[^\s@]+@[^\s@]+(\.[^\s@]+)?$/; // AMBIENTE DE TESTE: aceita e-mails de teste sem ponto (ex.: sac.teste@teste)
/** Chave de bloqueio por e-mail (hash, para caber em Propriedades e não guardar o e-mail em claro). Vale também para e-mails não cadastrados. */
function chaveBloqueio_(email) {
  return 'LK_E_' + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(email || '').toLowerCase().trim(), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').slice(0, 40);
}
function bloqueio_(chave) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(chave) || 'null') || { n: 0, ate: 0 }; } catch (e) { return { n: 0, ate: 0 }; }
}
/** Público. Login por e-mail + PIN. Erro sempre genérico (não revela se o e-mail existe).
 *  5 erros seguidos bloqueiam aquele e-mail (cadastrado ou não) por 10 minutos. */
function login(email, pin) {
  email = String(email || '').toLowerCase().trim(); pin = String(pin || '').trim();
  if (!email || email.length > 254) throw new Error(MSG_LOGIN);
  const pr = PropertiesService.getScriptProperties(), chave = chaveBloqueio_(email);
  const lock = LockService.getScriptLock(); if (!lock.tryLock(15000)) throw new Error('Sistema ocupado, tente de novo.');
  try {
    const lk = bloqueio_(chave);
    if (lk.ate > Date.now()) throw new Error('Muitas tentativas erradas. Tente de novo em ' + Math.ceil((lk.ate - Date.now()) / 60000) + ' min.');
    const p = pessoasLer_().find(x => x.ativo && x.email && x.email === email);
    const ok = !!p && /^\d{4}$/.test(pin) && (p.pinDefinido ? hashPin_(p.id, pin) === pinHash_(p.linha) : pin === PIN_PADRAO);
    if (!ok) {
      const n = (lk.ate && lk.ate <= Date.now() ? 0 : lk.n) + 1;
      pr.setProperty(chave, JSON.stringify(n >= TENTATIVAS_MAX ? { n: 0, ate: Date.now() + BLOQUEIO_MS } : { n: n, ate: 0 }));
      throw new Error(n >= TENTATIVAS_MAX ? MSG_LOGIN + '. Acesso bloqueado por 10 minutos.' : MSG_LOGIN + '.');
    }
    pr.deleteProperty(chave);
    return { token: sessaoCriar_({ pid: p.id }), trocarPin: !p.pinDefinido, nome: p.nome };
  } finally { lock.releaseLock(); }
}
/** Troca obrigatória (ou voluntária) do PIN pela própria pessoa. */
function apiTrocarPin(token, novo, confirma) {
  const u = usuarioPorToken_(token, true);
  if (u.id.indexOf('U:') === 0) throw new Error('Seu acesso de administrador não está ligado a uma pessoa em Pessoas.');
  novo = String(novo || '').trim();
  if (!/^\d{4}$/.test(novo)) throw new Error('O PIN deve ter exatamente 4 números.');
  if (novo !== String(confirma || '').trim()) throw new Error('Os dois PINs não são iguais.');
  if (novo === PIN_PADRAO) throw new Error('Escolha um PIN diferente de ' + PIN_PADRAO + '.');
  pinGravar_(u.id, hashPin_(u.id, novo), 'SIM', u.nome);
  return { ok: true };
}
function logout(token) { const s = sessaoLer_(token); if (s) PropertiesService.getScriptProperties().deleteProperty('TK_' + s.token); return { ok: true }; }

function norm_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }
function cachePut_(chave, obj, seg) {
  const c = CacheService.getScriptCache(), s = JSON.stringify(obj), n = Math.ceil(s.length / 90000), m = {};
  for (let i = 0; i < n; i++) m[chave + '_' + i] = s.substr(i * 90000, 90000);
  m[chave + '_n'] = String(n);
  try { c.putAll(m, seg || CFG.CACHE_SEG); } catch (e) { /* cache cheio: segue sem cache */ }
}
function cacheGet_(chave) {
  const c = CacheService.getScriptCache(), n = Number(c.get(chave + '_n') || 0);
  if (!n) return null;
  const ks = []; for (let i = 0; i < n; i++) ks.push(chave + '_' + i);
  const p = c.getAll(ks); let s = '';
  for (const k of ks) { if (p[k] == null) return null; s += p[k]; }
  return JSON.parse(s);
}

/* ---------- Leitura (somente leitura) de VEICULOS e da cauda da CAFÉ-GRU ---------- */
const placaNorm_ = p => norm_(p).toUpperCase().replace(/[^A-Z0-9]/g, '');
function veiculosLer_() {
  const sh = SS_().getSheetByName('VEICULOS');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 9).getDisplayValues().map(r => ({ placa: placaNorm_(r[0]), perfil: norm_(r[1]),
    paletes: r[2], motorista: norm_(r[3]), tipo: norm_(r[4]), status: norm_(r[5]) || 'OK', obs: r[6] })).filter(v => v.placa);
}
/** Lê só as últimas N linhas da CAFÉ-GRU (colunas A..W) e calcula, por placa: motorista/perfil mais recentes e devoluções/reentregas pendentes. */
function mapaPlacas_() {
  const hit = cacheGet_('pt_placas'); if (hit) return hit;
  const m = {};
  const sh = SS_().getSheetByName(CFG.ABA_DADOS);
  if (sh) {
    const ult = sh.getLastRow(), ini = Math.max(2, ult - CFG.LINHAS_CAUDA + 1);
    const v = ult >= ini ? sh.getRange(ini, 1, ult - ini + 1, 23).getDisplayValues() : [];
    const lim = new Date(); lim.setDate(lim.getDate() - CFG.DIAS);
    const limN = Number(Utilities.formatDate(lim, 'America/Sao_Paulo', 'yyyyMMdd'));
    const ultNF = {};
    v.forEach((r, i) => { // A=0 ... D=3 DATA, G=6 STATUS, J=9 PLANO, K=10 CLIENTE, L=11 NF, O=14 MOTORISTA, P=15 PLACA, R=17 PERFIL PAG, T=19 STATUS SAC, W=22 STATUS NOTA
      const d = String(r[3]).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/), dn = d ? +d[3] * 10000 + +d[2] * 100 + +d[1] : 0;
      if (dn && dn < limN) return;
      const p = placaNorm_(r[15]); if (!p) return;
      m[p] = m[p] || { dev: 0, ree: 0, nfs: [] };
      if (norm_(r[14])) m[p].motorista = norm_(r[14]);
      if (norm_(r[17])) m[p].perfil = norm_(r[17]);
      ultNF[norm_(r[11]) || ('L' + i)] = r;
    });
    Object.values(ultNF).forEach(r => {
      const p = placaNorm_(r[15]); if (!p || !m[p]) return;
      const sac = norm_(r[19]).toUpperCase(), nota = norm_(r[22]).toUpperCase(), st = norm_(r[6]).toUpperCase();
      const fin = sac.indexOf('FINALIZADO') === 0, ent = sac.indexOf('ENTREGUE') === 0;
      let t = null;
      if ((sac.indexOf('DEVOL') >= 0 || nota.indexOf('DEVOL') >= 0) && !fin) t = 'dev';
      else if ((sac.indexOf('REENTREG') >= 0 || nota.indexOf('REENTREG') >= 0 || st.indexOf('REENTREG') >= 0) && !fin && !ent) t = 'ree';
      if (!t) return;
      m[p][t]++; if (m[p].nfs.length < 8) m[p].nfs.push({ tipo: t, nf: norm_(r[11]), plano: norm_(r[9]), cliente: norm_(r[10]) });
    });
  }
  veiculosLer_().forEach(x => { const o = m[x.placa] || (m[x.placa] = { dev: 0, ree: 0, nfs: [] });
    o.motorista = x.motorista || o.motorista || ''; o.perfil = x.perfil || o.perfil || ''; o.status = x.status; });
  cachePut_('pt_placas', m, 600);
  return m;
}

/* ================= PASSAGEM DE BASTÃO ================= */
const ABA_BASTAO = 'PASSAGEM_BASTAO';
const CAB_BASTAO = ['ID','DATA_HORA_ENVIO','TURNO','TEMA','DE_EMAIL','DE_NOME','PARA_EMAIL','PARA_NOME',
  'CONTEUDO_JSON','RESUMO','STATUS','DATA_HORA_ACEITE','COMENTARIO_ACEITE','DE_ID','PARA_ID',
  'PARA2_EMAIL','PARA2_NOME','PARA2_ID','STATUS_P1','ACEITE_P1_EM','STATUS_P2','ACEITE_P2_EM','COMENTARIO_P1','COMENTARIO_P2'];
// PARA2_* = segundo recebedor (opcional). STATUS_P1/P2 = decisão de cada recebedor (vazio = PENDENTE); STATUS geral só vira ACEITO quando todos aceitam.
// DE_ID = pessoa que gravou (login por PIN); PARA_ID = pessoa que recebe. Linhas antigas sem ID usam os e-mails.
const TEMAS_BASTAO = ['PASSAGEM DE TURNO','SAC','PROGRAMAÇÃO']; // campos no objeto TEMAS do Index.html (SAC/PROGRAMAÇÃO: só leitura de registros antigos)
const TEMAS_ENVIO = ['PASSAGEM DE TURNO'];
const TURNOS_BASTAO = ['Dia','Noite']; // registros antigos (07h / 20h-22h) continuam legíveis
const STATUS_BASTAO = ['PENDENTE','ACEITO','ACEITO COM RESSALVA','DEVOLVIDO PARA CORREÇÃO'];
function urlApp_() { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } }
function linkAceite_(id) { const u = urlApp_(); return u ? u + '?id=' + encodeURIComponent(id) : ''; }

function bastaoSheet_() {
  const ss = SS_();
  let sh = ss.getSheetByName(ABA_BASTAO);
  if (!sh) {
    sh = ss.insertSheet(ABA_BASTAO, ss.getSheets().length); // no fim: não desloca outras abas
    sh.getRange(1, 1, 1, CAB_BASTAO.length).setValues([CAB_BASTAO]);
    sh.setFrozenRows(1);
    sh.protect().setDescription('PASSAGEM_BASTAO: somente o sistema grava').setWarningOnly(true);
  }
  migrarCab_(sh, CAB_BASTAO);
  return sh;
}
/** Acrescenta no fim do cabeçalho as colunas novas que faltarem (não mexe nas linhas existentes). */
function migrarCab_(sh, cab) {
  const n = sh.getLastColumn(), atual = n ? sh.getRange(1, 1, 1, n).getDisplayValues()[0].map(norm_) : [];
  if (atual.length >= cab.length && cab.every((c, i) => atual[i] === c)) return;
  for (let i = atual.length; i < cab.length; i++) {
    if (sh.getMaxColumns() < i + 1) sh.insertColumnsAfter(sh.getMaxColumns(), i + 1 - sh.getMaxColumns());
    sh.getRange(1, i + 1).setValue(cab[i]);
  }
}
function fmtDH_(v) { return (Object.prototype.toString.call(v) === '[object Date]') ? Utilities.formatDate(v, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : norm_(v); }
/** Só o remetente (login DE_EMAIL ou e-mail da pessoa "De"), e só enquanto PENDENTE ou DEVOLVIDO. */
/** Acesso mestre (gestão): pode editar, excluir e aceitar passagens de qualquer pessoa. Toda ação fica registrada com o nome dela. */
const MASTER_EMAILS = ['master.teste@teste'];
function master_(u) { return !!u && !!u.email && MASTER_EMAILS.indexOf(String(u.email).toLowerCase()) >= 0; }
function podeEditar_(b, u) { return !!b && b.status !== 'EXCLUIDO' && (master_(u) || (souRemetente_(b, u) && (b.status === 'PENDENTE' || b.status === 'DEVOLVIDO PARA CORREÇÃO'))); }
function checaEditavel_(b, u) {
  if (!b) throw new Error('Passagem não encontrada.');
  if (master_(u)) { if (b.status === 'EXCLUIDO') throw new Error('Esta passagem já foi excluída.'); return; }
  if (!souRemetente_(b, u)) throw new Error('Só quem enviou pode editar ou excluir esta passagem.');
  if (b.status !== 'PENDENTE' && b.status !== 'DEVOLVIDO PARA CORREÇÃO') throw new Error('Esta passagem já foi ' + b.status.toLowerCase() + ' e não pode mais ser editada nem excluída.');
}
/** Exclusão lógica: STATUS = EXCLUIDO (some de todas as listas) + linha em PASSAGEM_COMENTARIOS. */
function apiBastaoExcluir(token, id) {
  const u = usuarioPorToken_(token); id = norm_(id);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  try {
    const b = bastaoLerTodos_().find(x => x.id === id);
    if (b && b.status === 'EXCLUIDO') throw new Error('Esta passagem já foi excluída.');
    checaEditavel_(b, u);
    const sh = bastaoSheet_();
    if (norm_(sh.getRange(b.linha, 1).getValue()) !== id) throw new Error('A planilha mudou; recarregue e tente de novo.');
    sh.getRange(b.linha, 11, 1, 3).setValues([['EXCLUIDO', new Date(), 'Excluída por ' + u.nome + ' (' + (u.email || u.id) + ')']]);
    comentarioAdd_(id, u, '_STATUS', 'EXCLUÍDA por ' + u.nome + ' (status anterior: ' + b.status + ')');
    SpreadsheetApp.flush();
  } catch (e) { logErro_('apiBastaoExcluir', e, { id: id }); throw e; }
  finally { lock.releaseLock(); }
  return { ok: true };
}
function bastaoLer_() { return bastaoLerTodos_().filter(b => b.status !== 'EXCLUIDO'); }
function bastaoLerTodos_() {
  const sh = bastaoSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, CAB_BASTAO.length).getValues().map((r, i) => {
    let conteudo = {}; try { conteudo = JSON.parse(r[8] || '{}'); } catch (e) {}
    return { linha: i + 2, id: norm_(r[0]), envio: fmtDH_(r[1]), envioNum: r[1] instanceof Date ? r[1].getTime() : 0,
      dataIso: r[1] instanceof Date ? Utilities.formatDate(r[1], 'America/Sao_Paulo', 'yyyy-MM-dd') : '',
      turno: norm_(r[2]), tema: norm_(r[3]), deEmail: norm_(r[4]).toLowerCase(), deNome: norm_(r[5]),
      paraEmail: norm_(r[6]).toLowerCase(), paraNome: norm_(r[7]), conteudo: conteudo, resumo: String(r[9] || ''),
      status: norm_(r[10]) || 'PENDENTE', aceite: fmtDH_(r[11]), comentario: String(r[12] || ''),
      deId: norm_(r[13]), paraId: norm_(r[14]),
      para2Email: norm_(r[15]).toLowerCase(), para2Nome: norm_(r[16]), para2Id: norm_(r[17]),
      statusP1: norm_(r[18]), aceiteP1: fmtDH_(r[19]), statusP2: norm_(r[20]), aceiteP2: fmtDH_(r[21]),
      comentarioP1: String(r[22] || ''), comentarioP2: String(r[23] || '') };
  }).map(completarRecebedores_);
}
/** Campos derivados: recebedores[], paraNomes ("A e B"), aceitosN/totalRecebedores e texto "Aguardando 1 de 2". */
function completarRecebedores_(b) {
  const st = (s, geral) => s || (geral === 'PENDENTE' || geral === 'EXCLUIDO' || !geral ? 'PENDENTE' : geral); // linha antiga: decisão = STATUS geral
  const rs = [{ n: 1, id: b.paraId, nome: b.paraNome, email: b.paraEmail, status: st(b.statusP1, b.status), aceite: b.aceiteP1 || (b.statusP1 ? '' : (b.status !== 'PENDENTE' ? b.aceite : '')), comentario: b.comentarioP1 }];
  if (b.para2Id || b.para2Email || b.para2Nome)
    rs.push({ n: 2, id: b.para2Id, nome: b.para2Nome, email: b.para2Email, status: st(b.statusP2, b.status), aceite: b.aceiteP2, comentario: b.comentarioP2 });
  b.recebedores = rs; b.dois = rs.length > 1;
  b.paraNomes = rs.map(r => r.nome || r.email).join(' e ');
  b.totalRecebedores = rs.length;
  b.aceitosN = rs.filter(r => r.status === 'ACEITO' || r.status === 'ACEITO COM RESSALVA').length;
  b.aguardando = b.status === 'PENDENTE' ? (b.dois ? 'Aguardando ' + (rs.length - b.aceitosN) + ' de ' + rs.length + ' (' + rs.filter(r => r.status === 'PENDENTE').map(r => String(r.nome || r.email).split(' ')[0]).join(', ') + ')' : 'Aguardando aceite de ' + String(b.paraNome || '').split(' ')[0]) : '';
  return b;
}
function usuariosAtivos_() {
  const ls = usuariosLinhas_();
  return ls.filter(r => norm_(r[0]) && ['NAO', 'NÃO'].indexOf(norm_(r[3]).toUpperCase()) < 0)
    .map(r => ({ email: norm_(r[0]).toLowerCase(), nome: norm_(r[1]) || norm_(r[0]) }))
    .sort((a, b) => a.nome.localeCompare(b.nome));
}

/** Resumo leve para o badge da aba. */
function apiBastaoResumo(token) {
  const u = usuarioPorToken_(token), t = bastaoLer_();
  return { pendentesParaMim: t.filter(b => minhaVez_(b, u)).length,
    devolvidasParaMim: t.filter(b => souRemetente_(b, u) && b.status === 'DEVOLVIDO PARA CORREÇÃO').length };
}
/** Tela da passagem: usuários, pendentes para mim, enviados por mim pendentes/devolvidos e histórico filtrado. */
function apiBastaoInicio(token, f) {
  const u = usuarioPorToken_(token); f = f || {};
  const todos = bastaoLer_().sort((a, b) => (b.envioNum - a.envioNum) || (b.linha - a.linha)); // mais recentes primeiro; sem cache
  let hist = todos;
  if (f.data) hist = hist.filter(b => b.dataIso === f.data);
  if (f.tema) hist = hist.filter(b => b.tema === f.tema);
  if (f.status) hist = hist.filter(b => b.status === f.status);
  return {
    eu: u.id, euEmail: u.email, euNome: u.nome, perfil: u.perfil, usuarios: usuariosAtivos_(), pessoas: pessoasLer_(), temas: TEMAS_BASTAO, temasEnvio: TEMAS_ENVIO, turnos: TURNOS_BASTAO, statusLista: STATUS_BASTAO,
    url: urlApp_(),
    paraMim: todos.filter(b => minhaVez_(b, u)),
    enviadosPendentes: todos.filter(b => souRemetente_(b, u) && (b.status === 'PENDENTE' || b.status === 'DEVOLVIDO PARA CORREÇÃO')),
    recentes: todos.slice(0, 10), total: todos.length,
    historico: hist.slice(0, 200), totalHistorico: hist.length,
    placas: mapaPlacas_(), operacoes: operacoesLista_(),
  };
}
/**
 * Envia (ou reenvia após "Devolver para correção", com p.editId).
 * p = { turno, tema, deId, paraId (PESSOAS_PASSAGEM), para2Id? (2º recebedor opcional), conteudo:{..., _whatsapp com '{{LINK}}'}, resumo, editId? }
 */
function apiBastaoEnviar(token, p) {
  try { return bastaoEnviar_(usuarioPorToken_(token), p); }
  catch (e) { logErro_('apiBastaoEnviar', e, { turno: p && p.turno, deId: p && p.deId, paraId: p && p.paraId, para2Id: p && p.para2Id, editId: p && p.editId,
    tamanho: (() => { try { return JSON.stringify(p).length; } catch (x) { return -1; } })() }); throw e; }
}
/** Registra falhas na aba PASSAGEM_ERROS (criada se faltar) para diagnóstico. Nunca lança. */
function logErro_(onde, e, ctx) {
  try {
    const ss = SS_(); let sh = ss.getSheetByName('PASSAGEM_ERROS');
    if (!sh) { sh = ss.insertSheet('PASSAGEM_ERROS', ss.getSheets().length); sh.appendRow(['DATA_HORA','EMAIL','ONDE','ERRO','CONTEXTO']); }
    const em = _U ? (_U.nome + ' [' + _U.id + ']') : '';
    sh.appendRow([new Date(), em, onde, String((e && e.stack) || e).slice(0, 2000), JSON.stringify(ctx || {}).slice(0, 2000)]);
  } catch (x) { console.error(x); }
}
function bastaoEnviar_(u, p) {
  if (!p || TURNOS_BASTAO.indexOf(p.turno) < 0) throw new Error('Turno inválido.');
  if (TEMAS_ENVIO.indexOf(p.tema) < 0) throw new Error('Tema inválido.');
  const ativos = pessoasLer_().filter(x => x.ativo);
  const de = ativos.find(x => x.id === norm_(p.deId));
  if (!de) throw new Error('Escolha quem passa (cadastro de Pessoas).');
  const para = ativos.find(x => x.id === norm_(p.paraId));
  if (!para) throw new Error('Escolha quem recebe (cadastro de Pessoas).');
  let para2 = null;
  if (norm_(p.para2Id)) {
    para2 = ativos.find(x => x.id === norm_(p.para2Id));
    if (!para2) throw new Error('O 2º recebedor não está ativo no cadastro de Pessoas. Escolha de novo.');
    if (para2.id === para.id) throw new Error('O 2º recebedor precisa ser diferente do 1º.');
  }
  const paraNomes = para.nome + (para2 ? ' e ' + para2.nome : '');
  // De == Para é permitido (útil para teste); a tela sinaliza "mesma pessoa".
  let id, reenvio = false;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  try {
    const sh = bastaoSheet_();
    let linha, orig = null, statusAnt = '';
    if (p.editId) {
      const b = bastaoLer_().find(x => x.id === p.editId); // sempre por ID, relido dentro do lock
      checaEditavel_(b, u);
      id = b.id; linha = b.linha; reenvio = true; orig = b; statusAnt = b.status;
    } else {
      id = 'PB-' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyyMMdd-HHmmss') + '-' + Utilities.getUuid().slice(0, 4).toUpperCase();
      linha = sh.getLastRow() + 1;
    }
    const c = p.conteudo || {};
    delete c.faturamento;
    if (orig) c._edicoes = ((orig.conteudo && orig.conteudo._edicoes) || []).concat([{ em: fmtDH_(new Date()), por: u.email || u.id, nome: u.nome, statusAnterior: statusAnt }]).slice(-20);
    else delete c._edicoes; // campo removido
    c._de = { id: de.id, nome: de.nome, email: de.email, area: de.area };
    c._para = { id: para.id, nome: para.nome, email: para.email, area: para.area };
    if (para2) c._para2 = { id: para2.id, nome: para2.nome, email: para2.email, area: para2.area }; else delete c._para2;
    c._whatsapp = String(c._whatsapp || '').split('{{LINK}}').join(linkAceite_(id));
    const json = JSON.stringify(c);
    if (json.length > 45000) throw new Error('Conteúdo muito grande; resuma as observações.');
    const dataEnvio = orig ? (sh.getRange(linha, 2).getValue() || new Date()) : new Date(); // edição mantém data e login originais
    sh.getRange(linha, 1, 1, CAB_BASTAO.length).setValues([[id, dataEnvio, p.turno, p.tema,
      orig ? orig.deEmail : u.email, de.nome, para.email, para.nome, json, String(p.resumo || '').slice(0, 2000), 'PENDENTE', '', '',
      orig ? (orig.deId || u.id) : u.id, para.id,
      para2 ? para2.email : '', para2 ? para2.nome : '', para2 ? para2.id : '', 'PENDENTE', '', para2 ? 'PENDENTE' : '', '', '', '']]); // (re)envio/edição zera os aceites individuais
    comentarioAdd_(id, u, '_STATUS', !reenvio ? 'ENVIADA' : statusAnt === 'PENDENTE' ? 'EDITADA por ' + u.nome : 'REENVIADA após correção (editada por ' + u.nome + ')');
    SpreadsheetApp.flush();
    p.conteudo = c;
    try { CacheService.getScriptCache().removeAll(['pt_placas_n']); } catch (e) {} // PASSAGEM_BASTAO nunca é cacheada; limpa o resto por garantia
  } finally { lock.releaseLock(); }
  notificarN8n_(reenvio ? 'REENVIADA' : 'ENVIADA', { id: id, tema: p.tema, turno: p.turno, de: de.nome, para: paraNomes, resumo: String(p.resumo || ''),
    status: 'PENDENTE', texto: String(p.conteudo._whatsapp || ''), link: linkAceite_(id),
    destinatarios: [para].concat(para2 ? [para2] : []).map(x => ({ id: x.id, nome: x.nome, email: x.email })) });
  return { ok: true, id: id, de: de.nome, para: paraNomes, mesmaPessoa: de.id === para.id || !!(para2 && de.id === para2.id), link: linkAceite_(id) };
}
/**
 * Aceite/devolução. Só o recebedor escolhido (checado aqui).
 * acao: 'ACEITO' | 'RESSALVA' | 'DEVOLVER'  (compatível com a versão antiga: true = RESSALVA, false = ACEITO)
 */
function apiBastaoAceitar(token, id, acao, comentario) {
  const u = usuarioPorToken_(token);
  if (acao === true) acao = 'RESSALVA'; if (acao === false || !acao) acao = 'ACEITO';
  const novo = { ACEITO: 'ACEITO', RESSALVA: 'ACEITO COM RESSALVA', DEVOLVER: 'DEVOLVIDO PARA CORREÇÃO' }[acao];
  if (!novo) throw new Error('Ação inválida.');
  comentario = String(comentario || '').trim();
  if (acao !== 'ACEITO' && comentario.length < 3) throw new Error(acao === 'DEVOLVER' ? 'Explique o que precisa ser corrigido.' : 'Descreva a ressalva.');
  let b, geral, slot, evento;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  try {
    b = bastaoLer_().find(x => x.id === id);
    if (!b) throw new Error('Passagem não encontrada.');
    if (!podeAceitar_(b, u)) throw new Error('Só ' + b.paraNomes + (!b.dois && b.paraEmail ? ' (' + b.paraEmail + ')' : '') + ' pode aceitar esta passagem.');
    if (b.status !== 'PENDENTE') throw new Error('Esta passagem não está pendente (' + b.status + ').');
    slot = recebedorSlot_(b, u);
    const eu = b.recebedores[slot - 1];
    if (eu.status !== 'PENDENTE') throw new Error('Você já registrou sua decisão (' + eu.status + '). Aguardando ' + b.recebedores.filter(r => r.status === 'PENDENTE').map(r => r.nome).join(', ') + '.');
    const agora = new Date(), sh = bastaoSheet_();
    eu.status = novo; eu.comentario = comentario;
    // Decisão individual: STATUS_Pn / ACEITE_Pn_EM / COMENTARIO_Pn
    sh.getRange(b.linha, slot === 1 ? 19 : 21, 1, 2).setValues([[novo, agora]]);
    sh.getRange(b.linha, slot === 1 ? 23 : 24).setValue(comentario);
    // STATUS geral: devolução de qualquer um devolve; só aceito quando todos aceitaram
    if (novo === 'DEVOLVIDO PARA CORREÇÃO') geral = novo;
    else if (b.recebedores.every(r => r.status === 'ACEITO' || r.status === 'ACEITO COM RESSALVA'))
      geral = b.recebedores.some(r => r.status === 'ACEITO COM RESSALVA') ? 'ACEITO COM RESSALVA' : 'ACEITO';
    else geral = 'PENDENTE';
    if (geral !== 'PENDENTE') {
      const com = !b.dois ? comentario : b.recebedores.filter(r => r.comentario).map(r => r.nome + ': ' + r.comentario).join(' | ');
      sh.getRange(b.linha, 11, 1, 3).setValues([[geral, agora, com]]);
    }
    comentarioAdd_(id, u, '_STATUS', novo + (b.dois || eu.nome !== u.nome ? ' por ' + u.nome + (eu.nome !== u.nome ? ' (administradora, em nome de ' + eu.nome + ')' : '') : '') + (comentario ? ' — ' + comentario : '') +
      (b.dois && geral === 'PENDENTE' ? ' (aguardando ' + b.recebedores.filter(r => r.status === 'PENDENTE').map(r => r.nome).join(', ') + ')' : ''));
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  evento = geral === 'DEVOLVIDO PARA CORREÇÃO' ? 'DEVOLVIDA' : geral === 'PENDENTE' ? 'ACEITA_PARCIAL' : 'ACEITA';
  notificarN8n_(evento, { id: b.id, tema: b.tema, turno: b.turno, de: b.deNome, para: b.paraNomes, por: u.nome, resumo: b.resumo,
    status: geral, statusIndividual: novo, comentario: comentario, link: linkAceite_(b.id),
    faltam: b.recebedores.filter(r => r.status === 'PENDENTE').map(r => r.nome) });
  return { ok: true, status: geral, meuStatus: novo, aguardando: geral === 'PENDENTE' };
}

/* ---------- Comentários / marcações da página de Aceite (aba PASSAGEM_COMENTARIOS) ----------
 SECAO: nome da seção (ex. PROGRAMAÇÃO, SAC, GERAL) | '_STATUS' (histórico de status) | '_PEND:<item>' (Ciente/Feito/limpo) */
const ABA_COMENT = 'PASSAGEM_COMENTARIOS';
const CAB_COMENT = ['ID_PASSAGEM','DATA_HORA','EMAIL','NOME','SECAO','TEXTO','PESSOA_ID'];
function comentSheet_() {
  const ss = SS_();
  let sh = ss.getSheetByName(ABA_COMENT);
  if (!sh) {
    sh = ss.insertSheet(ABA_COMENT, ss.getSheets().length);
    sh.getRange(1, 1, 1, CAB_COMENT.length).setValues([CAB_COMENT]);
    sh.setFrozenRows(1);
    sh.protect().setDescription('PASSAGEM_COMENTARIOS: somente o sistema grava').setWarningOnly(true);
  }
  migrarCab_(sh, CAB_COMENT);
  return sh;
}
function comentarioAdd_(id, u, secao, texto) {
  const sh = comentSheet_();
  sh.getRange(sh.getLastRow() + 1, 1, 1, CAB_COMENT.length).setValues([[id, new Date(), u.email, u.nome, secao, String(texto).slice(0, 5000), u.id]]);
}
function comentariosDe_(id) {
  const sh = comentSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, CAB_COMENT.length).getValues().filter(r => norm_(r[0]) === id)
    .map(r => ({ quando: fmtDH_(r[1]), ts: r[1] instanceof Date ? r[1].getTime() : 0, email: norm_(r[2]).toLowerCase(), nome: norm_(r[3]), secao: norm_(r[4]), texto: String(r[5] || ''), pid: norm_(r[6]) }));
}
/** Remetente = pessoa que gravou (DE_ID) OU pessoa escolhida em "De". Linhas antigas: por e-mail. */
function souRemetente_(b, u) {
  const de = (b.conteudo && b.conteudo._de) || {};
  if (b.deId === u.id || (de.id && de.id === u.id)) return true;
  return !!u.email && (b.deEmail === u.email || norm_(de.email).toLowerCase() === u.email);
}
/** Só o recebedor indicado aceita: por PARA_ID; linhas antigas por PARA_EMAIL (ou id em _para). Sem nenhum dos dois: só ADMIN. */
function podeAceitar_(b, u) { return recebedorSlot_(b, u) > 0; }
/** 1 = 1º recebedor (regra antiga), 2 = 2º recebedor (PARA2_ID / PARA2_EMAIL), 0 = não é recebedor. */
function recebedorSlot_(b, u) {
  if (podeAceitarP1_(b, u)) return 1;
  if (b.para2Id ? b.para2Id === u.id : (b.para2Email && u.email && b.para2Email === u.email)) return 2;
  return slotMestre_(b, u);
}
/** Acesso mestre: decide pelo primeiro recebedor que ainda está PENDENTE (só enquanto a passagem está pendente). */
function slotMestre_(b, u) {
  if (!master_(u) || b.status !== 'PENDENTE' || !b.recebedores) return 0;
  const i = b.recebedores.findIndex(r => r.status === 'PENDENTE');
  return i < 0 ? 0 : i + 1;
}
/** Passagem PENDENTE em que EU ainda não registrei minha decisão. */
function minhaVez_(b, u) {
  if (b.status !== 'PENDENTE') return false;
  const n = recebedorSlot_(b, u);
  return n > 0 && (!b.recebedores || b.recebedores[n - 1].status === 'PENDENTE');
}
function podeAceitarP1_(b, u) {
  if (b.paraId) return b.paraId === u.id;
  const pa = (b.conteudo && b.conteudo._para) || {};
  if (pa.id && pa.id === u.id) return true;
  if (b.paraEmail) return !!u.email && b.paraEmail === u.email;
  return u.perfil === 'ADMIN';
}
function podeVer_(b, u) { return true; /* todos os usuários logados veem tudo */ } function podeVerAntigo_(b, u) { return souRemetente_(b, u) || podeAceitar_(b, u) || u.perfil === 'ADMIN' || u.perfil === 'SUPERVISOR'; }
/** Página de Aceite: passagem + comentários por seção + marcações de pendências + histórico de status. */
function apiPassagem(token, id) {
  const u = usuarioPorToken_(token);
  return passagem_(u, id);
}
function passagem_(u, id) {
  const b = bastaoLer_().find(x => x.id === id);
  if (!b) throw new Error('Passagem não encontrada: ' + id);
  if (!podeVer_(b, u)) throw new Error('Só quem enviou, quem recebeu ou supervisores podem abrir esta passagem.');
  const cs = comentariosDe_(id), marc = {};
  cs.filter(c => c.secao.indexOf('_PEND:') === 0).forEach(c => marc[c.secao.slice(6)] = { valor: c.texto, nome: c.nome, quando: c.quando });
  return { passagem: b, eu: u.id, euEmail: u.email, souRecebedor: podeAceitar_(b, u), minhaVez: minhaVez_(b, u), meuSlot: recebedorSlot_(b, u), souRemetente: souRemetente_(b, u), podeEditar: podeEditar_(b, u),
    comentarios: cs.filter(c => c.secao.charAt(0) !== '_'), status: cs.filter(c => c.secao === '_STATUS'),
    marcacoes: marc, link: linkAceite_(id) };
}
/** Comentário de remetente ou recebedor (ou supervisor) em uma seção ou no geral. */
function apiComentar(token, id, secao, texto) {
  const u = usuarioPorToken_(token);
  texto = String(texto || '').trim(); secao = norm_(secao || 'GERAL').toUpperCase();
  if (texto.length < 2) throw new Error('Escreva o comentário.');
  if (secao.charAt(0) === '_') throw new Error('Seção inválida.');
  const b = bastaoLer_().find(x => x.id === id);
  if (!b || !podeVer_(b, u)) throw new Error('Sem acesso a esta passagem.');
  comentarioAdd_(id, u, secao, texto);
  return passagem_(u, id);
}
/** Recebedor marca item de pendência como Ciente / Feito (valor '' limpa). */
function apiMarcarPend(token, id, item, valor) {
  const u = usuarioPorToken_(token);
  if (['', 'Ciente', 'Feito'].indexOf(valor) < 0) throw new Error('Valor inválido.');
  const b = bastaoLer_().find(x => x.id === id);
  if (!b) throw new Error('Passagem não encontrada.');
  if (!podeAceitar_(b, u)) throw new Error('Só o recebedor marca as pendências.');
  comentarioAdd_(id, u, '_PEND:' + norm_(item).slice(0, 80), valor);
  return passagem_(u, id);
}

/* ---------- Aviso WhatsApp via n8n (Propriedade do script N8N_WEBHOOK_URL; vazio = desligado) ---------- */
function notificarN8n_(evento, b) {
  try {
    const url = PropertiesService.getScriptProperties().getProperty('N8N_WEBHOOK_URL');
    if (!url) return;
    const dh = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm');
    const texto = ((evento === 'ENVIADA' || evento === 'REENVIADA') && b.texto) ? b.texto : evento === 'ENVIADA'
      ? '📋 *Passagem de bastão · ' + b.tema + '* (' + b.turno + ')\nDe: ' + b.de + '\nPara: ' + b.para +
        '\n' + (b.resumo || '') + '\n\nAguardando aceite no app Passagem de Turno.'
      : (evento === 'DEVOLVIDA' ? '↩️ *Passagem devolvida para correção*' : evento === 'ACEITA_PARCIAL' ? '☑️ *Passagem ' + String(b.statusIndividual || '').toLowerCase() + ' por ' + b.por + '*' : '✅ *Passagem ' + b.status.toLowerCase() + '*') + ' · ' + b.tema + ' (' + b.turno + ')\n' +
        (b.por || b.para) + (evento === 'DEVOLVIDA' ? ' devolveu a passagem de ' : ' aceitou a passagem de ') + b.de +
        (evento === 'ACEITA_PARCIAL' && b.faltam && b.faltam.length ? '\nAguardando aceite de ' + b.faltam.join(', ') : '') +
        (b.comentario ? '\nComentário: ' + b.comentario : '') + '\n' + dh + (b.link ? '\n🔗 ' + b.link : '');
    UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ evento: evento, id: b.id, tema: b.tema, turno: b.turno, de: b.de, para: b.para,
        resumo: b.resumo || '', texto: texto, status: b.status, data_hora: dh, comentario: b.comentario || '', link: b.link || '',
        por: b.por || '', status_individual: b.statusIndividual || '', faltam: b.faltam || [], destinatarios: b.destinatarios || [] }) });
  } catch (e) { console.error('Falha no aviso n8n (' + evento + '): ' + e); } // nunca bloqueia o salvamento
}

/* ================= PESSOAS (cadastro de quem passa / recebe) ================= */
const ABA_PESSOAS = 'PESSOAS_PASSAGEM';
const CAB_PESSOAS = ['ID','NOME','EMAIL','AREA','ATIVO','ATUALIZADO_EM','ATUALIZADO_POR','PIN','PIN_DEFINIDO','OPERACOES'];
// OPERACOES (v14, coluna J, no fim): operações/clientes que a pessoa cuida, separadas por " | " (ficha de Programação/Operação).
// PIN = hash SHA-256 com sal (nunca o número). PIN_DEFINIDO = SIM quando a pessoa já criou o PIN pessoal; senão vale o PIN inicial 0000.
const AREAS_PESSOAS = ['OPERAÇÃO','SAC','GESTÃO','PROGRAMAÇÃO'];
function areaNorm_(v) { const a = norm_(v).toUpperCase(); return a === 'OPERACAO' ? 'OPERAÇÃO' : a === 'GESTAO' ? 'GESTÃO' : a === 'PROGRAMACAO' ? 'PROGRAMAÇÃO' : a; }
function pessoasSheet_() {
  const ss = SS_();
  let sh = ss.getSheetByName(ABA_PESSOAS);
  if (!sh) {
    sh = ss.insertSheet(ABA_PESSOAS, ss.getSheets().length);
    sh.getRange(1, 1, 1, CAB_PESSOAS.length).setValues([CAB_PESSOAS]);
    sh.setFrozenRows(1);
    // Semente: usuários ativos da aba USUARIOS (podem ser editados/desativados depois no app).
    try {
      const ls = SS_().getSheetByName(CFG.ABA_USUARIOS).getDataRange().getDisplayValues().slice(1)
        .filter(r => norm_(r[0]) && ['NAO', 'NÃO'].indexOf(norm_(r[3]).toUpperCase()) < 0);
      const agora = new Date();
      const rows = ls.map((r, i) => ['P-' + String(i + 1).padStart(4, '0'), norm_(r[1]) || norm_(r[0]).split('@')[0], norm_(r[0]).toLowerCase(),
        /PROG/i.test(r[2]) ? 'PROGRAMAÇÃO' : /ADMIN|GEST/i.test(r[2]) ? 'GESTÃO' : /OPER/i.test(r[2]) ? 'OPERAÇÃO' : 'SAC', 'SIM', agora, 'importado de USUARIOS']);
      if (rows.length) sh.getRange(2, 1, rows.length, 7).setValues(rows);
    } catch (e) {}
  }
  migrarCab_(sh, CAB_PESSOAS);
  return sh;
}
function pessoasLer_() {
  const sh = pessoasSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, CAB_PESSOAS.length).getValues().map((r, i) => ({
    linha: i + 2, id: norm_(r[0]), nome: norm_(r[1]), email: norm_(r[2]).toLowerCase(), area: (function (a) { a = areaNorm_(r[3]) || 'SAC'; return AREAS_REMOVIDAS[a] || a; })(),
    ativo: ['NAO', 'NÃO', 'N', 'FALSE'].indexOf(norm_(r[4]).toUpperCase()) < 0,
    pinDefinido: norm_(r[8]).toUpperCase() === 'SIM' && !!norm_(r[7]), // hash fica na planilha; só o indicador vai para a tela
    operacoes: String(r[9] || '').split('|').map(norm_).filter(Boolean) }))
    .filter(x => x.id && x.nome).sort((a, b) => a.nome.localeCompare(b.nome));
}
function pinHash_(linha) { return norm_(pessoasSheet_().getRange(linha, 8).getValue()); }
function pinGravar_(pid, hash, definido, por) {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  try {
    const p = pessoasLer_().find(x => x.id === pid); if (!p) throw new Error('Pessoa não encontrada.');
    const sh = pessoasSheet_();
    sh.getRange(p.linha, 6, 1, 4).setValues([[new Date(), por, hash, definido]]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}
/** Só ADMIN/GESTÃO: volta o PIN da pessoa para 0000 e obriga a criar um novo no próximo login. */
function apiPessoaResetarPin(token, id) {
  const u = usuarioPorToken_(token);
  if (u.perfil !== 'ADMIN') throw new Error('Só a gestão pode resetar PIN.');
  pinGravar_(norm_(id), '', 'NÃO', u.nome + ' (reset de PIN)');
  const pr = PropertiesService.getScriptProperties(), px = pessoasLer_().find(x => x.id === norm_(id));
  pr.deleteProperty('LK_' + norm_(id)); if (px && px.email) pr.deleteProperty(chaveBloqueio_(px.email));
  return apiPessoas(token);
}
function apiPessoas(token) { const u = usuarioPorToken_(token); return { pessoas: pessoasLer_(), areas: AREAS_PESSOAS, admin: u.perfil === 'ADMIN', operacoes: operacoesLista_() }; }
/** Qualquer usuário logado (PIN) cadastra/edita/(des)ativa. p = { id?, nome, email, area, ativo } */
function apiPessoaSalvar(token, p) {
  const u = usuarioPorToken_(token); p = p || {};
  if (u.perfil !== 'ADMIN') throw new Error('Só a gestão pode cadastrar ou editar pessoas.');
  const nome = norm_(p.nome), email = norm_(p.email).toLowerCase(), area = (function (a) { a = areaNorm_(p.area); return AREAS_REMOVIDAS[a] || a; })();
  if (nome.length < 2) throw new Error('Informe o nome.');
  if (!email) throw new Error('Informe o e-mail (ele é usado no login).');
  if (!EMAIL_RE.test(email) || email.length > 254) throw new Error('E-mail inválido.');
  if (AREAS_PESSOAS.indexOf(area) < 0) throw new Error('Área inválida.');
  const ops = (Array.isArray(p.operacoes) ? p.operacoes : []).map(norm_).filter(Boolean).map(x => x.replace(/\|/g, '/').slice(0, 60))
    .filter((x, i, a) => a.indexOf(x) === i).slice(0, 20);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  try {
    const sh = pessoasSheet_(), todas = pessoasLer_();
    if (todas.some(x => x.id !== p.id && x.nome.toLowerCase() === nome.toLowerCase())) throw new Error('Já existe uma pessoa com esse nome.');
    if (todas.some(x => x.id !== p.id && x.email && x.email.toLowerCase() === email)) throw new Error('Esse e-mail já está em outra pessoa.');
    let linha, id = norm_(p.id);
    if (id) { const x = todas.find(y => y.id === id); if (!x) throw new Error('Pessoa não encontrada.'); linha = x.linha; }
    else { id = 'P-' + Utilities.getUuid().slice(0, 8).toUpperCase(); linha = sh.getLastRow() + 1; }
    sh.getRange(linha, 1, 1, 7).setValues([[id, nome, email, area, p.ativo === false ? 'NÃO' : 'SIM', new Date(), u.email || u.nome]]); // colunas PIN não são tocadas
    if (p.operacoes !== undefined) sh.getRange(linha, 10).setValue(ops.join(' | ')); // OPERACOES (coluna J)
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return apiPessoas(token);
}

/* ================= EXPORTAR EXCEL (acréscimo; só leitura) ================= */
/** Linhas para o relatório em Excel. Só lê PASSAGEM_BASTAO (nunca PESSOAS_PASSAGEM/PINs). Qualquer usuário logado já vê todas as passagens (podeVer_). */
function apiBastaoExportar(token, f) {
  const u = usuarioPorToken_(token); f = f || {};
  const t = x => String(x == null ? '' : x);
  const lista = x => (x || []).map(i => (i.cliente ? i.cliente + ' · ' : '') + (i.plano || '') + (i.motivo ? ' – ' + i.motivo : '')).join('\n');
  let tudo = bastaoLer_().sort((a, b) => (b.envioNum - a.envioNum) || (b.linha - a.linha));
  if (f.status) tudo = tudo.filter(b => b.status === f.status);
  const cab = ['ID','Data/hora envio','Turno','Tema','De','Para','Status geral','Recebedor 1','Decisão 1','Em 1','Comentário 1','Recebedor 2','Decisão 2','Em 2','Comentário 2',
    'Data da programação','Total de planos','Planos programados','Carregados','Pendentes de carregamento','Impactados e motivo','Cancelados e motivo','SAC','Reentregas','Pendências próximo turno','Observações','Link',
    // v14 (fichas por setor) — sempre no FIM para não deslocar as 27 colunas anteriores
    'Setor (ficha)','Operações','Total veículos','Veículos indisponíveis','Veículos ofertados para o cliente','Veículos programados','Veículos carregados','Veículos aguardando carregamento','Veículos marcados','SAC: status atualizados no turno'];
  const linhas = tudo.map(b => {
    const c = b.conteudo || {}, r1 = b.recebedores[0] || {}, r2 = b.recebedores[1] || {}, p = c.pendencias || {};
    const sac = (c.sac || []).filter(x => x.plano || x.placa || x.motorista).map(x => [x.plano, x.motorista, x.placa, x.situacao, x.ocorrencia].filter(Boolean).join(' / ')).join('\n');
    const ree = (c.reentregas || []).map(x => [x.data, x.cliente, x.motorista_plano, x.situacao].filter(Boolean).join(' · ')).join('\n');
    const pend = (p.itens || []).concat(p.outra ? ['Outra: ' + p.outra] : []).join('\n');
    return [b.id, b.envio, b.turno, b.tema, b.deNome, b.paraNomes, b.status, r1.nome, r1.status, r1.aceite, t(r1.comentario), r2.nome || '', r2.nome ? r2.status : '', r2.aceite || '', r2.comentario || '',
      t(c.data_prog), t(c.total_planos), t(c.planos_programados), t(c.carregados), t(c.pend_carreg), lista(c.impactados), lista(c.cancelados), sac, ree, pend, t(c.obs), linkAceite_(b.id)]
      .concat(colsSetor_(c));
  });
  return { cab: cab, linhas: linhas, geradoPor: u.nome, geradoEm: fmtDH_(new Date()) };
}

/* ================= v14 · FICHAS POR SETOR =================
 * A ficha muda conforme a ÁREA de quem passa (Pessoas): SAC, Programação, Operação ou Gestão.
 * Tudo novo vai dentro do CONTEUDO_JSON (nenhuma coluna nova em PASSAGEM_BASTAO). Pessoas ganhou OPERACOES (coluna J, no fim).
 * Fonte (planilha oficial ROTEIRIZAÇÃO 2026): aba SAC RESPONSAVEL (1ª linha = SAC; abaixo = motoristas de cada um),
 * abas de clientes em SAC_ABAS (só a coluna de status de cada aba é gravada, linha a linha, pelo SAC responsável) e aba GERENCIAMENTO DE RISCO (motoristas ativos por operação).
 * Propriedades do script opcionais: FONTE_PLANILHA_ID, MOTORISTAS_PLANILHA_ID, MOTORISTAS_ABA. */
const FONTE_ID = 'FONTE-TESTE'; 
const ABAS_MOTORISTAS = ['GERENCIAMENTO DE RISCO', 'MOTORISTAS MANDALOG', 'MOTORISTAS ATIVOS']; // 1ª que existir; o cabeçalho é achado nas 10 primeiras linhas
const ABA_SAC_RESP = 'SAC RESPONSAVEL', ABA_SAC_LOG = 'PASSAGEM_SAC_LOG';
const CAB_SAC_LOG = ['DATA_HORA','PESSOA_ID','NOME','LINHA','NF','PLANO','CLIENTE','MOTORISTA','STATUS_ANTES','STATUS_DEPOIS','ABA'];
const OPERACOES_PADRAO = ['3C BAURU / FLORA BAURU','ARCOR','CAFÉ 3C - GLP','CAFÉ 3C - SJC','CAFÉ 3C - SUMARÉ','FLORA','FLORA BAURU','MANDALOG - DEDICADO','SUPPLEY'];
const SAC_FINAL = ['ENTREGUE','FINALIZADO','DEVOLUÇÃO','DEVOLUCAO'];
const SAC_DIAS_MAX = 30;
function prop_(k) { try { return PropertiesService.getScriptProperties().getProperty(k) || ''; } catch (e) { return ''; } }
let _FS = null;
function FS_() { return _FS || (_FS = SpreadsheetApp.openById(prop_('FONTE_PLANILHA_ID') || FONTE_ID)); }
const semAc_ = v => norm_(v).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
const toks_ = v => semAc_(v).replace(/[^A-Z0-9 ]/g, ' ').split(' ').filter(Boolean);

/* ---------- Motoristas ativos por operação (Programação / Operação) ---------- */
function abaMotoristas_() {
  const idx = prop_('MOTORISTAS_PLANILHA_ID'), ss = idx ? SpreadsheetApp.openById(idx) : FS_();
  const alvos = (prop_('MOTORISTAS_ABA') ? [prop_('MOTORISTAS_ABA')] : ABAS_MOTORISTAS).map(semAc_);
  return ss.getSheets().find(s => alvos.indexOf(semAc_(s.getName())) >= 0) || null;
}
/** Lê por NOME do cabeçalho (não por posição): OPERAÇÃO, STATUS, MOTORISTA, PLACA 1, PLACA 2, PERFIL VEICULO. Só STATUS = ATIVO. */
function motoristasLer_() {
  const hit = cacheGet_('pt_motoristas'); if (hit) return hit;
  const out = { ok: false, aba: '', lista: [], operacoes: [], aviso: '' };
  try {
    const sh = abaMotoristas_();
    if (!sh) out.aviso = 'Aba "GERENCIAMENTO DE RISCO" não encontrada na planilha ROTEIRIZAÇÃO 2026.';
    else {
      out.aba = sh.getName();
      const v = sh.getDataRange().getDisplayValues();
      const hi = v.slice(0, 10).findIndex(r => r.some(c => semAc_(c) === 'MOTORISTA') && r.some(c => semAc_(c).indexOf('OPERACAO') === 0));
      if (hi < 0) out.aviso = 'Na aba ' + out.aba + ' faltam os cabeçalhos MOTORISTA e OPERAÇÃO.';
      else {
        const h = v[hi].map(semAc_), col = ns => { for (const n of ns) { const i = h.findIndex(x => x === n); if (i >= 0) return i; } for (const n of ns) { const i = h.findIndex(x => x.indexOf(n) === 0); if (i >= 0) return i; } return -1; };
        const cOp = col(['OPERACAO']), cSt = col(['STATUS']), cMot = col(['MOTORISTA']), cP1 = col(['PLACA 1', 'PLACA']), cP2 = col(['PLACA 2']), cPf = col(['PERFIL VEICULO', 'PERFIL DO VEICULO', 'TIPO VEICULO']);
        const g = (r, i) => i >= 0 ? norm_(r[i]) : '';
        const ops = {};
        v.slice(hi + 1).forEach(r => {
          const mot = g(r, cMot), p1 = placaNorm_(g(r, cP1)), op = g(r, cOp).toUpperCase();
          if (!mot && !p1) return;
          if (op) ops[op] = 1;
          if (cSt >= 0 && semAc_(g(r, cSt)) !== 'ATIVO') return;
          out.lista.push({ id: p1 || ('M:' + semAc_(mot)), placa: p1, placa2: placaNorm_(g(r, cP2)), motorista: mot, perfil: g(r, cPf), operacao: op || 'SEM OPERAÇÃO' });
        });
        out.operacoes = Object.keys(ops).sort();
        out.ok = true;
      }
    }
  } catch (e) { out.aviso = 'Não consegui ler a aba de motoristas: ' + (e && e.message || e); }
  cachePut_('pt_motoristas', out, 600);
  return out;
}
function operacoesLista_() {
  const m = motoristasLer_(), s = {};
  OPERACOES_PADRAO.concat(m.operacoes || []).forEach(x => { if (x) s[norm_(x).toUpperCase()] = 1; });
  pessoasLer_().forEach(p => (p.operacoes || []).forEach(x => s[norm_(x).toUpperCase()] = 1));
  return Object.keys(s).sort();
}
/** Ficha de Programação/Operação: veículos ATIVOS (o navegador filtra pelas operações escolhidas). */
function apiVeiculos(token) { usuarioPorToken_(token); return motoristasLer_(); }

/* ---------- SAC responsável: entregas dos motoristas de cada SAC + status ---------- */
function sacMapa_() {
  const hit = cacheGet_('pt_sacmapa'); if (hit) return hit;
  const sh = FS_().getSheetByName(ABA_SAC_RESP), m = {};
  if (sh && sh.getLastRow() >= 1) {
    const v = sh.getDataRange().getDisplayValues();
    v[0].forEach((h, j) => { const k = semAc_(h); if (k) m[k] = v.slice(1).map(r => norm_(r[j])).filter(Boolean); });
  }
  cachePut_('pt_sacmapa', m, 600);
  return m;
}
function osa_(a, b) { // distância de edição com transposição (JONH ~ JOHN)
  const d = []; for (let i = 0; i <= a.length; i++) { d[i] = [i]; } for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) {
    d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d[i][j] = Math.min(d[i][j], d[i - 2][j - 2] + 1);
  }
  return d[a.length][b.length];
}
/** "EDILSON BENTO" casa com "EDILSON DA SILVA BENTO": toda palavra (3+ letras) do nome curto aparece no nome completo. */
function motoristaCasa_(curto, completo) {
  const a = toks_(curto).filter(t => t.length >= 3), b = toks_(completo);
  if (!a.length || !b.length) return false;
  if (a[0] !== b[0] && !(a[0].length >= 4 && osa_(a[0], b[0]) <= 1)) return false; // 1º nome tem que bater
  return a.every(t => b.some(x => x === t || (t.length >= 4 && x.indexOf(t) === 0) || (t.length >= 4 && osa_(t, x) <= 1)));
}
/** Coluna da aba SAC RESPONSAVEL da pessoa: cabeçalho = 1º nome (sem acento) ou nome completo. */
function sacChaveDe_(nome, mapa) {
  const ks = Object.keys(mapa), t = toks_(nome);
  return ks.find(k => k === semAc_(nome)) || ks.find(k => toks_(k).every(x => t.indexOf(x) >= 0)) || '';
}
/* Abas de clientes da planilha ROTEIRIZAÇÃO 2026 que o SAC acompanha. Colunas achadas pelo NOME do cabeçalho (linha 1), nunca pela posição.
 * status = coluna que o SAC atualiza em cada aba. Para incluir outra aba: acrescente uma linha aqui. */
const SAC_ABAS = [
  { aba: 'CAFÉ-GRU', cli: 'CAFÉ 3C · GRU', status: ['STATUS SAC'] },
  { aba: 'CAFÉ - SJC', cli: 'CAFÉ 3C · SJC', status: ['STATUS SAC'] },
  { aba: 'CAFÉ-ITA', cli: 'CAFÉ 3C · ITA', status: ['STATUS SAC'] },
  { aba: 'CAFÉ - SUMARÉ', cli: 'CAFÉ 3C · SUMARÉ', status: ['STATUS NOTA'] },
  { aba: 'CAFÉ-AGUDOS (BAURU)', cli: 'CAFÉ 3C · AGUDOS', status: ['STATUS NOTA'] },
  { aba: 'ARCOR', cli: 'ARCOR', status: ['STATUS ENTREGA'] },
  { aba: 'SUPPLEY', cli: 'SUPPLEY', status: ['STATUS ENTREGA'] },
  { aba: 'FLORA BASE', cli: 'FLORA', status: ['STATUS ENTREGA'] },
  { aba: 'FLORA BAURU', cli: 'FLORA BAURU', status: ['STATUS ENTREGA'] },
  { aba: 'NADIR DISTRIBUIÇÃO', cli: 'NADIR', status: ['STATUS ENTREGA'] },
  { aba: 'WINNER/BANGTOYS DISTRIBUIÇÃO', cli: 'WINNER/BANGTOYS · DISTRIB.', status: ['STATUS ENTREGA'] },
  { aba: 'WINNER/BANGTOYS ARMAZENAGEM', cli: 'WINNER/BANGTOYS · ARMAZ.', status: ['STATUS ENTREGA'] }];
const SAC_CAMPOS = { data: ['DATA SAIDA', 'SAIDA', 'DATA', 'ENTRADA'], mot: ['MOTORISTA'], placa: ['PLACA'], nf: ['NF', 'NOTA FISCAL', 'NOTA', 'NOTAS FISCAIS'],
  plano: ['PLANO', 'INSTRUCAO', 'OC', 'PEDIDO', 'MANIFESTO'], cliente: ['CLIENTE'], cidade: ['CIDADE', 'DESTINO'] };
const SAC_CAUDA = 3000;
/** Cabeçalho da aba (por nome). Devolve { sh, ix:{campo:coluna0}, st:coluna0 } ou { erro }. */
function sacAbaInfo_(cfg) {
  const sh = FS_().getSheetByName(cfg.aba);
  if (!sh) return { erro: 'Aba "' + cfg.aba + '" não encontrada.' };
  const h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0].map(semAc_), ix = {};
  const acha = ns => { for (const n of ns) { const i = h.indexOf(n); if (i >= 0) return i; } return -1; };
  Object.keys(SAC_CAMPOS).forEach(k => ix[k] = acha(SAC_CAMPOS[k]));
  const st = acha(cfg.status);
  const falta = [ix.data < 0 ? 'data' : '', ix.mot < 0 ? 'MOTORISTA' : '', st < 0 ? cfg.status[0] : '', (ix.nf < 0 && ix.plano < 0) ? 'NF/plano' : ''].filter(Boolean);
  if (falta.length) return { erro: 'Aba "' + cfg.aba + '": não achei no cabeçalho ' + falta.join(', ') + '. Nada foi lido/gravado nela.' };
  return { sh: sh, ix: ix, st: st };
}
function sacOpcoes_(info, cfg) {
  const ch = 'pt_sacopc_' + cfg.aba.replace(/\W/g, ''), hit = cacheGet_(ch); if (hit) return hit;
  const sh = info.sh, ult = sh.getLastRow(); let ops = [];
  [ult, ult - 30, ult - 200, 2].filter(r => r >= 2).some(r => {
    try { const dv = sh.getRange(r, info.st + 1).getDataValidation();
      if (dv) { const t = dv.getCriteriaType(), vs = dv.getCriteriaValues();
        if (t === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) ops = (vs[0] || []).map(String);
        else if (t === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) ops = vs[0].getDisplayValues().map(x => x[0]); } } catch (e) {}
    return ops.filter(x => norm_(x)).length > 0; });
  ops = ops.filter(x => norm_(x));
  const lista = ops.length > 0;
  if (!lista) { const ini = Math.max(2, ult - 3000), s = {};
    sh.getRange(ini, info.st + 1, ult - ini + 1, 1).getDisplayValues().forEach(r => { if (norm_(r[0])) s[r[0]] = 1; }); ops = Object.keys(s).sort().slice(0, 60); }
  const o = { opcoes: ops, daValidacao: lista };
  cachePut_(ch, o, 300);
  return o;
}
const sacFinal_ = st => SAC_FINAL.some(f => semAc_(st).indexOf(semAc_(f)) === 0);
/** Entregas de TODOS os clientes (abas em SAC_ABAS) dos motoristas do SAC. f = { sac?: nome (só gestão escolhe outro), dias? (1..30), abas?: [nomes] }. */
function apiSacMinhas(token, f) {
  const u = usuarioPorToken_(token); f = f || {};
  const mapa = sacMapa_(), adm = u.perfil === 'ADMIN';
  const chave = adm && f.sac ? (mapa[semAc_(f.sac)] ? semAc_(f.sac) : sacChaveDe_(f.sac, mapa)) : sacChaveDe_(u.nome, mapa);
  const base = { sacs: Object.keys(mapa), sac: chave, motoristas: chave ? mapa[chave] : [], itens: [], finalizadas: 0, opcoes: {}, clientes: [], avisos: [], podeGravar: false };
  if (!chave) { base.aviso = 'Seu nome (' + u.nome + ') não aparece no cabeçalho da aba SAC RESPONSAVEL.'; return base; }
  if (!adm && u.perfil !== 'SAC') base.aviso = 'Só o SAC (ou a gestão) atualiza o status.';
  const dias = Math.min(SAC_DIAS_MAX, Math.max(1, Number(f.dias) || 7)), sel = Array.isArray(f.abas) && f.abas.length ? f.abas : null;
  const lim = new Date(); lim.setDate(lim.getDate() - dias);
  const limN = Number(Utilities.formatDate(lim, 'America/Sao_Paulo', 'yyyyMMdd')), casa = {}, porCli = {};
  SAC_ABAS.forEach(cfg => {
    if (sel && sel.indexOf(cfg.aba) < 0) return;
    const info = sacAbaInfo_(cfg);
    if (info.erro) { base.avisos.push(info.erro); return; }
    const ix = info.ix, cols = Object.keys(ix).map(k => ix[k]).concat([info.st]).filter(i => i >= 0), c0 = Math.min.apply(null, cols), c1 = Math.max.apply(null, cols);
    const ult = info.sh.getLastRow(), ini = Math.max(2, ult - SAC_CAUDA + 1); if (ult < ini) return;
    const v = info.sh.getRange(ini, c0 + 1, ult - ini + 1, c1 - c0 + 1).getDisplayValues(), g = (r, i) => i >= 0 ? norm_(r[i - c0]) : '';
    let opc = null;
    v.forEach((r, i) => {
      const d = g(r, ix.data).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/), dn = d ? +d[3] * 10000 + +d[2] * 100 + +d[1] : 0;
      if (!dn || dn < limN) return;
      const mot = g(r, ix.mot); if (!mot) return;
      if (casa[mot] === undefined) casa[mot] = base.motoristas.some(m => motoristaCasa_(m, mot));
      if (!casa[mot]) return;
      const st = g(r, info.st);
      if (sacFinal_(st)) { base.finalizadas++; return; }
      if (!opc) opc = sacOpcoes_(info, cfg);
      base.itens.push({ aba: cfg.aba, cli: cfg.cli, linha: ini + i, data: d[0], plano: g(r, ix.plano), cliente: g(r, ix.cliente), nf: g(r, ix.nf), cidade: g(r, ix.cidade), motorista: mot, placa: placaNorm_(g(r, ix.placa)), status: st });
      porCli[cfg.aba] = (porCli[cfg.aba] || 0) + 1;
    });
    if (opc) base.opcoes[cfg.aba] = opc.opcoes;
  });
  base.clientes = SAC_ABAS.filter(c => porCli[c.aba]).map(c => ({ aba: c.aba, cli: c.cli, n: porCli[c.aba] }));
  base.itens.sort((a, b) => a.cli.localeCompare(b.cli) || a.motorista.localeCompare(b.motorista) || a.plano.localeCompare(b.plano) || a.linha - b.linha);
  if (base.itens.length > 400) { base.cortado = base.itens.length; base.itens = base.itens.slice(0, 400); }
  base.podeGravar = adm || u.perfil === 'SAC';
  base.dias = dias;
  return base;
}
/** Grava SÓ a célula de status daquela aba/linha, depois de conferir NF/plano/motorista na mesma linha. p = { aba, linha, nf, plano, status } */
function apiSacStatus(token, p) {
  const u = usuarioPorToken_(token); p = p || {};
  if (u.perfil !== 'ADMIN' && u.perfil !== 'SAC') throw new Error('Só o SAC (ou a gestão) atualiza o status.');
  const cfg = SAC_ABAS.find(c => c.aba === p.aba); if (!cfg) throw new Error('Aba não permitida.');
  const linha = Number(p.linha), novo = String(p.status == null ? '' : p.status);
  if (!(linha >= 2)) throw new Error('Linha inválida.');
  if (!norm_(novo)) throw new Error('Escolha o status.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  let antes, r, info, ix;
  try {
    info = sacAbaInfo_(cfg); if (info.erro) throw new Error(info.erro + ' Nada foi gravado.');
    ix = info.ix;
    const o = sacOpcoes_(info, cfg);
    if (o.daValidacao && o.opcoes.indexOf(novo) < 0) throw new Error('Status fora da lista da planilha.');
    r = info.sh.getRange(linha, 1, 1, info.sh.getLastColumn()).getDisplayValues()[0];
    const g = i => i >= 0 ? norm_(r[i]) : '';
    if (g(ix.nf) !== norm_(p.nf) || g(ix.plano) !== norm_(p.plano)) throw new Error('A planilha mudou (a NF não está mais nessa linha). Recarregue a lista e tente de novo.');
    if (u.perfil !== 'ADMIN') {
      const mapa = sacMapa_(), k = sacChaveDe_(u.nome, mapa);
      if (!k || !(mapa[k] || []).some(m => motoristaCasa_(m, g(ix.mot)))) throw new Error('Este motorista não está na sua lista em SAC RESPONSAVEL.');
    }
    const cel = info.sh.getRange(linha, info.st + 1);
    if (cel.getFormula()) throw new Error('A célula de status desta linha tem fórmula; não foi alterada.');
    antes = r[info.st];
    cel.setValue(novo);
    SpreadsheetApp.flush();
    try { sacLog_([new Date(), u.id, u.nome, linha, g(ix.nf), g(ix.plano), g(ix.cliente), g(ix.mot), antes, novo, cfg.aba]); } catch (e) { logErro_('sacLog_', e, { linha: linha }); }
  } catch (e) { logErro_('apiSacStatus', e, { aba: p.aba, linha: linha, nf: p.nf, status: novo }); throw e; }
  finally { lock.releaseLock(); }
  const g2 = i => i >= 0 ? norm_(r[i]) : '';
  return { ok: true, aba: cfg.aba, cli: cfg.cli, linha: linha, nf: g2(ix.nf), plano: g2(ix.plano), cliente: g2(ix.cliente), motorista: g2(ix.mot), antes: antes, status: novo, final: sacFinal_(novo), em: fmtDH_(new Date()), por: u.nome };
}
/** Auditoria das gravações de STATUS SAC: aba PASSAGEM_SAC_LOG na planilha do app (criada sozinha no fim). */
function sacLog_(linha) {
  const ss = SS_(); let sh = ss.getSheetByName(ABA_SAC_LOG);
  if (!sh) { sh = ss.insertSheet(ABA_SAC_LOG, ss.getSheets().length); sh.getRange(1, 1, 1, CAB_SAC_LOG.length).setValues([CAB_SAC_LOG]); sh.setFrozenRows(1);
    sh.protect().setDescription('PASSAGEM_SAC_LOG: somente o sistema grava').setWarningOnly(true); }
  sh.getRange(sh.getLastRow() + 1, 1, 1, CAB_SAC_LOG.length).setValues([linha]);
}
/** Colunas novas do Excel (no fim). */
function colsSetor_(c) {
  const t = x => String(x == null ? '' : x), v = c.veiculos || {}, k = v.cont || {};
  const veic = (v.lista || []).map(x => [x.status, x.placa + (x.placa2 ? '/' + x.placa2 : ''), x.motorista, x.operacao].filter(Boolean).join(' · ')).join('\n');
  const sacs = (c.sac_status || []).map(x => [x.cli, x.nf ? 'NF ' + x.nf : '', x.plano, x.cliente, x.motorista, (x.antes || '—') + ' → ' + x.status, x.em].filter(Boolean).join(' · ')).join('\n');
  return [t(c.setor), (v.ops || []).join(', '), t(k.total), t(k.indisp), t(k.ofert), t(k.prog), t(k.carreg), t(k.aguard), veic, sacs];
}

/* ================= v14b · MEU PERFIL (a pessoa troca a própria função, operações e motoristas) =================
 * Coluna K de PESSOAS_PASSAGEM (MOTORISTAS, no fim): JSON { "sac": {"definido": true|false, "lista": [...]}, "extras": [...] }
 *  - sac.definido = true  -> a ficha SAC usa sac.lista (mesmo vazia). false/ausente -> usa a coluna da aba SAC RESPONSAVEL (como antes).
 *  - extras -> veículos/motoristas acrescentados à mão que não estão no GERENCIAMENTO DE RISCO (Programação, Operação, Emissão, GR).
 *  Cada item: { "n": nome, "p": placa, "p2": placa 2, "pf": perfil veículo, "op": operação, "m": true se digitado à mão }.
 * Gravado SOMENTE na linha da pessoa em PESSOAS_PASSAGEM (planilha do app). Nada é gravado na SAC RESPONSAVEL nem nas abas de origem.
 * Áreas novas: EMISSÃO (ficha própria "Viagens emitidas", 09/12) e CONTRATAÇÃO. GR foi removido: quem tiver GR salvo em Pessoas é lido como PROGRAMAÇÃO (a planilha não é alterada). */
const SETOR_OPPROG = 'OPERAÇÃO / PROGRAMAÇÃO'; // 09/12 11:23: Operação e Programação viraram um setor só
const AREAS_REMOVIDAS = { 'GR': SETOR_OPPROG, 'OPERAÇÃO': SETOR_OPPROG, 'PROGRAMAÇÃO': SETOR_OPPROG };
const AREAS_NOVAS_V14B = ['EMISSÃO', 'CONTRATAÇÃO']; // GR removido (pedido da Sol 09/12)
AREAS_NOVAS_V14B.forEach(a => { if (AREAS_PESSOAS.indexOf(a) < 0) AREAS_PESSOAS.push(a); });
['OPERAÇÃO', 'PROGRAMAÇÃO'].forEach(a => { const i = AREAS_PESSOAS.indexOf(a); if (i >= 0) AREAS_PESSOAS.splice(i, 1); });
if (AREAS_PESSOAS.indexOf(SETOR_OPPROG) < 0) AREAS_PESSOAS.unshift(SETOR_OPPROG);
if (CAB_PESSOAS.indexOf('MOTORISTAS') < 0) CAB_PESSOAS.push('MOTORISTAS'); // coluna K
function motLer_(v) {
  let o = null; try { o = JSON.parse(String(v || '') || 'null'); } catch (e) { o = null; }
  const lim = x => ({ n: norm_(x && x.n).slice(0, 80), p: placaNorm_(x && x.p), p2: placaNorm_(x && x.p2), pf: norm_(x && x.pf).slice(0, 40), op: norm_(x && x.op).toUpperCase().slice(0, 60), m: !!(x && x.m) });
  const arr = a => (Array.isArray(a) ? a : []).map(lim).filter(x => x.n || x.p).slice(0, 150);
  return { sac: { definido: !!(o && o.sac && o.sac.definido), lista: arr(o && o.sac && o.sac.lista) }, extras: arr(o && o.extras) };
}
/* Leitura da coluna K (acrescenta o campo sem mexer na leitura das colunas A–J). */
const pessoasLerBase_ = pessoasLer_;
pessoasLer_ = function () {
  const ps = pessoasLerBase_();
  const sh = pessoasSheet_(), n = sh.getLastRow() - 1;
  const col = n >= 1 ? sh.getRange(2, 11, n, 1).getValues() : [];
  ps.forEach(p => { p.motoristas = motLer_(col[p.linha - 2] ? col[p.linha - 2][0] : ''); });
  return ps;
};
function motGravar_(linha, mot) { pessoasSheet_().getRange(linha, 11).setValue(JSON.stringify(mot)); }
/** Lista de motoristas que a pessoa SAC usa: a salva em Pessoas (se definida) ou a coluna da SAC RESPONSAVEL. */
function sacListaPessoa_(p, mapa) {
  if (p && p.motoristas && p.motoristas.sac.definido) return { fonte: 'pessoas', chave: p.nome, lista: p.motoristas.sac.lista.map(x => x.n).filter(Boolean) };
  const k = sacChaveDe_(p ? p.nome : '', mapa);
  return { fonte: 'sac_responsavel', chave: k, lista: k ? mapa[k] : [] };
}
function pessoaPorNomeOuId_(id, nome) {
  const ps = pessoasLer_();
  return (id && ps.find(x => x.id === id)) || (nome && ps.find(x => semAc_(x.nome) === semAc_(nome))) || null;
}
/** Dados do "Meu perfil": pessoa logada + motoristas ativos (GERENCIAMENTO DE RISCO) + operações. p = { id? } (outra pessoa só p/ gestão). */
function apiMeuPerfil(token, p) {
  const u = usuarioPorToken_(token); p = p || {};
  const alvoId = norm_(p.id) || u.id;
  if (alvoId !== u.id && u.perfil !== 'ADMIN') throw new Error('Você só pode ver o seu próprio perfil.');
  const pe = pessoasLer_().find(x => x.id === alvoId); if (!pe) throw new Error('Seu cadastro não está em Pessoas. Peça para a gestão cadastrar.');
  const m = motoristasLer_(), mapa = sacMapa_(), sl = sacListaPessoa_(pe, mapa);
  const ativos = [], vistos = {};
  (m.lista || []).forEach(v => { const k = semAc_(v.motorista) + '|' + v.placa; if (!v.motorista || vistos[k]) return; vistos[k] = 1;
    ativos.push({ n: v.motorista, p: v.placa, p2: v.placa2, pf: v.perfil, op: v.operacao }); });
  return { pessoa: pe, areas: AREAS_PESSOAS, souEu: alvoId === u.id, admin: u.perfil === 'ADMIN', ativos: ativos, ativosOk: !!m.ok, avisoAtivos: m.aviso || '',
    operacoes: operacoesLista_(), sacPlanilha: (function () { const k = sacChaveDe_(pe.nome, mapa); return k ? mapa[k] : []; })(), sacFonte: sl.fonte, sacEfetivo: sl.lista };
}
/** Salva o próprio perfil (ou o de outra pessoa, se gestão). p = { id?, area?, operacoes?, sac?: {definido, lista}, extras?: [] } */
function apiMeuPerfilSalvar(token, p) {
  const u = usuarioPorToken_(token); p = p || {};
  const alvoId = norm_(p.id) || u.id;
  if (alvoId !== u.id && u.perfil !== 'ADMIN') throw new Error('Você só pode alterar o seu próprio perfil.');
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  try {
    const pe = pessoasLer_().find(x => x.id === alvoId); if (!pe) throw new Error('Pessoa não encontrada.');
    const sh = pessoasSheet_();
    if (p.area !== undefined) {
      const area = (function (a) { a = areaNorm_(p.area); return AREAS_REMOVIDAS[a] || a; })();
      if (AREAS_PESSOAS.indexOf(area) < 0) throw new Error('Função inválida.');
      sh.getRange(pe.linha, 4).setValue(area);
    }
    if (p.operacoes !== undefined) {
      const ops = (Array.isArray(p.operacoes) ? p.operacoes : []).map(norm_).filter(Boolean).map(x => x.replace(/\|/g, '/').slice(0, 60)).filter((x, i, a) => a.indexOf(x) === i).slice(0, 30);
      sh.getRange(pe.linha, 10).setValue(ops.join(' | '));
    }
    if (p.sac !== undefined || p.extras !== undefined) {
      let mot = pe.motoristas || motLer_('');
      if (p.sac !== undefined) mot.sac = { definido: !!(p.sac && p.sac.definido), lista: ((p.sac && p.sac.lista) || []) };
      if (p.extras !== undefined) mot.extras = p.extras || [];
      mot = motLer_(JSON.stringify(mot));
      motGravar_(pe.linha, mot);
    }
    sh.getRange(pe.linha, 6, 1, 2).setValues([[new Date(), (u.nome || u.email) + (alvoId === u.id ? ' (meu perfil)' : '')]]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return apiMeuPerfil(token, { id: alvoId });
}
/* SAC: entregas e gravação de status passam a respeitar a lista salva pela pessoa (fallback: SAC RESPONSAVEL). */
function sacAlvo_(u, f) {
  const ps = pessoasLer_(), mapa = sacMapa_(), adm = u.perfil === 'ADMIN';
  let pe = ps.find(x => x.id === u.id) || null;
  if (adm && (f.sacId || f.sac)) { const q = pessoaPorNomeOuId_(norm_(f.sacId), norm_(f.sac)); if (q) pe = q; else if (f.sac) return { pe: null, fonte: 'sac_responsavel', chave: sacChaveDe_(f.sac, mapa), lista: mapa[sacChaveDe_(f.sac, mapa)] || [] }; }
  if (!pe && u.nome) pe = { nome: u.nome };
  return Object.assign({ pe: pe }, sacListaPessoa_(pe, mapa));
}
const apiSacMinhasBase_ = apiSacMinhas;
apiSacMinhas = function (token, f) {
  const u = usuarioPorToken_(token); f = f || {};
  const alvo = sacAlvo_(u, f), adm = u.perfil === 'ADMIN';
  const base = { sacs: Object.keys(sacMapa_()), sac: alvo.pe ? alvo.pe.nome : alvo.chave, fonte: alvo.fonte, motoristas: alvo.lista, itens: [], finalizadas: 0, opcoes: {}, clientes: [], avisos: [], podeGravar: false };
  if (!alvo.lista.length) {
    base.aviso = alvo.fonte === 'pessoas' ? 'Sua lista "Meus motoristas" está vazia. Toque em 👤 Meus motoristas para escolher ou acrescentar motoristas.'
      : 'Seu nome (' + (alvo.pe ? alvo.pe.nome : u.nome) + ') não aparece no cabeçalho da aba SAC RESPONSAVEL. Toque em 👤 Meus motoristas para escolher os seus.';
    base.dias = Math.min(SAC_DIAS_MAX, Math.max(1, Number(f.dias) || 7)); return base;
  }
  if (!adm && u.perfil !== 'SAC') base.aviso = 'Só o SAC (ou a gestão) atualiza o status.';
  const dias = Math.min(SAC_DIAS_MAX, Math.max(1, Number(f.dias) || 7)), sel = Array.isArray(f.abas) && f.abas.length ? f.abas : null;
  const lim = new Date(); lim.setDate(lim.getDate() - dias);
  const limN = Number(Utilities.formatDate(lim, 'America/Sao_Paulo', 'yyyyMMdd')), casa = {}, porCli = {};
  SAC_ABAS.forEach(cfg => {
    if (sel && sel.indexOf(cfg.aba) < 0) return;
    const info = sacAbaInfo_(cfg);
    if (info.erro) { base.avisos.push(info.erro); return; }
    const ix = info.ix, cols = Object.keys(ix).map(k => ix[k]).concat([info.st]).filter(i => i >= 0), c0 = Math.min.apply(null, cols), c1 = Math.max.apply(null, cols);
    const ult = info.sh.getLastRow(), ini = Math.max(2, ult - SAC_CAUDA + 1); if (ult < ini) return;
    const v = info.sh.getRange(ini, c0 + 1, ult - ini + 1, c1 - c0 + 1).getDisplayValues(), g = (r, i) => i >= 0 ? norm_(r[i - c0]) : '';
    let opc = null;
    v.forEach((r, i) => {
      const d = g(r, ix.data).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/), dn = d ? +d[3] * 10000 + +d[2] * 100 + +d[1] : 0;
      if (!dn || dn < limN) return;
      const mot = g(r, ix.mot); if (!mot) return;
      if (casa[mot] === undefined) casa[mot] = alvo.lista.some(m => motoristaCasa_(m, mot));
      if (!casa[mot]) return;
      const st = g(r, info.st);
      if (sacFinal_(st)) { base.finalizadas++; return; }
      if (!opc) opc = sacOpcoes_(info, cfg);
      base.itens.push({ aba: cfg.aba, cli: cfg.cli, linha: ini + i, data: d[0], plano: g(r, ix.plano), cliente: g(r, ix.cliente), nf: g(r, ix.nf), cidade: g(r, ix.cidade), motorista: mot, placa: placaNorm_(g(r, ix.placa)), status: st });
      porCli[cfg.aba] = (porCli[cfg.aba] || 0) + 1;
    });
    if (opc) base.opcoes[cfg.aba] = opc.opcoes;
  });
  base.clientes = SAC_ABAS.filter(c => porCli[c.aba]).map(c => ({ aba: c.aba, cli: c.cli, n: porCli[c.aba] }));
  base.itens.sort((a, b) => a.cli.localeCompare(b.cli) || a.motorista.localeCompare(b.motorista) || a.plano.localeCompare(b.plano) || a.linha - b.linha);
  if (base.itens.length > 400) { base.cortado = base.itens.length; base.itens = base.itens.slice(0, 400); }
  base.podeGravar = adm || u.perfil === 'SAC';
  base.dias = dias;
  return base;
};
const apiSacStatusBase_ = apiSacStatus;
apiSacStatus = function (token, p) {
  const u = usuarioPorToken_(token); p = p || {};
  // Se a pessoa tem lista própria em Pessoas, confere o motorista por ela; senão, regra antiga (SAC RESPONSAVEL).
  const pe = pessoasLer_().find(x => x.id === u.id);
  if (u.perfil === 'ADMIN' || !(pe && pe.motoristas && pe.motoristas.sac.definido)) return apiSacStatusBase_(token, p);
  if (u.perfil !== 'SAC') throw new Error('Só o SAC (ou a gestão) atualiza o status.');
  const cfg = SAC_ABAS.find(c => c.aba === p.aba); if (!cfg) throw new Error('Aba não permitida.');
  const linha = Number(p.linha), novo = String(p.status == null ? '' : p.status);
  if (!(linha >= 2)) throw new Error('Linha inválida.');
  if (!norm_(novo)) throw new Error('Escolha o status.');
  const meus = pe.motoristas.sac.lista.map(x => x.n).filter(Boolean);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Planilha ocupada, tente de novo.');
  let antes, r, info, ix;
  try {
    info = sacAbaInfo_(cfg); if (info.erro) throw new Error(info.erro + ' Nada foi gravado.');
    ix = info.ix;
    const o = sacOpcoes_(info, cfg);
    if (o.daValidacao && o.opcoes.indexOf(novo) < 0) throw new Error('Status fora da lista da planilha.');
    r = info.sh.getRange(linha, 1, 1, info.sh.getLastColumn()).getDisplayValues()[0];
    const g = i => i >= 0 ? norm_(r[i]) : '';
    if (g(ix.nf) !== norm_(p.nf) || g(ix.plano) !== norm_(p.plano)) throw new Error('A planilha mudou (a NF não está mais nessa linha). Recarregue a lista e tente de novo.');
    if (!meus.some(m => motoristaCasa_(m, g(ix.mot)))) throw new Error('Este motorista não está na sua lista "Meus motoristas".');
    const cel = info.sh.getRange(linha, info.st + 1);
    if (cel.getFormula()) throw new Error('A célula de status desta linha tem fórmula; não foi alterada.');
    antes = r[info.st];
    cel.setValue(novo);
    SpreadsheetApp.flush();
    try { sacLog_([new Date(), u.id, u.nome, linha, g(ix.nf), g(ix.plano), g(ix.cliente), g(ix.mot), antes, novo, cfg.aba]); } catch (e) { logErro_('sacLog_', e, { linha: linha }); }
  } catch (e) { logErro_('apiSacStatus', e, { aba: p.aba, linha: linha, nf: p.nf, status: novo }); throw e; }
  finally { lock.releaseLock(); }
  const g2 = i => i >= 0 ? norm_(r[i]) : '';
  return { ok: true, aba: cfg.aba, cli: cfg.cli, linha: linha, nf: g2(ix.nf), plano: g2(ix.plano), cliente: g2(ix.cliente), motorista: g2(ix.mot), antes: antes, status: novo, final: sacFinal_(novo), em: fmtDH_(new Date()), por: u.nome };
};
/* Excel: coluna nova no FIM (Contratação), sem deslocar as anteriores. */
const apiBastaoExportarBase_ = apiBastaoExportar;
apiBastaoExportar = function (token, f) {
  const r = apiBastaoExportarBase_(token, f);
  r.cab = r.cab.concat(['Contratação (cliente · quadro atual · desejado · gap · em negociação · fechados terceiros · agregados hoje · agregados 7 dias · obs)']);
  let tudo = bastaoLer_().sort((a, b) => (b.envioNum - a.envioNum) || (b.linha - a.linha));
  if (f && f.status) tudo = tudo.filter(b => b.status === f.status);
  const porId = {}; tudo.forEach(b => { porId[b.id] = b; });
  r.linhas = r.linhas.map(l => { const b = porId[l[0]], c = (b && b.conteudo) || {};
    return l.concat([(c.contratacao || []).map(x => [x.cliente, x.atual, x.desejado, contratGap_(x), x.negociacao, x.fech_terc, x.fech_agr_hoje, x.fech_agr_7d, x.obs].map(y => y == null ? '' : y).join(' · ')).join('\n')]); });
  return r;
};
/* Excel: coluna nova no FIM (Emissão · viagens emitidas), sem deslocar as anteriores. */
const apiBastaoExportarBase2_ = apiBastaoExportar;
apiBastaoExportar = function (token, f) {
  const r = apiBastaoExportarBase2_(token, f);
  r.cab = r.cab.concat(['Emissão: viagens emitidas (OC · pedido · plano · status · cliente/obs)']);
  let tudo = bastaoLer_().sort((a, b) => (b.envioNum - a.envioNum) || (b.linha - a.linha));
  if (f && f.status) tudo = tudo.filter(b => b.status === f.status);
  const porId = {}; tudo.forEach(b => { porId[b.id] = b; });
  r.linhas = r.linhas.map(l => { const b = porId[l[0]], c = (b && b.conteudo) || {};
    return l.concat([(c.emissao || []).map(x => [x.oc ? (/^oc\b/i.test(String(x.oc)) ? '' : 'OC ') + x.oc : '', x.pedido ? (/^ped/i.test(String(x.pedido)) ? '' : 'Pedido ') + x.pedido : '', x.plano ? (/^plano\b/i.test(String(x.plano)) ? '' : 'Plano ') + x.plano : '', x.status, x.obs].filter(Boolean).join(' · ')).join('\n')]); });
  return r;
};
/* Excel: colunas novas no FIM (SM da ficha Operação / Programação e Pesquisa e liberação inicial da Contratação). */
const apiBastaoExportarBase3_ = apiBastaoExportar;
apiBastaoExportar = function (token, f) {
  const r = apiBastaoExportarBase3_(token, f);
  r.cab = r.cab.concat(['SM - solicitação de monitoramento (motorista · placa · nº SM · status · obs)', 'Contratação: pesquisa e liberação inicial (motorista · CPF/placa · status · obs)']);
  let tudo = bastaoLer_().sort((a, b) => (b.envioNum - a.envioNum) || (b.linha - a.linha));
  if (f && f.status) tudo = tudo.filter(b => b.status === f.status);
  const porId = {}; tudo.forEach(b => { porId[b.id] = b; });
  const linha = (a, ks) => (a || []).map(x => ks.map(k => x[k]).filter(Boolean).join(' · ')).join('\n');
  r.linhas = r.linhas.map(l => { const b = porId[l[0]], c = (b && b.conteudo) || {};
    return l.concat([linha(c.sm, ['motorista', 'placa', 'sm', 'status', 'obs']), linha(c.pesquisa, ['motorista', 'doc', 'status', 'obs'])]); });
  return r;
};
function contratGap_(x) { const d = Number(x.desejado), a = Number(x.atual); if (x.desejado === '' || x.desejado == null || x.atual === '' || x.atual == null || isNaN(d) || isNaN(a)) return ''; return d - a; }

return {FS_,SS_,abaMotoristas_,apiBastaoAceitar,apiBastaoEnviar,apiBastaoExcluir,apiBastaoExportar,apiBastaoInicio,apiBastaoResumo,apiComentar,apiMarcarPend,apiMeuPerfil,apiMeuPerfilSalvar,apiPassagem,apiPessoaResetarPin,apiPessoaSalvar,apiPessoas,apiSacMinhas,apiSacStatus,apiSessao,apiTrocarPin,apiVeiculos,areaNorm_,bastaoEnviar_,bastaoLerTodos_,bastaoLer_,bastaoSheet_,bloqueio_,bootstrapGoogle_,cacheGet_,cachePut_,chaveBloqueio_,checaEditavel_,colsSetor_,comentSheet_,comentarioAdd_,comentariosDe_,completarRecebedores_,contratGap_,emailAdmin_,fmtDH_,hashPin_,linkAceite_,logErro_,login,logout,mapaPlacas_,master_,migrarCab_,minhaVez_,motGravar_,motLer_,motoristaCasa_,motoristasLer_,norm_,notificarN8n_,operacoesLista_,osa_,passagem_,pessoaPorNomeOuId_,pessoasLer_,pessoasSheet_,pinGravar_,pinHash_,podeAceitarP1_,podeAceitar_,podeEditar_,podeVer_,prop_,recebedorSlot_,sacAbaInfo_,sacAlvo_,sacChaveDe_,sacListaPessoa_,sacLog_,sacMapa_,sacOpcoes_,salt_,sessaoCriar_,sessaoLer_,slotMestre_,souRemetente_,urlApp_,usuarioDePessoa_,usuarioPorToken_,usuariosAtivos_,usuariosLinhas_,veiculosLer_};};
