/* AMBIENTE DE TESTE · simulador do Google Apps Script que roda no navegador (planilhas fictícias em memória + localStorage).
   Nada aqui fala com o Google nem com nenhum servidor: os dados ficam só neste navegador. */
(function () {
  const CHAVE = 'pbteste:estado:v1';
  function ehData_(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime()); }
  function fmtCell(v) { if (ehData_(v)) { const p = n => String(n).padStart(2, '0'); return p(v.getDate()) + '/' + p(v.getMonth() + 1) + '/' + v.getFullYear(); } return v == null ? '' : String(v); }
  /* SHA-256 síncrono (o Apps Script calcula o hash do PIN de forma síncrona) */
  function sha256(str) {
    const K = new Uint32Array([0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2]);
    const b = new TextEncoder().encode(str), l = b.length, n = (((l + 9 + 63) >> 6) << 6), m = new Uint8Array(n);
    m.set(b); m[l] = 0x80; const dv = new DataView(m.buffer); dv.setUint32(n - 4, (l * 8) >>> 0); dv.setUint32(n - 8, Math.floor(l * 8 / 4294967296));
    let h = new Uint32Array([0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19]); const w = new Uint32Array(64);
    const R = (x, k) => (x >>> k) | (x << (32 - k));
    for (let o = 0; o < n; o += 64) {
      for (let i = 0; i < 16; i++) w[i] = dv.getUint32(o + i * 4);
      for (let i = 16; i < 64; i++) { const s0 = R(w[i-15],7) ^ R(w[i-15],18) ^ (w[i-15] >>> 3), s1 = R(w[i-2],17) ^ R(w[i-2],19) ^ (w[i-2] >>> 10); w[i] = (w[i-16] + s0 + w[i-7] + s1) >>> 0; }
      let [a,bb,c,d,e,f,g,hh] = h;
      for (let i = 0; i < 64; i++) { const S1 = R(e,6) ^ R(e,11) ^ R(e,25), ch = (e & f) ^ (~e & g), t1 = (hh + S1 + ch + K[i] + w[i]) >>> 0, S0 = R(a,2) ^ R(a,13) ^ R(a,22), mj = (a & bb) ^ (a & c) ^ (bb & c), t2 = (S0 + mj) >>> 0;
        hh = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = bb; bb = a; a = (t1 + t2) >>> 0; }
      h = h.map((v, i) => (v + [a,bb,c,d,e,f,g,hh][i]) >>> 0);
    }
    const out = []; h.forEach(v => { out.push((v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255); }); return out.map(x => x > 127 ? x - 256 : x);
  }
  class Sheet {
    constructor(ss, name, rows) { this.ss = ss; this.name = name; this.d = rows || []; this.formulas = {}; this.validation = {}; this.frozen = 0; }
    getName() { return this.name; }
    getLastRow() { for (let i = this.d.length; i > 0; i--) if ((this.d[i - 1] || []).some(x => x !== '' && x != null)) return i; return 0; }
    getLastColumn() { let m = 0; this.d.forEach(r => { for (let j = r.length; j > m; j--) if (r[j - 1] !== '' && r[j - 1] != null) { m = j; break; } }); return m; }
    getMaxColumns() { return Math.max(26, this.getLastColumn()); }
    insertColumnsAfter() {} setFrozenRows(n) { this.frozen = n; }
    protect() { const o = { setDescription: () => o, setWarningOnly: () => o }; return o; }
    getRange(r, c, nr, nc) { return new Range(this, r, c, nr || 1, nc || 1); }
    getDataRange() { return new Range(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
    appendRow(a) { this.d[this.getLastRow()] = a.slice(); }
    cell(r, c) { return ((this.d[r - 1] || [])[c - 1]); }
    put(r, c, v) { while (this.d.length < r) this.d.push([]); const row = this.d[r - 1]; while (row.length < c) row.push(''); row[c - 1] = v; }
  }
  class Range {
    constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
    _m(f) { const o = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(f(this.r + i, this.c + j)); o.push(row); } return o; }
    getValues() { return this._m((r, c) => { const v = this.sh.cell(r, c); return v == null ? '' : v; }); }
    getDisplayValues() { return this._m((r, c) => fmtCell(this.sh.cell(r, c))); }
    getValue() { return this.getValues()[0][0]; }
    getFormula() { return this.sh.formulas[this.r + ',' + this.c] || ''; }
    getFormulas() { return this._m((r, c) => this.sh.formulas[r + ',' + c] || ''); }
    setValues(v) { v.forEach((row, i) => row.forEach((x, j) => this.sh.put(this.r + i, this.c + j, x))); return this; }
    setValue(x) { return this.setValues([[x]]); }
    getDataValidation() { const v = this.sh.validation[this.c]; if (!v) return null; return { getCriteriaType: () => 'VALUE_IN_LIST', getCriteriaValues: () => [v] }; }
  }
  class SS {
    constructor(id, tabs) { this.id = id; this.sheets = []; Object.keys(tabs).forEach(k => this.sheets.push(new Sheet(this, k, tabs[k]))); }
    getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }
    getSheets() { return this.sheets.slice(); }
    insertSheet(n) { const s = new Sheet(this, n, []); this.sheets.push(s); return s; }
  }
  const trocar = (k, v) => v; // Date já vira ISO no JSON.stringify; marcamos abaixo
  const marca = o => Array.isArray(o) ? o.map(marca) : ehData_(o) ? { __data: o.toISOString() } : (o && typeof o === 'object') ? Object.fromEntries(Object.entries(o).map(([k, v]) => [k, marca(v)])) : o;
  const reviver = (k, v) => (v && typeof v === 'object' && typeof v.__data === 'string') ? new Date(v.__data) : v;

  const FONTE = 'FONTE-TESTE', APP = 'APP-TESTE';
  const props = {}, cache = {}; let fonte, app, api = null;
  function montar(estado) {
    if (estado) {
      fonte = new SS(FONTE, {}); app = new SS(APP, {});
      [[fonte, estado.fonte], [app, estado.app]].forEach(([ss, abas]) => abas.forEach(a => { const sh = ss.insertSheet(a.name); sh.d = a.d; sh.validation = a.validation || {}; }));
      Object.keys(props).forEach(k => delete props[k]); Object.assign(props, estado.props || {});
    } else {
      const S = window.SEED_TESTE();
      fonte = new SS(FONTE, S.fonteTabs); app = new SS(APP, S.appTabs);
      S.validacoes.forEach(([aba, cab, lista]) => { const sh = fonte.getSheetByName(aba); const c = sh.d[0].indexOf(cab); if (c >= 0) sh.validation[c + 1] = lista; });
      Object.keys(props).forEach(k => delete props[k]);
    }
    Object.keys(cache).forEach(k => delete cache[k]);
    const planilhas = { [FONTE]: fonte, [APP]: app };
    const G = {
      console,
      SpreadsheetApp: { openById: id => { if (!planilhas[id]) throw new Error('Sem acesso à planilha'); return planilhas[id]; }, flush() {}, DataValidationCriteria: { VALUE_IN_LIST: 'VALUE_IN_LIST', VALUE_IN_RANGE: 'VALUE_IN_RANGE' } },
      PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] == null ? null : props[k], setProperty: (k, v) => { props[k] = String(v); }, deleteProperty: k => { delete props[k]; }, getProperties: () => Object.assign({}, props) }) },
      CacheService: { getScriptCache: () => ({ get: k => cache[k] == null ? null : cache[k], getAll: ks => { const o = {}; ks.forEach(k => { if (cache[k] != null) o[k] = cache[k]; }); return o; }, putAll: m => Object.assign(cache, m), put: (k, v) => { cache[k] = v; }, removeAll: ks => ks.forEach(k => delete cache[k]), remove: k => delete cache[k] }) },
      LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
      Session: { getActiveUser: () => ({ getEmail: () => '' }) },
      ScriptApp: { getService: () => ({ getUrl: () => location.origin + location.pathname }) },
      UrlFetchApp: { fetch: () => { throw new Error('UrlFetch desligado no teste'); } },
      HtmlService: {},
      Utilities: { getUuid: () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); })),
        DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' }, computeDigest: (alg, s) => sha256(s),
        formatDate: (d, tz, f) => { d = ehData_(d) ? d : new Date(d); const parts = Object.fromEntries(new Intl.DateTimeFormat('en-GB', { timeZone: 'America/Sao_Paulo', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false }).formatToParts(d).map(p => [p.type, p.value]));
          return f.replace('yyyy', parts.year).replace('MM', parts.month).replace('dd', parts.day).replace('HH', parts.hour === '24' ? '00' : parts.hour).replace('mm', parts.minute).replace('ss', parts.second); } },
    };
    api = window.MOTOR_TESTE(G);
    if (!estado) window.SEED_TESTE_PINS(api);
  }
  function salvar() {
    const dump = ss => ss.sheets.map(s => ({ name: s.name, d: s.d, validation: s.validation }));
    try { localStorage.setItem(CHAVE, JSON.stringify(marca({ v: 1, salvoEm: new Date().toISOString(), fonte: dump(fonte), app: dump(app), props: props }))); }
    catch (e) { console.warn('Não foi possível salvar o estado de teste:', e); }
  }
  let est = null; try { const s = localStorage.getItem(CHAVE); if (s) est = JSON.parse(s, reviver); } catch (e) { est = null; }
  try { montar(est); } catch (e) { console.warn('estado salvo inválido, recriando', e); montar(null); }
  /* 09/12: setor GR removido — desativa o login gr.teste@teste também em estados já salvos no navegador */
  try { const sh = app.getSheetByName('PESSOAS_PASSAGEM'); if (sh) { for (let r = 1; r < sh.d.length; r++) { const row = sh.d[r] || []; if (String(row[2] || '').toLowerCase() === 'gr.teste@teste') row[4] = 'NÃO'; } } } catch (e) {}
  salvar();
  window.zerarDadosTeste = function () {
    if (!confirm('Zerar os dados de teste?\n\nIsso apaga tudo o que você fez neste navegador (passagens, status, pessoas) e volta aos dados fictícios iniciais.')) return;
    localStorage.removeItem(CHAVE);
    Object.keys(localStorage).filter(k => k.indexOf('pt_') === 0).forEach(k => localStorage.removeItem(k)); // só chaves deste app
    location.reload();
  };
  /* google.script.run falso: chama as funções do motor e devolve de forma assíncrona (cópia JSON, como o Apps Script) */
  window.google = { script: { history: { push() {}, setChangeHandler() {} }, get run() {
    let ok = () => {}, ko = () => {};
    const p = new Proxy({}, { get(_, fn) {
      if (fn === 'withSuccessHandler') return f => { ok = f; return p; };
      if (fn === 'withFailureHandler') return f => { ko = f; return p; };
      const o = ok, k = ko;
      return (...a) => setTimeout(() => {
        if (typeof fn !== 'string' || !/^(api[A-Za-z]*|login|logout)$/.test(fn) || typeof api[fn] !== 'function') return k(new Error('Função não disponível.'));
        let r, erro = null;
        try { r = api[fn](...a.map(x => x === undefined ? null : JSON.parse(JSON.stringify(x)))); } catch (e) { erro = e; }
        try { salvar(); } catch (e) {}
        if (erro) return k(new Error(String((erro && erro.message) || erro)));
        o(r === undefined ? null : JSON.parse(JSON.stringify(r)));
      }, 15);
    } });
    return p;
  } } };
})();
