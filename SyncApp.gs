/**
 * SINCRONIZAÇÃO DO APP OFFLINE - Controle da Exploração ACANGATA UPA 4
 *
 * Recebe os lançamentos do app offline e grava nas colunas de preenchimento
 * (as amarelas) das abas FOLHAS, ARVORES, ARRASTE, CARREGAMENTO, ROMANEIO e
 * EXPEDICAO. Também devolve ao app o que já está na planilha, para que todos
 * os aparelhos fiquem iguais.
 *
 * COMO INSTALAR (uma vez, pelo gerente):
 * 1. Na Planilha Google: Extensões > Apps Script.
 * 2. Clique no + ao lado de "Arquivos" > Script, dê o nome SyncApp e cole este código.
 *    (Não apague o Controle_Exploracao.gs, se ele já estiver lá.)
 * 3. Troque a CHAVE abaixo por uma senha sua (só letras e números). Salve.
 * 4. Implantar > Nova implantação > tipo "App da Web".
 *    Executar como: Eu.  Quem pode acessar: Qualquer pessoa.  Implantar e autorizar.
 * 5. Copie o URL do app da Web (termina em /exec) e coloque no app offline,
 *    na aba Configuração, junto com a CHAVE.
 * Quando mudar este código: Implantar > Gerenciar implantações > editar > Nova versão.
 */
const CHAVE = 'TROQUE-ESTA-CHAVE';

const ABAS = {
  arraste: { aba: 'ARRASTE', max: 3001, uid: 12,
    campos: ['data', 'patio', 'sk', 'op', 'arv', 'toras', 'obs'] },
  carreg: { aba: 'CARREGAMENTO', max: 3001, uid: 11,
    campos: ['data', 'patio', 'eq', 'viag', 'toras', 'dest', 'esg', 'obs'] },
  rom: { aba: 'ROMANEIO', max: 12001, uid: 26,
    campos: ['data', 'local', 'rom', 'a', 's', 'd1M', 'd1m', 'd2M', 'd2m', 'c', 'o1M', 'o1m', 'o2M', 'o2m', 'obs'],
    lote: 16, fid: 27 },
  exped: { aba: 'EXPEDICAO', max: 2001, uid: 11,
    campos: ['data', 'nf', 'gf', 'dest', 'transp', 'esp', 'toras', 'vol', 'obs'] }
};
const NUMS = { patio: 1, arv: 1, toras: 1, viag: 1, a: 1, d1M: 1, d1m: 1, d2M: 1, d2m: 1, c: 1, o1M: 1, o1m: 1, o2M: 1, o2m: 1, vol: 1, pr: 1 };

function doGet(e) {
  if (!e || !e.parameter || e.parameter.k !== CHAVE) return saida({ erro: 'Chave errada' });
  return saida(dados_());
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return saida({ erro: 'Pedido inválido' }); }
  if (b.k !== CHAVE) return saida({ erro: 'Chave errada' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const res = aplicar_(b.ops || [], b.por || '');
    SpreadsheetApp.flush();
    if ((b.ops || []).length) { try { rastreio_(); } catch (x) { Logger.log('rastreio: ' + (x && x.message)); } }
    res.dados = b.puxar ? dados_() : null;
    return saida(res);
  } catch (x) {
    return saida({ erro: String(x && x.message || x) });
  } finally {
    lock.releaseLock();
  }
}

function saida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Planilha base: "Controle_Exploracao_ACANGATA_UPA4_AUTEF v2" (desde 18/12/2026).
// Para trocar de planilha, mude só este ID (o trecho entre /d/ e /edit no endereço).
const PLANILHA_ID = '1zM_vdFB3CXROQJBpKOW2xm5H9AQaAMdenhzcwlpQKOI';
let ss__ = null;
const ss_ = () => {
  if (!ss__) ss__ = PLANILHA_ID ? SpreadsheetApp.openById(PLANILHA_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss__) throw new Error('Planilha não encontrada');
  return ss__;
};

// Garante que a aba tem as colunas extras usadas pelo app (ID do app e ficha do romaneio)
function colunas_(sh, n) {
  const max = sh.getMaxColumns();
  if (max < n) sh.insertColumnsAfter(max, n - max);
}

// Rode uma vez pelo editor (Executar > testar) para conferir se está tudo certo.
function testar() {
  Object.keys(ABAS).forEach(t => { const c = ABAS[t]; colunas_(ss_().getSheetByName(c.aba), c.fid || c.uid); });
  patiosLib_();
  rastreio_();
  const d = dados_();
  Logger.log('OK: ' + d.arv.length + ' árvores lançadas, ' + d.arraste.length + ' arrastes, ' + d.rom.length + ' toras na planilha.');
}
const tz_ = () => ss_().getSpreadsheetTimeZone();

function valor_(k, v) {
  if (v === null || v === undefined || v === '') return '';
  if (/^(data|ini|fim|ent)$/.test(k) && /^\d{4}-\d{2}-\d{2}$/.test(v)) {
    const p = v.split('-');
    return new Date(+p[0], +p[1] - 1, +p[2]);
  }
  if (NUMS[k]) {
    const n = parseFloat(String(v).replace(',', '.'));
    return isFinite(n) ? n : v;
  }
  return v;
}

function texto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : v;
}

function aplicar_(ops, por) {
  const ok = [], erros = [];
  const ss = ss_();
  // ARVORES: lançamento S/N de cada árvore
  const arv = ops.filter(o => o.tipo === 'arv');
  if (arv.length) {
    const sh = ss.getSheetByName('ARVORES');
    const n = sh.getLastRow() - 1;
    const ids = sh.getRange(2, 1, n, 1).getValues().map(r => r[0]);
    const pos = {};
    ids.forEach((v, i) => pos[v] = i);
    const bloco = sh.getRange(2, 9, n, 5).getValues();
    const mexidas = [];
    arv.forEach(o => {
      const i = pos[o.n];
      if (i === undefined) { erros.push({ id: o.id, erro: 'Árvore ' + o.n + ' não existe' }); return; }
      bloco[i] = ['d', 'm', 'o', 'pr', 'na'].map(k => valor_(k, o.v[k]));
      mexidas.push(i);
      ok.push(o.id);
    });
    if (mexidas.length > 200) escreve_(sh.getRange(2, 9, n, 5), bloco);
    else mexidas.forEach(i => escreve_(sh.getRange(i + 2, 9, 1, 5), [bloco[i]]));
  }
  // FOLHAS: cabeçalho da folha
  const fol = ops.filter(o => o.tipo === 'fol');
  if (fol.length) {
    const sh = ss.getSheetByName('FOLHAS');
    fol.forEach(o => {
      const f = +o.f;
      if (!(f >= 1 && f <= sh.getLastRow() - 1)) { erros.push({ id: o.id, erro: 'Folha ' + o.f + ' não existe' }); return; }
      try { escreve_(sh.getRange(f + 1, 6, 1, 6), [['mot', 'aju', 'ini', 'fim', 'ent', 'por'].map(k => valor_(k, o.v[k]))]); ok.push(o.id); }
      catch (x) { erros.push({ id: o.id, erro: 'Folha ' + o.f + ': ' + (x.message || x) }); }
    });
  }
  // ABAS DE LISTA
  Object.keys(ABAS).forEach(tipo => {
    const L = ops.filter(o => o.tipo === tipo);
    if (!L.length) return;
    const c = ABAS[tipo], sh = ss.getSheetByName(c.aba);
    colunas_(sh, c.fid || c.uid);
    const nc = c.campos.length;
    const last = Math.max(sh.getLastRow(), c.max);
    const dados = sh.getRange(2, 1, last - 1, nc).getValues();
    const uids = sh.getRange(2, c.uid, last - 1, 1).getValues().map(r => String(r[0] || ''));
    const pos = {};
    uids.forEach((u, i) => { if (u) pos[u] = i; });
    let livre = 0;
    const proxLivre = () => {
      while (livre < dados.length && (uids[livre] || dados[livre].some(v => v !== ''))) livre++;
      return livre < dados.length ? livre : -1;
    };
    L.forEach(o => {
      let i = pos[o.id];
      if (o.del) {
        if (i !== undefined) {
          sh.getRange(i + 2, 1, 1, nc).clearContent();
          sh.getRange(i + 2, c.uid).clearContent();
          if (c.fid) sh.getRange(i + 2, c.fid).clearContent();
          dados[i] = dados[i].map(() => ''); uids[i] = ''; delete pos[o.id];
        }
        ok.push(o.id);
        return;
      }
      if (i === undefined) {
        i = proxLivre();
        if (i < 0) { erros.push({ id: o.id, erro: 'Aba ' + c.aba + ' cheia: acrescente linhas com as fórmulas' }); return; }
        uids[i] = o.id; pos[o.id] = i;
        sh.getRange(i + 2, c.uid).setValue(o.id);
      }
      if (c.fid) sh.getRange(i + 2, c.fid).setValue(o.v.fid || '');
      const linha = c.campos.map(k => valor_(k, o.v[k]));
      dados[i] = linha;
      try { escreve_(sh.getRange(i + 2, 1, 1, nc), [linha]); ok.push(o.id); }
      catch (x) { erros.push({ id: o.id, erro: c.aba + ' linha ' + (i + 2) + ': ' + (x.message || x) }); }
    });
  });
  // PATIOS: liberação para o arraste feita pelo digitador no app (colunas AK, AL, AM)
  const lib = ops.filter(o => o.tipo === 'libera');
  if (lib.length) {
    const sh = patiosLib_();
    const pats = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).replace(/^P/i, ''));
    lib.forEach(o => {
      const i = pats.indexOf(String(o.id).replace(/^P/i, ''));
      if (i < 0) { erros.push({ id: o.id, erro: 'Pátio ' + o.id + ' não existe' }); return; }
      const v = o.del ? ['', '', ''] : ['S', o.v.por || por || '', o.v.em ? new Date(o.v.em) : new Date()];
      try { escreve_(sh.getRange(i + 2, LIB_COL, 1, 3), [v]); ok.push(o.id); }
      catch (x) { erros.push({ id: o.id, erro: 'Pátio ' + o.id + ': ' + (x.message || x) }); }
    });
  }
  // EMBARQUES: um embarque por linha na aba EMBARQUES; quando fechado, uma linha por espécie
  // na EXPEDICAO (ID "embarque|espécie") e o nº do embarque na coluna AB do ROMANEIO
  ops.filter(o => o.tipo === 'embarque').forEach(o => {
    try { embarque_(o, por); ok.push(o.id); }
    catch (x) { erros.push({ id: o.id, erro: 'Embarque: ' + (x.message || x) }); }
  });
  return { ok: ok, erros: erros, ts: Date.now() };
}

const EMB_CAB = ['Nº', 'Data', 'NF', 'GF', 'Destino', 'Transporte', 'Obs.', 'Situação', 'Toras', 'm³', 'Toras (árvore-secção)', 'ID do app', 'Dados do app'];
function embSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('EMBARQUES');
  if (!sh) { sh = ss.insertSheet('EMBARQUES'); sh.getRange(1, 1, 1, EMB_CAB.length).setValues([EMB_CAB]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function embarque_(o, por) {
  const sh = embSheet_();
  const last = sh.getLastRow();
  const linhas = last > 1 ? sh.getRange(2, 1, last - 1, EMB_CAB.length).getValues() : [];
  let i = linhas.findIndex(r => String(r[11]) === o.id);
  const antigo = i >= 0 ? (+linhas[i][0] || 0) : 0;
  if (o.del) {
    if (i >= 0) sh.deleteRow(i + 2);
    expedEmb_(o.id, null, []);
    romEmb_(antigo, []);
    return;
  }
  const v = o.v;
  let n = +v.n || 0;
  // número sequencial: se outro aparelho já usou este número, pega o próximo livre
  if (linhas.some((r, j) => j !== i && +r[0] === n)) n = Math.max.apply(null, linhas.map(r => +r[0] || 0)) + 1;
  const det = v.det || [];
  const vol = det.reduce((s, d) => s + (+d.vl || 0), 0);
  const dados = { n: n, data: v.data, nf: v.nf, gf: v.gf, dest: v.dest, transp: v.transp, obs: v.obs, fechado: v.fechado || '', itens: (v.itens || []), por: v.por || por, fechPor: v.fechPor || '', fechEm: v.fechEm || '' };
  const linha = [n, valor_('data', v.data), v.nf || '', v.gf || '', v.dest || '', v.transp || '', v.obs || '', v.fechado === 'S' ? 'Fechado' : 'Aberto',
    det.length, Math.round(vol * 10000) / 10000, det.map(d => d.a + '-' + d.s).join(', '), o.id, JSON.stringify(dados)];
  if (i < 0) sh.appendRow(linha); else sh.getRange(i + 2, 1, 1, linha.length).setValues([linha]);
  expedEmb_(o.id, v.fechado === 'S' ? v : null, v.resumo || [], n);
  if (antigo && antigo !== n) romEmb_(antigo, []);
  romEmb_(n, det.map(d => d.k));
}
// EXPEDICAO: linhas do embarque (ID na coluna K = "idDoEmbarque|espécie")
function expedEmb_(id, v, resumo, n) {
  const c = ABAS.exped, sh = ss_().getSheetByName(c.aba);
  colunas_(sh, c.uid);
  const last = Math.max(sh.getLastRow(), c.max);
  const uids = sh.getRange(2, c.uid, last - 1, 1).getValues().map(r => String(r[0] || ''));
  const dados = sh.getRange(2, 1, last - 1, c.campos.length).getValues();
  const quer = {};
  if (v) resumo.forEach(r => { quer[id + '|' + r.e] = r; });
  uids.forEach((u, i) => {
    if (u.indexOf(id + '|') === 0 && !quer[u]) { sh.getRange(i + 2, 1, 1, c.campos.length).clearContent(); sh.getRange(i + 2, c.uid).clearContent(); uids[i] = ''; dados[i] = dados[i].map(() => ''); }
  });
  let livre = 0;
  Object.keys(quer).forEach(u => {
    const r = quer[u];
    let i = uids.indexOf(u);
    if (i < 0) {
      while (livre < dados.length && (uids[livre] || dados[livre].some(x => x !== ''))) livre++;
      if (livre >= dados.length) throw new Error('aba EXPEDICAO cheia');
      i = livre; uids[i] = u; sh.getRange(i + 2, c.uid).setValue(u);
    }
    const linha = [valor_('data', v.data), v.nf || '', v.gf || '', v.dest || '', v.transp || '', r.e, r.q, Math.round(r.v * 10000) / 10000, 'Embarque nº ' + n];
    dados[i] = linha;
    escreve_(sh.getRange(i + 2, 1, 1, linha.length), [linha]);
  });
}
// ROMANEIO coluna AB: nº do embarque de cada tora
const ROM_EMB = 28;
function romEmb_(n, ks) {
  if (!n) return;
  const c = ABAS.rom, sh = ss_().getSheetByName(c.aba);
  colunas_(sh, ROM_EMB);
  if (!sh.getRange(1, ROM_EMB).getValue()) sh.getRange(1, ROM_EMB).setValue('Embarque nº');
  const last = sh.getLastRow();
  if (last < 2) return;
  const uids = sh.getRange(2, c.uid, last - 1, 1).getValues().map(r => String(r[0] || ''));
  const col = sh.getRange(2, ROM_EMB, last - 1, 1).getValues();
  const set = {};
  ks.forEach(k => set[k] = 1);
  let mudou = false;
  uids.forEach((u, i) => {
    const novo = set[u] ? n : (+col[i][0] === n ? '' : col[i][0]);
    if (novo !== col[i][0]) { col[i][0] = novo; mudou = true; }
  });
  if (mudou) sh.getRange(2, ROM_EMB, last - 1, 1).setValues(col);
}

// Grava respeitando as listas da planilha: nome novo (motosserrista, skidder, digitador...)
// entra sozinho na aba CADASTROS. Se ainda assim a validação recusar, grava mesmo assim,
// porque o app já conferiu o lançamento (a célula fica marcada na planilha para revisão).
function escreve_(rg, vals) {
  // flush() logo após gravar: a planilha só acusa a validação quando grava de fato
  try { rg.setValues(vals); SpreadsheetApp.flush(); return; } catch (e) { Logger.log('validação: ' + rg.getA1Notation() + ' ' + (e && e.message)); }
  try { cadastra_(rg, vals); SpreadsheetApp.flush(); rg.setValues(vals); SpreadsheetApp.flush(); return; } catch (e) { }
  const dv = rg.getDataValidations();
  rg.clearDataValidations();
  try { rg.setValues(vals); SpreadsheetApp.flush(); } finally { rg.setDataValidations(dv); }
}
function cadastra_(rg, vals) {
  const dv = rg.getDataValidations();
  dv.forEach((linha, i) => linha.forEach((d, j) => {
    const v = vals[i][j];
    if (!d || v === '' || v === null || v === undefined) return;
    if (d.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) return;
    const lista = d.getCriteriaValues()[0];
    if (!lista || lista.getSheet().getName() !== 'CADASTROS') return;
    const atual = lista.getValues().map(r => String(r[0]).trim());
    if (atual.indexOf(String(v).trim()) >= 0) return;
    const k = atual.indexOf('');
    if (k >= 0) lista.getCell(k + 1, 1).setValue(v);
  }));
}

// Colunas da liberação pelo app na aba PATIOS: AK = "S", AL = quem liberou, AM = quando
// (a coluna AJ é o "Mapa de arraste (último)" da planilha nova)
const LIB_COL = 37;
function patiosLib_() {
  const sh = ss_().getSheetByName('PATIOS');
  colunas_(sh, LIB_COL + 2);
  const cab = sh.getRange(1, LIB_COL, 1, 3).getValues()[0];
  if (!cab[0]) sh.getRange(1, LIB_COL, 1, 3).setValues([['Liberado p/ arraste pelo app (S)', 'Liberado por', 'Liberado em']]);
  return sh;
}

function dados_() {
  const ss = ss_();
  const out = { ts: Date.now(), arv: [], fol: [], cad: {}, patios: {}, autef: {} };
  // ARVORES
  let sh = ss.getSheetByName('ARVORES');
  let n = sh.getLastRow() - 1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  sh.getRange(2, 9, n, 5).getValues().forEach((r, i) => {
    if (r.some(v => v !== '')) out.arv.push([ids[i][0]].concat(r.map(texto_)));
  });
  // FOLHAS
  sh = ss.getSheetByName('FOLHAS');
  n = sh.getLastRow() - 1;
  sh.getRange(2, 1, n, 11).getValues().forEach(r => {
    const v = r.slice(5, 11);
    if (v.some(x => x !== '')) out.fol.push([r[0]].concat(v.map(texto_)));
  });
  // LISTAS
  Object.keys(ABAS).forEach(tipo => {
    const c = ABAS[tipo], s = ss.getSheetByName(c.aba);
    colunas_(s, c.fid || c.uid);
    const last = s.getLastRow();
    out[tipo] = [];
    if (last < 2) return;
    const nc = c.campos.length;
    const d = s.getRange(2, 1, last - 1, nc).getValues();
    const u = s.getRange(2, c.uid, last - 1, 1).getValues();
    const lote = c.lote ? s.getRange(2, c.lote, last - 1, 1).getValues() : null;
    const fid = c.fid ? s.getRange(2, c.fid, last - 1, 1).getValues() : null;
    d.forEach((r, i) => {
      if (!r.some(v => v !== '')) return;
      let id = String(u[i][0] || '');
      if (tipo === 'exped' && id.indexOf('|') > 0) return; // linhas geradas pelos embarques
      if (!id) { id = 'pl' + Utilities.getUuid().slice(0, 8); s.getRange(i + 2, c.uid).setValue(id); }
      const o = { id: id };
      c.campos.forEach((k, j) => o[k] = texto_(r[j]));
      if (lote) o.lote = texto_(lote[i][0]);
      if (fid) o.fid = String(fid[i][0] || '') || ('g:' + o.data + '|' + o.local + '|' + o.rom);
      out[tipo].push(o);
    });
  });
  // CADASTROS
  sh = ss.getSheetByName('CADASTROS');
  const cab = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0];
  const corpo = sh.getLastRow() > 2 ? sh.getRange(3, 1, sh.getLastRow() - 2, cab.length).getValues() : [];
  cab.forEach((h, j) => { if (h) out.cad[h] = corpo.map(r => r[j]).filter(v => v !== '').map(String); });
  // PATIOS: coordenada real e encerramento do arraste
  sh = ss.getSheetByName('PATIOS');
  sh.getRange(2, 1, sh.getLastRow() - 1, 23).getValues().forEach(r => {
    if (r[5] !== '' || r[6] !== '' || r[22] !== '') out.patios[r[0]] = { lat: r[5], lon: r[6], enc: r[22] };
  });
  // PATIOS: liberação para o arraste feita no app
  out.libera = [];
  sh = patiosLib_();
  const lp = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  sh.getRange(2, LIB_COL, lp.length, 3).getValues().forEach((r, i) => {
    if (String(r[0]).toUpperCase() === 'S') out.libera.push({ id: String(lp[i][0]).replace(/^P/i, ''), por: r[1], em: r[2] instanceof Date ? r[2].getTime() : '' });
  });
  // EMBARQUES
  out.embarque = [];
  sh = ss.getSheetByName('EMBARQUES');
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, EMB_CAB.length).getValues().forEach(r => {
    if (!r[11]) return;
    let d = {};
    try { d = JSON.parse(r[12] || '{}'); } catch (x) { }
    d.n = +r[0] || d.n; d.id = String(r[11]);
    out.embarque.push(d);
  });
  // SALDO_AUTEF: crédito e nome científico
  sh = ss.getSheetByName('SALDO_AUTEF');
  const sa = sh.getRange(4, 1, Math.max(1, sh.getLastRow() - 3), 6).getValues();
  for (const r of sa) {
    if (!r[0]) continue;
    if (String(r[0]).trim().toUpperCase() === 'TOTAL') break;
    out.autef[r[0]] = { c: r[2] || '', cr: Number(r[5]) || 0 };
  }
  return out;
}

// RASTREIO: o roteiro de cada tora (árvore + secção já romaneada), refeito a cada sincronização.
// Derruba = período da folha (início a fim); arraste e carregamento = 1º e último dia lançados para o pátio da árvore.
const RAS_CAB = ['Nº árvore', 'Secção', 'Espécie', 'Folha', 'Pátio', 'Derrubada (folha)', 'Arraste (pátio)', 'Carregamento (pátio)', 'Romaneio (data)', 'Local do romaneio', 'Vol. líquido (m³)', 'Conferência', 'Embarque nº', 'Data do embarque', 'Embarcada para', 'NF', 'GF', 'ID da tora'];
function rastreio_() {
  const ss = ss_(), tz = tz_();
  const f = d => d instanceof Date ? Utilities.formatDate(d, tz, 'dd/MM/yyyy') : (d === '' || d == null ? '' : String(d));
  const faixa = L => { if (!L || !L.length) return ''; L.sort((a, b) => a - b); const a = f(L[0]), b = f(L[L.length - 1]); return a === b ? a : a + ' a ' + b; };
  const pn = v => String(v === null || v === undefined ? '' : v).replace(/^P/i, '').trim();
  // árvores: folha
  let sh = ss.getSheetByName('ARVORES');
  const arv = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { arv[String(r[0])] = r[1]; });
  // folhas: início e fim da derruba
  sh = ss.getSheetByName('FOLHAS');
  const fol = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(r => { fol[String(r[0])] = [r[7], r[8]].filter(d => d instanceof Date); });
  // arraste e carregamento por pátio
  const porPatio = aba => { const s = ss.getSheetByName(aba), o = {}; if (s.getLastRow() < 2) return o;
    s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0] instanceof Date && r[1] !== '') (o[pn(r[1])] = o[pn(r[1])] || []).push(r[0]); }); return o; };
  const arr = porPatio('ARRASTE'), car = porPatio('CARREGAMENTO');
  // embarques
  const emb = {};
  sh = ss.getSheetByName('EMBARQUES');
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => { if (r[0] !== '') emb[String(r[0])] = { data: r[1], nf: r[2], gf: r[3], dest: r[4] }; });
  // romaneio
  sh = ss.getSheetByName('ROMANEIO');
  const out = [];
  const last = sh.getLastRow();
  if (last > 1) {
    colunas_(sh, ROM_EMB);
    sh.getRange(2, 1, last - 1, ROM_EMB).getValues().forEach(r => {
      const a = r[3];
      if (a === '' || a === null) return;
      if ([5, 6, 7, 8, 9].every(j => r[j] === '')) return; // linha sem medida não conta
      const folha = arv[String(a)];
      const pat = pn(r[19]);
      const fl = fol[String(folha)] || [];
      const e = emb[String(r[ROM_EMB - 1])] || null;
      out.push([a, String(r[4]).toUpperCase(), r[17], folha === undefined ? '' : folha, pat ? 'P' + pat : '', faixa(fl.slice()), faixa((arr[pat] || []).slice()), faixa((car[pat] || []).slice()),
        r[0] instanceof Date ? f(r[0]) : r[0], r[1], r[22], r[23], r[ROM_EMB - 1], e ? f(e.data) : '', e ? e.dest : '', e ? e.nf : '', e ? e.gf : '', r[25]]);
    });
  }
  out.sort((x, y) => (+x[0] - +y[0]) || String(x[1]).localeCompare(String(y[1])));
  let rs = ss.getSheetByName('RASTREIO');
  if (!rs) { rs = ss.insertSheet('RASTREIO'); rs.setFrozenRows(1); }
  rs.clearContents();
  rs.getRange(1, 1, 1, RAS_CAB.length).setValues([RAS_CAB]).setFontWeight('bold');
  if (out.length) rs.getRange(2, 1, out.length, RAS_CAB.length).setValues(out);
}
