'use strict';
/* ===== Utilitários ===== */
const BRL = new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' });
const $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const semAcento = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
const p2 = n => String(n).padStart(2, '0');
const arred = n => Math.round(n * 100) / 100;
const dataBR = iso => iso.split('-').reverse().join('/');
const dataCurta = iso => iso.slice(8, 10) + '/' + iso.slice(5, 7);
const soma = (l, tipo) => l.filter(t => t.tipo === tipo).reduce((a, t) => a + t.valor, 0);
const nomeMes = m => {
  const [a, n] = m.split('-');
  const s = new Date(+a, n - 1, 1).toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' });
  return s.charAt(0).toUpperCase() + s.slice(1);
};

const rotuloMes = m => m === 'todos' ? 'Todos os meses' : nomeMes(m);

/* ===== Categorias ===== */
const CORES = { Moradia: '#5b8cff', Alimentação: '#f2a65f', Mercado: '#35c48f', Transporte: '#b48cff', Lazer: '#f2705f', Assinaturas: '#4cc9e6', Saúde: '#ff8fb1', Compras: '#c6d65a', Educação: '#e3b341', Transferências: '#7aa2c9', Renda: '#2fb38a', Outros: '#8d9ab5' };
const cor = c => CORES[c] || CORES.Outros;
// Regras testadas contra a descrição sem acento e em minúsculas
const REGRAS = [
  [/salario|folha de pagamento|rendimento|freela|proventos/, 'Renda'],
  [/aluguel|condominio|enel|sabesp|vivo|claro|internet|energia|cpfl|iptu|comgas/, 'Moradia'],
  [/amazon|mercado ?livre|shopee|magalu|renner|zara|americanas|aliexpress|shein/, 'Compras'],
  [/mercado|supermerc|carrefour|assai|pao de acucar|atacad|hortifruti/, 'Mercado'],
  [/ifood|restaurante|lanchonete|padaria|rappi|burger|cafe|pizza|mcdonald|subway/, 'Alimentação'],
  [/uber|99 ?pop|99app|posto|shell|ipiranga|sem parar|metro|combust|estaciona|bilhete unico|pedagio/, 'Transporte'],
  [/cinema|cinemark|steam|ingresso|show|viagem|hotel|airbnb|playstation|xbox|booking/, 'Lazer'],
  [/netflix|spotify|prime|disney|youtube|icloud|hbo|globoplay|apple\.com|google one|deezer/, 'Assinaturas'],
  [/farmacia|drogasil|raia|hospital|clinica|unimed|droga|dentista|laboratorio/, 'Saúde'],
  [/escola|faculdade|curso|udemy|alura|mensalidade|livraria/, 'Educação'],
  [/\bpix\b|\bted\b|\bdoc\b|transfer/, 'Transferências']
];
const categorizar = (desc, tipo) => {
  const d = semAcento(desc);
  const c = (REGRAS.find(([r]) => r.test(d)) || [, 'Outros'])[1];
  return c === 'Outros' && tipo === 'Entrada' ? 'Renda' : c;
};
const metodoDe = (desc, cartao) => {
  if (cartao) return 'Cartão de Crédito';
  const d = semAcento(desc);
  if (/\bpix\b/.test(d)) return 'Pix';
  if (/\b(ted|doc)\b/.test(d)) return 'TED';
  if (/boleto/.test(d)) return 'Boleto';
  return 'Débito';
};
// Pagamento de fatura aparece na conta e no cartão: ignora um dos lados para não contar em dobro
const PAG_FATURA = /(pag(amento|to)?\.?|pgto)\s*(de\s*|da\s*)?(fatura|cartao)|fatura\s*(do\s*)?(cartao|paga)|pagamento recebido|pagamento efetuado/;

/* ===== Leitura de extratos (CSV, OFX, Excel) ===== */
const lerTexto = buf => {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch (e) { return new TextDecoder('windows-1252').decode(buf); } // bancos brasileiros costumam usar ISO-8859-1
};

const dataOk = (a, m, d) => {
  a = +a; m = +m; d = +d;
  if (!(a >= 2000 && a <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
  return `${a}-${p2(m)}-${p2(d)}`;
};

function parseData(x) {
  let iso = null;
  if (x instanceof Date && !isNaN(x)) iso = new Date(x.getTime() + 12 * 36e5).toISOString().slice(0, 10);
  else if (typeof x === 'number') {
    if (Number.isInteger(x) && x > 36000 && x < 60000) iso = new Date(Math.round((x - 25569) * 864e5)).toISOString().slice(0, 10); // número serial do Excel
    else return null;
  }
  if (iso) { const [a, m, d] = iso.split('-'); return dataOk(a, m, d); }
  const s = String(x ?? '').trim();
  let m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return dataOk(m[1], m[2], m[3]);
  if ((m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/))) return dataOk(m[3].length === 2 ? '20' + m[3] : m[3], m[2], m[1]);
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})$/))) { // sem ano: assume o mais recente que não seja futuro
    const h = new Date();
    let r = dataOk(h.getFullYear(), m[2], m[1]);
    if (r && new Date(r + 'T12:00:00') > new Date(h.getTime() + 864e5)) r = dataOk(h.getFullYear() - 1, m[2], m[1]);
    return r;
  }
  return null;
}

function parseValor(x) {
  if (typeof x === 'number') return isFinite(x) ? x : null;
  let s = String(x ?? '').trim();
  if (!s) return null;
  let neg = /^\(.*\)$/.test(s) || /\s[Dd]$/.test(s);
  s = s.replace(/[−–]/g, '-').replace(/[^\d,.\-]/g, '');
  if (s.includes('-')) { neg = true; s = s.replace(/-/g, ''); }
  if (!/\d/.test(s)) return null;
  const vir = s.lastIndexOf(','), pto = s.lastIndexOf('.');
  if (vir >= 0 && pto >= 0) s = vir > pto ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  else if (vir >= 0) s = (s.match(/,/g) || []).length > 1 ? s.replace(/,/g, '') : s.replace(',', '.');
  else if (pto >= 0 && ((s.match(/\./g) || []).length > 1 || /\.\d{3}$/.test(s))) s = s.replace(/\./g, '');
  const n = parseFloat(s);
  return isNaN(n) ? null : (neg ? -n : n);
}

function dividir(linha, d) {
  const out = []; let cur = '', asp = false;
  for (let i = 0; i < linha.length; i++) {
    const c = linha[i];
    if (c === '"') { if (asp && linha[i + 1] === '"') { cur += '"'; i++; } else asp = !asp; }
    else if (c === d && !asp) { out.push(cur); cur = ''; }
    else cur += c;
  }
  out.push(cur);
  return out.map(s => s.trim());
}

function parseCSV(txt) {
  const linhas = txt.replace(/^\uFEFF/, '').split(/\r\n|\n|\r/).filter(l => l.trim() !== '');
  const amostra = linhas.slice(0, 40).join('\n');
  const conta = d => amostra.split(d).length - 1;
  const delim = [';', '\t', ','].sort((a, b) => conta(b) - conta(a))[0];
  return linhas.map(l => dividir(l, delim));
}

function parseOFX(txt) {
  const pega = (b, t) => { const m = b.match(new RegExp('<' + t + '>([^<\\r\\n]*)', 'i')); return m ? m[1].trim().replace(/&amp;/g, '&') : ''; };
  const org = pega(txt, 'ORG');
  const itens = [];
  txt.split(/<STMTTRN>/i).slice(1).forEach(b => {
    const dt = pega(b, 'DTPOSTED');
    const data = dataOk(dt.slice(0, 4), dt.slice(4, 6), dt.slice(6, 8));
    const v = parseFloat(pega(b, 'TRNAMT').replace(',', '.'));
    if (!data || !v) return;
    const partes = [...new Set([pega(b, 'MEMO'), pega(b, 'NAME')].filter(Boolean))];
    itens.push({ data, desc: partes.join(' – ') || 'Sem descrição', v });
  });
  return { itens, banco: org };
}

// Procura a linha de cabeçalho (os bancos colocam textos soltos antes da tabela)
function acharCabecalho(rows) {
  const chaves = /^(data|date|descri|hist|lancamento|valor|amount|title|titulo|estabelec|credito|debito|entrada|saida|saldo|memo)/;
  for (let i = 0; i < Math.min(rows.length, 50); i++) {
    const n = rows[i].map(semAcento).filter(Boolean);
    if (n.some(c => /^(data|date)/.test(c)) && n.filter(c => chaves.test(c)).length >= 2) return i;
  }
  return -1;
}

function mapearColunas(cab) {
  const n = cab.map(semAcento);
  const idx = re => n.findIndex(c => re.test(c));
  const datas = n.map((x, i) => [x, i]).filter(([x]) => /^(data|date)/.test(x));
  const data = (datas.find(([x]) => !/contabil|saldo/.test(x)) || datas[0] || [0, -1])[1];
  const descs = n.map((x, i) => [x, i])
    .filter(([x, i]) => i !== data && !/^(data|date)/.test(x) && /descri|historico|lancamento|title|titulo|estabelec|memo|detalhe|favorecido|beneficiario/.test(x))
    .map(([, i]) => i);
  return { data, descs, valor: idx(/^(valor|amount|quantia)/), cred: idx(/credito|entrada/), deb: idx(/debito|saida/), tipo: idx(/^(tipo|natureza|d\/c|dc$)/) };
}

// Sem cabeçalho: deduz as colunas pelo conteúdo da primeira linha que tem data
function adivinharColunas(rows) {
  for (const r of rows.slice(0, 60)) {
    const iD = r.findIndex(x => parseData(x));
    if (iD < 0) continue;
    const iDesc = r.findIndex((x, i) => i !== iD && /[a-zA-Z]/.test(String(x)));
    const iVal = r.findIndex((x, i) => i !== iD && i !== iDesc && String(x).trim() !== '' && parseValor(x) !== null && !parseData(x));
    if (iVal >= 0) return { data: iD, descs: iDesc >= 0 ? [iDesc] : [], valor: iVal, cred: -1, deb: -1, tipo: -1 };
  }
  return null;
}

function linhaParaItem(r, c, opts) {
  const data = parseData(r[c.data]);
  if (!data) return null;
  let v = null, definido = false;
  if (c.valor >= 0) v = parseValor(r[c.valor]);
  else {
    const cr = c.cred >= 0 ? parseValor(r[c.cred]) : null;
    const db = c.deb >= 0 ? parseValor(r[c.deb]) : null;
    if (cr) v = Math.abs(cr); else if (db) v = -Math.abs(db);
    definido = true;
  }
  if (!v) return null;
  if (!definido && c.tipo >= 0) {
    const t = semAcento(r[c.tipo]);
    if (/debito|saida|despesa|^d$/.test(t)) { v = -Math.abs(v); definido = true; }
    else if (/credito|entrada|receita|^c$/.test(t)) { v = Math.abs(v); definido = true; }
  }
  if (!definido && opts.cartao) v = -v; // fatura: compra vem positiva
  let partes = c.descs.map(i => String(r[i] ?? '').trim()).filter(Boolean);
  partes = [...new Set(partes.filter((p, i) => !partes.some((q, j) => j !== i && q.length > p.length && semAcento(q).includes(semAcento(p)))))];
  const desc = partes.join(' – ') || 'Sem descrição';
  if (/^(saldo|sdo)\b/.test(semAcento(desc))) return null;
  return { data, desc, v: opts.inverter ? -v : v };
}

function itensDeLinhas(rows, opts) {
  const h = acharCabecalho(rows);
  const c = h >= 0 ? mapearColunas(rows[h]) : adivinharColunas(rows);
  if (!c || c.data < 0 || (c.valor < 0 && c.cred < 0 && c.deb < 0)) return { itens: [] };
  const itens = rows.slice(h + 1).map(r => linhaParaItem(r, c, opts)).filter(Boolean);
  return { itens };
}

const URL_XLSX = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
const carregarXLSX = () => window.XLSX ? Promise.resolve() : new Promise((ok, erro) => {
  const s = document.createElement('script');
  s.src = URL_XLSX; s.onload = ok;
  s.onerror = () => erro(new Error('Não consegui carregar o leitor de Excel. Verifique a internet ou exporte o extrato em CSV ou OFX.'));
  document.head.appendChild(s);
});

/* ===== Leitura de PDF (pdf.js carregado só quando precisa) ===== */
const URL_PDF = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf';
async function carregarPDF() {
  if (window.pdfjsLib) return;
  await new Promise((ok, erro) => {
    const s = document.createElement('script');
    s.src = URL_PDF + '.min.js'; s.onload = ok;
    s.onerror = () => erro(new Error('Não consegui carregar o leitor de PDF. Verifique a internet ou exporte o extrato em OFX ou CSV.'));
    document.head.appendChild(s);
  });
  const w = await (await fetch(URL_PDF + '.worker.min.js')).text();
  pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([w], { type: 'text/javascript' }));
}
async function lerPDF(buf) {
  await carregarPDF();
  let pdf;
  try { pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise; }
  catch (e) { throw new Error(e && e.name === 'PasswordException' ? 'PDF protegido por senha. Salve uma cópia sem senha e tente de novo.' : 'Não consegui abrir este PDF.'); }
  const linhas = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const c = await (await pdf.getPage(p)).getTextContent();
    const grupos = [];
    c.items.filter(i => i.str.trim()).forEach(i => {
      const x = i.transform[4], y = i.transform[5];
      let g = grupos.find(g => Math.abs(g.y - y) < 3);
      if (!g) grupos.push(g = { y, t: [] });
      g.t.push({ x, s: i.str.trim() });
    });
    grupos.sort((a, b) => b.y - a.y).forEach(g => linhas.push(g.t.sort((a, b) => a.x - b.x).map(t => t.s).join(' ')));
  }
  const texto = linhas.join('\n');
  if (texto.replace(/\s/g, '').length < 30) throw new Error('Este PDF parece ser uma imagem (escaneado) e não tem texto para ler. Exporte o extrato em OFX ou CSV no app do banco.');
  return { linhas, texto };
}

const MESES = { jan: 1, fev: 2, mar: 3, abr: 4, mai: 5, jun: 6, jul: 7, ago: 8, set: 9, out: 10, nov: 11, dez: 12 };
const RE_VAL = /(?:−|-)?\s?(?:R\$\s?)?(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}(?:\s?[CD]\b|-)?(?!\d)/g;
const RE_CRED = /recebid|credito|deposito|salario|rendimento|estorno|reembols|resgate|cashback|pagamento recebido|pagamento efetuado/;
const RE_DEB = /enviad|compra|debito|saque|tarifa|boleto|pagamento de|pgto|pix env/;
// Cada linha do PDF que começa com data e tem um valor vira um lançamento (confira na prévia antes de importar)
function itensDePDF(linhas, opts) {
  const brutos = [];
  linhas.forEach(l => {
    let m = l.match(/^(\d{1,2}\/\d{1,2}(?:\/\d{2,4})?)\s+(.*)$/), data = null, resto;
    if (m) { data = parseData(m[1]); resto = m[2]; }
    else if ((m = l.match(/^(\d{1,2})\s+(jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)[a-z]*\.?(?:\s+(\d{4}))?\s+(.*)$/i))) {
      const h = new Date(), mes = MESES[m[2].toLowerCase()];
      data = dataOk(m[3] || h.getFullYear(), mes, m[1]);
      if (!m[3] && data && new Date(data + 'T12:00:00') > new Date(h.getTime() + 864e5)) data = dataOk(h.getFullYear() - 1, mes, m[1]);
      resto = m[4];
    }
    if (!data) return;
    const vals = [...resto.matchAll(RE_VAL)];
    if (!vals.length) return;
    const v = parseValor(vals[0][0]);
    const desc = resto.slice(0, vals[0].index).replace(/\s+/g, ' ').replace(/R\$$/, '').trim();
    if (!v || !desc || /^(saldo|sdo|total|subtotal|limite|pagamento minimo)/.test(semAcento(desc))) return;
    brutos.push({ data, desc, v });
  });
  const temNeg = brutos.some(b => b.v < 0);
  return brutos.map(b => {
    let v = b.v;
    if (v > 0) {
      const d = semAcento(b.desc);
      if (opts.cartao) v = RE_CRED.test(d) ? v : -v;
      else if (RE_CRED.test(d)) v = v;
      else if (RE_DEB.test(d) || !temNeg) v = -v;
    }
    return { data: b.data, desc: b.desc, v: opts.inverter ? -v : v };
  });
}

/* ===== Estado e armazenamento (fica só no navegador) ===== */
const CHAVE = 'meudinheiro:v1';
const estado = { extratos: [], tx: [], mes: '', banco: '', aba: 'painel', graficos: {} };

function salvar() {
  try { localStorage.setItem(CHAVE, JSON.stringify({ extratos: estado.extratos, tx: estado.tx })); }
  catch (e) { avisar('Não consegui salvar neste navegador. Os dados valem só até fechar a página.'); }
}
function carregar() {
  try {
    const d = JSON.parse(localStorage.getItem(CHAVE) || 'null');
    if (d && Array.isArray(d.tx) && Array.isArray(d.extratos)) { estado.extratos = d.extratos; estado.tx = d.tx; }
  } catch (e) { /* começa vazio */ }
}

let tAviso;
function avisar(txt) {
  const a = $('aviso');
  a.textContent = txt; a.hidden = false;
  clearTimeout(tAviso);
  tAviso = setTimeout(() => { a.hidden = true; }, 5500);
}

const bancoDe = t => (estado.extratos.find(e => e.id === t.extratoId) || {}).banco || 'Sem banco';
const doPeriodo = () => estado.tx.filter(t => (estado.mes === 'todos' || t.data.startsWith(estado.mes)) && (!estado.banco || bancoDe(t) === estado.banco));
const contaveis = l => l.filter(t => !t.ignorar);

function reaplicarFaturas() {
  const cartoes = new Set(estado.extratos.filter(e => e.tipoConta === 'cartao').map(e => e.id));
  estado.tx.forEach(t => {
    if (t.manual) return; // escolha do usuário vale mais
    t.ignorar = PAG_FATURA.test(semAcento(t.original)) && (cartoes.has(t.extratoId) || cartoes.size > 0);
  });
}

function adicionarExtrato({ banco, tipoConta, arquivo, itens }) {
  const cartao = tipoConta === 'cartao';
  const id = 'x' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
  const existentes = new Set(estado.tx.map(t => t.chave));
  const seq = {}, novas = [];
  let dup = 0;
  itens.forEach(i => {
    const tipo = i.v > 0 ? 'Entrada' : 'Saída', valor = arred(Math.abs(i.v));
    const base = [semAcento(banco), i.data, semAcento(i.desc), valor, tipo].join('|');
    seq[base] = (seq[base] || 0) + 1;
    const chave = base + '|' + seq[base];
    if (existentes.has(chave)) { dup++; return; } // mesma compra de um arquivo já importado
    novas.push({ id: id + '-' + novas.length, extratoId: id, chave, data: i.data, descricao: i.desc, original: i.desc, valor, tipo, metodo: metodoDe(i.desc, cartao), categoria: categorizar(i.desc, tipo), ignorar: false });
  });
  if (!novas.length) return { novas: 0, dup };
  estado.extratos.push({ id, banco, tipoConta, arquivo, importadoEm: Date.now() });
  estado.tx.push(...novas);
  reaplicarFaturas();
  estado.mes = novas.map(t => t.data.slice(0, 7)).sort().pop();
  estado.banco = '';
  salvar();
  return { novas: novas.length, dup };
}

/* ===== Dados de exemplo ===== */
function itensExemplo() {
  const hoje = new Date(), itens = [];
  const base = [
    [5, 'SALÁRIO EMPRESA XPTO LTDA', 8450, 1], [27, 'FREELA DESIGN', 900, 1], [18, 'PIX RECEBIDO JOAO SILVA', 350, 1],
    [10, 'ALUGUEL IMOBILIARIA CENTRAL', 2100, -1], [12, 'ENEL DISTRIBUICAO', 186.4, -1], [8, 'VIVO FIBRA', 129.9, -1],
    [3, 'CARREFOUR HIPER', 412.35, -1], [14, 'ASSAI ATACADISTA', 287.9, -1], [22, 'PAO DE ACUCAR', 163.2, -1],
    [4, 'UBER *TRIP', 23.9, -1], [9, 'UBER *TRIP', 31.4, -1], [17, '99 POP', 18.7, -1], [25, 'POSTO SHELL', 210, -1],
    [6, 'IFOOD *RESTAURANTE', 58.9, -1], [13, 'IFOOD *RESTAURANTE', 72.5, -1], [20, 'PADARIA ESTRELA', 24.8, -1],
    [7, 'NETFLIX.COM', 55.9, -1], [7, 'SPOTIFY', 23.9, -1], [11, 'DROGASIL', 94.3, -1], [19, 'CINEMARK', 64, -1],
    [16, 'AMAZON MARKETPLACE', 189.9, -1], [21, 'PIX ENVIADO MARIA SOUZA', 120, -1]
  ];
  for (let m = 0; m < 4; m++) {
    base.forEach(([dia, desc, valor, sinal]) => {
      const d = new Date(hoje.getFullYear(), hoje.getMonth() - m, dia);
      if (d > hoje) return;
      const v = sinal < 0 ? valor * (1 + ((m * 3 + dia) % 5) / 50) : valor;
      itens.push({ data: `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`, desc, v: arred(v) * sinal });
    });
  }
  return itens;
}

/* ===== Renderização ===== */
const cssVar = n => getComputedStyle(document.documentElement).getPropertyValue(n).trim();

function atualizarFiltros() {
  const meses = [...new Set(estado.tx.map(t => t.data.slice(0, 7)))].sort().reverse();
  if (!(estado.mes === 'todos' && meses.length > 1) && !meses.includes(estado.mes)) estado.mes = meses[0] || '';
  $('selMes').innerHTML = (meses.length > 1 ? '<option value="todos">Todos os meses (soma)</option>' : '') + meses.map(m => `<option value="${m}">${nomeMes(m)}</option>`).join('');
  $('selMes').value = estado.mes;
  const bancos = [...new Set(estado.extratos.map(e => e.banco))].sort((a, b) => a.localeCompare(b, 'pt-BR'));
  if (estado.banco && !bancos.includes(estado.banco)) estado.banco = '';
  $('selBanco').innerHTML = '<option value="">Todos os bancos</option>' + bancos.map(b => `<option value="${esc(b)}">${esc(b)}</option>`).join('');
  $('selBanco').value = estado.banco;
  const chip = (v, t) => `<button class="chip" data-b="${esc(v)}" aria-pressed="${estado.banco === v}">${esc(t)}</button>`;
  $('chips').innerHTML = chip('', 'Todos os bancos') + bancos.map(b => chip(b, b)).join('');
}

function renderMetricas() {
  const l = contaveis(doPeriodo()), e = soma(l, 'Entrada'), s = soma(l, 'Saída'), saldo = e - s;
  const taxa = e > 0 ? (saldo / e) * 100 : 0;
  $('tituloMes').textContent = estado.mes ? rotuloMes(estado.mes) + (estado.banco ? ' • ' + estado.banco : '') : '—';
  $('mEntradas').textContent = BRL.format(e);
  $('mSaidas').textContent = BRL.format(s);
  $('mSaldo').textContent = BRL.format(saldo);
  $('mSaldo').className = saldo >= 0 ? 'entrada' : 'saida';
  $('mTaxa').textContent = taxa.toFixed(1).replace('.', ',') + '%';
  $('mTaxa').className = taxa >= 0 ? 'entrada' : 'saida';
}

function renderGraficos() {
  Object.values(estado.graficos).forEach(g => g.destroy());
  estado.graficos = {};
  if (estado.aba !== 'painel' || !estado.mes) return;
  const l = contaveis(doPeriodo());
  const porCat = {};
  l.filter(t => t.tipo === 'Saída').forEach(t => { porCat[t.categoria] = (porCat[t.categoria] || 0) + t.valor; });
  const cats = Object.keys(porCat).sort((a, b) => porCat[b] - porCat[a]);
  const temChart = typeof Chart !== 'undefined';
  $('gCategorias').hidden = !temChart || !cats.length;
  $('semCat').hidden = temChart && cats.length > 0;
  $('semCat').textContent = temChart ? 'Sem saídas neste período.' : 'Não foi possível carregar os gráficos. Verifique a internet.';
  $('gFluxo').hidden = !temChart || !l.length;
  $('semFluxo').hidden = temChart && l.length > 0;
  $('semFluxo').textContent = temChart ? 'Sem movimentação neste período.' : 'Não foi possível carregar os gráficos. Verifique a internet.';
  if (!temChart) return;

  const texto = cssVar('--texto'), grade = cssVar('--borda');
  Chart.defaults.color = cssVar('--suave');
  Chart.defaults.font.family = "'Plus Jakarta Sans', system-ui, sans-serif";

  if (cats.length) estado.graficos.cat = new Chart($('gCategorias'), {
    type: 'doughnut',
    data: { labels: cats, datasets: [{ data: cats.map(c => porCat[c]), backgroundColor: cats.map(cor), borderColor: cssVar('--painel'), borderWidth: 3 }] },
    options: { maintainAspectRatio: false, cutout: '62%', plugins: { legend: { position: 'bottom', labels: { color: texto, boxWidth: 12 } }, tooltip: { callbacks: { label: c => ` ${c.label}: ${BRL.format(c.parsed)}` } } } }
  });

  if (l.length && estado.mes === 'todos') {
    const ms = [...new Set(l.map(t => t.data.slice(0, 7)))].sort();
    const por = tipo => ms.map(m => arred(soma(l.filter(t => t.data.startsWith(m)), tipo)));
    estado.graficos.fluxo = new Chart($('gFluxo'), {
      type: 'bar',
      data: { labels: ms.map(m => nomeMes(m).slice(0, 3) + '/' + m.slice(2, 4)), datasets: [
        { label: 'Entradas', data: por('Entrada'), backgroundColor: cssVar('--entrada') },
        { label: 'Saídas', data: por('Saída'), backgroundColor: cssVar('--saida') }
      ] },
      options: { maintainAspectRatio: false, plugins: { legend: { labels: { color: texto } }, tooltip: { callbacks: { label: c => ` ${c.dataset.label}: ${BRL.format(c.parsed.y)}` } } },
        scales: { x: { grid: { display: false } }, y: { grid: { color: grade }, ticks: { callback: v => BRL.format(v) } } } }
    });
  } else if (l.length) {
    const [a, m] = estado.mes.split('-').map(Number);
    const hoje = new Date();
    const ultimo = (hoje.getFullYear() === a && hoje.getMonth() + 1 === m) ? hoje.getDate() : new Date(a, m, 0).getDate();
    const dias = Array.from({ length: ultimo }, (_, i) => i + 1);
    const acumular = tipo => { let tot = 0; return dias.map(d => { tot += l.filter(t => t.tipo === tipo && +t.data.slice(8, 10) === d).reduce((x, t) => x + t.valor, 0); return arred(tot); }); };
    estado.graficos.fluxo = new Chart($('gFluxo'), {
      type: 'line',
      data: { labels: dias.map(d => p2(d) + '/' + p2(m)), datasets: [
        { label: 'Entradas', data: acumular('Entrada'), borderColor: cssVar('--entrada'), backgroundColor: cssVar('--entrada') + '22', fill: true, tension: .3, pointRadius: 0 },
        { label: 'Saídas', data: acumular('Saída'), borderColor: cssVar('--saida'), backgroundColor: cssVar('--saida') + '22', fill: true, tension: .3, pointRadius: 0 }
      ] },
      options: { maintainAspectRatio: false, interaction: { mode: 'index', intersect: false }, plugins: { legend: { labels: { color: texto } }, tooltip: { callbacks: { label: c => ` ${c.dataset.label}: ${BRL.format(c.parsed.y)}` } } },
        scales: { x: { grid: { display: false }, ticks: { maxTicksLimit: 6 } }, y: { grid: { color: grade }, ticks: { callback: v => BRL.format(v) } } } }
    });
  }
}

function renderLista() {
  if (estado.aba !== 'transacoes') return;
  const q = semAcento($('busca').value), cat = $('fCategoria').value, tipo = $('fTipo').value;
  const l = doPeriodo()
    .filter(t => (!q || semAcento(t.descricao + ' ' + t.original).includes(q)) && (!cat || t.categoria === cat) && (!tipo || t.tipo === tipo))
    .sort((x, y) => y.data.localeCompare(x.data));
  const nomes = new Map(estado.extratos.map(e => [e.id, e.banco]));
  $('lista').innerHTML = l.length ? l.map(t => {
    const ent = t.tipo === 'Entrada';
    return `<li><button class="linha${t.ignorar ? ' ignorada' : ''}" data-id="${esc(t.id)}" aria-label="Editar ${esc(t.descricao)}">
      <span class="l-data">${t.data.slice(8, 10)}/${t.data.slice(5, 7)}</span>
      <span class="l-desc">${esc(t.descricao)}${t.ignorar ? '<span class="selo">fora dos totais</span>' : ''}</span>
      <span class="l-banco">${esc(nomes.get(t.extratoId) || 'Sem banco')}</span>
      <span class="l-cat tag"><i style="background:${cor(t.categoria)}"></i>${esc(t.categoria)}</span>
      <span class="l-valor num ${ent ? 'entrada' : 'saida'}">${ent ? '+' : '−'} ${BRL.format(t.valor)}</span>
    </button></li>`;
  }).join('') : '<li class="vazio">Nenhuma transação encontrada com esses filtros.</li>';
  $('contagem').textContent = l.length ? `${l.length} ${l.length === 1 ? 'lançamento' : 'lançamentos'} • toque em um para renomear ou mudar a categoria` : '';
}

function renderExtratos() {
  if (estado.aba !== 'extratos') return;
  $('listaExtratos').innerHTML = estado.extratos.map(e => {
    const datas = estado.tx.filter(t => t.extratoId === e.id).map(t => t.data).sort();
    return `<article class="card extrato" data-id="${esc(e.id)}">
      <div class="ex-topo">
        <label class="ex-nome"><span>Nome do banco</span><input type="text" value="${esc(e.banco)}" maxlength="40" data-acao="renomear"></label>
        <button class="btn perigo" data-acao="excluir" aria-label="Excluir extrato ${esc(e.banco)}"><i class="fa-solid fa-trash" aria-hidden="true"></i></button>
      </div>
      <p class="ex-info">${datas.length} lançamentos${datas.length ? ' • ' + dataBR(datas[0]) + ' a ' + dataBR(datas[datas.length - 1]) : ''}</p>
      <p class="ex-info">${e.tipoConta === 'cartao' ? 'Fatura de cartão' : 'Conta corrente'} • ${esc(e.arquivo)}</p>
    </article>`;
  }).join('');
}

/* ===== Resumo por banco ===== */
function renderBancos() {
  const base = estado.tx.filter(t => !t.ignorar && (estado.mes === 'todos' || t.data.startsWith(estado.mes)));
  const nomes = [...new Set(estado.extratos.map(e => e.banco))].sort((a, b) => a.localeCompare(b, 'pt-BR'));
  $('cBancos').hidden = nomes.length < 2;
  const lin = (nome, l, tag) => {
    const e = soma(l, 'Entrada'), s = soma(l, 'Saída');
    return `<${tag} class="linhaBanco"${tag === 'button' ? ` data-b="${esc(nome === 'Total' ? '' : nome)}"` : ''}><span>${esc(nome)}</span><span class="entrada">${BRL.format(e)}</span><span class="saida">${BRL.format(s)}</span><span class="num ${e - s >= 0 ? 'entrada' : 'saida'}">${BRL.format(e - s)}</span></${tag}>`;
  };
  $('tabBancos').innerHTML = '<div class="linhaBanco cab"><span>Banco</span><span>Entradas</span><span>Saídas</span><span class="num">Saldo</span></div>'
    + nomes.map(b => lin(b, base.filter(t => bancoDe(t) === b), 'button')).join('') + lin('Total', base, 'button');
}

/* ===== Dicas de economia (análise local, nada sai do aparelho) ===== */
function renderDicas() {
  if (estado.aba !== 'dicas') return;
  const R = n => BRL.format(n);
  const todas = contaveis(estado.tx.filter(t => !estado.banco || bancoDe(t) === estado.banco));
  const meses = [...new Set(todas.map(t => t.data.slice(0, 7)))].sort();
  const atual = estado.mes === 'todos' ? '' : estado.mes;
  const l = atual ? todas.filter(t => t.data.startsWith(atual)) : todas;
  const nM = atual ? 1 : Math.max(1, meses.length);
  const ent = soma(l, 'Entrada'), sai = soma(l, 'Saída'), s = l.filter(t => t.tipo === 'Saída');
  const total = lst => lst.reduce((a, t) => a + t.valor, 0);
  const cat = (lst, c) => total(lst.filter(t => t.categoria === c));
  const per = atual ? 'neste mês' : 'no período';
  const D = [], add = (tipo, icone, titulo, texto, eco = 0) => D.push({ tipo, icone, titulo, texto, eco });

  if (ent > 0) {
    const sobra = ent - sai, meta = ent * .2;
    if (sobra < 0) add('alerta', 'fa-triangle-exclamation', 'Você gastou mais do que ganhou', `As saídas passaram das entradas em ${R(-sobra)} ${per}. Corte primeiro os gastos variáveis (lazer, delivery, compras) e evite cheque especial e rotativo do cartão.`);
    else if (sobra < meta) add('dica', 'fa-piggy-bank', 'Dá para guardar mais', `Você guardou ${(sobra / ent * 100).toFixed(0)}% da renda ${per}. A referência comum é 20%: faltam ${R(meta - sobra)}.`, meta - sobra);
    else add('ok', 'fa-circle-check', 'Boa taxa de economia', `Você guardou ${(sobra / ent * 100).toFixed(0)}% da renda ${per}. Priorize uma reserva de emergência de 3 a 6 meses de gastos antes de investir em prazos longos.`);
    const desejos = ['Lazer', 'Alimentação', 'Compras', 'Assinaturas'].reduce((a, c) => a + cat(s, c), 0);
    if (desejos > ent * .3) add('dica', 'fa-scale-balanced', 'Gastos do dia a dia pesam na renda', `Lazer, alimentação fora, compras e assinaturas somam ${R(desejos)} (${(desejos / ent * 100).toFixed(0)}% da renda). Pela regra 50/30/20, o ideal é até 30%.`, desejos - ent * .3);
    const mor = cat(s, 'Moradia');
    if (mor > ent * .35) add('dica', 'fa-house', 'Moradia ocupa muito da renda', `Contas de casa somam ${R(mor)} (${(mor / ent * 100).toFixed(0)}% da renda). Vale renegociar internet, telefone e energia, ou comparar planos.`);
  }
  if (atual) {
    const ant = meses.filter(m => m < atual);
    if (ant.length) Object.keys(CORES).filter(c => !['Renda', 'Transferências', 'Moradia', 'Outros'].includes(c)).forEach(c => {
      const media = ant.reduce((a, m) => a + cat(todas.filter(t => t.tipo === 'Saída' && t.data.startsWith(m)), c), 0) / ant.length, v = cat(s, c);
      if (v > media * 1.25 && v - media >= 50) add('alerta', 'fa-arrow-trend-up', `${c} subiu`, `Você gastou ${R(v)} em ${c}, contra média de ${R(media)} nos meses anteriores (+${R(v - media)}). Se não foi pontual, defina um teto mensal para essa categoria.`, v - media);
    });
  }
  const ass = s.filter(t => t.categoria === 'Assinaturas');
  if (ass.length) {
    const nomes = [...new Set(ass.map(t => t.descricao))];
    add('dica', 'fa-repeat', `${nomes.length} ${nomes.length > 1 ? 'assinaturas' : 'assinatura'}`, `${nomes.slice(0, 5).join(', ')}: ${R(total(ass))} ${per}. Cancele as que você não usou nas últimas semanas.`, total(ass) * .3);
  }
  const del = s.filter(t => /ifood|rappi|uber ?eats|99 ?food/.test(semAcento(t.original)));
  if (del.length >= 4) add('dica', 'fa-utensils', 'Delivery frequente', `${del.length} pedidos somam ${R(total(del))} ${per}. Trocar metade por refeição em casa economiza cerca de ${R(total(del) / 2)}.`, total(del) / 2);
  const taxas = s.filter(t => /tarifa|juros|iof|multa|anuidade|encargo|mora/.test(semAcento(t.original)));
  if (taxas.length) add('alerta', 'fa-percent', 'Você pagou tarifas e juros', `${R(total(taxas))} em tarifas, juros, IOF ou multas ${per}. Peça isenção ao banco, considere conta sem mensalidade e pague a fatura inteira para fugir dos juros.`, total(taxas));
  const g = {};
  s.filter(t => !['Assinaturas', 'Moradia'].includes(t.categoria)).forEach(t => { (g[t.descricao] = g[t.descricao] || []).push(t.valor); });
  const peq = Object.entries(g).filter(([, v]) => v.length >= 4 && v.reduce((a, x) => a + x, 0) / v.length < 80).sort((a, b) => b[1].length - a[1].length)[0];
  if (peq) { const t = peq[1].reduce((a, x) => a + x, 0); add('dica', 'fa-coins', 'Gastos pequenos que se acumulam', `“${peq[0]}” apareceu ${peq[1].length} vezes e somou ${R(t)}. Reduzir pela metade renderia ${R(t / 2)}.`, t / 2); }
  const h = new Date();
  if (atual === `${h.getFullYear()}-${p2(h.getMonth() + 1)}` && ent > 0 && h.getDate() >= 5) {
    const proj = sai / h.getDate() * new Date(h.getFullYear(), h.getMonth() + 1, 0).getDate();
    if (proj > ent) add('alerta', 'fa-chart-line', 'Projeção do mês no vermelho', `No ritmo atual, as saídas chegam a cerca de ${R(proj)} no fim do mês, acima das entradas de ${R(ent)}. Reduza o ritmo agora.`);
  }
  const maior = s.slice().sort((a, b) => b.valor - a.valor)[0];
  if (maior) add('info', 'fa-magnifying-glass', 'Maior gasto', `${maior.descricao}: ${R(maior.valor)} em ${dataBR(maior.data)} (${maior.categoria}).`);

  const ordem = { alerta: 0, dica: 1, ok: 2, info: 3 };
  D.sort((a, b) => ordem[a.tipo] - ordem[b.tipo]);
  const eco = D.reduce((a, d) => a + d.eco, 0) / nM;
  $('dicasInfo').textContent = l.length
    ? `Análise feita no seu aparelho, sem enviar dados. ${eco > 0 ? `Potencial de economia estimado: ${R(eco)} por mês.` : ''} São estimativas por regras gerais, não consultoria financeira.`
    : 'Sem lançamentos neste período.';
  $('listaDicas').innerHTML = l.length ? D.map(d => `<article class="card dica ${d.tipo}"><i class="fa-solid ${d.icone}" aria-hidden="true"></i><div><h3>${esc(d.titulo)}</h3><p>${esc(d.texto)}</p>${d.eco > 0 ? `<span class="eco">Potencial: ${R(d.eco)}</span>` : ''}</div></article>`).join('') : '';
}

function renderTudo() {
  const vazio = estado.extratos.length === 0;
  $('vazio').hidden = !vazio;
  document.querySelectorAll('.aba').forEach(b => {
    if (b.dataset.aba === estado.aba) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current');
  });
  $('abas').hidden = vazio;
  $('barra').hidden = vazio || estado.aba === 'extratos';
  $('vPainel').hidden = vazio || estado.aba !== 'painel';
  $('vTransacoes').hidden = vazio || estado.aba !== 'transacoes';
  $('vExtratos').hidden = vazio || estado.aba !== 'extratos';
  $('vDicas').hidden = vazio || estado.aba !== 'dicas';
  $('chips').hidden = vazio || estado.aba === 'extratos';
  if (vazio) { renderGraficos(); return; }
  atualizarFiltros();
  renderMetricas();
  renderGraficos();
  renderLista();
  renderExtratos();
  renderBancos();
  renderDicas();
}

/* ===== Importar extrato ===== */
const BANCOS = ['Itaú', 'Nubank', 'Bradesco', 'Santander', 'Banco do Brasil', 'Caixa', 'Inter', 'C6 Bank', 'Mercado Pago', 'PicPay', 'BTG Pactual', 'Sicoob', 'Neon', 'Next'];
const PISTAS = [[/itau/, 'Itaú'], [/nubank|nu pagamentos|\bnu[_-]/, 'Nubank'], [/bradesco/, 'Bradesco'], [/santander/, 'Santander'], [/banco.?do.?brasil/, 'Banco do Brasil'], [/caixa/, 'Caixa'], [/banco.?inter|\binter\b/, 'Inter'], [/\bc6\b/, 'C6 Bank'], [/mercado.?pago/, 'Mercado Pago'], [/picpay/, 'PicPay'], [/btg/, 'BTG Pactual'], [/sicoob/, 'Sicoob']];
const imp = { arquivo: '', rows: null, ofx: null, pdf: null, itens: [] };

const abrir = d => { if (d.showModal) d.showModal(); else d.setAttribute('open', ''); };
const fechar = d => { if (d.close) d.close(); else d.removeAttribute('open'); };

function abrirImportar() {
  Object.assign(imp, { arquivo: '', rows: null, ofx: null, pdf: null, itens: [] });
  $('arquivo').value = '';
  $('dropTexto').textContent = 'Escolher arquivo';
  $('impCampos').hidden = true;
  $('impErro').hidden = true;
  $('impBanco').value = '';
  $('impTipo').value = 'conta';
  $('impInverter').checked = false;
  $('impConfirmar').disabled = true;
  $('listaBancos').innerHTML = [...new Set([...estado.extratos.map(e => e.banco), ...BANCOS])].map(b => `<option value="${esc(b)}">`).join('');
  abrir($('dlgImp'));
}

function erroImp(txt) {
  $('impErro').textContent = txt;
  $('impErro').hidden = !txt;
}

async function aoEscolherArquivo(file) {
  if (!file) return;
  erroImp('');
  $('impCampos').hidden = true;
  $('impConfirmar').disabled = true;
  $('dropTexto').textContent = file.name;
  if (file.size > 15 * 1024 * 1024) return erroImp('Arquivo grande demais (máximo 15 MB).');
  try {
    const buf = await file.arrayBuffer();
    const cab = new Uint8Array(buf.slice(0, 5));
    const ehPdf = /\.pdf$/i.test(file.name) || String.fromCharCode(...cab) === '%PDF-';
    imp.arquivo = file.name; imp.rows = null; imp.ofx = null; imp.pdf = null;
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    if (ehPdf) {
      imp.pdf = await lerPDF(buf);
      $('impTipo').value = /fatura|vencimento|limite de credito/.test(semAcento(imp.pdf.texto)) ? 'cartao' : 'conta';
    } else if (ext === 'xlsx' || ext === 'xls') {
      await carregarXLSX();
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      imp.rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
    } else {
      const txt = lerTexto(buf);
      if (/<OFX>|OFXHEADER/i.test(txt)) imp.ofx = parseOFX(txt); else imp.rows = parseCSV(txt);
    }
    if (!$('impBanco').value.trim()) {
      const pista = semAcento((imp.ofx ? imp.ofx.banco : '') + ' ' + file.name + ' ' + (imp.pdf ? imp.pdf.texto.slice(0, 2000) : ''));
      const achou = PISTAS.find(([r]) => r.test(pista));
      if (achou) $('impBanco').value = achou[1];
    }
    $('impCampos').hidden = false;
    reprocessar();
  } catch (e) {
    erroImp(e && e.message ? e.message : 'Não consegui ler este arquivo.');
  }
}

function reprocessar() {
  const opts = { cartao: $('impTipo').value === 'cartao', inverter: $('impInverter').checked };
  imp.itens = imp.ofx ? imp.ofx.itens.map(i => ({ ...i, v: opts.inverter ? -i.v : i.v })) : imp.pdf ? itensDePDF(imp.pdf.linhas, opts) : itensDeLinhas(imp.rows || [], opts).itens;
  const l = imp.itens;
  if (!l.length) {
    $('impResumo').textContent = '';
    $('impAmostra').innerHTML = '';
    erroImp('Não encontrei lançamentos neste arquivo. Ele precisa ter colunas de data, descrição e valor.');
  } else {
    erroImp('');
    const datas = l.map(i => i.data).sort();
    const e = l.filter(i => i.v > 0).reduce((a, i) => a + i.v, 0), s = l.filter(i => i.v < 0).reduce((a, i) => a - i.v, 0);
    $('impResumo').innerHTML = `<strong>${l.length} lançamentos</strong> de ${dataBR(datas[0])} a ${dataBR(datas[datas.length - 1])}<span>Entradas ${BRL.format(e)} • Saídas ${BRL.format(s)}</span>`;
    $('impAmostra').innerHTML = l.slice(0, 5).map(i => `<li><span>${dataCurta(i.data)}</span><span>${esc(i.desc)}</span><span class="${i.v > 0 ? 'entrada' : 'saida'}">${i.v > 0 ? '+' : '−'} ${BRL.format(Math.abs(i.v))}</span></li>`).join('');
  }
  validarImp();
}
const validarImp = () => { $('impConfirmar').disabled = !(imp.itens.length && $('impBanco').value.trim()); };

function confirmarImportacao() {
  const banco = $('impBanco').value.trim();
  if (!banco || !imp.itens.length) return;
  const r = adicionarExtrato({ banco, tipoConta: $('impTipo').value, arquivo: imp.arquivo, itens: imp.itens });
  fechar($('dlgImp'));
  if (!r.novas) { avisar('Esses lançamentos já estavam importados. Nada foi adicionado.'); return; }
  estado.aba = 'painel';
  renderTudo();
  window.scrollTo(0, 0);
  avisar(`${r.novas} lançamentos importados em ${banco}.` + (r.dup ? ` ${r.dup} repetidos foram ignorados.` : ''));
}

/* ===== Editar compra ===== */
let editando = null;
function abrirTx(id) {
  const t = estado.tx.find(x => x.id === id);
  if (!t) return;
  editando = t;
  $('eDesc').value = t.descricao;
  $('eOrig').textContent = t.original;
  $('eCat').value = t.categoria;
  $('eTipo').value = t.tipo;
  $('eIgnorar').checked = !!t.ignorar;
  $('eTodos').checked = false;
  $('eInfo').textContent = `${dataBR(t.data)} • ${bancoDe(t)} • ${t.metodo} • ${BRL.format(t.valor)}`;
  abrir($('dlgTx'));
}
function salvarTx() {
  const t = editando;
  if (!t) return;
  const nome = $('eDesc').value.trim() || t.original, cat = $('eCat').value;
  (($('eTodos').checked) ? estado.tx.filter(x => x.original === t.original) : [t]).forEach(x => { x.descricao = nome; x.categoria = cat; });
  t.tipo = $('eTipo').value;
  t.ignorar = $('eIgnorar').checked;
  t.manual = true;
  salvar(); fechar($('dlgTx')); renderTudo();
}
function removerExtratosVazios() {
  const usados = new Set(estado.tx.map(t => t.extratoId));
  estado.extratos = estado.extratos.filter(e => usados.has(e.id));
}
function excluirTx() {
  if (!editando || !confirm('Excluir esta compra?')) return;
  estado.tx = estado.tx.filter(t => t.id !== editando.id);
  removerExtratosVazios(); reaplicarFaturas();
  salvar(); fechar($('dlgTx')); renderTudo();
}

/* ===== Tema ===== */
function aplicarTema(t) {
  document.documentElement.dataset.tema = t;
  try { localStorage.setItem('tema', t); } catch (e) { /* sem armazenamento */ }
  const meta = document.querySelector('meta[name=theme-color]');
  if (meta) meta.content = cssVar('--fundo');
  renderGraficos();
}

/* ===== Eventos ===== */
['btnImportar', 'btnImportar2', 'btnImportar3'].forEach(id => { $(id).onclick = abrirImportar; });
$('btnExemplo').onclick = () => {
  adicionarExtrato({ banco: 'Banco Exemplo', tipoConta: 'conta', arquivo: 'dados fictícios de demonstração', itens: itensExemplo() });
  estado.aba = 'painel'; renderTudo();
  avisar('Dados fictícios carregados. Apague em Extratos quando quiser.');
};
$('btnTema').onclick = () => aplicarTema(document.documentElement.dataset.tema === 'escuro' ? 'claro' : 'escuro');
document.querySelectorAll('.aba').forEach(b => { b.onclick = () => { estado.aba = b.dataset.aba; renderTudo(); window.scrollTo(0, 0); }; });
$('selMes').onchange = e => { estado.mes = e.target.value; renderTudo(); };
$('selBanco').onchange = e => { estado.banco = e.target.value; renderTudo(); };
$('chips').onclick = e => { const b = e.target.closest('.chip'); if (b) { estado.banco = b.dataset.b; renderTudo(); } };
$('tabBancos').onclick = e => { const b = e.target.closest('button.linhaBanco'); if (b) { estado.banco = b.dataset.b; renderTudo(); window.scrollTo(0, 0); } };
['busca', 'fCategoria', 'fTipo'].forEach(id => $(id).addEventListener('input', renderLista));
$('lista').addEventListener('click', e => { const b = e.target.closest('.linha'); if (b) abrirTx(b.dataset.id); });

$('arquivo').onchange = e => aoEscolherArquivo(e.target.files[0]);
['dragenter', 'dragover'].forEach(ev => $('drop').addEventListener(ev, e => { e.preventDefault(); $('drop').classList.add('sobre'); }));
['dragleave', 'drop'].forEach(ev => $('drop').addEventListener(ev, e => { e.preventDefault(); $('drop').classList.remove('sobre'); }));
$('drop').addEventListener('drop', e => aoEscolherArquivo(e.dataTransfer.files[0]));
$('impBanco').addEventListener('input', validarImp);
$('impTipo').onchange = reprocessar;
$('impInverter').onchange = reprocessar;
$('impCancelar').onclick = () => fechar($('dlgImp'));
$('formImp').onsubmit = e => { e.preventDefault(); confirmarImportacao(); };

$('formTx').onsubmit = e => { e.preventDefault(); salvarTx(); };
$('eCancelar').onclick = () => fechar($('dlgTx'));
$('eExcluir').onclick = excluirTx;
['dlgImp', 'dlgTx'].forEach(id => $(id).addEventListener('click', e => { if (e.target === $(id)) fechar($(id)); }));

$('listaExtratos').addEventListener('change', e => {
  const inp = e.target.closest('[data-acao=renomear]');
  if (!inp) return;
  const ex = estado.extratos.find(x => x.id === inp.closest('.extrato').dataset.id);
  const nome = inp.value.trim();
  if (!ex) return;
  if (!nome) { inp.value = ex.banco; return; }
  ex.banco = nome; salvar(); renderTudo();
  avisar('Banco renomeado.');
});
$('listaExtratos').addEventListener('click', e => {
  const b = e.target.closest('[data-acao=excluir]');
  if (!b) return;
  const ex = estado.extratos.find(x => x.id === b.closest('.extrato').dataset.id);
  if (!ex || !confirm(`Excluir o extrato de ${ex.banco} e todas as compras dele?`)) return;
  estado.tx = estado.tx.filter(t => t.extratoId !== ex.id);
  estado.extratos = estado.extratos.filter(x => x.id !== ex.id);
  reaplicarFaturas(); salvar(); renderTudo();
});
$('btnLimpar').onclick = () => {
  if (!confirm('Apagar todos os extratos e compras deste aparelho?')) return;
  estado.extratos = []; estado.tx = []; estado.mes = ''; estado.banco = ''; estado.aba = 'painel';
  salvar(); renderTudo();
};

/* ===== Início ===== */
$('fCategoria').innerHTML = '<option value="">Todas as categorias</option>' + Object.keys(CORES).map(c => `<option>${c}</option>`).join('');
$('eCat').innerHTML = Object.keys(CORES).map(c => `<option>${c}</option>`).join('');
let temaSalvo = null;
try { temaSalvo = localStorage.getItem('tema'); } catch (e) { /* sem armazenamento */ }
carregar();
aplicarTema(temaSalvo === 'claro' ? 'claro' : 'escuro');
renderTudo();

/* ===== App instalável (PWA) ===== */
if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => { /* sem offline, mas o site funciona */ });

/* ===== Botão "Instalar app" ===== */
let promptInstalar = null;
const jaInstalado = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); promptInstalar = e; });
window.addEventListener('appinstalled', () => { $('btnInstalar').hidden = true; avisar('App instalado!'); });
$('btnInstalar').hidden = jaInstalado();
$('btnInstalar').onclick = async () => {
  if (promptInstalar) { promptInstalar.prompt(); await promptInstalar.userChoice.catch(() => {}); promptInstalar = null; return; }
  const ios = /iphone|ipad|ipod/i.test(navigator.userAgent);
  $('instTexto').innerHTML = !/^https?:$/.test(location.protocol)
    ? '<p>Instalar não funciona abrindo o arquivo direto do computador. Publique o site (ex.: GitHub Pages) e abra o endereço <strong>https://</strong> no celular.</p>'
    : ios
      ? '<ol><li>Abra este site no <strong>Safari</strong> (outro navegador não instala no iPhone).</li><li>Toque em <strong>Compartilhar</strong> (quadrado com seta).</li><li>Escolha <strong>Adicionar à Tela de Início</strong>.</li></ol>'
      : '<ol><li>No <strong>Chrome</strong>, toque no menu <strong>⋮</strong>.</li><li>Escolha <strong>Instalar app</strong> (ou <strong>Adicionar à tela inicial</strong>).</li></ol><p class="suave pequeno">Se a opção não aparecer, espere alguns segundos com o site aberto e confirme que o endereço começa com https://.</p>';
  abrir($('dlgInstalar'));
};
$('instFechar').onclick = () => fechar($('dlgInstalar'));
$('dlgInstalar').addEventListener('click', e => { if (e.target === $('dlgInstalar')) fechar($('dlgInstalar')); });
