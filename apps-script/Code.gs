/**
 * Bolão da Mega da Virada — back-end em Google Apps Script.
 *
 * Como instalar (uma vez só):
 * 1. Crie uma Planilha Google nova (ex.: "Bolão Mega da Virada").
 * 2. Menu Extensões > Apps Script. Apague o que estiver lá e cole este arquivo inteiro.
 * 3. Salve. Clique em Implantar > Nova implantação > tipo "App da Web".
 *      Executar como: Eu
 *      Quem pode acessar: Qualquer pessoa
 * 4. Autorize o acesso quando o Google pedir e copie a URL que termina em /exec.
 * 5. Cole essa URL em API_URL no arquivo index.html do site.
 *
 * A senha do organizador fica só aqui no servidor; o site nunca a recebe de volta.
 * Os e-mails e nomes completos só saem da planilha com a senha certa.
 */

const SENHA = 'GUSMEGASENA2027';
const COTA = 18;
const ABA = 'Apostas';
const FIM = new Date('2026-12-30T00:00:00-03:00').getTime(); // inscrições até 29/12, 23h59
const CAB = ['id', 'criado', 'nome', 'email', 'primeiro', 'hash', 'dezenas', 'cotas', 'valor', 'pago', 'pago_em', 'telefone'];

function aba_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    sh.appendRow(CAB);
    sh.setFrozenRows(1);
  }
  return sh;
}

function linhas_() {
  const sh = aba_();
  const v = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = {};
    CAB.forEach((c, j) => (r[c] = v[i][j]));
    if (!r.id) continue;
    r._row = i + 1;
    out.push(r);
  }
  return out;
}

function publico_(r, comContato) {
  const o = {
    id: String(r.id),
    criado: Number(r.criado) || 0,
    primeiro: String(r.primeiro),
    hash: String(r.hash),
    dezenas: String(r.dezenas).split(/[^0-9]+/).filter(Boolean).map(Number),
    cotas: Number(r.cotas) || 1,
    valor: Number(r.valor) || 0,
    pago: r.pago === true || String(r.pago).toUpperCase() === 'TRUE' || String(r.pago).toUpperCase() === 'SIM',
  };
  if (comContato) { o.nome = String(r.nome); o.email = String(r.email); o.telefone = String(r.telefone || ''); }
  return o;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'admin') {
    if (p.senha !== SENHA) return json_({ ok: false, erro: 'senha' });
    return json_({ ok: true, apostas: linhas_().map(r => publico_(r, true)) });
  }
  return json_({ ok: true, apostas: linhas_().map(r => publico_(r, false)) });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, erro: 'json' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action === 'add') return json_(add_(b));
    if (b.senha !== SENHA) return json_({ ok: false, erro: 'senha' });
    if (b.action === 'pagar') return json_(pagar_(b.id, !!b.pago));
    if (b.action === 'excluir') return json_(excluir_(b.id));
    return json_({ ok: false, erro: 'acao' });
  } finally {
    lock.releaseLock();
  }
}

function add_(b) {
  if (Date.now() >= FIM) return { ok: false, erro: 'As inscrições terminaram em 29/12.' };
  const nome = String(b.nome || '').trim().replace(/\s+/g, ' ').slice(0, 80);
  const email = String(b.email || '').trim().toLowerCase().slice(0, 120);
  const dz = [...new Set((b.dezenas || []).map(Number).filter(n => Number.isInteger(n) && n >= 1 && n <= 60))].sort((x, y) => x - y);
  const telefone = String(b.telefone || '').replace(/\D/g, '');
  const cotas = Math.max(1, Math.min(50, parseInt(b.cotas, 10) || 1));
  if (nome.length < 3) return { ok: false, erro: 'Preencha o nome completo.' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, erro: 'E-mail inválido.' };
  if (!/^[1-9][1-9]\d{8,9}$/.test(telefone)) return { ok: false, erro: 'Informe o telefone com DDD.' };
  if (dz.length < 6 || dz.length > 10) return { ok: false, erro: 'Marque de 6 a 10 dezenas.' };
  const p1 = nome.split(' ')[0];
  const primeiro = p1.charAt(0).toUpperCase() + p1.slice(1).toLowerCase();
  const hash = hex_(nome.toLowerCase() + '|' + email).slice(0, 6);
  const id = Utilities.getUuid().slice(0, 8);
  const criado = Date.now();
  // As dezenas são gravadas como texto para a planilha não convertê-las em número.
  aba_().appendRow([id, criado, nome, email, primeiro, hash, "'" + dz.map(n => String(n).padStart(2, '0')).join(' '), cotas, cotas * COTA, false, '', "'" + telefone]);
  return { ok: true, aposta: { id, primeiro, hash, cotas, valor: cotas * COTA } };
}

function pagar_(id, pago) {
  const r = linhas_().find(x => String(x.id) === String(id));
  if (!r) return { ok: false, erro: 'nao_encontrado' };
  const sh = aba_();
  sh.getRange(r._row, CAB.indexOf('pago') + 1).setValue(pago);
  sh.getRange(r._row, CAB.indexOf('pago_em') + 1).setValue(pago ? new Date() : '');
  return { ok: true };
}

function excluir_(id) {
  const r = linhas_().find(x => String(x.id) === String(id));
  if (!r) return { ok: false, erro: 'nao_encontrado' };
  aba_().deleteRow(r._row);
  return { ok: true };
}
