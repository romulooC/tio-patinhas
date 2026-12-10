/**
 * Ponte entre o site "Tio Patinhas" (GitHub Pages) e a planilha
 * "Controle de Ativos e Dividendos".
 *
 * COMO INSTALAR
 * 1. Abra a planilha > Extensões > Apps Script.
 * 2. Apague o que estiver no editor, cole este arquivo inteiro e salve.
 * 3. Troque a SENHA abaixo por uma senha só sua.
 * 4. Implantar > Nova implantação > tipo "App da Web".
 *    Executar como: Eu  |  Quem pode acessar: Qualquer pessoa.
 * 5. Autorize o acesso e copie a URL que termina em /exec.
 */

const SENHA = 'TROQUE-ESTA-SENHA';

const PLANILHA_ID = '1IBtEvhNtFC8zVttv7s1rZRgpW1SNBLlB1M4aFfLIteI';
const ABA_DIV = 'Dividendos 2026';

function ss_() { return SpreadsheetApp.openById(PLANILHA_ID); }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checa_(token) {
  if (!token || token !== SENHA) throw new Error('Senha incorreta.');
}

// "dd/mm/aaaa" -> Date (meio-dia, para não virar o dia anterior por fuso)
function data_(s) {
  if (!s) return '';
  const m = String(s).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) throw new Error('Data inválida: ' + s);
  return new Date(+m[3], +m[2] - 1, +m[1], 12);
}

function linhaLivre_(sh, inicio, fim, cols) {
  const vals = sh.getRange(inicio, 1, fim - inicio + 1, cols).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (vals[i].every(x => x === '' || x === null)) return inicio + i;
  }
  throw new Error('Não há linha livre.');
}

function linhaDiv_(ativo) {
  const sh = ss_().getSheetByName(ABA_DIV);
  const a = sh.getRange('A4:A100').getValues().map(r => r[0]);
  const i = a.indexOf(ativo);
  if (i < 0) throw new Error(ativo + ' não está na aba ' + ABA_DIV + '.');
  return { sh, row: i + 4 };
}

function ler_() {
  const ss = ss_();
  const cart = ss.getSheetByName('Carteira').getRange('A2:I100').getDisplayValues().filter(r => r[0]);
  const comp = ss.getSheetByName('Compras').getRange('A2:E2000').getDisplayValues();
  const compras = [];
  comp.forEach((r, i) => { if (r[1]) compras.push({ row: i + 2, data: r[0], t: r[1], q: r[3], p: r[4] }); });
  const div = ss.getSheetByName(ABA_DIV).getRange('A4:A100').getValues().map(r => r[0]);
  const resumo = ss.getSheetByName('Resumo').getRange('A4:E4').getDisplayValues()[0];
  return { carteira: cart, compras, divTickers: div, resumo };
}

function doGet(e) {
  try {
    const p = e.parameter || {};
    checa_(p.token);
    if (p.action === 'range') {
      return json_({ ok: true, valores: ss_().getRange(p.r).getDisplayValues() });
    }
    if (p.action === 'div') {
      const { sh, row } = linhaDiv_(p.t);
      const c = 4 + 5 * Number(p.m);
      return json_({ ok: true, bloco: sh.getRange(row, c, 1, 5).getDisplayValues()[0] });
    }
    return json_({ ok: true, ...ler_() });
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    checa_(b.token);
    lock.waitLock(20000);
    const ss = ss_();

    if (b.action === 'compra') {
      const sh = ss.getSheetByName('Compras');
      const qtd = Number(b.qtd), preco = Number(b.preco);
      if (!b.ativo || !(qtd > 0) || !(preco > 0)) throw new Error('Preencha ativo, quantidade e preço.');
      const row = linhaLivre_(sh, 2, 2000, 2);
      sh.getRange(row, 1, 1, 2).setValues([[data_(b.data), b.ativo]]);
      sh.getRange(row, 4, 1, 2).setValues([[qtd, preco]]);
      return json_({ ok: true, row });
    }

    if (b.action === 'desfazer') {
      const sh = ss.getSheetByName('Compras');
      const row = Number(b.row);
      if (!(row >= 2) || sh.getRange(row, 2).getValue() !== b.ativo) throw new Error('Linha não confere.');
      sh.getRange(row, 1, 1, 2).clearContent();
      sh.getRange(row, 4, 1, 2).clearContent();
      return json_({ ok: true });
    }

    if (b.action === 'dividendo') {
      const { sh, row } = linhaDiv_(b.ativo);
      const c = 4 + 5 * Number(b.mes);
      sh.getRange(row, c, 1, 3).setValues([[data_(b.pag), Number(b.valor), data_(b.com)]]);
      return json_({ ok: true });
    }

    if (b.action === 'ativo') {
      const t = String(b.ticker || '').trim().toUpperCase();
      if (!/^[A-Z0-9]{4,7}$/.test(t)) throw new Error('Ticker inválido.');
      if (b.tipo !== 'FII' && b.tipo !== 'Ação') throw new Error('Tipo inválido.');
      const cart = ss.getSheetByName('Carteira');
      const lista = cart.getRange('A2:A100').getValues().map(r => r[0]);
      if (lista.indexOf(t) >= 0) throw new Error(t + ' já está na carteira.');
      const r1 = lista.indexOf('') + 2;
      if (r1 < 2) throw new Error('Carteira cheia.');
      cart.getRange(r1, 1, 1, 2).setValues([[t, b.tipo]]);
      const dv = ss.getSheetByName(ABA_DIV);
      const ld = dv.getRange('A4:A100').getValues().map(r => r[0]);
      if (ld.indexOf(t) < 0) dv.getRange(ld.indexOf('') + 4, 1).setValue(t);
      return json_({ ok: true });
    }

    throw new Error('Ação desconhecida.');
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
