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
 *
 * PARA ATUALIZAR (mantendo a mesma URL)
 * Cole o código novo, recoloque a SENHA, salve e vá em
 * Implantar > Gerenciar implantações > lápis > Versão: Nova versão > Implantar.
 *
 * VIRADA DO ANO
 * Quando o app abre num ano novo, a ponte cria sozinha a aba "Dividendos AAAA"
 * copiando a do ano anterior, com os meses vazios.
 */

const SENHA = 'TROQUE-ESTA-SENHA';

const PLANILHA_ID = '1IBtEvhNtFC8zVttv7s1rZRgpW1SNBLlB1M4aFfLIteI';
const PREFIXO_DIV = 'Dividendos ';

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

function anoAtual_(ss) {
  return Number(Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy'));
}

// Anos que já têm aba "Dividendos AAAA", em ordem.
function anos_(ss) {
  return ss.getSheets().map(sh => (sh.getName().match(/^Dividendos (\d{4})$/) || [])[1])
    .filter(Boolean).map(Number).sort((a, b) => a - b);
}

// Aba de dividendos do ano. Se ainda não existir (ex.: virou o ano), cria sozinha.
function abaDiv_(ss, ano, criar) {
  ano = Number(ano) || anoAtual_(ss);
  const sh = ss.getSheetByName(PREFIXO_DIV + ano);
  if (sh) return sh;
  const anos = anos_(ss);
  if (!criar || !anos.length || ano < anos[0] || ano > anoAtual_(ss) + 1) throw new Error('Não existe a aba ' + PREFIXO_DIV + ano + '.');
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    return ss.getSheetByName(PREFIXO_DIV + ano) || criaAno_(ss, ano);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// Copia a aba do ano mais recente, troca o ano e deixa os meses vazios,
// mantendo o cálculo das cotas pela data-com.
function criaAno_(ss, ano) {
  const anos = anos_(ss);
  const base = ss.getSheetByName(PREFIXO_DIV + anos[anos.length - 1]);
  const nova = base.copyTo(ss).setName(PREFIXO_DIV + ano);
  ss.setActiveSheet(nova);
  ss.moveActiveSheet(base.getIndex() + 1);
  const n = 97; // linhas 4 a 100
  nova.getRange('A1').setValue('DIVIDENDOS ' + ano);
  for (let m = 0; m < 12; m++) {
    const c = 4 + 5 * m; // Pagamento, Valor/cota, Data-com, Cotas, Total
    nova.getRange(1, c).setFormula('=DATE(' + ano + ',' + (m + 1) + ',1)');
    nova.getRange(4, c, n, 3).clearContent();
    nova.getRange(4, c + 3, n, 1).setFormulaR1C1('=IF(OR(RC1="",RC[-1]=""),"",SUMIFS(Compras!C4,Compras!C2,RC1,Compras!C1,"<="&RC[-1]))');
    nova.getRange(4, c + 4, n, 1).setFormulaR1C1('=IF(OR(RC[-3]="",RC[-1]=""),"",RC[-3]*RC[-1])');
    try {
      const g = nova.getColumnGroup(c, 1);
      if (m === 0) g.expand(); else g.collapse();
    } catch (e) {}
  }
  return nova;
}

function linhaDiv_(ativo, ano, criar) {
  const sh = abaDiv_(ss_(), ano, criar);
  const a = sh.getRange('A4:A100').getValues().map(r => r[0]);
  const i = a.indexOf(ativo);
  if (i < 0) throw new Error(ativo + ' não está na aba ' + sh.getName() + '.');
  return { sh, row: i + 4 };
}

function ler_(ano) {
  const ss = ss_();
  const atual = anoAtual_(ss);
  abaDiv_(ss, atual, true); // garante a aba do ano atual (cria na virada do ano)
  ano = Number(ano) || atual;
  const cart = ss.getSheetByName('Carteira').getRange('A2:I100').getDisplayValues().filter(r => r[0]);
  const comp = ss.getSheetByName('Compras').getRange('A2:E2000').getDisplayValues();
  const compras = [];
  comp.forEach((r, i) => { if (r[1]) compras.push({ row: i + 2, data: r[0], t: r[1], q: r[3], p: r[4] }); });
  const div = abaDiv_(ss, ano, true).getRange('A4:A100').getValues().map(r => r[0]);
  const resumo = ss.getSheetByName('Resumo').getRange('A4:F4').getDisplayValues()[0];
  return { carteira: cart, compras, divTickers: div, resumo, anos: anos_(ss), anoAtual: atual };
}

function doGet(e) {
  try {
    const p = e.parameter || {};
    checa_(p.token);
    if (p.action === 'range') {
      return json_({ ok: true, valores: ss_().getRange(p.r).getDisplayValues() });
    }
    if (p.action === 'div') {
      const { sh, row } = linhaDiv_(p.t, p.ano, true);
      const c = 4 + 5 * Number(p.m);
      return json_({ ok: true, bloco: sh.getRange(row, c, 1, 5).getDisplayValues()[0] });
    }
    return json_({ ok: true, ...ler_(p.ano) });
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
      const { sh, row } = linhaDiv_(b.ativo, b.ano);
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
      anos_(ss).forEach(a => {
        const dv = ss.getSheetByName(PREFIXO_DIV + a);
        const ld = dv.getRange('A4:A100').getValues().map(r => r[0]);
        if (ld.indexOf(t) < 0 && ld.indexOf('') >= 0) dv.getRange(ld.indexOf('') + 4, 1).setValue(t);
      });
      return json_({ ok: true });
    }

    throw new Error('Ação desconhecida.');
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
