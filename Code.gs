// API do cardápio (Google Apps Script + Planilha)
const COLS = ['id','secao','grupo','nome','descricao','preco','imagem','veg','ativo','destaqueMes','ordem'];

// Rode UMA vez pelo editor. Antes, em Configurações do projeto > Propriedades do script,
// crie ADMIN_SENHA (mínimo 10 caracteres).
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName('Produtos')) throw new Error('A aba Produtos já existe.');
  const sh = ss.insertSheet('Produtos');
  sh.getRange('A:K').setNumberFormat('@');
  const img = 'https://graciasempanadas.com.br/wp-content/uploads/2022/11/gracias-';
  const rows = [];
  const add = (secao, grupo, preco, lista) => lista.forEach(p => rows.push([
    Utilities.getUuid(), secao, grupo, p[0], p[1], preco, p[2] ? img + p[2] + '.png' : '', p[3] ? 'sim' : '', 'sim', '', String(rows.length + 1)]));
  add('Salgadas','Tradicionais','14.90',[
    ['Carne Suave','Carne moída com cominho e especiarias','carne-suave'],
    ['Carne & Queijo','Carne moída, especiarias e mussarela','carne-queijo'],
    ['Queijos','Mussarela, parmesão, cream cheese e orégano','queijo',1],
    ['Frango Cremoso','Frango temperado com cream cheese','frango-cremoso'],
    ['Legumes','Abóbora, brócolis, palmito e milho em massa integral','legumes'],
    ['Palmito','Palmito e cream cheese em massa de espinafre','palmito',1],
    ['Cebola Caramelizada','Cebola caramelizada, ricota e mussarela','cebola-caramelizada',1],
    ['Frango Teriyaki','Frango caramelizado, gengibre, pimentão e gergelim preto','frango-teriaky'],
    ['Caprese','Tomate seco, ricota, mussarela e manjericão fresco','caprese'],
    ['Calabresa','Calabresa, mussarela e orégano em massa de espinafre','calabresa']]);
  add('Salgadas','Especiais','16.90',[
    ['Carne Picante','Tiras de carne, cebola, ovos, uva-passa e pimenta','carne-picante'],
    ['Cebola & Gorgonzola','Cebola caramelizada, nozes, mussarela e gorgonzola','cebola-gorgonzola',1],
    ['Jamón y Mussarela de Búfala','Presunto serrano e mussarela de búfala','jamon'],
    ['Cogumelos y Queijo Emental','Cogumelos paris, cebola roxa e emental','cogumelo',1]]);
  add('Doces','Tradicionais','14.90',[
    ['Chocolate','Chocolate meio amargo e avelã em massa de cacau 50%','chocolate'],
    ['Goiabada & Queijo','Goiabada, mussarela, ricota, cream cheese e alecrim','goiabada'],
    ['Maçã & Canela','Maçã caramelizada com canela','maca-canela'],
    ['Doce de Leite','Doce de leite e mussarela em massa de café','doce-de-leite']]);
  add('Doces','Especiais','16.90',[
    ['Doce de Leite & Frutas Vermelhas','Doce de leite e geleia de frutas vermelhas','doce-de-leite-frutas'],
    ['Queijo Brie & Damasco','Brie, geleia de damasco, cream cheese e nozes','queijo-brie']]);
  add('Combos','Combos','34.90',[['2 empanadas + bebida','Água, refrigerante ou chá mate']]);
  add('Combos','Combos','54.90',[['4 empanadas','']]);
  add('Combos','Combos','118.90',[['10 empanadas','']]);
  const bebidas = (g, l) => l.forEach(b => add('Para beber', g, b[1], [[b[0], b[2] || '']]));
  bebidas('Café',[['Espresso simples','6.90'],['Cappuccino','12.90'],['Latte','14.90'],['Mocca Dulce de Leche','14.90'],['Kariño','20.00'],['Chá quente','6.50']]);
  bebidas('Sem álcool',[['Pink Lemonade','13.90'],['Pêra Que Sí','15.90'],['Maracujito','15.90'],['Mate de la Casa','12.00'],['Chá Pêssego','12.00'],['Chá Hibisco & Anis','12.00'],['Água mineral','6.00'],['Refrigerante','8.50']]);
  bebidas('Chopp Patanegra',[['Chopp 300 ml','15.00','Chopp em dobro em dias de semana até 19h'],['Chopp 500 ml','22.00','Chopp em dobro em dias de semana até 19h']]);
  bebidas('Para brindar',[['Taça de vinho','24.00','Rosé, branco ou tinto'],['Garrafa de vinho','79.00','Rosé, branco ou tinto'],['Long neck Patagônia IPA','16.00']]);
  bebidas('Coquetéis',[['La Bicicleta','32.00','Campari, vinho branco e soda'],['José','29.00','Vinho rosé, xarope de pêssego e alecrim'],['Tinto de Verano','26.00','Vinho tinto, soda, limão e gelo'],['Ginger Mango','24.00','Manga, gengibre, laranja, gin e espuma de gengibre'],['Ocaña','32.00','Limão, tangerina, cachaça e melado']]);
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  sh.getRange(2, 1, rows.length, COLS.length).setValues(rows);
  sh.setFrozenRows(1);
}

function ler_() {
  const v = SpreadsheetApp.getActive().getSheetByName('Produtos').getDataRange().getDisplayValues();
  v.shift();
  return v.map(r => Object.fromEntries(COLS.map((c, i) => [c, r[i]])))
          .sort((a, b) => Number(a.ordem) - Number(b.ordem));
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return json_({ ok: true, produtos: ler_().filter(p => p.ativo === 'sim') });
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const req = JSON.parse(e.postData.contents);
    const cache = CacheService.getScriptCache();
    const erros = Number(cache.get('erros') || 0);
    if (erros >= 10) throw new Error('Muitas tentativas. Aguarde 10 minutos.');
    const senha = PropertiesService.getScriptProperties().getProperty('ADMIN_SENHA');
    if (!senha || req.senha !== senha) {
      cache.put('erros', String(erros + 1), 600);
      throw new Error('Senha incorreta.');
    }
    const sh = SpreadsheetApp.getActive().getSheetByName('Produtos');
    const ids = sh.getDataRange().getDisplayValues().map(r => r[0]);
    if (req.acao === 'salvar') {
      const p = req.produto;
      if (!p.nome || !(Number(p.preco) >= 0)) throw new Error('Informe nome e preço válidos.');
      let linha = p.id ? ids.indexOf(p.id) + 1 : 0;
      if (p.id && !linha) throw new Error('Produto não encontrado.');
      if (!linha) { p.id = Utilities.getUuid(); linha = ids.length + 1; }
      sh.getRange(linha, 1, 1, COLS.length).setNumberFormat('@')
        .setValues([COLS.map(c => String(p[c] == null ? '' : p[c]))]);
    } else if (req.acao === 'excluir') {
      const i = ids.indexOf(req.id);
      if (i < 1) throw new Error('Produto não encontrado.');
      sh.deleteRow(i + 1);
    }
    return json_({ ok: true, produtos: ler_() });
  } catch (err) {
    return json_({ ok: false, erro: err.message });
  } finally {
    lock.releaseLock();
  }
}
