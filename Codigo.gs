/** @OnlyCurrentDoc */
const CANDIDATOS = ['Alex Sandro', 'Bruna Larrissa', 'Cacau Show', 'CNA', 'Drogaria Jeane',
  'José Geraldo', 'Lucas José', 'Luciana Maria', 'Monica Maria', 'Tânia Maria'];

// Rode esta função UMA vez antes de publicar: cria as abas Votos e Resultado.
function preparar() {
  const p = SpreadsheetApp.getActive();
  if (p.getSheetByName('Votos')) return;
  p.insertSheet('Votos').appendRow(['Data', 'Nome', 'Telefone', 'Voto']);
  const r = p.insertSheet('Resultado');
  r.appendRow(['Participante', 'Votos']);
  CANDIDATOS.forEach((c, i) => {
    r.appendRow([c]);
    r.getRange(i + 2, 2).setFormula('=COUNTIF(Votos!D:D;A' + (i + 2) + ')');
  });
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Natal que Encanta')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function limparTelefone(t) {
  const n = String(t).replace(/\D/g, '').replace(/^0+/, '').replace(/^55(?=\d{11}$)/, '');
  return /^[1-9][1-9]9\d{8}$/.test(n) ? n : '';
}

// shortcut: não confirma por SMS que o número é da pessoa; adicionar código por SMS se houver fraude.
function votar(nome, telefone, candidato) {
  // Tira =, +, - e @ do começo para o nome não virar fórmula na planilha.
  nome = String(nome).replace(/^[\s=+\-@]+/, '').trim().slice(0, 80);
  const tel = limparTelefone(telefone);
  if (nome.length < 2) return { ok: false, msg: 'Escreva seu nome.' };
  if (!tel) return { ok: false, msg: 'Confira o número: DDD + 9 dígitos, como 82 9XXXX-XXXX.' };
  if (!CANDIDATOS.includes(candidato)) return { ok: false, msg: 'Participante não encontrado.' };

  // A trava impede dois votos do mesmo número ao mesmo tempo.
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(20000)) return { ok: false, msg: 'Muita gente votando agora. Tente de novo em instantes.' };
  try {
    const aba = SpreadsheetApp.getActive().getSheetByName('Votos');
    const usados = aba.getRange(1, 3, aba.getLastRow(), 1).getValues();
    if (usados.some(l => String(l[0]) === tel)) return { ok: false, msg: 'Este número já votou. Cada telefone vota uma vez só.' };
    aba.appendRow([new Date(), nome, tel, candidato]);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    trava.releaseLock();
  }
}
