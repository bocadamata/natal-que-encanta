/** @OnlyCurrentDoc */
const CANDIDATOS = ['Alex Sandro', 'Bruna Larrissa', 'Cacau Show', 'CNA', 'Drogaria Jeane',
  'José Geraldo', 'Lucas José', 'Luciana Maria', 'Monica Maria', 'Tânia Maria'];
const FIM = new Date('2026-12-23T12:00:00-03:00');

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

// Ranking: só o total de cada um, sem nome nem telefone. O cache poupa o Google quando muita gente abre o site.
function doGet() {
  const cache = CacheService.getScriptCache();
  let json = cache.get('ranking');
  if (!json) {
    const aba = SpreadsheetApp.getActive().getSheetByName('Votos');
    const votos = aba.getRange(1, 4, aba.getLastRow(), 1).getValues().map(l => l[0]);
    json = JSON.stringify(CANDIDATOS.map(c => votos.filter(v => v === c).length));
    cache.put('ranking', json, 30);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

// A página fica fora do Google e manda o voto para cá.
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  return ContentService.createTextOutput(JSON.stringify(votar(d.nome, d.telefone, d.voto)))
    .setMimeType(ContentService.MimeType.JSON);
}

function limparTelefone(t) {
  const n = String(t).replace(/\D/g, '').replace(/^0+/, '').replace(/^55(?=\d{11}$)/, '');
  return /^[1-9][1-9]9\d{8}$/.test(n) ? n : '';
}

// shortcut: não confirma por SMS que o número é da pessoa; adicionar código por SMS se houver fraude.
function votar(nome, telefone, candidato) {
  if (new Date() >= FIM) return { ok: false, msg: 'A votação foi encerrada em 23/12, às 12h.' };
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
