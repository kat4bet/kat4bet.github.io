/**
 * KAT4BET 2027 — script da planilha da Banca
 * Cole este código em: Planilha > Extensões > Apps Script (apague o que estiver lá).
 * Depois: Implantar > Nova implantação > App da Web
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * Copie a URL que termina em /exec e mande pro Claude.
 *
 * © 2026 Vinicius Amorim
 */

const JOGOS_POR_PESSOA = 6;
const DEZENAS = 6;

/* ---------- abas ---------- */
const ABAS = {
  Jogadores: ['Nick', 'Nome', 'PIN (embaralhado)', 'Cadastro em', 'Maior sorte 🍀', 'Sorte enviada em', 'Jogo 1', 'Jogo 2', 'Jogo 3', 'Jogo 4', 'Jogo 5', 'Jogo 6'],
  Jogos: ['Enviado em', 'Nick', 'Nome', 'Jogo nº', 'Origem', 'D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'Dezenas'],
  Sortes: ['Enviada em', 'Nick', 'Nome', 'Sorte 🍀']
};

function aba(nome) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh && nome === 'Sortes' && ss.getSheetByName('Auras')) { sh = ss.getSheetByName('Auras').setName('Sortes'); } // nome antigo
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(ABAS[nome]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ABAS[nome].length).setFontWeight('bold').setBackground('#2a0d40').setFontColor('#ffd23f');
  } else if (sh.getRange(1, 1, 1, ABAS[nome].length).getValues()[0].join('|') !== ABAS[nome].join('|')) { // cabeçalho antigo: atualiza
    sh.getRange(1, 1, 1, ABAS[nome].length).setValues([ABAS[nome]]).setFontWeight('bold').setBackground('#2a0d40').setFontColor('#ffd23f');
  }
  return sh;
}

/** Rode esta função uma vez (botão ▶ Executar) pra criar as abas. */
function prepararPlanilha() {
  Object.keys(ABAS).forEach(aba);
  const padrao = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Página1') || SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
  if (padrao && padrao.getLastRow() === 0) SpreadsheetApp.getActiveSpreadsheet().deleteSheet(padrao);
}

/**
 * ANTES DE ABRIR PRO GRUPO: selecione "limparTestes" e clique em ▶ Executar.
 * Apaga todos os jogadores, jogos e sortes (mantém os títulos das colunas).
 */
function limparTestes() {
  Object.keys(ABAS).forEach(nome => {
    const sh = aba(nome);
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  });
}

/* ---------- utilitários ---------- */
function resposta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function limpaNick(n) { return String(n || '').trim().replace(/\s+/g, ' ').slice(0, 16); }
function chave(n) { return limpaNick(n).toLowerCase(); }

function acharJogador(nick) {
  const sh = aba('Jogadores');
  const dados = sh.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (chave(dados[i][0]) === chave(nick)) return { linha: i + 1, dados: dados[i] };
  }
  return null;
}

/** Confere nick + PIN. Cria o jogador se o nick for novo. */
function autentica(p) {
  const nick = limpaNick(p.nick);
  if (nick.length < 3 || !p.pin) return { erro: 'Nick ou PIN inválido.' };
  const j = acharJogador(nick);
  if (!j) {
    aba('Jogadores').appendRow([nick, String(p.nome || '').slice(0, 40), p.pin, new Date(), 0, '']);
    return { ok: true, novo: true, nick: nick };
  }
  if (!j.dados[2]) { // a Banca apagou o PIN: o próximo login define um novo
    aba('Jogadores').getRange(j.linha, 3).setValue(p.pin);
    if (p.nome) aba('Jogadores').getRange(j.linha, 2).setValue(String(p.nome).slice(0, 40));
    return { ok: true, nick: j.dados[0] };
  }
  if (j.dados[2] !== p.pin) return { erro: 'Esse nick já existe e o PIN não confere. Esqueceu? Fala com a Banca.' };
  return { ok: true, nick: j.dados[0], nome: j.dados[1] };
}

function jogosDo(nick) {
  const dados = aba('Jogos').getDataRange().getValues();
  return dados.slice(1).filter(l => chave(l[1]) === chave(nick));
}

/* ---------- entrada ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = JSON.parse(e.postData.contents || '{}');
    if (p.acao === 'ranking') return resposta(ranking());

    const a = autentica(p);
    if (a.erro) return resposta({ ok: false, erro: a.erro });

    if (p.acao === 'login') {
      const jogos = jogosDo(a.nick).map(l => ({ nums: l.slice(5, 11).map(Number), origem: l[4] === 'Aleatório' ? 'aleatorio' : 'manual' }));
      const j = acharJogador(a.nick);
      return resposta({ ok: true, nick: a.nick, novo: !!a.novo, jogos: jogos, aura: Number(j.dados[4]) || 0 });
    }

    if (p.acao === 'jogo') {
      const nums = (p.jogo && p.jogo.nums || []).map(Number).filter(n => n >= 1 && n <= 60);
      const unicos = [...new Set(nums)].sort((x, y) => x - y);
      if (unicos.length !== DEZENAS) return resposta({ ok: false, erro: 'O jogo precisa ter 6 dezenas diferentes de 1 a 60.' });
      const ja = jogosDo(a.nick);
      if (ja.length >= JOGOS_POR_PESSOA) return resposta({ ok: false, erro: 'Você já enviou os 6 jogos.' });
      const j = acharJogador(a.nick);
      const texto = unicos.map(n => String(n).padStart(2, '0')).join(' ');
      aba('Jogos').appendRow([new Date(), a.nick, j.dados[1], ja.length + 1, p.jogo.origem === 'aleatorio' ? 'Aleatório' : 'Manual']
        .concat(unicos).concat([texto]));
      aba('Jogadores').getRange(j.linha, 6 + ja.length + 1).setValue(texto); // Jogo 1..6 na linha do jogador
      return resposta({ ok: true, indice: ja.length + 1 });
    }

    if (p.acao === 'farm') {
      const pts = Math.max(0, Math.min(5000, Math.round(Number(p.pts) || 0))); // trava valores absurdos
      const j = acharJogador(a.nick);
      // ignora envio repetido (mesmo nick e mesma sorte em menos de 20 segundos)
      const sh = aba('Sortes'), ult = sh.getLastRow();
      if (ult > 1) {
        const ultimas = sh.getRange(Math.max(2, ult - 9), 1, Math.min(10, ult - 1), 4).getValues();
        const agora = Date.now();
        if (ultimas.some(l => chave(l[1]) === chave(a.nick) && Number(l[3]) === pts && agora - new Date(l[0]).getTime() < 20000)) return resposta({ ok: true, repetido: true });
      }
      sh.appendRow([new Date(), a.nick, j.dados[1], pts]);
      if (pts > (Number(j.dados[4]) || 0)) {
        aba('Jogadores').getRange(j.linha, 5, 1, 2).setValues([[pts, new Date()]]);
      }
      return resposta({ ok: true });
    }

    return resposta({ ok: false, erro: 'Ação desconhecida.' });
  } catch (err) {
    return resposta({ ok: false, erro: 'Erro na planilha: ' + err });
  } finally {
    lock.releaseLock();
  }
}

function ranking() {
  const dados = aba('Jogadores').getDataRange().getValues().slice(1);
  const r = dados.filter(l => Number(l[4]) > 0).map(l => ({ nick: l[0], pts: Number(l[4]) }));
  r.sort((x, y) => y.pts - x.pts);
  return { ok: true, ranking: r };
}

/** Teste rápido pelo navegador: abrir a URL /exec mostra o ranking. */
function doGet() { return resposta(ranking()); }
