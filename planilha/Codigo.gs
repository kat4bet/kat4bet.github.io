/**
 * KAT4BET 2027 — script da planilha da Banca
 * Cole este código em: Planilha > Extensões > Apps Script (apague o que estiver lá).
 * Depois: Implantar > Nova implantação > App da Web
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * Copie a URL que termina em /exec e mande pro Claude.
 * Ao atualizar: Implantar > Gerenciar implantações > lápis > Nova versão.
 *
 * © 2026 Vinicius Amorim
 */

const JOGOS_POR_PESSOA = 7; // máximo de jogos numa linha (pacote Gato)
const DEZENAS = 6;

/* ---------- pacotes (1 cota = 1 jogo de 6 dezenas) ---------- */
const PACOTES = {
  burro: { nome: 'Burro (fora do bolão)', jogos: 0, dezenas: 6, cotas: 0 },
  galo:  { nome: 'Galo', jogos: 3, dezenas: 6, cotas: 3 },
  gato:  { nome: 'Gato · 7 jogos', jogos: 7, dezenas: 6, cotas: 7 },
  gato7: { nome: 'Gato · 7 dezenas', jogos: 1, dezenas: 7, cotas: 7 }
};
const COL_PACOTE = 19; // S: tipo do pacote (galo / gato / gato7)
const COL_JOGO7 = 20;  // T: 7º jogo do pacote Gato
const COL_REMOVIDO = 22; // V: quando o jogador removeu o próprio pacote (o app de outro aparelho limpa os jogos)
const COL_CONFERIDO = 21; // U: quando quem confirma o Pix marcou Pago/Recusado pelo app
/** Pacote da linha; quem fez jogos antes dos pacotes vira um Gato (7 jogos). */
function pacoteDaLinha(l, nJogos) {
  const t = String(l[COL_PACOTE - 1] || '').trim();
  return PACOTES[t] ? t : (nJogos > 0 ? 'gato' : '');
}
function colunaDoJogo(i) { return i <= 6 ? 6 + i : COL_JOGO7; }

/* ---------- abas ---------- */
const ABAS = {
  Jogadores: ['Nick', 'Nome', 'PIN (embaralhado)', 'Cadastro em', 'Maior sorte 🍀', 'Sorte enviada em', 'Jogo 1', 'Jogo 2', 'Jogo 3', 'Jogo 4', 'Jogo 5', 'Jogo 6', 'E-mail', 'Pagamento', 'Comprovante', 'Comprovante em', 'Titular (pacote extra)', 'Pacote nº', 'Pacote', 'Jogo 7', 'Pix conferido em', 'Pacote removido em'],
  Jogos: ['Enviado em', 'Nick', 'Nome', 'Jogo nº', 'Origem', 'D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'Dezenas', 'Pacote nº', 'D7', 'Editado em'],
  Sortes: ['Enviada em', 'Nick', 'Nome', 'Sorte 🍀', 'Toques', '⚠️ Suspeito'],
  Codigos: ['Pedido em', 'E-mail', 'Nome', 'Motivo', 'Resultado']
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

/* ---------- configuração do Pix (a Banca preenche a coluna B da aba Config) ---------- */
const CONFIG_PADRAO = [
  ['Chave Pix', ''],
  ['Nome do recebedor', ''],
  ['Cidade do recebedor', 'SAO PAULO'],
  ['Valor de 1 cota = 1 jogo (R$)', 6],
  ['Prazo pra pagar', '30/12 às 18h'],
  ['Pasta dos comprovantes (não mexer)', ''],
  ['Último dia pros jogos e pagamento', '28/12/2026'],
  ['E-mails da Banca (separados por vírgula)', ''],
  ['E-mail de quem confirma o Pix (só 1)', '']
];
function abaConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Config');
  if (!sh) {
    sh = ss.insertSheet('Config');
    sh.getRange(1, 1, 1, 2).setValues([['Item', 'Valor']]).setFontWeight('bold').setBackground('#2a0d40').setFontColor('#ffd23f');
    sh.getRange(2, 1, CONFIG_PADRAO.length, 2).setValues(CONFIG_PADRAO);
    sh.setColumnWidth(1, 260); sh.setColumnWidth(2, 320);
  }
  // planilha antiga: acrescenta as linhas novas que faltarem
  CONFIG_PADRAO.forEach((l, i) => { if (!sh.getRange(2 + i, 1).getValue()) sh.getRange(2 + i, 1, 1, 2).setValues([l]); });
  // antes dos pacotes o valor era da cota de 6 jogos (R$ 60 de teste): agora é o valor de 1 jogo
  if (sh.getRange(5, 1).getValue() === 'Valor da cota (R$)') {
    sh.getRange(5, 1).setValue(CONFIG_PADRAO[3][0]);
    if (Number(sh.getRange(5, 2).getValue()) === 60) sh.getRange(5, 2).setValue(6);
  }
  return sh;
}
function lerConfig() {
  const v = abaConfig().getRange(2, 2, CONFIG_PADRAO.length, 1).getValues().map(l => l[0]);
  return { chave: String(v[0] || '').trim(), nome: String(v[1] || '').trim(), cidade: String(v[2] || '').trim(), valor: Number(v[3]) || 0, prazo: String(v[4] || '').trim(), pasta: String(v[5] || '').trim(), fim: fimDoPrazo(v[6]),
    banca: String(v[7] || '').split(/[,;\s]+/).map(limpaEmail).filter(emailValido), confirma: limpaEmail(v[8]) };
}
/** Fim do último dia (23:59:59, horário de Brasília). Aceita data da planilha ou texto dd/mm/aaaa. */
function fimDoPrazo(v) {
  let dia = '2026-12-28';
  if (v instanceof Date && !isNaN(v)) dia = Utilities.formatDate(v, 'America/Sao_Paulo', 'yyyy-MM-dd');
  else { const m = String(v || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (m) dia = m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2); }
  return dia + 'T23:59:59-03:00';
}
function prazoEncerrado() { return Date.now() > new Date(lerConfig().fim).getTime(); }
const MSG_PRAZO = 'Prazo encerrado. Fala com a Banca.';

/** Quem entrou é da Banca? (e-mail do cadastro listado na aba Config) */
function ehBanca(nick) {
  const j = acharJogador(nick);
  return !!j && lerConfig().banca.indexOf(limpaEmail(j.dados[COL_EMAIL - 1])) >= 0;
}

/** Apaga um pacote inteiro (jogos incluídos). Só antes de mandar comprovante e antes do prazo.
 *  Pacote extra: a linha some. Pacote nº 1 (do próprio jogador): volta pra "escolher pacote". */
function removePacote(a, p) {
  if (prazoEncerrado()) return { ok: false, erro: MSG_PRAZO };
  const j = acharCota(a.nick, p.cota);
  if (!j) return { ok: false, erro: 'Pacote não encontrado.' };
  const st = String(j.dados[COL_PAG - 1] || 'Pendente');
  if (st === 'Pago') return { ok: false, erro: 'Esse pacote já foi pago. Fala com a Banca.' };
  if (st === 'Comprovante enviado') return { ok: false, erro: 'Você já mandou o comprovante desse pacote. Fala com a Banca pra remover.' };
  const nomeTit = acharJogador(a.nick).dados[0];
  const jogos = jogosDo(a.nick, j.n);
  const pac = PACOTES[pacoteDaLinha(j.dados, jogos.length)];
  // apaga os jogos (de baixo pra cima, pra não bagunçar as linhas)
  const sj = aba('Jogos'), dj = sj.getDataRange().getValues();
  for (let i = dj.length - 1; i >= 1; i--) if (chave(dj[i][1]) === chave(a.nick) && (Number(dj[i][12]) || 1) === j.n) sj.deleteRow(i + 1);
  const sh = aba('Jogadores'), agora = new Date();
  if (j.n === 1) {
    sh.getRange(j.linha, 7, 1, 6).clearContent();
    sh.getRange(j.linha, COL_PAG, 1, 3).setValues([['Pendente', '', '']]);
    sh.getRange(j.linha, COL_PACOTE, 1, 4).setValues([['', '', '', agora]]); // S pacote, T jogo 7, U conferido, V removido em
  } else {
    sh.deleteRow(j.linha);
  }
  avisaPacotePorEmail(j.dados[1] + ' (' + nomeTit + ')', (pac ? pac.nome : 'Pacote') + ' nº ' + j.n + ' REMOVIDO pelo jogador', jogos.map(l => String(l[11] || '')));
  return { ok: true, removido: j.n === 1 ? agora.getTime() : null };
}

/** Troca as dezenas de um jogo já enviado. Só enquanto o pacote não foi pago e o prazo não acabou. */
function editaJogo(a, p) {
  if (prazoEncerrado()) return { ok: false, erro: MSG_PRAZO };
  const j = acharCota(a.nick, p.cota);
  if (!j) return { ok: false, erro: 'Pacote não encontrado.' };
  if (String(j.dados[COL_PAG - 1]) === 'Pago') return { ok: false, erro: 'Esse pacote já foi pago: os jogos não mudam mais. Fala com a Banca.' };
  const sh = aba('Jogos'), dados = sh.getDataRange().getValues(), linhas = [];
  dados.forEach((l, i) => { if (i > 0 && chave(l[1]) === chave(a.nick) && (Number(l[12]) || 1) === j.n) linhas.push(i + 1); });
  const k = Number(p.indice);
  if (!(k >= 1) || k > linhas.length) return { ok: false, naoChegou: true, erro: 'Esse jogo ainda não chegou na planilha.' };
  const pac = PACOTES[pacoteDaLinha(j.dados, linhas.length)];
  if (!pac || !pac.cotas) return { ok: false, erro: 'Pacote sem jogos.' };
  const nums = (p.jogo && p.jogo.nums || []).map(Number).filter(n => n >= 1 && n <= 60);
  const unicos = [...new Set(nums)].sort((x, y) => x - y);
  if (unicos.length !== pac.dezenas) return { ok: false, erro: 'O jogo precisa ter ' + pac.dezenas + ' dezenas diferentes de 1 a 60.' };
  const texto = unicos.map(n => String(n).padStart(2, '0')).join(' ');
  const seis = unicos.slice(0, 6);
  sh.getRange(linhas[k - 1], 5, 1, 11).setValues([[p.jogo.origem === 'aleatorio' ? 'Aleatório' : 'Manual'].concat(seis).concat([texto, j.n, unicos[6] || '', new Date()])]);
  aba('Jogadores').getRange(j.linha, colunaDoJogo(k)).setValue(texto);
  if (linhas.length === pac.jogos) { // pacote completo: manda de novo a lista certa por e-mail
    const todos = linhas.map(n => n === linhas[k - 1] ? texto : String(dados[n - 1][11] || dados[n - 1].slice(5, 11).join(' ')));
    avisaPacotePorEmail(j.dados[1] + ' (' + acharJogador(a.nick).dados[0] + ')', pac.nome + ' · jogo ' + k + ' ALTERADO', todos);
  }
  return { ok: true };
}

/** Só a pessoa do e-mail na Config B10 pode marcar Pago/Recusado pelo app. */
function podeConfirmar(nick) {
  const j = acharJogador(nick), c = lerConfig();
  return !!j && !!c.confirma && limpaEmail(j.dados[COL_EMAIL - 1]) === c.confirma;
}
/** Quem confirma o Pix marca um pacote como Pago, Recusado ou desfaz (volta pra Aguardando/Pendente). */
function marcaPagamento(a, p) {
  if (!podeConfirmar(a.nick)) return { ok: false, erro: 'Só quem confere o Pix pode fazer isso.' };
  const c = acharCota(p.alvo, p.n);
  if (!c) return { ok: false, erro: 'Pacote não encontrado.' };
  const tipo = pacoteDaLinha(c.dados, c.dados.slice(6, 12).concat([c.dados[COL_JOGO7 - 1]]).filter(x => String(x || '').trim()).length);
  if (!PACOTES[tipo] || !PACOTES[tipo].cotas) return { ok: false, erro: 'Esse pacote não tem nada pra pagar.' };
  let st = String(p.status || '');
  if (st === 'Desfazer') st = String(c.dados[COL_PAG] || '').trim() ? 'Comprovante enviado' : 'Pendente';
  if (['Pago', 'Recusado', 'Comprovante enviado', 'Pendente'].indexOf(st) < 0) return { ok: false, erro: 'Status inválido.' };
  const sh = aba('Jogadores');
  sh.getRange(c.linha, COL_PAG).setValue(st);
  sh.getRange(c.linha, COL_CONFERIDO).setValue(st === 'Pago' || st === 'Recusado' ? new Date() : '');
  return { ok: true, pagamento: st };
}

/** Painel da Banca: todos os cadastros, cotas, pagamentos e alertas do farm. Só pra quem é da Banca. */
function painelBanca(nick) {
  const dados = aba('Jogadores').getDataRange().getValues().slice(1);
  const iso = d => (d instanceof Date && !isNaN(d)) ? d.getTime() : null;
  const jogosNaLinha = l => l.slice(6, 12).concat([l[COL_JOGO7 - 1]]).filter(x => String(x || '').trim()).length;
  const cota = (l, n) => ({ n: n, pacote: pacoteDaLinha(l, jogosNaLinha(l)), nome: String(l[1] || ''), pagamento: String(l[COL_PAG - 1] || 'Pendente'), comprovante: String(l[COL_PAG] || ''), comprovanteEm: iso(l[COL_PAG + 1]), jogos: jogosNaLinha(l) });
  const pessoas = {};
  dados.forEach(l => {
    if (!l[0] || l[COL_TITULAR - 1]) return;
    pessoas[chave(l[0])] = { nick: String(l[0]), nome: String(l[1] || ''), email: String(l[COL_EMAIL - 1] || ''), cadastro: iso(l[3]), sorte: Number(l[4]) || 0, sorteEm: iso(l[5]), cotas: [cota(l, 1)], rodadas: 0, naoConta: 0, alertas: 0 };
  });
  dados.forEach(l => { const p = l[COL_TITULAR - 1] && pessoas[chave(l[COL_TITULAR - 1])]; if (p) p.cotas.push(cota(l, Number(l[COL_COTA - 1]) || p.cotas.length + 1)); });
  const so = aba('Sortes'), ult = so.getLastRow();
  if (ult > 1) so.getRange(2, 2, ult - 1, 5).getValues().forEach(l => {
    const p = pessoas[chave(l[0])]; if (!p) return;
    p.rodadas++; const obs = String(l[4] || '');
    if (obs.indexOf('❌') === 0) p.naoConta++; else if (obs) p.alertas++;
  });
  Object.keys(pessoas).forEach(k => pessoas[k].cotas.sort((a, b) => a.n - b.n));
  const c = lerConfig();
  return { ok: true, valor: c.valor, fim: c.fim, podeConfirmar: podeConfirmar(nick), jogadores: Object.keys(pessoas).map(k => pessoas[k]) };
}

/** Só tem o pacote Burro (nenhum pacote pago)? */
function ehBurroNaPlanilha(nick) {
  const j = acharJogador(nick);
  if (!j || String(j.dados[COL_PACOTE - 1] || '').trim() !== 'burro') return false;
  return !cotasExtras(nick).some(c => { const t = pacoteDaLinha(c.dados, 0); return t && PACOTES[t].cotas > 0; });
}

function pastaComprovantes() {
  const c = lerConfig();
  if (c.pasta) { try { return DriveApp.getFolderById(c.pasta); } catch (e) {} }
  const pasta = DriveApp.createFolder('KAT4BET 2027 — Comprovantes');
  abaConfig().getRange(2 + 5, 2).setValue(pasta.getId());
  return pasta;
}

/** Rode uma vez pelo editor pra autorizar o Google Drive (cria a pasta dos comprovantes). */
function autorizarDrive() { pastaComprovantes(); }

/** Rode esta função uma vez (botão ▶ Executar) pra criar as abas. */
function prepararPlanilha() {
  Object.keys(ABAS).forEach(aba);
  abaConfig();
  validacaoPagamento();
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

/** Lista de opções (Pendente / Pago…) na coluna Pagamento. */
function validacaoPagamento() {
  const regra = SpreadsheetApp.newDataValidation().requireValueInList(PAG_OPCOES, true).setAllowInvalid(false).build();
  aba('Jogadores').getRange(2, COL_PAG, 1000, 1).setDataValidation(regra);
}

/* ---------- utilitários ---------- */
function resposta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function limpaNick(n) { return String(n || '').trim().replace(/\s+/g, ' ').slice(0, 16); }
function nickValido(n) { return /^[\p{L}\p{N}][\p{L}\p{N} _.\-]{2,15}$/u.test(n); }
/** Impede que um texto vire fórmula na planilha (=, +, -, @ no começo). */
function seguro(v) { v = String(v == null ? '' : v); return /^[=+\-@\t\r]/.test(v) ? "'" + v : v; }
const MAX_SORTE = Infinity;  // sem teto de sorte por rodada (a conta dos toques, combos, trevos e patos já barra o impossível)
const MIN_RODADA_MS = 14000; // a rodada tem que ter durado de verdade
const LIMITE_HUMANO = 1700;   // acima disso a rodada fica marcada pra Banca conferir
const MAX_RODADAS_HORA = 60;  // mais rodadas que isso numa hora fica marcado

/**
 * Confere uma rodada do farm a partir dos toques que o app mandou.
 * Devolve os motivos de suspeita e se a rodada é impossível (essa não conta no ranking).
 */
function analisaRodada(nick, pts, t, m, burro, lados, patosEnv) {
  const motivos = []; let impossivel = false;
  const marca = (txt, grave) => { motivos.push(txt); if (grave) impossivel = true; };
  const hora = CacheService.getScriptCache(), kh = 'r:' + chave(nick), n = Number(hora.get(kh) || 0) + 1;
  hora.put(kh, String(n), 3600);
  if (n > MAX_RODADAS_HORA) marca(n + ' rodadas na última hora');
  if (pts > LIMITE_HUMANO) marca('sorte acima de ' + LIMITE_HUMANO);
  if (!Array.isArray(t) || !t.length) { marca('enviada sem toques', true); return { toques: 0, motivos, impossivel }; }
  t = t.slice(0, 1000).map(Number);
  if (t.some(x => !(x >= 0 && x <= 15600))) marca('toques fora do tempo da rodada', true);
  for (let i = 1; i < t.length; i++) if (t[i] < t[i - 1]) { marca('toques fora de ordem', true); break; }
  // sem limite de toques por segundo: com os dois botões (um dedo em cada) o combo só sobe alternando
  // recalcula o combo: x2 a partir de 10 toques seguidos, x3 a partir de 25, x4 a partir de 40
  // (margem de alguns ms pra diferença de relógio do celular)
  const L = null; // combo como antes: só o tempo entre os toques (os lados ficam guardados só como informação)
  const somaCombo = lim => { let st = 0, pv = -1e9, b = 0; t.forEach((x, i) => { const alterna = !L || i === 0 || L[i] !== L[i - 1]; st = (alterna && x - pv < lim) ? st + 1 : 1; pv = x; b += st >= 40 ? 4 : st >= 25 ? 3 : st >= 10 ? 2 : 1; }); return b; };
  const baseMin = somaCombo(440), baseMax = somaCombo(460), base = somaCombo(450);
  // Burro (fora do bolão): cada toque vale 1, sem combo, sem x10 e sem trevos
  if (burro) {
    if (Number(m) > 0) marca('burro pegou trevo (não existe pra ele)', true);
    if (Number(patosEnv) > 0) marca('burro pegou pato (não existe pra ele)', true);
    if (pts > t.length) marca('burro com sorte maior que os toques (' + pts + ' em ' + t.length + ')', true);
    return { toques: t.length, motivos, impossivel };
  }
  const moedas = Math.max(0, Math.round(Number(m) || 0));
  if (moedas > 9) marca(moedas + ' moedas bônus (máx. 9)', true);
  const patos = Math.max(0, Math.round(Number(patosEnv) || 0));
  if (patos > 2) marca(patos + ' patos (máx. 2)', true);
  if (pts > Math.min(MAX_SORTE, baseMax * 10 + moedas * 50 + patos * 150)) marca('sorte maior que os toques permitem', true);
  else if (pts < Math.min(MAX_SORTE, baseMin)) marca('sorte menor que os toques', true);
  const x10 = (pts - baseMin - moedas * 50 - patos * 150) / (9 * baseMax / t.length);
  // a sorte x10 sai em 4% dos toques; bem acima disso é estatisticamente impossível
  const esperado = t.length * 0.04, limiteX10 = esperado + 5 * Math.sqrt(esperado * 0.96) + 2;
  if (x10 > limiteX10) marca('sorte x10 demais (' + Math.round(x10) + ' em ' + t.length + ' toques, o normal é ' + Math.round(esperado) + ')', true);
  if (t.length >= 40) {
    const iv = t.slice(1).map((x, i) => x - t[i]), med = iv.reduce((a, b) => a + b, 0) / iv.length;
    const dp = Math.sqrt(iv.reduce((a, b) => a + (b - med) * (b - med), 0) / iv.length);
    if (med > 0 && dp / med < 0.08) marca('toques regulares demais (robô?)');
  }
  return { toques: t.length, motivos, impossivel };
}
function chave(n) { return limpaNick(n).toLowerCase(); }

const COL_EMAIL = 13; // coluna M da aba Jogadores
const COL_PAG = 14;   // N: Pendente / Comprovante enviado / Pago / Recusado
const PAG_OPCOES = ['Pendente', 'Comprovante enviado', 'Pago', 'Recusado'];
const COL_TITULAR = 17; // Q: nick do titular (só nas linhas de cota extra)
const COL_COTA = 18;    // R: número da cota (2, 3, …); a cota do próprio titular é a 1
const MAX_COTAS_EXTRAS = 10;
const MARCA_EXTRA = '(cota extra: entra pelo titular)'; // vai no lugar do PIN, ninguém faz login nessa linha
function limpaEmail(e) { return String(e || '').trim().toLowerCase().slice(0, 80); }
function emailValido(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(e); }

function acharPorEmail(email) {
  const dados = aba('Jogadores').getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (limpaEmail(dados[i][COL_EMAIL - 1]) === email) return { linha: i + 1, dados: dados[i] };
  }
  return null;
}

/** Manda um código de 6 números pro e-mail (vale 10 minutos). motivo: 'cadastro' ou 'pin' */
function enviaCodigo(p) {
  const r = enviaCodigoInterno(p);
  try {
    aba('Codigos').appendRow([new Date(), seguro(limpaEmail(p.email)), seguro(String(p.nome || '').slice(0, 40)), p.motivo === 'pin' ? 'Esqueci PIN' : 'Cadastro', r.ok ? 'Código enviado' : seguro(r.erro)]);
  } catch (e) {}
  return r;
}

function enviaCodigoInterno(p) {
  const email = limpaEmail(p.email);
  if (!emailValido(email)) return { ok: false, erro: 'Esse e-mail não parece certo. Confere?' };
  const cache = CacheService.getScriptCache();
  if (cache.get('r:' + email)) return { ok: false, erro: 'Espere 1 minuto pra pedir outro código.' };
  const existe = acharPorEmail(email);
  if (p.motivo === 'cadastro' && existe) return { ok: false, erro: 'Esse e-mail já tem cadastro. Se esqueceu o PIN, use "Esqueci meu PIN".' };
  if (p.motivo === 'pin' && !existe) return { ok: false, erro: 'Não achamos cadastro com esse e-mail.' };
  const hora = 'g:' + new Date().toISOString().slice(0, 13), pedidos = Number(cache.get(hora) || 0);
  if (pedidos >= 30) return { ok: false, erro: 'Muitos cadastros nesta hora. Tenta de novo daqui a pouco.' };
  cache.put(hora, String(pedidos + 1), 3700);
  if (MailApp.getRemainingDailyQuota() < 1) return { ok: false, erro: 'Limite de e-mails do dia atingido. Tenta amanhã ou fala com a Banca.' };
  const codigo = String(Math.floor(100000 + Math.random() * 900000));
  cache.put('c:' + email, codigo, 600); cache.put('t:' + email, '0', 600); cache.put('r:' + email, '1', 60);
  const titulo = p.motivo === 'pin' ? 'Código pra criar um PIN novo' : 'Seu código de cadastro';
  try { MailApp.sendEmail({
    to: email, name: 'KAT4BET 2027', subject: 'KAT4BET: ' + codigo + ' é o seu código',
    htmlBody: '<div style="font-family:Arial,sans-serif;max-width:420px;margin:auto;background:#2b0b4a;color:#fff;border-radius:14px;padding:24px;text-align:center">' +
      '<h2 style="color:#ffd23f;margin:0 0 6px">KAT4BET 2027</h2><p style="margin:0 0 16px">' + titulo + '</p>' +
      '<div style="font-size:36px;letter-spacing:8px;font-weight:bold;background:#fff;color:#2b0b4a;border-radius:10px;padding:12px">' + codigo + '</div>' +
      '<p style="font-size:13px;opacity:.8;margin-top:16px">Vale por 10 minutos. Se não foi você, ignore este e-mail.</p></div>'
  }); } catch (e) { cache.remove('c:' + email); cache.remove('r:' + email); return { ok: false, erro: 'Não deu pra enviar pra esse e-mail. Confere o endereço?' }; }
  return { ok: true };
}

/** Confere o código. Retorna null se estiver certo, ou a mensagem de erro. */
function confereCodigo(email, codigo) {
  const cache = CacheService.getScriptCache();
  const certo = cache.get('c:' + email);
  if (!certo) return 'Código expirado. Peça outro.';
  const tentativas = Number(cache.get('t:' + email) || 0);
  if (tentativas >= 5) { cache.remove('c:' + email); return 'Muitas tentativas. Peça outro código.'; }
  if (String(codigo || '').trim() !== certo) { cache.put('t:' + email, String(tentativas + 1), 600); return 'Código errado.'; }
  cache.remove('c:' + email);
  return null;
}

function cadastra(p) {
  const email = limpaEmail(p.email), nick = limpaNick(p.nick), nome = String(p.nome || '').trim().slice(0, 40);
  if (!emailValido(email)) return { ok: false, erro: 'E-mail inválido.' };
  if (nome.length < 3) return { ok: false, erro: 'Coloque seu nome.' };
  if (!nickValido(nick)) return { ok: false, erro: 'Nick com 3 a 16 caracteres: letras, números, espaço, _ . ou -' };
  if (!p.pin) return { ok: false, erro: 'Crie um PIN de 4 números.' };
  if (acharPorEmail(email)) return { ok: false, erro: 'Esse e-mail já tem cadastro.' };
  if (acharJogador(nick)) return { ok: false, erro: 'Esse nick já existe. Escolha outro.' };
  const erro = confereCodigo(email, p.codigo);
  if (erro) return { ok: false, erro: erro };
  aba('Jogadores').appendRow([seguro(nick), seguro(nome), p.pin, new Date(), 0, '', '', '', '', '', '', '', seguro(email), 'Pendente', '', '']);
  return { ok: true, nick: nick, nome: nome, jogos: [], aura: 0 };
}

function novoPin(p) {
  const email = limpaEmail(p.email);
  const j = acharPorEmail(email);
  if (!j) return { ok: false, erro: 'Não achamos cadastro com esse e-mail.' };
  if (!p.pin) return { ok: false, erro: 'Crie um PIN de 4 números.' };
  const erro = confereCodigo(email, p.codigo);
  if (erro) return { ok: false, erro: erro };
  aba('Jogadores').getRange(j.linha, 3).setValue(p.pin);
  CacheService.getScriptCache().removeAll(['b:' + chave(j.dados[0]), 'e:' + chave(j.dados[0])]);
  return Object.assign({ ok: true, nome: j.dados[1] }, dadosDoJogador(j.dados[0]));
}

function dadosDoJogador(nick) {
  const j = acharJogador(nick);
  const jg = jogosFormatados(j.dados[0], 1);
  const cotas = cotasExtras(j.dados[0]).map(c => { const cj = jogosFormatados(j.dados[0], c.n); return { n: c.n, nome: c.dados[1], jogos: cj, pacote: pacoteDaLinha(c.dados, cj.length), pagamento: String(c.dados[COL_PAG - 1] || 'Pendente') }; });
  const rem = j.dados[COL_REMOVIDO - 1];
  return { nick: j.dados[0], removido: rem instanceof Date ? rem.getTime() : null, jogos: jg, pacote: pacoteDaLinha(j.dados, jg.length), aura: melhoresSortes()[chave(j.dados[0])] || 0, pagamento: String(j.dados[COL_PAG - 1] || 'Pendente'), cotas: cotas };
}
function acharJogador(nick) {
  const sh = aba('Jogadores');
  const dados = sh.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (!dados[i][COL_TITULAR - 1] && chave(dados[i][0]) === chave(nick)) return { linha: i + 1, dados: dados[i] };
  }
  return null;
}

/* ---------- cotas extras (pra quem não tem e-mail: pai, mãe, avó…) ---------- */
function cotasExtras(nick) {
  const dados = aba('Jogadores').getDataRange().getValues(), r = [];
  for (let i = 1; i < dados.length; i++) {
    if (dados[i][COL_TITULAR - 1] && chave(dados[i][COL_TITULAR - 1]) === chave(nick)) r.push({ linha: i + 1, dados: dados[i], n: Number(dados[i][COL_COTA - 1]) });
  }
  return r.sort((a, b) => a.n - b.n);
}
/** Linha da cota: 1 = a do titular; 2+ = cota extra. */
function acharCota(nick, n) {
  n = Number(n) || 1;
  if (n === 1) { const j = acharJogador(nick); return j && Object.assign(j, { n: 1 }); }
  return cotasExtras(nick).find(c => c.n === n) || null;
}
function jogosFormatados(nick, n) {
  return jogosDo(nick, n).map(l => ({ nums: l.slice(5, 11).concat(String(l[13] || '').trim() ? [l[13]] : []).map(Number), origem: l[4] === 'Aleatório' ? 'aleatorio' : 'manual' }));
}
function novaCota(a, p) {
  const tipo = String(p.tipo || '');
  const titular = acharJogador(a.nick);
  // pacote extra pode ser pra outra pessoa (campo "Pra quem é?"); vazio = da própria pessoa
  const nome = String(p.pessoa || titular.dados[1] || '').trim().replace(/\s+/g, ' ').slice(0, 40);
  if (p.tipo != null && !PACOTES[tipo]) return { ok: false, erro: 'Escolha um pacote.' };
  if (nome.length < 2) return { ok: false, erro: 'Coloque o nome da pessoa.' };
  const ex = cotasExtras(a.nick);
  if (ex.length >= MAX_COTAS_EXTRAS) return { ok: false, erro: 'Limite de ' + MAX_COTAS_EXTRAS + ' pacotes extras por pessoa. Fala com a Banca.' };
  const n = ex.length ? ex[ex.length - 1].n + 1 : 2;
  aba('Jogadores').appendRow([seguro(titular.dados[0] + ' #' + n), seguro(nome), MARCA_EXTRA, new Date(), '', '', '', '', '', '', '', '', '', 'Pendente', '', '', seguro(titular.dados[0]), n, PACOTES[tipo] ? tipo : '', '']);
  return { ok: true, cota: { n: n, nome: nome, jogos: [], pacote: PACOTES[tipo] ? tipo : '', pagamento: 'Pendente' } };
}

/** Escolhe o pacote de uma cota que ainda não tem jogos. */
function escolhePacote(a, p) {
  const tipo = String(p.tipo || '');
  if (!PACOTES[tipo]) return { ok: false, erro: 'Escolha um pacote.' };
  const j = acharCota(a.nick, p.cota);
  if (!j) return { ok: false, erro: 'Pacote não encontrado.' };
  if (jogosDo(a.nick, j.n).length) return { ok: false, erro: 'Esse pacote já tem jogos e não pode ser trocado. Fala com a Banca.' };
  aba('Jogadores').getRange(j.linha, COL_PACOTE).setValue(tipo);
  return { ok: true, pacote: tipo };
}

function autentica(p) {
  const nick = limpaNick(p.nick);
  if (nick.length < 3 || !p.pin) return { erro: 'Nick ou PIN inválido.' };
  const cache = CacheService.getScriptCache(), k = chave(nick);
  if (cache.get('b:' + k)) return { erro: 'Muitas tentativas erradas. Espere 15 minutos ou use "Esqueci meu PIN".' };
  const j = acharJogador(nick);
  if (!j) return { erro: 'Nick não encontrado. É sua primeira vez? Crie seu cadastro.' };
  if (!j.dados[2]) { // a Banca apagou o PIN: o próximo login define um novo
    aba('Jogadores').getRange(j.linha, 3).setValue(p.pin);
    return { ok: true, nick: j.dados[0], nome: j.dados[1] };
  }
  if (j.dados[2] !== p.pin) {
    const erros = Number(cache.get('e:' + k) || 0) + 1;
    if (erros >= 5) { cache.put('b:' + k, '1', 900); cache.remove('e:' + k); return { erro: 'Muitas tentativas erradas. Espere 15 minutos ou use "Esqueci meu PIN".' }; }
    cache.put('e:' + k, String(erros), 900);
    return { erro: 'PIN errado. Esqueceu? Toque em "Esqueci meu PIN".' };
  }
  cache.remove('e:' + k);
  return { ok: true, nick: j.dados[0], nome: j.dados[1] };
}

function jogosDo(nick, n) {
  n = Number(n) || 1;
  const dados = aba('Jogos').getDataRange().getValues();
  return dados.slice(1).filter(l => chave(l[1]) === chave(nick) && (Number(l[12]) || 1) === n);
}

/* ---------- entrada ---------- */
/* Só quem escreve na planilha entra na fila (trava). Leituras e o upload do comprovante pro Drive
   rodam fora da fila, assim ninguém fica esperando o upload de outra pessoa. */
const SEM_TRAVA = ['ranking', 'config', 'login', 'banca', 'iniciaFarm', 'codigo'];
function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents || '{}'); } catch (err) { return resposta({ ok: false, erro: 'Pedido inválido.' }); }
  if (SEM_TRAVA.indexOf(p.acao) >= 0) {
    try { return processa(p); } catch (err) { return resposta({ ok: false, erro: 'Erro na planilha: ' + err }); }
  }
  if (p.acao === 'comprovante') { // salva o arquivo no Drive antes de entrar na fila
    try { const pre = preparaComprovante(p); if (pre) return resposta(pre); }
    catch (err) { return resposta({ ok: false, erro: 'Erro ao salvar o comprovante: ' + err }); }
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(28000)) return resposta({ ok: false, ocupada: true, erro: 'A planilha está ocupada agora. Tenta de novo em alguns segundos.' });
  try { return processa(p); }
  catch (err) { return resposta({ ok: false, erro: 'Erro na planilha: ' + err }); }
  finally { lock.releaseLock(); }
}

/** Confere login e arquivo e cria o comprovante no Drive (fora da fila). Devolve um erro ou nada. */
function preparaComprovante(p) {
  const a = autentica(p);
  if (a.erro) return { ok: false, erro: a.erro };
  const tipos = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf' };
  if (!tipos[p.tipo] || !p.arquivo) return { ok: false, erro: 'Mande uma foto ou PDF do comprovante.' };
  const bytes = Utilities.base64Decode(String(p.arquivo));
  if (bytes.length > 6 * 1024 * 1024) return { ok: false, erro: 'Arquivo grande demais (máx. 6 MB).' };
  const quando = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm');
  const arq = pastaComprovantes().createFile(Utilities.newBlob(bytes, p.tipo, a.nick + ' - ' + quando + '.' + tipos[p.tipo]));
  p._url = arq.getUrl(); p.arquivo = '';
  return null;
}

function processa(p) {
  {
    if (p.acao === 'ranking') return resposta(ranking());
    if (p.acao === 'codigo') return resposta(prazoEncerrado() && p.motivo !== 'pin' ? { ok: false, erro: 'O prazo limite chegou: cadastros encerrados.' } : enviaCodigo(p));
    if (p.acao === 'cadastro') return resposta(prazoEncerrado() ? { ok: false, erro: 'O prazo limite chegou: cadastros encerrados.' } : cadastra(p));
    if (p.acao === 'novoPin') return resposta(novoPin(p));
    if (p.acao === 'config') { const c = lerConfig(); return resposta({ ok: true, chave: c.chave, nome: c.nome, cidade: c.cidade, valor: c.valor, prazo: c.prazo, fim: c.fim }); }

    const a = autentica(p);
    if (a.erro) return resposta({ ok: false, erro: a.erro });

    if (p.acao === 'iniciaFarm') { // marca o começo da rodada
      const token = Utilities.getUuid();
      CacheService.getScriptCache().put('f:' + token, chave(a.nick) + '|' + Date.now(), 21600);
      return resposta({ ok: true, token: token });
    }

    if (p.acao === 'comprovante') {
      if (!p._url) return resposta({ ok: false, erro: 'Mande uma foto ou PDF do comprovante.' });
      // um comprovante pode pagar várias cotas de uma vez (a do titular é a nº 1)
      const lista = (Array.isArray(p.cotas) ? p.cotas : [p.cota || 1]).map(Number).filter((n, i, l) => n >= 1 && l.indexOf(n) === i).slice(0, MAX_COTAS_EXTRAS + 1);
      const alvos = lista.map(n => acharCota(a.nick, n)).filter(Boolean);
      if (!alvos.length) return resposta({ ok: false, erro: 'Cota não encontrada.' });
      const pagamentos = {};
      alvos.forEach(j => { pagamentos[j.n] = 'Pago'; });
      // o comprovante novo vale só pros pacotes sem comprovante; se todos já têm, é um reenvio e vale pra eles
      const naoPagas = alvos.filter(j => String(j.dados[COL_PAG - 1]) !== 'Pago');
      const semComp = naoPagas.filter(j => String(j.dados[COL_PAG - 1]) !== 'Comprovante enviado');
      const abertas = semComp.length ? semComp : naoPagas;
      naoPagas.forEach(j => { pagamentos[j.n] = String(j.dados[COL_PAG - 1] || 'Pendente'); });
      if (!abertas.length) return resposta({ ok: true, pagamento: 'Pago', pagamentos: pagamentos });
      abertas.forEach(j => {
        aba('Jogadores').getRange(j.linha, COL_PAG, 1, 3).setValues([['Comprovante enviado', p._url, new Date()]]);
        pagamentos[j.n] = 'Comprovante enviado';
      });
      return resposta({ ok: true, pagamento: 'Comprovante enviado', pagamentos: pagamentos });
    }

    if (p.acao === 'novaCota') return resposta(prazoEncerrado() ? { ok: false, erro: MSG_PRAZO } : novaCota(a, p));
    if (p.acao === 'pacote') return resposta(prazoEncerrado() ? { ok: false, erro: MSG_PRAZO } : escolhePacote(a, p));
    if (p.acao === 'login') return resposta(Object.assign({ ok: true, nome: a.nome, banca: ehBanca(a.nick) }, dadosDoJogador(a.nick)));
    if (p.acao === 'pagamento') return resposta(marcaPagamento(a, p));
    if (p.acao === 'banca') return resposta(ehBanca(a.nick) ? painelBanca(a.nick) : { ok: false, erro: 'Essa área é só da Banca.' });

    if (p.acao === 'jogo') {
      if (prazoEncerrado()) return resposta({ ok: false, erro: MSG_PRAZO });
      const j = acharCota(a.nick, p.cota);
      if (!j) return resposta({ ok: false, erro: 'Pacote não encontrado.' });
      const ja = jogosDo(a.nick, j.n);
      const tipo = pacoteDaLinha(j.dados, ja.length), pac = PACOTES[tipo];
      if (!pac) return resposta({ ok: false, erro: 'Escolha um pacote antes de fazer os jogos.' });
      const nums = (p.jogo && p.jogo.nums || []).map(Number).filter(n => n >= 1 && n <= 60);
      const unicos = [...new Set(nums)].sort((x, y) => x - y);
      if (unicos.length !== pac.dezenas) return resposta({ ok: false, erro: 'O jogo precisa ter ' + pac.dezenas + ' dezenas diferentes de 1 a 60.' });
      if (ja.length >= pac.jogos) return resposta({ ok: false, erro: 'Esse pacote já tem os ' + pac.jogos + ' jogos.' });
      if (!String(j.dados[COL_PACOTE - 1] || '').trim()) aba('Jogadores').getRange(j.linha, COL_PACOTE).setValue(tipo); // grava o Gato de quem é do modelo antigo
      const texto = unicos.map(n => String(n).padStart(2, '0')).join(' ');
      aba('Jogos').appendRow([new Date(), seguro(acharJogador(a.nick).dados[0]), seguro(j.dados[1]), ja.length + 1, p.jogo.origem === 'aleatorio' ? 'Aleatório' : 'Manual']
        .concat(unicos.slice(0, 6)).concat([texto, j.n, unicos[6] || '']));
      aba('Jogadores').getRange(j.linha, colunaDoJogo(ja.length + 1)).setValue(texto); // Jogo 1..7 na linha do jogador
      if (ja.length + 1 === pac.jogos) { // pacote completo: manda todos os jogos dele num e-mail só
        avisaPacotePorEmail(j.dados[1] + ' (' + acharJogador(a.nick).dados[0] + ')', pac.nome, ja.map(l => String(l[11] || l.slice(5, 11).join(' '))).concat([texto]));
      }
      return resposta({ ok: true, indice: ja.length + 1 });
    }

    if (p.acao === 'editaJogo') return resposta(editaJogo(a, p));
    if (p.acao === 'removePacote') return resposta(removePacote(a, p));

    if (p.acao === 'farm') {
      const pts = Math.round(Number(p.pts) || 0);
      if (pts < 0 || pts > MAX_SORTE) return resposta({ ok: false, erro: 'Sorte fora do possível.' });
      const cache = CacheService.getScriptCache(), rodada = p.token && cache.get('f:' + p.token);
      if (!rodada) return resposta({ ok: false, erro: 'Rodada não validada. Jogue de novo.' });
      const [dono, inicio] = rodada.split('|');
      if (dono !== chave(a.nick) || Date.now() - Number(inicio) < MIN_RODADA_MS) return resposta({ ok: false, erro: 'Rodada inválida.' });
      cache.remove('f:' + p.token); // cada rodada só pode ser enviada uma vez
      const j = acharJogador(a.nick);
      // ignora envio repetido (mesmo nick e mesma sorte em menos de 20 segundos)
      const sh = aba('Sortes'), ult = sh.getLastRow();
      if (ult > 1) {
        const ultimas = sh.getRange(Math.max(2, ult - 9), 1, Math.min(10, ult - 1), 4).getValues();
        const agora = Date.now();
        if (ultimas.some(l => chave(l[1]) === chave(a.nick) && Number(l[3]) === pts && agora - new Date(l[0]).getTime() < 20000)) return resposta({ ok: true, repetido: true });
      }
      const an = analisaRodada(a.nick, pts, p.t, p.m, ehBurroNaPlanilha(a.nick), p.s, p.pa);
      const obs = an.motivos.length ? (an.impossivel ? '❌ NÃO CONTA: ' : '⚠️ ') + an.motivos.join('; ') : '';
      sh.appendRow([new Date(), seguro(a.nick), seguro(j.dados[1]), pts, an.toques, obs]);
      CacheService.getScriptCache().remove('melhores');
      if (obs) sh.getRange(sh.getLastRow(), 1, 1, ABAS.Sortes.length).setBackground(an.impossivel ? '#f4b4b4' : '#fff0b3');
      // rodada impossível fica registrada, mas não entra no ranking (o app não avisa, pra não ensinar o espertinho)
      if (!an.impossivel && pts > (Number(j.dados[4]) || 0)) {
        aba('Jogadores').getRange(j.linha, 5, 1, 2).setValues([[pts, new Date()]]); // só informação: o ranking vem da aba Sortes
      }
      return resposta({ ok: true });
    }

    return resposta({ ok: false, erro: 'Ação desconhecida.' });
  }
}

/**
 * A maior sorte de cada jogador vem direto da aba Sortes: a melhor rodada válida.
 * Não contam as linhas ❌ NÃO CONTA nem as linhas pintadas de cinza. Apagou ou pintou de cinza → o ranking muda sozinho.
 */
const CINZA = '#d9d9d9';
function melhoresSortes() {
  const cache = CacheService.getScriptCache(), c = cache.get('melhores');
  if (c) return JSON.parse(c);
  const sh = aba('Sortes'), n = sh.getLastRow() - 1, melhor = {};
  if (n > 0) {
    const v = sh.getRange(2, 1, n, 6).getValues(), cor = sh.getRange(2, 1, n, 1).getBackgrounds();
    v.forEach((l, i) => {
      if (!l[1] || String(l[5]).indexOf('❌') === 0 || String(cor[i][0]).toLowerCase() === CINZA) return;
      const k = chave(l[1]), pts = Number(l[3]) || 0;
      if (!melhor[k] || pts > melhor[k]) melhor[k] = pts;
    });
  }
  try { cache.put('melhores', JSON.stringify(melhor), 20); } catch (e) {}
  return melhor;
}
function ranking() {
  const dados = aba('Jogadores').getDataRange().getValues().slice(1), melhor = melhoresSortes();
  const r = dados.filter(l => l[0] && !l[COL_TITULAR - 1] && (melhor[chave(l[0])] || 0) > 0).map(l => ({ nick: l[0], pts: melhor[chave(l[0])] }));
  r.sort((x, y) => y.pts - x.pts);
  return { ok: true, ranking: r };
}

/**
 * Segurança: quando um pacote fica completo, manda um e-mail simples pro dono da planilha
 * com o nome do participante e as dezenas de cada jogo. Assim existe uma cópia fora da planilha.
 * Guarda 20 e-mails do dia pros códigos de cadastro.
 */
const RESERVA_EMAILS_CODIGOS = 20;
function avisaPacotePorEmail(nome, pacote, jogos) {
  try {
    if (MailApp.getRemainingDailyQuota() <= RESERVA_EMAILS_CODIGOS) return;
    const para = Session.getEffectiveUser().getEmail();
    if (!para) return;
    const linhas = jogos.map((d, i) => (jogos.length > 1 ? 'Jogo ' + (i + 1) + ': ' : 'Dezenas: ') + d);
    MailApp.sendEmail(para, 'KAT4BET: jogos de ' + nome, 'Participante: ' + nome + '\nPacote: ' + pacote + '\n\n' + linhas.join('\n'));
  } catch (e) {} // o e-mail nunca pode impedir o jogo de ser salvo
}

/** Rode uma vez pelo editor pra autorizar o envio de e-mails (manda um teste pra você). */
function testarEmail() {
  MailApp.sendEmail(Session.getActiveUser().getEmail(), 'KAT4BET: teste de e-mail', 'Se chegou, o envio de códigos está funcionando. 🐯');
}

/** Teste rápido pelo navegador: abrir a URL /exec mostra o ranking. */
function doGet() { return resposta(ranking()); }
