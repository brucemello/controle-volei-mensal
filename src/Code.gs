/**
 * 🏐 Vôlei – Cobrança Mensal
 * Base: Google Planilha | Interface: Web App (celular) | Rotina diária automática
 *
 * Como funciona o cálculo:
 *   valor por fixo = (valor da quadra − total pago pelos avulsos no mês) ÷ nº de fixos ativos
 */

const ABAS = { CONFIG: 'Config', JOG: 'Jogadores', AVU: 'Avulsos', COB: 'Cobrancas', CONV: 'Convites', PRES: 'Presencas', QUADRA: 'Quadra' };

const CABECALHOS = {
  Config: ['Chave', 'Valor', 'Descrição'],
  Jogadores: ['ID', 'Nome', 'Telefone', 'Tipo', 'Ativo', 'Desde', 'Ate'],
  Avulsos: ['ID', 'Data', 'Ref', 'Nome', 'Telefone', 'Valor', 'Pago'],
  Cobrancas: ['ID', 'Ref', 'JogadorID', 'Nome', 'Telefone', 'Valor', 'Status', 'PagoEm'],
  Convites: ['ID', 'Token', 'JogadorID', 'Nome', 'Telefone', 'Data', 'Ref', 'Valor', 'Status', 'RespondidoEm', 'AvulsoID'],
  Presencas: ['ID', 'Data', 'JogadorID', 'Nome', 'Tipo', 'Vai', 'Em', 'AvulsoID'],
  Quadra: ['ID', 'Ref', 'Valor', 'PagoEm', 'Comprovante', 'Obs']
};

const CONFIG_PADRAO = [
  ['valorQuadra', 700, 'Valor mensal da quadra (R$)'],
  ['diaVencimento', 12, 'Dia do vencimento'],
  ['diasAntes', 3, 'Quantos dias antes do vencimento a cobrança é gerada'],
  ['chavePix', '', 'Chave PIX que vai na mensagem'],
  ['nomeGrupo', 'Vôlei', 'Nome do grupo'],
  ['valorAvulsoPadrao', 30, 'Valor sugerido por avulso (R$)'],
  ['arredondar', 'SIM', 'Arredondar valor por fixo para cima (SIM/NAO)'],
  ['emailLembrete', '', 'E-mail que recebe os lembretes (vazio = o seu)'],
  ['emailsAcesso', '', 'Outros e-mails que podem entrar no app (separados por vírgula)'],
  ['local', 'Posto 011 - Planalto Paulista', 'Local do jogo (vai no convite)'],
  ['diaJogo', 'Domingo', 'Dia da semana do jogo'],
  ['horario', '11h - 13h', 'Horário do jogo'],
  ['diaEnvioLista', 'Quinta', 'Dia em que chega o lembrete para mandar a lista do jogo no grupo']
];

// ============================== SETUP ==============================

/** Rode UMA vez pelo editor: cria as abas, a config padrão e o gatilho diário. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());

  Object.keys(CABECALHOS).forEach(nome => {
    let aba = ss.getSheetByName(nome);
    if (!aba) aba = ss.insertSheet(nome);
    const cab = CABECALHOS[nome];
    aba.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#fff');
    aba.setFrozenRows(1);
    aba.getRange('A:Z').setNumberFormat('@'); // tudo como texto (evita "2026-12" virar data)
  });

  const cfg = ss.getSheetByName(ABAS.CONFIG);
  const existentes = cfg.getDataRange().getValues().map(l => l[0]);
  CONFIG_PADRAO.filter(l => existentes.indexOf(l[0]) < 0).forEach(l => cfg.appendRow(l));

  const padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (padrao && ss.getSheets().length > 1) ss.deleteSheet(padrao);

  criarGatilho();
  Logger.log('✅ Setup concluído. Agora: Implantar > Nova implantação > App da Web.');
}

function criarGatilho() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'rotinaDiaria')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('rotinaDiaria').timeBased().everyDays(1).atHour(9).create();
}

// ============================== WEB APP ==============================

/** O app agora é um PWA no GitHub Pages; este endereço serve a API (doPost em Api.gs). */
function doGet(e) {
  if (e && e.parameter && e.parameter.q) {
    let out;
    try { out = { ok: true, r: rotear_(JSON.parse(e.parameter.q)) }; }
    catch (err) { out = { ok: false, erro: String((err && err.message) || err).replace(/^Error:\s*/, '') }; }
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.ping !== undefined) {
    return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'volei' })).setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutput('<div style="font-family:system-ui;padding:40px 24px;text-align:center">' +
    '<div style="font-size:48px">🏐</div><h2>Vôlei – Cobrança</h2><p>O app fica em:</p>' +
    '<p><a style="font-size:18px;font-weight:700" href="' + URL_PWA + '" target="_top">' + URL_PWA + '</a></p></div>')
    .setTitle('Vôlei – Cobrança').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ============================== HELPERS ==============================

function ss_() {
  if (SS_MEMO_) return SS_MEMO_;
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  SS_MEMO_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  return SS_MEMO_;
}

function tz_() { return Session.getScriptTimeZone() || 'America/Sao_Paulo'; }

function fmtData_(d, p) { return Utilities.formatDate(d, tz_(), p); }

function normaliza_(v, coluna) {
  if (v instanceof Date) return ['Ref', 'Desde', 'Ate'].indexOf(coluna) >= 0 ? fmtData_(v, 'yyyy-MM') : fmtData_(v, 'yyyy-MM-dd');
  return v;
}

// Memória por execução: cada aba é lida da planilha UMA vez por pedido (antes eram ~25 leituras).
let MEMO_ = {};
const ABAS_MEMO_ = {};
let SS_MEMO_ = null, CAB_OK_ = false;
function sujo_(nomeAba) { if (nomeAba) delete MEMO_['L:' + nomeAba]; else MEMO_ = {}; }

/** Pega a aba; cria (com cabeçalho) se ainda não existir. */
function aba_(nome) {
  if (ABAS_MEMO_[nome]) return ABAS_MEMO_[nome];
  const ss = ss_();
  let aba = ss.getSheetByName(nome);
  if (!aba && CABECALHOS[nome]) {
    aba = ss.insertSheet(nome);
    const cab = CABECALHOS[nome];
    aba.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#fff');
    aba.setFrozenRows(1);
    aba.getRange('A:Z').setNumberFormat('@');
  }
  if (aba) ABAS_MEMO_[nome] = aba;
  return aba;
}

/** Planilhas criadas antes de uma coluna nova ganham o cabeçalho que falta. */
function garantirCab_(aba, nomeAba) {
  const cab = CABECALHOS[nomeAba];
  const atual = aba.getRange(1, 1, 1, Math.max(aba.getLastColumn(), 1)).getValues()[0];
  if (cab.length > atual.filter(String).length) {
    aba.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#fff');
    aba.getRange(1, 1, aba.getMaxRows(), cab.length).setNumberFormat('@');
  }
}

/** Fixo naquele mês? (Ativo + período "fixo desde/até", meses no formato 2026-12) */
function fixoNoMes_(j, ref) {
  return j.Tipo === 'Fixo' && String(j.Ativo).toUpperCase() !== 'NAO' &&
    (!j.Desde || String(j.Desde) <= ref) && (!j.Ate || String(j.Ate) >= ref);
}

function ler_(nomeAba) {
  const k = 'L:' + nomeAba;
  if (!MEMO_[k]) {
    const aba = aba_(nomeAba);
    if (nomeAba === ABAS.JOG && !CAB_OK_) { garantirCab_(aba, nomeAba); CAB_OK_ = true; }
    const vals = aba.getDataRange().getValues();
    const cab = vals.shift();
    MEMO_[k] = vals
      .map((linha, i) => {
        const o = { _linha: i + 2 };
        cab.forEach((c, j) => (o[c] = normaliza_(linha[j], c)));
        return o;
      })
      .filter(o => o.ID !== '' && o.ID !== undefined);
  }
  return MEMO_[k].map(o => Object.assign({}, o)); // cópia: quem altera não suja a memória
}

function escreverLinha_(nomeAba, obj) {
  const aba = aba_(nomeAba);
  const cab = CABECALHOS[nomeAba];
  const linha = cab.map(c => (obj[c] === undefined ? '' : String(obj[c])));
  if (obj._linha) aba.getRange(obj._linha, 1, 1, cab.length).setValues([linha]);
  else aba.appendRow(linha);
  sujo_(nomeAba);
}

function apagarLinha_(nomeAba, id) {
  const item = ler_(nomeAba).find(o => String(o.ID) === String(id));
  if (item) { aba_(nomeAba).deleteRow(item._linha); sujo_(nomeAba); }
}

function novoId_() { return Utilities.getUuid().slice(0, 8); }

function num_(v) {
  if (typeof v === 'number') return v;
  return Number(String(v || '0').replace(/[^\d,.-]/g, '').replace(/\.(?=\d{3})/g, '').replace(',', '.')) || 0;
}

function brl_(v) { return 'R$ ' + num_(v).toFixed(2).replace('.', ','); }

function getConfig() {
  if (MEMO_.cfg) return Object.assign({}, MEMO_.cfg);
  const cfg = {};
  CONFIG_PADRAO.forEach(([k, v]) => (cfg[k] = v));
  const aba = ss_().getSheetByName(ABAS.CONFIG);
  aba.getDataRange().getValues().slice(1).forEach(([k, v]) => { if (k) cfg[k] = v; });
  cfg.valorQuadra = num_(cfg.valorQuadra);
  cfg.diaVencimento = parseInt(cfg.diaVencimento, 10) || 12;
  cfg.diasAntes = parseInt(cfg.diasAntes, 10) || 3;
  cfg.valorAvulsoPadrao = num_(cfg.valorAvulsoPadrao);
  cfg.arredondar = String(cfg.arredondar).toUpperCase().startsWith('S');
  MEMO_.cfg = cfg;
  return Object.assign({}, cfg);
}

function salvarConfig(novo) {
  delete MEMO_.cfg;
  const aba = ss_().getSheetByName(ABAS.CONFIG);
  const vals = aba.getDataRange().getValues();
  Object.keys(novo).forEach(k => {
    const i = vals.findIndex(l => l[0] === k);
    if (i > 0) aba.getRange(i + 1, 2).setValue(String(novo[k]));
    else aba.appendRow([k, String(novo[k]), '']);
  });
  return getConfig();
}

/*
 * REGRA (pós-pago): a quadra de um mês é paga no dia do vencimento do MÊS SEGUINTE.
 *   Novembro vence 12/12 · Dezembro vence 12/01 · ...
 * Os avulsos contam no mês em que jogaram.
 */

/** Mês "aberto" (a próxima mensalidade a vencer): até o dia 12 é o mês anterior, depois o mês atual. */
function refAtual_() {
  const cfg = getConfig();
  const hoje = new Date();
  const d = new Date(hoje.getFullYear(), hoje.getMonth() - (hoje.getDate() <= cfg.diaVencimento ? 1 : 0), 1);
  return fmtData_(d, 'yyyy-MM');
}

/** Data de vencimento da mensalidade/quadra do mês (dia X do mês seguinte). */
function vencimentoData_(ref, cfg) {
  const [a, m] = ref.split('-').map(Number);
  return new Date(a, m, (cfg || getConfig()).diaVencimento); // m (1-12) como índice = mês seguinte
}

function nomeMes_(ref) {
  const [a, m] = ref.split('-').map(Number);
  const meses = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
  return meses[m - 1] + '/' + a;
}

function vencimentoTexto_(ref, cfg) {
  return fmtData_(vencimentoData_(ref, cfg), 'dd/MM/yyyy');
}

// ============================== CÁLCULO ==============================

function calcular_(ref) {
  const cfg = getConfig();
  const fixos = ler_(ABAS.JOG).filter(j => fixoNoMes_(j, ref));
  const avulsos = ler_(ABAS.AVU).filter(a => a.Ref === ref);
  const totalAvulsos = avulsos.reduce((s, a) => s + num_(a.Valor), 0);
  const restante = Math.max(0, cfg.valorQuadra - totalAvulsos);
  let porFixo = fixos.length ? restante / fixos.length : 0;
  porFixo = cfg.arredondar ? Math.ceil(porFixo) : Math.round(porFixo * 100) / 100;
  const sobra = Math.max(0, porFixo * fixos.length + totalAvulsos - cfg.valorQuadra);
  return { cfg, fixos, avulsos, totalAvulsos, restante, porFixo, sobra };
}

// ============================== API (chamada pelo app) ==============================

function getPainel(ref) {
  ref = ref || refAtual_();
  const c = calcular_(ref);
  const cobrancas = ler_(ABAS.COB).filter(x => x.Ref === ref);
  const pagos = cobrancas.filter(x => x.Status === 'Pago');
  return JSON.parse(JSON.stringify({
    ref,
    nomeMes: nomeMes_(ref),
    vencimento: vencimentoTexto_(ref, c.cfg),
    cfg: c.cfg,
    jogadores: ler_(ABAS.JOG),
    avulsos: c.avulsos,
    cobrancas,
    gerada: cobrancas.length > 0,
    totalAvulsos: c.totalAvulsos,
    porFixo: c.porFixo,
    restante: c.restante,
    sobra: c.sobra,
    qtdFixos: c.fixos.length,
    fixosIds: c.fixos.map(f => f.ID),
    recebido: pagos.reduce((s, x) => s + num_(x.Valor), 0) +
              c.avulsos.filter(a => a.Pago === 'SIM').reduce((s, a) => s + num_(a.Valor), 0),
    mensagemGrupo: montarMensagem_(ref),
    mensagemPendentes: montarMensagemPendentes_(ref),
    convites: ler_(ABAS.CONV).filter(x => String(x.Data) >= fmtData_(new Date(Date.now() - 14 * 864e5), 'yyyy-MM-dd'))
      .map(x => { delete x.Token; return x; }),
    lista: resumoLista_(proximoJogo_()),
    quadra: pagamentoQuadra_(ref),
    quadraInicio: inicioPagamentoQuadra_(ref),
    hoje: fmtData_(new Date(), 'yyyy-MM-dd')
  }));
}

function salvarJogador(j) {
  const existente = j.ID ? ler_(ABAS.JOG).find(x => x.ID === j.ID) : null;
  escreverLinha_(ABAS.JOG, {
    _linha: existente ? existente._linha : null,
    ID: j.ID || novoId_(),
    Nome: j.Nome.trim(),
    Telefone: telBR_(j.Telefone),
    Tipo: j.Tipo || 'Fixo',
    Ativo: j.Ativo || 'SIM',
    Desde: /^\d{4}-\d{2}$/.test(j.Desde || '') ? j.Desde : '',
    Ate: /^\d{4}-\d{2}$/.test(j.Ate || '') ? j.Ate : ''
  });
  return getPainel(j.ref);
}

/** Telefone só com DDD + número (sem 55, sem 0 da operadora). */
function telBR_(t) {
  let d = String(t || '').replace(/\D/g, '');
  if (d.length >= 12 && d.startsWith('55')) d = d.slice(2);
  if (d.length === 11 && d.startsWith('0')) d = d.slice(1);
  return d;
}

/** Importação em lote (contatos do celular). Ignora quem já está cadastrado (mesmo telefone ou nome). */
function salvarJogadores(lista, ref) {
  const atuais = ler_(ABAS.JOG);
  const tels = new Set(atuais.map(j => telBR_(j.Telefone)).filter(Boolean));
  const nomes = new Set(atuais.map(j => String(j.Nome).trim().toLowerCase()));
  const linhas = [];
  (lista || []).forEach(j => {
    const nome = String(j.Nome || '').trim(), tel = telBR_(j.Telefone);
    if (!nome || nomes.has(nome.toLowerCase()) || (tel && tels.has(tel))) return;
    nomes.add(nome.toLowerCase()); if (tel) tels.add(tel);
    linhas.push([novoId_(), nome, tel, j.Tipo === 'Avulso' ? 'Avulso' : 'Fixo', 'SIM', '', '']);
  });
  if (linhas.length) {
    const aba = ss_().getSheetByName(ABAS.JOG);
    aba.getRange(aba.getLastRow() + 1, 1, linhas.length, 7).setNumberFormat('@').setValues(linhas);
    sujo_(ABAS.JOG);
  }
  const painel = getPainel(ref);
  painel.importados = linhas.length;
  return painel;
}

function removerJogador(id, ref) { apagarLinha_(ABAS.JOG, id); return getPainel(ref); }

function lancarAvulso(a) {
  escreverLinha_(ABAS.AVU, {
    ID: novoId_(),
    Data: a.Data || fmtData_(new Date(), 'yyyy-MM-dd'),
    Ref: a.Ref || refAtual_(),
    Nome: a.Nome.trim(),
    Telefone: String(a.Telefone || '').replace(/\D/g, ''),
    Valor: num_(a.Valor),
    Pago: a.Pago || 'NAO'
  });
  if (ler_(ABAS.COB).some(x => x.Ref === (a.Ref || refAtual_()))) gerarCobranca(a.Ref);
  return getPainel(a.Ref);
}

/** Lança vários avulsos de uma vez (mesma data, valor e situação). */
function lancarAvulsos(lista, ref) {
  ref = ref || refAtual_();
  const linhas = (lista || []).filter(a => a && String(a.Nome || '').trim()).map(a => [
    novoId_(), a.Data || fmtData_(new Date(), 'yyyy-MM-dd'), ref, String(a.Nome).trim(),
    telBR_(a.Telefone), String(num_(a.Valor)), a.Pago === 'SIM' ? 'SIM' : 'NAO'
  ]);
  if (linhas.length) {
    const aba = ss_().getSheetByName(ABAS.AVU);
    aba.getRange(aba.getLastRow() + 1, 1, linhas.length, 7).setNumberFormat('@').setValues(linhas);
    sujo_(ABAS.AVU);
    if (ler_(ABAS.COB).some(x => x.Ref === ref)) gerarCobranca(ref);
  }
  return getPainel(ref);
}

function alternarAvulsoPago(id, ref) {
  const a = ler_(ABAS.AVU).find(x => x.ID === id);
  if (a) { a.Pago = a.Pago === 'SIM' ? 'NAO' : 'SIM'; escreverLinha_(ABAS.AVU, a); }
  return getPainel(ref);
}

function removerAvulso(id, ref) {
  apagarLinha_(ABAS.AVU, id);
  if (ler_(ABAS.COB).some(x => x.Ref === ref)) gerarCobranca(ref);
  return getPainel(ref);
}

/** Cria/atualiza as cobranças do mês para todos os fixos ativos (não mexe em quem já pagou). */
function gerarCobranca(ref) {
  ref = ref || refAtual_();
  const c = calcular_(ref);
  const existentes = ler_(ABAS.COB).filter(x => x.Ref === ref);
  c.fixos.forEach(f => {
    const cob = existentes.find(x => x.JogadorID === f.ID);
    if (!cob) {
      escreverLinha_(ABAS.COB, { ID: novoId_(), Ref: ref, JogadorID: f.ID, Nome: f.Nome, Telefone: f.Telefone, Valor: c.porFixo, Status: 'Pendente', PagoEm: '' });
    } else if (cob.Status !== 'Pago') {
      cob.Valor = c.porFixo; cob.Nome = f.Nome; cob.Telefone = f.Telefone;
      escreverLinha_(ABAS.COB, cob);
    }
  });
  return getPainel(ref);
}

function alternarPago(idCobranca, ref) {
  const cob = ler_(ABAS.COB).find(x => x.ID === idCobranca);
  if (cob) {
    const pago = cob.Status !== 'Pago';
    cob.Status = pago ? 'Pago' : 'Pendente';
    cob.PagoEm = pago ? fmtData_(new Date(), 'yyyy-MM-dd') : '';
    escreverLinha_(ABAS.COB, cob);
  }
  return getPainel(ref);
}

/** Marca/desmarca pagamento de um fixo; se a cobrança do mês ainda não existe, gera antes. */
function alternarPagoJogador(jogadorId, ref) {
  ref = ref || refAtual_();
  let cob = ler_(ABAS.COB).find(x => x.Ref === ref && x.JogadorID === jogadorId);
  if (!cob) { gerarCobranca(ref); cob = ler_(ABAS.COB).find(x => x.Ref === ref && x.JogadorID === jogadorId); }
  if (!cob) throw new Error('Jogador não é fixo ativo');
  return alternarPago(cob.ID, ref);
}

// ============================== MENSAGENS ==============================

function montarMensagem_(ref) {
  const c = calcular_(ref);
  const cobrancas = ler_(ABAS.COB).filter(x => x.Ref === ref);
  const lista = cobrancas.length
    ? cobrancas.map(x => (x.Status === 'Pago' ? '✅ ' : '⏳ ') + x.Nome)
    : c.fixos.map(f => '⏳ ' + f.Nome);

  const linhas = [
    `🏐 *${c.cfg.nomeGrupo} – Mensalidade ${nomeMes_(ref)}*`,
    '',
    `🏟️ Quadra: ${brl_(c.cfg.valorQuadra)}`,
    `🙋 Avulsos no mês: ${brl_(c.totalAvulsos)} (${c.avulsos.length})`,
    `➗ A dividir: ${brl_(c.restante)} ÷ ${c.fixos.length} fixos = ${brl_(c.fixos.length ? c.restante / c.fixos.length : 0)}`,
    '',
    `💰 *Valor por pessoa: ${brl_(c.porFixo)}*` + (c.cfg.arredondar && c.fixos.length && c.porFixo * c.fixos.length !== c.restante ? ' (arredondado)' : ''),
    `📅 Vencimento: *${vencimentoTexto_(ref, c.cfg)}*`
  ];
  if (c.cfg.chavePix) linhas.push(`🔑 PIX: ${c.cfg.chavePix}`);
  linhas.push('', '*Status:*', ...lista, '', 'Mandem o comprovante aqui no grupo 🙏');
  return linhas.join('\n');
}

/** Lembrete para o grupo listando só quem ainda não pagou. */
function montarMensagemPendentes_(ref) {
  const c = calcular_(ref);
  const cobrancas = ler_(ABAS.COB).filter(x => x.Ref === ref);
  const pagos = new Set(cobrancas.filter(x => x.Status === 'Pago').map(x => x.JogadorID));
  const pend = c.fixos.filter(f => !pagos.has(f.ID));
  const avPend = c.avulsos.filter(a => a.Pago !== 'SIM');
  if (!pend.length && !avPend.length) return '';
  const valor = id => { const x = cobrancas.find(k => k.JogadorID === id); return brl_(x ? x.Valor : c.porFixo); };
  const linhas = [
    `🏐 *${c.cfg.nomeGrupo} – Lembrete ${nomeMes_(ref)}*`,
    '',
    `Ainda falta acertar (vence *${vencimentoTexto_(ref, c.cfg)}*):`,
    ...pend.map(f => `⏳ ${f.Nome} – ${valor(f.ID)}`),
    ...avPend.map(a => `⏳ ${a.Nome} (avulso) – ${brl_(a.Valor)}`)
  ];
  if (c.cfg.chavePix) linhas.push('', `🔑 PIX: ${c.cfg.chavePix}`);
  linhas.push('', 'Mandem o comprovante aqui 🙏');
  return linhas.join('\n');
}

function mensagemIndividual(idCobranca) {
  const cob = ler_(ABAS.COB).find(x => x.ID === idCobranca);
  const cfg = getConfig();
  const txt = [
    `Fala, ${String(cob.Nome).split(' ')[0]}! 🏐`,
    `Lembrete da mensalidade do vôlei de ${nomeMes_(cob.Ref)}: *${brl_(cob.Valor)}*`,
    `Vencimento: ${vencimentoTexto_(cob.Ref, cfg)}`,
    cfg.chavePix ? `PIX: ${cfg.chavePix}` : '',
    'Valeu! 🙌'
  ].filter(Boolean).join('\n');
  return { telefone: cob.Telefone, texto: txt };
}

// ============================== ROTINA DIÁRIA (gatilho 9h) ==============================

function rotinaDiaria() {
  const cfg = getConfig();
  const hoje = new Date();
  const dia = hoje.getDate();
  // mês cuja mensalidade vence neste mês (pós-pago): o mês anterior
  const ref = fmtData_(new Date(hoje.getFullYear(), hoje.getMonth() - 1, 1), 'yyyy-MM');
  const email = cfg.emailLembrete || Session.getEffectiveUser().getEmail();
  const urlApp = URL_PWA;

  // 0) dia de mandar a lista do jogo no grupo
  if (DIAS_[hoje.getDay()] === String(cfg.diaEnvioLista || '')) {
    const dj = proximoJogo_(), msgL = mensagemLista_(dj);
    MailApp.sendEmail({
      to: email,
      subject: `🏐 Lista do jogo – ${dataCurta_(dj)}`,
      htmlBody: `<p>Toque para mandar a lista de presença no grupo:</p>` +
        `<p><a href="https://wa.me/?text=${encodeURIComponent(msgL)}" style="background:#25D366;color:#fff;padding:12px 18px;border-radius:8px;text-decoration:none;font-weight:bold">📲 Enviar no grupo</a></p>` +
        `<pre style="background:#f1f5f9;padding:12px;border-radius:8px;white-space:pre-wrap">${msgL}</pre>`
    });
  }

  // 1) 3 dias antes: gera a cobrança e te avisa com a mensagem pronta
  if (dia === cfg.diaVencimento - cfg.diasAntes) {
    gerarCobranca(ref);
    const msg = montarMensagem_(ref);
    MailApp.sendEmail({
      to: email,
      subject: `🏐 Cobrança do vôlei pronta – ${nomeMes_(ref)}`,
      htmlBody:
        `<p>A cobrança de <b>${nomeMes_(ref)}</b> foi gerada. Toque no botão para mandar no grupo:</p>` +
        `<p><a href="https://wa.me/?text=${encodeURIComponent(msg)}" style="background:#25D366;color:#fff;padding:12px 18px;border-radius:8px;text-decoration:none;font-weight:bold">📲 Enviar no WhatsApp</a></p>` +
        `<pre style="background:#f1f5f9;padding:12px;border-radius:8px;white-space:pre-wrap">${msg}</pre>` +
        (urlApp ? `<p><a href="${urlApp}">Abrir o app</a></p>` : '')
    });
  }

  // 1b) vencimento chegou e o pagamento da quadra não foi registrado
  if (dia >= cfg.diaVencimento && (dia - cfg.diaVencimento) % 2 === 0 && !pagamentoQuadra_(ref).pago) {
    MailApp.sendEmail({ to: email, subject: `🏟️ Quadra de ${nomeMes_(ref)}: pagamento não registrado`,
      htmlBody: `<p>O vencimento da quadra (${brl_(cfg.valorQuadra)}) foi dia ${cfg.diaVencimento} e o pagamento ainda não está registrado no app.</p><p><a href="${urlApp}">Abrir o app e registrar</a></p>` });
  }

  // 2) No vencimento e a cada 2 dias depois: lista quem ainda não pagou
  const atraso = dia - cfg.diaVencimento;
  if (atraso >= 0 && atraso % 2 === 0) {
    const pend = ler_(ABAS.COB).filter(x => x.Ref === ref && x.Status !== 'Pago');
    const avPend = ler_(ABAS.AVU).filter(a => a.Ref === ref && a.Pago !== 'SIM');
    if (!pend.length && !avPend.length) return;
    const itens = pend.map(p => {
      const m = mensagemIndividual(p.ID);
      const link = p.Telefone ? `https://wa.me/55${p.Telefone}?text=${encodeURIComponent(m.texto)}` : '';
      return `<li>${p.Nome} – ${brl_(p.Valor)} ${link ? `<a href="${link}">cobrar no WhatsApp</a>` : ''}</li>`;
    }).concat(avPend.map(a => `<li>${a.Nome} (avulso ${a.Data}) – ${brl_(a.Valor)}</li>`));
    MailApp.sendEmail({
      to: email,
      subject: `⏳ Vôlei: ${pend.length + avPend.length} pagamento(s) pendente(s) – ${nomeMes_(ref)}`,
      htmlBody: `<p>Ainda não pagaram:</p><ul>${itens.join('')}</ul>` + (urlApp ? `<p><a href="${urlApp}">Abrir o app e dar baixa</a></p>` : '')
    });
  }
}

// ============================== CONVITES ==============================

const URL_CONFIRMAR = URL_PWA + 'confirmar.html?c=';

/** Mês de cobrança de um jogo: o próprio mês do jogo. */
function refDaData_(dataIso) {
  return String(dataIso).slice(0, 7);
}

/** Cria o convite e devolve o link de confirmação (vai no texto do WhatsApp). */
function criarConvite(c, ref) {
  const cfg = getConfig();
  const data = /^\d{4}-\d{2}-\d{2}$/.test(c.Data || '') ? c.Data : fmtData_(new Date(), 'yyyy-MM-dd');
  const token = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  escreverLinha_(ABAS.CONV, {
    ID: novoId_(), Token: token, JogadorID: c.JogadorID || '', Nome: String(c.Nome || '').trim(),
    Telefone: telBR_(c.Telefone), Data: data, Ref: refDaData_(data), Valor: num_(c.Valor || cfg.valorAvulsoPadrao),
    Status: 'Enviado', RespondidoEm: '', AvulsoID: ''
  });
  const painel = getPainel(ref);
  painel.linkConfirmar = URL_CONFIRMAR + token;
  return painel;
}

function removerConvite(id, ref) { apagarLinha_(ABAS.CONV, id); return getPainel(ref); }

/** Público (página de confirmação): dados do convite pelo token. */
function verConvite_(token) {
  const cv = ler_(ABAS.CONV).find(x => x.Token && x.Token === String(token || ''));
  if (!cv) throw new Error('Convite não encontrado.');
  const cfg = getConfig();
  return { nome: cv.Nome, data: cv.Data, status: cv.Status, local: cfg.local, horario: cfg.horario,
    valor: num_(cv.Valor), pix: cfg.chavePix, grupo: cfg.nomeGrupo };
}

/** Público: a pessoa confirma ou recusa. Confirmou → lança o avulso; desistiu → tira. */
function responderConvite_(token, vai) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cv = ler_(ABAS.CONV).find(x => x.Token && x.Token === String(token || ''));
    if (!cv) throw new Error('Convite não encontrado.');
    const novo = vai ? 'Confirmado' : 'Recusado';
    if (cv.Status !== novo) {
      if (vai && !cv.AvulsoID) {
        cv.AvulsoID = novoId_();
        escreverLinha_(ABAS.AVU, { ID: cv.AvulsoID, Data: cv.Data, Ref: cv.Ref, Nome: cv.Nome, Telefone: cv.Telefone, Valor: num_(cv.Valor), Pago: 'NAO' });
      } else if (!vai && cv.AvulsoID) {
        apagarLinha_(ABAS.AVU, cv.AvulsoID); cv.AvulsoID = '';
      }
      cv.Status = novo; cv.RespondidoEm = fmtData_(new Date(), 'yyyy-MM-dd HH:mm');
      escreverLinha_(ABAS.CONV, cv);
      if (ler_(ABAS.COB).some(x => x.Ref === cv.Ref)) gerarCobranca(cv.Ref);
      try {
        const cfg = getConfig();
        MailApp.sendEmail(cfg.emailLembrete || Session.getEffectiveUser().getEmail(),
          (vai ? '✅ ' : '❌ ') + cv.Nome + (vai ? ' confirmou' : ' não vai') + ' – vôlei ' + cv.Data.split('-').reverse().join('/'),
          cv.Nome + (vai ? ' confirmou presença. Já entrou como avulso no app.' : ' respondeu que não vai.') + '\n\n' + URL_PWA);
      } catch (e) { }
    }
    return verConvite_(token);
  } finally { lock.releaseLock(); }
}

// ============================== LISTA DO JOGO (Vou / Não vou) ==============================

const DIAS_ = ['Domingo', 'Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado'];

/** Próximo dia de jogo (hoje, se hoje é dia de jogo). */
function proximoJogo_() {
  const alvo = Math.max(0, DIAS_.indexOf(getConfig().diaJogo || 'Domingo'));
  const d = new Date(); d.setDate(d.getDate() + ((alvo - d.getDay() + 7) % 7));
  return fmtData_(d, 'yyyy-MM-dd');
}

function chaveLista_(data) {
  const props = PropertiesService.getScriptProperties();
  let seg = props.getProperty('SEGREDO_LISTA');
  if (!seg) { seg = Utilities.getUuid(); props.setProperty('SEGREDO_LISTA', seg); }
  return hash_(seg + '|' + data).slice(0, 12);
}

function linkLista_(data) { return URL_PWA + 'lista.html?d=' + data + '&k=' + chaveLista_(data); }

function validaLista_(data, k) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(data || '')) || String(k || '') !== chaveLista_(data)) throw new Error('Link da lista inválido.');
}

function dataCurta_(data) {
  const [a, m, d] = String(data).split('-').map(Number);
  return DIAS_[new Date(a, m - 1, d).getDay()] + ' – ' + String(d).padStart(2, '0') + '/' + String(m).padStart(2, '0');
}

function mensagemLista_(data, r) {
  const cfg = getConfig();
  r = r || resumoLista_(data);
  const nomes = a => a.map(x => x.nome + (x.tipo === 'Avulso' ? ' (avulso)' : '')).join(', ');
  const linhas = [
    `🏐 *${cfg.nomeGrupo || 'Vôlei'} ${dataCurta_(data)}*`,
    `⏰ ${cfg.horario}`,
    `📍 ${cfg.local}`,
    `💰 Avulso: ${brl_(cfg.valorAvulsoPadrao)}` + (cfg.chavePix ? ` · PIX ${cfg.chavePix}` : ''),
    '',
    'Quem vai? Responde aqui 👇',
    linkLista_(data),
    ''
  ];
  if (r.vao.length || r.naoVao.length) {
    linhas.push(`✅ *Vão (${r.vao.length}):* ${nomes(r.vao) || '–'}`);
    linhas.push(`❌ *Não vão (${r.naoVao.length}):* ${nomes(r.naoVao) || '–'}`);
    if (r.pendentes.length) linhas.push(`⏳ *Falta responder (${r.pendentes.length}):* ${nomes(r.pendentes)}`);
  } else {
    linhas.push('✅ Vou   ❌ Não vou');
  }
  return linhas.join('\n');
}

/** Aba Lista (com login): tudo do dia escolhido no calendário. */
function getLista(data) {
  data = /^\d{4}-\d{2}-\d{2}$/.test(String(data || '')) ? data : proximoJogo_();
  const r = resumoLista_(data);
  const nome = x => String(x).trim().toLowerCase();
  r.avulsos = ler_(ABAS.AVU).filter(a => a.Data === data).map(a => ({ id: a.ID, nome: a.Nome, valor: num_(a.Valor), pago: a.Pago === 'SIM', ref: a.Ref }));
  r.convites = ler_(ABAS.CONV).filter(c => c.Data === data).map(c => ({ nome: c.Nome, status: c.Status }));
  r.diasComResposta = Array.from(new Set(ler_(ABAS.PRES).map(x => x.Data).concat(ler_(ABAS.AVU).map(a => a.Data))));
  r.diaJogo = getConfig().diaJogo || 'Domingo';
  r.refCobranca = refDaData_(data);
  r.nomeRef = nomeMes_(r.refCobranca);
  r.avulsosSemResposta = r.avulsos.filter(a => !r.vao.some(v => nome(v.nome) === nome(a.nome))).map(a => a.nome);
  return JSON.parse(JSON.stringify(r));
}

function resumoLista_(data) {
  const resp = ler_(ABAS.PRES).filter(x => x.Data === data);
  const ref = refDaData_(data);
  const responderam = new Set(resp.map(x => x.JogadorID));
  const r = {
    data: data, titulo: dataCurta_(data), link: linkLista_(data),
    vao: resp.filter(x => x.Vai === 'SIM').map(x => ({ nome: x.Nome, tipo: x.Tipo })),
    naoVao: resp.filter(x => x.Vai !== 'SIM').map(x => ({ nome: x.Nome, tipo: x.Tipo })),
    // fixos daquele mês que ainda não responderam
    pendentes: ler_(ABAS.JOG).filter(j => fixoNoMes_(j, ref) && !responderam.has(j.ID))
      .map(j => ({ nome: j.Nome, tipo: 'Fixo' })).sort((a, b) => a.nome.localeCompare(b.nome))
  };
  r.mensagem = mensagemLista_(data, r);
  return r;
}

/** Público (página da lista): jogo, quem pode responder e quem já respondeu. Sem telefones. */
function verLista_(data, k) {
  validaLista_(data, k);
  const cfg = getConfig(), ref = refDaData_(data);
  const jogs = ler_(ABAS.JOG).filter(j => String(j.Ativo).toUpperCase() !== 'NAO')
    .map(j => ({ id: j.ID, nome: j.Nome, tipo: fixoNoMes_(j, ref) ? 'Fixo' : 'Avulso' }))
    .sort((a, b) => (a.tipo === 'Fixo' ? 0 : 1) - (b.tipo === 'Fixo' ? 0 : 1) || a.nome.localeCompare(b.nome));
  const r = resumoLista_(data);
  return { data: data, titulo: r.titulo, local: cfg.local, horario: cfg.horario, valor: cfg.valorAvulsoPadrao,
    pix: cfg.chavePix, grupo: cfg.nomeGrupo, jogadores: jogs, vao: r.vao, naoVao: r.naoVao, pendentes: r.pendentes };
}

/** Público: responde Vou/Não vou. Avulso (ou nome novo) que vai → entra como avulso do dia. */
function responderLista_(data, k, jogadorId, nome, vai) {
  validaLista_(data, k);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ref = refDaData_(data);
    let j = jogadorId ? ler_(ABAS.JOG).find(x => x.ID === jogadorId) : null;
    nome = String(nome || '').trim().slice(0, 60);
    if (!j && nome) j = ler_(ABAS.JOG).find(x => String(x.Nome).trim().toLowerCase() === nome.toLowerCase());
    if (!j) {
      if (!nome) throw new Error('Escolha seu nome.');
      j = { ID: novoId_(), Nome: nome, Telefone: '', Tipo: 'Avulso', Ativo: 'SIM', Desde: '', Ate: '' };
      escreverLinha_(ABAS.JOG, j);
    }
    const fixo = fixoNoMes_(j, ref);
    let p = ler_(ABAS.PRES).find(x => x.Data === data && x.JogadorID === j.ID);
    if (!p) p = { ID: novoId_(), Data: data, JogadorID: j.ID, Nome: j.Nome, Tipo: fixo ? 'Fixo' : 'Avulso', Vai: '', Em: '', AvulsoID: '' };
    p.Vai = vai ? 'SIM' : 'NAO';
    p.Em = fmtData_(new Date(), 'yyyy-MM-dd HH:mm');
    let mudouAvulso = false;
    if (!fixo && vai && !p.AvulsoID) {
      // já lançado por convite confirmado para o mesmo dia? então não duplica
      const ja = ler_(ABAS.AVU).find(a => a.Data === data && String(a.Nome).trim().toLowerCase() === String(j.Nome).trim().toLowerCase());
      if (ja) p.AvulsoID = ja.ID;
      else {
        p.AvulsoID = novoId_(); mudouAvulso = true;
        escreverLinha_(ABAS.AVU, { ID: p.AvulsoID, Data: data, Ref: ref, Nome: j.Nome, Telefone: j.Telefone || '', Valor: getConfig().valorAvulsoPadrao, Pago: 'NAO' });
      }
    } else if (!vai && p.AvulsoID) {
      apagarLinha_(ABAS.AVU, p.AvulsoID); p.AvulsoID = ''; mudouAvulso = true;
    }
    escreverLinha_(ABAS.PRES, p);
    if (mudouAvulso && ler_(ABAS.COB).some(x => x.Ref === ref)) gerarCobranca(ref);
    const out = verLista_(data, k);
    out.eu = j.ID;
    return out;
  } finally { lock.releaseLock(); }
}

// ============================== PAGAMENTO DA QUADRA ==============================

function pagamentoQuadra_(ref) {
  const q = ler_(ABAS.QUADRA).find(x => x.Ref === ref);
  return q ? { pago: true, valor: num_(q.Valor), pagoEm: q.PagoEm, comprovante: q.Comprovante, obs: q.Obs } : { pago: false };
}

function pastaComprovantes_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PASTA_COMPROVANTES');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  const pasta = DriveApp.createFolder('Vôlei – Comprovantes da quadra');
  props.setProperty('PASTA_COMPROVANTES', pasta.getId());
  return pasta;
}

// Quantos dias antes do vencimento um pagamento da quadra já conta para aquele mês.
// Ex.: Dezembro vence 12/01 → a quadra de Dez/2026 só aceita pagamento a partir de 28/12/2026.
const DIAS_ANTECIPA_QUADRA = 15;

/** Primeiro dia (yyyy-MM-dd) em que um pagamento pode ser da quadra daquele mês. */
function inicioPagamentoQuadra_(ref) {
  const [a, m] = ref.split('-').map(Number);
  return fmtData_(new Date(a, m, getConfig().diaVencimento - DIAS_ANTECIPA_QUADRA), 'yyyy-MM-dd');
}

/** De qual mês é a quadra paga nesse dia (o mês cuja janela de pagamento contém a data). */
function refDoPagamentoQuadra_(dataIso) {
  const [a, m] = dataIso.split('-').map(Number);
  const ref = k => fmtData_(new Date(a, m - 1 + k, 1), 'yyyy-MM');
  for (let k = 1; k >= -2; k--) if (dataIso >= inicioPagamentoQuadra_(ref(k))) return ref(k);
  return ref(-3);
}

function dataBR_(iso) { return String(iso).split('-').reverse().join('/'); }

/** Registra (ou corrige) o pagamento da quadra do mês, com comprovante opcional (foto/PDF em base64). */
function registrarPagamentoQuadra(p, ref) {
  ref = (p && p.Ref) || ref || refAtual_();
  const hoje = fmtData_(new Date(), 'yyyy-MM-dd');
  const pagoEm = /^\d{4}-\d{2}-\d{2}$/.test(p.PagoEm || '') ? p.PagoEm : hoje;
  if (pagoEm > hoje) throw new Error('A data do pagamento (' + dataBR_(pagoEm) + ') ainda não chegou.');
  const inicio = inicioPagamentoQuadra_(ref);
  if (pagoEm < inicio) {
    throw new Error('A quadra de ' + nomeMes_(ref) + ' vence em ' + vencimentoTexto_(ref, getConfig()) +
      ' e só aceita pagamento a partir de ' + dataBR_(inicio) + '. Um pagamento de ' + dataBR_(pagoEm) +
      ' é da quadra de ' + nomeMes_(refDoPagamentoQuadra_(pagoEm)) + '.');
  }
  const atual = ler_(ABAS.QUADRA).find(x => x.Ref === ref);
  // ao corrigir/mover, o app manda o link do comprovante que já estava no Drive
  let link = (atual && atual.Comprovante) || (/^https:\/\/drive\.google\.com\//.test(String(p.ComprovanteUrl || '')) ? p.ComprovanteUrl : '');
  if (p.arquivo && p.arquivo.base64) {
    const tipo = String(p.arquivo.tipo || 'image/jpeg');
    const ext = tipo.indexOf('pdf') >= 0 ? 'pdf' : 'jpg';
    const blob = Utilities.newBlob(Utilities.base64Decode(p.arquivo.base64), tipo, 'Quadra ' + nomeMes_(ref).replace('/', '-') + '.' + ext);
    link = pastaComprovantes_().createFile(blob).getUrl();
  }
  escreverLinha_(ABAS.QUADRA, {
    _linha: atual ? atual._linha : null, ID: atual ? atual.ID : novoId_(), Ref: ref,
    Valor: num_(p.Valor || getConfig().valorQuadra),
    PagoEm: pagoEm,
    Comprovante: link, Obs: String(p.Obs || '').slice(0, 200)
  });
  return getPainel(ref);
}

function removerPagamentoQuadra(ref) {
  const q = ler_(ABAS.QUADRA).find(x => x.Ref === ref);
  if (q) apagarLinha_(ABAS.QUADRA, q.ID);
  return getPainel(ref);
}

// ============================== MIGRAÇÃO: regra pós-pago (dez/2026) ==============================
/** Uma vez só: avulsos/convites passam a contar no mês do jogo; pagamentos da quadra no mês certo. */
function migrarPosPago_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('REGRA_POS_PAGO')) return;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (props.getProperty('REGRA_POS_PAGO')) return;
    const afetados = new Set();
    ler_(ABAS.AVU).forEach(a => {
      const novo = /^\d{4}-\d{2}-\d{2}$/.test(String(a.Data)) ? String(a.Data).slice(0, 7) : a.Ref;
      if (novo !== a.Ref) { afetados.add(a.Ref); afetados.add(novo); a.Ref = novo; escreverLinha_(ABAS.AVU, a); }
    });
    ler_(ABAS.CONV).forEach(c => {
      const novo = /^\d{4}-\d{2}-\d{2}$/.test(String(c.Data)) ? String(c.Data).slice(0, 7) : c.Ref;
      if (novo !== c.Ref) { c.Ref = novo; escreverLinha_(ABAS.CONV, c); }
    });
    ler_(ABAS.QUADRA).forEach(q => {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(q.PagoEm))) return;
      const novo = refDoPagamentoQuadra_(q.PagoEm);
      if (novo !== q.Ref && !ler_(ABAS.QUADRA).some(x => x.Ref === novo)) { q.Ref = novo; escreverLinha_(ABAS.QUADRA, q); }
    });
    const comCob = new Set(ler_(ABAS.COB).map(x => x.Ref));
    afetados.forEach(r => { if (r && comCob.has(r)) gerarCobranca(r); });
    props.setProperty('REGRA_POS_PAGO', fmtData_(new Date(), 'yyyy-MM-dd HH:mm'));
  } finally { lock.releaseLock(); }
}
