/**
 * Api.gs — servidor do app (PWA no GitHub Pages).
 * Implantação: Executar como = "Eu" | Quem pode acessar = "Qualquer pessoa"
 *
 * O app chama POST /exec com {acao, args, token}. Segurança:
 *   - login por código de 6 dígitos enviado ao e-mail (só e-mails da config "emailsAcesso" ou o dono)
 *   - sessão de 90 dias (no servidor fica só o hash do token)
 *   - só as funções da lista ACOES_ podem ser chamadas
 */

const URL_PWA = 'https://brucemello.github.io/controle-volei-mensal/';
const SESSAO_DIAS = 90;

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = { ok: true, r: rotear_(req) };
  } catch (err) {
    out = { ok: false, erro: String((err && err.message) || err).replace(/^Error:\s*/, '') };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function rotear_(req) {
  if (req.acao === 'ping') return { ok: true };
  if (req.acao === 'codigo') return enviarCodigo_(req.email);
  if (req.acao === 'entrar') return entrar_(req.email, req.codigo);
  // páginas de confirmação de convite (públicas, só com o token do convite)
  if (req.acao === 'verConvite') return verConvite_(req.token);
  if (req.acao === 'responderConvite') return responderConvite_(req.token, req.vai === true);
  if (req.acao === 'verLista') return verLista_(req.d, req.k);
  if (req.acao === 'responderLista') return responderLista_(req.d, req.k, req.id, req.nome, req.vai === true);
  migrarPosPago_(); // roda uma vez só (regra: mês X vence no dia 12 do mês seguinte)
  const ACOES_ = {
    getPainel: getPainel, getLista: getLista, registrarPagamentoQuadra: registrarPagamentoQuadra, removerPagamentoQuadra: removerPagamentoQuadra, salvarJogador: salvarJogador, salvarJogadores: salvarJogadores, removerJogador: removerJogador,
    lancarAvulso: lancarAvulso, lancarAvulsos: lancarAvulsos, criarConvite: criarConvite, removerConvite: removerConvite, alternarAvulsoPago: alternarAvulsoPago, removerAvulso: removerAvulso,
    gerarCobranca: gerarCobranca, alternarPago: alternarPago, alternarPagoJogador: alternarPagoJogador, mensagemIndividual: mensagemIndividual,
    salvarConfig: salvarConfig, sair: sair_
  };
  const fn = ACOES_[req.acao];
  if (!fn) throw new Error('Ação inválida');
  sessao_(req.token);
  return fn.apply(null, Array.isArray(req.args) ? req.args : []);
}

/* ------------------------------------------------------------------ helpers */

function hash_(t) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t))
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function emailsPermitidos_() {
  const lista = String(getConfig().emailsAcesso || '').toLowerCase().split(/[,;\s]+/).filter(Boolean);
  const dono = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (dono) lista.push(dono);
  return lista;
}

/* ------------------------------------------------------------------ login por código */

function enviarCodigo_(email) {
  email = String(email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  // resposta igual para e-mail permitido ou não (não revela quem tem acesso)
  if (emailsPermitidos_().indexOf(email) < 0) return { enviado: true };
  if (cache.get('lim:' + email)) throw new Error('Aguarde 1 minuto para pedir outro código.');
  const codigo = String(Math.floor(100000 + Math.random() * 900000));
  cache.put('cod:' + email, JSON.stringify({ h: hash_(codigo), t: 0 }), 600);
  cache.put('lim:' + email, '1', 60);
  MailApp.sendEmail({
    to: email,
    subject: '🏐 Código de acesso: ' + codigo,
    htmlBody: '<p>Seu código para entrar no app do vôlei:</p><p style="font-size:28px;font-weight:bold;letter-spacing:6px">' + codigo + '</p><p>Vale por 10 minutos.</p>'
  });
  return { enviado: true };
}

function entrar_(email, codigo) {
  email = String(email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  const salvo = JSON.parse(cache.get('cod:' + email) || 'null');
  if (!salvo) throw new Error('Código expirado. Peça outro.');
  if (salvo.h !== hash_(String(codigo || '').replace(/\D/g, ''))) {
    salvo.t++;
    if (salvo.t >= 5) cache.remove('cod:' + email);
    else cache.put('cod:' + email, JSON.stringify(salvo), 600);
    throw new Error('Código incorreto.');
  }
  cache.remove('cod:' + email);
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('S:' + hash_(token),
    JSON.stringify({ email: email, exp: Date.now() + SESSAO_DIAS * 864e5 }));
  return { token: token, email: email };
}

function sessao_(token) {
  if (!token) throw new Error('SESSAO_INVALIDA');
  const props = PropertiesService.getScriptProperties();
  const chave = 'S:' + hash_(token);
  const s = JSON.parse(props.getProperty(chave) || 'null');
  if (!s || s.exp < Date.now() || emailsPermitidos_().indexOf(s.email) < 0) {
    props.deleteProperty(chave);
    throw new Error('SESSAO_INVALIDA');
  }
  return s;
}

function sair_() { return true; }
