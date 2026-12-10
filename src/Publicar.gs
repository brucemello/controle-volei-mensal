/**
 * Publicar.gs — coloca a versão mais nova do código no link /exec, sem abrir o editor.
 * Usa a API do Apps Script com a conta dona (precisa da "API do Google Apps Script" ativada em
 * script.google.com/home/usersettings). Pelo app: Config › Publicar atualização do servidor.
 */

function publicarNovaVersao() {
  const msg = publicar_();
  Logger.log('✅ ' + msg);
  return msg;
}

/** Botão do app: só o dono da planilha pode publicar. */
function apiPublicar() {
  if (EMAIL_SESSAO_ !== dono_()) throw new Error('Só o dono da planilha pode publicar.');
  return publicar_();
}

function dono_() { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); }

function publicar_() {
  const id = ScriptApp.getScriptId(), tok = ScriptApp.getOAuthToken();
  const base = 'https://script.googleapis.com/v1/projects/' + id;
  const chamar = (metodo, caminho, corpo) => {
    const op = { method: metodo, headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true };
    if (corpo) { op.contentType = 'application/json'; op.payload = JSON.stringify(corpo); }
    const r = UrlFetchApp.fetch(base + caminho, op), txt = r.getContentText();
    if (r.getResponseCode() >= 300) {
      if (/User has not enabled/i.test(txt)) throw new Error('Ative a "API do Google Apps Script" em script.google.com/home/usersettings e tente de novo.');
      if (/has not been used|is disabled|SERVICE_DISABLED/i.test(txt)) {
        const link = (txt.match(/https:\/\/console\.developers\.google\.com\/apis\/api\/script\.googleapis\.com\/overview\?project=\d+/) || [''])[0];
        throw new Error('A API do Apps Script está desligada no projeto Google Cloud do script. ' + (link ? 'Ative em: ' + link : ''));
      }
      throw new Error('API do Apps Script ' + r.getResponseCode() + ': ' + txt.slice(0, 200));
    }
    return txt ? JSON.parse(txt) : {};
  };
  const deps = (chamar('get', '/deployments').deployments || []).filter(d =>
    d.deploymentConfig && d.deploymentConfig.versionNumber && (d.entryPoints || []).some(e => e.entryPointType === 'WEB_APP'));
  if (!deps.length) throw new Error('Não há implantação de App da Web. Crie uma em Implantar › Nova implantação.');
  const quando = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM HH:mm');
  const v = chamar('post', '/versions', { description: 'Publicado pelo app · ' + quando });
  deps.forEach(d => chamar('put', '/deployments/' + d.deploymentId, {
    deploymentConfig: { scriptId: id, versionNumber: v.versionNumber, manifestFileName: 'appsscript', description: 'v' + v.versionNumber + ' · ' + quando }
  }));
  return 'Versão ' + v.versionNumber + ' publicada (' + quando + ')';
}
