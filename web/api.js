/* api.js — liga a interface (Index.html) ao servidor Apps Script quando o app roda como PWA.
 * - imita google.script.run com fetch (as telas são as mesmas do Apps Script)
 * - login por código de 6 dígitos no e-mail; sessão guardada no aparelho
 * - service worker: funciona como app instalado e se atualiza sozinho
 */
(function () {
  'use strict';
  const LS = {
    get: k => { try { return localStorage.getItem(k); } catch (e) { return null; } },
    set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) { } },
    del: k => { try { localStorage.removeItem(k); } catch (e) { } }
  };
  const apiUrl = () => window.API_URL || LS.get('vo_api') || '';
  LS.del('vo_api'); // endereço antigo digitado à mão não vale mais
  const fila = [];
  let logando = false;

  async function post(body) {
    // pedidos pequenos: GET (?q=); grandes (comprovante): POST com texto puro (sem preflight)
    const txt = JSON.stringify(body);
    const r = txt.length > 1500
      ? await fetch(apiUrl(), { method: 'POST', body: txt, redirect: 'follow' })
      : await fetch(apiUrl() + '?q=' + encodeURIComponent(txt), { redirect: 'follow' });
    if (!r.ok) throw new Error('Servidor respondeu ' + r.status);
    return r.json();
  }

  function chamar(acao, args, ok, ko) {
    const token = LS.get('vo_token');
    if (!apiUrl() || !token) { fila.push([acao, args, ok, ko]); return mostrarLogin(); }
    post({ acao: acao, args: args, token: token }).then(res => {
      if (res.ok) return ok && ok(res.r);
      if (res.erro === 'SESSAO_INVALIDA') { LS.del('vo_token'); fila.push([acao, args, ok, ko]); return mostrarLogin('Sua sessão expirou. Entre de novo.'); }
      ko && ko(new Error(res.erro));
    }, () => ko && ko(new Error(navigator.onLine ? 'Sem resposta do servidor. Tente de novo.' : 'Sem internet.')));
  }

  function runner(ok, ko) {
    return new Proxy({}, {
      get: (t, nome) => {
        if (nome === 'withSuccessHandler') return f => runner(f, ko);
        if (nome === 'withFailureHandler') return f => runner(ok, f);
        return (...args) => chamar(nome, args, ok, ko);
      }
    });
  }
  window.google = { script: { run: runner(null, null) } };

  /* ------------------------------------------------------------- login */
  const CSS = `#login{position:fixed;inset:0;z-index:20;background:#0f172a;color:#e2e8f0;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:24px;font-family:-apple-system,system-ui,sans-serif;text-align:center}
#login .lgin{width:100%;max-width:320px;background:#1e293b;border:1px solid #334155;color:#e2e8f0;border-radius:12px;padding:14px;font-size:17px;margin:6px 0}
#login .lgbtn{width:100%;max-width:320px;border:0;border-radius:12px;padding:14px;font-size:17px;font-weight:700;background:#f59e0b;color:#111;margin-top:8px}
#login .lglink{background:none;border:0;color:#94a3b8;margin-top:14px;font-size:14px;text-decoration:underline}
#login small{color:#94a3b8;max-width:320px}`;

  function mostrarLogin(msg) {
    if (logando) return;
    logando = true;
    if (!document.getElementById('loginCss')) {
      const st = document.createElement('style'); st.id = 'loginCss'; st.textContent = CSS; document.head.appendChild(st);
    }
    const ld = document.getElementById('load'); if (ld) ld.classList.remove('on');
    let el = document.getElementById('login');
    if (!el) { el = document.createElement('div'); el.id = 'login'; document.body.appendChild(el); }
    el.style.display = 'flex';
    el.innerHTML = '<div style="font-size:64px">🏐</div><b style="font-size:24px;margin:6px 0">Vôlei – Cobrança</b>' +
      '<small id="lgMsg" style="margin:4px 0 18px">' + (msg || 'Entre com o seu e-mail') + '</small>' +
      (apiUrl() ? '' : '<input id="lgApi" class="lgin" placeholder="Endereço do servidor (link /exec)" autocapitalize="off">') +
      '<input id="lgEmail" class="lgin" type="email" inputmode="email" autocomplete="username" autocapitalize="off" placeholder="seu@gmail.com" value="' + (LS.get('vo_email') || '') + '">' +
      '<button id="lgBtn" class="lgbtn">Receber código</button>' +
      '<div id="lgCod" style="display:none;width:100%;max-width:320px">' +
      '<input id="lgCodigo" class="lgin" inputmode="numeric" autocomplete="one-time-code" maxlength="6" placeholder="Código de 6 números" style="letter-spacing:6px;text-align:center;font-size:22px">' +
      '<button id="lgEntrar" class="lgbtn">Entrar</button><button id="lgVoltar" class="lglink">Usar outro e-mail / reenviar</button></div>';
    const $ = id => document.getElementById(id);
    const aviso = (t, err) => { $('lgMsg').textContent = t; $('lgMsg').style.color = err ? '#fca5a5' : ''; };

    $('lgBtn').onclick = async () => {
      if ($('lgApi')) {
        const u = $('lgApi').value.trim();
        if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/.test(u)) return aviso('Cole o link do servidor que termina em /exec', true);
        LS.set('vo_api', u);
      }
      const email = $('lgEmail').value.trim().toLowerCase();
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return aviso('E-mail inválido', true);
      $('lgBtn').disabled = true; aviso('Enviando…');
      try {
        const r = await post({ acao: 'codigo', email: email });
        if (!r.ok) throw new Error(r.erro);
        LS.set('vo_email', email);
        $('lgBtn').style.display = 'none'; $('lgEmail').disabled = true; $('lgCod').style.display = 'block';
        aviso('Se o e-mail tiver acesso, o código chegou (veja também o spam).');
        $('lgCodigo').focus();
      } catch (e) { aviso(e.message === 'Load failed' || e.message === 'Failed to fetch' ? 'Não consegui falar com o servidor. Confira a internet e tente de novo.' : e.message, true); }
      $('lgBtn').disabled = false;
    };
    const entrar = async () => {
      const cod = $('lgCodigo').value.replace(/\D/g, '');
      if (cod.length !== 6) return aviso('O código tem 6 números', true);
      $('lgEntrar').disabled = true; aviso('Conferindo…');
      try {
        const r = await post({ acao: 'entrar', email: LS.get('vo_email'), codigo: cod });
        if (!r.ok) throw new Error(r.erro);
        LS.set('vo_token', r.r.token);
        el.style.display = 'none'; logando = false;
        const pend = fila.splice(0);
        if (pend.length) pend.forEach(p => chamar.apply(null, p)); else if (window.iniciar) window.iniciar();
      } catch (e) { aviso(e.message, true); $('lgEntrar').disabled = false; }
    };
    $('lgEntrar').onclick = entrar;
    $('lgCodigo').oninput = () => { if ($('lgCodigo').value.replace(/\D/g, '').length === 6) entrar(); };
    $('lgVoltar').onclick = () => { logando = false; mostrarLogin(); };
    $('lgEmail').onkeydown = e => { if (e.key === 'Enter') $('lgBtn').click(); };
  }

  /* ------------------------------------------------------------- app instalado */
  window.PWA = {
    versao: window.VERSAO_WEB || 'dev',
    sair() { LS.del('vo_token'); location.reload(); }
  };

  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    let recarregou = false;
    const tinhaVersao = !!navigator.serviceWorker.controller; // na 1ª visita não precisa recarregar
    navigator.serviceWorker.addEventListener('controllerchange', () => {
      if (recarregou || !tinhaVersao) return;
      recarregou = true; location.reload();
    });
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(reg => {
      reg.update().catch(() => { });
      document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') reg.update().catch(() => { }); });
    });
  }
})();
