/* cofre.js: o codigo e publico, os dados nao.
 * Os arquivos de dados ficam no repositorio criptografados (.enc) e so abrem com a senha.
 * Enquanto a senha nao for digitada, a pagina mostra apenas a tela de acesso. */
(function () {
  'use strict';
  var CHAVE = 'cofre:' + location.pathname.replace(/[^/]*$/, '');
  var fetchReal = window.fetch.bind(window);
  var b64 = function (s) { return Uint8Array.from(atob(s), function (c) { return c.charCodeAt(0); }); };
  var paraB64 = function (b) { var s = ''; new Uint8Array(b).forEach(function (x) { s += String.fromCharCode(x); }); return btoa(s); };
  var ler = function () { try { return sessionStorage.getItem(CHAVE) || localStorage.getItem(CHAVE); } catch (e) { return null; } };
  var apagar = function () { try { sessionStorage.removeItem(CHAVE); localStorage.removeItem(CHAVE); } catch (e) {} };

  var meta = fetchReal('cofre.json', { cache: 'no-store' }).then(function (r) {
    if (!r.ok) throw new Error('cofre.json nao encontrado');
    return r.json();
  });
  function importar(raw) { return crypto.subtle.importKey('raw', raw, 'AES-GCM', false, ['decrypt']); }
  function abrir(chave, bytes) { return crypto.subtle.decrypt({ name: 'AES-GCM', iv: bytes.slice(0, 12) }, chave, bytes.slice(12)); }
  function abrirLinks(chave, m) {
    return abrir(chave, b64(m.links)).then(function (b) { return JSON.parse(new TextDecoder().decode(b)); });
  }
  function derivar(senha, m) {
    return crypto.subtle.importKey('raw', new TextEncoder().encode(senha), 'PBKDF2', false, ['deriveBits']).then(function (k) {
      return crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: b64(m.sal), iterations: m.iteracoes }, k, 256);
    });
  }

  // null = bloqueado; caso contrario { chave, links, arquivos }
  var sessao = meta.then(function (m) {
    var g = ler();
    if (!g) return null;
    return importar(b64(g)).then(function (chave) {
      return abrirLinks(chave, m).then(function (links) { return { chave: chave, links: links, arquivos: m.arquivos }; });
    }).catch(function () { apagar(); return null; });
  });
  // totais fixos usados quando nenhuma planilha foi carregada
  var valores = null;
  window.cofreValor = function (i) { return valores ? valores[i] : 0; };
  sessao.then(function (s) {
    if (!s) return;
    valores = s.links.valores || [];
    if (typeof window.renderDashboard === 'function') window.renderDashboard();
  });
  function trocar(texto, links) { return String(texto).replace(/@@L\d+@@/g, function (t) { return links[t] || t; }); }

  window.fetch = function (recurso, opcoes) {
    return sessao.then(function (s) {
      if (!s) return new Promise(function () {}); // bloqueado: nada carrega; a pagina recarrega apos a senha
      if (typeof recurso !== 'string') return fetchReal(recurso, opcoes);
      var url = trocar(recurso, s.links);
      var nome = url.split(/[?#]/)[0].split('/').pop();
      if (/^https?:/.test(url) || s.arquivos.indexOf(nome) < 0) return fetchReal(url, opcoes);
      return fetchReal(nome + '.enc', { cache: 'no-cache' }).then(function (r) {
        if (!r.ok) return r;
        return r.arrayBuffer().then(function (b) { return abrir(s.chave, new Uint8Array(b)); }).then(function (claro) {
          return new Response(claro, { status: 200, headers: { 'Content-Type': 'application/json' } });
        });
      });
    });
  };

  // links para planilhas so sao completados no clique
  ['click', 'auxclick'].forEach(function (ev) {
    document.addEventListener(ev, function (e) {
      var a = e.target.closest && e.target.closest('a[href*="@@L"]');
      if (!a) return;
      e.preventDefault();
      sessao.then(function (s) { if (s) window.open(trocar(a.getAttribute('href'), s.links), '_blank', 'noopener'); });
    }, true);
  });

  window.sairDoCofre = function () { apagar(); location.reload(); };

  function tela(m, erroInicial) {
    var d = document.createElement('div');
    d.id = 'cofre-tela';
    d.style.cssText = 'position:fixed;inset:0;z-index:2147483647;background:#0b0f19;display:flex;align-items:center;justify-content:center;font-family:Inter,Arial,sans-serif;padding:16px';
    d.innerHTML = '<form style="background:#1e293b;border:1px solid #334155;border-radius:12px;padding:28px;width:100%;max-width:380px;color:#f8fafc;box-sizing:border-box">' +
      '<h2 style="margin:0 0 6px;font-size:20px">Acesso restrito</h2>' +
      '<p style="margin:0 0 18px;color:#94a3b8;font-size:14px;line-height:1.5">Digite a senha para abrir os dados.</p>' +
      '<label for="cofre-senha" style="display:block;font-size:13px;color:#cbd5e1;margin-bottom:6px">Senha</label>' +
      '<input id="cofre-senha" type="password" autocomplete="current-password" style="width:100%;box-sizing:border-box;padding:11px;border-radius:8px;border:1px solid #475569;background:#0f172a;color:#fff;font-size:15px">' +
      '<label style="display:flex;gap:8px;align-items:center;margin:14px 0;font-size:13px;color:#cbd5e1"><input id="cofre-lembrar" type="checkbox"> Lembrar neste computador</label>' +
      '<p id="cofre-erro" role="alert" style="margin:0 0 12px;color:#fca5a5;font-size:13px;min-height:18px"></p>' +
      '<button style="width:100%;padding:11px;border:0;border-radius:8px;background:#6366f1;color:#fff;font-weight:600;font-size:15px;cursor:pointer">Entrar</button></form>';
    document.body.appendChild(d);
    var campo = d.querySelector('#cofre-senha'), erro = d.querySelector('#cofre-erro'), botao = d.querySelector('button');
    erro.textContent = erroInicial || '';
    campo.focus();
    d.querySelector('form').addEventListener('submit', function (e) {
      e.preventDefault();
      if (!m) return;
      botao.disabled = true; botao.textContent = 'Abrindo...'; erro.textContent = '';
      derivar(campo.value.trim(), m).then(function (raw) {
        return importar(raw).then(function (k) { return abrirLinks(k, m); }).then(function () {
          (d.querySelector('#cofre-lembrar').checked ? localStorage : sessionStorage).setItem(CHAVE, paraB64(raw));
          location.reload();
        });
      }).catch(function () { erro.textContent = 'Senha incorreta.'; botao.disabled = false; botao.textContent = 'Entrar'; campo.select(); });
    });
  }
  function pronto(f) { document.body ? f() : document.addEventListener('DOMContentLoaded', f); }
  sessao.then(function (s) { if (!s) meta.then(function (m) { pronto(function () { tela(m); }); }); })
    .catch(function () { pronto(function () { tela(null, 'Nao foi possivel carregar o cofre. Atualize a pagina.'); }); });
})();
