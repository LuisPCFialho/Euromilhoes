// ==UserScript==
// @name         Euromilhoes — Auto-preencher chaves favoritas no JSC
// @namespace    aijackpot.pt
// @version      0.6.2
// @description  Entra via ChavesFavoritas, preenche 5 chaves, guarda nas favoritas e renomeia. Nome com 4 dígitos (PREFIXO_NNNN).
// @match        https://www.jogossantacasa.pt/web/JogarEuromilhoes/*
// @match        https://www.jogossantacasa.pt/web/ChavesFavoritas/*
// @match        https://www.jogossantacasa.pt/web/login/*
// @match        https://www.jogossantacasa.pt/web/SCHome/*
// @downloadURL  https://euromilhoes-chi.vercel.app/static/jsc_autofill.user.js
// @updateURL    https://euromilhoes-chi.vercel.app/static/jsc_autofill.user.js
// @grant        none
// @run-at       document-start
// ==/UserScript==

(function () {
  'use strict';

  const VERSION = (typeof GM_info !== 'undefined' && GM_info.script && GM_info.script.version) || '?';
  const $ = () => window.jQuery;
  const isFav = location.pathname.includes('/ChavesFavoritas');
  const isJogar = location.pathname.includes('/JogarEuromilhoes');
  const KEY_PENDING = 'jsc_autofill_pending';
  // Sem sessão iniciada, /ChavesFavoritas/ salta logo para o login e o hash com as
  // chaves perde-se. Por isso o hash é guardado aqui, em document-start, e só é
  // apagado quando o registo arranca mesmo (já com sessão).
  const isLogin = location.pathname.includes('/web/login');
  const isHome = location.pathname.includes('/web/SCHome');
  const KEY_ENTRY = 'jsc_autofill_entry';     // { hash, ts }
  const KEY_WA = 'jsc_autofill_wa';           // URL wa.me, à espera do fim do registo
  const KEY_WA_READY = 'jsc_autofill_wa_ok';  // URL wa.me, registo concluído
  const ENTRY_TTL = 30 * 60 * 1000;
  if (isFav && /[#&]fav=/.test(location.hash)) {
    sessionStorage.setItem(KEY_ENTRY, JSON.stringify({ hash: location.hash, ts: Date.now() }));
    const w = location.hash.match(/[#&]w=([^&]+)/);
    if (w) {
      sessionStorage.setItem(KEY_WA, decodeURIComponent(w[1]));
      sessionStorage.removeItem(KEY_WA_READY);
    }
  }
  function entryHash() {
    try {
      const e = JSON.parse(sessionStorage.getItem(KEY_ENTRY) || 'null');
      if (e && Date.now() - e.ts < ENTRY_TTL) return e.hash;
    } catch (e) {}
    return '';
  }

  // Pending shape: { keys, name, stage: 'fill'|'rename'|'goto', favParam, prefix, start, batch, totalBatches, ts }

  // ── Hash parsing (entry via /ChavesFavoritas/#fav=...) ──
  function parseFavHash() {
    const h = /[#&]fav=/.test(location.hash) ? location.hash : entryHash();
    const m = h.match(/[#&]fav=([^&]+)/);
    if (!m) return null;
    const favParam = m[1];
    const allKeys = decodeURIComponent(favParam).split(';').filter(Boolean).map(part => {
      const [n, s] = part.split(':');
      const numeros = (n || '').split(',').map(x => parseInt(x, 10)).filter(v => v >= 1 && v <= 50);
      const estrelas = (s || '').split(',').map(x => parseInt(x, 10)).filter(v => v >= 1 && v <= 12);
      return { numeros, estrelas };
    }).filter(k => k.numeros.length === 5 && k.estrelas.length === 2);
    const prefix = decodeURIComponent((h.match(/[#&]p=([^&]+)/) || [, 'CF_2026'])[1]);
    const start = parseInt((h.match(/[#&]s=(\d+)/) || [, '1'])[1], 10) || 1;
    const batch = parseInt((h.match(/[#&]b=(\d+)/) || [, '0'])[1], 10) || 0;
    const totalBatches = Math.ceil(allKeys.length / 5);
    const keys = allKeys.slice(batch * 5, batch * 5 + 5);
    return { keys, allKeys, favParam, prefix, start, batch, totalBatches };
  }

  // ── Helpers ─────────────────────────────────────────────────────
  function waitFor(predicate, cb, opts = {}) {
    const { interval = 400, maxTries = 80, onFail } = opts;
    let tries = 0;
    (function loop() {
      try { if (predicate()) return cb(); } catch (e) {}
      if (++tries > maxTries) return onFail && onFail();
      setTimeout(loop, interval);
    })();
  }

  function clickCell(id) {
    const el = document.getElementById(id);
    if (!el || !$()) return false;
    $()(el).click();
    return true;
  }

  function cellIds(keys) {
    return keys.flatMap((k, slot) => [
      ...(k.numeros || []).map(n => `numbers_${slot}_${n - 1}`),
      ...(k.estrelas || []).map(e => `stars_${slot}_${e - 1}`),
    ]);
  }
  // O portal põe class="selected" nas células que aceitou. Clicar não chega como
  // prova: antes de a página estar pronta, os cliques não fazem nada.
  function porMarcar(keys) {
    return cellIds(keys).filter(id => {
      const el = document.getElementById(id);
      return !el || !el.classList.contains('selected');
    });
  }

  function countSlots() {
    let n = 0;
    while (document.getElementById(`numbers_${n}_0`)) n++;
    return n;
  }

  function ensureSlots(target, onDone, onPartial) {
    let cur = countSlots();
    if (cur >= target) return onDone();
    const tryAdd = () => {
      const ab = addBtn();
      if (!ab) { return onPartial && onPartial(cur); }
      $()(ab).click();
      setTimeout(() => {
        const nw = countSlots();
        if (nw > cur) { cur = nw; if (cur >= target) return onDone(); }
        if (cur < target) tryAdd(); else onDone();
      }, 800);
    };
    tryAdd();
  }

  function clickAddBtnMulti() {
    const b = addBtn();
    if (!b) return false;
    try { $()(b).click(); } catch (e) {}
    try { b.click(); } catch (e) {}
    const parent = b.closest && b.closest('.formBtn');
    if (parent) {
      try { $()(parent).click(); } catch (e) {}
      try { parent.click(); } catch (e) {}
    }
    return true;
  }

  function addBtn() {
    // Primary: by name attribute (existing favoritas → "Adicionar Outra Chave")
    let b = document.querySelector('input[name="adicionarOutraChaveEM"]');
    if (b) return b;

    // Find all buttons matching "adicionar (outra)? chave (favorita)?"
    const cands = [...document.querySelectorAll('input[type="button"], input[type="submit"], button, a')]
      .filter(el => {
        const t = (el.value || el.textContent || '').trim();
        return /adicionar\s+(outra\s+)?chave(\s+favorita)?/i.test(t);
      });
    if (cands.length === 0) return null;
    if (cands.length === 1) return cands[0];

    // Multiple buttons (empty /ChavesFavoritas/ shows one per game: EuroDreams / Euromilhões / Totoloto)
    // → pick the one inside the EUROMILHÕES section
    for (const el of cands) {
      let p = el.parentElement;
      for (let i = 0; i < 12 && p; i++) {
        const t = (p.textContent || '').toLowerCase();
        if (t.includes('euromilh') && !t.includes('eurodreams') && !t.includes('totoloto')) {
          return el;
        }
        p = p.parentElement;
      }
    }
    // Fallback: second of three (EuroDreams, Euromilhões, Totoloto order)
    return cands[1] || cands[0];
  }

  function favBtn() {
    const cands = [...document.querySelectorAll('input[type="button"], input[type="submit"], button, a')];
    return cands.find(el => /adicionar.*chaves.*favorit/i.test(el.value || el.textContent || ''));
  }

  function findFreshNameInput() {
    const inputs = [...document.querySelectorAll('input[name="txtKeyName"]')];
    return inputs.reverse().find(i => /^\s*Nome Chave\s*$/i.test(i.value)) || inputs[inputs.length - 1] || null;
  }

  function setName(input, name) {
    if (!input) return false;
    const j = $()(input);
    input.focus();
    j.val(name).trigger('focus').trigger('input').trigger('change');
    setTimeout(() => {
      j.trigger('blur');
      const ev = new KeyboardEvent('keydown', { key: 'Enter', keyCode: 13, which: 13, bubbles: true });
      input.dispatchEvent(ev);
    }, 100);
    return true;
  }

  // ── UI panel ────────────────────────────────────────────────────
  let panel = null;
  function ui() {
    if (panel) return panel;
    panel = document.createElement('div');
    panel.style.cssText = `
      position:fixed;top:10px;right:10px;z-index:99999;
      background:#1a2540;color:#fff;border:1px solid #3b5998;border-radius:8px;
      padding:12px 14px;font:13px/1.4 system-ui,sans-serif;min-width:300px;max-width:400px;
      box-shadow:0 4px 16px rgba(0,0,0,.4);
    `;
    panel.innerHTML = `
      <div style="font-weight:600;margin-bottom:8px;color:#74c0fc;">JSC Autofill v${VERSION} <span style="float:right;cursor:pointer;" onclick="this.closest('div').parentElement.remove()">×</span></div>
      <div id="jsc-status"></div>
      <div id="jsc-actions" style="margin-top:8px;display:flex;flex-direction:column;gap:6px;"></div>
    `;
    document.body.appendChild(panel);
    return panel;
  }
  function status(msg, color = '#fff') {
    const div = ui().querySelector('#jsc-status');
    if (div) div.innerHTML = `<span style="color:${color}">${msg}</span>`;
  }
  function action(label, onClick, color = '#2e7d32') {
    const b = document.createElement('button');
    b.textContent = label;
    b.style.cssText = `background:${color};color:#fff;border:none;padding:8px 12px;border-radius:4px;cursor:pointer;font-size:13px;`;
    b.onclick = onClick;
    ui().querySelector('#jsc-actions').appendChild(b);
    return b;
  }
  function clearActions() { ui().querySelector('#jsc-actions').innerHTML = ''; }

  // Registo concluído: botão para enviar a lista (a página recarrega ao gravar,
  // por isso isto também é chamado no arranque seguinte).
  function mostrarWhatsApp() {
    const url = sessionStorage.getItem(KEY_WA_READY);
    if (!url || !/^https:\/\/wa\.me\//.test(url)) return;
    ui();
    status('✅ Chaves registadas. Falta enviar a lista:', '#51cf66');
    clearActions();
    action('Enviar lista para WhatsApp', () => {
      sessionStorage.removeItem(KEY_WA_READY);
      if (!window.open(url, '_blank')) location.href = url;
    }, '#128c4a');
  }

  // ── Flow on /ChavesFavoritas/ (entry OR rename OR goto stage) ───
  function flowFavoritas() {
    // STAGE 0: pending "goto" → navigate to next batch URL
    const pendingRaw0 = sessionStorage.getItem(KEY_PENDING);
    if (pendingRaw0) {
      try {
        const p = JSON.parse(pendingRaw0);
        if (p.stage === 'goto' && p.nextUrl && Date.now() - (p.ts || 0) < 5 * 60 * 1000) {
          sessionStorage.removeItem(KEY_PENDING);
          ui();
          status(`A iniciar lote ${(p.batch || 0) + 1}/${p.totalBatches || '?'}…`, '#ffd43b');
          setTimeout(() => location.replace(p.nextUrl), 500);
          return;
        }
      } catch (e) {}
    }

    const parsed = parseFavHash();

    // STAGE 1: Entry with hash → save state and click "Adicionar Outra Chave"
    if (parsed && parsed.keys.length > 0) {
      const idx = parsed.start + parsed.batch;
      const name = `${parsed.prefix}_${String(idx).padStart(4, '0')}`;
      const pending = {
        keys: parsed.keys,
        name,
        stage: 'fill',
        favParam: parsed.favParam,
        prefix: parsed.prefix,
        start: parsed.start,
        batch: parsed.batch,
        totalBatches: parsed.totalBatches,
        ts: Date.now()
      };
      history.replaceState(null, '', location.pathname);
      ui();
      status(`Lote ${parsed.batch + 1}/${parsed.totalBatches} — ${parsed.keys.length} chave(s). Nome: <b>${name}</b><br>À espera do botão "Adicionar (Outra) Chave"…`, '#ffd43b');
      let tickCount = 0;
      const tick = setInterval(() => {
        tickCount++;
        const b = addBtn();
        const cands = [...document.querySelectorAll('input[type="button"], button, a')]
          .filter(el => /chave/i.test(el.value || el.textContent || '')).length;
        status(`Espera ${tickCount}s — jQuery:${!!$()} addBtn:${!!b} (candidatos "chave": ${cands})`, '#ffd43b');
      }, 1000);
      waitFor(() => $() && addBtn(), () => {
        clearInterval(tick);
        pending.ts = Date.now();
        sessionStorage.setItem(KEY_PENDING, JSON.stringify(pending));
        sessionStorage.removeItem(KEY_ENTRY);
        const b = addBtn();
        status(`Encontrei botão (${b.tagName.toLowerCase()}${b.name ? ` name="${b.name}"` : ''}). A clicar…`, '#ffd43b');
        clickAddBtnMulti();
        setTimeout(() => {
          if (location.pathname.includes('/ChavesFavoritas') && !location.pathname.includes('/JogarEuromilhoes')) {
            status('Click não navegou. A tentar de novo com 4 estratégias…', '#ff6b6b');
            clickAddBtnMulti();
            clearActions();
            action('Clicar "Adicionar Chave" manualmente', () => clickAddBtnMulti(), '#ff8c00');
          }
        }, 3000);
      }, { interval: 500, maxTries: 120, onFail: () => { clearInterval(tick); status('Timeout 60s: botão "Adicionar Chave" não apareceu', '#ff6b6b'); } });
      return;
    }

    // STAGE 3: Return from /JogarEuromilhoes/ after orange click → rename last entry
    const pendingRaw = sessionStorage.getItem(KEY_PENDING);
    if (!pendingRaw) { mostrarWhatsApp(); return; }
    let pending;
    try { pending = JSON.parse(pendingRaw); } catch { return; }
    if (pending.stage !== 'rename' || Date.now() - (pending.ts || 0) > 5 * 60 * 1000) {
      sessionStorage.removeItem(KEY_PENDING);
      return;
    }
    ui();
    status(`A aguardar entrada nova na lista (até 30s)…<br>Nome a aplicar: <b>${pending.name}</b>`, '#ffd43b');
    waitFor(findFreshNameInput, () => {
      const input = findFreshNameInput();
      input.scrollIntoView({ behavior: 'smooth', block: 'center' });
      setTimeout(() => {
        setName(input, pending.name);
        setTimeout(() => {
          const row = input.closest('li, tr, div');
          let saveBtn = row && row.querySelector('a[name="aSaveNew"]');
          if (!saveBtn) saveBtn = document.querySelector('a[name="aSaveNew"]');
          if (!saveBtn) {
            saveBtn = [...document.querySelectorAll('a, button, input[type="button"]')]
              .find(el => /^\s*gravar\s*$/i.test(el.textContent || el.value || ''));
          }
          if (!saveBtn) {
            sessionStorage.removeItem(KEY_PENDING);
            status(`Nome <b>${pending.name}</b> aplicado mas botão "Gravar" não encontrado.`, '#ff6b6b');
            return;
          }
          // Set up the next-batch URL BEFORE clicking Gravar so it survives the page reload
          const nextBatch = (pending.batch || 0) + 1;
          const total = pending.totalBatches || 1;
          if (pending.favParam && nextBatch < total) {
            const nextUrl = `${location.pathname}?_=${Date.now()}#fav=${pending.favParam}&p=${encodeURIComponent(pending.prefix)}&s=${pending.start}&b=${nextBatch}`;
            sessionStorage.setItem(KEY_PENDING, JSON.stringify({
              stage: 'goto', nextUrl, batch: nextBatch, totalBatches: total, ts: Date.now()
            }));
          } else {
            sessionStorage.removeItem(KEY_PENDING);
            const wa = sessionStorage.getItem(KEY_WA);
            if (wa) sessionStorage.setItem(KEY_WA_READY, wa);
            sessionStorage.removeItem(KEY_WA);
          }
          $()(saveBtn).click();
          try { saveBtn.click(); } catch (e) {}
          if (pending.favParam && nextBatch < total) {
            status(`✅ <b>${pending.name}</b> gravada. A aguardar reload para lote ${nextBatch + 1}/${total}…`, '#51cf66');
          } else {
            status(`✅ Concluído: ${total}/${total} lote(s). Última: <b>${pending.name}</b>`, '#51cf66');
            mostrarWhatsApp();
          }
        }, 500);
      }, 800);
    }, { interval: 500, maxTries: 60, onFail: () => status('Não apareceu entrada nova em 30s', '#ff6b6b') });
  }

  // ── Flow on /JogarEuromilhoes/ (stage 2: fill + click orange) ──
  function flowJogar() {
    const pendingRaw = sessionStorage.getItem(KEY_PENDING);
    if (!pendingRaw) return;
    let pending;
    try { pending = JSON.parse(pendingRaw); } catch { return; }
    if (pending.stage !== 'fill' || Date.now() - (pending.ts || 0) > 5 * 60 * 1000) {
      sessionStorage.removeItem(KEY_PENDING);
      return;
    }

    ui();
    status(`Boletim aberto. À espera dos 5 slots…<br>Nome: <b>${pending.name}</b>`, '#ffd43b');
    waitFor(() => $() && document.getElementById('numbers_4_0'), () => {
      if (countSlots() < 5) {
        ensureSlots(5, () => fillAndConfirm(pending), (cur) => status(`Só consegui ${cur}/5 slots`, '#ff6b6b'));
      } else {
        fillAndConfirm(pending);
      }
    }, { interval: 500, maxTries: 60, onFail: () => {
      if (addBtn()) {
        ensureSlots(5, () => {
          const p2 = JSON.parse(sessionStorage.getItem(KEY_PENDING) || '{}');
          fillAndConfirm(p2);
        }, (cur) => status(`Só consegui ${cur}/5 slots`, '#ff6b6b'));
      } else {
        status('Timeout: nem slots nem botão "Adicionar Chave" apareceram', '#ff6b6b');
      }
    }});
  }

  function fillAndConfirm(pending) {
    status('A marcar os números…', '#ffd43b');
    // Clica só no que falta marcar, e repete até o portal ter aceitado tudo.
    waitFor(() => {
      const falta = porMarcar(pending.keys);
      falta.forEach(clickCell);
      return falta.length === 0;
    }, () => confirmar(pending), { interval: 700, maxTries: 15, onFail: () => {
      status(`O portal não aceitou ${porMarcar(pending.keys).length} de ${cellIds(pending.keys).length} números. Nada foi registado.`, '#ff6b6b');
    }});
  }

  function confirmar(pending) {
    status(`${pending.keys.length} chave(s) marcadas.<br>Nome: <b>${pending.name}</b><br>À espera do botão laranja…`, '#51cf66');
    // Wait for the orange "Adicionar às Chaves Favoritas" button (takes a few seconds to render)
    waitFor(() => favBtn(), () => {
      const fb = favBtn();
      pending.stage = 'rename';
      pending.ts = Date.now();
      sessionStorage.setItem(KEY_PENDING, JSON.stringify(pending));
      status(`A clicar laranja (${(fb.tagName || '').toLowerCase()})… (página vai para Favoritas)`, '#ffd43b');
      $()(fb).click();
      try { fb.click(); } catch (_e) {}
    }, { interval: 500, maxTries: 30, onFail: () => {
      const cands = [...document.querySelectorAll('input[type="button"], input[type="submit"], button, a')]
        .map(el => (el.value || el.textContent || '').trim().slice(0, 30))
        .filter(t => t.length > 2 && t.length < 50)
        .slice(0, 10);
      status(`Botão laranja não encontrado em 15s.<br>Candidatos: ${cands.join(' / ')}`, '#ff6b6b');
    }});
  }

  // ── Boot ────────────────────────────────────────────────────────
  function boot() {
    // Depois do login o portal abre a página inicial: seguir para as favoritas.
    if (isHome) {
      if (entryHash()) location.href = '/web/ChavesFavoritas/';
      return;
    }
    if (isLogin) {
      if (!entryHash()) return;
      ui();
      status('Inicia sessão. As chaves estão guardadas e o registo continua a seguir ao login.', '#ffd43b');
      return;
    }
    ui();
    status(`Booted v${VERSION} em ${isFav ? '/ChavesFavoritas/' : '/JogarEuromilhoes/'} — hash: ${(location.hash || '(vazio)').slice(0, 60)}`, '#74c0fc');
    if (isFav) flowFavoritas();
    else if (isJogar) flowJogar();
  }
  // Só com a página completa: antes disso os botões do portal ainda não respondem.
  if (document.readyState === 'complete') boot();
  else window.addEventListener('load', () => setTimeout(boot, 300));
})();
