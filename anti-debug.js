(() => {
  // MONO TARGET — Strict Client-Side Anti-Debug & DevTools Lockdown
  const OVERLAY_ID = 'mono-antidebug-overlay';
  const THRESHOLD = 165;
  window.__MONO_LOCKED__ = false;

  const origXhrSend = XMLHttpRequest && XMLHttpRequest.prototype ? XMLHttpRequest.prototype.send : null;

  function blockNetwork() {
    if (window.fetch && !window.fetch.__monoBlocked) {
      const blockedFetch = () => Promise.reject(new Error('Blocked by MONO security layer'));
      blockedFetch.__monoBlocked = true;
      window.fetch = blockedFetch;
    }
    if (origXhrSend && !XMLHttpRequest.prototype.send.__monoBlocked) {
      const blockedSend = function () {
        try { this.abort(); } catch (_) {}
      };
      blockedSend.__monoBlocked = true;
      XMLHttpRequest.prototype.send = blockedSend;
    }
  }

  function renderLockOverlay() {
    if (document.getElementById(OVERLAY_ID)) return;
    const host = document.body || document.documentElement;
    if (!host) return;
    if (document.body) {
      document.body.innerHTML = '';
    }
    const ov = document.createElement('div');
    ov.id = OVERLAY_ID;
    ov.style.cssText = [
      'position:fixed', 'inset:0', 'z-index:2147483647',
      'background:radial-gradient(circle at center,#0B2219 0%,#050E0A 100%)', 'color:#F4FBF8',
      'display:flex', 'flex-direction:column', 'align-items:center',
      'justify-content:center', 'gap:14px', 'padding:24px',
      'text-align:center', 'font-family:"Plus Jakarta Sans",system-ui,sans-serif'
    ].join(';');
    ov.innerHTML = `
      <div style="width:76px;height:76px;border-radius:22px;background:rgba(220,38,38,0.16);border:2px solid #EF4444;display:grid;place-items:center;box-shadow:0 0 32px rgba(239,68,68,0.3);">
        <svg width="36" height="36" viewBox="0 0 24 24" fill="none" stroke="#F87171" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
          <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>
          <line x1="12" y1="8" x2="12" y2="12"/>
          <line x1="12" y1="16" x2="12.01" y2="16"/>
        </svg>
      </div>
      <strong style="font-size:1.3rem;color:#F87171;">System Locked — Security Mode Active</strong>
      <p style="max-width:440px;color:#A7F3D0;font-size:0.92rem;line-height:1.65;margin:0;">
        Developer Tools (DevTools) detected. Network requests and UI rendering have been halted to protect application data. Close DevTools and reload.
      </p>
      <button type="button" onclick="location.reload()" style="padding:10px 24px;border-radius:12px;border:none;background:#059669;color:#fff;font-weight:800;cursor:pointer;font-family:inherit;font-size:0.92rem;">
        Reload Page
      </button>
    `;
    host.appendChild(ov);
  }

  function triggerLockdown() {
    if (!window.__MONO_LOCKED__) {
      window.__MONO_LOCKED__ = true;
      blockNetwork();
      try { window.stop(); } catch (_) {}
    }
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', renderLockOverlay, { once: true });
    } else {
      renderLockOverlay();
    }
  }

  function isDockedDevToolsOpen() {
    const wDiff = Math.abs((window.outerWidth || 0) - (window.innerWidth || 0));
    const hDiff = Math.abs((window.outerHeight || 0) - (window.innerHeight || 0));
    return wDiff > THRESHOLD || hDiff > THRESHOLD;
  }

  if (isDockedDevToolsOpen()) {
    triggerLockdown();
  }

  window.addEventListener('resize', () => {
    if (isDockedDevToolsOpen()) triggerLockdown();
  });

  document.addEventListener('contextmenu', (e) => {
    const tag = (e.target && e.target.tagName) ? e.target.tagName.toUpperCase() : '';
    if (tag === 'INPUT' || tag === 'TEXTAREA') return;
    e.preventDefault();
  });

  document.addEventListener('keydown', (e) => {
    const k = (e.key || '').toUpperCase();
    const ctrlOrMeta = e.ctrlKey || e.metaKey;
    if (
      k === 'F12' ||
      (ctrlOrMeta && e.shiftKey && (k === 'I' || k === 'J' || k === 'C' || k === 'K')) ||
      (ctrlOrMeta && k === 'U')
    ) {
      e.preventDefault();
      e.stopPropagation();
      triggerLockdown();
      return false;
    }
  }, true);

  setInterval(() => {
    if (isDockedDevToolsOpen()) {
      triggerLockdown();
      return;
    }
    try {
      const t0 = performance.now();
      // eslint-disable-next-line no-debugger
      debugger;
      if (performance.now() - t0 > 80) {
        triggerLockdown();
      }
    } catch (_) {}
  }, 700);

  if (typeof console !== 'undefined' && location.hostname.includes('vercel.app')) {
    const noop = () => {};
    console.log = noop;
    console.info = noop;
    console.debug = noop;
    console.warn = noop;
  }
})();
