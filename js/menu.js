// ══════════════════════════════════════════════════════════════
// HAMBURGERMENU — vervangt de tabbalk onderin
// Alle tabs staan verticaal in een zijmenu (linksboven ☰).
// De menu-items worden gelezen uit de (verborgen) tabbalk, dus
// elk tabblad dat een ander script toevoegt komt vanzelf in het menu.
// ══════════════════════════════════════════════════════════════

(function() {
  const css = `
  .tab-bar { display:none !important; }
  .screen-content { padding-bottom:calc(24px + env(safe-area-inset-bottom)); }
  .hamb-btn { width:34px; height:34px; border-radius:10px; background:#fff; border:1px solid var(--lijn); display:flex; flex-direction:column; align-items:center; justify-content:center; gap:4px; cursor:pointer; flex-shrink:0; }
  .hamb-btn span { display:block; width:16px; height:2px; border-radius:2px; background:var(--groen); }
  .app-topbar-links { display:flex; align-items:center; gap:12px; min-width:0; }
  .hamb-backdrop { position:fixed; inset:0; background:rgba(0,0,0,.4); z-index:300; opacity:0; pointer-events:none; transition:opacity .25s; }
  .hamb-backdrop.open { opacity:1; pointer-events:auto; }
  .hamb-menu { position:fixed; top:0; left:0; bottom:0; width:80%; max-width:310px; background:var(--wit); z-index:301; transform:translateX(-100%); transition:transform .28s ease; display:flex; flex-direction:column; padding-top:env(safe-area-inset-top); box-shadow:6px 0 30px rgba(0,0,0,.18); }
  .hamb-menu.open { transform:translateX(0); }
  .hamb-kop { padding:18px 20px 12px; font-family:'DM Serif Display',serif; font-size:22px; color:var(--groen); }
  .hamb-lijst { flex:1; overflow-y:auto; padding:4px 10px; }
  .hamb-item { display:flex; align-items:center; gap:14px; padding:13px 12px; border-radius:12px; cursor:pointer; font-size:15px; font-weight:600; color:var(--tekst); }
  .hamb-item .hamb-icoon { font-size:21px; width:28px; text-align:center; }
  .hamb-item.actief { background:var(--groen-licht); color:var(--groen); }
  .hamb-voet { padding:10px 10px calc(14px + env(safe-area-inset-bottom)); border-top:1px solid var(--lijn); }`;
  const st = document.createElement('style');
  st.textContent = css;
  document.head.appendChild(st);

  function bouwKnoppen() {
    document.querySelectorAll('.app-topbar').forEach(tb => {
      if (tb.querySelector('.hamb-btn')) return;
      const links = tb.firstElementChild;
      if (!links) return;
      const wrap = document.createElement('div');
      wrap.className = 'app-topbar-links';
      const knop = document.createElement('div');
      knop.className = 'hamb-btn';
      knop.title = 'Menu';
      knop.innerHTML = '<span></span><span></span><span></span>';
      knop.onclick = hambOpen;
      const tekst = document.createElement('div');
      tekst.style.minWidth = '0';
      while (links.firstChild) tekst.appendChild(links.firstChild);
      wrap.appendChild(knop);
      wrap.appendChild(tekst);
      links.appendChild(wrap);
    });
  }

  function bouwMenu() {
    if (document.getElementById('hamb-menu')) return;
    const bd = document.createElement('div');
    bd.className = 'hamb-backdrop';
    bd.id = 'hamb-backdrop';
    bd.onclick = hambSluit;
    const menu = document.createElement('div');
    menu.className = 'hamb-menu';
    menu.id = 'hamb-menu';
    menu.innerHTML = '<div class="hamb-kop">Rozal Kantoor</div><div class="hamb-lijst" id="hamb-lijst"></div>' +
      '<div class="hamb-voet"><div class="hamb-item" onclick="hambSluit();uitloggen()"><span class="hamb-icoon">🚪</span>Uitloggen</div></div>';
    document.body.appendChild(bd);
    document.body.appendChild(menu);
  }

  window.hambOpen = function() {
    const lijst = document.getElementById('hamb-lijst');
    if (!lijst) return;
    lijst.innerHTML = '';
    document.querySelectorAll('.tab-bar .tab-item').forEach(t => {
      const icoon = t.querySelector('.tab-icon'), label = t.querySelector('.tab-label');
      const el = document.createElement('div');
      el.className = 'hamb-item' + (t.classList.contains('active') ? ' actief' : '');
      el.innerHTML = '<span class="hamb-icoon">' + (icoon ? icoon.textContent : '') + '</span>' + (label ? label.textContent : '');
      el.onclick = () => { hambSluit(); t.click(); };
      lijst.appendChild(el);
    });
    document.getElementById('hamb-backdrop').classList.add('open');
    document.getElementById('hamb-menu').classList.add('open');
  };
  window.hambSluit = function() {
    const b = document.getElementById('hamb-backdrop'), m = document.getElementById('hamb-menu');
    if (b) b.classList.remove('open');
    if (m) m.classList.remove('open');
  };

  // ── Veeggebaren ───────────────────────────────────────────────
  //  naar links  = menu sluiten
  //  naar rechts = een stap terug (detailscherm / product / sheet sluiten),
  //                en als er niets te sluiten valt: het menu openen
  function gaTerug() {
    const sheet = document.getElementById('afspraak-sheet');
    if (sheet && sheet.classList.contains('open') && typeof sluitSheet === 'function') { sluitSheet(); return true; }
    const open = Array.from(document.querySelectorAll('.overlay.open')).reverse();
    if (open.length) {
      const ov = open[0];
      if (ov.id === 'overlay-inmeet' && typeof inmeetSluitFormulier === 'function') inmeetSluitFormulier();
      else if (typeof sluitOverlay === 'function') sluitOverlay(ov.id);
      return true;
    }
    const pf = document.getElementById('page-productfotos');
    if (pf && pf.classList.contains('active') && typeof _pfOpen !== 'undefined' && _pfOpen && typeof pfTerug === 'function') { pfTerug(); return true; }
    return false;
  }

  // Plekken waar horizontaal vegen iets anders betekent (scrollen, kaart, invoer)
  const NEGEER = '.chip-filter, .foto-filters, .week-strip, .leaflet-container, input, textarea, select, canvas, .foto-viewer, .hamb-menu';
  let sx = null, sy = null, st0 = 0;
  document.addEventListener('touchstart', e => {
    if (e.touches.length !== 1) { sx = null; return; }
    if (e.target.closest && e.target.closest(NEGEER)) { sx = null; return; }
    sx = e.touches[0].clientX; sy = e.touches[0].clientY; st0 = Date.now();
  }, { passive: true });
  document.addEventListener('touchcancel', () => { sx = null; }, { passive: true });
  document.addEventListener('touchend', e => {
    if (sx === null) return;
    const dx = e.changedTouches[0].clientX - sx, dy = e.changedTouches[0].clientY - sy;
    sx = null;
    if (Date.now() - st0 > 700) return;
    if (Math.abs(dx) < 70 || Math.abs(dx) < Math.abs(dy) * 2) return;       // niet horizontaal genoeg
    const menu = document.getElementById('hamb-menu');
    const menuOpen = menu && menu.classList.contains('open');
    if (dx < 0) { if (menuOpen) hambSluit(); return; }
    if (menuOpen) return;
    if (!gaTerug()) window.hambOpen();
  }, { passive: true });

  // ── Schermvulling (iPhone beginscherm-app) ──────────────────
  // Soms is het venster op iOS korter dan het scherm, waardoor onderin lege ruimte staat.
  // Dan zetten we de hoogte van de app op de echte schermhoogte.
  function pasHoogteAan() {
    const standalone = window.navigator.standalone === true || (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches);
    const body = document.body;
    if (!standalone) { body.style.height = ''; body.style.bottom = ''; return; }
    const schermH = Math.max(screen.height, screen.width) > 0 ? (window.innerHeight >= window.innerWidth ? screen.height : screen.width) : 0;
    if (schermH && window.innerHeight < schermH - 12) {
      body.style.bottom = 'auto';
      body.style.height = schermH + 'px';
    } else {
      body.style.height = '';
      body.style.bottom = '0';
    }
  }

  function start() {
    bouwMenu();
    bouwKnoppen();
    pasHoogteAan();
  }
  window.addEventListener('resize', pasHoogteAan);
  window.addEventListener('orientationchange', () => setTimeout(pasHoogteAan, 300));
  window.addEventListener('pageshow', pasHoogteAan);
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
  else start();
})();
