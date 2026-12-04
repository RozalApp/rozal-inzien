// ══════════════════════════════════════════════════════════════
// PRODUCTFOTO'S — producten + foto's bekijken (alleen kijken)
// Bron: SharePoint  RozalApp/Productfoto's/<product>/<foto>
// Uploaden gaat via de Windows-app (Tools → Productfoto's).
// Zelfstandig: maakt zelf de pagina en het tabblad aan.
// ══════════════════════════════════════════════════════════════

let _pfProducten = [];
let _pfOpen = null;          // naam van het geopende product (of null = overzicht)
let _pfFotoLijst = [];
let _pfGeladen = false;
let _pfBezig = false;

function pfEsc(s) { return String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
function pfBasisPad() { return CONFIG.docPad + '/RozalApp/' + "Productfoto's"; }
function pfUrl(pad) { return `/sites/${CONFIG.spHost}/drive/root:/${fotoEncPad(pad)}`; }

async function pfOpenTab() {
  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-item').forEach(t => t.classList.remove('active'));
  document.getElementById('page-productfotos').classList.add('active');
  document.getElementById('tab-productfotos').classList.add('active');
  const sc = document.querySelector('.screen-content'); if (sc) sc.scrollTop = 0;
  const av = document.getElementById('gebruiker-avatar'), mijnAv = document.querySelector('#page-productfotos .avatar');
  if (av && mijnAv) mijnAv.textContent = av.textContent;
  if (_pfGeladen) { pfRender(); return; }
  await pfLaadProducten();
}

async function pfVervers(el) {
  if (el) el.classList.add('laden');
  try {
    if (_pfOpen) await pfLaadFotos(_pfOpen);
    else await pfLaadProducten();
  } finally { if (el) el.classList.remove('laden'); }
}

async function pfLaadProducten() {
  if (_pfBezig) return;
  _pfBezig = true;
  const lijst = document.getElementById('pf-lijst');
  if (lijst && !_pfProducten.length) lijst.innerHTML = '<div class="laad-scherm"><div class="spinner"></div><div>Producten laden...</div></div>';
  try {
    let data;
    try {
      data = await graphGet(pfUrl(pfBasisPad()) + ':/children?$select=id,name,folder&$top=999');
    } catch (e) {
      if (e && e.status === 404) data = { value: [] }; else throw e;
    }
    _pfProducten = (data.value || []).filter(i => i.folder)
      .map(i => ({ naam: i.name, aantal: (i.folder && i.folder.childCount) || 0 }))
      .sort((a, b) => a.naam.localeCompare(b.naam, 'nl'));
    _pfGeladen = true;
    pfRender();
  } catch (e) {
    if (lijst) lijst.innerHTML = `<div class="leeg-dag">⚠️ ${pfEsc(vertaalFout(e))}</div>`;
  } finally {
    _pfBezig = false;
  }
}

function pfRender() {
  const lijst = document.getElementById('pf-lijst');
  const sub = document.getElementById('pf-sub');
  const terug = document.getElementById('pf-terug');
  if (!lijst) return;

  if (_pfOpen) {
    terug.style.display = 'block';
    sub.textContent = _pfOpen;
    if (!_pfFotoLijst.length) { lijst.innerHTML = '<div class="leeg-dag">Nog geen foto\'s bij dit product</div>'; return; }
    lijst.innerHTML = '<div class="foto-thumbs">' + _pfFotoLijst.map((f, j) =>
      f.thumb
        ? `<img class="foto-thumb" loading="lazy" src="${pfEsc(f.thumb)}" onclick="pfOpenViewer(${j})">`
        : `<div class="foto-thumb foto-leeg" onclick="pfOpenViewer(${j})">🖼️</div>`
    ).join('') + '</div>';
    return;
  }

  terug.style.display = 'none';
  sub.textContent = `${_pfProducten.length} product${_pfProducten.length === 1 ? '' : 'en'}`;
  if (!_pfProducten.length) { lijst.innerHTML = '<div class="leeg-dag">Er zijn nog geen producten aangemaakt</div>'; return; }
  lijst.innerHTML = _pfProducten.map((p, i) => `
    <div class="card" onclick="pfKiesProduct(${i})">
      <div class="klant-avatar">🖼️</div>
      <div style="flex:1;min-width:0"><div class="klant-naam">${pfEsc(p.naam)}</div>
      <div class="klant-adres">${p.aantal} item${p.aantal === 1 ? '' : 's'}</div></div>
      <div class="klant-pijl">›</div>
    </div>`).join('');
}

async function pfKiesProduct(i) {
  const p = _pfProducten[i];
  if (!p) return;
  _pfOpen = p.naam;
  _pfFotoLijst = [];
  const sc = document.querySelector('.screen-content'); if (sc) sc.scrollTop = 0;
  await pfLaadFotos(p.naam);
}

async function pfLaadFotos(naam) {
  const lijst = document.getElementById('pf-lijst');
  document.getElementById('pf-terug').style.display = 'block';
  document.getElementById('pf-sub').textContent = naam;
  lijst.innerHTML = '<div class="laad-scherm"><div class="spinner"></div><div>Foto\'s laden...</div></div>';
  try {
    let items = [];
    let data = await graphGet(pfUrl(pfBasisPad() + '/' + naam) + ':/children?$select=id,name,file,parentReference&$expand=thumbnails&$top=999');
    items = items.concat(data.value || []);
    let guard = 0;
    while (data['@odata.nextLink'] && guard++ < 20) {
      data = await graphGet(String(data['@odata.nextLink']).replace('https://graph.microsoft.com/v1.0', ''));
      items = items.concat(data.value || []);
    }
    if (_pfOpen !== naam) return;
    _pfFotoLijst = items.filter(i => i.file && /\.(jpe?g|png|webp|gif)$/i.test(i.name || '')).map(i => {
      const th = i.thumbnails && i.thumbnails[0];
      return {
        id: i.id, driveId: i.parentReference && i.parentReference.driveId,
        naam: i.name, veilig: naam, datum: '',
        thumb: th ? ((th.medium && th.medium.url) || (th.small && th.small.url) || (th.large && th.large.url) || null) : null,
        dl: null, dlTijd: 0,
      };
    }).sort((a, b) => a.naam.localeCompare(b.naam, 'nl'));
    pfRender();
  } catch (e) {
    lijst.innerHTML = `<div class="leeg-dag">⚠️ ${pfEsc(vertaalFout(e))}</div>`;
  }
}

function pfTerug() {
  _pfOpen = null;
  _pfFotoLijst = [];
  pfRender();
}

// Vergroten via de bestaande foto-viewer (uit fotos.js)
function pfOpenViewer(j) {
  _fotoViewer.lijst = _pfFotoLijst;
  _fotoViewer.idx = j;
  document.getElementById('foto-viewer').classList.add('open');
  fotoToonViewer();
}

// ── Zelfstandig: eigen pagina + tabblad ───────────────────────
(function() {
  function bouw() {
    const sc = document.querySelector('.screen-content');
    const bar = document.querySelector('.tab-bar');
    if (!sc || !bar || document.getElementById('page-productfotos')) return;
    const avatar = document.getElementById('gebruiker-avatar');

    const page = document.createElement('div');
    page.className = 'page';
    page.id = 'page-productfotos';
    page.innerHTML = `
      <div class="app-topbar">
        <div><div class="app-titel">Productfoto's</div><div class="app-sub" id="pf-sub">—</div></div>
        <div class="topbar-rechts">
          <div class="refresh-btn" id="refresh-productfotos" onclick="pfVervers(this)" title="Vernieuwen">⟳</div>
          <div class="avatar" onclick="uitloggen()" title="Uitloggen">${avatar ? pfEsc(avatar.textContent) : ''}</div>
        </div>
      </div>
      <div class="chip-filter" id="pf-terug" style="display:none"><div class="chip actief" onclick="pfTerug()">‹ Alle producten</div></div>
      <div class="dag-blok" style="padding-top:0" id="pf-lijst"><div class="leeg-dag">Producten laden…</div></div>`;
    sc.appendChild(page);

    const tab = document.createElement('div');
    tab.className = 'tab-item';
    tab.id = 'tab-productfotos';
    tab.onclick = pfOpenTab;
    tab.innerHTML = '<div class="tab-icon">🖼️</div><div class="tab-label">Productfoto\'s</div>';
    bar.appendChild(tab);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', bouw);
  else bouw();
})();
