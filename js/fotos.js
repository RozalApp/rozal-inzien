// ══════════════════════════════════════════════════════════════
// FOTO'S — opleverfoto's per klant (alleen kijken)
// Bron: SharePoint  RozalApp/Opleverfoto's
// Bestandsnaam: <klant>_<yyyy-mm-dd>_<HHmm>_<nr>.jpg
// ══════════════════════════════════════════════════════════════

let _fotoLijst   = [];       // alle foto's
let _fotoGroepen = [];       // zichtbare groepen (per klant)
let _fotoOpen    = {};       // klant-sleutel -> uitgeklapt
let _fotoGeladen = false;
let _fotoBezig   = false;
let _fotoMapPad  = null;
const FOTO_MAPNAMEN = ["Opleverfoto's", 'Opleverfoto’s', 'Opleverfotos'];

function fotoEncPad(pad) {
  return pad.split('/').map(s => encodeURIComponent(s).replace(/'/g, '%27')).join('/');
}
function fotoLeesbaar(veilig) { return String(veilig).replace(/_+/g, ' ').trim(); }
function fotoDatumNL(d) {
  const m = String(d || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? `${m[3]}-${m[2]}-${m[1]}` : (d || '');
}

async function fotoHaalLijst(pad) {
  let url = `/sites/${CONFIG.spHost}/drive/root:/${fotoEncPad(pad)}:/children?$select=id,name,parentReference&$expand=thumbnails&$top=999`;
  let items = [];
  let data = await graphGet(url);
  items = items.concat(data.value || []);
  let guard = 0;
  while (data['@odata.nextLink'] && guard++ < 20) {
    data = await graphGet(String(data['@odata.nextLink']).replace('https://graph.microsoft.com/v1.0', ''));
    items = items.concat(data.value || []);
  }
  return items;
}

async function fotosLaad() {
  const basis = CONFIG.docPad + '/RozalApp/';
  const kandidaten = _fotoMapPad ? [_fotoMapPad] : FOTO_MAPNAMEN.map(n => basis + n);
  let items = null, laatste = null;
  for (const pad of kandidaten) {
    try { items = await fotoHaalLijst(pad); _fotoMapPad = pad; break; }
    catch (e) { laatste = e; }
  }
  if (!items) {
    if (laatste && laatste.status && laatste.status !== 404) throw laatste;
    _fotoLijst = [];
    return;
  }
  const fotos = [];
  items.forEach(f => {
    const m = String(f.name || '').match(/^(.+)_(\d{4}-\d{2}-\d{2})_(\d{3,6})_(\d+)\.jpe?g$/i);
    if (!m) return;
    const th = f.thumbnails && f.thumbnails[0];
    const tu = th ? ((th.medium && th.medium.url) || (th.small && th.small.url) || (th.large && th.large.url) || null) : null;
    fotos.push({
      id: f.id, driveId: f.parentReference && f.parentReference.driveId,
      naam: f.name, veilig: m[1], datum: m[2], tijd: m[3], nr: parseInt(m[4], 10),
      thumb: tu, dl: null, dlTijd: 0,
    });
  });
  fotos.sort((a, b) => (a.datum + a.tijd).localeCompare(b.datum + b.tijd) || a.nr - b.nr);
  _fotoLijst = fotos;
}

// ── Tab openen / verversen ────────────────────────────────────
async function fotosTabOpen() {
  if (_fotoGeladen) { fotosRender(); return; }
  await fotosVervers();
}

async function fotosVervers() {
  if (_fotoBezig) return;
  _fotoBezig = true;
  const lijst = document.getElementById('fotos-lijst');
  if (lijst && !_fotoLijst.length) lijst.innerHTML = '<div class="laad-scherm"><div class="spinner"></div><div>Foto\'s laden...</div></div>';
  try {
    await fotosLaad();
    _fotoGeladen = true;
    fotosRender();
  } catch (e) {
    if (lijst) lijst.innerHTML = `<div class="leeg-dag">⚠️ ${escapeHtml(vertaalFout(e))}</div>`;
  } finally {
    _fotoBezig = false;
  }
}

// ── Lijst per klant ───────────────────────────────────────────
function fotosRender() {
  const lijst = document.getElementById('fotos-lijst');
  const sub = document.getElementById('fotos-sub');
  if (!lijst) return;

  const zoek = (document.getElementById('fotos-zoek').value || '').toLowerCase().trim().replace(/\s+/g, ' ');
  const van = document.getElementById('fotos-van').value || '';
  const tot = document.getElementById('fotos-tot').value || '';

  const fotos = _fotoLijst.filter(f => {
    if (zoek && fotoLeesbaar(f.veilig).toLowerCase().indexOf(zoek) === -1) return false;
    if (van && f.datum < van) return false;
    if (tot && f.datum > tot) return false;
    return true;
  });

  const perKlant = {};
  fotos.forEach(f => {
    const s = String(f.veilig).toLowerCase();
    if (!perKlant[s]) perKlant[s] = { sleutel: s, naam: fotoLeesbaar(f.veilig), fotos: [], dagen: {} };
    perKlant[s].fotos.push(f);
    (perKlant[s].dagen[f.datum] = perKlant[s].dagen[f.datum] || []).push(f);
  });
  const groepen = Object.values(perKlant);
  groepen.forEach(g => { g.laatste = g.fotos.reduce((m, f) => f.datum > m ? f.datum : m, ''); });
  groepen.sort((a, b) => b.laatste.localeCompare(a.laatste) || a.naam.localeCompare(b.naam));
  _fotoGroepen = groepen;

  sub.textContent = `${groepen.length} klant${groepen.length === 1 ? '' : 'en'} · ${fotos.length} foto's`;

  if (!groepen.length) {
    lijst.innerHTML = `<div class="leeg-dag">${_fotoLijst.length ? 'Geen foto\'s met deze filters' : 'Er zijn nog geen opleverfoto\'s'}</div>`;
    return;
  }

  const direct = groepen.length === 1 || zoek !== '';
  lijst.innerHTML = groepen.map((g, gi) => {
    const open = _fotoOpen[g.sleutel] !== undefined ? _fotoOpen[g.sleutel] : direct;
    let html = `<div class="card foto-kaart"><div class="foto-kop" onclick="fotosToggle(${gi})">
      <div class="klant-avatar">📷</div>
      <div style="flex:1;min-width:0"><div class="klant-naam">${escapeHtml(g.naam)}</div>
      <div class="klant-adres">${g.fotos.length} foto's · laatst ${escapeHtml(fotoDatumNL(g.laatste))}</div></div>
      <div class="klant-pijl">${open ? '⌄' : '›'}</div></div>`;
    if (open) {
      html += `<button class="foto-add-btn" onclick="fotoToevoegenStart(${gi})">📷 Foto's toevoegen</button>`;
      Object.keys(g.dagen).sort().reverse().forEach(d => {
        html += `<div class="foto-dag">${escapeHtml(fotoDatumNL(d))}</div><div class="foto-thumbs">`;
        g.dagen[d].forEach(f => {
          const j = g.fotos.indexOf(f);
          html += f.thumb
            ? `<img class="foto-thumb" loading="lazy" src="${escapeHtml(f.thumb)}" onclick="fotoOpenViewer(${gi},${j})">`
            : `<div class="foto-thumb foto-leeg" onclick="fotoOpenViewer(${gi},${j})">🖼️</div>`;
        });
        html += '</div>';
      });
    }
    return html + '</div>';
  }).join('');
}

function fotosToggle(gi) {
  const g = _fotoGroepen[gi];
  if (!g) return;
  let nu = _fotoOpen[g.sleutel];
  if (nu === undefined) nu = _fotoGroepen.length === 1 || !!(document.getElementById('fotos-zoek').value || '').trim();
  _fotoOpen[g.sleutel] = !nu;
  fotosRender();
}

function fotosWisFilters() {
  ['fotos-zoek', 'fotos-van', 'fotos-tot'].forEach(id => { const e = document.getElementById(id); if (e) e.value = ''; });
  fotosRender();
}

// ── Vergroten (volledige foto pas ophalen na tikken) ──────────
let _fotoViewer = { lijst: [], idx: 0, teller: 0 };

async function fotoDownloadUrl(f) {
  if (f.dl && Date.now() - f.dlTijd < 20 * 60000) return f.dl;
  const item = await graphGet(`/drives/${f.driveId}/items/${f.id}`);
  const url = item['@microsoft.graph.downloadUrl'];
  if (!url) throw new Error('Geen downloadlink');
  f.dl = url; f.dlTijd = Date.now();
  return url;
}

function fotoOpenViewer(gi, j) {
  const g = _fotoGroepen[gi];
  if (!g) return;
  _fotoViewer.lijst = g.fotos;
  _fotoViewer.idx = j;
  document.getElementById('foto-viewer').classList.add('open');
  fotoToonViewer();
}

function fotoSluitViewer() {
  document.getElementById('foto-viewer').classList.remove('open');
  fotoZoomReset();
  _fotoViewer.teller++;
}

function fotoViewerVolgende(stap) {
  const n = _fotoViewer.lijst.length;
  if (n < 2) return;
  _fotoViewer.idx = (_fotoViewer.idx + stap + n) % n;
  fotoToonViewer();
}

async function fotoToonViewer() {
  const f = _fotoViewer.lijst[_fotoViewer.idx];
  const img = document.getElementById('foto-viewer-img');
  const status = document.getElementById('foto-viewer-status');
  if (!f) return;
  const mijn = ++_fotoViewer.teller;
  fotoZoomReset();
  document.getElementById('foto-viewer-titel').textContent =
    `${_fotoViewer.idx + 1} / ${_fotoViewer.lijst.length} · ${fotoLeesbaar(f.veilig)} · ${fotoDatumNL(f.datum)}`;
  img.style.display = 'none';
  status.style.display = 'block';
  status.textContent = '⏳ Foto ophalen...';
  try {
    const url = await fotoDownloadUrl(f);
    if (mijn !== _fotoViewer.teller) return;
    img.onload = () => { if (mijn === _fotoViewer.teller) { status.style.display = 'none'; img.style.display = 'block'; } };
    img.onerror = () => { if (mijn === _fotoViewer.teller) status.textContent = '⚠️ Foto kon niet worden geladen'; };
    img.src = url;
  } catch (e) {
    if (mijn === _fotoViewer.teller) status.textContent = '⚠️ ' + vertaalFout(e);
  }
}

// ── Gebaren in de viewer: pinch = zoomen, slepen = verplaatsen, dubbeltik = zoom,
//    veeg (alleen als niet ingezoomd) = vorige/volgende foto ──────────────
const _zoom = { s: 1, x: 0, y: 0 };
function fotoZoomToepassen() {
  const img = document.getElementById('foto-viewer-img');
  if (img) img.style.transform = `translate(${_zoom.x}px, ${_zoom.y}px) scale(${_zoom.s})`;
}
function fotoZoomReset() { _zoom.s = 1; _zoom.x = 0; _zoom.y = 0; fotoZoomToepassen(); }

(function() {
  const open = () => { const v = document.getElementById('foto-viewer'); return v && v.classList.contains('open'); };
  let g = null;              // lopend gebaar
  let laatsteTik = 0;
  const afstand = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);

  document.addEventListener('touchstart', e => {
    if (!open()) return;
    if (e.touches.length === 1) {
      g = { multi: false, x0: e.touches[0].clientX, y0: e.touches[0].clientY, tx: _zoom.x, ty: _zoom.y, t0: Date.now(), verplaatst: false };
    } else if (e.touches.length >= 2 && g) {
      g.multi = true;
      g.d0 = afstand(e.touches); g.s0 = _zoom.s;
    } else if (e.touches.length >= 2) {
      g = { multi: true, d0: afstand(e.touches), s0: _zoom.s, verplaatst: true };
    }
  }, { passive: true });

  document.addEventListener('touchmove', e => {
    if (!open() || !g) return;
    e.preventDefault();
    if (e.touches.length >= 2 && g.d0) {
      g.verplaatst = true;
      _zoom.s = Math.min(5, Math.max(1, g.s0 * afstand(e.touches) / g.d0));
      fotoZoomToepassen();
    } else if (e.touches.length === 1 && !g.multi) {
      const dx = e.touches[0].clientX - g.x0, dy = e.touches[0].clientY - g.y0;
      if (Math.abs(dx) > 8 || Math.abs(dy) > 8) g.verplaatst = true;
      if (_zoom.s > 1) { _zoom.x = g.tx + dx; _zoom.y = g.ty + dy; fotoZoomToepassen(); }
    }
  }, { passive: false });

  document.addEventListener('touchend', e => {
    if (!open() || !g) return;
    if (e.touches.length > 0) return;              // nog een vinger op het scherm
    const gebaar = g; g = null;
    if (_zoom.s < 1.05) fotoZoomReset();
    if (gebaar.multi) return;                      // pinch: nooit naar andere foto

    const t = e.changedTouches[0];
    const dx = t.clientX - gebaar.x0, dy = t.clientY - gebaar.y0;
    if (!gebaar.verplaatst && Date.now() - gebaar.t0 < 300) {   // tik
      if (e.target && e.target.closest && e.target.closest('.foto-viewer-nav, .foto-viewer-sluit')) return;
      if (Date.now() - laatsteTik < 350) {                       // dubbeltik
        if (_zoom.s > 1) fotoZoomReset(); else { _zoom.s = 2.5; _zoom.x = 0; _zoom.y = 0; fotoZoomToepassen(); }
        laatsteTik = 0;
      } else laatsteTik = Date.now();
      return;
    }
    if (_zoom.s === 1 && Math.abs(dx) > 60 && Math.abs(dx) > Math.abs(dy) * 1.5) fotoViewerVolgende(dx < 0 ? 1 : -1);
  }, { passive: true });
})();


// ══════════════════════════════════════════════════════════════
// FOTO'S TOEVOEGEN (gemaakt met de iPhone)
// Bestandsnaam precies zoals de tablet: <klant>_<yyyy-mm-dd>_<HHmmss>_<nr>.jpg
// in SharePoint RozalApp/Opleverfoto's.
// ══════════════════════════════════════════════════════════════
const FOTO_MAX_PX = 2048;
let _fotoDoelVeilig = null;   // klantnaam in bestandsnaam-vorm waar de foto's heen gaan
let _fotoUploadBezig = false;

function fotoVeilig(naam) {
  return String(naam || '').trim().replace(/[^a-zA-Z0-9_\-]/g, '_').replace(/^_+|_+$/g, '');
}

// Bij een klant die al foto's heeft: dezelfde schrijfwijze als de bestaande foto's
function fotoToevoegenStart(gi) {
  const g = _fotoGroepen[gi];
  if (!g || !g.fotos.length) return;
  fotoKiesBestanden(g.fotos[0].veilig);
}

function fotoKiesBestanden(veilig) {
  if (_fotoUploadBezig) { alert('Er wordt al een foto geüpload. Even wachten.'); return; }
  _fotoDoelVeilig = veilig;
  const inp = document.getElementById('foto-upload-input');
  if (inp) { inp.value = ''; inp.click(); }
}

function fotoLeesAfbeelding(bestand) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(bestand);
    const img = new Image();
    img.onload = () => { URL.revokeObjectURL(url); resolve(img); };
    img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('Foto kon niet gelezen worden')); };
    img.src = url;
  });
}

async function fotoMaakJpeg(bestand) {
  const img = await fotoLeesAfbeelding(bestand);
  const schaal = Math.min(1, FOTO_MAX_PX / Math.max(img.naturalWidth, img.naturalHeight));
  const w = Math.max(1, Math.round(img.naturalWidth * schaal));
  const h = Math.max(1, Math.round(img.naturalHeight * schaal));
  const cv = document.createElement('canvas');
  cv.width = w; cv.height = h;
  cv.getContext('2d').drawImage(img, 0, 0, w, h);
  const blob = await new Promise(res => cv.toBlob(res, 'image/jpeg', 0.85));
  if (!blob) throw new Error('Foto omzetten mislukt');
  return blob;
}

async function fotoUploadGekozen(files) {
  const lijst = Array.from(files || []);
  const inp = document.getElementById('foto-upload-input');
  if (!lijst.length || !_fotoDoelVeilig || _fotoUploadBezig) return;
  const veilig = _fotoDoelVeilig;

  _fotoUploadBezig = true;
  const sub = document.getElementById('fotos-sub');
  const oudeSub = sub ? sub.textContent : '';
  const d = new Date();
  const p = n => String(n).padStart(2, '0');
  const datum = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
  const tijd = `${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
  const map = _fotoMapPad || (CONFIG.docPad + '/RozalApp/' + FOTO_MAPNAMEN[0]);

  let gelukt = 0; const fouten = [];
  for (let i = 0; i < lijst.length; i++) {
    if (sub) sub.textContent = `⏳ Foto ${i + 1} van ${lijst.length} uploaden...`;
    try {
      const blob = await fotoMaakJpeg(lijst[i]);
      const naam = `${veilig}_${datum}_${tijd}_${i + 1}.jpg`;
      await graphSchrijf('PUT',
        `/sites/${CONFIG.spHost}/drive/root:/${fotoEncPad(map + '/' + naam)}:/content?@microsoft.graph.conflictBehavior=rename`,
        blob, 'image/jpeg');
      gelukt++;
    } catch (e) {
      fouten.push(e && e.message ? e.message : 'onbekende fout');
    }
  }
  _fotoUploadBezig = false;
  if (inp) inp.value = '';
  if (sub) sub.textContent = oudeSub;

  if (gelukt) {
    _fotoGeladen = false;
    await fotosVervers();
  }
  if (fouten.length) alert(`${gelukt} van ${lijst.length} foto's geüpload.\nFout: ${fouten[0]}`);
  else alert(`✅ ${gelukt} foto${gelukt === 1 ? '' : "'s"} toegevoegd`);
}

// ── Foto's toevoegen voor een klant zonder foto's: klant kiezen ──
function fotoNieuweKlantKiezen() {
  let el = document.getElementById('foto-klantkies');
  if (!el) {
    el = document.createElement('div');
    el.id = 'foto-klantkies';
    el.className = 'foto-klantkies';
    el.innerHTML = `<div class="foto-klantkies-box">
      <div style="font-weight:700;margin-bottom:8px">Foto's toevoegen voor...</div>
      <input id="foto-klantkies-zoek" placeholder="Zoek klant..." oninput="fotoKlantKiesLijst()" autocomplete="off">
      <div id="foto-klantkies-lijst"></div>
      <div class="foto-add-btn" style="text-align:center;margin-top:10px" onclick="fotoKlantKiesSluit()">Annuleren</div>
    </div>`;
    document.body.appendChild(el);
  }
  el.style.display = 'flex';
  document.getElementById('foto-klantkies-zoek').value = '';
  fotoKlantKiesLijst();
}

function fotoKlantKiesSluit() {
  const el = document.getElementById('foto-klantkies');
  if (el) el.style.display = 'none';
}

function fotoKlantKiesNamen() {
  // Eerst de namen uit de planning (zoals de tablet ze gebruikt), recent/aankomend bovenaan
  const nu = Date.now();
  const uitPlanning = {};
  (typeof alleAfspraken !== 'undefined' ? alleAfspraken : []).forEach(a => {
    if (!a.naam || !/montage|reparatie/i.test(a.type || '')) return;
    const dagen = Math.abs((new Date(a.datum).getTime() - nu) / 86400000);
    if (uitPlanning[a.naam] === undefined || dagen < uitPlanning[a.naam]) uitPlanning[a.naam] = dagen;
  });
  const planningNamen = Object.keys(uitPlanning).sort((a, b) => uitPlanning[a] - uitPlanning[b]);
  const klantNamen = (typeof alleKlanten !== 'undefined' ? alleKlanten : [])
    .map(k => [k.voornaam, k.achternaam].filter(Boolean).join(' ').trim() || k.bedrijf)
    .filter(Boolean);
  const gezien = {}; const uit = [];
  planningNamen.concat(klantNamen).forEach(n => {
    const sl = n.toLowerCase();
    if (!gezien[sl]) { gezien[sl] = true; uit.push(n); }
  });
  return uit;
}

function fotoKlantKiesLijst() {
  const q = (document.getElementById('foto-klantkies-zoek').value || '').toLowerCase().trim();
  const namen = fotoKlantKiesNamen().filter(n => !q || n.toLowerCase().includes(q)).slice(0, 40);
  const lijst = document.getElementById('foto-klantkies-lijst');
  lijst.innerHTML = namen.length
    ? namen.map((n, i) => `<div class="foto-klantkies-item" data-i="${i}">${escapeHtml(n)}</div>`).join('')
    : '<div style="padding:12px;color:#888">Geen klant gevonden</div>';
  lijst.querySelectorAll('.foto-klantkies-item').forEach(el => {
    el.onclick = () => {
      const naam = namen[Number(el.dataset.i)];
      fotoKlantKiesSluit();
      fotoKiesBestanden(fotoVeilig(naam));
    };
  });
}
