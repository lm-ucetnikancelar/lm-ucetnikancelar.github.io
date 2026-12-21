// VERZE 2026-12-21 09:26 · LM účetní kancelář · Prijem.gs   (při vložení zkontrolujte ve Správě → Nastavení → Verze serveru)
const VERZE_PRIJEM = '2026-12-21 09:26';
/**
 * LENKA – Prijem.gs
 * ----------------------------------------------------------------------------
 * API pro aplikace na GitHub Pages (Odesílání a Správa) a příjem dokladů.
 *
 * Rychlé nahrávání: telefon si pro každou stránku vyžádá jednorázovou adresu
 * (resumable upload Google Disku) a soubor posílá PŘÍMO na Disk, bez Apps Scriptu.
 * Po poslední stránce zavolá „hotovo“: doklad dostane číslo a zapíše se do listu Příjem.
 * Víc stránek jednoho dokladu se spojí do PDF až tady na serveru (spojitStranky).
 *
 *   LENKA – doklady / <Odesílatel> / RRRR-MM-DD_D00001.jpg   (jedna stránka)
 *   LENKA – doklady / <Odesílatel> / RRRR-MM-DD_D00002.pdf   (víc stránek, spojeno na serveru)
 */

// ============================================================================
// VSTUPY WEBOVÉ APLIKACE
// ============================================================================
/** Stará adresa /exec?k=… → přesměrování do nové aplikace. */
function doGet(e) {
  const k = (e && e.parameter && e.parameter.k) || '';
  const odkaz = /^[a-f0-9]{32}$/.test(k) ? odkazOdesilatele_(k) : ADRESA_APLIKACE;
  return HtmlService.createHtmlOutput(
    '<p style="font-family:sans-serif;font-size:18px;padding:20px">Aplikace pro odesílání dokladů se přesunula.<br><br>' +
    '<a target="_top" href="' + odkaz + '">👉 Otevřít novou aplikaci</a></p>')
    .setTitle('LENKA').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Všechna volání z aplikací: POST s JSON v těle (Content-Type text/plain kvůli CORS). */
function doPost(e) {
  let vysledek;
  try {
    const p = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const akce = String(p.akce || '');
    vysledek = { ok: true, data: akce.indexOf('sprava_') === 0 ? apiSprava_(p)
      : akce.indexOf('ucetni_') === 0 ? apiUcetni_(p) : apiOdesilatel_(p) };
  } catch (err) {
    vysledek = { ok: false, chyba: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(vysledek)).setMimeType(ContentService.MimeType.JSON);
}

// ============================================================================
// API APLIKACE ODESÍLÁNÍ
// ============================================================================
function apiOdesilatel_(p) {
  const od = najdiOdesilatele_(p.k);
  if (!od) throw new Error('Neplatný nebo vypnutý odkaz. Obraťte se na účetní.');
  const cfg = cfg_();

  switch (p.akce) {
    case 'odesilatel':
      return { jmeno: od.jmeno, maxMb: cfg.maxMb, pripony: cfg.pripony, osoby: od.osoby };

    case 'pridat_osobu': {
      // Nový člověk, který posílá za tuto školu (přidá se sám na jejím odkazu)
      const jmeno = String(p.jmeno || '').replace(/\s+/g, ' ').trim();
      if (!platneJmenoOsoby_(jmeno)) throw new Error('Zadejte jméno i příjmení, např. Jana Nováková.');
      const sh = SpreadsheetApp.openById(prop_('SPREADSHEET_ID')).getSheetByName(LIST_ODESILATELE);
      return { osoby: pridejOsobu_(sh, od.radek, jmeno, emaily_(p.email).split(', ')[0] || '') };
    }

    case 'zacni': {
      // Jednorázová adresa pro přímé nahrání jedné stránky na Disk
      const ext = kontrolaSouboru_(p.nazev, p.typ, p.velikost, cfg);
      const origin = String(p.origin || '');
      if (!/^https:\/\/[a-z0-9.-]+(:\d+)?$/i.test(origin)) throw new Error('Neplatný původ požadavku.');
      const meta = { name: '_' + p.uid + '.' + ext, parents: [slozkaOdesilatele_(od).getId()] };
      const r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true&fields=id', {
        method: 'post', contentType: 'application/json; charset=UTF-8', payload: JSON.stringify(meta),
        headers: {
          Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
          'X-Upload-Content-Type': p.typ || 'application/octet-stream',
          'X-Upload-Content-Length': String(p.velikost),
          Origin: origin,   // bez něj Disk nepovolí nahrávání z prohlížeče (CORS)
        },
        muteHttpExceptions: true,
      });
      const h = r.getAllHeaders();
      const url = h.Location || h.location;
      if (r.getResponseCode() !== 200 || !url) throw new Error('Disk odmítl nahrávání (' + r.getResponseCode() + ').');
      return { url };
    }

    case 'nahraj': {
      // Záložní cesta, když přímé nahrání neprojde: soubor jde přes Apps Script
      const ext = kontrolaSouboru_(p.nazev, p.typ, p.velikost, cfg);
      const bajty = Utilities.base64Decode(p.data);
      const f = slozkaOdesilatele_(od).createFile(Utilities.newBlob(bajty, p.typ || 'application/octet-stream', '_' + p.uid + '.' + ext));
      return { id: f.getId() };
    }

    case 'hotovo': return dokladHotovy_(od, p);

    case 'zrus': {
      // Zrušený rozpracovaný doklad: už nahrané stránky do koše
      const slozkaId = slozkaOdesilatele_(od).getId();
      (p.stranky || []).slice(0, 100).forEach(id => {
        try {
          const f = DriveApp.getFileById(id);
          if (f.getName().charAt(0) === '_' && f.getParents().next().getId() === slozkaId) f.setTrashed(true);
        } catch (e) { /* už neexistuje */ }
      });
      return {};
    }

    case 'over': {
      const uids = (p.uids || []).filter(u => /^[A-Za-z0-9-]{8,64}$/.test(u)).slice(0, 200);
      return jizPrijato_(SpreadsheetApp.openById(prop_('SPREADSHEET_ID')), uids);
    }
    default: throw new Error('Neznámá akce.');
  }
}

function kontrolaSouboru_(nazev, typ, velikost, cfg) {
  const ext = pripona_(nazev, typ);
  if (cfg.pripony.indexOf(ext) === -1) throw new Error('Nepodporovaný typ souboru (' + (ext || typ) + '). Pošlete fotku nebo PDF.');
  if (!(Number(velikost) > 0)) throw new Error('Prázdný soubor.');
  if (Number(velikost) > cfg.maxMb * 1024 * 1024) throw new Error('Soubor je větší než ' + cfg.maxMb + ' MB.');
  return ext;
}

/**
 * Doklad je kompletní: přidělí číslo, přejmenuje soubory a zapíše řádek do Příjmu.
 * p = { k, uid, stranky: [ID souborů na Disku v pořadí], poznamka, posila (jméno a příjmení toho, kdo posílá) }
 */
function dokladHotovy_(od, p) {
  if (!/^[A-Za-z0-9-]{8,64}$/.test(p.uid || '')) throw new Error('Chybí ID odeslání.');
  const ids = (p.stranky || []).slice(0, 100);
  if (!ids.length) throw new Error('Doklad nemá žádnou stránku.');
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));

  const lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000);
  try {
    const uz = jizPrijato_(ss, [p.uid])[p.uid];
    if (uz) return { nazev: uz };   // opakované volání (telefon nedostal odpověď)

    // Soubory musí být čerstvě nahrané do složky tohoto odesílatele
    const slozkaId = slozkaOdesilatele_(od).getId();
    const soubory = ids.map(id => {
      const f = DriveApp.getFileById(id);
      if (f.getName().charAt(0) !== '_' || !f.getParents().hasNext() || f.getParents().next().getId() !== slozkaId) {
        throw new Error('Stránka dokladu nebyla nalezena.');
      }
      return f;
    });

    const props = PropertiesService.getScriptProperties();
    const cislo = Number(props.getProperty('POSLEDNI_DOKLAD') || 0) + 1;
    props.setProperty('POSLEDNI_DOKLAD', String(cislo));
    const doklad = 'D' + String(cislo).padStart(5, '0');
    const ted = new Date();
    const zaklad = Utilities.formatDate(ted, Session.getScriptTimeZone(), 'yyyy-MM-dd') + '_' + doklad;
    const ext = f => (/\.([a-z0-9]+)$/i.exec(f.getName()) || [, 'bin'])[1].toLowerCase();
    const kb = Math.round(soubory.reduce((s, f) => s + f.getSize(), 0) / 1024);

    let nazev, url, stav, stranky = '';
    if (soubory.length === 1) {
      nazev = zaklad + '.' + ext(soubory[0]);
      soubory[0].setName(nazev);
      url = soubory[0].getUrl();
      stav = 'Hotovo';
    } else {
      soubory.forEach((f, i) => f.setName(zaklad + '_s' + (i + 1) + '.' + ext(f)));
      nazev = zaklad + '.pdf';
      url = soubory[0].getUrl();
      stav = 'Spojuje se';
      stranky = ids.join(',');
      naplanujSpojeni_();
    }

    const pr = ss.getSheetByName(LIST_PRIJEM);
    if (pr.getRange(1, PR.POSILA).getValue() !== PR_HLAVICKA[PR.POSILA - 1]) {
      pr.getRange(1, PR.POSILA).setValue(PR_HLAVICKA[PR.POSILA - 1]).setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
    }
    // Starší uložená stránka v telefonu jméno neposílá → doklad se přijme i tak (nesmí se ztratit)
    pr.appendRow([ted, od.jmeno, doklad, soubory.length, nazev, kb,
      String(p.poznamka || '').slice(0, 500), url, p.uid, stav, stranky, String(p.posila || '').replace(/\s+/g, ' ').trim().slice(0, 80)]);
    const sh = ss.getSheetByName(LIST_ODESILATELE);
    // Kdo posílá a ještě není u školy (např. přidal se bez signálu) → přidat
    const posila = String(p.posila || '').replace(/\s+/g, ' ').trim();
    if (platneJmenoOsoby_(posila)) pridejOsobu_(sh, od.radek, posila);
    sh.getRange(od.radek, OD.POSLEDNI).setValue(ted);
    sh.getRange(od.radek, OD.POCET).setValue((Number(sh.getRange(od.radek, OD.POCET).getValue()) || 0) + 1);
    CacheService.getScriptCache().put('u_' + p.uid, nazev, 21600);
    if (stav === 'Hotovo') { try { naplanujZpracovani_(); } catch (e) { /* zpracuje pravidelný běh */ } }
    try { if (typeof naplanujUpozorneni_ === 'function') naplanujUpozorneni_(); } catch (e) { /* upozornění pošle příští doklad nebo denní běh */ }
    return { nazev };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// SPOJENÍ STRÁNEK DO PDF (na serveru, spouští se samo ~1 min po odeslání)
// ============================================================================
function naplanujSpojeni_() {
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'spojitStranky')) return;
  ScriptApp.newTrigger('spojitStranky').timeBased().after(20 * 1000).create();
}

async function spojitStranky() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'spojitStranky')
    .forEach(t => ScriptApp.deleteTrigger(t));
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const pr = ss.getSheetByName(LIST_PRIJEM);
  const posledni = pr.getLastRow();
  if (posledni < 2) return;
  const od = Math.max(2, posledni - 499);
  const data = pr.getRange(od, 1, posledni - od + 1, PR_HLAVICKA.length).getValues();
  const zacatek = Date.now();
  let zbyva = false;

  for (let i = 0; i < data.length; i++) {
    const stav = String(data[i][PR.STAV - 1]);
    if (stav.indexOf('Spojuje se') !== 0) continue;
    if (Date.now() - zacatek > 4 * 60 * 1000) { zbyva = true; break; }   // limit běhu skriptu
    const radek = od + i;
    try {
      const ids = String(data[i][PR.STRANKY - 1]).split(',').filter(Boolean);
      const stranky = ids.map(id => DriveApp.getFileById(id));
      const pdf = await spojDoPdf_(stranky);
      const slozka = stranky[0].getParents().next();
      const f = slozka.createFile(Utilities.newBlob(pdf, 'application/pdf', data[i][PR.NAZEV - 1]));
      stranky.forEach(s => s.setTrashed(true));   // jednotlivé stránky do koše (30 dní obnovitelné)
      pr.getRange(radek, PR.KB).setValue(Math.round(f.getSize() / 1024));
      pr.getRange(radek, PR.SOUBOR).setValue(f.getUrl());
      pr.getRange(radek, PR.STAV).setValue('Hotovo');
      pr.getRange(radek, PR.STRANKY).setValue('');
    } catch (err) {
      const pokus = (Number((/pokus (\d+)/.exec(stav) || [, 1])[1]) || 1) + 1;
      if (pokus > 3) {
        pr.getRange(radek, PR.STAV).setValue('Nespojeno – stránky jsou ve složce zvlášť (' + String(err.message || err).slice(0, 80) + ')');
      } else {
        pr.getRange(radek, PR.STAV).setValue('Spojuje se (pokus ' + pokus + ')');
        zbyva = true;
      }
    }
  }
  if (zbyva) naplanujSpojeni_();
  try { naplanujZpracovani_(); } catch (e) { /* zpracuje pravidelný běh */ }
}

/** Spojí stránky (JPG/PNG/PDF, ostatní přes náhled Disku) do jednoho PDF. Vrací bajty. */
async function spojDoPdf_(soubory) {
  const PDFLib = pdfLib_();
  const pdf = await PDFLib.PDFDocument.create();
  const SIRKA = 595;   // A4 šířka v bodech, výška podle poměru stran
  for (const f of soubory) {
    let blob = f.getBlob();
    const typ = blob.getContentType();
    if (typ === 'application/pdf') {
      const zdroj = await PDFLib.PDFDocument.load(new Uint8Array(blob.getBytes()), { ignoreEncryption: true });
      (await pdf.copyPages(zdroj, zdroj.getPageIndices())).forEach(s => pdf.addPage(s));
      continue;
    }
    let bajty = blob.getBytes();
    if (typ !== 'image/jpeg' && typ !== 'image/png') bajty = nahledJpeg_(f.getId());   // náhled Disku je už správně otočený
    const jpg = (bajty[0] & 0xff) === 0xff && (bajty[1] & 0xff) === 0xd8;
    const img = jpg ? await pdf.embedJpg(new Uint8Array(bajty)) : await pdf.embedPng(new Uint8Array(bajty));
    vlozObrazek_(pdf, img, jpg ? exifOtoceni_(bajty) : 1, SIRKA);
  }
  return Array.from(await pdf.save()).map(b => b > 127 ? b - 256 : b);
}

/**
 * Vloží obrázek jako stránku A4 šířky, otočený podle EXIF (telefon fotku často ukládá „naležato“
 * nebo „vzhůru nohama“ a otočení jen zapíše do EXIF; PDF ho nezná, proto se otočí přímo při vložení).
 */
function vlozObrazek_(pdf, img, orientace, sirka) {
  const PDFLib = pdfLib_();
  const nalezato = orientace === 6 || orientace === 8;
  const sirkaObr = nalezato ? img.height : img.width, vyskaObr = nalezato ? img.width : img.height;
  const W = sirka, H = sirka * vyskaObr / sirkaObr, k = sirka / sirkaObr;
  const w = img.width * k, h = img.height * k;   // rozměry obrázku před otočením
  const strana = pdf.addPage([W, H]);
  if (orientace === 3) strana.drawImage(img, { x: W, y: H, width: w, height: h, rotate: PDFLib.degrees(180) });
  else if (orientace === 6) strana.drawImage(img, { x: 0, y: H, width: w, height: h, rotate: PDFLib.degrees(-90) });
  else if (orientace === 8) strana.drawImage(img, { x: W, y: 0, width: w, height: h, rotate: PDFLib.degrees(90) });
  else strana.drawImage(img, { x: 0, y: 0, width: w, height: h });
  return strana;
}

/** Hodnota EXIF Orientation (1 = beze změny, 3 = 180°, 6 = 90° doprava, 8 = 90° doleva) z bajtů JPEG. */
function exifOtoceni_(b) {
  const u = i => b[i] & 0xff;
  let i = 2;
  while (i + 4 < b.length && u(i) === 0xff) {
    const znacka = u(i + 1), delka = u(i + 2) * 256 + u(i + 3);
    if (znacka === 0xe1 && u(i + 4) === 0x45 && u(i + 5) === 0x78 && u(i + 6) === 0x69 && u(i + 7) === 0x66) {
      const t = i + 10, le = u(t) === 0x49;
      const c16 = j => le ? u(j) + u(j + 1) * 256 : u(j) * 256 + u(j + 1);
      const c32 = j => le ? c16(j) + c16(j + 2) * 65536 : c16(j) * 65536 + c16(j + 2);
      const ifd = t + c32(t + 4), n = c16(ifd);
      for (let k = 0; k < n; k++) {
        const e = ifd + 2 + k * 12;
        if (c16(e) === 0x0112) { const o = c16(e + 8); return [1, 3, 6, 8].indexOf(o) >= 0 ? o : 1; }
      }
      return 1;
    }
    if (znacka === 0xda) break;   // začátek obrazových dat, EXIF už nebude
    i += 2 + delka;
  }
  return 1;
}

/** HEIC/WEBP/TIFF → JPEG přes náhled, který Disk vytváří sám (až 2400 px). */
function nahledJpeg_(id) {
  const auth = { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } };
  const info = JSON.parse(UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=thumbnailLink&supportsAllDrives=true', auth).getContentText());
  if (!info.thumbnailLink) throw new Error('Disk ještě nepřipravil náhled obrázku');
  return UrlFetchApp.fetch(info.thumbnailLink.replace(/=s\d+$/, '=s2400'), auth).getBlob().getBytes();
}

let PDFLIB_ = null;
function pdfLib_() {
  if (PDFLIB_) return PDFLIB_;
  if (typeof globalThis.setTimeout !== 'function') globalThis.setTimeout = f => { f(); return 0; };
  const kod = UrlFetchApp.fetch('https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js').getContentText();
  new Function(kod).call(globalThis);
  PDFLIB_ = globalThis.PDFLib;
  return PDFLIB_;
}

// ============================================================================
// POMOCNÉ FUNKCE – PŘÍJEM
// ============================================================================
/** Najde ID odeslání v cache a v posledních řádcích listu Příjem. Vrací uid → název souboru. */
function jizPrijato_(ss, uids) {
  const vysledek = {};
  if (!uids.length) return vysledek;
  const c = CacheService.getScriptCache().getAll(uids.map(u => 'u_' + u));
  uids.forEach(u => { if (c['u_' + u]) vysledek[u] = c['u_' + u]; });
  if (Object.keys(vysledek).length === uids.length) return vysledek;
  const pr = ss.getSheetByName(LIST_PRIJEM);
  const posledni = pr.getLastRow();
  if (posledni < 2) return vysledek;
  const od = Math.max(2, posledni - 999);
  const hledane = new Set(uids);
  pr.getRange(od, 1, posledni - od + 1, PR_HLAVICKA.length).getValues().forEach(r => {
    const u = String(r[PR.UID - 1]);
    if (hledane.has(u)) vysledek[u] = r[PR.NAZEV - 1];
  });
  return vysledek;
}

/** Najde AKTIVNÍHO odesílatele podle kódu. */
function najdiOdesilatele_(kod) {
  if (!/^[a-f0-9]{32}$/.test(kod || '')) return null;
  const sh = SpreadsheetApp.openById(prop_('SPREADSHEET_ID')).getSheetByName(LIST_ODESILATELE);
  if (!sh || sh.getLastRow() < 2) return null;
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, OD_HLAVICKA.length).getValues();
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    if (r[OD.KOD - 1] === kod || (!r[OD.KOD - 1] && tokenZOdkazu_(r[OD.ODKAZ - 1]) === kod)) {
      if (r[OD.AKTIVNI - 1] !== true || !String(r[OD.JMENO - 1]).trim()) return null;
      return { jmeno: String(r[OD.JMENO - 1]).trim(), slozkaUrl: r[OD.SLOZKA - 1], radek: i + 2, osoby: rozdelOsoby_(r[OD.OSOBY - 1]) };
    }
  }
  return null;
}

/** Složka podle uloženého odkazu (přejmenování odesílatele tak nic nerozbije). */
function slozkaOdesilatele_(od) {
  if (od.slozka) return od.slozka;
  const m = /folders\/([A-Za-z0-9_-]+)/.exec(String(od.slozkaUrl || ''));
  if (m) { try { od.slozka = DriveApp.getFolderById(m[1]); return od.slozka; } catch (e) { /* smazaná */ } }
  const koren = korenovaSlozka_();
  const nazev = od.jmeno.replace(/[\/\\]/g, '-');
  const it = koren.getFoldersByName(nazev);
  od.slozka = it.hasNext() ? it.next() : koren.createFolder(nazev);
  SpreadsheetApp.openById(prop_('SPREADSHEET_ID')).getSheetByName(LIST_ODESILATELE)
    .getRange(od.radek, OD.SLOZKA).setValue(od.slozka.getUrl());
  return od.slozka;
}

function pripona_(nazev, typ) {
  const m = /\.([a-z0-9]{2,5})$/i.exec(nazev || '');
  if (m) return m[1].toLowerCase();
  return ({
    'image/jpeg': 'jpg', 'image/png': 'png', 'image/heic': 'heic', 'image/heif': 'heif',
    'image/webp': 'webp', 'image/gif': 'gif', 'image/tiff': 'tif', 'application/pdf': 'pdf',
  })[(typ || '').toLowerCase()] || '';
}

// ============================================================================
// DOKLADY VLOŽENÉ RUČNĚ NA DISK (bez aplikace)
// Soubory nahrané přímo do složky dokladů nebo do složky odesílatele se zaevidují
// jako doklady (číslo D…, list Příjem) a dál se zpracují stejně jako odeslané z telefonu.
// Spouští se samo při zpracování (každých 15 min) a při otevření/obnovení přehledu účetní.
// Z editoru lze spustit hned: vybrat „nacistZDisku“ → Spustit.
// ============================================================================
function nacistZDisku() {
  const n = nactiZDisku_(true);
  Logger.log(n ? 'Zaevidováno ručně vložených dokladů: ' + n + '. Rozpoznání proběhne do pár minut.' : 'Žádné nové ručně vložené soubory.');
}

function nactiZDisku_(hned, limit) {
  limit = limit || 50;   // z aplikace účetní jen pár souborů, ať přehled nečeká
  const cache = CacheService.getScriptCache();
  if (!hned && cache.get('disk_skenovan')) return 0;   // nejvýš jednou za minutu
  cache.put('disk_skenovan', '1', 60);
  const typy = /^(image\/|application\/pdf$)/;
  // Rozpracované nahrávání z telefonu (_…) a upravené kopie ze zpracování se neevidují
  const preskocit = n => n.charAt(0) === '_' || /_upraveno\.pdf$/i.test(n);
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const znam = zaevidovaneSoubory_(ss);   // podle ID souboru, ne podle názvu
  const koren = korenovaSlozka_();
  const nalezene = [];
  const projdi = (slozka, kdo) => {
    const it = slozka.getFiles();
    while (it.hasNext() && nalezene.length < limit) {
      const f = it.next();
      if (znam.has(f.getId()) || f.isTrashed() || !typy.test(f.getMimeType()) || preskocit(f.getName())) continue;
      if (Date.now() - f.getLastUpdated().getTime() < 30 * 1000) continue;   // ještě se nahrává
      nalezene.push({ f, kdo });
    }
  };
  projdi(koren, 'Vloženo na Disk');
  const slozky = koren.getFolders();
  while (slozky.hasNext()) {
    const s = slozky.next();
    if (s.getName() === 'originály' || s.getName() === 'Duplicity') continue;
    projdi(s, s.getName());
  }
  if (!nalezene.length) return 0;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(limit < 50 ? 500 : 30 * 1000)) return 0;   // zámek drží jiný běh → příště
  let pocet = 0;
  try {
    const props = PropertiesService.getScriptProperties();
    const tz = Session.getScriptTimeZone();
    const pr = ss.getSheetByName(LIST_PRIJEM);
    const od = ss.getSheetByName(LIST_ODESILATELE);
    const jmena = od.getLastRow() > 1 ? od.getRange(2, OD.JMENO, od.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
    const uz = zaevidovaneSoubory_(ss);   // znovu pod zámkem (mezitím mohl evidovat jiný běh)
    nalezene.forEach(({ f, kdo }) => {
      if (uz.has(f.getId())) return;
      const cislo = Number(props.getProperty('POSLEDNI_DOKLAD') || 0) + 1;
      props.setProperty('POSLEDNI_DOKLAD', String(cislo));
      const doklad = 'D' + String(cislo).padStart(5, '0');
      const ted = new Date();
      const puvodni = f.getName();
      const ext = (/\.([a-z0-9]+)$/i.exec(puvodni) || [, pripona_(puvodni, f.getMimeType()) || 'bin'])[1].toLowerCase();
      const den = (/^(\d{4}-\d{2}-\d{2})/.exec(puvodni) || [, Utilities.formatDate(ted, tz, 'yyyy-MM-dd')])[1];
      const nazev = den + '_' + doklad + '.' + ext;
      f.setName(nazev);
      pr.appendRow([ted, kdo, doklad, 1, nazev, Math.round(f.getSize() / 1024),
        'Vloženo ručně na Disk (původní název: ' + puvodni.slice(0, 200) + ')', f.getUrl(), 'disk-' + f.getId(), 'Hotovo', '']);
      const r = jmena.indexOf(kdo);
      if (r >= 0) od.getRange(r + 2, OD.POCET).setValue((Number(od.getRange(r + 2, OD.POCET).getValue()) || 0) + 1);
      pocet++;
    });
  } finally {
    lock.releaseLock();
  }
  if (pocet) { try { naplanujZpracovani_(); } catch (e) { /* zpracuje pravidelný běh */ } }
  return pocet;
}

/** ID všech souborů, které už jsou v listech Příjem a Doklady (soubor, stránky, upravený, originál). */
function zaevidovaneSoubory_(ss) {
  const ids = new Set();
  const pridej = text => String(text || '').replace(/(?:\/d\/|[?&]id=|disk-)([A-Za-z0-9_-]{20,})/g, (m, id) => { ids.add(id); return m; });
  const pr = ss.getSheetByName(LIST_PRIJEM);
  if (pr && pr.getLastRow() > 1) pr.getRange(2, 1, pr.getLastRow() - 1, PR_HLAVICKA.length).getValues().forEach(r => {
    pridej(r[PR.SOUBOR - 1]); pridej(r[PR.UID - 1]);
    String(r[PR.STRANKY - 1] || '').split(',').forEach(id => id && ids.add(id.trim()));
  });
  const dk = ss.getSheetByName(LIST_DOKLADY);
  if (dk && dk.getLastRow() > 1) dk.getRange(2, DK.SOUBOR, dk.getLastRow() - 1, 2).getValues().forEach(r => { pridej(r[0]); pridej(r[1]); });
  return ids;
}
