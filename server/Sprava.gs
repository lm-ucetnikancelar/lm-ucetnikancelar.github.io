// VERZE 2026-12-21 09:26 · LM účetní kancelář · Sprava.gs   (při vložení zkontrolujte ve Správě → Nastavení → Verze serveru)
const VERZE_SPRAVA = '2026-12-21 09:26';
/**
 * LENKA – Sprava.gs
 * ----------------------------------------------------------------------------
 * Prvotní nastavení a API pro aplikaci „LENKA Správa“ (účetní).
 * Účetní pracuje jen v aplikaci na ploše, tabulku ani editor nepotřebuje.
 * Tabulka slouží jako úložiště dat (listy Odesílatelé a Příjem).
 * Přehled všech souborů: 00 SOUBORY LENKA.md
 */

// Adresa aplikací na GitHub Pages (index.html = Odesílání, sprava.html = Správa)
const ADRESA_APLIKACE = 'https://lm-ucetnikancelar.github.io/';

const VYCHOZI = {
  NAZEV_KORENOVE_SLOZKY: 'LENKA – doklady',
  MAX_VELIKOST_MB: 25,
  POVOLENE_PRIPONY: ['jpg', 'jpeg', 'png', 'heic', 'heif', 'webp', 'gif', 'tif', 'tiff', 'pdf'],
};

const LIST_ODESILATELE = 'Odesílatelé';
const LIST_PRIJEM = 'Příjem';

// Sloupce listu Odesílatelé
// Odesílatel = firma/organizace s vlastním odkazem. Pozná se jen podle odkazu (ne podle e-mailu).
// ORG_* = organizace (škola), na kterou musí být doklady vystavené – kontrola odběratele na dokladech.
const OD = { JMENO: 1, AKTIVNI: 2, ODKAZ: 3, SLOZKA: 4, POSLEDNI: 5, POCET: 6, POZNAMKA: 7, KOD: 8, EMAIL: 9,
  ORG_ICO: 10, ORG_NAZEV: 11, ORG_ADRESA: 12, ORG_DIC: 13, OSOBY: 14 };
const OD_HLAVICKA = ['Jméno odesílatele', 'Aktivní', 'Osobní odkaz', 'Složka na Disku',
  'Naposledy odesláno', 'Počet dokladů', 'Poznámka', 'Kód', 'E-mail(y)',
  'IČO organizace', 'Název organizace', 'Sídlo organizace', 'DIČ organizace', 'Osoby (kdo posílá)'];
// Sloupce listu Příjem
const PR = { CAS: 1, KDO: 2, DOKLAD: 3, STRAN: 4, NAZEV: 5, KB: 6, POZN: 7, SOUBOR: 8, UID: 9, STAV: 10, STRANKY: 11, POSILA: 12 };
const PR_HLAVICKA = ['Přijato', 'Odesílatel', 'Doklad', 'Stran', 'Název souboru', 'Velikost (kB)',
  'Poznámka odesílatele', 'Soubor', 'ID odeslání', 'Stav', 'Soubory stránek', 'Odeslal(a)'];

// ============================================================================
// PRVOTNÍ NASTAVENÍ – spustit jednou z editoru: vybrat „nastavit“ → Spustit
// ============================================================================
function nastavit() {
  const ss = SpreadsheetApp.getActive();
  const props = PropertiesService.getScriptProperties();

  // Kopie tabulky (= instalace na jiném účtu): nepoužívat nic z originálu
  const novaInstalace = props.getProperty('SPREADSHEET_ID') !== ss.getId();
  if (novaInstalace) ['WEB_APP_URL', 'ROOT_FOLDER_ID', 'ADMIN_TOKEN'].forEach(k => props.deleteProperty(k));
  props.setProperty('SPREADSHEET_ID', ss.getId());

  const od = pripravListOdesilatelu_(ss);
  pripravListPrijem_(ss);

  let koren = null;
  try { koren = DriveApp.getFolderById(props.getProperty('ROOT_FOLDER_ID')); } catch (e) { koren = null; }
  if (!koren) {
    koren = DriveApp.createFolder(VYCHOZI.NAZEV_KORENOVE_SLOZKY);
    props.setProperty('ROOT_FOLDER_ID', koren.getId());
    try { DriveApp.getFileById(ss.getId()).moveTo(koren); } catch (e) { /* nevadí */ }
  }
  if (novaInstalace && od.getLastRow() > 1) od.getRange(2, OD.SLOZKA, od.getLastRow() - 1, 1).clearContent();

  // Jednorázový kód pro první přihlášení do aplikace Správa
  const kod = String(Math.floor(100000 + Math.random() * 900000));
  props.setProperty('KOD_SPRAVY', kod);

  // Úklid spouštěčů ze starších verzí
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'priUprave')
    .forEach(t => ScriptApp.deleteTrigger(t));

  // Vyvolá povolení oprávnění pro přímé nahrávání (UrlFetch + Disk)
  UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=user', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });

  Logger.log('Hotovo. Složka pro doklady: ' + koren.getUrl());
  Logger.log('KÓD PRO SPRÁVU: ' + kod + '   (zadá se jednou v ' + ADRESA_APLIKACE + 'sprava.html)');
}

// ============================================================================
// AKTUALIZACE SERVERU: ručně – obsah souborů z
// https://raw.githubusercontent.com/lm-ucetnikancelar/lm-ucetnikancelar.github.io/main/server/<soubor>.gs
// vložit do editoru, uložit, Implementovat → Spravovat implementace → ✎ → Nová verze.
// ============================================================================
/** Samoaktualizace zrušena (11. 12. 2026) – server se aktualizuje ručním vložením souborů.
 *  Starý 15minutový časovač, pokud existuje, se při prvním spuštění sám smaže. */
function kontrolaAktualizace() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'kontrolaAktualizace').forEach(t => ScriptApp.deleteTrigger(t));
}

// ============================================================================
// RESET PŘED OSTRÝM PROVOZEM – spustit z editoru: vybrat „resetVse“ → Spustit
// Smaže všechny doklady (soubory do koše Disku, obnovitelné 30 dní), vyprázdní listy
// Příjem, Doklady, Položky, Měsíce, Oznámení a číslování začne znovu od D00001.
// Ponechá odesílatele (jejich odkazy dál fungují), nastavení, klíč Gemini a odkaz účetní.
// ============================================================================
function resetVse() {
  const v = vynulujData_(false);
  Logger.log('Hotovo. Do koše přesunuto souborů: ' + v.soubory + '. Listy vyprázdněny, další doklad bude D00001.');
  Logger.log('Organizace, odesílatelé, jejich odkazy, klíč Gemini a odkaz účetní zůstaly.');
}

/**
 * Vynulování pro ostrý provoz: doklady (soubory na Disku do koše) a listy Příjem, Doklady, Položky, Měsíce, Oznámení.
 * vcetneOrganizaci = smaže i organizace a odesílatele (jejich odkazy přestanou fungovat) a zkratky.
 * Zůstane vždy: klíč Gemini, odkaz účetní, odkaz Správy, složka pro doklady, max. velikost.
 */
function vynulujData_(vcetneOrganizaci) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000);
  try {
    let soubory = 0;
    const vysyp = (slozka, smazatSlozky) => {
      const f = slozka.getFiles();
      while (f.hasNext()) { const x = f.next(); if (x.getId() !== ss.getId()) { x.setTrashed(true); soubory++; } }
      const s = slozka.getFolders();
      while (s.hasNext()) { const p = s.next(); vysyp(p, smazatSlozky); if (smazatSlozky) p.setTrashed(true); }
    };
    vysyp(korenovaSlozka_(), vcetneOrganizaci);
    ['Příjem', 'Doklady', 'Položky', 'Měsíce', 'Oznámení'].forEach(n => {
      const sh = ss.getSheetByName(n);
      if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getMaxColumns()).clearContent();
    });
    const od = ss.getSheetByName(LIST_ODESILATELE);
    const props = PropertiesService.getScriptProperties();
    if (od && od.getLastRow() > 1) {
      if (vcetneOrganizaci) {
        od.getRange(2, 1, od.getLastRow() - 1, od.getMaxColumns()).clearContent();
        props.deleteProperty('ZKRATKY');
      } else {
        od.getRange(2, OD.POSLEDNI, od.getLastRow() - 1, 1).clearContent();
        od.getRange(2, OD.POCET, od.getLastRow() - 1, 1).setValue(0);
      }
    }
    ['POSLEDNI_DOKLAD', 'AI_POSLEDNI_CHYBA', 'UPOZ_POSLEDNI'].forEach(k => props.deleteProperty(k));
    return { soubory };
  } finally {
    lock.releaseLock();
  }
}

/**
 * JEDNORÁZOVĚ z Apps Scriptu (vybrat funkci rozhoditUkazku → Spustit):
 * rozdělí doklady náhodně mezi aktivní organizace s IČO a jejich osoby, pro předvedení.
 */
function rozhoditUkazku() {
  const pocet = rozhoditDokladyUkazka_(listOdesilatelu_());
  Logger.log('Hotovo. Rozděleno dokladů: ' + pocet + '. V aplikaci Doklady účetní dejte ↻ Obnovit.');
}

/**
 * Ukázka: rozdělí existující doklady náhodně mezi organizace (s IČO, aktivní) a jejich osoby.
 * Soubory na Disku zůstávají, kde jsou; mění se jen list Doklady (Odesílatel, Odeslal(a)).
 * Upozornění na jiného odběratele se u přeřazených dokladů smažou (doklad byl původně jiné organizace).
 */
function rozhoditDokladyUkazka_(sh) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const orgs = organizaceProUcetni_(sh).filter(o => o.aktivni && o.ico);
  if (!orgs.length) throw new Error('Nejsou žádné aktivní organizace s IČO.');
  const dk = ss.getSheetByName(LIST_DOKLADY);
  if (!dk || dk.getLastRow() < 2) throw new Error('Zatím nejsou žádné doklady.');
  const n = dk.getLastRow() - 1;
  const rozsah = dk.getRange(2, 1, n, Math.max(dk.getLastColumn(), DK.POSILA));
  const radky = rozsah.getValues();
  const nahodne = a => a[Math.floor(Math.random() * a.length)];
  const pocty = {};
  const prirazeni = {};   // doklad → { o, osoba }; aplikace Doklady účetní bere odesílatele z listu Příjem
  const prirad = doklad => prirazeni[doklad] = prirazeni[doklad] || (o => ({ o, osoba: o.osoby.length ? nahodne(o.osoby).jmeno : '' }))(nahodne(orgs));
  let pocet = 0;
  radky.forEach(r => {
    const doklad = String(r[DK.DOKLAD - 1]).trim();
    if (!doklad) return;
    const { o, osoba } = prirad(doklad);
    r[DK.KDO - 1] = o.jmeno;
    r[DK.POSILA - 1] = osoba;
    const texty = String(r[DK.UPOZORNENI - 1] || '').split('; ').filter(Boolean);
    const zbyle = texty.filter(t => !/odběratel/i.test(t));
    if (zbyle.length !== texty.length) {
      const z = Number(r[DK.ZAVAZNOST - 1]) || 0;
      const bylaCervena = texty.some(t => /jiné IČO odběratele/.test(t));
      r[DK.UPOZORNENI - 1] = zbyle.join('; ');
      r[DK.ZAVAZNOST - 1] = !zbyle.length ? 0 : (z === 2 && bylaCervena && r[DK.KONTROLA - 1] !== 'Vráceno' ? 1 : z);
    }
    pocty[o.jmeno] = (pocty[o.jmeno] || 0) + 1;
    pocet++;
  });
  rozsah.setValues(radky);
  const pr = ss.getSheetByName(LIST_PRIJEM);
  if (pr && pr.getLastRow() > 1) {
    const rp = pr.getRange(2, 1, pr.getLastRow() - 1, Math.max(pr.getLastColumn(), PR.POSILA));
    const v = rp.getValues();
    v.forEach(r => {
      const doklad = String(r[PR.DOKLAD - 1]).trim();
      if (!doklad) return;
      const x = prirad(doklad);
      r[PR.KDO - 1] = x.o.jmeno;
      r[PR.POSILA - 1] = x.osoba;
    });
    rp.setValues(v);
  }
  // počty dokladů u organizací
  const vse = sh.getRange(2, 1, sh.getLastRow() - 1, OD.POCET).getValues();
  vse.forEach((r, i) => {
    const j = String(r[OD.JMENO - 1]).trim();
    if (j && orgs.some(o => o.jmeno === j)) sh.getRange(i + 2, OD.POCET).setValue(pocty[j] || 0);
  });
  prepocitejMesice_(ss);
  return pocet;
}

// ============================================================================
// API APLIKACE SPRÁVA (volá Api.gs → doPost)
// ============================================================================
function apiSprava_(p) {
  const props = PropertiesService.getScriptProperties();

  if (p.akce === 'sprava_prihlasit') {
    // První přihlášení: adresa /exec + kód z editoru → trvalý klíč správy
    const kod = props.getProperty('KOD_SPRAVY');
    if (!kod || String(p.kod || '').trim() !== kod) {
      throw new Error('Neplatný kód. V Apps Script spusťte znovu „nastavit“ a použijte nový kód z výpisu.');
    }
    props.deleteProperty('KOD_SPRAVY');
    let token = props.getProperty('ADMIN_TOKEN');
    if (!token) { token = Utilities.getUuid().replace(/-/g, ''); props.setProperty('ADMIN_TOKEN', token); }
    if (/^https:\/\/script\.google\.com\/.+\/exec$/.test(p.exec || '')) props.setProperty('WEB_APP_URL', p.exec);
    prepisOdkazy_();
    return { a: token };
  }

  const admin = props.getProperty('ADMIN_TOKEN');
  if (!admin || p.a !== admin) throw new Error('Přístup odepřen. Odkaz na Správu je neplatný.');
  const sh = listOdesilatelu_();

  switch (p.akce) {
    case 'sprava_prehled': return prehled_(sh);
    case 'sprava_pridat': {
      const jmeno = String(p.jmeno || '').trim().slice(0, 80);
      if (!jmeno) throw new Error('Zadejte jméno.');
      const radek = prvniVolnyRadek_(sh);
      sh.getRange(radek, OD.JMENO).setValue(jmeno);
      sh.getRange(radek, OD.AKTIVNI).insertCheckboxes().check();
      sh.getRange(radek, OD.KOD).setValue(novyKod_());
      const email = emaily_(p.email);
      if (email) { hlavickaOdesilatelu_(sh); sh.getRange(radek, OD.EMAIL).setValue(email); }
      doplnRadek_(sh, radek);
      return prehled_(sh);
    }
    case 'sprava_aktivni': {
      const r = radekPodleKodu_(sh, p.k);
      sh.getRange(r, OD.AKTIVNI).insertCheckboxes().setValue(!!p.aktivni);
      return prehled_(sh);
    }
    case 'sprava_novy_odkaz': {
      const r = radekPodleKodu_(sh, p.k);
      sh.getRange(r, OD.KOD).setValue(novyKod_());
      doplnRadek_(sh, r);
      return prehled_(sh);
    }
    case 'sprava_prejmenovat': {
      const r = radekPodleKodu_(sh, p.k);
      const jmeno = String(p.jmeno || '').trim().slice(0, 80);
      if (!jmeno) throw new Error('Zadejte název.');
      prejmenujOrganizaci_(sh, r, jmeno);
      return prehled_(sh);
    }
    case 'sprava_prevest': {
      // Záznam ze staré verze byl člověk: stane se z něj organizace a on jejím odesílatelem
      const r = radekPodleKodu_(sh, p.k);
      const nazev = String(p.nazev || '').trim().slice(0, 80);
      if (!nazev) throw new Error('Zadejte název organizace.');
      const clovek = String(sh.getRange(r, OD.JMENO).getValue()).trim();
      const email = String(sh.getRange(r, OD.EMAIL).getValue()).split(/[\s,;]+/).filter(Boolean)[0] || '';
      prejmenujOrganizaci_(sh, r, nazev);
      if (platneJmenoOsoby_(clovek)) pridejOsobu_(sh, r, clovek, email);
      return prehled_(sh);
    }
    case 'sprava_osoba_pridat': {
      const r = radekPodleKodu_(sh, p.k);
      const jmeno = String(p.jmeno || '').replace(/\s+/g, ' ').trim();
      if (!platneJmenoOsoby_(jmeno)) throw new Error('Zadejte jméno i příjmení, např. Jana Nováková.');
      pridejOsobu_(sh, r, jmeno, emaily_(p.email).split(', ')[0] || '');
      return prehled_(sh);
    }
    case 'sprava_smazat': {
      // Jen organizace bez dokladů (např. omylem založená). Prázdná složka jde do koše.
      const r = radekPodleKodu_(sh, p.k);
      if (Number(sh.getRange(r, OD.POCET).getValue()) > 0) throw new Error('Organizace už má doklady, nejde smazat. Můžete ji vypnout (Aktivní).');
      try {
        const id = (/folders\/([A-Za-z0-9_-]+)/.exec(sh.getRange(r, OD.SLOZKA).getValue()) || [])[1];
        if (id) { const f = DriveApp.getFolderById(id); if (!f.getFiles().hasNext() && !f.getFolders().hasNext()) f.setTrashed(true); }
      } catch (e) { /* složka zůstane */ }
      sh.deleteRow(r);
      return prehled_(sh);
    }
    case 'sprava_slozka': {
      const text = String(p.odkaz || '').trim();
      const m = /folders\/([A-Za-z0-9_-]{10,})/.exec(text) || /[?&]id=([A-Za-z0-9_-]{10,})/.exec(text);
      if (!m) throw new Error('Vložte odkaz na složku z Google Disku (Sdílet → Kopírovat odkaz).');
      let f;
      try { f = DriveApp.getFolderById(m[1]); f.getName(); } catch (e) { throw new Error('Ke složce z odkazu nemám přístup.'); }
      props.setProperty('ROOT_FOLDER_ID', f.getId());
      // Podsložky odesílatelů se založí v nové složce; staré doklady zůstávají ve staré
      if (sh.getLastRow() > 1) sh.getRange(2, OD.SLOZKA, sh.getLastRow() - 1, 1).clearContent();
      prepisOdkazy_();
      return prehled_(sh);
    }
    case 'sprava_ucetni_poslat': {
      // E-mail účetní s odkazem do aplikace Doklady účetní a návodem (posílá server)
      const email = emaily_(p.email);
      if (!email) throw new Error('Zadejte e-mail účetní.');
      props.setProperty('UCETNI_EMAIL', email);
      posliOdkazUcetni_(email);
      props.setProperty('UCETNI_ODESLANO', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd.M.yyyy H:mm'));
      return Object.assign(prehled_(sh), { hlaska: 'Odkaz s návodem odeslán na ' + email + '.' });
    }
    case 'sprava_ucetni_novy': {
      // Nový odkaz pro účetní (starý přestane fungovat)
      props.setProperty('UCETNI_TOKEN', novyKod_());
      return prehled_(sh);
    }
    case 'sprava_email': {
      const r = radekPodleKodu_(sh, p.k);
      const email = emaily_(p.email);
      hlavickaOdesilatelu_(sh);
      sh.getRange(r, OD.EMAIL).setValue(email);
      return prehled_(sh);
    }
    case 'sprava_organizace': {
      // Organizace (škola), na kterou mají být doklady odesílatele vystavené.
      // ares = true: název a sídlo se načtou z registru ARES; jinak se uloží, jak je zadáno ručně.
      const r = radekPodleKodu_(sh, p.k);
      hlavickaOdesilatelu_(sh);
      const cislice = String(p.ico || '').replace(/\D/g, '');
      if (!cislice) { sh.getRange(r, OD.ORG_ICO, 1, 4).clearContent(); return prehled_(sh); }
      const ico = cislice.length < 8 ? ('00000000' + cislice).slice(-8) : cislice;
      if (!icoPlatne_(ico)) throw new Error('IČO ' + cislice + ' není platné (musí mít 8 číslic a sedět kontrolní číslice). Zkontrolujte ho.');
      let org;
      if (p.ares) org = aresSubjekt_(ico);
      else {
        org = { nazev: String(p.nazev || '').trim().slice(0, 150), adresa: String(p.adresa || '').trim().slice(0, 200), dic: String(p.dic || '').trim().slice(0, 14) };
        if (!org.nazev || !org.adresa) throw new Error('Vyplňte název i sídlo organizace (nebo použijte „Načíst z ARES“).');
      }
      sh.getRange(r, OD.ORG_ICO, 1, 4).setNumberFormat('@').setValues([[ico, org.nazev, org.adresa, org.dic || '']]);
      return prehled_(sh);
    }
    case 'sprava_poslat_odkaz': {
      const r = radekPodleKodu_(sh, p.k);
      const o = nactiOsoby_(sh, r).find(x => x.jmeno === String(p.jmeno || '').trim());
      if (!o) throw new Error('Odesílatel nenalezen.');
      if (!o.email) throw new Error('U ' + o.jmeno + ' chybí e-mail. Odeberte ho a přidejte znovu i s e-mailem.');
      posliOdkazOsobe_(sh, r, o.jmeno, o.email);
      return prehled_(sh);
    }
    case 'sprava_osoba_odebrat': {
      const r = radekPodleKodu_(sh, p.k);
      const jmeno = String(p.jmeno || '').trim();
      ulozOsoby_(sh, r, nactiOsoby_(sh, r).filter(x => x.jmeno !== jmeno));
      return prehled_(sh);
    }
    case 'sprava_ai_klic': ulozKlicAi_(p.klic); return prehled_(sh);
    case 'sprava_ai_znovu': znovuZpracovat_(); return prehled_(sh);
    case 'sprava_max': {
      const mb = Math.round(Number(p.mb));
      if (!(mb >= 1 && mb <= 200)) throw new Error('Zadejte číslo 1–200.');
      props.setProperty('MAX_MB', String(mb));
      return prehled_(sh);
    }
    case 'sprava_vynulovat': {
      if (String(p.potvrzeni || '').trim().toUpperCase() !== 'VYNULOVAT') throw new Error('Pro potvrzení napište do políčka slovo VYNULOVAT.');
      const v = vynulujData_(p.vcetneOrganizaci === true);
      return Object.assign(prehled_(sh), { hlaska: 'Vynulováno. Do koše přesunuto souborů: ' + v.soubory + '. Další doklad bude D00001.' });
    }
    default: throw new Error('Neznámá akce.');
  }
}

/** Verze vložených souborů .gs (ze hlaviček), aby šlo ověřit, co na serveru opravdu běží. */
function verzeServeru_() {
  return { sprava: typeof VERZE_SPRAVA !== 'undefined' ? VERZE_SPRAVA : '',
    prijem: typeof VERZE_PRIJEM !== 'undefined' ? VERZE_PRIJEM : '',
    zpracovani: typeof VERZE_ZPRACOVANI !== 'undefined' ? VERZE_ZPRACOVANI : '' };
}

function prehled_(sh) {
  const tz = Session.getScriptTimeZone();
  const odesilatele = [];
  const odeslane = odeslaneOdkazy_(sh.getParent());
  if (sh.getLastRow() > 1) {
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, OD_HLAVICKA.length).getValues();
    data.forEach((r, i) => {
      if (!String(r[OD.JMENO - 1]).trim()) return;
      if (!r[OD.KOD - 1] || !r[OD.SLOZKA - 1]) {
        doplnRadek_(sh, i + 2);
        r = sh.getRange(i + 2, 1, 1, OD_HLAVICKA.length).getValues()[0];
      }
      odesilatele.push({
        jmeno: String(r[OD.JMENO - 1]), aktivni: r[OD.AKTIVNI - 1] === true, k: r[OD.KOD - 1],
        odkaz: odkazOdesilatele_(r[OD.KOD - 1]), slozka: r[OD.SLOZKA - 1],
        posledni: r[OD.POSLEDNI - 1] ? Utilities.formatDate(new Date(r[OD.POSLEDNI - 1]), tz, 'd.M.yyyy H:mm') : '',
        pocet: Number(r[OD.POCET - 1]) || 0, email: String(r[OD.EMAIL - 1] || ''),
        org: r[OD.ORG_ICO - 1] ? { ico: String(r[OD.ORG_ICO - 1]), nazev: String(r[OD.ORG_NAZEV - 1]),
          adresa: String(r[OD.ORG_ADRESA - 1]), dic: String(r[OD.ORG_DIC - 1]) } : null,
        osoby: osobySOdeslanim_(r[OD.OSOBY - 1], odeslane),
      });
    });
  }
  const pr = sh.getParent().getSheetByName(LIST_PRIJEM);
  const doklady = [];
  if (pr.getLastRow() > 1) {
    const od = Math.max(2, pr.getLastRow() - 29);
    pr.getRange(od, 1, pr.getLastRow() - od + 1, PR_HLAVICKA.length).getValues().reverse().forEach(r => doklady.push({
      cas: r[PR.CAS - 1] ? Utilities.formatDate(new Date(r[PR.CAS - 1]), tz, 'd.M. H:mm') : '',
      kdo: r[PR.KDO - 1], posila: String(r[PR.POSILA - 1] || ''), nazev: r[PR.NAZEV - 1], stran: r[PR.STRAN - 1], url: r[PR.SOUBOR - 1],
      stav: r[PR.STAV - 1] || 'Hotovo',
    }));
  }
  let slozka = null;
  try { const f = korenovaSlozka_(); slozka = { nazev: f.getName(), url: f.getUrl() }; } catch (e) { /* chybí */ }
  const pp = PropertiesService.getScriptProperties();
  return { odesilatele, doklady, slozka, maxMb: cfg_().maxMb, ucetni: odkazUcetni_(),
    ucetniEmail: pp.getProperty('UCETNI_EMAIL') || '', ucetniOdeslano: pp.getProperty('UCETNI_ODESLANO') || '', ai: stavAi_(), verze: verzeServeru_(), zkratky: zkratky_() };
}

/** Odkaz do aplikace pro účetní (jen prohlížení dokladů). */
function odkazUcetni_() {
  const props = PropertiesService.getScriptProperties();
  let t = props.getProperty('UCETNI_TOKEN');
  if (!t) { t = novyKod_(); props.setProperty('UCETNI_TOKEN', t); }
  const m = /script\.google\.com\/(?:a\/macros\/([^\/]+)\/|macros\/)s\/([A-Za-z0-9_-]+)\/exec/.exec(adresaAplikace_());
  if (!m) return '';
  return ADRESA_APLIKACE + 'ucetni.html?s=' + m[2] + (m[1] ? '&d=' + encodeURIComponent(m[1]) : '') + '&u=' + t;
}

// ============================================================================
// API APLIKACE PRO ÚČETNÍ (jen čtení)
// ============================================================================
function apiUcetni_(p) {
  const t = PropertiesService.getScriptProperties().getProperty('UCETNI_TOKEN');
  if (!t || p.u !== t) throw new Error('Přístup odepřen. Odkaz je neplatný, požádejte správce o nový.');
  switch (p.akce) {
    case 'ucetni_kontrola': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { nastavKontrolu_((p.doklady || []).slice(0, 500), !!p.ok); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_oprava': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { opravDoklad_(p); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_smazat_duplicity': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { smazatDuplicity_((p.doklady || []).slice(0, 500)); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_zauctovat': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { nastavZauctovani_((p.doklady || []).slice(0, 500), !!p.ok); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_vratit': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { vratitDoklad_(p); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_obnovit': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { obnovitVraceny_(p); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_smazat_vracene': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { smazatDoklady_((p.doklady || []).slice(0, 500), r => r[DK.KONTROLA - 1] === 'Vráceno'); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_jeduplicita': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { jeDuplicita_(p); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_neniduplicita': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { neniDuplicita_(p); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_osoba_pridat': {
      // Účetní přidá člověka do organizace a hned mu e-mailem pošle odkaz s návodem
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try {
        const sh = listOdesilatelu_();
        const r = radekPodleKodu_(sh, p.k);
        const jmeno = String(p.jmeno || '').replace(/\s+/g, ' ').trim();
        if (!platneJmenoOsoby_(jmeno)) throw new Error('Zadejte jméno i příjmení, např. Jana Nováková.');
        const email = emaily_(p.email).split(', ')[0] || '';
        if (!email) throw new Error('Zadejte e-mail, odkaz s návodem přijde na něj.');
        posliOdkazOsobe_(sh, r, jmeno, email);   // nejdřív e-mail: když neodejde, nic se nepřidá
        pridejOsobu_(sh, r, jmeno, email);
      } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_poslat_odkaz': {
      const sh = listOdesilatelu_();
      const r = radekPodleKodu_(sh, p.k);
      const o = nactiOsoby_(sh, r).find(x => x.jmeno === String(p.jmeno || '').trim());
      if (!o) throw new Error('Odesílatel nenalezen. Klepněte na ↻ Obnovit.');
      if (!o.email) throw new Error('U ' + o.jmeno + ' chybí e-mail. Odeberte ho a přidejte znovu i s e-mailem.');
      posliOdkazOsobe_(sh, r, o.jmeno, o.email);
      break;
    }
    case 'ucetni_osoba_odebrat': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try {
        const sh = listOdesilatelu_();
        const r = radekPodleKodu_(sh, p.k);
        const jmeno = String(p.jmeno || '').trim();
        ulozOsoby_(sh, r, nactiOsoby_(sh, r).filter(x => x.jmeno !== jmeno));
      } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_zkratka': {
      // Zkratky, které si účetní nastaví pro účetní jednotky (o, podle kódu) a osoby (p, „kód organizace|jméno“) – jen pro zobrazení
      const props = PropertiesService.getScriptProperties();
      const zk = zkratky_();
      const typ = p.typ === 'o' ? 'o' : 'p';
      const klic = String(typ === 'o' ? p.k : p.jmeno || '').trim().slice(0, 80);
      if (!klic) throw new Error('Chybí, čemu zkratka patří.');
      const hodnota = String(p.zkratka || '').replace(/\s+/g, ' ').trim().slice(0, 15);
      if (hodnota) zk[typ][klic] = hodnota; else delete zk[typ][klic];
      if (typ === 'p' && klic.indexOf('|') > 0) delete zk.p[klic.split('|').slice(1).join('|')];   // starší zkratka jen podle jména
      props.setProperty('ZKRATKY', JSON.stringify(zk));
      break;
    }
    case 'ucetni_upozorneni': {
      const lock = LockService.getScriptLock(); lock.waitLock(30 * 1000);
      try { nastavUpozorneni_(p); } finally { lock.releaseLock(); }
      break;
    }
    case 'ucetni_oznamit': {
      const v = odeslatOznameni();
      const data = prehledUcetni_();
      data.oznameniVysledek = v;
      return data;
    }
  }
  // Ručně vložené soubory z Disku jen při načtení přehledu, ne po každé úpravě (zdržovalo ukládání)
  if (p.akce === 'ucetni_prehled') try { nactiZDisku_(false, 5); } catch (e) { /* ručně vložené soubory se zkusí příště (každých 15 min) */ }
  return prehledUcetni_();
}

function prehledUcetni_() {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  try { migrace_(ss); } catch (e) { /* zkusí se příště */ }
  kontrolaDuplicit_(ss);
  const tz = Session.getScriptTimeZone();
  const pr = ss.getSheetByName(LIST_PRIJEM);
  const zprac = dokladyProPrehled_(ss);
  const doklady = [];
  if (pr.getLastRow() > 1) {
    const od = Math.max(2, pr.getLastRow() - 1999);
    pr.getRange(od, 1, pr.getLastRow() - od + 1, PR_HLAVICKA.length).getValues().reverse().forEach(r => {
      if (!r[PR.CAS - 1]) return;
      const d = new Date(r[PR.CAS - 1]);
      const z = zprac[String(r[PR.DOKLAD - 1])] || null;
      doklady.push({
        den: Utilities.formatDate(d, tz, 'yyyy-MM-dd'), cas: Utilities.formatDate(d, tz, 'H:mm'),
        kdo: String(r[PR.KDO - 1]), posila: String(r[PR.POSILA - 1] || ''), doklad: r[PR.DOKLAD - 1], nazev: r[PR.NAZEV - 1], stran: r[PR.STRAN - 1],
        url: (z && z.soubor) || r[PR.SOUBOR - 1], pozn: r[PR.POZN - 1], stav: r[PR.STAV - 1] || 'Hotovo', z,
      });
    });
  }
  let slozka = null;
  try { const f = korenovaSlozka_(); slozka = { nazev: f.getName(), url: f.getUrl() }; } catch (e) { /* chybí */ }
  const sh = ss.getSheetByName(LIST_ODESILATELE);
  const emaily = emailyOdesilatelu_(ss);
  return { doklady, slozka, mesice: mesicniSouhrn_(ss), oznameni: historieOznameni_(ss), emaily: Object.keys(emaily),
    ai: !!prop_('GEMINI_KLIC', true), tabulka: sh ? ss.getUrl() : '', organizace: organizaceProUcetni_(sh), zkratky: zkratky_(), upozorneni: upozorneni_(),
    server: { duplicity: prop_('DUPLICITY_STAV', true) || '' } };
}

function zkratky_() {
  try { const z = JSON.parse(PropertiesService.getScriptProperties().getProperty('ZKRATKY') || '{}'); return { o: z.o || {}, p: z.p || {} }; }
  catch (e) { return { o: {}, p: {} }; }
}

/** Kdy komu naposledy odešel e-mail s odkazem (z listu Oznámení). Klíč „e-mail|jméno“ malými písmeny → „d.M.yyyy“. */
function odeslaneOdkazy_(ss) {
  const mapa = {};
  try {
    const sh = ss.getSheetByName('Oznámení');
    if (!sh || sh.getLastRow() < 2) return mapa;
    const tz = Session.getScriptTimeZone();
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
      const m = /^Odkaz pro odesílání: (.+)$/.exec(String(r[3]));
      if (!m || !(r[0] instanceof Date)) return;
      const k = (String(r[2]).trim() + '|' + m[1].trim()).toLowerCase();
      if (!mapa[k] || mapa[k].t < r[0].getTime()) mapa[k] = { t: r[0].getTime(), d: Utilities.formatDate(r[0], tz, 'd.M.yyyy') };
    });
  } catch (e) { /* bez záznamu nevadí */ }
  return mapa;
}
/** Osoby organizace i s datem posledního odeslaného odkazu (odeslano). */
function osobySOdeslanim_(text, odeslane) {
  return nactiOsobyZTextu_(text).map(o => {
    const z = o.email ? odeslane[(o.email + '|' + o.jmeno).toLowerCase()] : null;
    return z ? Object.assign(o, { odeslano: z.d }) : o;
  });
}

/** Organizace a jejich odesílatelé pro aplikaci účetní (záložka Odesílatelé). */
function organizaceProUcetni_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  const odeslane = odeslaneOdkazy_(sh.getParent());
  return sh.getRange(2, 1, sh.getLastRow() - 1, OD_HLAVICKA.length).getValues()
    .filter(r => String(r[OD.JMENO - 1]).trim() && r[OD.KOD - 1])
    .map(r => ({ k: r[OD.KOD - 1], jmeno: String(r[OD.JMENO - 1]).trim(), aktivni: r[OD.AKTIVNI - 1] === true,
      ico: String(r[OD.ORG_ICO - 1] || ''), nazev: String(r[OD.ORG_NAZEV - 1] || ''), osoby: osobySOdeslanim_(r[OD.OSOBY - 1], odeslane) }))
    .sort((a, b) => a.jmeno.localeCompare(b.jmeno, 'cs'));
}

/** E-mail odesílateli: osobní odkaz (jméno už předvyplněné) a návod, jak doklady posílat. Zapíše se do listu Oznámení. */
function posliOdkazOsobe_(sh, r, jmeno, email) {
  const org = String(sh.getRange(r, OD.JMENO).getValue()).trim();
  if (sh.getRange(r, OD.AKTIVNI).getValue() !== true) throw new Error('Organizace ' + org + ' je vypnutá, odkaz by nefungoval. Napište správci.');
  const zaklad = odkazOdesilatele_(sh.getRange(r, OD.KOD).getValue());
  if (!zaklad) throw new Error('Odkaz zatím není k dispozici. Napište správci.');
  const odkaz = zaklad + '&j=' + encodeURIComponent(jmeno);
  const e = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const li = t => '<li style="margin:4px 0">' + t + '</li>';
  const html = '<div style="font-family:Arial,sans-serif;color:#13253d;font-size:15px;line-height:1.5;max-width:600px">' +
    '<p>Dobrý den,</p>' +
    '<p>Externí účetní Vás přidala jako odesílatele dokladů za <b>' + e(org) + '</b>. Účtenky, faktury a smlouvy jí budete posílat z telefonu: vyfotíte a odešlete.</p>' +
    '<p style="margin:22px 0"><a href="' + e(odkaz) + '" style="background:#ba9344;color:#fff;text-decoration:none;padding:14px 22px;border-radius:10px;font-weight:bold;display:inline-block">📲 Otevřít a nainstalovat aplikaci Doklady LM</a></p>' +
    '<h3 style="margin:20px 0 6px">Poprvé (jen jednou)</h3><ol style="padding-left:20px;margin:0">' +
      li('Otevřete tento e-mail <b>v telefonu</b> a klepněte na tlačítko výše.') +
      li('Kdyby se stránka otevřela uvnitř jiné aplikace (Gmail, Seznam…), stránka sama poradí, jak ji otevřít v <b>Chrome</b> (Android) nebo <b>Safari</b> (iPhone).') +
      li('Na stránce rozklikněte <b>📲 Přidat na plochu telefonu</b> a postupujte podle návodu. Potom aplikaci otevírejte z ikony <b>LM</b> na ploše.') +
      li('Vaše jméno <b>' + e(jmeno) + '</b> je už vyplněné.') + '</ol>' +
    '<h3 style="margin:20px 0 6px">Aby šel doklad přečíst</h3><ul style="padding-left:20px;margin:0">' +
      li('Celý doklad v záběru, všechny 4 rohy, rovně shora, dobré světlo bez stínu a odlesku.') +
      li('Fakturu v PDF můžete poslat přímo jako PDF, ne jako fotku obrazovky.') +
      li('Originální doklad předáte účetní na konci měsíce.') + '</ul>' +
    '<h3 style="margin:20px 0 6px">Jak poslat doklad</h3><ol style="padding-left:20px;margin:0">' +
      li('Klepněte na <b>📷 Vyfotit nový doklad</b>, nebo <b>🖼️ Vybrat z galerie nebo PDF</b>.') +
      li('Další list téže faktury, doklad z terminálu při placení kartou nebo další část dlouhé účtenky → <b>📷 Další stránka TOHOTO dokladu</b>.') +
      li('Doklad je celý → <b>✅ Odeslat a vyfotit další doklad</b>, nebo <b>🏁 Odeslat a ukončit</b>. Každý doklad posílejte zvlášť.') +
      li('Aplikaci nezavírejte, dokud svítí „Nezavírejte aplikaci“. Hotovo je, když se objeví zelené <b>✅ Vše odesláno</b>.') +
      li('Bez signálu nevadí: doklady zůstanou v telefonu a odešlou se samy, až aplikaci znovu otevřete.') + '</ol>' +
    '<h3 style="margin:20px 0 6px">Mobilní data</h3><p style="margin:0">Jedna fotka dokladu má zhruba 2–5 MB. Máte-li malý datový limit, posílejte doklady na Wi-Fi. ' +
      'Na telefonu s Androidem můžete dole v aplikaci zapnout <b>📶 Odesílat jen přes Wi-Fi</b>: doklady pak počkají a odešlou se, až budete na Wi-Fi a aplikaci otevřete. Telefon vám to připomene v liště oznámení (povolte aplikaci oznámení, až se zeptá).</p>' +
    '<p style="margin-top:22px">Odkaz je určený výhradně pro Vaši osobu, dál ho prosím neposílejte. Kolega nebo kolegyně dostane vlastní od účetní.</p>' +
    '<p style="color:#666;font-size:12px;margin-top:26px">Zpráva je odeslána automaticky z aplikace Doklady LM. S dotazy se obraťte na účetní.</p></div>';
  const text = 'Dobrý den,\n\nExterní účetní Vás přidala jako odesílatele dokladů za ' + org + '.\n\nOtevřete v telefonu tento odkaz: ' + odkaz +
    '\n\nNa stránce rozklikněte „Přidat na plochu telefonu“ a postupujte podle návodu. Vaše jméno ' + jmeno + ' je už vyplněné.' +
    '\nDoklad: Vyfotit nový doklad → Odeslat a ukončit. Každý doklad zvlášť. Originální doklad předáte účetní na konci měsíce. Fotka má 2–5 MB, s malým datovým limitem posílejte na Wi-Fi.\n\nS dotazy se obraťte na účetní.';
  MailApp.sendEmail({ to: email, subject: 'Posílání dokladů externí účetní – ' + org, body: text, htmlBody: html, name: 'LM účetní kancelář' });
  try { pripravListOznameni_(sh.getParent()).appendRow([new Date(), org, email, 'Odkaz pro odesílání: ' + jmeno, '', '']); } catch (x) { /* záznam není nutný */ }
}

/** E-mail účetní: odkaz do aplikace Doklady účetní, první nastavení a jak s aplikací pracovat. Zapíše se do listu Oznámení. */
function posliOdkazUcetni_(email) {
  const odkaz = odkazUcetni_();
  if (!odkaz) throw new Error('Odkaz zatím není k dispozici (chybí adresa aplikace).');
  let slozka = '';
  try { slozka = korenovaSlozka_().getName(); } catch (x) { /* chybí */ }
  const e = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const li = t => '<li style="margin:4px 0">' + t + '</li>';
  const h3 = t => '<h3 style="margin:22px 0 6px;font-size:16px">' + t + '</h3>';
  const html = '<div style="font-family:Arial,sans-serif;color:#13253d;font-size:15px;line-height:1.5;max-width:620px">' +
    '<p>Dobrý den,</p>' +
    '<p>posíláme odkaz do aplikace <b>Doklady účetní</b>. Najdete v ní všechny doklady, které Vám školy a firmy posílají z telefonu: ' +
      'přečtené údaje (dodavatel, číslo, datum, částka), náhled dokladu, kontrolu, schvalování faktur k proplacení a měsíční souhrny.</p>' +
    '<p style="margin:24px 0"><a href="' + e(odkaz) + '" style="background:#ba9344;color:#fff;text-decoration:none;padding:14px 24px;border-radius:10px;font-weight:bold;display:inline-block">💻 Otevřít aplikaci Doklady účetní</a></p>' +
    h3('Poprvé (jen jednou)') + '<ol style="padding-left:20px;margin:0">' +
      li('Otevřete tento e-mail <b>v počítači</b> a klepněte na tlačítko výše. Nejlépe v prohlížeči <b>Chrome</b> nebo <b>Edge</b>.') +
      li('Nainstalujte si aplikaci: v adresním řádku vpravo klepněte na ikonu <b>Instalovat</b> (počítač se šipkou nebo ⊕) → <b>Instalovat</b>. ' +
        'Aplikace pak bude v nabídce Start a na liště jako samostatné okno. Návod najdete i v aplikaci pod ⚙️ vpravo nahoře.') +
      li('Náhledy dokladů se zobrazí, když je prohlížeč přihlášený Google účtem, se kterým je sdílená složka s doklady' + (slozka ? ' <b>„' + e(slozka) + '“</b>' : '') + '. Pokud místo náhledu vidíte žádost o přístup, přihlaste se v prohlížeči tímto účtem.') +
      li('V telefonu lze aplikaci také používat: otevřete odkaz a zvolte <b>Přidat na plochu</b> (Android: menu ⋮, iPhone: Safari → Sdílet).') + '</ol>' +
    h3('Odesílatelé') + '<p style="margin:0">Pod ⚙️ vpravo nahoře přidáte u každé školy lidi, kteří Vám posílají doklady: jméno, e-mail a <b>Přidat a poslat odkaz</b>. ' +
      'Člověku hned přijde e-mail s osobním odkazem a návodem, jak doklady fotit a posílat. Tamtéž si můžete nastavit krátké zkratky škol a osob.</p>' +
    h3('Jak s aplikací pracovat') + '<ul style="padding-left:20px;margin:0">' +
      li('Nahoře jsou záložky <b>Hotovostní doklady</b>, <b>Platby kartou</b>, <b>Faktury</b> a <b>Zaúčtované doklady</b>. Vlevo u loga přepínáte účetní jednotku (školu).') +
      li('Klepnutím na doklad se vpravo ukáže jeho náhled. Údaje, které se nepřečetly správně, opravíte tlačítkem <b>✎ Opravit údaje</b>.') +
      li('Barvy: <span style="color:#d1453b"><b>červená</b></span> = nečitelné nebo chybí údaj, <span style="color:#e8a33a"><b>oranžová</b></span> = ověřit (nejistota, možná duplicita), <span style="color:#3c9a52"><b>zelená</b></span> = schváleno k proplacení.') +
      li('<b>Faktury, předpisy a smlouvy</b>: nejdřív <b>Schválit k proplacení</b>. Odesílatel dostane e-mailem sestavu schválených dokladů denně kolem 15:00 (nebo hned tlačítkem <b>✉️ Odeslat e-maily hned</b>).') +
      li('Po zaúčtování do účetní knihy klepněte pod částkou na <b>Zaúčtovat?</b>, doklad se přesune do Zaúčtovaných.') +
      li('Špatný doklad vrátíte odesílateli tlačítkem <b>↩ Vrátit odesílateli</b> s důvodem, odesílatel dostane e-mail.') +
      li('<b>Souhrny</b> ukazují součty po měsících a letech, <b>Odeslané e-maily</b> co aplikace komu poslala.') + '</ul>' +
    '<p style="margin-top:22px">Odkaz je určený jen pro Vás, dál ho prosím neposílejte.</p>' +
    '<p style="color:#666;font-size:12px;margin-top:26px">Zpráva je odeslána automaticky ze Správy aplikace Doklady LM.</p></div>';
  const text = 'Dobrý den,\n\nposíláme odkaz do aplikace Doklady účetní (přehled, kontrola a schvalování dokladů od škol):\n' + odkaz +
    '\n\nPoprvé: otevřete odkaz v počítači v Chrome nebo Edge a v adresním řádku klepněte na ikonu Instalovat. Náhledy dokladů se zobrazí, když je prohlížeč přihlášený Google účtem se sdílenou složkou dokladů.' +
    '\nOdesílatele přidáte pod ⚙️ vpravo nahoře (jméno, e-mail, Přidat a poslat odkaz).\n\nOdkaz je určený jen pro Vás, dál ho prosím neposílejte.';
  MailApp.sendEmail({ to: email, subject: 'Aplikace Doklady účetní – odkaz a návod', body: text, htmlBody: html, name: 'LM účetní kancelář' });
  try { pripravListOznameni_(SpreadsheetApp.openById(prop_('SPREADSHEET_ID'))).appendRow([new Date(), 'Účetní', email, 'Odkaz do aplikace Doklady účetní', '', '']); } catch (x) { /* záznam není nutný */ }
}

// ============================================================================
// UPOZORNĚNÍ NA NOVÉ DOKLADY (e-mail účetní: hned po přijetí, nebo jednou denně ráno)
// Nastavuje účetní v aplikaci Doklady účetní → ⚙️ Nastavení. Ručně vložené soubory na Disk se nehlásí.
// ============================================================================
const UPOZ_REZIMY = { vypnuto: 'vypnuto', hned: 'hned po přijetí (do 10 minut, víc dokladů v jednom e-mailu)', denne: 'jednou denně v 7:00' };

function upozorneni_() {
  const pp = PropertiesService.getScriptProperties();
  return { rezim: pp.getProperty('UPOZ_REZIM') || 'vypnuto', email: pp.getProperty('UPOZ_EMAIL') || pp.getProperty('UCETNI_EMAIL') || '',
    naposledy: pp.getProperty('UPOZ_NAPOSLEDY') || '' };
}

/** Uloží nastavení z aplikace Doklady účetní, přenastaví časovač a při změně pošle potvrzovací e-mail (ověří, že e-maily chodí). */
function nastavUpozorneni_(p) {
  const rezim = UPOZ_REZIMY[p.rezim] ? p.rezim : 'vypnuto';
  const email = emaily_(p.email);
  if (rezim !== 'vypnuto' && !email) throw new Error('Napište e-mail, kam mají upozornění chodit.');
  const pp = PropertiesService.getScriptProperties();
  const puvodni = upozorneni_();
  if (rezim !== 'vypnuto' && puvodni.rezim === 'vypnuto') pp.setProperty('UPOZ_POSLEDNI', pp.getProperty('POSLEDNI_DOKLAD') || '0');   // starší doklady nehlásit
  if (rezim !== 'vypnuto' && (rezim !== puvodni.rezim || email !== puvodni.email || !pp.getProperty('UPOZ_EMAIL'))) {
    // Nejdřív e-mail: když neodejde, nastavení se neuloží
    const html = '<div style="font-family:Arial,sans-serif;color:#13253d;font-size:15px;line-height:1.5;max-width:600px"><p>Dobrý den,</p>' +
      '<p>upozornění na nové doklady je zapnuté: <b>' + UPOZ_REZIMY[rezim] + '</b>. Tento e-mail jen ověřuje, že zprávy na tuto adresu chodí.</p>' +
      '<p style="color:#666;font-size:12px;margin-top:26px">Vypnout nebo změnit to můžete v aplikaci Doklady účetní pod ⚙️ Nastavení.</p></div>';
    MailApp.sendEmail({ to: email, subject: 'Upozornění na nové doklady je zapnuté', htmlBody: html,
      body: 'Upozornění na nové doklady je zapnuté: ' + UPOZ_REZIMY[rezim] + '.\nVypnout nebo změnit to můžete v aplikaci Doklady účetní pod Nastavení.', name: 'LM účetní kancelář' });
  }
  pp.setProperty('UPOZ_REZIM', rezim);
  if (email) pp.setProperty('UPOZ_EMAIL', email);
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'upozornitNaDoklady').forEach(t => ScriptApp.deleteTrigger(t));
  pp.deleteProperty('UPOZ_TRIGGER');
  if (rezim === 'denne') pp.setProperty('UPOZ_TRIGGER', ScriptApp.newTrigger('upozornitNaDoklady').timeBased().everyDays(1).atHour(7).create().getUniqueId());
  if (rezim === 'hned') naplanujUpozorneni_();   // co přišlo mezitím
}

/** Volá Prijem.gs po přijetí dokladu: v režimu „hned“ za 10 minut pošle jeden e-mail za všechny nové doklady. */
function naplanujUpozorneni_() {
  if (PropertiesService.getScriptProperties().getProperty('UPOZ_REZIM') !== 'hned') return;
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'upozornitNaDoklady')) return;
  ScriptApp.newTrigger('upozornitNaDoklady').timeBased().after(10 * 60 * 1000).create();
}

/** Pošle účetní přehled dokladů přijatých od posledního upozornění (spouští časovač). Vrací počet nahlášených dokladů. */
function upozornitNaDoklady() {
  const pp = PropertiesService.getScriptProperties();
  const denni = pp.getProperty('UPOZ_TRIGGER');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'upozornitNaDoklady' && t.getUniqueId() !== denni)
    .forEach(t => ScriptApp.deleteTrigger(t));
  const rezim = pp.getProperty('UPOZ_REZIM') || 'vypnuto', email = pp.getProperty('UPOZ_EMAIL');
  if (rezim === 'vypnuto' || !email) return 0;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) { naplanujUpozorneni_(); return 0; }
  try {
    let posledni = Number(pp.getProperty('UPOZ_POSLEDNI') || 0);
    if (Number(pp.getProperty('POSLEDNI_DOKLAD') || 0) < posledni) posledni = 0;   // po vynulování začínají čísla znovu od 1
    const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
    const pr = ss.getSheetByName(LIST_PRIJEM);
    if (!pr || pr.getLastRow() < 2) return 0;
    const od = Math.max(2, pr.getLastRow() - 499);
    let nejvyssi = posledni;
    const nove = pr.getRange(od, 1, pr.getLastRow() - od + 1, PR_HLAVICKA.length).getValues().filter(r => {
      const c = Number((/^D(\d+)$/.exec(String(r[PR.DOKLAD - 1])) || [])[1] || 0);
      if (c <= posledni) return false;
      nejvyssi = Math.max(nejvyssi, c);
      return String(r[PR.UID - 1]).indexOf('disk-') !== 0;
    });
    if (nove.length) {
      const tz = Session.getScriptTimeZone();
      const e = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
      const cas = d => d instanceof Date ? Utilities.formatDate(d, tz, 'd.M. H:mm') : '';
      const org = [...new Set(nove.map(r => String(r[PR.KDO - 1])))];
      const td = 'style="padding:6px 8px;border-bottom:1px solid #e3e6ea;vertical-align:top"';
      const odkaz = odkazUcetni_();
      const html = '<div style="font-family:Arial,sans-serif;color:#13253d;font-size:15px;line-height:1.5;max-width:640px"><p>Dobrý den,</p>' +
        '<p>' + (nove.length === 1 ? 'přišel nový doklad' : 'přišly nové doklady (' + nove.length + ')') + ':</p>' +
        '<table style="border-collapse:collapse;font-size:14px;width:100%">' +
        '<tr style="color:#666;font-size:12px;text-align:left"><th ' + td + '>Přijato</th><th ' + td + '>Doklad</th><th ' + td + '>Od</th><th ' + td + '>Poznámka</th></tr>' +
        nove.map(r => '<tr><td ' + td + '>' + cas(r[PR.CAS - 1]) + '</td><td ' + td + '>' + e(r[PR.DOKLAD - 1]) + (Number(r[PR.STRAN - 1]) > 1 ? ' <small style="color:#666">(' + r[PR.STRAN - 1] + ' str.)</small>' : '') +
          '</td><td ' + td + '><b>' + e(r[PR.KDO - 1]) + '</b>' + (r[PR.POSILA - 1] ? '<br><small style="color:#666">' + e(r[PR.POSILA - 1]) + '</small>' : '') +
          '</td><td ' + td + '>' + e(String(r[PR.POZN - 1] || '').slice(0, 200)) + '</td></tr>').join('') + '</table>' +
        (odkaz ? '<p style="margin:24px 0"><a href="' + e(odkaz) + '" style="background:#ba9344;color:#fff;text-decoration:none;padding:12px 22px;border-radius:10px;font-weight:bold;display:inline-block">💻 Otevřít aplikaci Doklady účetní</a></p>' : '') +
        '<p style="color:#666;font-size:12px;margin-top:26px">Upozornění ' + UPOZ_REZIMY[rezim] + '. Vypnout nebo změnit ho můžete v aplikaci Doklady účetní pod ⚙️ Nastavení.</p></div>';
      const text = 'Dobrý den,\n\nnové doklady (' + nove.length + '):\n' +
        nove.map(r => cas(r[PR.CAS - 1]) + '  ' + r[PR.DOKLAD - 1] + '  ' + r[PR.KDO - 1] + (r[PR.POSILA - 1] ? ' (' + r[PR.POSILA - 1] + ')' : '') + (r[PR.POZN - 1] ? ' – ' + String(r[PR.POZN - 1]).slice(0, 200) : '')).join('\n') +
        (odkaz ? '\n\nAplikace Doklady účetní: ' + odkaz : '');
      const predmet = (nove.length === 1 ? 'Nový doklad' : 'Nové doklady (' + nove.length + ')') + ' – ' + (org.length > 2 ? org.slice(0, 2).join(', ') + ' a další' : org.join(', '));
      MailApp.sendEmail({ to: email, subject: predmet.slice(0, 200), htmlBody: html, body: text, name: 'LM účetní kancelář' });
      pp.setProperty('UPOZ_NAPOSLEDY', Utilities.formatDate(new Date(), tz, 'd.M.yyyy H:mm'));
      const cisla = nove.map(r => r[PR.DOKLAD - 1]);
      try { pripravListOznameni_(ss).appendRow([new Date(), 'Účetní', email, 'Upozornění na nové doklady: ' + (cisla.length > 1 ? cisla[0] + '–' + cisla[cisla.length - 1] : cisla[0]), nove.length, '']); } catch (x) { /* záznam není nutný */ }
    }
    pp.setProperty('UPOZ_POSLEDNI', String(nejvyssi));
    return nove.length;
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// ODKAZY A SLOŽKY ODESÍLATELŮ
// ============================================================================
/** Odkaz do aplikace Odesílání: …/lenka/#s=<ID nasazení>[&d=<doména>]&k=<kód odesílatele> */
function odkazOdesilatele_(kod) {
  const m = /script\.google\.com\/(?:a\/macros\/([^\/]+)\/|macros\/)s\/([A-Za-z0-9_-]+)\/exec/.exec(adresaAplikace_());
  if (!m || !kod) return '';
  return ADRESA_APLIKACE + '?s=' + m[2] + (m[1] ? '&d=' + encodeURIComponent(m[1]) : '') + '&k=' + kod;
}

function novyKod_() { return Utilities.getUuid().replace(/-/g, ''); }

function doplnRadek_(sh, radek) {
  const jmeno = String(sh.getRange(radek, OD.JMENO).getValue()).trim();
  if (!jmeno) return;
  let kod = sh.getRange(radek, OD.KOD).getValue();
  if (!kod) {
    // Starší instalace: kód byl součástí odkazu ?k=…
    kod = tokenZOdkazu_(sh.getRange(radek, OD.ODKAZ).getValue()) || novyKod_();
    sh.getRange(radek, OD.KOD).setValue(kod);
  }
  sh.getRange(radek, OD.ODKAZ).setValue(odkazOdesilatele_(kod) || 'Odkaz vznikne po přihlášení do Správy');
  if (!sh.getRange(radek, OD.SLOZKA).getValue()) {
    const koren = korenovaSlozka_();
    const nazev = jmeno.replace(/[\/\\]/g, '-');
    const it = koren.getFoldersByName(nazev);
    sh.getRange(radek, OD.SLOZKA).setValue((it.hasNext() ? it.next() : koren.createFolder(nazev)).getUrl());
  }
}

function prepisOdkazy_() {
  const sh = listOdesilatelu_();
  if (sh.getLastRow() < 2) return;
  sh.getRange(2, OD.JMENO, sh.getLastRow() - 1, 1).getValues().forEach((j, i) => {
    if (String(j[0]).trim()) doplnRadek_(sh, i + 2);
  });
}

function radekPodleKodu_(sh, kod) {
  if (!/^[a-f0-9]{32}$/.test(kod || '') || sh.getLastRow() < 2) throw new Error('Odesílatel nenalezen.');
  const i = sh.getRange(2, OD.KOD, sh.getLastRow() - 1, 1).getValues().findIndex(r => r[0] === kod);
  if (i < 0) throw new Error('Odesílatel nenalezen.');
  return i + 2;
}

function prvniVolnyRadek_(sh) {
  const jmena = sh.getRange(1, OD.JMENO, sh.getMaxRows(), 1).getValues();
  let r = jmena.length;
  while (r > 1 && !String(jmena[r - 1][0]).trim()) r--;
  if (r + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
  return r + 1;
}

// ============================================================================
// NASTAVENÍ A ZALOŽENÍ LISTŮ
// ============================================================================
function cfg_() {
  const mb = Number(PropertiesService.getScriptProperties().getProperty('MAX_MB'));
  return { maxMb: mb >= 1 ? mb : VYCHOZI.MAX_VELIKOST_MB, pripony: VYCHOZI.POVOLENE_PRIPONY };
}

function adresaAplikace_() {
  return PropertiesService.getScriptProperties().getProperty('WEB_APP_URL') || '';
}

function korenovaSlozka_() {
  try { return DriveApp.getFolderById(prop_('ROOT_FOLDER_ID')); } catch (e) {
    throw new Error('Složka pro doklady není dostupná. Zvolte ji ve Správě (Nastavení → Složka).');
  }
}

function pripravListOdesilatelu_(ss) {
  let od = ss.getSheetByName(LIST_ODESILATELE);
  if (!od) {
    od = ss.getSheets()[0];
    if (od.getLastRow() > 0) od = ss.insertSheet(LIST_ODESILATELE, 0); else od.setName(LIST_ODESILATELE);
    od.setFrozenRows(1);
    od.getRange(2, OD.POSLEDNI, od.getMaxRows() - 1, 1).setNumberFormat('d.M.yyyy H:mm');
    od.setColumnWidth(OD.JMENO, 200); od.setColumnWidth(OD.ODKAZ, 380); od.setColumnWidth(OD.SLOZKA, 250);
  }
  od.getRange(1, 1, 1, OD_HLAVICKA.length).setValues([OD_HLAVICKA])
    .setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
  return od;
}

function pripravListPrijem_(ss) {
  let pr = ss.getSheetByName(LIST_PRIJEM);
  if (!pr) {
    pr = ss.insertSheet(LIST_PRIJEM);
    pr.setFrozenRows(1);
    pr.getRange(2, 1, pr.getMaxRows() - 1, 1).setNumberFormat('d.M.yyyy H:mm');
  }
  pr.getRange(1, 1, 1, PR_HLAVICKA.length).setValues([PR_HLAVICKA])
    .setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
  return pr;
}

function listOdesilatelu_() {
  const sh = SpreadsheetApp.openById(prop_('SPREADSHEET_ID')).getSheetByName(LIST_ODESILATELE);
  if (!sh) throw new Error('Chybí list „' + LIST_ODESILATELE + '“ – v Apps Script spusťte funkci „nastavit“.');
  return sh;
}

function prop_(klic, volitelne) {
  const v = PropertiesService.getScriptProperties().getProperty(klic);
  if (!v && volitelne) return '';
  if (!v) throw new Error('Chybí ' + klic + ' – v Apps Script spusťte funkci „nastavit“.');
  return v;
}

/** Hlavička listu Odesílatelé včetně novějších sloupců (E-mail, organizace). */
function hlavickaOdesilatelu_(sh) {
  if (sh.getRange(1, OD_HLAVICKA.length).getValue() === OD_HLAVICKA[OD_HLAVICKA.length - 1]) return;
  sh.getRange(1, 1, 1, OD_HLAVICKA.length).setValues([OD_HLAVICKA])
    .setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
}

// Odesílatelé (lidé) uvnitř organizace: sloupec Osoby = „Jméno Příjmení <e-mail>; …“.
// Přidávají se sami na odkazu organizace nebo ve Správě. Sloupec E-mail(y) = jejich e-maily (pro oznámení).
function nactiOsobyZTextu_(t) {
  return String(t || '').split(';').map(x => x.trim()).filter(Boolean).map(x => {
    const m = /^(.*?)\s*<([^>]*)>$/.exec(x);
    return m ? { jmeno: m[1].trim(), email: m[2].trim() } : { jmeno: x, email: '' };
  }).filter(o => o.jmeno);
}
/** Jen jména (pro odkaz organizace – e-maily se ven neposílají). */
function rozdelOsoby_(t) { return nactiOsobyZTextu_(t).map(o => o.jmeno); }
function nactiOsoby_(sh, radek) { return nactiOsobyZTextu_(sh.getRange(radek, OD.OSOBY).getValue()); }
function ulozOsoby_(sh, radek, osoby) {
  hlavickaOdesilatelu_(sh);
  const seznam = osoby.slice(0, 50);
  sh.getRange(radek, OD.OSOBY).setValue(seznam.map(o => o.jmeno + (o.email ? ' <' + o.email + '>' : '')).join('; '));
  const emaily = [...new Set(seznam.map(o => o.email).filter(Boolean))];
  sh.getRange(radek, OD.EMAIL).setValue(emaily.join(', '));
}
function platneJmenoOsoby_(t) { return /^[\p{L}][\p{L}'’.-]+(?: +[\p{L}][\p{L}'’.-]+)+$/u.test(t) && t.length <= 80; }
/** Přidá odesílatele do organizace (nebo doplní e-mail, je-li už v ní). Vrací jména. */
function pridejOsobu_(sh, radek, jmeno, email) {
  const osoby = nactiOsoby_(sh, radek);
  const o = osoby.find(x => x.jmeno.toLowerCase() === jmeno.toLowerCase());
  if (!o) { osoby.push({ jmeno, email: email || '' }); ulozOsoby_(sh, radek, osoby); }
  else if (email && o.email !== email) { o.email = email; ulozOsoby_(sh, radek, osoby); }
  return osoby.map(x => x.jmeno);
}
/** Přejmenuje organizaci: řádek, složku na Disku a jméno u dosavadních dokladů. */
function prejmenujOrganizaci_(sh, r, nove) {
  const stare = String(sh.getRange(r, OD.JMENO).getValue()).trim();
  if (sh.getLastRow() > 1 && sh.getRange(2, OD.JMENO, sh.getLastRow() - 1, 1).getValues()
    .some((x, i) => i + 2 !== r && String(x[0]).trim().toLowerCase() === nove.toLowerCase())) {
    throw new Error('Organizace „' + nove + '“ už existuje.');
  }
  sh.getRange(r, OD.JMENO).setValue(nove);
  if (!stare || stare === nove) return;
  try { const id = (/folders\/([A-Za-z0-9_-]+)/.exec(sh.getRange(r, OD.SLOZKA).getValue()) || [])[1]; if (id) DriveApp.getFolderById(id).setName(nove.replace(/[\/\\]/g, '-')); } catch (e) { /* složka zůstane */ }
  const ss = sh.getParent();
  [[LIST_PRIJEM, PR.KDO], ['Doklady', 3], ['Položky', 2], ['Oznámení', 2]].forEach(([nazev, sl]) => {
    const l = ss.getSheetByName(nazev);
    if (l && l.getLastRow() > 1) l.getRange(2, sl, l.getLastRow() - 1, 1).createTextFinder(stare).matchEntireCell(true).replaceAllWith(nove);
  });
}

/** Jeden nebo víc e-mailů (oddělené čárkou, středníkem nebo mezerou) → „a@b.cz, c@d.cz“. */
function emaily_(text) {
  const casti = String(text || '').split(/[\s,;]+/).map(e => e.trim()).filter(Boolean);
  casti.forEach(e => { if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('E-mail „' + e + '“ není celý (chybí @ a doména, např. jan@seznam.cz).'); });
  return casti.slice(0, 5).join(', ');
}

/** České IČO: 8 číslic, poslední je kontrolní (modulo 11). */
function icoPlatne_(ico) {
  if (!/^\d{8}$/.test(ico)) return false;
  let soucet = 0;
  for (let i = 0; i < 7; i++) soucet += Number(ico[i]) * (8 - i);
  return (11 - soucet % 11) % 10 === Number(ico[7]);
}

/** Název, sídlo a DIČ subjektu z registru ARES (Ministerstvo financí, veřejné REST API). */
function aresSubjekt_(ico) {
  let r;
  try {
    r = UrlFetchApp.fetch('https://ares.gov.cz/ekonomicke-subjekty-v-be/rest/ekonomicke-subjekty/' + ico,
      { muteHttpExceptions: true, headers: { Accept: 'application/json' } });
  } catch (e) {
    throw new Error('Registr ARES teď nejde kontaktovat. Vyplňte název a sídlo ručně a dejte „Uložit ručně“.');
  }
  const kod = r.getResponseCode();
  if (kod === 404) throw new Error('IČO ' + ico + ' v registru ARES není. Zkontrolujte ho.');
  if (kod !== 200) throw new Error('Registr ARES odpověděl chybou ' + kod + '. Vyplňte název a sídlo ručně a dejte „Uložit ručně“.');
  const j = JSON.parse(r.getContentText());
  const s = j.sidlo || {};
  const cislo = [s.cisloDomovni, s.cisloOrientacni ? s.cisloOrientacni + (s.cisloOrientacniPismeno || '') : ''].filter(Boolean).join('/');
  const adresa = s.textovaAdresa ||
    [[s.nazevUlice || s.nazevCastiObce || s.nazevObce, cislo].filter(Boolean).join(' '), [s.psc, s.nazevObce].filter(Boolean).join(' ')].filter(Boolean).join(', ');
  const nazev = String(j.obchodniJmeno || '').trim();
  if (!nazev) throw new Error('ARES nevrátil název pro IČO ' + ico + '. Vyplňte název a sídlo ručně.');
  return { nazev, adresa: String(adresa || '').trim(), dic: String(j.dic || '').trim() };
}

function tokenZOdkazu_(odkaz) {
  const m = /[?&#]k=([a-f0-9]{32})/.exec(String(odkaz || ''));
  return m ? m[1] : '';
}
