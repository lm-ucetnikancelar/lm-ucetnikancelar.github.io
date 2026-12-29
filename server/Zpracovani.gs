// VERZE 2026-12-29 12:52 · LM účetní kancelář · Zpracovani.gs   (při vložení zkontrolujte v LM ADMIN → Nastavení → Verze serveru)
const VERZE_ZPRACOVANI = '2026-12-29 12:52';
/**
 * LENKA – Zpracovani.gs
 * ----------------------------------------------------------------------------
 * Zpracování přijatých dokladů na serveru (v telefonu se nic nezpracovává):
 *   1. Rozpoznání dokladu umělou inteligencí Gemini (bezplatná úroveň, klíč z aistudio.google.com).
 *   2. Upravená kopie: oříznutí na samotný doklad a otočení na výšku (PDF), originál ve složce „originály“.
 *   3. List Doklady (jeden řádek = jeden doklad, částky vč. DPH), barevné upozornění na problémy,
 *      list Položky, list Měsíce (součty) a kontrola duplicit.
 *   4. Hotovost a platby kartou se jen zaúčtují; faktury/předpisy účetní schválí → odesílatel dostane e-mail, že může proplatit
 *      (s historií dříve potvrzených dokladů). Každé odeslání se zapíše do listu Oznámení.
 *
 * Spouští se samo (časovače založí uložení klíče v LM ADMIN):
 *   zpracovatDoklady  – po přijetí dokladu a každých 15 minut (dožene i doklady odložené kvůli limitům)
 *   odeslatOznameni   – denně kolem 15:00 (účetní může poslat i hned tlačítkem)
 */

const LIST_DOKLADY = 'Doklady';
const LIST_POLOZKY = 'Položky';
const LIST_MESICE = 'Měsíce';
const LIST_OZNAMENI = 'Oznámení';

// Sloupce listu Doklady
const DK = {
  DOKLAD: 1, PRIJATO: 2, KDO: 3, DRUH: 4, DATUM: 5, SPLATNOST: 6, DODAVATEL: 7, ICO: 8, CISLO: 9, VS: 10,
  POPIS: 11, CASTKA: 12, MENA: 13, UHRADA: 14, CITELNOST: 15, UPOZORNENI: 16, KONTROLA: 17, KONTROLA_DNE: 18,
  OZNAMENO: 19, SOUBOR: 20, ORIGINAL: 21, POZN_ODES: 22, POZN_UCETNI: 23, STAV: 24, POKUSY: 25, ZAVAZNOST: 26, ZAUCTOVANO: 27, OTISK: 28, NENI_DUP: 29,
  ODBERATEL: 30, ODB_ICO: 31, POSILA: 32, PORADI: 33, DUZP: 34, DOSLO: 35,
};
const DK_HLAVICKA = ['Doklad', 'Přijato', 'Odesílatel', 'Druh', 'Datum dokladu', 'Splatnost', 'Dodavatel', 'IČO',
  'Číslo dokladu', 'Var. symbol', 'Popis', 'Částka vč. DPH', 'Měna', 'Úhrada', 'Čitelnost', 'Upozornění', 'Kontrola',
  'Zkontrolováno dne', 'Oznámeno odesílateli', 'Soubor (upravený)', 'Originál', 'Poznámka odesílatele',
  'Poznámka účetní', 'Stav zpracování', 'Pokusy', 'Závažnost', 'Zaúčtováno', 'Otisk souboru', 'Není duplicita',
  'Odběratel na dokladu', 'IČO odběratele', 'Odeslal(a)', 'Pořadové číslo', 'DUZP', 'Došlo (datum na dokladu)'];
const DRUHY = { hotovost: 'Hotovost', karta: 'Platba kartou', faktura: 'Faktura', predpis: 'Předpis', jine: 'Jiné' };
/** Zaplaceno na místě (hotově nebo kartou): neschvaluje se, jen zaúčtuje. */
const naMiste_ = druh => druh === 'hotovost' || druh === 'karta';
/** Číselné řady dokladů (H001, K001, F001): písmeno podle druhu. Předpis patří k fakturám, Jiné číslo nemá. */
const RADY_CISEL = { hotovost: 'H', karta: 'K', faktura: 'F', predpis: 'F' };
const UHRADY = { hotove: 'Hotově', kartou: 'Kartou', prevodem: 'Převodem', neuvedeno: '' };
const CITELNOST = { dobra: 'Dobrá', zhorsena: 'Zhoršená', spatna: 'Špatná' };

// Flash-Lite: bezplatně 15 dotazů/min a 500/den (Flash jen 5/min a 20/den). Jeden doklad = jeden dotaz.
const AI_MODEL_VYCHOZI = 'gemini-3.5-flash-lite';
const AI_PAUZA_MS = 4500;   // mezi doklady, aby se nepřekročilo 15 dotazů za minutu
const ZPRACOVANI_MAX_POKUSU = 3;

// ============================================================================
// HLAVNÍ BĚH – zpracování čekajících dokladů
// ============================================================================
async function zpracovatDoklady() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'zpracovatDoklady' && t.getTriggerSource() === ScriptApp.TriggerSource.CLOCK)
    .forEach(t => { if (!jePravidelny_(t)) ScriptApp.deleteTrigger(t); });
  // Zámek jen pro zpracování (ne LockService – ten by na minuty zablokoval příjem nových dokladů)
  const cache = CacheService.getScriptCache();
  if (cache.get('zpracovani_bezi')) return;   // už běží jiný běh
  cache.put('zpracovani_bezi', '1', 330);
  try {
    const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
    const dk = pripravListDoklady_(ss);
    try { nactiZDisku_(); } catch (e) { /* ručně vložené soubory se zkusí příště */ }
    prevezmiZPrijmu_(ss, dk);
    kontrolaDuplicit_(ss);
    if (prop_('MESICE_ZASTARALE', true)) prepocitejMesice_(ss);   // list Měsíce po úpravách z aplikace
    const klic = prop_('GEMINI_KLIC', true);
    if (!klic) { prepocitejMesice_(ss); return; }

    const zacatek = Date.now();
    const posledni = dk.getLastRow();
    if (posledni < 2) return;
    const data = dk.getRange(2, 1, posledni - 1, DK_HLAVICKA.length).getValues();
    let zmena = false, zpracovanoTed = 0, opakovano = false;
    for (let i = 0; i < data.length; i++) {
      const stav = String(data[i][DK.STAV - 1]);
      if (stav !== 'Čeká' && stav.indexOf('Opakuje se') !== 0) continue;
      if (Date.now() - zacatek > 4 * 60 * 1000) break;   // limit běhu skriptu je 6 min
      const radek = i + 2;
      try {
        if (zpracovanoTed++) Utilities.sleep(AI_PAUZA_MS);
        await zpracujDoklad_(ss, dk, radek, data, klic);
        if (!zmena) PropertiesService.getScriptProperties().deleteProperty('AI_POSLEDNI_CHYBA');   // funguje → stará chyba pryč
        zmena = true;
      } catch (err) {
        const zprava = String(err && err.message || err).slice(0, 150);
        if (err && err.limit && !opakovano && Date.now() - zacatek < 3 * 60 * 1000) {   // minutový limit: chvíli počkat a zkusit znovu
          opakovano = true; Utilities.sleep(30 * 1000); i--; continue;
        }
        if (err && err.limit) {   // limit bezplatné úrovně: nic nepočítat jako chybu, zkusí se později
          PropertiesService.getScriptProperties().setProperty('AI_POSLEDNI_CHYBA', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd. M. H:mm') + ' ' + zprava);
          break;
        }
        const pokusy = (Number(data[i][DK.POKUSY - 1]) || 0) + 1;
        dk.getRange(radek, DK.POKUSY).setValue(pokusy);
        PropertiesService.getScriptProperties().setProperty('AI_POSLEDNI_CHYBA', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd. M. H:mm') + ' ' + data[i][0] + ': ' + zprava);
        if (pokusy >= ZPRACOVANI_MAX_POKUSU) {
          dk.getRange(radek, DK.STAV).setValue('Chyba: ' + zprava);
          dk.getRange(radek, DK.UPOZORNENI).setValue('Nezpracováno automaticky – zkontrolujte ručně');
          dk.getRange(radek, DK.ZAVAZNOST).setValue(2);
          zmena = true;
        } else {
          dk.getRange(radek, DK.STAV).setValue('Opakuje se (' + zprava + ')');
        }
      }
    }
    if (zmena) prepocitejMesice_(ss);
    if (zmena) kontrolaDuplicit_(ss);
    if (zmena) ocislujDoklady_(ss);
    doplnDoslo_(dk, klic, zacatek);
  } finally {
    cache.remove('zpracovani_bezi');
  }
}

/**
 * Spustit JEDNOU z editoru po nahrání tohoto souboru: povolí oprávnění (e-maily, časovače),
 * založí listy Doklady, Položky, Oznámení a Měsíce. Klíč Gemini se pak vkládá v LM ADMIN.
 */
function povolitZpracovani() {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  pripravListDoklady_(ss); pripravListPolozky_(ss); pripravListOznameni_(ss); prepocitejMesice_(ss);
  Logger.log('E-mailů dnes ještě lze poslat: ' + MailApp.getRemainingDailyQuota());
  const klic = prop_('GEMINI_KLIC', true);
  if (klic) {
    const chyba = testKlice_(klic);
    Logger.log(chyba ? 'KLÍČ GEMINI NEFUNGUJE: ' + chyba : 'Klíč Gemini funguje.');
    zalozCasovace_(); Logger.log('Časovače běží.');
  }
  else Logger.log('Hotovo. Teď vložte klíč Gemini v LM ADMIN → Nastavení.');
}

function jePravidelny_(t) {
  return PropertiesService.getScriptProperties().getProperty('TRIGGER_ZPRAC') === t.getUniqueId();
}

/** Brzké zpracování po přijetí dokladu (volá Prijem.gs). */
function naplanujZpracovani_() {
  if (!prop_('GEMINI_KLIC', true)) return;
  const jednorazove = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'zpracovatDoklady' && !jePravidelny_(t));
  if (jednorazove.length) return;
  ScriptApp.newTrigger('zpracovatDoklady').timeBased().after(60 * 1000).create();
}

/** Založí pravidelné časovače (volá se při uložení klíče v LM ADMIN). */
function zalozCasovace_() {
  const props = PropertiesService.getScriptProperties();
  const vsechny = ScriptApp.getProjectTriggers();
  const ma = (fn, klic) => vsechny.some(t => t.getHandlerFunction() === fn && props.getProperty(klic) === t.getUniqueId());
  if (!ma('zpracovatDoklady', 'TRIGGER_ZPRAC')) {
    const t = ScriptApp.newTrigger('zpracovatDoklady').timeBased().everyMinutes(15).create();
    props.setProperty('TRIGGER_ZPRAC', t.getUniqueId());
  }
  if (!ma('odeslatOznameni', 'TRIGGER_OZNAM')) {
    const t = ScriptApp.newTrigger('odeslatOznameni').timeBased().everyDays(1).atHour(15).create();
    props.setProperty('TRIGGER_OZNAM', t.getUniqueId());
  }
}

/** Nové doklady z listu Příjem → list Doklady (stav Čeká). */
function prevezmiZPrijmu_(ss, dk) {
  const pr = ss.getSheetByName(LIST_PRIJEM);
  if (!pr || pr.getLastRow() < 2) return;
  const mam = new Set(dk.getLastRow() > 1 ? dk.getRange(2, DK.DOKLAD, dk.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : []);
  const od = Math.max(2, pr.getLastRow() - 999);
  const nove = [];
  pr.getRange(od, 1, pr.getLastRow() - od + 1, PR_HLAVICKA.length).getValues().forEach(r => {
    const doklad = String(r[PR.DOKLAD - 1]);
    const stav = String(r[PR.STAV - 1]);
    if (!/^D\d+$/.test(doklad) || mam.has(doklad)) return;
    if (stav.indexOf('Spojuje se') === 0) return;   // počká na spojení stránek
    const radek = new Array(DK_HLAVICKA.length).fill('');
    radek[DK.DOKLAD - 1] = doklad;
    radek[DK.PRIJATO - 1] = r[PR.CAS - 1];
    radek[DK.KDO - 1] = r[PR.KDO - 1];
    radek[DK.POSILA - 1] = r[PR.POSILA - 1] || '';
    radek[DK.ORIGINAL - 1] = r[PR.SOUBOR - 1];
    radek[DK.SOUBOR - 1] = r[PR.SOUBOR - 1];
    radek[DK.POZN_ODES - 1] = r[PR.POZN - 1];
    radek[DK.STAV - 1] = 'Čeká';
    radek[DK.POKUSY - 1] = 0;
    radek[DK.ZAVAZNOST - 1] = 0;
    if (stav.indexOf('Nespojeno') === 0) radek[DK.UPOZORNENI - 1] = 'Stránky nebyly spojeny, zpracována jen první';
    nove.push(radek);
  });
  if (nove.length) dk.getRange(dk.getLastRow() + 1, 1, nove.length, DK_HLAVICKA.length).setValues(nove);
}

// ============================================================================
// ZPRACOVÁNÍ JEDNOHO DOKLADU
// ============================================================================
/** Vstup pro AI i pro upravenou kopii: PDF tak, jak je, obrázek jako JPEG (s orientací z fotoaparátu). */
function vstupProAi_(f, id) {
  const typ = f.getMimeType();
  if (typ === 'application/pdf') return { typ: 'application/pdf', bajty: f.getBlob().getBytes() };
  let bajty;
  try { bajty = nahledJpeg_(id); } catch (e) {
    if (typ !== 'image/jpeg' && typ !== 'image/png') throw e;   // HEIC apod. bez náhledu: zkusí se později
    bajty = f.getBlob().getBytes();
  }
  return { typ: 'image/jpeg', bajty };
}

async function zpracujDoklad_(ss, dk, radek, data, klic) {
  const r = data[radek - 2];
  const id = idZOdkazu_(r[DK.ORIGINAL - 1]);
  if (!id) throw new Error('Chybí odkaz na soubor');
  const f = DriveApp.getFileById(id);
  const vstup = vstupProAi_(f, id);
  const v = rozpoznejDoklad_(vstup, klic);
  // Datum v budoucnu nebo starší než rok bývá špatně přečtené (např. z čísla dokladu) → vzít DUZP, je-li uvedené a rozumné
  const dnes = Date.now(), d0 = datumZTextu_(v.datum), duzp = datumZTextu_(v.duzp);
  const rozumne = d => d && d.getTime() - dnes <= 2 * 864e5 && dnes - d.getTime() <= 365 * 864e5;
  if (d0 && !rozumne(d0) && rozumne(duzp)) v.datum = v.duzp;   // i datum starší než rok (špatně přečtený rok)
  // Druh a způsob úhrady musí souhlasit (paragon placený kartou = Platba kartou)
  if (v.druh === 'hotovost' && v.uhrada === 'kartou') v.druh = 'karta';
  if (v.druh === 'karta' && (!v.uhrada || v.uhrada === 'neuvedeno' || v.uhrada === 'hotove')) v.uhrada = 'kartou';
  // Výběr z bankomatu = příjem do hotovosti (pokladny), i když se vybíralo kartou
  if (v.vyber_hotovosti === true) {
    v.druh = 'hotovost'; v.uhrada = 'hotove';
    if (!/bankomat|výběr/i.test(v.popis || '')) v.popis = ('Výběr z bankomatu ' + (v.popis || '')).trim();
  }
  cenySDph_(v);   // položky vždy v cenách vč. DPH
  v.otisk = otiskSouboru_(id);
  r[DK.OTISK - 1] = v.otisk;
  const kontroly = kontrolaDokladu_(v, data, radek - 2, organizaceOdesilatele_(ss, r[DK.KDO - 1]));
  const prev = String(r[DK.UPOZORNENI - 1] || '');
  if (prev && prev.indexOf('Nezpracováno') !== 0) kontroly.texty.unshift(prev);

  // Upravená kopie (oříznutí + otočení). Když se nic nemění, zůstane originál.
  let upraveny = r[DK.ORIGINAL - 1];
  try {
    const pdf = await upravenePdf_(vstup, v.stranky || []);
    if (pdf) {
      const slozka = f.getParents().next();
      const zaklad = f.getName().replace(/\.[a-z0-9]+$/i, '');
      const nova = slozka.createFile(Utilities.newBlob(pdf, 'application/pdf', zaklad + '_upraveno.pdf'));
      upraveny = nova.getUrl();
      const it = slozka.getFoldersByName('originály');
      f.moveTo(it.hasNext() ? it.next() : slozka.createFolder('originály'));
    }
  } catch (e) {
    kontroly.texty.push('Úprava (ořez/otočení) se nepovedla');
  }

  const radekData = data[radek - 2];
  const nastav = (sl, hodnota) => { radekData[sl - 1] = hodnota; };
  nastav(DK.DRUH, DRUHY[v.druh] || 'Jiné');
  nastav(DK.DATUM, datumZTextu_(v.datum) || '');
  nastav(DK.SPLATNOST, datumZTextu_(v.splatnost) || '');
  nastav(DK.DUZP, datumZTextu_(v.duzp) || datumZTextu_(v.datum) || '');
  nastav(DK.DOSLO, naMiste_(v.druh) ? '' : datumDoslo_(v.datum_prijeti, datumZTextu_(v.datum), r[DK.PRIJATO - 1]) || '');
  nastav(DK.DODAVATEL, String(v.dodavatel || '').slice(0, 120));
  nastav(DK.ICO, String(v.ico || '').replace(/\D/g, '').slice(0, 10));
  nastav(DK.CISLO, String(v.cislo || '').slice(0, 40));
  nastav(DK.VS, String(v.vs || '').replace(/\D/g, '').slice(0, 10));
  nastav(DK.POPIS, String(v.popis || '').slice(0, 200));
  nastav(DK.CASTKA, typeof v.castka === 'number' ? Math.round(v.castka * 100) / 100 : '');
  nastav(DK.MENA, menaKod_(v.mena));
  nastav(DK.UHRADA, UHRADY[v.uhrada] || '');
  nastav(DK.CITELNOST, CITELNOST[v.citelnost] || '');
  nastav(DK.UPOZORNENI, kontroly.texty.join('; '));
  nastav(DK.ZAVAZNOST, kontroly.zavaznost);
  nastav(DK.SOUBOR, upraveny);
  nastav(DK.ODBERATEL, String(v.odberatel || '').slice(0, 150));
  nastav(DK.ODB_ICO, icoZTextu_(v.odberatel_ico));
  nastav(DK.STAV, 'Hotovo');
  if (kontroly.duplicita) {
    nastav(DK.STAV, 'Duplicita');
    try {
      const cil = slozkaDuplicit_();
      const idU = idZOdkazu_(upraveny);
      if (idU && idU !== f.getId()) DriveApp.getFileById(idU).moveTo(cil);
      f.moveTo(cil);
    } catch (e) { /* soubor zůstane na místě, doklad je i tak vyřazen */ }
  }
  // IČO a VS jako text (nuly na začátku)
  dk.getRange(radek, DK.VS).setNumberFormat('@');
  dk.getRange(radek, DK.ODB_ICO).setNumberFormat('@');
  dk.getRange(radek, 1, 1, DK_HLAVICKA.length).setValues([radekData]);

  // Položky
  const pol = (v.polozky || []).slice(0, 60).filter(p => p && String(p.popis || '').trim());
  if (pol.length) {
    const ps = pripravListPolozky_(ss);
    ps.getRange(ps.getLastRow() + 1, 1, pol.length, 7).setValues(pol.map(p => [
      radekData[DK.DOKLAD - 1], radekData[DK.KDO - 1], radekData[DK.DATUM - 1], radekData[DK.DODAVATEL - 1],
      String(p.popis).slice(0, 150), typeof p.mnozstvi === 'number' ? p.mnozstvi : '', typeof p.cena === 'number' ? p.cena : '']));
  }
}

// ============================================================================
// GEMINI
// ============================================================================
const POKYN_DOSLO = 'datum_prijeti = datum, kdy faktura došla příjemci: dopsané rukou nebo razítkem dodatečně na doklad (např. „došlo 5. 12.“, „přijato“, „doručeno“, „došla dne“, ' +
  'podací razítko, nebo samotné rukou připsané datum na tištěné faktuře). Formát RRRR-MM-DD; když u data chybí rok, vrať MM-DD. ' +
  'Nepatří sem tištěná data ani rukou psané datum zaplacení, schválení či podpisu („zaplaceno“, „uhrazeno“, „schválil“). Když tam není nebo ho nepřečteš, nech prázdné. ' +
  'Datum přijetí nikdy nepoužij jako datum, splatnost ani duzp.';
const AI_POKYN = [
  'Jsi asistent účetní české školy. Soubor obsahuje jeden účetní doklad (může mít víc stránek).',
  'Vytěž z něj údaje. Nic si nevymýšlej: co na dokladu není nebo nejde přečíst, vrať jako prázdný text nebo null.',
  'Všechny částky jsou včetně DPH (DPH se nerozlišuje). Čísla piš jako čísla s desetinnou tečkou.',
  'druh: "hotovost" = paragon, účtenka nebo pokladní doklad zaplacený na místě HOTOVĚ;',
  '"karta" = paragon, účtenka nebo doklad zaplacený PLATEBNÍ KARTOU (na dokladu je např. „platba kartou“, „karta“, VISA, Mastercard, Maestro, maskované číslo karty ****1234, výpis z terminálu, Apple/Google Pay, online platba kartou);',
  'když z paragonu nejde poznat, jak se platilo, zvol "hotovost";',
  'Výběr hotovosti z bankomatu (ATM, „výběr hotovosti“, „cash withdrawal“, potvrzení z bankomatu) je VŽDY "hotovost" s uhrada hotove a vyber_hotovosti = true, i když se vybíralo kartou; jinak vyber_hotovosti = false.',
  '"faktura" = faktura nebo zálohová faktura k úhradě převodem; "predpis" = platební předpis, výzva k platbě, rozpis záloh, platební kalendář;',
  '"jine" = cokoli jiného (dobropis, výpis, potvrzení, smlouva bez platby).',
  'datum = datum vystavení / uskutečnění plnění, splatnost = datum splatnosti, obojí ve formátu RRRR-MM-DD.',
  'Datum ber jen z údaje, který je jako datum označený (Datum, Datum vystavení, Vystaveno, D.Z.P., DUZP, Datum prodeje) nebo stojí u času nákupu.',
  'NIKDY ho nečti z čísla dokladu, účtenky, pokladny, transakce ani jiného kódu: např. „Doklad: 26.12.02/01 02/00000031“ je číslo dokladu, ne datum.',
  'Na paragonu čerpací stanice bývá skutečné datum u D.Z.P. nebo u času. Když se nabízí víc dat, platí datum prodeje / D.Z.P. Doklad nemůže mít datum v budoucnu.',
  'dodavatel = název prodejce / vystavitele, ico = jeho IČO (8 číslic), cislo = číslo dokladu, vs = variabilní symbol.',
  'dodavatel_adresa = sídlo dodavatele, jak je na dokladu; dodavatel_dic = DIČ dodavatele (např. CZ12345678), jen když je uvedené.',
  'odberatel = název odběratele (kupující, objednatel, pro koho je doklad vystavený, u smlouvy druhá smluvní strana), odberatel_ico = jeho IČO,',
  'odberatel_adresa = jeho sídlo, jak je na dokladu. Když odběratel na dokladu není, nech prázdné. Nezaměňuj dodavatele a odběratele.',
  'duzp = datum uskutečnění zdanitelného plnění (DUZP), jen když je uvedené, RRRR-MM-DD.',
  POKYN_DOSLO,
  'smlouva = true, když je dokument smlouva, dodatek ke smlouvě nebo objednávka potvrzená oběma stranami.',
  'podpis = jen u smlouvy: ano = podepsaná oběma stranami (i elektronicky), ne = chybí podpis některé strany; u ostatních neuvedeno.',
  'popis = stručně česky, co bylo koupeno (max 10 slov). castka = celková částka k úhradě vč. DPH. mena = ISO kód měny (Kč = CZK, € = EUR).',
  'Když je na dokladu řádek Zaokrouhlení, castka = částka po zaokrouhlení (skutečně zaplacená, např. 853,05 a zaokrouhlení −0,05 → 853).',
  'uhrada: hotove / kartou / prevodem / neuvedeno.',
  'polozky = jednotlivé řádky dokladu (nejvýš 40); cena = cena řádku celkem vč. DPH (sloupec „Celkem s DPH“). Když doklad u řádků uvádí jen ceny bez DPH,',
  'opiš je tak, jak jsou, nic nepřepočítávej, a nastav polozky_bez_dph = true; jinak polozky_bez_dph = false. sazba_dph = sazba DPH řádku v % (21, 12, 0), jen když je uvedená.',
  'Škola neeviduje DPH: chybějící nebo neúplný rozpis DPH, sazba, DUZP ani DIČ nejsou problém a do pole problem je nepiš.',
  'citelnost: dobra = vše jasně čitelné; zhorsena = některé údaje se čtou špatně; spatna = hlavní údaje (částka, datum, dodavatel) nejdou spolehlivě přečíst.',
  'jistota = 0–100, jak moc si jsi jistý správností castka, datum a druh.',
  'problem = krátce česky, co je na dokladu nejasné nebo podezřelé (jinak prázdné).',
  'pocet_dokladu = kolik SAMOSTATNÝCH dokladů je v souboru (např. dvě účtenky vedle sebe na jedné fotce = 2; víc stránek téže faktury = 1).',
  'Když je dokladů víc, vytěž jen ten největší / nejčitelnější a do problem napiš, že je na fotce víc dokladů.',
  'stranky = pro každou stránku souboru v pořadí: horni_okraj = kde je horní okraj textu dokladu na stránce, jak je teď uložená',
  '(nahore = je správně, vpravo = text je otočený o 90° doprava, dole = vzhůru nohama, vlevo = otočený o 90° doleva);',
  'ramecek = [ymin, xmin, ymax, xmax] v rozsahu 0–1000 = ohraničení samotného papíru dokladu na stránce, jak je teď uložená (bez stolu a pozadí).',
].join('\n');

const AI_SCHEMA = {
  type: 'OBJECT',
  properties: {
    druh: { type: 'STRING', enum: ['hotovost', 'karta', 'faktura', 'predpis', 'jine'] },
    datum: { type: 'STRING' }, splatnost: { type: 'STRING' }, dodavatel: { type: 'STRING' }, ico: { type: 'STRING' },
    dodavatel_adresa: { type: 'STRING' }, dodavatel_dic: { type: 'STRING' },
    odberatel: { type: 'STRING' }, odberatel_ico: { type: 'STRING' }, odberatel_adresa: { type: 'STRING' },
    duzp: { type: 'STRING' }, datum_prijeti: { type: 'STRING' }, polozky_bez_dph: { type: 'BOOLEAN' }, smlouva: { type: 'BOOLEAN' }, vyber_hotovosti: { type: 'BOOLEAN' },
    podpis: { type: 'STRING', enum: ['ano', 'ne', 'neuvedeno'] },
    cislo: { type: 'STRING' }, vs: { type: 'STRING' }, popis: { type: 'STRING' },
    castka: { type: 'NUMBER', nullable: true }, mena: { type: 'STRING' },
    uhrada: { type: 'STRING', enum: ['hotove', 'kartou', 'prevodem', 'neuvedeno'] },
    polozky: { type: 'ARRAY', items: { type: 'OBJECT', properties: {
      popis: { type: 'STRING' }, mnozstvi: { type: 'NUMBER', nullable: true }, cena: { type: 'NUMBER', nullable: true }, sazba_dph: { type: 'NUMBER', nullable: true } }, required: ['popis'] } },
    citelnost: { type: 'STRING', enum: ['dobra', 'zhorsena', 'spatna'] },
    jistota: { type: 'INTEGER' },
    problem: { type: 'STRING' },
    pocet_dokladu: { type: 'INTEGER' },
    stranky: { type: 'ARRAY', items: { type: 'OBJECT', properties: {
      horni_okraj: { type: 'STRING', enum: ['nahore', 'vpravo', 'dole', 'vlevo'] },
      ramecek: { type: 'ARRAY', items: { type: 'INTEGER' } } }, required: ['horni_okraj', 'ramecek'] } },
  },
  required: ['druh', 'datum', 'dodavatel', 'castka', 'citelnost', 'jistota', 'stranky'],
  propertyOrdering: ['vyber_hotovosti', 'druh', 'smlouva', 'datum', 'splatnost', 'duzp', 'datum_prijeti', 'dodavatel', 'ico', 'dodavatel_adresa', 'dodavatel_dic',
    'odberatel', 'odberatel_ico', 'odberatel_adresa', 'cislo', 'vs', 'popis', 'castka', 'mena', 'uhrada', 'podpis',
    'polozky_bez_dph', 'polozky', 'citelnost', 'jistota', 'problem', 'pocet_dokladu', 'stranky'],
};

function aktualniModel_() {
  const m = prop_('GEMINI_MODEL', true);
  return m && /lite/.test(m) ? m : AI_MODEL_VYCHOZI;   // starší uložený „Flash“ má jen 20 dotazů denně
}

function rozpoznejDoklad_(vstup, klic, znovu, pokyn, schema) {
  const model = aktualniModel_();
  const generace = /gemini-2\./.test(model)
    ? { thinkingConfig: { thinkingBudget: 0 } } : {};   // novější modely si přemýšlení řídí samy
  const telo = {
    contents: [{ parts: [
      { inline_data: { mime_type: vstup.typ, data: Utilities.base64Encode(vstup.bajty) } },
      { text: pokyn || AI_POKYN },
    ] }],
    generationConfig: Object.assign({ temperature: 0, responseMimeType: 'application/json', responseSchema: schema || AI_SCHEMA }, generace),
  };
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(telo),
    headers: { 'x-goog-api-key': klic }, muteHttpExceptions: true,
  });
  const kod = r.getResponseCode();
  const text = r.getContentText();
  if (kod === 429 && !znovu && /per ?day|PerDay|daily/i.test(text)) {
    // Denní limit tohoto modelu vyčerpán → jiný Flash-Lite (každý model má vlastní limit)
    const novy = nejlepsiModel_(klic, model);
    if (novy && novy !== model) {
      PropertiesService.getScriptProperties().setProperty('GEMINI_MODEL', novy);
      return rozpoznejDoklad_(vstup, klic, true, pokyn, schema);
    }
  }
  if (kod === 429 || kod === 503) {
    const e = new Error(kod === 429 ? 'Vyčerpán limit bezplatné úrovně Gemini, pokračuje se později' : 'Gemini je přetížené, pokračuje se později');
    e.limit = true; throw e;
  }
  if (kod !== 200) {
    let zprava = text;
    try { zprava = JSON.parse(text).error.message; } catch (e) { /* text */ }
    // Model Google zrušil nebo ho nedává novým účtům → sám vybere nejnovější dostupný Flash a zkusí znovu
    if (!znovu && (kod === 404 || /no longer available|not found|not supported/i.test(zprava))) {
      const novy = nejlepsiModel_(klic, model);
      if (novy && novy !== model) {
        PropertiesService.getScriptProperties().setProperty('GEMINI_MODEL', novy);
        return rozpoznejDoklad_(vstup, klic, true, pokyn, schema);
      }
    }
    throw new Error('Gemini ' + kod + ': ' + String(zprava).slice(0, 120));
  }
  const j = JSON.parse(text);
  const kand = j.candidates && j.candidates[0];
  const vystup = kand && kand.content && kand.content.parts && kand.content.parts.map(p => p.text || '').join('');
  if (!vystup) throw new Error('Gemini nevrátilo výsledek (' + (kand && kand.finishReason || 'bez důvodu') + ')');
  return JSON.parse(vystup);
}

// ============================================================================
// KONTROLY – barevné upozornění (0 = v pořádku, 1 = oranžová, 2 = červená)
// ============================================================================
function kontrolaDokladu_(v, data, index, org) {
  const texty = [];
  let z = 0;
  const cervena = t => { texty.push(t); z = 2; };
  if (Number(v.pocet_dokladu) > 1) cervena('Na fotce je víc dokladů (' + Number(v.pocet_dokladu) + ') – vraťte odesílateli, ať pošle každý zvlášť');
  const oranzova = t => { texty.push(t); z = Math.max(z, 1); };

  if (v.citelnost === 'spatna') cervena('Špatně čitelné');
  if (typeof v.castka !== 'number') cervena('Chybí částka');
  const datum = datumZTextu_(v.datum);
  if (!datum) cervena('Chybí datum');
  if (v.citelnost === 'zhorsena') oranzova('Hůř čitelné');
  if (typeof v.jistota === 'number' && v.jistota < 70) oranzova('AI si není jistá (' + v.jistota + ' %)');
  if (datum) {
    const dny = (Date.now() - datum.getTime()) / 864e5;
    if (dny < -2) oranzova('Datum v budoucnu');
    else if (dny > 365) oranzova('Doklad starší než rok');
  }
  if (menaKod_(v.mena) !== 'CZK') oranzova('Cizí měna (' + v.mena + ')');
  const ceny = (v.polozky || []).map(p => p && p.cena).filter(c => typeof c === 'number');
  if (typeof v.castka === 'number' && ceny.length >= 2) {
    const soucet = ceny.reduce((a, b) => a + b, 0);
    if (!polozkySedi_(soucet, v.castka, v.polozky_bez_dph === true, ceny.length)) oranzova('Součet položek (' + soucet.toFixed(2) + ') nesedí na celkovou částku');
  }
  if (v.druh === 'jine' && v.smlouva !== true) oranzova('Nezařazený druh dokladu');
  kontrolaNalezitosti_(v, org, cervena, oranzova);
  if (!naMiste_(v.druh) && v.splatnost) {
    const s = datumZTextu_(v.splatnost);
    if (s && s.getTime() < Date.now() - 864e5) oranzova('Po splatnosti');
  }
  const dup = najdiDuplicitu_(v, data, index);
  let duplicita = '';
  if (dup && dup.jista) { duplicita = dup.doklad; oranzova('Duplicita – stejný doklad už je jako ' + dup.doklad + ', vyřazeno do složky Duplicity'); }
  else if (dup) oranzova('Možná duplicita s ' + dup.doklad);
  if (v.problem) texty.push('AI: ' + String(v.problem).slice(0, 120));
  return { texty, zavaznost: z, duplicita };
}

/**
 * Součet položek proti částce vč. DPH (tolerance 1 Kč + haléře za řádky). LM neeviduje DPH, proto nevadí ani položky v cenách bez DPH:
 * sedí na částku bez 21 či 12 %; když doklad uvádí jen ceny bez DPH (bezDph), stačí součet mezi částkou bez 21 % a celou částkou (různé sazby).
 */
function polozkySedi_(soucet, castka, bezDph, radku) {
  const tol = 1.005 + 0.01 * (radku || 0);
  if ([castka, castka / 1.21, castka / 1.12].some(c => Math.abs(soucet - c) <= tol)) return true;
  return !!bezDph && castka > 0 && soucet >= castka / 1.21 - tol && soucet <= castka + tol;
}

/** Položky uvedené v cenách bez DPH přepočte na ceny vč. DPH – jen když pak součet sedí na celkovou částku. */
function cenySDph_(v) {
  const pol = (v.polozky || []).filter(p => p && typeof p.cena === 'number');
  if (typeof v.castka !== 'number' || !pol.length) return;
  const sedi = koef => Math.abs(pol.reduce((a, p) => a + p.cena * koef(p), 0) - v.castka) <= 1.005 + 0.01 * pol.length;
  if (sedi(() => 1)) return;
  const podleSazby = p => 1 + (typeof p.sazba_dph === 'number' && p.sazba_dph > 0 && p.sazba_dph < 30 ? p.sazba_dph : 0) / 100;
  const koef = [podleSazby, () => 1.21, () => 1.12].find(sedi);
  if (!koef) return;
  pol.forEach(p => { p.cena = Math.round(p.cena * koef(p) * 100) / 100; });
  v.polozky_bez_dph = false;
}

// ============================================================================
// NÁLEŽITOSTI DOKLADU (faktura, předpis, smlouva; hotovost a karta nad 10 000 Kč)
// Odběratel se porovnává s organizací odesílatele (LM ADMIN → odesílatel → Více… → Organizace).
// Jiné IČO odběratele = červená (doklad je na jinou organizaci), ostatní nedostatky oranžově.
// ============================================================================
function kontrolaNalezitosti_(v, org, cervena, oranzova) {
  const smlouva = v.smlouva === true;
  const plny = smlouva || v.druh === 'faktura' || v.druh === 'predpis';
  let odbIco = icoZTextu_(v.odberatel_ico);
  if (odbIco && odbIco === icoZTextu_(v.ico)) odbIco = '';   // AI zaměnila dodavatele za odběratele
  const vysoka = typeof v.castka === 'number' && v.castka > 10000 && menaKod_(v.mena) === 'CZK';

  if (org && org.ico && (plny || vysoka || odbIco)) {
    const kdo = org.nazev || 'organizace';
    if (!odbIco) oranzova('Chybí IČO odběratele (má být ' + org.ico + ' ' + kdo + ')');
    else if (odbIco !== org.ico) cervena('Doklad je vystavený na jiné IČO odběratele (' + odbIco + '), ' + kdo + ' má IČO ' + org.ico);
    if (!String(v.odberatel || '').trim()) oranzova('Chybí název odběratele');
    else if (org.nazev && !podobnyNazev_(v.odberatel, org.nazev)) oranzova('Název odběratele „' + String(v.odberatel).slice(0, 80) + '“ se liší od „' + org.nazev + '“');
    if (!String(v.odberatel_adresa || '').trim()) oranzova('Chybí adresa odběratele');
    else if (org.adresa && !podobnaAdresa_(v.odberatel_adresa, org.adresa)) oranzova('Adresa odběratele „' + String(v.odberatel_adresa).slice(0, 80) + '“ nesedí na „' + org.adresa + '“');
  }
  if (!plny) return;

  // Dodavatel (§ 11 zákona o účetnictví)
  const icoD = icoZTextu_(v.ico);
  if (!icoD) oranzova('Chybí IČO dodavatele');
  else if (!icoPlatne_(icoD)) oranzova('IČO dodavatele ' + icoD + ' je neplatné');
  if (!String(v.dodavatel_adresa || '').trim()) oranzova('Chybí sídlo dodavatele');
  if (smlouva) {
    if (v.podpis === 'ne') oranzova('Smlouva není podepsaná oběma stranami');
    return;
  }
  if (!String(v.cislo || '').trim()) oranzova('Chybí číslo dokladu');
  if (!String(v.popis || '').trim() && !(v.polozky || []).length) oranzova('Chybí předmět plnění (co se dodává)');
  // DPH (sazba, výše, DUZP) se nekontroluje – školy DPH neevidují
}

/** Organizace (škola) odesílatele podle jména, nebo null. */
function organizaceOdesilatele_(ss, jmeno) {
  const sh = ss.getSheetByName(LIST_ODESILATELE);
  if (!sh || sh.getLastRow() < 2 || sh.getMaxColumns() < OD.ORG_DIC) return null;
  const hledam = String(jmeno || '').trim();
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, OD.ORG_DIC).getValues().find(x => String(x[OD.JMENO - 1]).trim() === hledam);
  if (!r || !r[OD.ORG_ICO - 1]) return null;
  return { ico: icoZTextu_(r[OD.ORG_ICO - 1]), nazev: String(r[OD.ORG_NAZEV - 1]).trim(), adresa: String(r[OD.ORG_ADRESA - 1]).trim() };
}

function icoZTextu_(t) {
  const c = String(t == null ? '' : t).replace(/\D/g, '');
  if (!c) return '';
  return c.length < 8 ? ('00000000' + c).slice(-8) : c.slice(0, 10);
}

const ZKRATKY_NAZVU = /\b(prispevkova organizace|p ?o|zakladni skola|zs|materska skola|ms|stredni skola|ss|skola|a ?s|s ?r ?o|spol|z ?s|o ?p ?s|z ?u|v ?o ?s|k ?s|obec|mesto|statutarni)\b/g;
function bezDiakritiky_(t) {
  return String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}
/** Název na dokladu odpovídá organizaci: všechna podstatná slova kratšího názvu jsou v delším (zkratky ZŠ, p. o. atd. se nepočítají). */
function podobnyNazev_(a, b) {
  const slova = t => bezDiakritiky_(t).replace(ZKRATKY_NAZVU, ' ').split(' ').filter(w => w.length >= 3);
  const x = slova(a), y = slova(b);
  if (!x.length || !y.length) return true;
  const [kratsi, delsi] = x.length <= y.length ? [x, y] : [y, x];
  const mnozina = new Set(delsi);
  const shoda = kratsi.filter(w => mnozina.has(w) || delsi.some(d => d.indexOf(w) === 0 || w.indexOf(d) === 0)).length;
  return shoda / kratsi.length >= 0.75;
}
/** Adresa odpovídá: stejné PSČ (když je na obou) a stejné číslo popisné / orientační. */
function podobnaAdresa_(a, b) {
  const psc = t => { const m = /\b(\d{3}) ?(\d{2})\b/.exec(String(t)); return m ? m[1] + m[2] : ''; };
  const pa = psc(a), pb = psc(b);
  if (pa && pb && pa !== pb) return false;
  const cisla = t => (String(t).replace(/\b\d{3} ?\d{2}\b/g, ' ').match(/\d+/g) || []);
  const ca = cisla(a), cb = cisla(b);
  if (ca.length && cb.length && !ca.some(c => cb.indexOf(c) >= 0)) return false;
  return true;
}

function najdiDuplicitu_(v, data, index) {
  const a = udajeProDuplicitu_({ castka: v.castka, datum: datumZTextu_(v.datum), ico: v.ico, dodavatel: v.dodavatel, cislo: v.cislo, otisk: v.otisk });
  let mozna = null;
  for (let i = 0; i < data.length; i++) {
    if (i === index) continue;
    const r = data[i];
    if (String(r[DK.STAV - 1]) !== 'Hotovo' || r[DK.KONTROLA - 1] === 'Vráceno') continue;   // vrácený doklad pošle odesílatel znovu
    const vysledek = porovnejDoklady_(a, udajeZRadku_(r));
    if (vysledek === 'jista') return { doklad: String(r[DK.DOKLAD - 1]), jista: true };
    if (vysledek === 'mozna' && !mozna) mozna = { doklad: String(r[DK.DOKLAD - 1]), jista: false };
  }
  return mozna;
}

function udajeZRadku_(r) {
  return udajeProDuplicitu_({ castka: r[DK.CASTKA - 1], datum: r[DK.DATUM - 1] instanceof Date ? r[DK.DATUM - 1] : null,
    ico: r[DK.ICO - 1], dodavatel: r[DK.DODAVATEL - 1], cislo: r[DK.CISLO - 1], otisk: r[DK.OTISK - 1] });
}

/** Normalizované údaje: bez diakritiky, mezer, právních forem a úvodních nul – drobné rozdíly ve čtení AI nevadí. */
function udajeProDuplicitu_(u) {
  const bez = t => String(t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  const dod = bez(u.dodavatel).replace(/\b(s\s*\.?\s*r\s*\.?\s*o|spol|a\s*\.?\s*s|v\s*\.?\s*o\s*\.?\s*s|k\s*\.?\s*s|z\s*\.?\s*s|o\s*\.?\s*p\s*\.?\s*s|se|cz|czech republic|ceska republika)\b\.?/g, ' ')
    .replace(/[^a-z0-9]/g, '');
  const cislo = bez(u.cislo).replace(/[^a-z0-9]/g, '');
  return {
    castka: typeof u.castka === 'number' ? Math.round(u.castka * 100) / 100 : null,
    den: u.datum instanceof Date ? Math.floor((u.datum.getTime() + 43200000) / 864e5) : null,
    ico: String(u.ico || '').replace(/\D/g, '').replace(/^0+/, ''),
    dod,
    cislo,
    cisliceCisla: cislo.replace(/\D/g, '').replace(/^0+/, ''),
    slova: bez(u.dodavatel).split(/[^a-z0-9]+/).filter(w => w.length >= 3 && !OBECNA_SLOVA.has(w)),
    otisk: String(u.otisk || ''),
  };
}

/** 'jista' = stejný doklad (vyřadí se), 'mozna' = podezřelý (jen se označí), null = různé doklady. */
// Obecná slova v názvu dodavatele, podle kterých se doklady nespojují
const OBECNA_SLOVA = new Set(['cerpaci', 'stanice', 'obchod', 'prodejna', 'spol', 'sro', 'czech', 'republic', 'republika', 'ceska',
  'group', 'shop', 'market', 'trade', 'service', 'servis', 'centrum', 'the', 'and', 'pro']);
function porovnejDoklady_(a, b) {
  if (a.otisk && a.otisk === b.otisk) return 'jista';                       // úplně stejný soubor
  if (a.castka === null || b.castka === null || Math.abs(a.castka - b.castka) > 0.01) return null;
  const dodavatel = shodaDodavatele_(a, b);
  // Číslo: stejné, stejné číslice, nebo jedno obsahuje číslice druhého (AI někdy přidá k číslu datum či pokladnu)
  const kratsi = a.cisliceCisla.length <= b.cisliceCisla.length ? a.cisliceCisla : b.cisliceCisla;
  const delsi = kratsi === a.cisliceCisla ? b.cisliceCisla : a.cisliceCisla;
  const cislo = (a.cislo && a.cislo === b.cislo) || (a.cisliceCisla.length >= 3 && a.cisliceCisla === b.cisliceCisla) ||
    (kratsi.length >= 5 && delsi.indexOf(kratsi) >= 0);
  const dlouheCislo = cislo && kratsi.length >= 5;                            // krátká čísla (1, 025…) mívá víc dodavatelů
  const jinaCisla = a.cislo && b.cislo && !cislo;
  const rozdil = a.den !== null && b.den !== null ? Math.abs(a.den - b.den) : null;
  const den = rozdil !== null && rozdil <= 1;
  const blizko = rozdil !== null && rozdil <= 7;
  const divneDatum = rozdil === null || rozdil > 400;                         // chybí nebo nejspíš špatně přečtený rok
  // Jiný dodavatel = jiný doklad, i když částka a den souhlasí. Jen stejné dlouhé číslo ve stejný den se označí k ověření (špatně přečtený název).
  if (dodavatel === 'jiny') return dlouheCislo && den ? 'mozna' : null;
  if (dodavatel === 'neznamy') {                                              // u některého dokladu dodavatel chybí
    if (dlouheCislo && den) return 'jista';
    return cislo || (den && a.castka >= 100) ? 'mozna' : null;
  }
  if (cislo) return 'jista';                                                  // stejný dodavatel, částka i číslo
  if (dodavatel === 'stejny' && den && !jinaCisla) return 'jista';            // stejný dodavatel, den, částka; číslo chybí
  if (den || blizko || divneDatum) return 'mozna';                            // jinak přečtené číslo nebo datum
  return null;
}

/** Dodavatel dvou dokladů: 'stejny' (IČO nebo název), 'podobny' (společné výrazné slovo: Tank ONO × ČS ONO OSTROV), 'jiny', 'neznamy' (někde chybí). */
function shodaDodavatele_(a, b) {
  if (a.ico && a.ico === b.ico) return 'stejny';
  const platne = u => u.ico && icoPlatne_(icoZTextu_(u.ico));                 // špatně přečtené IČO nerozhoduje
  if (platne(a) && platne(b)) return 'jiny';
  if (!a.dod || !b.dod) return 'neznamy';
  const [kratsi, delsi] = a.dod.length <= b.dod.length ? [a.dod, b.dod] : [b.dod, a.dod];
  if (kratsi === delsi || (kratsi.length >= 5 && delsi.indexOf(kratsi) >= 0)) return 'stejny';
  if ((kratsi.length >= 3 && delsi.indexOf(kratsi) >= 0) || a.slova.some(w => b.slova.indexOf(w) >= 0)) return 'podobny';
  return 'jiny';
}

/** MD5 otisk původního souboru z Disku (bez stahování). */
function otiskSouboru_(id) {
  try {
    const odp = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=md5Checksum&supportsAllDrives=true',
      { muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
    return odp.getResponseCode() === 200 ? String(JSON.parse(odp.getContentText()).md5Checksum || '') : '';
  } catch (e) { return ''; }
}

/** Projde všechny zpracované doklady a vyřadí pozdější kopie (i těch zpracovaných dřív, než kontrola existovala). */
/** Spustí kontrolu duplicit a výsledek (nebo chybu) uloží, aby byl vidět v přehledu účetní. */
function kontrolaDuplicit_(ss) {
  const cas = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd. M. H:mm');
  try {
    const n = proveritDuplicity_(ss);
    PropertiesService.getScriptProperties().setProperty('DUPLICITY_STAV', cas + ' OK' + (n ? ', vyřazeno ' + n : ''));
  } catch (e) {
    PropertiesService.getScriptProperties().setProperty('DUPLICITY_STAV', cas + ' CHYBA: ' + String(e && e.message || e).slice(0, 200));
  }
}

function proveritDuplicity_(ss) {
  const dk = pripravListDoklady_(ss);
  if (dk.getLastRow() < 2) return 0;
  const rozsah = dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length);
  const data = rozsah.getValues();
  const zmenene = new Set();
  let vyrazeno = 0;
  data.forEach((r, i) => {
    if (r[DK.OTISK - 1] || !r[DK.DOKLAD - 1] || ['Hotovo', 'Duplicita'].indexOf(String(r[DK.STAV - 1])) < 0) return;
    const id = idZOdkazu_(r[DK.ORIGINAL - 1]);
    if (id) { r[DK.OTISK - 1] = otiskSouboru_(id); if (r[DK.OTISK - 1]) zmenene.add(i); }
  });
  const udaje = data.map(udajeZRadku_);
  let cil = null;
  data.forEach((r, j) => {
    if (String(r[DK.STAV - 1]) !== 'Hotovo' || r[DK.NENI_DUP - 1] || r[DK.ZAUCTOVANO - 1] || r[DK.KONTROLA - 1] === 'Vráceno') return;
    let mozna = '';
    for (let i = 0; i < j; i++) {
      if (String(data[i][DK.STAV - 1]) !== 'Hotovo' || data[i][DK.KONTROLA - 1] === 'Vráceno') continue;
      const v = porovnejDoklady_(udaje[j], udaje[i]);
      const puvodni = String(data[i][DK.DOKLAD - 1]);
      if (v === 'jista') {
        const texty = String(r[DK.UPOZORNENI - 1] || '').split('; ').filter(t => t && t.indexOf('Možná duplicita') !== 0);
        texty.push('Duplicita – stejný doklad už je jako ' + puvodni + ', vyřazeno do složky Duplicity');
        r[DK.UPOZORNENI - 1] = texty.join('; ');
        r[DK.STAV - 1] = 'Duplicita';
        r[DK.ZAVAZNOST - 1] = Math.max(1, Number(r[DK.ZAVAZNOST - 1]) || 0);
        try {
          cil = cil || slozkaDuplicit_();
          [r[DK.SOUBOR - 1], r[DK.ORIGINAL - 1]].map(idZOdkazu_).filter((x, k, a) => x && a.indexOf(x) === k)
            .forEach(x => DriveApp.getFileById(x).moveTo(cil));
        } catch (e) { /* doklad je vyřazen i tak */ }
        vyrazeno++; zmenene.add(j); mozna = '';
        return;
      }
      if (v === 'mozna' && !mozna) mozna = puvodni;
    }
    if (mozna && String(r[DK.UPOZORNENI - 1] || '').indexOf('uplicit') < 0) {
      r[DK.UPOZORNENI - 1] = [r[DK.UPOZORNENI - 1], 'Možná duplicita s ' + mozna].filter(Boolean).join('; ');
      r[DK.ZAVAZNOST - 1] = Math.max(1, Number(r[DK.ZAVAZNOST - 1]) || 0);
      zmenene.add(j);
    }
  });
  // Zapisovat jen změněné řádky (souběžně může běžet zpracování jiných dokladů)
  zmenene.forEach(i => dk.getRange(i + 2, 1, 1, DK_HLAVICKA.length).setValues([data[i]]));
  if (vyrazeno) mesiceZastarale_();
  return vyrazeno;
}

// ============================================================================
// UPRAVENÁ KOPIE – oříznutí a otočení (pdf-lib; originální obraz zůstává beze ztráty kvality)
// ============================================================================
const OTOCENI = { nahore: 0, vpravo: 270, dole: 180, vlevo: 90 };   // /Rotate po směru hodinových ručiček

/** Vrátí bajty upraveného PDF, nebo null, když není co upravovat. */
async function upravenePdf_(vstup, stranky) {
  const PDFLib = pdfLib_();
  const pdf = await PDFLib.PDFDocument.create();
  let zmena = false;
  const uprav = (strana, info, w, h, x0, y0) => {
    if (!info) return;
    const rot = OTOCENI[info.horni_okraj] || 0;
    const b = info.ramecek;
    if (Array.isArray(b) && b.length === 4 && b.every(n => typeof n === 'number')) {
      const [ymin, xmin, ymax, xmax] = b.map(n => Math.min(1000, Math.max(0, n)));
      const plocha = (ymax - ymin) * (xmax - xmin) / 1e6;
      if (ymax > ymin && xmax > xmin && plocha > 0.05 && plocha < 0.85) {
        const okraj = 0.02;
        const left = Math.max(0, xmin / 1000 - okraj) * w, right = Math.min(1, xmax / 1000 + okraj) * w;
        const top = Math.max(0, ymin / 1000 - okraj) * h, bottom = Math.min(1, ymax / 1000 + okraj) * h;
        strana.setMediaBox(x0 + left, y0 + h - bottom, right - left, bottom - top);
        strana.setCropBox(x0 + left, y0 + h - bottom, right - left, bottom - top);
        zmena = true;
      }
    }
    if (rot) { strana.setRotation(PDFLib.degrees(rot)); zmena = true; }
  };

  if (vstup.typ === 'application/pdf') {
    const zdroj = await PDFLib.PDFDocument.load(new Uint8Array(vstup.bajty), { ignoreEncryption: true });
    const kopie = await pdf.copyPages(zdroj, zdroj.getPageIndices());
    kopie.forEach((s, i) => {
      pdf.addPage(s);
      if (s.getRotation().angle % 360 !== 0) return;   // stránky s vlastním otočením nechat být
      const mb = s.getMediaBox();
      uprav(s, stranky[i], mb.width, mb.height, mb.x, mb.y);
    });
  } else {
    const img = await pdf.embedJpg(new Uint8Array(vstup.bajty));
    const s = vlozObrazek_(pdf, img, exifOtoceni_(vstup.bajty), 595);
    const mb = s.getMediaBox();
    if (exifOtoceni_(vstup.bajty) !== 1) zmena = true;   // už samotné narovnání podle EXIF je úprava
    uprav(s, stranky[0], mb.width, mb.height, 0, 0);
  }
  if (!zmena) return null;
  return Array.from(await pdf.save()).map(b => b > 127 ? b - 256 : b);
}

// ============================================================================
// MĚSÍČNÍ SOUČTY (list Měsíce, přepočítá se po každém zpracování a kontrole)
// ============================================================================
/** List Měsíce se po úpravě z aplikace přepočítá až při běhu zpracování (každých 15 min) – ukládání je tak rychlé. Aplikace počítá součty sama. */
function mesiceZastarale_() { PropertiesService.getScriptProperties().setProperty('MESICE_ZASTARALE', '1'); }

function prepocitejMesice_(ss) {
  PropertiesService.getScriptProperties().deleteProperty('MESICE_ZASTARALE');
  const souhrn = mesicniSouhrn_(ss);
  let sh = ss.getSheetByName(LIST_MESICE);
  if (!sh) sh = ss.insertSheet(LIST_MESICE);
  sh.clear();
  const h1 = ['Měsíc', 'Dokladů', 'Hotovost', 'Platby kartou', 'Faktury', 'Předpisy', 'Jiné', 'Celkem vč. DPH', 'Ke schválení', 'Problémových'];
  const r1 = souhrn.mesice.map(m => [m.mesic, m.pocet, m.hotovost, m.karta, m.faktura, m.predpis, m.jine, m.celkem, m.kKontrole, m.problemu]);
  sh.getRange(1, 1, 1, h1.length).setValues([h1]).setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
  if (r1.length) sh.getRange(2, 1, r1.length, h1.length).setValues(r1);
  const start = r1.length + 4;
  const h2 = ['Měsíc', 'Odesílatel', 'Dokladů', 'Celkem vč. DPH', 'Hotovost', 'Platby kartou', 'Schváleno k proplacení', 'Oznámeno'];
  const r2 = souhrn.odesilatele.map(o => [o.mesic, o.kdo, o.pocet, o.celkem, o.hotovost, o.karta, o.zkontrolovano, o.oznameno]);
  sh.getRange(start - 1, 1).setValue('Podle odesílatelů').setFontWeight('bold');
  sh.getRange(start, 1, 1, h2.length).setValues([h2]).setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
  if (r2.length) sh.getRange(start + 1, 1, r2.length, h2.length).setValues(r2);
  sh.getRange('C2:H' + Math.max(2, r1.length + 1)).setNumberFormat('#,##0.00 "Kč"');
  if (r2.length) sh.getRange(start + 1, 4, r2.length, 5).setNumberFormat('#,##0.00 "Kč"');
  sh.setFrozenRows(1);
}

/** Součty podle měsíce dokladu (bez data podle přijetí). Jen CZK. */
function mesicniSouhrn_(ss) {
  const dk = pripravListDoklady_(ss);
  const tz = Session.getScriptTimeZone();
  const mesice = {}, odes = {};
  if (dk && dk.getLastRow() > 1) {
    dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length).getValues().forEach(r => {
      if (!r[DK.DOKLAD - 1] || r[DK.STAV - 1] === 'Duplicita' || r[DK.KONTROLA - 1] === 'Vráceno') return;   // vyřazené duplicity a vrácené doklady se nepočítají
      const d = r[DK.DUZP - 1] instanceof Date ? r[DK.DUZP - 1] : r[DK.DATUM - 1] instanceof Date ? r[DK.DATUM - 1] : (r[DK.PRIJATO - 1] instanceof Date ? r[DK.PRIJATO - 1] : null);
      if (!d) return;
      const mesic = Utilities.formatDate(d, tz, 'yyyy-MM');
      const castka = typeof r[DK.CASTKA - 1] === 'number' && menaKod_(r[DK.MENA - 1]) === 'CZK' ? r[DK.CASTKA - 1] : 0;
      const druh = klicDruhu_(r[DK.DRUH - 1]);
      const m = mesice[mesic] = mesice[mesic] || { mesic, pocet: 0, hotovost: 0, karta: 0, faktura: 0, predpis: 0, jine: 0, celkem: 0, kKontrole: 0, problemu: 0 };
      m.pocet++; m.celkem += castka;
      if (druh) m[druh] += castka;
      if (druh && !naMiste_(druh) && !r[DK.KONTROLA - 1] && r[DK.STAV - 1] === 'Hotovo') m.kKontrole++;   // ke schválení
      if (Number(r[DK.ZAVAZNOST - 1]) >= 1) m.problemu++;
      const k = mesic + '|' + r[DK.KDO - 1];
      const o = odes[k] = odes[k] || { mesic, kdo: String(r[DK.KDO - 1]), pocet: 0, celkem: 0, hotovost: 0, karta: 0, zkontrolovano: 0, oznameno: 0 };
      o.pocet++; o.celkem += castka;
      if (naMiste_(druh)) o[druh] += castka;
      else {
        if (r[DK.KONTROLA - 1] === 'Zkontrolováno') o.zkontrolovano += castka;   // schváleno k proplacení
        if (r[DK.OZNAMENO - 1] && r[DK.KONTROLA - 1] === 'Zkontrolováno') o.oznameno += castka;
      }
    });
  }
  const zaokr = o => { Object.keys(o).forEach(k => { if (typeof o[k] === 'number') o[k] = Math.round(o[k] * 100) / 100; }); return o; };
  return {
    mesice: Object.values(mesice).sort((a, b) => b.mesic.localeCompare(a.mesic)).map(zaokr),
    odesilatele: Object.values(odes).sort((a, b) => b.mesic.localeCompare(a.mesic) || a.kdo.localeCompare(b.kdo, 'cs')).map(zaokr),
  };
}

// ============================================================================
// POŘADOVÁ ČÍSLA DOKLADŮ (H001 hotovost, K001 karta, F001 faktury a předpisy)
// ============================================================================
/**
 * Přidělí pořadová čísla zpracovaným dokladům, které ho ještě nemají (i dříve došlým).
 * Řada = účetní jednotka (odesílatel) + rok doručení + písmeno druhu, začíná 001, čísla jdou podle data doručení.
 * Dokud u jednotky čeká starší doklad na zpracování, novější se nečíslují (aby pořadí sedělo s doručením).
 * Přidělené číslo se nemění. Po ruční změně druhu dostane doklad další číslo v nové řadě (Jiné číslo nemá).
 * Duplicity a vrácené doklady číslo nedostanou.
 */
function ocislujDoklady_(ss) {
  const zamek = LockService.getDocumentLock();
  if (!zamek.tryLock(10 * 1000)) return 0;   // čísluje jiný běh
  try {
    const dk = pripravListDoklady_(ss);
    if (dk.getLastRow() < 2) return 0;
    const n = dk.getLastRow() - 1;
    const data = dk.getRange(2, 1, n, DK_HLAVICKA.length).getValues();
    const tz = Session.getScriptTimeZone();
    const cas = r => r[DK.PRIJATO - 1] instanceof Date ? r[DK.PRIJATO - 1].getTime() : 0;
    const rada = (r, pismeno) => String(r[DK.KDO - 1]) + '|' + (cas(r) ? Utilities.formatDate(r[DK.PRIJATO - 1], tz, 'yyyy') : '') + '|' + pismeno;
    const max = {};
    data.forEach(r => {
      const m = /^([A-Z])(\d+)$/.exec(String(r[DK.PORADI - 1] || ''));
      if (m) { const k = rada(r, m[1]); max[k] = Math.max(max[k] || 0, Number(m[2])); }
    });
    const poradi = data.map((r, i) => i).filter(i => data[i][DK.DOKLAD - 1]).sort((a, b) => cas(data[a]) - cas(data[b]) || a - b);
    const ceka = new Set();
    const sloupec = data.map(r => [r[DK.PORADI - 1]]);
    let zmen = 0;
    poradi.forEach(i => {
      const r = data[i], kdo = String(r[DK.KDO - 1]), stav = String(r[DK.STAV - 1]);
      if (stav === 'Čeká' || stav.indexOf('Opakuje se') === 0) { ceka.add(kdo); return; }
      if (stav !== 'Hotovo') return;
      const mam = String(r[DK.PORADI - 1] || '');
      const pismeno = RADY_CISEL[klicDruhu_(r[DK.DRUH - 1])] || '';
      if (mam && mam.charAt(0) === pismeno) return;   // číslo sedí
      if (!pismeno) { if (mam) { sloupec[i][0] = ''; zmen++; } return; }   // změněno na Jiné
      if (r[DK.KONTROLA - 1] === 'Vráceno' && !mam) return;
      if (ceka.has(kdo)) return;   // počká, až se zpracuje starší doklad
      const k = rada(r, pismeno);
      max[k] = (max[k] || 0) + 1;
      sloupec[i][0] = pismeno + String(max[k]).padStart(3, '0');
      zmen++;
    });
    if (zmen) dk.getRange(2, DK.PORADI, n, 1).setNumberFormat('@').setValues(sloupec);
    return zmen;
  } finally {
    zamek.releaseLock();
  }
}

function klicDruhu_(text) {
  return Object.keys(DRUHY).find(k => DRUHY[k] === text) || '';
}

// ============================================================================
// KONTROLA ÚČETNÍ A OZNÁMENÍ ODESÍLATELŮM
// ============================================================================
/** Označí / zruší „Zkontrolováno“ u dokladů (pole čísel D00001…). */
function nastavKontrolu_(doklady, ok) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  const hledane = new Set(doklady.map(String));
  if (dk.getLastRow() < 2) return 0;
  const rozsah = dk.getRange(2, DK.KONTROLA, dk.getLastRow() - 1, 3);
  const hodnoty = rozsah.getValues();
  const cisla = dk.getRange(2, DK.DOKLAD, dk.getLastRow() - 1, 1).getValues();
  let n = 0;
  cisla.forEach((c, i) => {
    if (!hledane.has(String(c[0]))) return;
    if (ok && hodnoty[i][0] !== 'Zkontrolováno') { hodnoty[i][0] = 'Zkontrolováno'; hodnoty[i][1] = new Date(); n++; }
    if (!ok && hodnoty[i][0] === 'Zkontrolováno' && !hodnoty[i][2]) { hodnoty[i][0] = ''; hodnoty[i][1] = ''; n++; }
  });
  rozsah.setValues(hodnoty);
  mesiceZastarale_();
  return n;
}

/** Oprava údajů účetní (když AI přečte něco špatně). */
function opravDoklad_(p) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  if (dk.getLastRow() < 2) throw new Error('Doklad nenalezen.');
  const i = dk.getRange(2, DK.DOKLAD, dk.getLastRow() - 1, 1).getValues().findIndex(r => String(r[0]) === String(p.doklad));
  if (i < 0) throw new Error('Doklad nenalezen.');
  const radek = i + 2;
  const r = dk.getRange(radek, 1, 1, DK_HLAVICKA.length).getValues()[0];
  if (p.druh !== undefined) { if (!DRUHY[p.druh]) throw new Error('Neplatný druh.'); r[DK.DRUH - 1] = DRUHY[p.druh]; }
  if (p.datum !== undefined) {
    const stare = r[DK.DATUM - 1], novy = datumZTextu_(p.datum) || '';
    // DUZP převzaté z data dokladu se mění s ním
    const duzp = r[DK.DUZP - 1];
    if (!(duzp instanceof Date) || (stare instanceof Date && duzp.getTime() === stare.getTime())) r[DK.DUZP - 1] = novy;
    r[DK.DATUM - 1] = novy;
  }
  if (p.duzp !== undefined && p.duzp !== '') r[DK.DUZP - 1] = datumZTextu_(p.duzp) || r[DK.DUZP - 1];
  if (p.doslo !== undefined) r[DK.DOSLO - 1] = datumZTextu_(p.doslo) || '';
  if (p.castka !== undefined) {
    const c = Number(String(p.castka).replace(/\s/g, '').replace(',', '.'));
    r[DK.CASTKA - 1] = String(p.castka).trim() === '' ? '' : (isFinite(c) ? Math.round(c * 100) / 100 : r[DK.CASTKA - 1]);
  }
  if (p.dodavatel !== undefined) r[DK.DODAVATEL - 1] = String(p.dodavatel).slice(0, 120);
  if (p.poznamka !== undefined) r[DK.POZN_UCETNI - 1] = String(p.poznamka).slice(0, 500);
  prepocitejUpozorneni_(r, p);
  if (p.vyreseno) { r[DK.ZAVAZNOST - 1] = 0; r[DK.UPOZORNENI - 1] = r[DK.UPOZORNENI - 1] ? 'Vyřešeno: ' + String(r[DK.UPOZORNENI - 1]).replace(/^Vyřešeno: /, '') : ''; }
  dk.getRange(radek, 1, 1, DK_HLAVICKA.length).setValues([r]);
  mesiceZastarale_();
}

/** Po ruční opravě údajů přepočítá upozornění, která se týkají opravených polí (datum, částka, druh), a závažnost. */
function prepocitejUpozorneni_(r, p) {
  const puvodni = String(r[DK.UPOZORNENI - 1] || '');
  if (/^Vyřešeno: /.test(puvodni)) return;
  let texty = puvodni.split('; ').filter(Boolean);
  const pryc = re => { texty = texty.filter(t => !re.test(t)); };
  if (p.datum !== undefined) {
    pryc(/^(Datum v budoucnu|Doklad starší než rok|Chybí datum)$/);
    const d = r[DK.DATUM - 1] instanceof Date ? r[DK.DATUM - 1] : null;
    if (!d) texty.push('Chybí datum');
    else {
      const dny = (Date.now() - d.getTime()) / 864e5;
      if (dny < -2) texty.push('Datum v budoucnu');
      else if (dny > 365) texty.push('Doklad starší než rok');
    }
  }
  if (p.castka !== undefined) {
    pryc(/^(Chybí částka|Součet položek .*)$/);
    if (typeof r[DK.CASTKA - 1] !== 'number') texty.push('Chybí částka');
  }
  if (p.druh !== undefined && p.druh !== 'jine') pryc(/^Nezařazený druh dokladu$/);
  const cervene = /^(Špatně čitelné|Chybí částka|Chybí datum|Na fotce je víc dokladů|Doklad je vystavený na jiné IČO)/;
  let z = 0;
  texty.forEach(t => { if (cervene.test(t)) z = 2; else if (!/^AI: /.test(t)) z = Math.max(z, 1); });
  r[DK.UPOZORNENI - 1] = texty.join('; ');
  r[DK.ZAVAZNOST - 1] = z;
}

/** Pošle odesílatelům e-mail se schválenými, dosud neoznámenými fakturami, předpisy a smlouvami. */
function odeslatOznameni() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000);
  try { return odeslatOznameni_(); } finally { lock.releaseLock(); }
}

function odeslatOznameni_() {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  const vysledek = { odeslano: 0, bezEmailu: [] };
  if (dk.getLastRow() < 2) return vysledek;
  const tz = Session.getScriptTimeZone();
  const data = dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length).getValues();
  const emaily = emailyOdesilatelu_(ss);
  const podle = {};
  data.forEach((r, i) => {
    // Schvaluje se proplacení faktur, předpisů a smluv (ne hotovosti ani plateb kartou)
    if (r[DK.KONTROLA - 1] !== 'Zkontrolováno' || r[DK.STAV - 1] !== 'Hotovo' || naMiste_(klicDruhu_(r[DK.DRUH - 1]))) return;
    const kdo = String(r[DK.KDO - 1]);
    (podle[kdo] = podle[kdo] || { nove: [], historie: [] })[r[DK.OZNAMENO - 1] ? 'historie' : 'nove'].push(i);
  });
  const log = pripravListOznameni_(ss);
  const ted = new Date();
  const fd = d => d instanceof Date ? Utilities.formatDate(d, tz, 'd. M. yyyy') : '';
  const kc = n => typeof n === 'number' ? (n < 0 ? '-' : '') + Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+\.)/g, ' ').replace('.', ',') + ' Kč' : '';
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const tabulka = (radky, sOznamenim) => '<table cellpadding="6" style="border-collapse:collapse;font-size:14px">' +
    '<tr style="background:#13253d;color:#fff"><th align="left">Doklad</th><th align="left">Datum</th><th align="left">Dodavatel / popis</th><th align="right">Částka vč. DPH</th>' +
    (sOznamenim ? '<th align="left">Oznámeno</th>' : '') + '</tr>' +
    radky.map(i => { const r = data[i]; return '<tr style="border-bottom:1px solid #ddd"><td>' + esc(r[DK.DOKLAD - 1]) + '</td>' +
      '<td>' + fd(r[DK.DATUM - 1]) + '</td><td>' + esc(r[DK.DODAVATEL - 1]) + (r[DK.POPIS - 1] ? '<br><small>' + esc(r[DK.POPIS - 1]) + '</small>' : '') + '</td>' +
      '<td align="right">' + kc(r[DK.CASTKA - 1]) + '</td>' + (sOznamenim ? '<td>' + fd(r[DK.OZNAMENO - 1]) + '</td>' : '') + '</tr>'; }).join('') + '</table>';

  Object.keys(podle).forEach(kdo => {
    const s = podle[kdo];
    if (!s.nove.length) return;
    const email = emaily[kdo];
    if (!email) { vysledek.bezEmailu.push(kdo); return; }
    const soucet = s.nove.reduce((a, i) => a + (typeof data[i][DK.CASTKA - 1] === 'number' ? data[i][DK.CASTKA - 1] : 0), 0);
    const pulRoku = ted.getTime() - 183 * 864e5;
    const hist = s.historie.filter(i => data[i][DK.OZNAMENO - 1] instanceof Date && data[i][DK.OZNAMENO - 1].getTime() > pulRoku)
      .sort((a, b) => data[b][DK.OZNAMENO - 1] - data[a][DK.OZNAMENO - 1]).slice(0, 50);
    const html = '<div style="font-family:Arial,sans-serif;color:#13253d">' +
      '<p>Dobrý den,</p><p>účetní <b>schválila k proplacení</b> tyto doklady:</p>' +
      tabulka(s.nove, false) + '<p><b>Celkem schváleno k proplacení: ' + kc(soucet) + '</b></p>' +
      (hist.length ? '<h3 style="margin-top:28px">Dříve schválené doklady (posledních 6 měsíců)</h3>' + tabulka(hist, true) : '') +
      '<p style="color:#666;font-size:12px;margin-top:28px">Zpráva je odeslána automaticky z aplikace LM Doklady. Na tento e-mail neodpovídejte, s dotazy se obraťte na účetní.</p></div>';
    MailApp.sendEmail({ to: email, subject: 'Schváleno k proplacení (' + s.nove.length + ', ' + kc(soucet) + ')',
      htmlBody: html, name: 'LM účetní kancelář' });
    s.nove.forEach(i => dk.getRange(i + 2, DK.OZNAMENO).setValue(ted));
    log.appendRow([ted, kdo, email, s.nove.map(i => data[i][DK.DOKLAD - 1]).join(', '), s.nove.length, Math.round(soucet * 100) / 100]);
    vysledek.odeslano++;
  });
  if (vysledek.odeslano) prepocitejMesice_(ss);
  return vysledek;
}

function emailyOdesilatelu_(ss) {
  const sh = ss.getSheetByName(LIST_ODESILATELE);
  const m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getRange(2, 1, sh.getLastRow() - 1, OD.EMAIL).getValues().forEach(r => {
    // Může být víc e-mailů oddělených čárkou (např. zástup při nemoci nebo dovolené)
    const e = String(r[OD.EMAIL - 1] || '').split(/[\s,;]+/).filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)).join(', ');
    if (String(r[OD.JMENO - 1]).trim() && e) m[String(r[OD.JMENO - 1]).trim()] = e;
  });
  return m;
}

// ============================================================================
// DATA PRO APLIKACE (účetní, správa)
// ============================================================================
/** Údaje ze zpracování podle čísla dokladu (pro přehled účetní). */
function dokladyProPrehled_(ss) {
  try { ocislujDoklady_(ss); } catch (e) { /* čísla se doplní příště */ }
  const dk = pripravListDoklady_(ss);
  const tz = Session.getScriptTimeZone();
  const m = {};
  if (!dk || dk.getLastRow() < 2) return m;
  const od = Math.max(2, dk.getLastRow() - 1999);
  const fd = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  dk.getRange(od, 1, dk.getLastRow() - od + 1, DK_HLAVICKA.length).getValues().forEach(r => {
    m[String(r[DK.DOKLAD - 1])] = {
      druh: klicDruhu_(r[DK.DRUH - 1]), datum: fd(r[DK.DATUM - 1]), splatnost: fd(r[DK.SPLATNOST - 1]),
      dodavatel: String(r[DK.DODAVATEL - 1]), ico: String(r[DK.ICO - 1]), cislo: String(r[DK.CISLO - 1]), vs: String(r[DK.VS - 1]),
      popis: String(r[DK.POPIS - 1]), castka: typeof r[DK.CASTKA - 1] === 'number' ? r[DK.CASTKA - 1] : null,
      mena: menaKod_(r[DK.MENA - 1]), zauctovano: fd(r[DK.ZAUCTOVANO - 1]), uhrada: String(r[DK.UHRADA - 1]), citelnost: String(r[DK.CITELNOST - 1]),
      upozorneni: String(r[DK.UPOZORNENI - 1]), zavaznost: Number(r[DK.ZAVAZNOST - 1]) || 0,
      kontrola: r[DK.KONTROLA - 1] === 'Zkontrolováno', vraceno: r[DK.KONTROLA - 1] === 'Vráceno', kontrolaDne: fd(r[DK.KONTROLA_DNE - 1]), oznameno: fd(r[DK.OZNAMENO - 1]),
      soubor: String(r[DK.SOUBOR - 1]), original: String(r[DK.ORIGINAL - 1]), poznUcetni: String(r[DK.POZN_UCETNI - 1]),
      zpracovani: String(r[DK.STAV - 1]),
      odberatel: String(r[DK.ODBERATEL - 1] || ''), odbIco: String(r[DK.ODB_ICO - 1] || ''),
      poradi: String(r[DK.PORADI - 1] || ''), duzp: fd(r[DK.DUZP - 1]) || fd(r[DK.DATUM - 1]), doslo: fd(r[DK.DOSLO - 1]),
    };
  });
  return m;
}

function historieOznameni_(ss) {
  const sh = ss.getSheetByName(LIST_OZNAMENI);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  const od = Math.max(2, sh.getLastRow() - 299);
  return sh.getRange(od, 1, sh.getLastRow() - od + 1, 6).getValues().reverse().map(r => ({
    cas: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'd.M.yyyy H:mm') : '', kdo: r[1], email: r[2],
    doklady: r[3], pocet: r[4], castka: r[5] }));
}

function stavAi_() {
  const props = PropertiesService.getScriptProperties();
  const s = { klic: !!props.getProperty('GEMINI_KLIC'), model: aktualniModel_(),
    ceka: 0, hotovo: 0, chyby: 0, posledniChyba: props.getProperty('AI_POSLEDNI_CHYBA') || '' };
  const dk = SpreadsheetApp.openById(prop_('SPREADSHEET_ID')).getSheetByName(LIST_DOKLADY);
  if (dk && dk.getLastRow() > 1) dk.getRange(2, DK.STAV, dk.getLastRow() - 1, 1).getValues().forEach(r => {
    const t = String(r[0]);
    if (t === 'Hotovo' || t === 'Duplicita') s.hotovo++; else if (t.indexOf('Chyba') === 0) s.chyby++; else if (t) s.ceka++;
  });
  return s;
}

/** Uloží a ověří klíč Gemini, založí časovače. */
/** Nejnovější model „gemini-X.Y-flash-lite“ (bez preview), který umí generateContent. */
function nejlepsiModel_(klic, nechci) {
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000', {
    headers: { 'x-goog-api-key': klic }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return '';
  const verze = n => Number((/gemini-(\d+(?:\.\d+)?)-flash-lite$/.exec(n) || [, 0])[1]);
  const modely = (JSON.parse(r.getContentText()).models || [])
    .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
    .map(m => String(m.name).replace(/^models\//, ''))
    .filter(n => verze(n) > 0 && n !== nechci)
    .sort((a, b) => verze(b) - verze(a));
  return modely[0] || '';
}

/** Vrátí '' když klíč funguje, jinak popis chyby od Gemini. */
function testKlice_(klic) {
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1', {
    headers: { 'x-goog-api-key': klic }, muteHttpExceptions: true });
  if (r.getResponseCode() === 200) return '';
  let zprava = r.getContentText();
  try { zprava = JSON.parse(zprava).error.message; } catch (e) { /* text */ }
  return 'Gemini ' + r.getResponseCode() + ' – ' + String(zprava).slice(0, 200);
}

function ulozKlicAi_(klic) {
  klic = String(klic || '').trim();
  if (!/^[A-Za-z0-9_.-]{20,}$/.test(klic)) throw new Error('Vložte celý klíč z aistudio.google.com (bez mezer).');
  const chyba = testKlice_(klic);
  if (chyba) throw new Error('Klíč nefunguje: ' + chyba);
  const props = PropertiesService.getScriptProperties();
  props.setProperty('GEMINI_KLIC', klic);
  props.deleteProperty('AI_POSLEDNI_CHYBA');
  zalozCasovace_();
  naplanujZpracovani_();
}

/** Doklady s chybou zpracování zařadí znovu do fronty. */
function znovuZpracovat_() {
  const dk = SpreadsheetApp.openById(prop_('SPREADSHEET_ID')).getSheetByName(LIST_DOKLADY);
  if (dk && dk.getLastRow() > 1) {
    const r = dk.getRange(2, DK.STAV, dk.getLastRow() - 1, 1);
    const v = r.getValues();
    const p = dk.getRange(2, DK.POKUSY, v.length, 1).getValues();
    v.forEach((x, i) => { if (String(x[0]).indexOf('Chyba') === 0) { x[0] = 'Čeká'; p[i][0] = 0; } });
    r.setValues(v); dk.getRange(2, DK.POKUSY, v.length, 1).setValues(p);
  }
  naplanujZpracovani_();
}

// ============================================================================
// LISTY
// ============================================================================
function pripravListDoklady_(ss) {
  let sh = ss.getSheetByName(LIST_DOKLADY);
  if (sh) {
    // Starší list bez nových sloupců (např. Zaúčtováno): doplnit
    if (sh.getMaxColumns() < DK_HLAVICKA.length) sh.insertColumnsAfter(sh.getMaxColumns(), DK_HLAVICKA.length - sh.getMaxColumns());
    if (!sh.getRange(1, DK_HLAVICKA.length).getValue()) {
      sh.getRange(1, 1, 1, DK_HLAVICKA.length).setValues([DK_HLAVICKA]);
      sh.getRange(2, DK.ZAUCTOVANO, sh.getMaxRows() - 1, 1).setNumberFormat('d.M.yyyy');
      sh.getRange(2, DK.DUZP, sh.getMaxRows() - 1, 1).setNumberFormat('d.M.yyyy');
      sh.getRange(2, DK.DOSLO, sh.getMaxRows() - 1, 1).setNumberFormat('d.M.yyyy');
    }
    return sh;
  }
  sh = ss.insertSheet(LIST_DOKLADY);
  sh.getRange(1, 1, 1, DK_HLAVICKA.length).setValues([DK_HLAVICKA])
    .setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  const n = sh.getMaxRows() - 1;
  sh.getRange(2, DK.PRIJATO, n, 1).setNumberFormat('d.M.yyyy H:mm');
  if (sh.getMaxColumns() < DK_HLAVICKA.length) sh.insertColumnsAfter(sh.getMaxColumns(), DK_HLAVICKA.length - sh.getMaxColumns());
  [DK.DATUM, DK.SPLATNOST, DK.KONTROLA_DNE, DK.OZNAMENO, DK.ZAUCTOVANO, DK.DUZP, DK.DOSLO].forEach(c => sh.getRange(2, c, n, 1).setNumberFormat('d.M.yyyy'));
  sh.getRange(2, DK.CASTKA, n, 1).setNumberFormat('#,##0.00');
  sh.getRange(2, DK.ICO, n, 1).setNumberFormat('@'); sh.getRange(2, DK.VS, n, 1).setNumberFormat('@');
  sh.setColumnWidth(DK.DODAVATEL, 180); sh.setColumnWidth(DK.POPIS, 220); sh.setColumnWidth(DK.UPOZORNENI, 260);
  sh.hideColumns(DK.POKUSY, 2);
  // Barvy podle závažnosti a kontroly (pravidla platí i pro ruční úpravy v tabulce)
  const cely = sh.getRange(2, 1, n, DK_HLAVICKA.length);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$Z2=2').setBackground('#f8d7d4').setRanges([cely]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$Z2=1').setBackground('#fde9c8').setRanges([cely]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$Q2="Zkontrolováno"').setBackground('#dcefdc').setRanges([cely]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($A2<>"";$X2<>"Hotovo")').setFontColor('#8a8a8a').setRanges([cely]).build(),
  ]);
  return sh;
}

function pripravListPolozky_(ss) {
  let sh = ss.getSheetByName(LIST_POLOZKY);
  if (sh) return sh;
  sh = ss.insertSheet(LIST_POLOZKY);
  sh.getRange(1, 1, 1, 7).setValues([['Doklad', 'Odesílatel', 'Datum dokladu', 'Dodavatel', 'Položka', 'Množství', 'Cena vč. DPH']])
    .setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange(2, 3, sh.getMaxRows() - 1, 1).setNumberFormat('d.M.yyyy');
  sh.getRange(2, 7, sh.getMaxRows() - 1, 1).setNumberFormat('#,##0.00');
  sh.setColumnWidth(5, 300);
  return sh;
}

function pripravListOznameni_(ss) {
  let sh = ss.getSheetByName(LIST_OZNAMENI);
  if (sh) return sh;
  sh = ss.insertSheet(LIST_OZNAMENI);
  sh.getRange(1, 1, 1, 6).setValues([['Odesláno', 'Odesílatel', 'E-mail', 'Doklady', 'Počet', 'Částka vč. DPH']])
    .setFontWeight('bold').setBackground('#13253d').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat('d.M.yyyy H:mm');
  sh.getRange(2, 6, sh.getMaxRows() - 1, 1).setNumberFormat('#,##0.00');
  return sh;
}

// ============================================================================
// POMOCNÉ
// ============================================================================
function idZOdkazu_(url) {
  const m = /\/d\/([A-Za-z0-9_-]{10,})/.exec(String(url || '')) || /[?&]id=([A-Za-z0-9_-]{10,})/.exec(String(url || ''));
  return m ? m[1] : '';
}

/**
 * Datum, kdy faktura došla (rukou nebo razítkem na dokladu). Bez roku („12-05“, „5. 12.“) se doplní nejbližší rok, který není po odeslání do aplikace.
 * Nemožné datum (po odeslání do aplikace, nebo víc než měsíc před vystavením) = špatně přečtené → null.
 */
function datumDoslo_(t, vystaveno, odeslano) {
  t = String(t || '').trim();
  const konec = (odeslano instanceof Date ? odeslano : new Date()).getTime() + 864e5;
  let d = datumZTextu_(t);
  if (!d) {
    let m = /^(?:0000-|-{0,2})?(\d{1,2})-(\d{1,2})$/.exec(t), mes, den;
    if (m) { mes = +m[1]; den = +m[2]; } else if ((m = /^(\d{1,2})\.\s*(\d{1,2})\.?$/.exec(t))) { den = +m[1]; mes = +m[2]; } else return null;
    const rok = new Date(konec).getFullYear();
    d = platneDatum_(rok, mes, den);
    if (!d || d.getTime() > konec) d = platneDatum_(rok - 1, mes, den);
  }
  if (!d || d.getTime() > konec) return null;
  const od = vystaveno instanceof Date && vystaveno.getTime() <= konec ? vystaveno.getTime() - 31 * 864e5 : konec - 366 * 864e5;
  return d.getTime() >= od ? d : null;
}

/** Datum přijetí u faktur zpracovaných dřív, než se četlo: frontu založí migrace, čte se po několika při každém běhu (jen to jedno datum). */
function doplnDoslo_(dk, klic, zacatek) {
  const props = PropertiesService.getScriptProperties();
  let fronta = String(props.getProperty('DOSLO_FRONTA') || '').split(',').filter(Boolean);
  if (!fronta.length) return;
  const schema = { type: 'OBJECT', properties: { datum_prijeti: { type: 'STRING' } }, required: ['datum_prijeti'] };
  while (fronta.length && Date.now() - zacatek < 3.5 * 60 * 1000) {
    const doklad = fronta[0];
    try {
      const cti = () => dk.getRange(radekDokladu_(dk, doklad), 1, 1, DK_HLAVICKA.length).getValues()[0];
      let r = cti();
      if (!r[DK.DOSLO - 1] && r[DK.STAV - 1] === 'Hotovo') {
        Utilities.sleep(AI_PAUZA_MS);
        const id = idZOdkazu_(r[DK.ORIGINAL - 1]);
        const v = rozpoznejDoklad_(vstupProAi_(DriveApp.getFileById(id), id), klic, false, 'Soubor obsahuje fakturu. Najdi na ní jediný údaj: ' + POKYN_DOSLO, schema);
        r = cti();   // mezitím mohla účetní datum doplnit sama
        const d = datumDoslo_(v.datum_prijeti, r[DK.DATUM - 1], r[DK.PRIJATO - 1]);
        if (d && !r[DK.DOSLO - 1]) dk.getRange(radekDokladu_(dk, doklad), DK.DOSLO).setValue(d);
      }
    } catch (e) {
      if (e && e.limit) break;   // limit Gemini: pokračuje se příště
      /* nečitelný nebo smazaný soubor: přeskočit, datum jde doplnit ručně */
    }
    fronta = fronta.slice(1);
    props.setProperty('DOSLO_FRONTA', fronta.join(','));
  }
  if (!fronta.length) props.deleteProperty('DOSLO_FRONTA');
}

/** „2026-12-09“ (nebo „9.12.2026“) → Date v poledne (bez posunu časového pásma). */
function datumZTextu_(t) {
  t = String(t || '').trim();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
  if (m) return platneDatum_(+m[1], +m[2], +m[3]);
  m = /^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})/.exec(t);
  if (m) return platneDatum_(+m[3], +m[2], +m[1]);
  return null;
}

function platneDatum_(r, m, d) {
  if (r < 2000 || r > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  const x = new Date(r, m - 1, d, 12);
  return x.getMonth() === m - 1 ? x : null;
}

// ============================================================================
// VRÁCENÍ DOKLADU ODESÍLATELI A DUPLICITY
// ============================================================================
function slozkaDuplicit_() {
  const koren = korenovaSlozka_();
  const it = koren.getFoldersByName('Duplicity');
  return it.hasNext() ? it.next() : koren.createFolder('Duplicity');
}

function radekDokladu_(dk, doklad) {
  if (dk.getLastRow() < 2) throw new Error('Doklad nenalezen.');
  const i = dk.getRange(2, DK.DOKLAD, dk.getLastRow() - 1, 1).getValues().findIndex(r => String(r[0]) === String(doklad));
  if (i < 0) throw new Error('Doklad nenalezen.');
  return i + 2;
}

/**
 * Komu patří vrácený doklad: jen člověk, který ho poslal (sloupec Posílá), nikdy ostatní z organizace.
 * Když odesílatel e-mail nemá nebo není známý, použije se jen společná adresa organizace (nepatří žádnému z lidí).
 */
function odesilatelDokladu_(ss, r) {
  const kdo = String(r[DK.KDO - 1]).trim();
  const jmeno = String(r[DK.POSILA - 1] || '').replace(/\s+/g, ' ').trim();
  const v = { jmeno, email: '', odkaz: '', vSeznamu: false };
  const sh = ss.getSheetByName(LIST_ODESILATELE);
  if (!sh || sh.getLastRow() < 2) return v;
  const org = sh.getRange(2, 1, sh.getLastRow() - 1, OD.OSOBY).getValues().find(x => String(x[OD.JMENO - 1]).trim() === kdo);
  if (!org) return v;
  const osoby = nactiOsobyZTextu_(org[OD.OSOBY - 1]);
  const osoba = jmeno ? osoby.find(o => o.jmeno.toLowerCase() === jmeno.toLowerCase()) : null;
  const lidi = osoby.map(o => o.email.toLowerCase()).filter(Boolean);
  const spolecne = String(org[OD.EMAIL - 1] || '').split(/[\s,;]+/)
    .filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x) && lidi.indexOf(x.toLowerCase()) < 0);
  v.vSeznamu = !!osoba;
  v.email = (osoba && osoba.email) || spolecne.join(', ');
  const zaklad = org[OD.AKTIVNI - 1] === true ? odkazOdesilatele_(org[OD.KOD - 1]) : '';   // vypnuté organizaci by odkaz nefungoval
  if (zaklad) v.odkaz = zaklad + (osoba ? '&j=' + encodeURIComponent(osoba.jmeno) : '');
  return v;
}

/** Účetní vrátí nečitelný / nesmyslný doklad odesílateli: e-mail s důvodem a dokladem v příloze. */
function vratitDoklad_(p) {
  const duvod = String(p.duvod || '').trim().slice(0, 500);
  if (!duvod) throw new Error('Napište důvod vrácení.');
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  const radek = radekDokladu_(dk, p.doklad);
  const r = dk.getRange(radek, 1, 1, DK_HLAVICKA.length).getValues()[0];
  const kdo = String(r[DK.KDO - 1]);
  const od = odesilatelDokladu_(ss, r);
  const email = od.email;
  if (!email && od.vSeznamu) throw new Error('Odesílatel ' + od.jmeno + ' nemá vyplněný e-mail. V ⚙️ Nastavení ho odeberte a přidejte znovu i s e-mailem, potom doklad vraťte.');
  const tz = Session.getScriptTimeZone();
  const esc = t => String(t == null ? '' : t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const prilohy = [];
  try {
    const f = DriveApp.getFileById(idZOdkazu_(r[DK.SOUBOR - 1]) || idZOdkazu_(r[DK.ORIGINAL - 1]));
    if (f.getSize() < 20 * 1024 * 1024) prilohy.push(f.getBlob());
  } catch (e) { /* bez přílohy */ }
  const kdy = r[DK.PRIJATO - 1] instanceof Date ? Utilities.formatDate(r[DK.PRIJATO - 1], tz, 'd. M. yyyy H:mm') : '';
  const html = '<div style="font-family:Arial,sans-serif;color:#13253d"><p>Dobrý den,</p>' +
    '<p>účetní vám <b>vrací doklad ' + esc(r[DK.DOKLAD - 1]) + '</b>' + (kdy ? ' (odeslaný ' + kdy + ')' : '') + ' ke kontrole.</p>' +
    '<p style="background:#fde9c8;padding:10px;border-radius:6px"><b>Důvod:</b> ' + esc(duvod) + '</p>' +
    (r[DK.DODAVATEL - 1] || typeof r[DK.CASTKA - 1] === 'number' ? '<p>' + esc(r[DK.DODAVATEL - 1]) + (typeof r[DK.CASTKA - 1] === 'number' ? ' · ' + r[DK.CASTKA - 1] + ' Kč' : '') + '</p>' : '') +
    '<p>' + (prilohy.length ? 'Doklad je v příloze. ' : '') + 'Prosím pošlete ho znovu (čitelně) přes aplikaci LM Doklady, nebo se obraťte na účetní.</p>' +
    (od.odkaz ? '<p style="margin:22px 0"><a href="' + esc(od.odkaz) + '" style="background:#ba9344;color:#fff;text-decoration:none;padding:14px 22px;border-radius:10px;font-weight:bold;display:inline-block">📷 Otevřít aplikaci LM Doklady</a></p>' : '') +
    '<p style="color:#666;font-size:12px;margin-top:28px">Zpráva je odeslána automaticky z aplikace LM Doklady.</p></div>';
  if (email) MailApp.sendEmail({ to: email, subject: 'Vrácený doklad ' + r[DK.DOKLAD - 1] + ' – ' + duvod.slice(0, 60), htmlBody: html,
    name: 'LM účetní kancelář', attachments: prilohy });
  const ted = new Date();
  r[DK.KONTROLA - 1] = 'Vráceno'; r[DK.KONTROLA_DNE - 1] = ted; r[DK.ZAVAZNOST - 1] = 2;
  r[DK.POZN_UCETNI - 1] = ('Vráceno ' + Utilities.formatDate(ted, tz, 'd. M.') + (email ? '' : ' (e-mail neposlán, odesílatel není známý)') + ': ' + duvod + (r[DK.POZN_UCETNI - 1] ? ' | ' + r[DK.POZN_UCETNI - 1] : '')).slice(0, 500);
  dk.getRange(radek, 1, 1, DK_HLAVICKA.length).setValues([r]);
  pripravListOznameni_(ss).appendRow([ted, kdo, email || '(neposláno)', 'VRÁCENO ' + r[DK.DOKLAD - 1] + ': ' + duvod.slice(0, 200), 1,
    typeof r[DK.CASTKA - 1] === 'number' ? r[DK.CASTKA - 1] : '']);
  mesiceZastarale_();
}

/** Účetní: doklad není duplicita → zpět mezi doklady (soubory zpět do složky odesílatele); u „Možná duplicita“ jen zruší upozornění. */
function neniDuplicita_(p) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  const radek = radekDokladu_(dk, p.doklad);
  const r = dk.getRange(radek, 1, 1, DK_HLAVICKA.length).getValues()[0];
  const byla = r[DK.STAV - 1] === 'Duplicita';
  if (!byla && r[DK.STAV - 1] !== 'Hotovo') return;
  if (byla) {
    const koren = korenovaSlozka_();
    const it = koren.getFoldersByName(String(r[DK.KDO - 1]));
    const cil = it.hasNext() ? it.next() : koren;
    [r[DK.SOUBOR - 1], r[DK.ORIGINAL - 1]].map(idZOdkazu_).filter((id, i, a) => id && a.indexOf(id) === i)
      .forEach(id => { try { DriveApp.getFileById(id).moveTo(cil); } catch (e) { /* nevadí */ } });
  }
  r[DK.STAV - 1] = 'Hotovo';
  r[DK.NENI_DUP - 1] = new Date();
  const zbyle = String(r[DK.UPOZORNENI - 1] || '').split('; ').filter(t => t && t.indexOf('Duplicita') !== 0 && t.indexOf('Možná duplicita') !== 0);
  r[DK.UPOZORNENI - 1] = zbyle.join('; ');
  if (!zbyle.some(t => t.indexOf('AI: ') !== 0)) r[DK.ZAVAZNOST - 1] = 0;
  dk.getRange(radek, 1, 1, DK_HLAVICKA.length).setValues([r]);
  mesiceZastarale_();
}

/** Účetní: „Možná duplicita“ je opravdu duplicita → vyřadit (soubory do složky Duplicity, mimo součty). */
function jeDuplicita_(p) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  const radek = radekDokladu_(dk, p.doklad);
  const r = dk.getRange(radek, 1, 1, DK_HLAVICKA.length).getValues()[0];
  if (r[DK.STAV - 1] !== 'Hotovo' || r[DK.ZAUCTOVANO - 1]) return;
  const m = /Možná duplicita s (D\d+)/.exec(String(r[DK.UPOZORNENI - 1] || ''));
  const puvodni = (m && m[1]) || String(p.puvodni || '');
  const texty = String(r[DK.UPOZORNENI - 1] || '').split('; ').filter(t => t && t.indexOf('Možná duplicita') !== 0);
  texty.push('Duplicita – stejný doklad už je jako ' + (puvodni || '?') + ', vyřazeno do složky Duplicity');
  r[DK.UPOZORNENI - 1] = texty.join('; ');
  r[DK.STAV - 1] = 'Duplicita';
  r[DK.NENI_DUP - 1] = '';
  try {
    const cil = slozkaDuplicit_();
    [r[DK.SOUBOR - 1], r[DK.ORIGINAL - 1]].map(idZOdkazu_).filter((x, k, a) => x && a.indexOf(x) === k)
      .forEach(x => DriveApp.getFileById(x).moveTo(cil));
  } catch (e) { /* doklad je vyřazen i tak */ }
  dk.getRange(radek, 1, 1, DK_HLAVICKA.length).setValues([r]);
  mesiceZastarale_();
}

/** Kód měny: Kč, KČ, Kc, prázdné → CZK; € → EUR. */
function menaKod_(m) {
  const t = String(m || '').trim().toUpperCase();
  if (!t || /^(KČ|KC|CZK|CZ|,-)/.test(t)) return 'CZK';
  if (t.indexOf('€') >= 0 || t === 'EURO') return 'EUR';
  if (t.indexOf('$') >= 0) return 'USD';
  return t.replace(/[^A-Z]/g, '').slice(0, 3) || 'CZK';
}

/** Účetní označí doklady jako zaúčtované (ok = false vrátí zpět). */
function nastavZauctovani_(doklady, ok) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  if (dk.getLastRow() < 2) return 0;
  const hledane = new Set(doklady.map(String));
  const cisla = dk.getRange(2, DK.DOKLAD, dk.getLastRow() - 1, 1).getValues();
  const rozsah = dk.getRange(2, DK.ZAUCTOVANO, dk.getLastRow() - 1, 1);
  const hodnoty = rozsah.getValues();
  let n = 0;
  cisla.forEach((c, i) => { if (hledane.has(String(c[0]))) { hodnoty[i][0] = ok ? new Date() : ''; n++; } });
  rozsah.setValues(hodnoty);
  return n;
}

/** Účetní: vyřazené duplicity trvale smaže z evidence (listy) i z Disku. Jiné doklady nesmaže. */
function smazatDuplicity_(doklady) { return smazatDoklady_(doklady, r => r[DK.STAV - 1] === 'Duplicita'); }

/** Vrácený doklad zpět do evidence (zruší „Vráceno“). */
function obnovitVraceny_(p) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  if (dk.getLastRow() < 2) throw new Error('Doklad nenalezen.');
  const i = dk.getRange(2, DK.DOKLAD, dk.getLastRow() - 1, 1).getValues().findIndex(r => String(r[0]) === String(p.doklad));
  if (i < 0) throw new Error('Doklad nenalezen.');
  if (dk.getRange(i + 2, DK.KONTROLA).getValue() !== 'Vráceno') return;
  dk.getRange(i + 2, DK.KONTROLA).setValue('');
  dk.getRange(i + 2, DK.KONTROLA_DNE).setValue('');
  mesiceZastarale_();
}

/**
 * Stopa po trvale smazaných dokladech (list Oznámení → LM Účetní, záložka Odeslané e-maily): číslo, kdo a kdy ho poslal, důvod.
 * Zapisuje se PŘED smazáním: když se záznam nepovede, nic se nesmaže.
 */
function zapisSmazani_(ss, radky) {
  if (!radky.length) return;
  const tz = Session.getScriptTimeZone();
  const ted = new Date();
  const log = pripravListOznameni_(ss);
  const zaznamy = radky.map(r => {
    const duplicita = String(r[DK.UPOZORNENI - 1] || '').split('; ').find(t => t.indexOf('Duplicita') === 0);
    const vraceno = /^Vráceno [^:]*: ([^|]*)/.exec(String(r[DK.POZN_UCETNI - 1] || ''));
    const duvod = r[DK.STAV - 1] === 'Duplicita' ? String(duplicita || 'Duplicita').replace(/, vyřazeno do složky Duplicity$/, '')
      : 'vráceno: ' + (vraceno ? vraceno[1].trim() : 'důvod neuveden');
    const prijato = r[DK.PRIJATO - 1] instanceof Date ? Utilities.formatDate(r[DK.PRIJATO - 1], tz, 'd.M.yyyy H:mm') : '';
    return [ted, String(r[DK.KDO - 1]), '(trvale smazáno)',
      ['SMAZÁNO ' + r[DK.DOKLAD - 1], r[DK.POSILA - 1] ? 'poslal(a) ' + r[DK.POSILA - 1] : '', prijato ? 'přijato ' + prijato : '',
        String(r[DK.DODAVATEL - 1] || ''), duvod].filter(Boolean).join(' · ').slice(0, 500),
      1, typeof r[DK.CASTKA - 1] === 'number' ? r[DK.CASTKA - 1] : ''];
  });
  const od = log.getLastRow() + 1;
  const chybi = od + zaznamy.length - 1 - log.getMaxRows();
  if (chybi > 0) log.insertRowsAfter(log.getMaxRows(), chybi);
  log.getRange(od, 1, zaznamy.length, 6).setValues(zaznamy);
}

/** Smaže doklady z evidence i z Disku (jen ty, které splňují podmínku – duplicita, vrácený). */
function smazatDoklady_(doklady, podminka) {
  const ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID'));
  const dk = pripravListDoklady_(ss);
  if (dk.getLastRow() < 2) return 0;
  const hledane = new Set((doklady || []).map(String));
  const data = dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length).getValues();
  const smazat = [];
  data.forEach((r, i) => { if (hledane.has(String(r[DK.DOKLAD - 1])) && podminka(r)) smazat.push({ i, r }); });
  zapisSmazani_(ss, smazat.map(x => x.r));
  const auth = { method: 'delete', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } };
  smazat.forEach(({ r }) => {
    [r[DK.SOUBOR - 1], r[DK.ORIGINAL - 1]].map(idZOdkazu_).filter((id, k, a) => id && a.indexOf(id) === k)
      .forEach(id => UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?supportsAllDrives=true', auth));
  });
  const cisla = new Set(smazat.map(x => String(x.r[DK.DOKLAD - 1])));
  smazat.map(x => x.i + 2).sort((a, b) => b - a).forEach(radek => dk.deleteRow(radek));
  [[LIST_PRIJEM, PR.DOKLAD], [LIST_POLOZKY, 1]].forEach(([nazev, sloupec]) => {
    const sh = ss.getSheetByName(nazev);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, sloupec, sh.getLastRow() - 1, 1).getValues()
      .map((v, i) => cisla.has(String(v[0])) ? i + 2 : 0).filter(Boolean).sort((a, b) => b - a)
      .forEach(radek => sh.deleteRow(radek));
  });
  return smazat.length;
}

/** Jednorázové opravy starších záznamů (spustí se samy při prvním otevření přehledu po aktualizaci). */
function migrace_(ss) {
  const props = PropertiesService.getScriptProperties();
  const verze = Number(props.getProperty('MIGRACE') || 0);
  if (verze >= 6) return;
  const dk = pripravListDoklady_(ss);
  if (verze < 1 && dk.getLastRow() > 1) {
    const rozsah = dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length);
    const data = rozsah.getValues();
    let zmena = false;
    data.forEach(r => {
      if (!r[DK.DOKLAD - 1]) return;
      // „Cizí měna (Kč)“ – AI vrátila Kč místo CZK
      const texty = String(r[DK.UPOZORNENI - 1] || '').split('; ').filter(Boolean);
      const ciste = texty.filter(t => { const m = /^Cizí měna \((.*)\)$/.exec(t); return !(m && menaKod_(m[1]) === 'CZK'); });
      const mena = r[DK.MENA - 1] === '' ? '' : menaKod_(r[DK.MENA - 1]);
      if (ciste.length !== texty.length || mena !== r[DK.MENA - 1]) {
        r[DK.UPOZORNENI - 1] = ciste.join('; ');
        r[DK.MENA - 1] = mena;
        if (!ciste.some(t => t.indexOf('AI: ') !== 0) && Number(r[DK.ZAVAZNOST - 1]) === 1) r[DK.ZAVAZNOST - 1] = 0;
        zmena = true;
      }
    });
    if (zmena) { rozsah.setValues(data); prepocitejMesice_(ss); }
  }
  props.setProperty('MIGRACE', '1');
  if (verze < 2) {
    kontrolaDuplicit_(ss);   // zpětná kontrola duplicit (i dokladů zpracovaných před novou kontrolou)
    props.setProperty('MIGRACE', '2');
  }
  // 3: nový druh „Platba kartou“ – dosavadní hotovostní doklady s úhradou Kartou se přeřadí
  if (dk.getLastRow() > 1) {
    const rozsah = dk.getRange(2, DK.DRUH, dk.getLastRow() - 1, DK.UHRADA - DK.DRUH + 1);
    const hodnoty = rozsah.getValues();
    let n = 0;
    hodnoty.forEach(r => { if (r[0] === DRUHY.hotovost && r[DK.UHRADA - DK.DRUH] === UHRADY.kartou) { r[0] = DRUHY.karta; n++; } });
    if (n) { rozsah.setValues(hodnoty); prepocitejMesice_(ss); }
  }
  props.setProperty('MIGRACE', '3');
  if (verze < 4 && dk.getLastRow() > 1) {
    // Upozornění na datum u dokladů, kterým účetní datum ručně opravila (dřív se nepřepočítalo)
    const rozsah = dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length);
    const data = rozsah.getValues();
    let zmena = false;
    data.forEach(r => {
      const pred = String(r[DK.UPOZORNENI - 1] || '');
      if (!/(^|; )(Datum v budoucnu|Doklad starší než rok)(;|$)/.test(pred)) return;
      prepocitejUpozorneni_(r, { datum: '' });
      if (String(r[DK.UPOZORNENI - 1]) !== pred) zmena = true;
    });
    if (zmena) rozsah.setValues(data);
  }
  props.setProperty('MIGRACE', '4');
  // 5: nová pravidla součtu položek (ceny bez DPH) – plané poplachy u už zpracovaných dokladů zmizí (zaúčtované se nemění)
  if (verze < 5 && dk.getLastRow() > 1) {
    const data = dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length).getValues();
    let zmena = false;
    data.forEach((r, i) => {
      if (!r[DK.DOKLAD - 1] || String(r[DK.STAV - 1]) !== 'Hotovo' || r[DK.ZAUCTOVANO - 1]) return;
      const sloupce = [DK.UPOZORNENI, DK.ZAVAZNOST];
      const pred = sloupce.map(c => r[c - 1]);
      if (!/^Vyřešeno: /.test(String(r[DK.UPOZORNENI - 1] || ''))) {
        r[DK.UPOZORNENI - 1] = String(r[DK.UPOZORNENI - 1] || '').split('; ').filter(t => {
          const m = /^Součet položek \((-?[\d.]+)\)/.exec(t);
          return t && !(m && typeof r[DK.CASTKA - 1] === 'number' && polozkySedi_(Number(m[1]), r[DK.CASTKA - 1]));
        }).join('; ');
        // Závažnost se přepočítá jen u dokladů, kterým se upozornění změnilo (vrácené zůstávají červené)
        if (String(r[DK.UPOZORNENI - 1]) !== String(pred[0]) && r[DK.KONTROLA - 1] !== 'Vráceno') prepocitejUpozorneni_(r, {});
      }
      if (sloupce.some((c, k) => r[c - 1] !== pred[k])) zmena = true;
      sloupce.forEach((c, k) => { if (r[c - 1] !== pred[k]) dk.getRange(i + 2, c).setValue(r[c - 1]); });
    });
    if (zmena) mesiceZastarale_();
  }
  props.setProperty('MIGRACE', '5');
  // 6: LM neeviduje DPH, duplicita jen u stejného dodavatele, datum přijetí z faktury (zaúčtované se nemění)
  if (dk.getLastRow() > 1) {
    const data = dk.getRange(2, 1, dk.getLastRow() - 1, DK_HLAVICKA.length).getValues();
    const podle = new Map(data.map(r => [String(r[DK.DOKLAD - 1]), r]));
    const fronta = [];
    let zmena = false;
    data.forEach((r, i) => {
      const stav = String(r[DK.STAV - 1]);
      if (!r[DK.DOKLAD - 1] || r[DK.ZAUCTOVANO - 1] || (stav !== 'Hotovo' && stav !== 'Duplicita')) return;
      if (stav === 'Hotovo' && !naMiste_(klicDruhu_(r[DK.DRUH - 1])) && !r[DK.DOSLO - 1] && r[DK.KONTROLA - 1] !== 'Vráceno') fronta.push(String(r[DK.DOKLAD - 1]));
      const pred = String(r[DK.UPOZORNENI - 1] || ''), predZ = r[DK.ZAVAZNOST - 1];
      if (!pred || /^Vyřešeno: /.test(pred)) return;
      const dvojice = m => m && podle.has(m[1]) ? [udajeZRadku_(r), udajeZRadku_(podle.get(m[1]))] : null;
      let texty = pred.split('; ');
      if (stav === 'Duplicita') {
        // Už vyřazené se samy nevracejí (mohla je vyřadit účetní) – jen se označí k prověření
        const d = dvojice(/stejný doklad už je jako (D\d+)/.exec(pred));
        if (d && !(d[0].otisk && d[0].otisk === d[1].otisk) && shodaDodavatele_(d[0], d[1]) === 'jiny')
          texty.push('Duplicita k prověření – dodavatel se od původního dokladu liší');
      } else {
        texty = texty.filter(t => {
          if (t === 'Chybí datum zdanitelného plnění (DUZP)' || t === 'Chybí sazba a výše DPH') return false;
          const d = dvojice(/^Možná duplicita s (D\d+)$/.exec(t));
          return !(d && porovnejDoklady_(d[0], d[1]) === null);
        });
      }
      r[DK.UPOZORNENI - 1] = texty.join('; ');
      if (r[DK.UPOZORNENI - 1] === pred) return;
      if (stav === 'Hotovo' && r[DK.KONTROLA - 1] !== 'Vráceno') prepocitejUpozorneni_(r, {});
      dk.getRange(i + 2, DK.UPOZORNENI).setValue(r[DK.UPOZORNENI - 1]);
      if (r[DK.ZAVAZNOST - 1] !== predZ) dk.getRange(i + 2, DK.ZAVAZNOST).setValue(r[DK.ZAVAZNOST - 1]);
      zmena = true;
    });
    if (fronta.length) props.setProperty('DOSLO_FRONTA', fronta.slice(-1000).reverse().join(','));   // nejnovější první
    if (zmena) mesiceZastarale_();
  }
  props.setProperty('MIGRACE', '6');
}
