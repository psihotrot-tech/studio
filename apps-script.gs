/**
 * Pozivnica Studio – prijem potvrda dolaska i e-mail podsetnik 7 dana pre događaja.
 * Jedna skripta radi za SVE pozivnice: svaka pozivnica dobija svoj list (po slug-u).
 *
 * Postavljanje (jednom):
 * 1. Napravi novu Google tabelu, npr. „Pozivnice – odgovori“.
 * 2. Proširenja (Extensions) → Apps Script. Obriši postojeći kod i nalepi ovaj fajl. Sačuvaj.
 * 3. U padajućem meniju funkcija izaberi „postaviOkidac“ i klikni Pokreni (Run). Odobri pristup.
 * 4. Primeni (Deploy) → Novo primenjivanje (New deployment) → tip „Web aplikacija“ (Web app):
 *      Izvršava kao: Ja (Me) · Ko ima pristup: Bilo ko (Anyone) → Primeni.
 * 5. Kopiraj URL koji se završava na /exec i upiši ga u Studio pod „Adresa za odgovore“.
 */

const TZ = 'Europe/Belgrade';
const DANA_PRE = 7;
const DOGADJAJI = 'Događaji';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const slug = String(d.slug || 'pozivnica').slice(0, 90);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // list sa odgovorima za ovu pozivnicu
    let sh = ss.getSheetByName(slug);
    if (!sh) {
      sh = ss.insertSheet(slug);
      sh.appendRow(['Vreme', 'Ime i prezime', 'Telefon', 'E-mail', 'Dolazi', 'Broj osoba', 'Posebna ishrana', 'Poruka']);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, 8).setFontWeight('bold');
    }
    sh.appendRow([new Date(), d.ime || '', "'" + (d.telefon || ''), d.email || '', d.dolazi || '', Number(d.broj) || 0, d.ishrana || '', d.poruka || '']);

    // pregled svih događaja
    let ev = ss.getSheetByName(DOGADJAJI);
    if (!ev) {
      ev = ss.insertSheet(DOGADJAJI, 0);
      ev.appendRow(['Slug', 'Događaj', 'Datum', 'Link', 'Podsetnik', 'Podsetnik poslat', 'Ukupno dolazi (osoba)', 'Odgovora']);
      ev.setFrozenRows(1);
      ev.getRange(1, 1, 1, 8).setFontWeight('bold');
    }
    const rows = ev.getDataRange().getValues();
    let r = rows.findIndex((x, i) => i > 0 && x[0] === slug) + 1;
    if (r === 0) { ev.appendRow([slug]); r = ev.getLastRow(); }
    const odg = sh.getDataRange().getValues().slice(1);
    const ukupno = odg.filter(x => x[4] === 'DA').reduce((s, x) => s + (Number(x[5]) || 0), 0);
    ev.getRange(r, 2, 1, 3).setValues([[d.dogadjaj || '', d.datum ? new Date(d.datum) : '', d.link || '']]);
    ev.getRange(r, 5).setValue(d.podsetnik === 'DA' ? 'DA' : 'NE');
    ev.getRange(r, 7, 1, 2).setValues([[ukupno, odg.length]]);

    return ContentService.createTextOutput('OK');
  } catch (err) {
    return ContentService.createTextOutput('GREŠKA: ' + err);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Pozivnica Studio radi.');
}

/** Pokreće se jednom dnevno (oko 10h) i šalje podsetnike 7 dana pre događaja. */
function posaljiPodsetnike() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ev = ss.getSheetByName(DOGADJAJI);
  if (!ev) return;
  const rows = ev.getDataRange().getValues();
  const sada = new Date();
  for (let i = 1; i < rows.length; i++) {
    const [slug, naziv, datum, link, podsetnik, poslat] = rows[i];
    if (podsetnik !== 'DA' || poslat || !(datum instanceof Date)) continue;
    const dana = (datum - sada) / 86400000;
    if (dana > DANA_PRE || dana < 1) continue;   // šalje kad ostane 7 dana ili manje (ako je okidač propustio dan)

    const sh = ss.getSheetByName(String(slug));
    if (!sh) continue;
    const vidjeni = {};
    const gosti = sh.getDataRange().getValues().slice(1)
      .filter(x => x[4] === 'DA' && /\S+@\S+\.\S+/.test(String(x[3])))
      .filter(x => { const k = String(x[3]).toLowerCase().trim(); if (vidjeni[k]) return false; vidjeni[k] = 1; return true; });

    const kada = Utilities.formatDate(datum, TZ, "dd.MM.yyyy. 'u' HH:mm");
    let poslato = 0;
    for (const g of gosti) {
      if (MailApp.getRemainingDailyQuota() < 1) break;
      const ime = String(g[1]).split(' ')[0] || '';
      MailApp.sendEmail({
        to: String(g[3]).trim(),
        subject: 'Podsetnik: ' + naziv + ' je za ' + Math.round(dana) + ' dana',
        htmlBody:
          '<div style="font-family:Georgia,serif;font-size:16px;line-height:1.6;color:#3a1820">' +
          '<p>Dragi/a ' + ime + ',</p>' +
          '<p>sa radošću Vas podsećamo: <b>' + naziv + '</b> je <b>' + kada + '</b>.</p>' +
          '<p>Program dana, lokacije i mapu pogledajte u pozivnici:<br><a href="' + link + '">' + link + '</a></p>' +
          '<p>Vidimo se!</p></div>',
        name: String(naziv)
      });
      poslato++;
    }
    ev.getRange(i + 1, 6).setValue(Utilities.formatDate(sada, TZ, 'dd.MM.yyyy. HH:mm') + ' · poslato: ' + poslato);
  }
}

/** Pokreni JEDNOM ručno: pravi dnevni okidač za posaljiPodsetnike. */
function postaviOkidac() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'posaljiPodsetnike')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('posaljiPodsetnike').timeBased().everyDays(1).atHour(10).inTimezone(TZ).create();
}
