// --- WebForms.js ---
//
// Receives the two forms on thermoclinics.nl (waiting list and group request)
// and adds them to the central Sheet this script is bound to.
// Belongs in the ThermoClinicEventsAdmin project, next to Constants.js and Utils.js;
// uses EMAIL_SENDER_ALIAS, FALLBACK_EMAIL_SENDER_NAME, logMessage and flushLogs from there.
// Setup and deployment as a web app: see README.md in this folder
// (thermoclinics-site/apps-script/).
//
// One tab per form, created automatically on the first submission:
//   - "Wachtlijst":       Tijdstip, Naam, E-mail, Voorkeurslocatie, Taal
//   - "Groepsaanvragen":  Tijdstip, Naam, E-mail, Club of organisatie, Aantal deelnemers, Taal
// Each group request sends an email to WEBFORMS_NOTIFY_EMAIL, from EMAIL_SENDER_ALIAS
// when available; replying goes straight to the requester.
//
// All names in this file (except doPost and doGet, which Google requires) start with
// WEBFORMS or webforms, so they don't clash with the rest of the project.

// Who gets an email for each group request. Empty ('') = no email.
const WEBFORMS_NOTIFY_EMAIL = 'info@thermoclinics.nl';

const WEBFORMS = {
  wachtlijst: {
    tab: 'Wachtlijst',
    headers: ['Tijdstip', 'Naam', 'E-mail', 'Voorkeurslocatie', 'Taal'],
  },
  groep: {
    tab: 'Groepsaanvragen',
    headers: ['Tijdstip', 'Naam', 'E-mail', 'Club of organisatie', 'Aantal deelnemers', 'Taal'],
  },
};

// Minimum milliseconds between loading the page and submitting.
// Anything faster is almost always a bot.
const WEBFORMS_MIN_FILL_MS = 3000;

function doPost(e) {
  const p = (e && e.parameter) || {};
  const form = WEBFORMS[p.type];
  if (!form) return webformsJson({ ok: false, error: 'type' });

  // Spam: the hidden "website" field is filled in, or the form was sent too
  // quickly. Pretend it worked, so a bot learns nothing.
  if (p.website || !(Number(p.t) >= WEBFORMS_MIN_FILL_MS)) return webformsJson({ ok: true });

  const name = webformsClean(p.name, 100);
  const email = webformsClean(p.email, 200).toLowerCase();
  const club = webformsClean(p.club, 150);
  const location = webformsClean(p.location, 100);
  const count = webformsClean(p.count, 6).replace(/[^0-9]/g, '');
  const lang = webformsClean(p.lang, 5);
  if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return webformsJson({ ok: false, error: 'invalid' });
  }

  // Store the same submission (form + email) only once within 10 minutes.
  const cache = CacheService.getScriptCache();
  const key = 'webforms:' + p.type + ':' + email;
  if (cache.get(key)) return webformsJson({ ok: true });

  const row = p.type === 'groep'
    ? [new Date(), name, email, club, count ? Number(count) : '', lang]
    : [new Date(), name, email, location, lang];

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(form.tab);
    if (!sheet) {
      sheet = ss.insertSheet(form.tab);
      sheet.appendRow(form.headers);
      sheet.setFrozenRows(1);
    }
    sheet.appendRow(row.map(webformsSafeCell));
  } catch (err) {
    logMessage(`WebForms FOUT bij opslaan (${form.tab}, ${email}): ${err}`);
    flushLogs();
    return webformsJson({ ok: false, error: 'save' });
  } finally {
    lock.releaseLock();
  }
  cache.put(key, '1', 600);

  if (p.type === 'groep' && WEBFORMS_NOTIFY_EMAIL) {
    try {
      const options = { name: FALLBACK_EMAIL_SENDER_NAME, replyTo: email };
      if (GmailApp.getAliases().includes(EMAIL_SENDER_ALIAS)) options.from = EMAIL_SENDER_ALIAS;
      GmailApp.sendEmail(
        WEBFORMS_NOTIFY_EMAIL,
        'Groepsclinic aangevraagd: ' + (club || name),
        'Nieuwe aanvraag via de website:\n\n'
          + 'Naam: ' + name + '\n'
          + 'E-mail: ' + email + '\n'
          + 'Club of organisatie: ' + (club || '-') + '\n'
          + 'Aantal deelnemers: ' + (count || '-') + '\n'
          + 'Taal van de pagina: ' + (lang || '-') + '\n\n'
          + 'Beantwoord deze mail om direct te reageren. '
          + 'Alle aanvragen staan in het tabblad "' + form.tab + '".',
        options
      );
    } catch (err) {
      // The request is already in the Sheet; a failed notification must not bother the visitor.
      logMessage(`WebForms WAARSCHUWING: melding groepsaanvraag (${email}) niet verstuurd: ${err}`);
    }
  }

  logMessage(`WebForms: ${form.tab} + ${email}`);
  flushLogs();
  return webformsJson({ ok: true });
}

// Opening the web app URL in a browser: just shows that it works.
function doGet() {
  return ContentService.createTextOutput('ThermoClinics formulieren: actief.');
}

function webformsClean(value, max) {
  return String(value || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
}

// Text starting with = + - or @ could be read as a formula by Sheets.
function webformsSafeCell(value) {
  return (typeof value === 'string' && /^[=+\-@]/.test(value)) ? "'" + value : value;
}

function webformsJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
