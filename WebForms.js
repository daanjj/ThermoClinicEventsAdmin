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
//   - "Wachtlijst":       Tijdstip, Naam, E-mail, Voorkeurslocatie, Taal, Telefoonnr
//   - "Groepsaanvragen":  Tijdstip, Naam, E-mail, Club of organisatie, Aantal deelnemers, Taal,
//                         Voorkeurslocatie, Telefoonnr
// A column added here later (always at the end) gets its header in an existing tab automatically.
// Each group request sends an email to WEBFORMS_NOTIFY_EMAIL, from EMAIL_SENDER_ALIAS
// when available; replying goes straight to the requester.
// Everyone who submits a form gets a confirmation email in the page language (nl, en or fr),
// from the same alias; replying to it reaches info@thermoclinics.nl.
//
// All names in this file (except doPost and doGet, which Google requires) start with
// WEBFORMS or webforms, so they don't clash with the rest of the project.

// Who gets an email for each group request. Empty ('') = no email.
const WEBFORMS_NOTIFY_EMAIL = 'info@thermoclinics.nl';

const WEBFORMS = {
  wachtlijst: {
    tab: 'Wachtlijst',
    headers: ['Tijdstip', 'Naam', 'E-mail', 'Voorkeurslocatie', 'Taal', 'Telefoonnr'],
  },
  groep: {
    tab: 'Groepsaanvragen',
    headers: ['Tijdstip', 'Naam', 'E-mail', 'Club of organisatie', 'Aantal deelnemers', 'Taal',
      'Voorkeurslocatie', 'Telefoonnr'],
  },
};

// Confirmation email to the visitor, per form. false = don't send.
const WEBFORMS_CONFIRM = { wachtlijst: true, groep: true };

// At most this many confirmation emails per day, so the form can't be abused to send
// mail from info@ to many addresses. Signups beyond this are still stored.
const WEBFORMS_CONFIRM_DAILY_MAX = 100;

// Script property that holds today's count of confirmation emails.
const WEBFORMS_CONFIRM_COUNT_PROP = 'WEBFORMS_CONFIRM_COUNT';

// Texts of the confirmation emails. {name}, {location}, {club} and {count} are filled in;
// a details line is left out when its value is empty or doesn't look plain.
const WEBFORMS_CONFIRM_MAIL = {
  groep: {
    nl: {
      subject: 'Je aanvraag voor een groepsclinic',
      hello: 'Hoi {name},',
      helloAnon: 'Hoi,',
      body: 'Bedankt voor je aanvraag voor een ThermoClinic voor je groep. We nemen binnen een paar '
        + 'werkdagen contact met je op om datum, tijd en locatie af te stemmen.',
      details: ['Club of organisatie: {club}', 'Aantal deelnemers: {count}', 'Voorkeurslocatie: {location}'],
      reply: 'Wil je alvast iets aanvullen, zoals een voorkeursdatum of -plek? Beantwoord dan deze mail.',
      replyWithLocation: 'Wil je alvast iets aanvullen, zoals een voorkeursdatum? Beantwoord dan deze mail.',
      bye: 'Sportieve groet,\nThermoClinics',
    },
    en: {
      subject: 'Your group clinic request',
      hello: 'Hi {name},',
      helloAnon: 'Hi,',
      body: 'Thanks for requesting a ThermoClinic for your group. We\'ll get in touch within a few '
        + 'working days to agree on a date, time and location.',
      details: ['Club or organisation: {club}', 'Number of participants: {count}', 'Preferred location: {location}'],
      reply: 'Anything to add, such as a preferred date or place? Just reply to this email.',
      replyWithLocation: 'Anything to add, such as a preferred date? Just reply to this email.',
      bye: 'Kind regards,\nThermoClinics',
    },
    fr: {
      subject: 'Ta demande de clinic de groupe',
      hello: 'Bonjour {name},',
      helloAnon: 'Bonjour,',
      body: 'Merci pour ta demande de ThermoClinic pour ton groupe. Nous te contacterons d\'ici '
        + 'quelques jours ouvrables pour convenir d\'une date, d\'un horaire et d\'un lieu.',
      details: ['Club ou organisation : {club}', 'Nombre de participants : {count}', 'Lieu préféré : {location}'],
      reply: 'Tu veux ajouter quelque chose, comme une date ou un lieu de préférence ? Réponds simplement à ce courriel.',
      replyWithLocation: 'Tu veux ajouter quelque chose, comme une date préférée ? Réponds simplement à ce courriel.',
      bye: 'Sportivement,\nThermoClinics',
    },
  },
  wachtlijst: {
    nl: {
      subject: 'Je staat op de wachtlijst van ThermoClinics',
      hello: 'Hoi {name},',
      helloAnon: 'Hoi,',
      body: 'Bedankt voor je aanmelding. Je staat op de wachtlijst en hoort het als eerste '
        + 'zodra er nieuwe open ThermoClinics gepland staan.',
      details: ['Je voorkeurslocatie: {location}'],
      agenda: 'De datums die al gepland staan vind je op https://thermoclinics.nl/#data',
      reply: 'Heb je een vraag, of wil je van de wachtlijst af? Beantwoord dan gewoon deze mail.',
      bye: 'Sportieve groet,\nThermoClinics',
    },
    en: {
      subject: 'You\'re on the ThermoClinics waiting list',
      hello: 'Hi {name},',
      helloAnon: 'Hi,',
      body: 'Thanks for signing up. You\'re on the waiting list and will be the first to hear '
        + 'when new open ThermoClinics are scheduled.',
      details: ['Your preferred location: {location}'],
      agenda: 'Dates that are already scheduled are on https://thermoclinics.nl/en/#data',
      reply: 'Any questions, or want to be taken off the list? Just reply to this email.',
      bye: 'Kind regards,\nThermoClinics',
    },
    fr: {
      subject: 'Tu es sur la liste d\'attente de ThermoClinics',
      hello: 'Bonjour {name},',
      helloAnon: 'Bonjour,',
      body: 'Merci pour ton inscription. Tu es sur la liste d\'attente et nous te préviendrons '
        + 'en priorité dès que de nouvelles ThermoClinics ouvertes seront programmées.',
      details: ['Ton lieu préféré : {location}'],
      agenda: 'Les dates déjà programmées sont sur https://thermoclinics.nl/fr/#data',
      reply: 'Une question, ou tu veux être retiré(e) de la liste ? Réponds simplement à ce courriel.',
      bye: 'Sportivement,\nThermoClinics',
    },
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
  // Stored as text, so Sheets keeps a leading 0 or + ("0612345678", "+31 6...").
  const phone = webformsClean(p.phone, 30);
  const phoneCell = phone ? "'" + phone : '';
  const count = webformsClean(p.count, 40);   // free text, e.g. "10?" or "about 15"
  const lang = webformsClean(p.lang, 5);
  if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return webformsJson({ ok: false, error: 'invalid' });
  }

  // Store the same submission (form + email) only once within 10 minutes.
  const cache = CacheService.getScriptCache();
  const key = 'webforms:' + p.type + ':' + email;
  if (cache.get(key)) return webformsJson({ ok: true });

  const row = p.type === 'groep'
    ? [new Date(), name, email, club, count, lang, location, phoneCell]
    : [new Date(), name, email, location, lang, phoneCell];

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(form.tab);
    if (!sheet) {
      sheet = ss.insertSheet(form.tab);
      sheet.appendRow(form.headers);
      sheet.setFrozenRows(1);
    } else if (sheet.getLastColumn() < form.headers.length) {
      // Tab made by an older version: add the headers of the new columns.
      const from = sheet.getLastColumn() + 1;
      sheet.getRange(1, from, 1, form.headers.length - from + 1)
        .setValues([form.headers.slice(from - 1)]);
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
          + 'Telefoonnummer: ' + (phone || '-') + '\n'
          + 'Club of organisatie: ' + (club || '-') + '\n'
          + 'Aantal deelnemers: ' + (count || '-') + '\n'
          + 'Voorkeurslocatie: ' + (location || '-') + '\n'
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

  if (WEBFORMS_CONFIRM[p.type]) {
    webformsSendConfirmation(p.type, email, lang, { name, location, club, count });
  }

  logMessage(`WebForms: ${form.tab} + ${email}`);
  flushLogs();
  return webformsJson({ ok: true });
}

// Opening the web app URL in a browser: just shows that it works.
function doGet() {
  return ContentService.createTextOutput('ThermoClinics formulieren: actief.');
}

// Confirmation to the visitor. Values are only repeated in the email when they look like a
// plain name, place or number (no dots, slashes or @), so the form can't be used to send
// links or other text from our address.
function webformsSendConfirmation(type, email, lang, values) {
  try {
    // The count is kept in a script property as "yyyyMMdd:count" (Amsterdam date), so it
    // lasts the whole day and starts again at midnight. The cache can't do this: its
    // entries expire after at most 6 hours.
    const today = Utilities.formatDate(new Date(), 'Europe/Amsterdam', 'yyyyMMdd');
    const props = PropertiesService.getScriptProperties();
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    let sent;
    try {
      const stored = (props.getProperty(WEBFORMS_CONFIRM_COUNT_PROP) || '').split(':');
      sent = stored[0] === today ? Number(stored[1]) || 0 : 0;
      if (sent < WEBFORMS_CONFIRM_DAILY_MAX) {
        props.setProperty(WEBFORMS_CONFIRM_COUNT_PROP, today + ':' + (sent + 1));
      }
    } finally {
      lock.releaseLock();
    }
    if (sent >= WEBFORMS_CONFIRM_DAILY_MAX) {
      logMessage(`WebForms WAARSCHUWING: daglimiet bevestigingsmails bereikt, geen mail aan ${email}`);
      return;
    }

    const texts = WEBFORMS_CONFIRM_MAIL[type];
    const m = texts[lang] || texts.nl;
    const plain = /^[\p{L}\p{N}][\p{L}\p{N} &'’()?~,+\-]{0,59}$/u;
    const safe = {};
    Object.keys(values).forEach(k => { safe[k] = plain.test(values[k]) ? values[k] : ''; });
    const firstName = /\p{L}/u.test(safe.name) ? safe.name.split(' ')[0] : '';

    const lines = [firstName ? m.hello.replace('{name}', firstName) : m.helloAnon, '', m.body];
    const details = m.details
      .map(line => {
        const k = (line.match(/\{(\w+)\}/) || [])[1];
        return safe[k] ? line.replace('{' + k + '}', safe[k]) : '';
      })
      .filter(Boolean);
    if (details.length) lines.push('', ...details);
    if (m.agenda) lines.push('', m.agenda);
    // Don't ask for a preferred place when one was already given.
    const reply = (values.location && m.replyWithLocation) || m.reply;
    lines.push('', reply, '', m.bye);

    const options = { name: FALLBACK_EMAIL_SENDER_NAME };
    if (GmailApp.getAliases().includes(EMAIL_SENDER_ALIAS)) options.from = EMAIL_SENDER_ALIAS;
    else options.replyTo = EMAIL_SENDER_ALIAS;
    GmailApp.sendEmail(email, m.subject, lines.join('\n'), options);
  } catch (err) {
    // The submission is already in the Sheet; a failed confirmation must not bother the visitor.
    logMessage(`WebForms WAARSCHUWING: bevestiging ${type} (${email}) niet verstuurd: ${err}`);
  }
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
