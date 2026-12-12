/**
 * Magic-link confirmation for the open-letter signatures.
 *
 * Runs as a Google Apps Script bound to the Google Sheet that Tally's
 * Google Sheets integration writes submissions into. No secrets live in this
 * file; the signing key is generated on first run and kept in Script Properties.
 *
 *  - sendPendingConfirmations(): time-driven trigger (every minute). Emails every
 *    new signer a link  SITE_URL?confirm=<Submission ID>&t=<HMAC>#<lang>.
 *  - doGet(): web app called by the letter page when that link is opened.
 *    Checks the HMAC, stamps "Confirmed at" in the sheet and answers with JSON.
 *
 * Setup: see signing/README.md.
 */

var SITE_URL = 'https://swiss-academia-on-ai-risks.github.io/';
var SENDER_NAME = 'Open Letter from Swiss Academia on AI Risk';
var REPLY_TO = ''; // optional, e.g. a contact address of the organisers

var COL_SENT = 'Confirmation email sent';
var COL_CONFIRMED = 'Confirmed at';

// ---------------------------------------------------------------- one-off setup

/** Run once by hand from the editor: creates the key, the columns and the trigger. */
function setup() {
  secret_();
  var sheet = sheet_();
  ensureColumn_(sheet, COL_SENT);
  ensureColumn_(sheet, COL_CONFIRMED);
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendPendingConfirmations') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendPendingConfirmations').timeBased().everyMinutes(1).create();
}

// ---------------------------------------------------------------- sending

function sendPendingConfirmations() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var sheet = sheet_();
    var cols = columns_(sheet);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    var rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var id = String(r[cols.id] || '').trim();
      var email = String(r[cols.email] || '').trim();
      if (!id || !email || r[cols.sent]) continue;
      if (MailApp.getRemainingDailyQuota() < 1) break; // continue tomorrow
      sendMail_(signer_(r, cols), id);
      sheet.getRange(i + 2, cols.sent + 1).setValue(new Date());
      SpreadsheetApp.flush();
    }
  } finally {
    lock.releaseLock();
  }
}

/** What the signer submitted, read from one sheet row. */
function signer_(r, cols) {
  function str(c) { return c >= 0 ? String(r[c] == null ? '' : r[c]).trim() : ''; }
  function yes(c) { return c >= 0 && (r[c] === true || /^true$/i.test(String(r[c]))); }
  var lang = str(cols.lang);
  return {
    email: str(cols.email),
    first: str(cols.first),
    name: (str(cols.first) + ' ' + str(cols.last)).trim(),
    statement: str(cols.statement),
    listing: yes(cols.listing),
    media: yes(cols.media),
    lang: TEXT[lang] ? lang : 'en'
  };
}

/** The signer's answers as [label, value] pairs, in their language. */
function summary_(p, t) {
  var rows = [
    [t.sName, p.name],
    [t.sEmail, p.email],
    [t.sListing, p.listing ? t.listingYes : t.listingNo],
    [t.sMedia, p.media ? t.mediaYes : t.mediaNo]
  ];
  if (p.statement) rows.push([t.sStatement, p.statement]);
  return rows;
}

function sendMail_(p, id) {
  var t = TEXT[p.lang];
  var email = p.email;
  var link = SITE_URL + '?confirm=' + encodeURIComponent(id) + '&t=' + token_(id) + '#' + p.lang;
  var greeting = t.hello(p.first);
  var rows = summary_(p, t);
  var bodySummary = rows.map(function (x) { return x[0] + ': ' + x[1]; }).join('\n');
  var htmlSummary =
    '<table style="border-collapse:collapse;margin:8px 0 4px;font-size:15px">' +
    rows.map(function (x) {
      return '<tr><td style="padding:4px 16px 4px 0;color:#6c757d;vertical-align:top;white-space:nowrap">' + esc_(x[0]) +
        '</td><td style="padding:4px 0;vertical-align:top">' + esc_(x[1]).replace(/\n/g, '<br>') + '</td></tr>';
    }).join('') + '</table>';
  var body = greeting + '\n\n' + t.intro + '\n\n' + t.summaryIntro + '\n\n' + bodySummary + '\n\n' +
    t.wrong + '\n\n' + link + '\n\n' + t.ignore + '\n\n' + t.bye;
  var html =
    '<div style="font-family:Georgia,\'Times New Roman\',serif;font-size:16px;line-height:1.5;color:#212529;max-width:560px">' +
    '<p>' + esc_(greeting) + '</p><p>' + esc_(t.intro) + '</p>' +
    '<p style="margin-bottom:0">' + esc_(t.summaryIntro) + '</p>' + htmlSummary +
    '<p style="font-size:14px;color:#6c757d">' + esc_(t.wrong) + '</p>' +
    '<p style="margin:28px 0"><a href="' + link + '" style="background:#212529;color:#fff;text-decoration:none;padding:12px 28px;border-radius:6px;display:inline-block">' +
    esc_(t.button) + '</a></p>' +
    '<p style="font-size:13px;color:#6c757d">' + esc_(t.fallback) + '<br><a href="' + link + '" style="color:#6c757d;word-break:break-all">' + link + '</a></p>' +
    '<p>' + esc_(t.ignore) + '</p><p>' + esc_(t.bye).replace(/\n/g, '<br>') + '</p></div>';
  var opts = { to: email, subject: t.subject, body: body, htmlBody: html, name: SENDER_NAME };
  if (REPLY_TO) opts.replyTo = REPLY_TO;
  MailApp.sendEmail(opts);
}

/**
 * Run by hand from the editor: emails yourself (the script owner) the confirmation
 * email for the first signer in the sheet, to check how it looks. Does not mark anything as sent.
 */
function sendPreviewToMe() {
  var sheet = sheet_();
  var cols = columns_(sheet);
  var r = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
  var p = signer_(r, cols);
  p.email = SpreadsheetApp.getActiveSpreadsheet().getOwner().getEmail();
  sendMail_(p, String(r[cols.id]).trim());
}

// ---------------------------------------------------------------- confirming

function doGet(e) {
  var id = String((e.parameter && e.parameter.id) || '');
  var t = String((e.parameter && e.parameter.t) || '');
  var ok = false;
  if (id && t && t === token_(id)) {
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var sheet = sheet_();
      var cols = columns_(sheet);
      var ids = sheet.getRange(2, cols.id + 1, Math.max(sheet.getLastRow() - 1, 1), 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]).trim() === id) {
          var cell = sheet.getRange(i + 2, cols.confirmed + 1);
          if (!cell.getValue()) cell.setValue(new Date());
          ok = true;
          break;
        }
      }
    } finally {
      lock.releaseLock();
    }
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: ok }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------- helpers

function sheet_() {
  // Tally writes into the first sheet of the spreadsheet this script is bound to.
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

function ensureColumn_(sheet, name) {
  var header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (header.indexOf(name) < 0) sheet.getRange(1, sheet.getLastColumn() + 1).setValue(name);
}

function columns_(sheet) {
  var header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  function find(re) {
    for (var i = 0; i < header.length; i++) if (re.test(header[i])) return i;
    return -1;
  }
  var cols = {
    id: find(/^submission id$/i),
    first: find(/^first name/i),
    last: find(/^last name/i),
    statement: find(/^why are you signing/i),
    listing: find(/^public listing \(/i), // Tally's TRUE/FALSE column for the checkbox
    media: find(/^media contact \(/i),
    email: find(/e-?mail/i),
    lang: find(/^lang$/i),
    sent: header.indexOf(COL_SENT),
    confirmed: header.indexOf(COL_CONFIRMED)
  };
  ['id', 'email', 'sent', 'confirmed'].forEach(function (k) {
    if (cols[k] < 0) throw new Error('Column for "' + k + '" not found in the sheet header. Did you run setup()?');
  });
  return cols;
}

function secret_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('HMAC_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('HMAC_SECRET', s);
  }
  return s;
}

function token_(id) {
  var mac = Utilities.computeHmacSha256Signature(id, secret_());
  return Utilities.base64EncodeWebSafe(mac).replace(/=+$/, '').slice(0, 32);
}

function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// ---------------------------------------------------------------- texts

var TEXT = {
  en: {
    subject: 'Please confirm your signature: Open Letter on AI Risk',
    hello: function (n) { return n ? 'Dear ' + n + ',' : 'Hello,'; },
    intro: 'Thank you for signing the Open Letter from Swiss Academia on AI Risk. Please check your details below and confirm your signature by clicking the button. Your signature is only counted and published once it is confirmed.',
    summaryIntro: 'You are confirming the following:',
    sName: 'Name',
    sEmail: 'Email',
    sListing: 'Public listing',
    sMedia: 'Media contact',
    sStatement: 'Statement',
    listingYes: 'Yes, listed publicly as a signatory',
    listingNo: 'No, not listed publicly',
    mediaYes: 'Yes, journalists may contact me',
    mediaNo: 'No',
    wrong: 'If anything here is wrong, please do not confirm. Reply to this email instead and we will correct it.',
    button: 'Confirm my signature',
    fallback: 'If the button does not work, open this link:',
    ignore: 'If you did not sign the letter, you can ignore this email.',
    bye: 'Best regards,\nTill Wenke, Matias Castillo and Philipp Siegert'
  },
  de: {
    subject: 'Bitte bestätigen Sie Ihre Unterschrift: Offener Brief zu KI-Risiken',
    hello: function (n) { return n ? 'Guten Tag ' + n + ',' : 'Guten Tag,'; },
    intro: 'Vielen Dank, dass Sie den offenen Brief aus der Schweizer Wissenschaft zu den Risiken von KI unterzeichnet haben. Bitte prüfen Sie Ihre Angaben unten und bestätigen Sie Ihre Unterschrift mit einem Klick auf die Schaltfläche. Erst nach der Bestätigung wird Ihre Unterschrift gezählt und veröffentlicht.',
    summaryIntro: 'Sie bestätigen Folgendes:',
    sName: 'Name',
    sEmail: 'E-Mail',
    sListing: 'Öffentliche Nennung',
    sMedia: 'Medienkontakt',
    sStatement: 'Statement',
    listingYes: 'Ja, öffentlich als Unterzeichner:in genannt',
    listingNo: 'Nein, nicht öffentlich genannt',
    mediaYes: 'Ja, Journalist:innen dürfen mich kontaktieren',
    mediaNo: 'Nein',
    wrong: 'Falls etwas nicht stimmt, bestätigen Sie bitte nicht, sondern antworten Sie auf diese E-Mail. Wir korrigieren es dann.',
    button: 'Unterschrift bestätigen',
    fallback: 'Falls die Schaltfläche nicht funktioniert, öffnen Sie diesen Link:',
    ignore: 'Falls Sie den Brief nicht unterzeichnet haben, können Sie diese E-Mail ignorieren.',
    bye: 'Freundliche Grüsse\nTill Wenke, Matias Castillo und Philipp Siegert'
  },
  fr: {
    subject: 'Veuillez confirmer votre signature : lettre ouverte sur les risques de l’IA',
    hello: function (n) { return n ? 'Bonjour ' + n + ',' : 'Bonjour,'; },
    intro: 'Merci d’avoir signé la lettre ouverte du corps académique suisse sur les risques liés à l’IA. Veuillez vérifier vos informations ci-dessous et confirmer votre signature en cliquant sur le bouton. Votre signature ne sera comptabilisée et publiée qu’après confirmation.',
    summaryIntro: 'Vous confirmez les informations suivantes :',
    sName: 'Nom',
    sEmail: 'E-mail',
    sListing: 'Mention publique',
    sMedia: 'Contact médias',
    sStatement: 'Déclaration',
    listingYes: 'Oui, mention publique comme signataire',
    listingNo: 'Non, pas de mention publique',
    mediaYes: 'Oui, les journalistes peuvent me contacter',
    mediaNo: 'Non',
    wrong: 'Si quelque chose est incorrect, veuillez ne pas confirmer et répondre plutôt à cet e-mail ; nous le corrigerons.',
    button: 'Confirmer ma signature',
    fallback: 'Si le bouton ne fonctionne pas, ouvrez ce lien :',
    ignore: 'Si vous n’avez pas signé la lettre, vous pouvez ignorer cet e-mail.',
    bye: 'Meilleures salutations,\nTill Wenke, Matias Castillo et Philipp Siegert'
  },
  it: {
    subject: 'La preghiamo di confermare la sua firma: lettera aperta sui rischi dell’IA',
    hello: function (n) { return n ? 'Gentile ' + n + ',' : 'Buongiorno,'; },
    intro: 'Grazie per aver firmato la lettera aperta del mondo accademico svizzero sui rischi dell’IA. La preghiamo di verificare i suoi dati qui sotto e di confermare la firma cliccando sul pulsante. La firma viene conteggiata e pubblicata solo dopo la conferma.',
    summaryIntro: 'Sta confermando quanto segue:',
    sName: 'Nome',
    sEmail: 'E-mail',
    sListing: 'Menzione pubblica',
    sMedia: 'Contatto media',
    sStatement: 'Dichiarazione',
    listingYes: 'Sì, menzione pubblica come firmatario/a',
    listingNo: 'No, nessuna menzione pubblica',
    mediaYes: 'Sì, i giornalisti possono contattarmi',
    mediaNo: 'No',
    wrong: 'Se qualcosa non è corretto, non confermi, ma risponda a questa e-mail: provvederemo a correggere.',
    button: 'Conferma la firma',
    fallback: 'Se il pulsante non funziona, apra questo link:',
    ignore: 'Se non ha firmato la lettera, può ignorare questa e-mail.',
    bye: 'Cordiali saluti,\nTill Wenke, Matias Castillo e Philipp Siegert'
  }
};
