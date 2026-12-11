/**
 * Βριλησσιακός Α.Ο. – Παραλαβή ψηφιακών αιτήσεων εγγραφής
 *
 * Ζει μέσα σε Google Sheet της ομάδας και δημοσιεύεται ως Web app
 * («Εκτέλεση ως: Εγώ», «Πρόσβαση: Οποιοσδήποτε»).
 * Κάθε αίτηση γράφεται ως γραμμή στο φύλλο «Αιτήσεις», με την υπογραφή μέσα στο κελί,
 * και αποθηκεύεται ως PDF στον φάκελο «Αιτήσεις Εγγραφής» στο Drive της ομάδας.
 *
 * Ο κωδικός ασφαλείας δημιουργείται αυτόματα. Η σύνδεση του tablet γίνεται από το μενού
 * «Εγγραφές → Σύνδεση tablet» του Sheet, χωρίς αλλαγές στον κώδικα.
 */

// Η διεύθυνση όπου φιλοξενείται η εφαρμογή της φόρμας (π.χ. https://eggrafi.vrilissiakos.gr/).
// Αν οριστεί, το παράθυρο σύνδεσης δείχνει QR code για σάρωση από το tablet.
const APP_URL = 'https://gs-flipnewmedia.github.io/vrilissiakos-eggrafi/';

const SHEET_NAME = 'Αιτήσεις';
const FOLDER_NAME = 'Αιτήσεις Εγγραφής';

const HEADERS = [
  'Κωδικός', 'Ημ/νία υποβολής', 'Επώνυμο', 'Όνομα', 'Όνομα πατέρα', 'Όνομα μητέρας',
  'Ημ/νία γέννησης', 'Διεύθυνση', 'Περιοχή', 'Τ.Κ.', 'E-mail', 'E-mail 2',
  'Κινητό πατέρα', 'Κινητό μητέρας', 'Κινητό αθλητή/τριας', 'Σταθερό', 'Σχολείο',
  'Συγκατάθεση φωτογραφιών', 'Συναίνεση επεξεργασίας δεδομένων', 'Γονέας / κηδεμόνας',
  'Υπογραφή', 'PDF αίτησης', 'Αρ. μέλους', 'Κάρτα μέλους', 'Κατάσταση κάρτας'
];
const SIGNATURE_COL = HEADERS.indexOf('Υπογραφή') + 1;
const COL = name => HEADERS.indexOf(name) + 1;
const SIGNATURE_RE = /^data:image\/png;base64,[A-Za-z0-9+\/=]+$/;

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json({ ok: false, error: 'bad_request' });
  }
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!secret) return json({ ok: false, error: 'Ανοίξτε το Sheet και επιλέξτε «Εγγραφές → Σύνδεση tablet».' });
  if (body.secret !== secret) return json({ ok: false, error: 'unauthorized' });

  if (body.action === 'ping') return json({ ok: true, sheet: SpreadsheetApp.getActiveSpreadsheet().getName() });
  if (body.action !== 'submit') return json({ ok: false, error: 'unknown_action' });

  let result;
  let appended = false;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet();

    // Αν η αίτηση έχει ήδη καταχωρηθεί (π.χ. επανάληψη μετά από διακοπή σύνδεσης), δεν διπλογράφεται
    const last = sheet.getLastRow();
    if (last > 1) {
      const ids = sheet.getRange(2, 1, last - 1, 1).getValues().flat();
      if (ids.indexOf(body.id) !== -1) return json({ ok: true, id: body.id, duplicate: true });
    }

    const d = body.data || {};
    if (!SIGNATURE_RE.test(body.signature || '')) body.signature = '';
    const pdf = makePdf(body);
    const memberId = nextMemberId();

    sheet.appendRow([
      body.id, fmtDateTime(body.createdAt), d.lastName, d.firstName, d.fatherName, d.motherName,
      fmtDate(d.birthDate), d.street, d.area, d.postalCode, d.email, d.email2,
      d.phoneFather, d.phoneMother, d.phoneAthlete, d.landline, d.school,
      yesNo(d.photoConsent), yesNo(d.dataConsent), d.guardianName,
      '', pdf ? pdf.getUrl() : '',
      memberId, '', wallyConfig() ? CARD.WAIT : ''
    ]);
    appended = true;

    const row = sheet.getLastRow();
    try {
      if (!body.signature) throw new Error('no signature');
      const img = SpreadsheetApp.newCellImage().setSourceUrl(body.signature).setAltTextTitle('Υπογραφή').build();
      sheet.getRange(row, SIGNATURE_COL).setValue(img);
      sheet.setRowHeight(row, 60);
    } catch (err) {
      sheet.getRange(row, SIGNATURE_COL).setValue('(βλ. PDF)');
    }

    result = { ok: true, id: body.id, memberId: memberId, pdfUrl: pdf ? pdf.getUrl() : '' };
  } catch (err) {
    result = { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }

  // Κάρτα μέλους στο WallyPass. Ό,τι δεν ολοκληρωθεί τώρα, το συνεχίζει ο αυτόματος έλεγχος ανά 5 λεπτά.
  if (appended) {
    try { processCards({ wait: true }); } catch (err) { console.error('WallyPass:', err); }
  }
  return json(result);
}

function doGet() {
  return json({ ok: true, service: 'vrilissiakos-registrations' });
}

/* ---------- Μενού & σύνδεση tablet ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Εγγραφές')
    .addItem('Σύνδεση tablet', 'showConnect')
    .addItem('Αλλαγή URL εφαρμογής ιστού', 'resetWebAppUrl')
    .addSeparator()
    .addItem('Ρύθμιση WallyPass (κάρτες μελών)', 'setupWallyPass')
    .addItem('Αποστολή εκκρεμών καρτών τώρα', 'sendPendingCardsNow')
    .addItem('Αποσύνδεση WallyPass', 'disconnectWallyPass')
    .addSeparator()
    .addItem('Νέος κωδικός ασφαλείας (αποσυνδέει τα tablet)', 'resetSecret')
    .addToUi();
}

function getSecret() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('SECRET');
  if (!secret) {
    secret = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    props.setProperty('SECRET', secret);
  }
  return secret;
}

function resetSecret() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('Νέος κωδικός', 'Όλα τα tablet θα αποσυνδεθούν και θα πρέπει να συνδεθούν ξανά. Συνέχεια;', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  PropertiesService.getScriptProperties().deleteProperty('SECRET');
  showConnect();
}

function resetWebAppUrl() {
  PropertiesService.getScriptProperties().deleteProperty('WEBAPP_URL');
  showConnect();
}

// Δέχεται και URL λογαριασμών Google Workspace (…/a/macros/<domain>/s/…/exec)
const WEBAPP_URL_RE = /^https:\/\/script\.google\.com\/(a\/macros\/[^/]+\/|macros\/)s\/[\w-]+\/exec$/;

/**
 * Καλείται από το παράθυρο σύνδεσης. Ελέγχει ότι το URL απαντά χωρίς σύνδεση λογαριασμού
 * (όπως θα το καλέσει το tablet) και το αποθηκεύει.
 * Το ScriptApp.getService().getUrl() δεν χρησιμοποιείται: επιστρέφει το URL της δοκιμαστικής
 * έκδοσης (/dev), που δεν δουλεύει για το tablet.
 */
function saveWebAppUrl(url) {
  url = String(url || '').trim();
  if (/\/dev$/.test(url)) throw new Error('Αυτό είναι το URL δοκιμής (/dev). Χρειάζεται το URL που τελειώνει σε /exec.');
  if (!WEBAPP_URL_RE.test(url)) throw new Error('Το URL πρέπει να είναι της μορφής https://script.google.com/macros/s/…/exec');

  let res;
  try {
    res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  } catch (err) {
    throw new Error('Το URL δεν απαντά: ' + err.message);
  }
  let body = null;
  try { body = JSON.parse(res.getContentText()); } catch (err) { /* σελίδα σύνδεσης ή σφάλματος */ }
  if (!body || !body.ok) {
    const text = res.getContentText();
    if (/accounts\.google\.com|ServiceLogin|signin/i.test(text)) {
      throw new Error('Το URL ζητά σύνδεση λογαριασμού. Στην ανάπτυξη η «Πρόσβαση» πρέπει να είναι «Οποιοσδήποτε». ' +
        'Αν δεν υπάρχει αυτή η επιλογή, ο λογαριασμός είναι Google Workspace που δεν το επιτρέπει: χρησιμοποιήστε λογαριασμό @gmail.com.');
    }
    throw new Error('Το URL δεν απάντησε σωστά (κωδικός ' + res.getResponseCode() + '). Ελέγξτε ότι αντιγράψατε το URL της εφαρμογής ιστού από «Ανάπτυξη → Διαχείριση αναπτύξεων».');
  }
  PropertiesService.getScriptProperties().setProperty('WEBAPP_URL', url);
  return true;
}

function showConnect() {
  getSheet(); // δημιουργεί/μορφοποιεί το φύλλο από την πρώτη φορά
  const url = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || '';
  const t = HtmlService.createTemplate(CONNECT_TEMPLATE);
  t.hasUrl = !!url;
  // Ένας κωδικός που περιέχει URL + κωδικό ασφαλείας, για επικόλληση ή σάρωση στο tablet
  t.code = url ? 'VRL1.' + Utilities.base64EncodeWebSafe(JSON.stringify({ u: url, s: getSecret() }), Utilities.Charset.UTF_8).replace(/=+$/, '') : '';
  t.link = APP_URL && t.code ? APP_URL.replace(/[#?].*$/, '') + '#connect=' + t.code : '';
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(480).setHeight(url ? 580 : 470), 'Σύνδεση tablet');
}

const CONNECT_TEMPLATE = `
<style>
  body { font-family: Arial, sans-serif; font-size: 14px; color: #1a1d29; margin: 0; }
  ol { padding-left: 20px; } li { margin: 5px 0; line-height: 1.45; }
  input, textarea { width: 100%; font: 12px monospace; padding: 8px; box-sizing: border-box; border: 1px solid #ccc; border-radius: 6px; }
  textarea { height: 70px; }
  button { margin-top: 8px; padding: 9px 16px; border: 0; border-radius: 6px; background: #c62a35; color: #fff; font-weight: bold; cursor: pointer; }
  button:disabled { opacity: .6; cursor: progress; }
  #qr { display: flex; justify-content: center; margin: 12px 0; }
  .muted { color: #5d6475; font-size: 12px; }
  .err { color: #b3261e; font-weight: bold; }
</style>
<? if (!hasUrl) { ?>
  <p><b>Πρώτη φορά: επικολλήστε το URL της εφαρμογής ιστού.</b></p>
  <ol>
    <li>Επεκτάσεις → <b>Apps Script</b></li>
    <li><b>Ανάπτυξη → Διαχείριση αναπτύξεων</b> (αν δεν υπάρχει ανάπτυξη: <b>Νέα ανάπτυξη</b> → Εφαρμογή ιστού · Εκτέλεση ως: <b>Εγώ</b> · Πρόσβαση: <b>Οποιοσδήποτε</b>)</li>
    <li>Αντιγράψτε το <b>URL εφαρμογής ιστού</b> (τελειώνει σε <b>/exec</b>) και επικολλήστε το εδώ:</li>
  </ol>
  <input id="url" placeholder="https://script.google.com/macros/s/…/exec" spellcheck="false">
  <button id="save" onclick="save()">Έλεγχος & αποθήκευση</button>
  <p id="msg" class="muted"></p>
  <script>
    function save() {
      var b = document.getElementById('save'), m = document.getElementById('msg');
      b.disabled = true; m.className = 'muted'; m.textContent = 'Έλεγχος…';
      google.script.run
        .withSuccessHandler(function () { google.script.run.showConnect(); })
        .withFailureHandler(function (e) { b.disabled = false; m.className = 'err'; m.textContent = e.message; })
        .saveWebAppUrl(document.getElementById('url').value);
    }
  </script>
<? } else { ?>
  <? if (link) { ?>
    <p><b>Σαρώστε με την κάμερα του tablet:</b></p>
    <div id="qr"></div>
    <p class="muted">ή, στο tablet: Διαχείριση → Ρυθμίσεις → επικολλήστε τον κωδικό:</p>
  <? } else { ?>
    <p>Στο tablet ανοίξτε <b>Διαχείριση → Ρυθμίσεις</b> και επικολλήστε τον <b>κωδικό σύνδεσης</b>:</p>
  <? } ?>
  <textarea id="code" readonly onclick="this.select()"><?= code ?></textarea>
  <button onclick="copy()">Αντιγραφή κωδικού</button> <span id="done" class="muted"></span>
  <p class="muted">Ο κωδικός επιτρέπει μόνο την προσθήκη αιτήσεων. Μην τον δημοσιεύετε. Αν διαρρεύσει: Εγγραφές → Νέος κωδικός ασφαλείας.</p>
  <script>
    function copy() { var t = document.getElementById('code'); t.select(); document.execCommand('copy'); document.getElementById('done').textContent = 'Αντιγράφηκε'; }
  </script>
  <? if (link) { ?>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script>
    <script>new QRCode(document.getElementById('qr'), { text: <?!= JSON.stringify(link) ?>, width: 220, height: 220, correctLevel: QRCode.CorrectLevel.L });</script>
  <? } ?>
<? } ?>`;

/* ---------- Κάρτα μέλους (WallyPass) ----------
 *
 * Για κάθε αίτηση: νέα γραμμή στη λίστα του WallyPass → δημιουργία κάρτας → email στον γονέα
 * (το email το στέλνει το WallyPass, με το SMTP και το κείμενο που έχουν οριστεί εκεί).
 * Το API key και η λίστα αποθηκεύονται στις ρυθμίσεις του script (μενού «Ρύθμιση WallyPass»),
 * ποτέ στον κώδικα. Ανά αθλητή υπάρχει μοναδικός αριθμός μέλους, ώστε τα αδέρφια με το ίδιο
 * email γονέα να παίρνουν το καθένα τη δική του κάρτα.
 */

const WALLY_API = 'https://app.wallypass.com/api/v1';
const CARD = { WAIT: 'Σε αναμονή', GEN: 'Δημιουργία κάρτας…', SENT: 'Εστάλη', ERR: 'Σφάλμα', NOMAIL: 'Χωρίς email' };
const CARD_PENDING_RE = new RegExp('^(' + [CARD.WAIT, CARD.GEN, CARD.ERR].join('|') + ')');

function wallyConfig() {
  const p = PropertiesService.getScriptProperties();
  const key = p.getProperty('WALLYPASS_KEY');
  const list = p.getProperty('WALLYPASS_LIST');
  return key && list ? { key: key, list: list } : null;
}

function wally(cfg, method, path, body) {
  const opt = { method: method, headers: { 'X-API-Key': cfg.key, Accept: 'application/json' }, muteHttpExceptions: true };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch(WALLY_API + path, opt);
  let data = null;
  try { data = JSON.parse(res.getContentText()); } catch (err) { /* όχι JSON */ }
  return { code: res.getResponseCode(), data: data };
}

function wallyError(res) {
  const msg = res.data && (res.data.message || res.data.error);
  return CARD.ERR + ' ' + res.code + (msg ? ': ' + String(msg).slice(0, 150) : '');
}

function nextMemberId() {
  const p = PropertiesService.getScriptProperties();
  const n = Number(p.getProperty('MEMBER_SEQ') || 0) + 1;
  p.setProperty('MEMBER_SEQ', String(n));
  return 'VRL-' + ('000' + n).slice(-4);
}

// Αγωνιστική περίοδος: από 1 Ιουλίου ξεκινά η επόμενη (π.χ. 2026-27)
function seasonLabel(date) {
  const y = Number(Utilities.formatDate(date, 'Europe/Athens', 'yyyy'));
  const m = Number(Utilities.formatDate(date, 'Europe/Athens', 'M'));
  const start = m >= 7 ? y : y - 1;
  return start + '-' + ('0' + ((start + 1) % 100)).slice(-2);
}

/**
 * Προχωρά όσες αιτήσεις έχουν κάρτα σε εκκρεμότητα. Καλείται μετά από κάθε αίτηση,
 * από τον αυτόματο έλεγχο ανά 5 λεπτά και από το μενού. Μπορεί να ξανατρέξει με ασφάλεια:
 * ο αριθμός μέλους είναι μοναδικός στη λίστα του WallyPass, οπότε δεν δημιουργούνται διπλές κάρτες.
 */
function processCards(opts) {
  const wait = !!(opts && opts.wait === true);
  const cfg = wallyConfig();
  if (!cfg) return { configured: false };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { busy: true };
  const stats = { sent: 0, pending: 0, errors: 0 };
  try {
    const sheet = getSheet();
    const last = sheet.getLastRow();
    if (last < 2) return stats;
    const values = sheet.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
    const statusCol = COL('Κατάσταση κάρτας');
    const todo = [];
    values.forEach((r, i) => {
      if (CARD_PENDING_RE.test(r[statusCol - 1])) todo.push({ row: i + 2, r: r, status: r[statusCol - 1] });
    });
    if (!todo.length) return stats;
    const setStatus = (t, s) => { t.status = s; sheet.getRange(t.row, statusCol).setValue(s); };
    const v = (t, name) => String(t.r[COL(name) - 1] || '').trim();

    // 1. Γραμμή στη λίστα του WallyPass
    let created = false;
    todo.forEach(t => {
      if (t.status.indexOf(CARD.GEN) === 0) return;
      const email = v(t, 'E-mail');
      if (!email) { setStatus(t, CARD.NOMAIL); return; }
      const submitted = v(t, 'Ημ/νία υποβολής').slice(0, 10);
      const res = wally(cfg, 'post', '/lists/' + cfg.list + '/rows', {
        email: email,
        data: {
          member_id: v(t, 'Αρ. μέλους'),
          name: (v(t, 'Όνομα') + ' ' + v(t, 'Επώνυμο')).trim(),
          season: seasonLabel(new Date()),
          date: submitted,
          email: email
        }
      });
      // 409: υπάρχει ήδη (π.χ. επανάληψη μετά από σφάλμα), συνεχίζουμε κανονικά
      if (res.code === 201 || res.code === 200 || res.code === 409) { setStatus(t, CARD.GEN); created = true; }
      else { setStatus(t, wallyError(res)); stats.errors++; }
    });
    if (created) {
      wally(cfg, 'post', '/lists/' + cfg.list + '/generate-passes');
      if (wait) Utilities.sleep(6000);
    }

    // 2. Όταν η κάρτα είναι έτοιμη: αποστολή email και link στο Sheet
    let noPass = false;
    todo.forEach(t => {
      if (t.status.indexOf(CARD.GEN) !== 0) return;
      const found = wally(cfg, 'get', '/lists/' + cfg.list + '/rows?unique=' + encodeURIComponent(v(t, 'Αρ. μέλους')));
      const rows = (found.data && (found.data.data || found.data.rows)) || [];
      const row = Array.isArray(rows) ? rows[0] : null;
      const pass = row && row.pass;
      if (!pass || !pass.id) { stats.pending++; noPass = true; return; } // δημιουργείται ακόμα

      const info = wally(cfg, 'get', '/passes/' + pass.id);
      const link = (info.data && info.data.data && info.data.data.public_link) || '';
      if (link) sheet.getRange(t.row, COL('Κάρτα μέλους')).setValue(link);

      const already = row.email_sent_at || /sent/i.test(String(row.email_status || ''));
      const res = already ? { code: 200 } : wally(cfg, 'post', '/passes/' + pass.id + '/email');
      if (res.code === 200) {
        setStatus(t, CARD.SENT + ' ' + Utilities.formatDate(new Date(), 'Europe/Athens', 'dd/MM/yyyy HH:mm'));
        stats.sent++;
      } else if (res.code === 400) {
        stats.pending++; // η κάρτα δεν έχει ολοκληρωθεί ακόμα
      } else {
        setStatus(t, wallyError(res));
        stats.errors++;
      }
    });
    // Για κάρτες που δεν δημιουργήθηκαν ακόμα, ξαναζητείται η δημιουργία (αφορά μόνο όσες λείπουν)
    if (noPass && !created) wally(cfg, 'post', '/lists/' + cfg.list + '/generate-passes');
    return stats;
  } finally {
    lock.releaseLock();
  }
}

function setupWallyPass() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Ρύθμιση WallyPass',
    'Επικολλήστε το API key από το WallyPass (Settings → API Key → Copy).\nΑποθηκεύεται μόνο στις ρυθμίσεις αυτού του script.',
    ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const key = r.getResponseText().trim();
  if (!key) return;

  const res = wally({ key: key }, 'get', '/lists');
  if (res.code === 401 || res.code === 403) { ui.alert('Το API key δεν έγινε δεκτό από το WallyPass.'); return; }
  if (res.code !== 200) { ui.alert('Το WallyPass απάντησε με σφάλμα ' + res.code + '. Δοκιμάστε ξανά σε λίγο.'); return; }
  const lists = (res.data && (res.data.data || res.data.lists)) || [];
  if (!lists.length) { ui.alert('Δεν βρέθηκε λίστα στο WallyPass. Φτιάξτε πρώτα μια λίστα με template κάρτας.'); return; }

  let list = lists[0];
  if (lists.length > 1) {
    const names = lists.map((l, i) => (i + 1) + '. ' + l.name).join('\n');
    const pick = ui.prompt('Ρύθμιση WallyPass', 'Σε ποια λίστα να μπαίνουν οι αθλητές; Γράψτε τον αριθμό:\n\n' + names, ui.ButtonSet.OK_CANCEL);
    if (pick.getSelectedButton() !== ui.Button.OK) return;
    list = lists[Number(pick.getResponseText().trim()) - 1];
    if (!list) { ui.alert('Μη έγκυρη επιλογή.'); return; }
  }

  PropertiesService.getScriptProperties().setProperties({ WALLYPASS_KEY: key, WALLYPASS_LIST: list.uuid || list.id });

  // Αυτόματος έλεγχος ανά 5 λεπτά για κάρτες που δεν ολοκληρώθηκαν αμέσως
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'processCards').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processCards').timeBased().everyMinutes(5).create();

  getSheet();
  ui.alert('Έτοιμο', 'Συνδέθηκε με τη λίστα «' + list.name + '».\nΚάθε νέα αίτηση θα παίρνει αριθμό μέλους και ο γονέας θα λαμβάνει την κάρτα με email.', ui.ButtonSet.OK);
}

function sendPendingCardsNow() {
  if (!wallyConfig()) { SpreadsheetApp.getUi().alert('Πρώτα: Εγγραφές → Ρύθμιση WallyPass.'); return; }
  const s = processCards({ wait: true });
  if (s.busy) { SpreadsheetApp.getActive().toast('Γίνεται ήδη αποστολή, δοκιμάστε σε λίγο.'); return; }
  SpreadsheetApp.getActive().toast('Εστάλησαν: ' + s.sent + ' · Σε αναμονή: ' + s.pending + ' · Σφάλματα: ' + s.errors, 'Κάρτες μελών', 8);
}

function disconnectWallyPass() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Αποσύνδεση WallyPass', 'Οι νέες αιτήσεις δεν θα παίρνουν κάρτα μέλους. Συνέχεια;', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const p = PropertiesService.getScriptProperties();
  p.deleteProperty('WALLYPASS_KEY');
  p.deleteProperty('WALLYPASS_LIST');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'processCards').forEach(t => ScriptApp.deleteTrigger(t));
}

/* ---------- Βοηθητικά ---------- */

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    // Χρησιμοποιεί την πρώτη καρτέλα αν είναι άδεια, ώστε οι αιτήσεις να φαίνονται αμέσως
    const first = ss.getSheets()[0];
    if (first && first.getLastRow() === 0 && first.getLastColumn() === 0) sheet = first.setName(SHEET_NAME);
    else sheet = ss.insertSheet(SHEET_NAME, 0);
    ss.setActiveSheet(sheet);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#1e2b5e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    // Όλα ως κείμενο, ώστε να μη χάνονται μηδενικά/+ στα τηλέφωνα
    sheet.getRange(1, 1, sheet.getMaxRows(), HEADERS.length).setNumberFormat('@');
    sheet.setColumnWidth(SIGNATURE_COL, 180);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    // Φύλλο από παλαιότερη έκδοση: προσθήκη των νέων στηλών
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#1e2b5e').setFontColor('#ffffff');
    sheet.getRange(1, 1, sheet.getMaxRows(), HEADERS.length).setNumberFormat('@');
  }
  return sheet;
}

function getFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (err) { /* διαγράφηκε: δημιουργείται ξανά */ }
  }
  const folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

function makePdf(body) {
  try {
    const d = body.data || {};
    const name = [d.lastName, d.firstName, fmtDate(d.birthDate).replace(/\//g, '-'), String(body.id).slice(0, 8)].join('_');
    const html = HtmlService.createTemplate(PDF_TEMPLATE);
    html.d = d;
    html.signature = body.signature;
    html.submitted = fmtDateTime(body.createdAt);
    html.signedDate = Utilities.formatDate(new Date(body.createdAt), 'Europe/Athens', 'dd/MM/yyyy');
    html.photo = yesNo(d.photoConsent);
    html.consent = yesNo(d.dataConsent);
    html.birth = fmtDate(d.birthDate);
    html.code = String(body.id).slice(0, 8);
    const blob = Utilities.newBlob(html.evaluate().getContent(), 'text/html', name + '.html')
      .getAs('application/pdf').setName(name + '.pdf');
    return getFolder().createFile(blob);
  } catch (err) {
    console.error('PDF:', err);
    return null;
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function fmtDate(iso) {
  if (!iso) return '';
  const p = String(iso).slice(0, 10).split('-');
  return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : String(iso);
}

function fmtDateTime(iso) {
  return Utilities.formatDate(new Date(iso), 'Europe/Athens', 'dd/MM/yyyy HH:mm');
}

function yesNo(v) {
  return v === 'yes' ? 'ΝΑΙ' : v === 'no' ? 'ΟΧΙ' : '';
}

const PDF_TEMPLATE = `
<html><head><meta charset="utf-8"><style>
  body { font-family: Arial, sans-serif; font-size: 11pt; color: #000; margin: 0; }
  h1 { font-size: 20pt; letter-spacing: 1px; margin: 0 0 14px; }
  h2 { font-size: 11pt; text-decoration: underline; margin: 16px 0 6px; }
  table { width: 100%; border-collapse: collapse; }
  td { padding: 5px 0; border-bottom: 0.5pt solid #999; }
  td.l { width: 38%; color: #333; }
  p { margin: 6px 0; line-height: 1.45; }
  .sign { margin-top: 18px; text-align: right; }
  .sign div { display: inline-block; text-align: center; }
  .sign img { width: 240px; border-bottom: 0.5pt solid #000; }
  .foot { margin-top: 20px; padding-top: 6px; border-top: 1.5pt solid #5a1f24; text-align: center; font-size: 9pt; }
</style></head><body>
  <h1>ΑΙΤΗΣΗ ΕΓΓΡΑΦΗΣ</h1>
  <h2>ΠΡΟΣΩΠΙΚΑ ΣΤΟΙΧΕΙΑ ΑΘΛΗΤΗ / ΑΘΛΗΤΡΙΑΣ</h2>
  <table>
    <tr><td class="l">Επώνυμο</td><td><?= d.lastName ?></td></tr>
    <tr><td class="l">Όνομα</td><td><?= d.firstName ?></td></tr>
    <tr><td class="l">Όνομα Πατέρα</td><td><?= d.fatherName ?></td></tr>
    <tr><td class="l">Όνομα Μητέρας</td><td><?= d.motherName ?></td></tr>
    <tr><td class="l">Ημ/νία Γεννήσεως</td><td><?= birth ?></td></tr>
    <tr><td class="l">Διεύθυνση</td><td><?= [d.street, d.area, d.postalCode].filter(String).join(', ') ?></td></tr>
    <tr><td class="l">e-mail</td><td><?= d.email ?></td></tr>
    <tr><td class="l">e-mail 2ο</td><td><?= d.email2 ?></td></tr>
    <tr><td class="l">Κινητό 1 (Πατέρα)</td><td><?= d.phoneFather ?></td></tr>
    <tr><td class="l">Κινητό 2 (Μητέρας)</td><td><?= d.phoneMother ?></td></tr>
    <tr><td class="l">Κινητό 3 (Αθλητή/τριας)</td><td><?= d.phoneAthlete ?></td></tr>
    <tr><td class="l">Σταθερό τηλέφωνο</td><td><?= d.landline ?></td></tr>
    <tr><td class="l">Σχολείο φοίτησης</td><td><?= d.school ?></td></tr>
  </table>
  <h2>ΠΡΟΣ ΤΟ Δ.Σ. ΤΟΥ ΒΡΙΛΗΣΣΙΑΚΟΥ ΑΘΛΗΤΙΚΟΥ ΟΜΙΛΟΥ</h2>
  <p>Με την παρούσα αίτηση παρακαλώ να εγκρίνετε την εγγραφή του / της γιου / κόρης μου ως αθλητή / αθλήτρια στην Ακαδημία του Βριλησσιακού Αθλητικού Ομίλου και δίνω τη συγκατάθεσή μου για τη συμμετοχή του / της στις δραστηριότητες του Συλλόγου.</p>
  <p>Δίνω τη συγκατάθεσή μου στον Σύλλογο να χρησιμοποιεί τις φωτογραφίες του παιδιού μου, που λαμβάνονται εν ώρα προπονήσεων / αγώνων ή γενικά εκδηλώσεων που λαμβάνουν χώρα μέσα στο γήπεδο, στην ιστοσελίδα του Συλλόγου και στη σελίδα που διατηρεί στο Facebook. <b>— <?= photo ?></b></p>
  <p>Δηλώνω υπεύθυνα ότι συναινώ στην επεξεργασία των προσωπικών μου δεδομένων που αναγράφω ανωτέρω από τον Βριλησσιακό Αθλητικό Όμιλο, καθώς και στη διαβίβαση του ονοματεπωνύμου του αθλητή / της αθλήτριας και του e-mail επικοινωνίας στην πλατφόρμα WallyPass, αποκλειστικά για την έκδοση και την αποστολή της ψηφιακής κάρτας μέλους. <b>— <?= consent ?></b></p>
  <div class="sign"><div>
    <p>Βριλήσσια, <?= signedDate ?></p>
    <p>ΥΠΟΓΡΑΦΗ ΓΟΝΕΑ / ΚΗΔΕΜΟΝΑ</p>
    <? if (signature) { ?><img src="<?!= signature ?>"><? } ?>
    <p><?= d.guardianName ?></p>
  </div></div>
  <div class="foot">Ολύμπου 19, 152 35 Βριλήσσια – τηλ. 697 852 2982 – 694 859 7130 · www.vrilissiakos.gr · info@vrilissiakos.gr<br>
  Ηλεκτρονική υποβολή: <?= submitted ?> · Κωδ. <?= code ?></div>
</body></html>`;
