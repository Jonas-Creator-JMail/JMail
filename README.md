const DB_NAME = 'JMail_Database';

function doGet() {
  initDB();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('JMail — Liquid Glass')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function initDB() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('DB_ID');
  let ss;

  if (ssId) {
    try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create(DB_NAME);
    props.setProperty('DB_ID', ss.getId());

    const mailSheet = ss.getActiveSheet();
    mailSheet.setName('Mails');
    mailSheet.appendRow(['id', 'from', 'to', 'cc', 'bcc', 'subject', 'body', 'date', 'folder', 'isRead', 'isStarred', 'owner']);

    const userSheet = ss.insertSheet('Accounts');
    userSheet.appendRow(['email', 'displayName', 'createdAt']);

    userSheet.appendRow(['admin@jmail.app', 'JMail Admin', new Date().toISOString()]);
    mailSheet.appendRow([
      Utilities.getUuid(),
      'system@jmail.app',
      'admin@jmail.app',
      '', '',
      'Willkommen bei JMail Liquid Glass ✨',
      'Dein eigenes Mail-Programm läuft!\n\n• Du kannst jetzt jederzeit Mails intern empfangen (inkl. Auto-Aktualisierung).\n• Nachrichten lassen sich in den Papierkorb verschieben oder endgültig löschen.\n• Eigene @jmail.app Adressen können oben rechts wieder gelöscht werden.',
      new Date().toISOString(),
      'inbox',
      false,
      true,
      'admin@jmail.app'
    ]);
  }
  return ss;
}

function norm(email) {
  return String(email || '').trim().toLowerCase();
}

// Konten abrufen
function getAccounts() {
  const ss = initDB();
  const data = ss.getSheetByName('Accounts').getDataRange().getValues();
  const accounts = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      accounts.push({ email: norm(data[i][0]), displayName: data[i][1] || data[i][0] });
    }
  }
  return accounts;
}

// Neues Konto erstellen
function createAccount(rawPrefix, displayName) {
  const ss = initDB();
  const sheet = ss.getSheetByName('Accounts');
  const cleanPrefix = norm(rawPrefix).replace(/[^a-z0-9._-]/g, '');
  if (!cleanPrefix) throw new Error('Ungültige Adresse');
  const email = cleanPrefix.includes('@') ? cleanPrefix : cleanPrefix + '@jmail.app';

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (norm(data[i][0]) === email) throw new Error('Diese JMail-Adresse existiert bereits!');
  }
  sheet.appendRow([email, displayName || cleanPrefix, new Date().toISOString()]);

  const mailSheet = ss.getSheetByName('Mails');
  mailSheet.appendRow([
    Utilities.getUuid(), 'system@jmail.app', email, '', '',
    'Deine neue Adresse ' + email + ' ist bereit!',
    'Hallo ' + (displayName || cleanPrefix) + ',\n\nviel Spaß mit deinem eigenen JMail-Postfach!',
    new Date().toISOString(), 'inbox', false, false, email
  ]);
  return { email: email, displayName: displayName || cleanPrefix };
}

// Konto UND alle zugehörigen Mails löschen
function deleteAccount(emailToDelete) {
  const target = norm(emailToDelete);
  const ss = initDB();
  const accSheet = ss.getSheetByName('Accounts');
  const accData = accSheet.getDataRange().getValues();

  if (accData.length <= 2) {
    throw new Error('Du musst mindestens eine JMail-Adresse behalten!');
  }

  for (let i = accData.length - 1; i >= 1; i--) {
    if (norm(accData[i][0]) === target) {
      accSheet.deleteRow(i + 1);
    }
  }

  // Alle Mails dieses Kontos ebenfalls löschen
  const mailSheet = ss.getSheetByName('Mails');
  const mailData = mailSheet.getDataRange().getValues();
  for (let i = mailData.length - 1; i >= 1; i--) {
    if (norm(mailData[i][11]) === target) {
      mailSheet.deleteRow(i + 1);
    }
  }
  return { success: true };
}

// E-Mails laden
function getMails(ownerEmail, folder, searchQuery) {
  const owner = norm(ownerEmail);
  const ss = initDB();
  const data = ss.getSheetByName('Mails').getDataRange().getValues();
  const q = (searchQuery || '').toLowerCase().trim();
  const result = [];

  for (let i = data.length - 1; i >= 1; i--) {
    const row = data[i];
    if (norm(row[11]) !== owner) continue;

    const mailFolder = String(row[8]);
    const isStarred = row[10] === true || row[10] === 'TRUE';

    let matchFolder = false;
    if (folder === 'starred') matchFolder = isStarred && mailFolder !== 'trash';
    else matchFolder = (mailFolder === folder);

    if (!matchFolder) continue;

    const mail = {
      id: String(row[0]),
      from: String(row[1]),
      to: String(row[2]),
      cc: String(row[3] || ''),
      bcc: String(row[4] || ''),
      subject: String(row[5] || '(Kein Betreff)'),
      body: String(row[6] || ''),
      date: formatDate(new Date(row[7])),
      folder: mailFolder,
      isRead: row[9] === true || row[9] === 'TRUE',
      isStarred: isStarred
    };

    if (q) {
      const hay = (mail.from + ' ' + mail.to + ' ' + mail.subject + ' ' + mail.body).toLowerCase();
      if (!hay.includes(q)) continue;
    }
    result.push(mail);
  }
  return result;
}

function formatDate(d) {
  if (isNaN(d.getTime())) return '';
  const now = new Date();
  if (d.toDateString() === now.toDateString()) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'HH:mm');
  }
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd.MM.yyyy');
}

// Mail senden (Intern 100 % normalisiert + Extern echt ins Internet)
function sendMail(payload) {
  const ss = initDB();
  const mailSheet = ss.getSheetByName('Mails');
  const now = new Date().toISOString();
  const fromEmail = norm(payload.from);

  // Empfänger aus To und CC sammeln
  const rawRecipients = [payload.to, payload.cc].filter(Boolean).join(',');
  const toList = rawRecipients.split(',').map(norm).filter(Boolean);
  const accounts = getAccounts().map(a => norm(a.email));

  // Kopie in den eigenen "Gesendet"-Ordner
  mailSheet.appendRow([
    Utilities.getUuid(), fromEmail, payload.to, payload.cc || '', payload.bcc || '',
    payload.subject || '(Kein Betreff)', payload.body || '', now, 'sent', true, false, fromEmail
  ]);

  let internalCount = 0;
  let externalRecipients = [];

  toList.forEach(recipient => {
    if (accounts.includes(recipient)) {
      // Interne Zustellung in JMail-Datenbank
      mailSheet.appendRow([
        Utilities.getUuid(), fromEmail, recipient, payload.cc || '', payload.bcc || '',
        payload.subject || '(Kein Betreff)', payload.body || '', now, 'inbox', false, false, recipient
      ]);
      internalCount++;
    } else {
      externalRecipients.push(recipient);
    }
  });

  if (externalRecipients.length > 0) {
    MailApp.sendEmail({
      to: externalRecipients.join(','),
      subject: payload.subject || '(Kein Betreff)',
      body: `Von: ${payload.fromName || fromEmail} (${fromEmail})\n\n` + (payload.body || ''),
      name: payload.fromName ? `${payload.fromName} (JMail)` : fromEmail,
      bcc: payload.bcc || ''
    });
  }

  return { success: true, internalCount: internalCount, externalCount: externalRecipients.length };
}

function saveDraft(payload) {
  const ss = initDB();
  ss.getSheetByName('Mails').appendRow([
    Utilities.getUuid(), norm(payload.from), payload.to || '', payload.cc || '', payload.bcc || '',
    payload.subject || '(Entwurf)', payload.body || '', new Date().toISOString(), 'drafts', true, false, norm(payload.from)
  ]);
  return { success: true };
}

function updateMailFlag(mailId, action) {
  const ss = initDB();
  const sheet = ss.getSheetByName('Mails');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(mailId)) {
      if (action === 'read') sheet.getRange(i + 1, 10).setValue(true);
      if (action === 'star') sheet.getRange(i + 1, 11).setValue(!(data[i][10] === true || data[i][10] === 'TRUE'));
      if (action === 'trash') sheet.getRange(i + 1, 9).setValue('trash');
      if (action === 'restore') sheet.getRange(i + 1, 9).setValue('inbox');
      if (action === 'deleteForever') sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}