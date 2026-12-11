/** MailMerge - Google Sheets + Gmail
 * Deploy as an Apps Script web app. See README.md.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MailMerge | Personalized Email')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getRecipients(sheetUrl, tabName) {
  const idMatch = String(sheetUrl || '').match(/[-\\w]{25,}/);
  if (!idMatch) throw new Error('Please enter a valid Google Sheets URL.');
  const ss = SpreadsheetApp.openById(idMatch[0]);
  const sheet = ss.getSheetByName(tabName || 'Students');
  if (!sheet) throw new Error('Tab "' + (tabName || 'Students') + '" was not found.');
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return { spreadsheetId: idMatch[0], tabName: sheet.getName(), recipients: [] };

  const headers = values[0].map(v => String(v).trim().toLowerCase());
  const nameCol = headers.indexOf('name');
  const emailCol = headers.indexOf('email');
  if (nameCol < 0 || emailCol < 0) throw new Error('The first row must contain Name and Email headers.');

  let statusCol = headers.indexOf('status');
  if (statusCol < 0) {
    statusCol = headers.length;
    sheet.getRange(1, statusCol + 1).setValue('Status');
  }
  const recipients = values.slice(1).map((row, i) => ({
    name: String(row[nameCol] || '').trim(),
    email: String(row[emailCol] || '').trim(),
    status: String(row[statusCol] || '').trim(),
    row: i + 2
  })).filter(r => r.name || r.email);

  return { spreadsheetId: idMatch[0], tabName: sheet.getName(), statusCol: statusCol + 1, recipients: recipients };
}

function mergeText(template, recipient) {
  return String(template).replace(/{{\\s*(name|email)\\s*}}/gi, function(_, key) {
    return recipient[key.toLowerCase()] || '';
  });
}

function loadRecipients(sheetUrl, tabName) {
  const data = getRecipients(sheetUrl, tabName);
  const valid = data.recipients.filter(r => r.name && r.email);
  return {
    total: data.recipients.length,
    valid: valid.length,
    sent: valid.filter(r => r.status.toLowerCase() === 'sent').length,
    pending: valid.filter(r => r.status.toLowerCase() !== 'sent').length,
    recipients: valid.map(r => ({ name: r.name, email: r.email, status: r.status }))
  };
}

function previewMessage(sheetUrl, tabName, subject, body) {
  if (!String(subject || '').trim() || !String(body || '').trim()) throw new Error('Enter both a subject and a message.');
  const data = getRecipients(sheetUrl, tabName);
  return data.recipients.filter(r => r.name && r.email).slice(0, 20).map(r => ({
    name: r.name, email: r.email,
    subject: mergeText(subject, r), body: mergeText(body, r), status: r.status
  }));
}

function sendTest(sheetUrl, tabName, testEmail, subject, body) {
  if (!/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(String(testEmail || ''))) throw new Error('Enter a valid test email address.');
  if (!String(subject || '').trim() || !String(body || '').trim()) throw new Error('Enter both a subject and a message.');
  const data = getRecipients(sheetUrl, tabName);
  const sample = data.recipients.find(r => r.name && r.email);
  if (!sample) throw new Error('No valid recipient is available for a sample preview.');
  GmailApp.sendEmail(testEmail, '[TEST] ' + mergeText(subject, sample), mergeText(body, sample));
  return 'Test email sent to ' + testEmail + '.';
}

function sendCampaign(sheetUrl, tabName, subject, body) {
  if (!String(subject || '').trim() || !String(body || '').trim()) throw new Error('Enter both a subject and a message.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('A sending process is already running. Please wait.');

  try {
    const data = getRecipients(sheetUrl, tabName);
    const ss = SpreadsheetApp.openById(data.spreadsheetId);
    const sheet = ss.getSheetByName(data.tabName);
    const result = { sent: 0, failed: 0, skipped: 0, errors: [] };

    for (const r of data.recipients) {
      if (r.status.toLowerCase() === 'sent') { result.skipped++; continue; }
      if (!r.name || !/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(r.email)) {
        sheet.getRange(r.row, data.statusCol).setValue('Failed: missing name or invalid email');
        result.failed++;
        result.errors.push(r.email || ('Row ' + r.row) + ': invalid data');
        continue;
      }
      if (MailApp.getRemainingDailyQuota() < 1) {
        result.errors.push('Daily Gmail sending quota reached. Remaining recipients were not sent.');
        break;
      }
      try {
        GmailApp.sendEmail(r.email, mergeText(subject, r), mergeText(body, r));
        sheet.getRange(r.row, data.statusCol).setValue('Sent');
        result.sent++;
      } catch (err) {
        sheet.getRange(r.row, data.statusCol).setValue('Failed: ' + String(err.message).slice(0, 180));
        result.failed++;
        result.errors.push(r.email + ': ' + err.message);
      }
    }
    result.remainingQuota = MailApp.getRemainingDailyQuota();
    return result;
  } finally {
    lock.releaseLock();
  }
}
