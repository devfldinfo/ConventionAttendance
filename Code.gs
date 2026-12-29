/Version 4.5
const SHEET_ID = '1OukBzLWlDurzU5uvrEmaNXpwBoIc9jbR6RmeIg2M2TI';
const SHEET_NAME = 'Feedback';
const WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbw8XOH7bvDSMqtlHwzZNNhcOsCCIl31RISU51-frTWG9ohzqC5Qerf1F0hBWXOQSVQJGg/exec';
const LOCK_WAIT_TIME = 30000;

// TEST HELPERS

function testEditTokenLookup() {
  const token = '85d239b8-bb16-41b8-ae1d-46d5ab59dfbf';
  const result = getSubmission(token);

  if (result === null) {
    Logger.log('NOT FOUND: No registration matched this token.');
    return;
  }

  Logger.log('FOUND: Registration retrieved successfully.');
  Logger.log('Returned fields: ' + Object.keys(result).join(', '));
}

function stressTest() {
  for (let i = 0; i < 1; i++) {
    submitData({
      Surname: 'Test',
      Name: 'User ' + i,
      Age: '30',
      Meeting: 'Test Meeting',
      Email: 'Mariusmarais2008@gmail.com'
    });
  }
}

// WEB APP

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('index');
  template.editToken = e && e.parameter && e.parameter.edit
    ? e.parameter.edit
    : '';

  return template.evaluate()
    .setTitle('Convention Attendance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// EDIT TOKEN MANAGEMENT

function ensureEditTokenHeader() {
  const sheet = SpreadsheetApp.openById(SHEET_ID)
    .getSheetByName(SHEET_NAME);

  if (!sheet.getRange('V1').getValue()) {
    sheet.getRange('V1').setValue('EditToken');
  }
}

function backfillEditTokens() {
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_TIME);

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID)
      .getSheetByName(SHEET_NAME);

    ensureEditTokenHeader();

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const values = sheet.getRange(2, 1, lastRow - 1, 22).getValues();
    const tokens = values.map(row => [
      row[0] ? (row[21] || Utilities.getUuid()) : ''
    ]);

    sheet.getRange(2, 22, tokens.length, 1).setValues(tokens);
    Logger.log('Edit tokens checked: ' + tokens.length);
  } finally {
    lock.releaseLock();
  }
}

// NEW REGISTRATION

function submitData(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_TIME);

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID)
      .getSheetByName(SHEET_NAME);

    ensureEditTokenHeader();

    const token = Utilities.getUuid();

    sheet.appendRow([
      new Date(),
      data['Surname'] || '',
      data['Name'] || '',
      data['Age'] || '',
      data['Sleeping on grounds'] || '',
      data['Using a caravan'] || '',
      data['Attending Thursday'] || '',
      data['Attending Friday'] || '',
      data['Attending Saturday'] || '',
      data['Attending Sunday'] || '',
      data['Name on working list'] || '',
      data['Job preference'] || '',
      data['Saturday preps help'] || '',
      data['Gender'] || '',
      data['Staying for evening meals'] || '',
      data['Convention'] || '',
      data['Special requests'] || '',
      data['Meeting'] || '',
      data['Email'] || '',
      '',
      '',
      token
    ]);

    return {
      token: token,
      editUrl: WEB_APP_URL + '?edit=' + encodeURIComponent(token)
    };
  } finally {
    lock.releaseLock();
  }
}

// RETRIEVE EXISTING REGISTRATION

function getSubmission(token) {
  if (!token || typeof token !== 'string') {
    throw new Error('Invalid edit link.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_TIME);

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID)
      .getSheetByName(SHEET_NAME);

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;

    const found = sheet.getRange(2, 22, lastRow - 1, 1)
      .createTextFinder(token)
      .matchEntireCell(true)
      .findNext();

    if (!found) return null;

    const rowNumber = found.getRow();
    const row = sheet.getRange(rowNumber, 2, 1, 18).getValues()[0];

    return {
      'Surname': row[0],
      'Name': row[1],
      'Age': row[2],
      'Sleeping on grounds': row[3],
      'Using a caravan': row[4],
      'Attending Thursday': row[5],
      'Attending Friday': row[6],
      'Attending Saturday': row[7],
      'Attending Sunday': row[8],
      'Name on working list': row[9],
      'Job preference': row[10],
      'Saturday preps help': row[11],
      'Gender': row[12],
      'Staying for evening meals': row[13],
      'Convention': row[14],
      'Special requests': row[15],
      'Meeting': row[16],
      'Email': row[17]
    };
  } finally {
    lock.releaseLock();
  }
}

// UPDATE EXISTING REGISTRATION

function updateSubmission(token, data) {
  if (!token || typeof token !== 'string') {
    throw new Error('Invalid edit link.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_TIME);

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID)
      .getSheetByName(SHEET_NAME);

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      throw new Error('Registration not found.');
    }

    const found = sheet.getRange(2, 22, lastRow - 1, 1)
      .createTextFinder(token)
      .matchEntireCell(true)
      .findNext();

    if (!found) {
      throw new Error('Registration not found or edit link is invalid.');
    }

    const rowNumber = found.getRow();

    // Update columns B:S. Preserve timestamp, email status and edit token.
    sheet.getRange(rowNumber, 2, 1, 19).setValues([[
      data['Surname'] || '',
      data['Name'] || '',
      data['Age'] || '',
      data['Sleeping on grounds'] || '',
      data['Using a caravan'] || '',
      data['Attending Thursday'] || '',
      data['Attending Friday'] || '',
      data['Attending Saturday'] || '',
      data['Attending Sunday'] || '',
      data['Name on working list'] || '',
      data['Job preference'] || '',
      data['Saturday preps help'] || '',
      data['Gender'] || '',
      data['Staying for evening meals'] || '',
      data['Convention'] || '',
      data['Special requests'] || '',
      data['Meeting'] || '',
      data['Email'] || '',
      ''
    ]]);

    return {
      success: true,
      editUrl: WEB_APP_URL + '?edit=' + encodeURIComponent(token)
    };
  } finally {
    lock.releaseLock();
  }
}

// EMAIL HTML

function buildEmail(d) {
  function esc(value) {
    return String(value || '').replace(/[&<>"']/g, character => ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;'
    })[character]);
  }

  const row = (label, value) => `
    <tr>
      <td style="padding:8px;border-bottom:1px solid #ddd;">
        <strong>${esc(label)}</strong>
      </td>
      <td style="padding:8px;border-bottom:1px solid #ddd;">
        ${esc(value) || '-'}
      </td>
    </tr>`;

  const rowHTML = (label, value) => `
    <tr>
      <td style="padding:1px;border-bottom:1px solid #ddd;">
        <strong>${esc(label)}</strong>
      </td>
      <td style="padding:1px;border-bottom:1px solid #ddd;">
        ${value}
      </td>
    </tr>`;

  const editUrl = WEB_APP_URL + '?edit=' +
    encodeURIComponent(d.EditToken || '');

  return `
    <div style="text-align:center;font-family:Arial,sans-serif;">
      <table align="center" style="border-collapse:collapse;width:100%;max-width:600px;margin:auto;">
        <tr>
          <td style="padding:20px;">
            <h2 style="margin-top:0;">
              Thank you for completing your 2026/7 convention attendance form.
            </h2>

            <p>
              Here is a copy of what you have submitted. If you find that you
              have made a mistake while filling in your attendance form or if
              you would like to change any of the information or if you will
              not be attending anymore, please notify the responsible brother
              (see contact details below).
            </p>

            <table style="border-collapse:collapse;width:100%;margin-top:20px;">
              ${row('Surname', d['Surname'])}
              ${row('Name', d['Name'])}
              ${row('Age', d['Age'])}
              ${row('Sleeping on grounds', d['Sleeping on grounds'])}
              ${row('Using a caravan', d['Using a caravan'])}
              ${row('Attending Thursday', d['Attending Thursday'])}
              ${row('Attending Friday', d['Attending Friday'])}
              ${row('Attending Saturday', d['Attending Saturday'])}
              ${row('Attending Sunday', d['Attending Sunday'])}
              ${row('Name on working list', d['Name on working list'])}
              ${row('Job preference', d['Job preference'])}
              ${row('Saturday preps help', d['Saturday preps help'])}
              ${row('Gender', d['Gender'])}
              ${row('Staying for evening meals', d['Staying for evening meals'])}
              ${row('Convention', d['Convention'])}
              ${row('Special requests', d['Special requests'])}
              ${row('Meeting name', d['Meeting'])}
              ${row('Email', d['Email'])}
            </table>

            <div style="margin:30px 0;">
              <a href="${esc(editUrl)}"
                 style="display:inline-block;padding:12px 24px;background:#673ab7;color:#fff;text-decoration:none;border-radius:4px;font-weight:bold;">
                Edit my registration
              </a>
              <p style="font-size:12px;color:#666;">
                Keep this email safe. This link allows you to change your registration.
              </p>
            </div>

            <h3 style="margin-top:40px;">Responsible Brothers</h3>

            <table style="border-collapse:collapse;width:100%;margin-top:10px;">
              ${rowHTML('Namibia (28-29 Nov)', `
                Williams Mann<br>
                ${whatsapp('27764927377', '+27 76 492 7377')}<br>
                ✉️ <a href="mailto:wvmann@gmail.com">wvmann@gmail.com</a>
              `)}

              ${rowHTML('Gqeberha (3-6 Dec)', `
                Julian van Wyk<br>
                ${whatsapp('27723627604', '+27 72 362 7604')}<br>
                ✉️ <a href="mailto:julianvanwyk@gmail.com">julianvanwyk@gmail.com</a>
              `)}

              ${rowHTML('Cape #1 (3-6 Dec) & #2 (10-13 Dec)', `
                Marius Marais<br>
                ${whatsapp('27834454457', '+27 83 445 4457')}<br>
                ✉️ <a href="mailto:mariusmarais2008@gmail.com">mariusmarais2008@gmail.com</a>
              `)}

              ${rowHTML('Durban (10-13 Dec)', `
                Barry Vercueil<br>
                ${whatsapp('27825583544', '+27 82 558 3544')}<br>
                ✉️ <a href="mailto:bvercueil@gmail.com">bvercueil@gmail.com</a>
              `)}

              ${rowHTML('Pta #1 (17-20 Dec) & #2 (24-27 Dec)', `
                Andre de Bruyn<br>
                ${whatsapp('27828280238', '+27 82 828 0238')}<br>
                ✉️ <a href="mailto:andredebruyn@gmail.com">andredebruyn@gmail.com</a>
              `)}

              ${rowHTML('Bloemfontein (24-27 Dec)', `
                Hannes Marais<br>
                ${whatsapp('27832257703', '+27 83 225 7703')}<br>
                ✉️ <a href="mailto:hannes.marais2007@gmail.com">hannes.marais2007@gmail.com</a>
              `)}

              ${rowHTML('Pta Zulu (8-10 Jan)', `
                Dickson Zivambiso<br>
                ${whatsapp('263773290895', '+263 77 329 0895')}<br>
                ✉️ <a href="mailto:dzivambiso@gmail.com">dzivambiso@gmail.com</a>
              `)}
            </table>

            <div style="margin-top:40px;">
              <a href="${esc(ScriptApp.getService().getUrl())}"
                 style="display:inline-block;padding:12px 24px;background:#1a73e8;color:#fff;text-decoration:none;border-radius:4px;font-weight:bold;">
                Submit Another Form
              </a>
            </div>
          </td>
        </tr>
      </table>
    </div>`;
}

// SEND PENDING CONFIRMATION EMAILS

function sendPendingConfirmationEmails() {
  const RATE_LIMIT_DELAY = 150;
  const MAX_EMAILS_PER_RUN = 50;
  const MIN_QUOTA_BUFFER = 2;

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(LOCK_WAIT_TIME);

    const remainingQuotaStart = MailApp.getRemainingDailyQuota();
    if (remainingQuotaStart <= MIN_QUOTA_BUFFER) {
      Logger.log('Quota too low. Auto-pausing.');
      return;
    }

    const sheet = SpreadsheetApp.openById(SHEET_ID)
      .getSheetByName(SHEET_NAME);

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const values = sheet.getRange(2, 1, lastRow - 1, 22).getValues();
    let emailsSent = 0;
    let remainingQuota = remainingQuotaStart;

    for (let i = 0; i < values.length; i++) {
      if (emailsSent >= MAX_EMAILS_PER_RUN) break;

      if (remainingQuota <= MIN_QUOTA_BUFFER) {
        Logger.log('Quota exhausted during run. Auto-pausing.');
        break;
      }

      const row = values[i];
      const emailSentStamp = row[19];
      const emailAddress = row[18];
      const editToken = row[21];

      if (emailSentStamp || !emailAddress) continue;

      const data = {
        'Surname': row[1],
        'Name': row[2],
        'Age': row[3],
        'Sleeping on grounds': row[4],
        'Using a caravan': row[5],
        'Attending Thursday': row[6],
        'Attending Friday': row[7],
        'Attending Saturday': row[8],
        'Attending Sunday': row[9],
        'Name on working list': row[10],
        'Job preference': row[11],
        'Saturday preps help': row[12],
        'Gender': row[13],
        'Staying for evening meals': row[14],
        'Convention': row[15],
        'Special requests': row[16],
        'Meeting': row[17],
        'Email': emailAddress,
        'EditToken': editToken
      };

      try {
        MailApp.sendEmail({
          to: emailAddress,
          subject: 'RSA Convention Attendance',
          htmlBody: buildEmail(data),
          name: 'RSA Convention Attendance'
        });

        sheet.getRange(i + 2, 20).setValue(new Date());
        emailsSent++;
        remainingQuota--;

        Utilities.sleep(RATE_LIMIT_DELAY);
      } catch (err) {
        sheet.getRange(i + 2, 21).setValue(String(err));
        Logger.log('Email error for row ' + (i + 2) + ': ' + err);
      }
    }

    Logger.log('Run completed. Emails sent: ' + emailsSent);
  } catch (outerErr) {
    Logger.log(outerErr);
    throw outerErr;
  } finally {
    lock.releaseLock();
  }
}

// WHATSAPP LINK

function whatsapp(phone, display) {
  return `<a href="https://wa.me/${phone}" style="text-decoration:none;">
    <img src="https://upload.wikimedia.org/wikipedia/commons/thumb/6/6b/WhatsApp.svg/20px-WhatsApp.svg.png"
         width="16"
         style="vertical-align:middle;margin-right:4px;">
    ${display}
  </a>`;
}
