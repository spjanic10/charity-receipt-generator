// ─────────────────────────────────────────────────────────────────────────────
// Donation Receipt Generator — Google Apps Script
//
// SETUP (one-time):
//   1. Paste this code into Extensions → Apps Script
//   2. From the spreadsheet menu run: Donation Receipts → Setup → Create Receipt Template
//   3. Open the generated Google Doc and customize layout, logo, wording, colors
//      (keep the {{PLACEHOLDER}} markers — they get swapped at send time)
//   4. Run "Send Receipts Now" whenever you're ready
// ─────────────────────────────────────────────────────────────────────────────

// ── CONFIG — edit these for your organization ──────────────────────────────
const CONFIG = {
  sheetName:  'Donations',
  orgName:    'Helping Hands Charity',
  orgAddress: '123 Main Street, Springfield, IL 62701',
  orgEmail:   'info@helpinghands.org',
  orgPhone:   '(555) 123-4567',
  orgTaxId:   '12-3456789',
  fiscalYear: new Date().getFullYear() - 1,  // previous calendar year
  timezone:   'America/Chicago',
};

// ── COLUMN MAP (0-based, matches the sheet headers) ────────────────────────
const COL = {
  DONOR_NAME:   0,
  EMAIL:        1,
  ADDRESS:      2,
  DATE:         3,
  AMOUNT:       4,
  DESCRIPTION:  5,
  RECEIPT_SENT: 6,
};

// ── PLACEHOLDERS — must match what's in the Google Doc template ────────────
// Simple placeholders (replaced globally):
const PH = {
  ORG_NAME:      '{{ORG_NAME}}',
  ORG_ADDRESS:   '{{ORG_ADDRESS}}',
  ORG_EMAIL:     '{{ORG_EMAIL}}',
  ORG_PHONE:     '{{ORG_PHONE}}',
  ORG_TAX_ID:    '{{ORG_TAX_ID}}',
  FISCAL_YEAR:   '{{FISCAL_YEAR}}',
  DONOR_NAME:    '{{DONOR_NAME}}',
  DONOR_ADDRESS: '{{DONOR_ADDRESS}}',
  DONOR_EMAIL:   '{{DONOR_EMAIL}}',
  TOTAL:         '{{TOTAL}}',
  ISSUED_DATE:   '{{ISSUED_DATE}}',
  // Row placeholders — live in the donations table's template row:
  DATE:          '{{DATE}}',
  DESCRIPTION:   '{{DESCRIPTION}}',
  AMOUNT:        '{{AMOUNT}}',
};

// ─────────────────────────────────────────────────────────────────────────────
// MAIN — called from the custom menu or a time-based trigger
// ─────────────────────────────────────────────────────────────────────────────
function sendAnnualReceipts() {
  const templateId = PropertiesService.getScriptProperties().getProperty('TEMPLATE_DOC_ID');
  if (!templateId) {
    SpreadsheetApp.getUi().alert(
      'No template found.\n\nPlease run "Donation Receipts → Setup → Create Receipt Template" first.'
    );
    return;
  }

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheetName);

  if (!sheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${CONFIG.sheetName}" not found.`);
    return;
  }

  const rows   = sheet.getDataRange().getValues().slice(1); // skip header row
  const donors = groupDonorsByEmail(rows);

  let sentCount = 0;
  for (const email in donors) {
    const donor = donors[email];
    try {
      const pdf = buildPDF(donor, templateId);
      emailReceipt(donor, pdf);
      markRowsAsSent(sheet, donor.rowIndices);
      sentCount++;
      Logger.log(`Sent: ${donor.name} <${donor.email}>`);
    } catch (err) {
      Logger.log(`ERROR for ${donor.email}: ${err.message}`);
    }
  }

  SpreadsheetApp.getUi().alert(`Done! ${sentCount} receipt(s) sent.`);
}

// ─────────────────────────────────────────────────────────────────────────────
// DATA HELPERS
// ─────────────────────────────────────────────────────────────────────────────
function groupDonorsByEmail(rows) {
  const donors = {};

  rows.forEach((row, i) => {
    const email       = String(row[COL.EMAIL]).trim();
    const receiptSent = row[COL.RECEIPT_SENT];
    const date        = new Date(row[COL.DATE]);

    if (!email || receiptSent || date.getFullYear() !== CONFIG.fiscalYear) return;

    if (!donors[email]) {
      donors[email] = {
        name:       row[COL.DONOR_NAME],
        email:      email,
        address:    row[COL.ADDRESS],
        donations:  [],
        rowIndices: [],
      };
    }

    donors[email].donations.push({
      date:        row[COL.DATE],
      amount:      Number(row[COL.AMOUNT]),
      description: row[COL.DESCRIPTION] || 'General Donation',
    });

    donors[email].rowIndices.push(i + 2); // +2: header offset + 1-based rows
  });

  return donors;
}

function markRowsAsSent(sheet, rowIndices) {
  rowIndices.forEach(r => sheet.getRange(r, COL.RECEIPT_SENT + 1).setValue(true));
}

// ─────────────────────────────────────────────────────────────────────────────
// PDF — copies the template Doc, fills placeholders, exports as PDF
// ─────────────────────────────────────────────────────────────────────────────
function buildPDF(donor, templateId) {
  const total = donor.donations.reduce((sum, d) => sum + d.amount, 0);

  // Copy the template to a temporary file
  const tempCopy = DriveApp.getFileById(templateId)
    .makeCopy(`_receipt_temp_${Date.now()}`);
  const doc  = DocumentApp.openById(tempCopy.getId());
  const body = doc.getBody();

  // Replace all simple placeholders throughout the entire document
  const replacements = {
    [PH.ORG_NAME]:      CONFIG.orgName,
    [PH.ORG_ADDRESS]:   CONFIG.orgAddress,
    [PH.ORG_EMAIL]:     CONFIG.orgEmail,
    [PH.ORG_PHONE]:     CONFIG.orgPhone,
    [PH.ORG_TAX_ID]:    CONFIG.orgTaxId,
    [PH.FISCAL_YEAR]:   String(CONFIG.fiscalYear),
    [PH.DONOR_NAME]:    donor.name,
    [PH.DONOR_ADDRESS]: donor.address || '',
    [PH.DONOR_EMAIL]:   donor.email,
    [PH.TOTAL]:         '$' + total.toFixed(2),
    [PH.ISSUED_DATE]:   fmtDate(new Date()),
  };

  for (const [placeholder, value] of Object.entries(replacements)) {
    body.replaceText(escapeRegex(placeholder), value);
  }

  // Expand the donation table rows (one template row → one row per donation)
  expandDonationRows(body, donor.donations);

  doc.saveAndClose();

  // Export as PDF then trash the temp copy
  const pdf = DriveApp.getFileById(tempCopy.getId()).getAs('application/pdf');
  pdf.setName(`Receipt_${donor.name.replace(/\s+/g, '_')}_${CONFIG.fiscalYear}.pdf`);
  tempCopy.setTrashed(true);

  return pdf;
}

// Finds the table row containing {{DATE}}, uses it for the first donation,
// and inserts plain rows for any additional donations.
function expandDonationRows(body, donations) {
  const tables = body.getTables();

  for (const table of tables) {
    for (let r = 0; r < table.getNumRows(); r++) {
      if (!table.getRow(r).getText().includes(PH.DATE)) continue;

      const templateRow = table.getRow(r);
      const numCols     = templateRow.getNumCells();

      donations.forEach((donation, i) => {
        const vals = [
          fmtDate(donation.date),
          donation.description,
          '$' + donation.amount.toFixed(2),
        ];

        if (i === 0) {
          // Reuse the template row for the first donation
          for (let c = 0; c < Math.min(numCols, vals.length); c++) {
            templateRow.getCell(c).setText(vals[c]);
          }
        } else {
          // Insert a new row directly after the previous donation row
          const newRow = table.insertTableRow(r + i);
          vals.forEach(v => newRow.appendTableCell(v));
        }
      });

      // Edge case: no donations — clear the template row rather than leave placeholders
      if (donations.length === 0) {
        for (let c = 0; c < numCols; c++) {
          templateRow.getCell(c).setText('');
        }
      }

      return; // only one donations table expected
    }
  }
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// ─────────────────────────────────────────────────────────────────────────────
// EMAIL
// ─────────────────────────────────────────────────────────────────────────────
function emailReceipt(donor, pdf) {
  GmailApp.sendEmail(
    donor.email,
    `Your ${CONFIG.fiscalYear} Donation Receipt — ${CONFIG.orgName}`,
    [
      `Dear ${donor.name},`,
      '',
      `Thank you for your generous support of ${CONFIG.orgName} during ${CONFIG.fiscalYear}.`,
      `Your contributions make our work possible.`,
      '',
      `Please find your official tax receipt attached. Keep it for your records`,
      `when filing your taxes.`,
      '',
      `With gratitude,`,
      `The Team at ${CONFIG.orgName}`,
      CONFIG.orgEmail,
    ].join('\n'),
    {
      attachments: [pdf],
      name:        CONFIG.orgName,
      replyTo:     CONFIG.orgEmail,
    }
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// TEMPLATE CREATION — generates a Google Doc with {{PLACEHOLDER}} markers
// that the user can fully customize before sending any receipts
// ─────────────────────────────────────────────────────────────────────────────
function createReceiptTemplate() {
  const props    = PropertiesService.getScriptProperties();
  const existing = props.getProperty('TEMPLATE_DOC_ID');

  if (existing) {
    const ui  = SpreadsheetApp.getUi();
    const res = ui.alert(
      'Template already exists',
      'A template has already been created. Click OK to create a fresh one (the previous file stays in your Drive), or Cancel to open the existing template instead.',
      ui.ButtonSet.OK_CANCEL
    );
    if (res !== ui.Button.OK) {
      openTemplateDoc();
      return;
    }
  }

  const doc  = DocumentApp.create(`Donation Receipt Template — ${CONFIG.orgName}`);
  const body = doc.getBody();
  body.clear();

  // ── Heading: org name ────────────────────────────────────────────────────
  const heading = body.appendParagraph(PH.ORG_NAME);
  heading.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  heading.editAsText().setForegroundColor('#2c6fad');

  // ── Org contact block ────────────────────────────────────────────────────
  body.appendParagraph(PH.ORG_ADDRESS);
  body.appendParagraph(`${PH.ORG_EMAIL}  |  ${PH.ORG_PHONE}`);
  body.appendParagraph(`Tax ID (EIN): ${PH.ORG_TAX_ID}`).editAsText().setBold(true);

  // ── Divider ──────────────────────────────────────────────────────────────
  body.appendHorizontalRule();

  // ── Receipt title ────────────────────────────────────────────────────────
  body.appendParagraph(`Official Donation Receipt — Fiscal Year ${PH.FISCAL_YEAR}`)
    .editAsText().setBold(true);

  // ── Donor info ───────────────────────────────────────────────────────────
  body.appendParagraph('');
  body.appendParagraph(`Donor: ${PH.DONOR_NAME}`).editAsText().setBold(false);
  body.appendParagraph(PH.DONOR_ADDRESS);
  body.appendParagraph(`Email: ${PH.DONOR_EMAIL}`);
  body.appendParagraph('');

  // ── Donations table ──────────────────────────────────────────────────────
  // Row 0: header  |  Row 1: template row (one per donation at send time)  |  Row 2: total
  const table = body.appendTable([
    ['Date',                                        'Description',   'Amount'        ],
    [PH.DATE,                                       PH.DESCRIPTION,  PH.AMOUNT       ],
    [`Total Contributions — ${PH.FISCAL_YEAR}`,    '',              PH.TOTAL        ],
  ]);

  // Style header row
  const headerRow = table.getRow(0);
  for (let c = 0; c < 3; c++) {
    headerRow.getCell(c).setBackgroundColor('#2c6fad')
      .getChild(0).asText().setForegroundColor('#ffffff').setBold(true);
  }

  // Style template row (shown to user so they understand the structure)
  const templateRow = table.getRow(1);
  for (let c = 0; c < 3; c++) {
    templateRow.getCell(c).setBackgroundColor('#f9f9f9');
  }

  // Style total row
  const totalRow = table.getRow(2);
  for (let c = 0; c < 3; c++) {
    totalRow.getCell(c).setBackgroundColor('#eef3f9')
      .getChild(0).asText().setBold(true);
  }

  // ── Tax notice ───────────────────────────────────────────────────────────
  body.appendParagraph('');
  const notice = body.appendParagraph(
    `Tax Deductibility Statement: ${PH.ORG_NAME} is a registered 501(c)(3) nonprofit ` +
    `organization (EIN: ${PH.ORG_TAX_ID}). No goods or services were provided in exchange ` +
    `for these contributions. Please retain this document for your tax records.`
  );
  notice.editAsText().setFontSize(9).setForegroundColor('#666666');

  // ── Thank-you footer ─────────────────────────────────────────────────────
  body.appendParagraph('');
  const footer = body.appendParagraph(
    `Thank you for your generous support!\nReceipt issued ${PH.ISSUED_DATE}`
  );
  footer.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  footer.editAsText().setBold(true).setForegroundColor('#2c6fad');

  doc.saveAndClose();

  // Persist the template doc ID so sendAnnualReceipts() can find it
  props.setProperty('TEMPLATE_DOC_ID', doc.getId());

  const url = `https://docs.google.com/document/d/${doc.getId()}/edit`;
  SpreadsheetApp.getUi().alert(
    'Receipt template created!\n\n' +
    'Open the Google Doc linked below to customize:\n' +
    '  • Fonts, colors, and layout\n' +
    '  • Wording in the header, notice, and footer\n' +
    '  • Your logo (Insert → Image)\n\n' +
    'Keep the {{PLACEHOLDER}} markers — the script swaps them with real data at send time.\n\n' +
    'The donations table row with {{DATE}} / {{DESCRIPTION}} / {{AMOUNT}} will be\n' +
    'duplicated automatically for each donor\'s individual transactions.\n\n' +
    `Template URL:\n${url}`
  );
}

function openTemplateDoc() {
  const id = PropertiesService.getScriptProperties().getProperty('TEMPLATE_DOC_ID');
  if (!id) {
    SpreadsheetApp.getUi().alert(
      'No template found.\n\nRun "Setup → Create Receipt Template" first.'
    );
    return;
  }
  SpreadsheetApp.getUi().alert(
    `Open your receipt template here:\n\nhttps://docs.google.com/document/d/${id}/edit`
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// SCHEDULING — set a time-based trigger that fires on Jan 31 at 8 AM
// ─────────────────────────────────────────────────────────────────────────────
// Wrapper called by the trigger — guards to January only so the monthly
// trigger doesn't accidentally send receipts in March, May, etc.
function yearEndTriggerHandler() {
  const now = new Date();
  if (now.getMonth() !== 0) {
    Logger.log(`Skipping — trigger fired in month ${now.getMonth() + 1}, expected January.`);
    return;
  }
  sendAnnualReceipts();
}

function createYearEndTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'yearEndTriggerHandler')
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('yearEndTriggerHandler')
    .timeBased()
    .onMonthDay(31)
    .atHour(8)
    .inTimezone(CONFIG.timezone)
    .create();

  SpreadsheetApp.getUi().alert(
    'Trigger created!\n\nReceipts will be sent automatically every January 31 at 8:00 AM.\n\n' +
    'View or delete it under Extensions → Apps Script → Triggers.'
  );
}

function deleteYearEndTrigger() {
  let count = 0;
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'yearEndTriggerHandler')
    .forEach(t => { ScriptApp.deleteTrigger(t); count++; });

  SpreadsheetApp.getUi().alert(
    count > 0 ? `${count} trigger(s) removed.` : 'No triggers found to remove.'
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// HELPERS
// ─────────────────────────────────────────────────────────────────────────────
function fmtDate(d) {
  return Utilities.formatDate(new Date(d), CONFIG.timezone, 'MMMM dd, yyyy');
}

// ─────────────────────────────────────────────────────────────────────────────
// MENU — injected into the spreadsheet toolbar when the file opens
// ─────────────────────────────────────────────────────────────────────────────
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📋 Donation Receipts')
    .addItem('Create Receipt Template',    'createReceiptTemplate')
    .addItem('Open Receipt Template',      'openTemplateDoc')
    .addSeparator()
    .addItem('Send Receipts Now',          'sendAnnualReceipts')
    .addSeparator()
    .addItem('Schedule Year-End Auto-Send', 'createYearEndTrigger')
    .addItem('Remove Scheduled Trigger',    'deleteYearEndTrigger')
    .addToUi();
}
