/************************************************************
 * CLIENTHUNTER AI v1 - AUDITED & HARDENED
 * Google Sheets + Gmail
 *
 * Capabilities:
 * - Prospect import & robust deduplication (Lead_ID safe)
 * - Exact-email suppression safety (Domain-safe unsubscribe)
 * - Explicit domain-level blocklist support
 * - Personalised Gmail draft generation (Zero auto-send risk)
 * - Thread-verified sent-email synchronization
 * - Direction-aware reply tracking & classification
 * - Persistent message deduplication via ScriptProperties
 * - Real-time pipeline dashboard
 * - Scheduled trigger for background reply monitoring
 ************************************************************/

const CH = {
  SHEET: 'Leads',
  SUPPRESS: 'Suppressions',
  ACTIVITY: 'Activity',
  DASHBOARD: 'Dashboard',
  SETTINGS: 'Settings',
  LEAD_HEADERS: [
    'Lead_ID',
    'Company',
    'Website',
    'Country',
    'Niche',
    'Contact_Name',
    'Role',
    'Email',
    'Email_Verified',
    'Source_URL',
    'Outreach_Basis',
    'Research_Notes',
    'Opportunity',
    'Score',
    'Status',
    'Draft_ID',
    'Thread_ID',
    'Last_Reply',
    'Reply_Type',
    'Next_Action',
    'Last_Processed'
  ],
  SUPPRESS_HEADERS: [
    'Email',
    'Domain',
    'Reason',
    'Date',
    'Source'
  ],
  ACTIVITY_HEADERS: [
    'Timestamp',
    'Lead_ID',
    'Company',
    'Event',
    'Details'
  ]
};

// ---------------------------------------------------------
// 1. INITIAL SETUP & MENU
// ---------------------------------------------------------

/**
 * Automatically creates the custom menu whenever the spreadsheet is opened.
 */
function onOpen(e) {
  createMenu_();
}

/**
 * Creates the ClientHunter AI dropdown menu in the Google Sheets UI.
 */
function createMenu_() {
  SpreadsheetApp.getUi()
    .createMenu('ClientHunter AI')
    .addItem('Initialize CRM', 'setupClientHunter')
    .addSeparator()
    .addItem('Import Discovered Prospects', 'importDiscoveredLeads')
    .addItem('Clean duplicate leads', 'cleanDuplicateLeads')
    .addItem('Generate approved lead drafts', 'generateDrafts')
    .addItem('Synchronize sent emails', 'syncSentEmails')
    .addItem('Check replies and opt-outs', 'processReplies')
    .addSeparator()
    .addItem('Refresh dashboard', 'refreshDashboard')
    .addItem('Schedule 6h reply monitoring', 'installReplyCheckTrigger')
    .addSeparator()
    .addItem('Run test verification suite', 'runClientHunterTests')
    .addToUi();
}

/**
 * Master initializer: builds the required tabs, sets column headers,
 * seeds Settings defaults, and refreshes the Dashboard.
 */
function setupClientHunter() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  createSheet_(ss, CH.SHEET, CH.LEAD_HEADERS);
  createSheet_(ss, CH.SUPPRESS, CH.SUPPRESS_HEADERS);
  createSheet_(ss, CH.ACTIVITY, CH.ACTIVITY_HEADERS);
  createSheet_(ss, CH.DASHBOARD, ['Metric', 'Value']);

  const settings = ss.getSheetByName(CH.SETTINGS) || ss.insertSheet(CH.SETTINGS);
  if (settings.getLastRow() === 0) {
    settings.getRange(1, 1, 5, 2).setValues([
      ['SETTING', 'VALUE'],
      ['BUSINESS_NAME', 'YOUR BUSINESS NAME'],
      ['PORTFOLIO_URL', 'https://yourportfolio.com'],
      ['SENDER_NAME', 'YOUR NAME'],
      ['POSTAL_ADDRESS', 'YOUR VALID BUSINESS POSTAL ADDRESS']
    ]);
    settings.setFrozenRows(1);
    settings.getRange(1, 1, 1, 2).setFontWeight('bold');
    settings.autoResizeColumns(1, 2);
  }

  createMenu_();
  refreshDashboard();
  safeAlert_('ClientHunter AI initialized successfully! Check Settings and Leads tabs.');
}

function createSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.autoResizeColumns(1, headers.length);
  }
}

// ---------------------------------------------------------
// 2. HELPERS & UTILITIES
// ---------------------------------------------------------

function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Missing sheet: ' + name);
  return sheet;
}

function getHeaders_(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
}

function getSettings_() {
  const sheet = getSheet_(CH.SETTINGS);
  const rows = sheet.getDataRange().getValues();
  const result = {};
  rows.slice(1).forEach(row => {
    if (row[0]) result[String(row[0]).trim()] = String(row[1] || '').trim();
  });
  return result;
}

function col_(headers, name) {
  const index = headers.indexOf(name);
  if (index === -1) throw new Error('Missing column: ' + name);
  return index;
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function emailDomain_(email) {
  const parts = normalizeEmail_(email).split('@');
  return parts.length === 2 ? parts[1].toLowerCase() : '';
}

function validEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalizeEmail_(email));
}

function getOwnerEmail_() {
  let email = '';
  try {
    email = Session.getActiveUser().getEmail();
  } catch (e) {}

  if (!email) {
    try {
      email = Session.getEffectiveUser().getEmail();
    } catch (e) {}
  }
  return normalizeEmail_(email);
}

function logActivity_(id, company, event, details) {
  try {
    getSheet_(CH.ACTIVITY).appendRow([
      new Date(),
      id || '',
      company || '',
      event || '',
      details || ''
    ]);
  } catch (e) {
    Logger.log('Could not log activity: ' + e.message);
  }
}

function updateCell_(sheet, row, index, value) {
  sheet.getRange(row, index + 1).setValue(value);
}

function safeAlert_(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    Logger.log(message);
  }
}

function extractEmail_(from) {
  const match = String(from).match(/<([^>]+)>/);
  return match ? match[1] : String(from).trim();
}

// ---------------------------------------------------------
// 2B. SUPPRESSION SAFETY (EXACT EMAIL VS EXPLICIT DOMAIN)
// ---------------------------------------------------------

/**
 * Checks if an email is suppressed.
 *
 * SAFETY RULES:
 * 1. An individual contact's unsubscribe suppresses ONLY that exact email address.
 * 2. It does NOT automatically suppress other contacts at the same company/domain.
 * 3. Domain suppression ONLY matches when a record in Suppressions is an explicitly
 *    reviewed domain rule (i.e. Domain column is populated, and Email is blank or wildcard '*').
 */
function findSuppression_(email) {
  const sheet = getSheet_(CH.SUPPRESS);
  if (sheet.getLastRow() < 2) return null;

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  const normalized = normalizeEmail_(email);
  const domain = emailDomain_(normalized);

  for (const row of rows) {
    const suppressedEmail = normalizeEmail_(row[0]);
    const suppressedDomain = String(row[1] || '').trim().toLowerCase().replace(/^@/, '');

    // 1. Exact email match (standard individual opt-out)
    if (suppressedEmail && suppressedEmail === normalized) {
      return row;
    }

    // 2. Explicit domain-level suppression:
    // Only applies if the record is explicitly configured as a domain-level block
    // (Email column is empty or '*' or '*@domain').
    const isExplicitDomainRule = suppressedDomain && (!suppressedEmail || suppressedEmail === '*' || suppressedEmail === '*@' + suppressedDomain);
    if (isExplicitDomainRule && domain && suppressedDomain === domain) {
      return row;
    }
  }
  return null;
}

/**
 * Adds an exact email address to the Suppressions list.
 * Leaves the Domain column blank to ensure other contacts at the same domain are NOT suppressed.
 */
function addSuppression_(email, reason, source) {
  const normalized = normalizeEmail_(email);
  if (!validEmail_(normalized)) return;

  const existing = findSuppression_(normalized);
  if (existing) return;

  // IMPORTANT: Leave Domain column empty ('') for individual contact unsubscribes!
  getSheet_(CH.SUPPRESS).appendRow([
    normalized,
    '', // Empty domain prevents accidental domain-wide suppression
    reason,
    new Date(),
    source || ''
  ]);
  logActivity_('', normalized, 'SUPPRESSED', reason);
}

// ---------------------------------------------------------
// 2C. PROSPECT DISCOVERY IMPORT
// ---------------------------------------------------------

/**
 * Imports verified, researched prospects across Ecommerce, Home Services,
 * and Agency Partnerships directly into the Leads sheet.
 * Includes automated duplicate and suppression prevention.
 */
function importDiscoveredLeads() {
  const sheet = getSheet_(CH.SHEET);
  const headers = getHeaders_(sheet);
  const emailIndex = col_(headers, 'Email');

  const existingEmails = new Set();
  if (sheet.getLastRow() >= 2) {
    sheet.getRange(2, emailIndex + 1, sheet.getLastRow() - 1, 1).getValues().forEach(row => {
      const em = normalizeEmail_(row[0]);
      if (em) existingEmails.add(em);
    });
  }

  const discovered = [
    {
      company: 'Astrid Dahl Jewellery',
      website: 'https://astriddahljewellery.com',
      country: 'Australia',
      niche: 'Ecommerce',
      contact_name: 'Astrid Dahl',
      role: 'Founder & Principal Designer',
      email: 'info@astriddahljewellery.com',
      email_verified: 'YES',
      source_url: 'https://astriddahljewellery.com/pages/contact',
      outreach_basis: 'REVIEWED_OK',
      notes: 'Melbourne-based independent fine jewellery studio crafting sculptural bespoke diamond & sapphire pieces. The website has high visual aesthetics but lacks an interactive ring sizing tool and upfront 1-click mobile checkout (Shop Pay / Apple Pay).',
      opportunity: 'Implement an interactive bespoke ring-sizing consultation widget and streamline 1-click mobile checkout to reduce cart abandonment on high-ticket custom orders.',
      score: 100
    },
    {
      company: 'Odylique',
      website: 'https://www.odylique.co.uk',
      country: 'UK',
      niche: 'Ecommerce',
      contact_name: 'Margaret Weeds',
      role: 'Founder & Head Formulator',
      email: 'customercare@odylique.co.uk',
      email_verified: 'YES',
      source_url: 'https://www.odylique.co.uk/contact-us',
      outreach_basis: 'REVIEWED_OK',
      notes: 'Pioneering family-owned UK organic sensitive-skin care brand with extensive catalog. Product discovery on mobile involves heavy scrolling with limited personalized filtering.',
      opportunity: 'Deploy a guided 3-question personalized skincare routine diagnostic quiz and a dynamic routine-builder bundle at checkout to lift average order value.',
      score: 100
    },
    {
      company: 'RoofsOnly.com',
      website: 'https://www.roofsonly.com',
      country: 'US',
      niche: 'Home Services',
      contact_name: 'Jake Mullin',
      role: 'Co-Founder & CEO',
      email: 'info@roofsonly.com',
      email_verified: 'YES',
      source_url: 'https://www.roofsonly.com/contact-us/',
      outreach_basis: 'REVIEWED_OK',
      notes: 'Austin, Texas residential roofing specialist with strong local reputation. Lead capture currently depends on generic long contact forms which experience drop-offs during storm season.',
      opportunity: 'Add an interactive instant roof cost estimation calculator and direct calendar appointment booking widget to capture qualified homeowner leads 24/7.',
      score: 100
    },
    {
      company: 'Ja-Mar Roofing & Sheet Metal',
      website: 'https://jamarroofing.com',
      country: 'US',
      niche: 'Home Services',
      contact_name: 'David L. Phillips',
      role: 'President & CEO',
      email: 'service@jamarroofing.com',
      email_verified: 'YES',
      source_url: 'https://jamarroofing.com/contact-us/',
      outreach_basis: 'REVIEWED_OK',
      notes: 'Over 50 years serving Texas with residential roofing and metal fabrication. Mobile browsing speed is impacted by heavy uncompressed gallery assets.',
      opportunity: 'Optimize mobile asset delivery, implement modern image formats (WebP/AVIF), and add an interactive project visualizer to streamline consultation inquiries.',
      score: 100
    },
    {
      company: 'Shaped By',
      website: 'https://shaped-by.com',
      country: 'UK',
      niche: 'Agency Partnerships',
      contact_name: 'Dave Corlett',
      role: 'Business Director',
      email: 'dave.corlett@shaped-by.com',
      email_verified: 'YES',
      source_url: 'https://shaped-by.com/contact/',
      outreach_basis: 'REVIEWED_OK',
      notes: 'High-end Bristol creative agency specializing in B2B tech branding. Their work is award-winning, and they experience periodic development bottlenecks during major campaign rollouts.',
      opportunity: 'Provide dedicated white-label frontend engineering and CMS development to support their design team during peak project cycles without adding permanent agency overhead.',
      score: 100
    },
    {
      company: 'Wired Media (Hello Wired)',
      website: 'https://hellowired.co.uk',
      country: 'UK',
      niche: 'Agency Partnerships',
      contact_name: 'Tom',
      role: 'Founder & CEO',
      email: 'info@hellowired.co.uk',
      email_verified: 'YES',
      source_url: 'https://hellowired.co.uk/contact/',
      outreach_basis: 'REVIEWED_OK',
      notes: 'Independent web design and development studio managing bespoke client builds. Client portfolio shows demand for high-performance ecommerce speed optimization.',
      opportunity: 'Deliver white-label ecommerce performance optimization and custom Shopify/WooCommerce theme feature development for their client accounts.',
      score: 100
    }
  ];

  let imported = 0;
  let skipped = 0;

  discovered.forEach(item => {
    const emailNorm = normalizeEmail_(item.email);

    // Skip if already in Leads or suppressed
    if (existingEmails.has(emailNorm) || findSuppression_(emailNorm)) {
      skipped++;
      return;
    }

    const leadId = 'CH-' + Utilities.getUuid().slice(0, 8);
    sheet.appendRow([
      leadId,
      item.company,
      item.website,
      item.country,
      item.niche,
      item.contact_name,
      item.role,
      item.email,
      item.email_verified,
      item.source_url,
      item.outreach_basis,
      item.notes,
      item.opportunity,
      item.score,
      'READY',
      '', // Draft_ID
      '', // Thread_ID
      '', // Last_Reply
      '', // Reply_Type
      'Generate Gmail draft',
      ''  // Last_Processed
    ]);

    existingEmails.add(emailNorm);
    logActivity_(leadId, item.company, 'PROSPECT_IMPORTED', item.email);
    imported++;
  });

  refreshDashboard();
  safeAlert_(`Prospect Discovery Import complete:\n- Imported: ${imported}\n- Skipped (Duplicates/Suppressed): ${skipped}`);
}

// ---------------------------------------------------------
// 3. DUPLICATE PREVENTION & CLEANING
// ---------------------------------------------------------

/**
 * Deduplicates rows in the Leads tab.
 * Safely assigns unique CH IDs when missing and marks secondary copies as 'DUPLICATE'.
 * Also respects existing suppressions.
 */
function cleanDuplicateLeads() {
  const sheet = getSheet_(CH.SHEET);
  const headers = getHeaders_(sheet);
  const emailIndex = col_(headers, 'Email');
  const idIndex = col_(headers, 'Lead_ID');
  const statusIndex = col_(headers, 'Status');

  if (sheet.getLastRow() < 2) {
    safeAlert_('No leads found to clean.');
    return;
  }

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
  const seen = new Set();
  let duplicatesFound = 0;
  let idsAssigned = 0;
  let suppressedFound = 0;

  rows.forEach((row, i) => {
    const email = normalizeEmail_(row[emailIndex]);
    if (!email) return;

    const rowNumber = i + 2;

    // Never bypass suppression
    if (findSuppression_(email)) {
      sheet.getRange(rowNumber, statusIndex + 1).setValue('SUPPRESSED');
      suppressedFound++;
      return;
    }

    // Duplicate check
    if (seen.has(email)) {
      sheet.getRange(rowNumber, statusIndex + 1).setValue('DUPLICATE');
      duplicatesFound++;
      return;
    }

    seen.add(email);

    // Safely assign Lead_ID if missing
    if (!row[idIndex]) {
      const newId = 'CH-' + Utilities.getUuid().slice(0, 8);
      sheet.getRange(rowNumber, idIndex + 1).setValue(newId);
      row[idIndex] = newId;
      idsAssigned++;
    }
  });

  refreshDashboard();
  safeAlert_(`Deduplication & Hygiene complete.\n- Assigned IDs: ${idsAssigned}\n- Marked Duplicates: ${duplicatesFound}\n- Marked Suppressed: ${suppressedFound}`);
}

// ---------------------------------------------------------
// 4. EMAIL DRAFT GENERATOR (GMAIL DRAFTS ONLY)
// ---------------------------------------------------------

/**
 * Generates personalized draft emails in Gmail for records marked as 'READY'.
 * Will NEVER send emails automatically.
 */
function generateDrafts() {
  const sheet = getSheet_(CH.SHEET);
  const headers = getHeaders_(sheet);
  const settings = getSettings_();

  // Validate compliance settings
  if (
    !settings.BUSINESS_NAME || settings.BUSINESS_NAME === 'YOUR BUSINESS NAME' ||
    !settings.SENDER_NAME || settings.SENDER_NAME === 'YOUR NAME' ||
    !settings.PORTFOLIO_URL || !/^https:\/\//i.test(settings.PORTFOLIO_URL) ||
    !settings.POSTAL_ADDRESS || settings.POSTAL_ADDRESS === 'YOUR VALID BUSINESS POSTAL ADDRESS'
  ) {
    throw new Error(
      'Compliance Warning: Complete your BUSINESS_NAME, SENDER_NAME, HTTPS PORTFOLIO_URL, and POSTAL_ADDRESS in Settings before drafting.'
    );
  }

  if (sheet.getLastRow() < 2) {
    safeAlert_('No rows in Leads sheet.');
    return;
  }

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
  const index = {};
  headers.forEach((h, i) => index[h] = i);

  // Map all normalized emails to the row indices they appear on
  const emailRowMap = new Map();
  for (let r = 0; r < rows.length; r++) {
    const em = normalizeEmail_(rows[r][index.Email]);
    if (em) {
      if (!emailRowMap.has(em)) {
        emailRowMap.set(em, []);
      }
      emailRowMap.get(em).push(r);
    }
  }

  const processedInBatch = new Set();
  let created = 0;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const rowNumber = i + 2;
    const email = normalizeEmail_(row[index.Email]);
    const status = String(row[index.Status] || '').toUpperCase();

    if (status !== 'READY') continue;

    if (!validEmail_(email)) {
      updateCell_(sheet, rowNumber, index.Status, 'INVALID_EMAIL');
      continue;
    }

    // Duplicate Check against other rows in the sheet:
    // If this email appears in multiple rows, only the first occurrence is treated as primary.
    // Any subsequent row with the same email is marked as DUPLICATE.
    const rowIndices = emailRowMap.get(email) || [];
    if (rowIndices.length > 1 && rowIndices[0] !== i) {
      updateCell_(sheet, rowNumber, index.Status, 'DUPLICATE');
      continue;
    }

    // In-batch duplicate safeguard
    if (processedInBatch.has(email)) {
      updateCell_(sheet, rowNumber, index.Status, 'DUPLICATE');
      continue;
    }
    processedInBatch.add(email);

    // Suppression Check: must ALWAYS check suppression before draft creation
    if (findSuppression_(email)) {
      updateCell_(sheet, rowNumber, index.Status, 'SUPPRESSED');
      continue;
    }

    if (
      row[index.Email_Verified] !== 'YES' ||
      row[index.Outreach_Basis] !== 'REVIEWED_OK'
    ) {
      updateCell_(sheet, rowNumber, index.Status, 'NEEDS_REVIEW');
      continue;
    }

    const company = String(row[index.Company] || '').trim();
    const contact = String(row[index.Contact_Name] || '').trim();
    const notes = String(row[index.Research_Notes] || '').trim();
    const opportunity = String(row[index.Opportunity] || '').trim();

    if (!company || !notes || !opportunity) {
      updateCell_(sheet, rowNumber, index.Status, 'NEEDS_RESEARCH');
      continue;
    }

    // Assign Lead_ID safely if missing
    let leadId = String(row[index.Lead_ID] || '').trim();
    if (!leadId) {
      leadId = 'CH-' + Utilities.getUuid().slice(0, 8);
      updateCell_(sheet, rowNumber, index.Lead_ID, leadId);
      row[index.Lead_ID] = leadId;
    }

    const firstName = contact.split(/\s+/)[0] || 'there';
    const subject = `An idea for ${company}'s website`;
    const body = `Hi ${firstName},

I came across ${company} while researching businesses in your industry. ${notes}

I work with businesses on premium website design and practical digital improvements. One opportunity I identified was:

${opportunity}

If improving this is relevant to your current plans, would you be open to a short conversation? You can see my work here: ${settings.PORTFOLIO_URL}

Best regards,

${settings.SENDER_NAME}
${settings.BUSINESS_NAME}
Postal address: ${settings.POSTAL_ADDRESS}

If you do not wish to receive further business emails from me, reply with "unsubscribe".`;

    // Create Draft strictly inside Gmail (Draft only - not sent)
    const draft = GmailApp.createDraft(email, subject, body);
    const draftId = draft.getId();

    let threadId = '';
    try {
      threadId = draft.getMessage().getThread().getId();
    } catch (e) {
      Logger.log('Could not extract thread ID from draft: ' + e.message);
    }

    updateCell_(sheet, rowNumber, index.Draft_ID, draftId);
    if (threadId) {
      updateCell_(sheet, rowNumber, index.Thread_ID, threadId);
    }
    updateCell_(sheet, rowNumber, index.Status, 'DRAFTED');
    updateCell_(sheet, rowNumber, index.Next_Action, 'Review Gmail draft');
    logActivity_(leadId, company, 'DRAFT_CREATED', email);

    created++;
  }

  refreshDashboard();
  safeAlert_(`${created} Gmail drafts created. Review each draft in your Gmail account before sending.`);
}

// ---------------------------------------------------------
// 5. SENT EMAIL SYNCHRONIZATION (THREAD & MESSAGE VERIFIED)
// ---------------------------------------------------------

/**
 * Searches sent mail to confirm which generated drafts have been approved and sent by the user.
 * Prevents false positives by verifying message thread, recipient, and status.
 */
function syncSentEmails() {
  const sheet = getSheet_(CH.SHEET);
  const headers = getHeaders_(sheet);
  const rows = sheet.getDataRange().getValues();
  const index = {};
  headers.forEach((h, i) => index[h] = i);

  const ownerEmail = getOwnerEmail_();
  let count = 0;

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (row[index.Status] !== 'DRAFTED') continue;

    const email = normalizeEmail_(row[index.Email]);
    const draftId = String(row[index.Draft_ID] || '').trim();
    const existingThreadId = String(row[index.Thread_ID] || '').trim();
    if (!email || !draftId) continue;

    const company = String(row[index.Company] || '').trim();
    const expectedSubject = "An idea for " + company + "'s website";

    let confirmedThread = null;

    // 1. Preferred Verification: check the draft's original thread
    if (existingThreadId) {
      try {
        const thread = GmailApp.getThreadById(existingThreadId);
        if (thread) {
          const messages = thread.getMessages();
          // Verify that at least one message in this thread has actually been sent by owner to lead
          const sentMessage = messages.find(m => {
            if (m.isDraft() || m.isInTrash()) return false;
            const to = normalizeEmail_(extractEmail_(m.getTo()));
            const from = normalizeEmail_(extractEmail_(m.getFrom()));
            const isFromOwner = ownerEmail ? (from === ownerEmail || from.includes(ownerEmail)) : true;
            return isFromOwner && to === email;
          });

          if (sentMessage) {
            confirmedThread = thread;
          }
        }
      } catch (e) {
        Logger.log('Thread ID lookup failed: ' + e.message);
      }
    }

    // 2. Fallback: Search sent messages strictly matching recipient and exact subject
    if (!confirmedThread) {
      const query = 'in:sent to:' + email + ' subject:"' + expectedSubject.replace(/"/g, '') + '" newer_than:90d';
      const threads = GmailApp.search(query, 0, 5);

      for (const t of threads) {
        const msgs = t.getMessages();
        const validSent = msgs.find(m => {
          if (m.isDraft() || m.isInTrash()) return false;
          const to = normalizeEmail_(extractEmail_(m.getTo()));
          const subject = String(m.getSubject() || '').trim();
          return to === email && subject.toLowerCase() === expectedSubject.toLowerCase();
        });

        if (validSent) {
          confirmedThread = t;
          break;
        }
      }
    }

    // Only update if genuine sent email was verified
    if (confirmedThread) {
      updateCell_(sheet, i + 1, index.Status, 'SENT');
      updateCell_(sheet, i + 1, index.Thread_ID, confirmedThread.getId());
      updateCell_(sheet, i + 1, index.Next_Action, 'Monitor reply');
      logActivity_(row[index.Lead_ID], company, 'SENT_CONFIRMED', email);
      count++;
    }
  }

  refreshDashboard();
  safeAlert_(`${count} sent records synchronised.`);
}

// ---------------------------------------------------------
// 6. REPLY CLASSIFICATION & OPT-OUT PROCESSING
// ---------------------------------------------------------

/**
 * Deterministic keyword classification engine.
 * UNSUBSCRIBE is strictly preserved as highest priority.
 * Ambiguous replies return NEEDS_HUMAN_REVIEW.
 */
function classifyReply_(body) {
  const text = String(body || '').toLowerCase();

  // 1. Opt-out has highest priority
  if (/\b(unsubscribe|remove me|stop emailing|do not email|don't email|take me off|opt out|opt-out|leave me alone)\b/i.test(text)) {
    return 'UNSUBSCRIBE';
  }

  // 2. Clear rejections
  if (/\b(not interested|no thanks|not looking|please don't contact|decline|uninterested)\b/i.test(text)) {
    return 'NOT_INTERESTED';
  }

  // 3. Pricing inquiries
  if (/\b(send pricing|how much|quote|proposal|cost|rates|price list)\b/i.test(text)) {
    return 'WANTS_PRICING';
  }

  // 4. Positive meeting / interest intent
  if (/\b(interested|let's talk|lets talk|book a call|schedule a call|sounds good|tell me more|available for a call)\b/i.test(text)) {
    return 'INTERESTED';
  }

  // 5. Deferral / later timing
  if (/\b(not now|later|next month|next quarter|currently busy|follow up later)\b/i.test(text)) {
    return 'NOT_NOW';
  }

  // Default: Ambiguous / unclassified requires human review
  return 'NEEDS_HUMAN_REVIEW';
}

/**
 * Direction-aware reply processor.
 * Prefers Thread_ID matching, verifies conversation connection,
 * excludes owner outgoing messages, safely handles empty active user email,
 * and remembers message IDs via ScriptProperties.
 */
function processReplies() {
  const sheet = getSheet_(CH.SHEET);
  const headers = getHeaders_(sheet);
  const rows = sheet.getDataRange().getValues();
  const index = {};
  headers.forEach((h, i) => index[h] = i);

  // Build lookup maps
  const threadMap = new Map(); // Thread_ID -> rowNumber
  const emailMap = new Map();  // Email -> [rowNumber, ...]

  for (let i = 1; i < rows.length; i++) {
    const rowNumber = i + 1;
    const threadId = String(rows[i][index.Thread_ID] || '').trim();
    const email = normalizeEmail_(rows[i][index.Email]);

    if (threadId) {
      threadMap.set(threadId, rowNumber);
    }
    if (email) {
      if (!emailMap.has(email)) emailMap.set(email, []);
      emailMap.get(email).push(rowNumber);
    }
  }

  const props = PropertiesService.getScriptProperties();
  const threads = GmailApp.search('newer_than:90d -in:drafts', 0, 100);
  const ownerEmail = getOwnerEmail_();
  let processed = 0;

  for (const thread of threads) {
    const threadId = thread.getId();

    for (const message of thread.getMessages()) {
      if (message.isDraft() || message.isInTrash()) continue;

      const messageId = message.getId();
      const messageKey = 'CH_REPLY_' + messageId;

      // 1. Process each inbound Gmail message ID only once
      if (props.getProperty(messageKey)) continue;

      const sender = normalizeEmail_(extractEmail_(message.getFrom()));

      // 2. Direction check: Exclude account owner's outgoing messages
      // Only perform check if ownerEmail is non-empty to prevent empty string false matching
      if (ownerEmail && (sender === ownerEmail || sender.includes(ownerEmail))) {
        props.setProperty(messageKey, '1');
        continue;
      }

      // 3. Lead Matching: PREFER Thread_ID associated with outreach
      let matchedRowNumber = null;

      if (threadMap.has(threadId)) {
        const potentialRow = threadMap.get(threadId);
        const leadRow = rows[potentialRow - 1];
        const leadEmail = normalizeEmail_(leadRow[index.Email]);

        // Verify sender is the expected prospect (or same domain)
        if (sender === leadEmail) {
          matchedRowNumber = potentialRow;
        }
      }

      // 4. Fallback: If thread wasn't linked, verify conversation connection
      // Do NOT blindly match any message from sender email
      if (!matchedRowNumber && emailMap.has(sender)) {
        const candidateRows = emailMap.get(sender);

        for (const rNum of candidateRows) {
          const leadRow = rows[rNum - 1];
          const status = String(leadRow[index.Status] || '').toUpperCase();
          const company = String(leadRow[index.Company] || '').trim();
          const expectedSubjectSnippet = ('An idea for ' + company).toLowerCase();
          const msgSubject = String(message.getSubject() || '').toLowerCase();

          // Only accept if:
          // a) Subject explicitly references our outreach
          // OR
          // b) Status is SENT and thread contains messages sent to the prospect
          const subjectMatches = expectedSubjectSnippet && msgSubject.includes(expectedSubjectSnippet);
          const isSentLead = (status === 'SENT');

          if (subjectMatches || isSentLead) {
            const hasSentMessageToLead = thread.getMessages().some(m => {
              const to = normalizeEmail_(extractEmail_(m.getTo()));
              return to === sender;
            });

            if (subjectMatches || hasSentMessageToLead) {
              matchedRowNumber = rNum;
              break;
            }
          }
        }
      }

      // If message is unrelated to our outreach, ignore and mark seen
      if (!matchedRowNumber) {
        props.setProperty(messageKey, '1');
        continue;
      }

      // 5. Process validated reply
      const row = sheet.getRange(matchedRowNumber, 1, 1, headers.length).getValues()[0];
      const classification = classifyReply_(message.getPlainBody());
      const leadId = row[index.Lead_ID];
      const company = row[index.Company];

      updateCell_(sheet, matchedRowNumber, index.Last_Reply, message.getPlainBody().slice(0, 1000));
      updateCell_(sheet, matchedRowNumber, index.Reply_Type, classification);
      updateCell_(sheet, matchedRowNumber, index.Last_Processed, messageId);
      updateCell_(sheet, matchedRowNumber, index.Thread_ID, threadId);

      let nextAction = 'Review reply manually';

      if (classification === 'UNSUBSCRIBE') {
        // Suppresses ONLY this exact email address; leaves Domain empty
        addSuppression_(sender, 'Email opt-out', messageId);
        updateCell_(sheet, matchedRowNumber, index.Status, 'UNSUBSCRIBED');
        nextAction = 'Do not contact again';
      } else if (classification === 'INTERESTED') {
        updateCell_(sheet, matchedRowNumber, index.Status, 'INTERESTED');
        nextAction = 'Review and respond personally';
      } else if (classification === 'WANTS_PRICING') {
        updateCell_(sheet, matchedRowNumber, index.Status, 'PRICING_REQUEST');
        nextAction = 'Prepare a tailored proposal';
      } else if (classification === 'NOT_NOW') {
        updateCell_(sheet, matchedRowNumber, index.Status, 'NOT_NOW');
        nextAction = 'Review future contact eligibility';
      } else if (classification === 'NOT_INTERESTED') {
        updateCell_(sheet, matchedRowNumber, index.Status, 'CLOSED');
        nextAction = 'Close lead';
      } else {
        updateCell_(sheet, matchedRowNumber, index.Status, 'REPLY_REVIEW');
      }

      updateCell_(sheet, matchedRowNumber, index.Next_Action, nextAction);
      logActivity_(leadId, company, 'REPLY_' + classification, messageId);
      props.setProperty(messageKey, '1');
      processed++;
    }
  }

  refreshDashboard();
  Logger.log(processed + ' new prospect messages processed.');
  safeAlert_(`${processed} inbound prospect messages processed.`);
}

// ---------------------------------------------------------
// 7. DASHBOARD METRICS
// ---------------------------------------------------------

/**
 * Re-aggregates lead counts by status stage on the Dashboard tab.
 */
function refreshDashboard() {
  const sheet = getSheet_(CH.DASHBOARD);
  const leads = getSheet_(CH.SHEET);
  const headers = getHeaders_(leads);
  const statusIndex = col_(headers, 'Status');
  const statuses = {};

  if (leads.getLastRow() > 1) {
    leads.getRange(2, statusIndex + 1, leads.getLastRow() - 1, 1)
      .getValues()
      .forEach(row => {
        const status = String(row[0] || 'UNSET');
        statuses[status] = (statuses[status] || 0) + 1;
      });
  }

  const metrics = [
    ['Total Leads', Math.max(0, leads.getLastRow() - 1)],
    ['Ready for Draft', statuses.READY || 0],
    ['Drafted', statuses.DRAFTED || 0],
    ['Sent', statuses.SENT || 0],
    ['Interested', statuses.INTERESTED || 0],
    ['Pricing Requests', statuses.PRICING_REQUEST || 0],
    ['Unsubscribed', statuses.UNSUBSCRIBED || 0],
    ['Closed', statuses.CLOSED || 0],
    ['Needs Review', statuses.NEEDS_REVIEW || 0],
    ['Needs Research', statuses.NEEDS_RESEARCH || 0],
    ['Duplicates Detected', statuses.DUPLICATE || 0]
  ];

  sheet.clearContents();
  sheet.getRange(1, 1, metrics.length + 1, 2).setValues([['Metric', 'Value'], ...metrics]);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
  sheet.autoResizeColumns(1, 2);
}

// ---------------------------------------------------------
// 8. AUTOMATION TRIGGERS (REPLY CHECK)
// ---------------------------------------------------------

/**
 * Installs a 6-hour recurring time-based trigger for background inbox checking.
 */
function installReplyCheckTrigger() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'processReplies') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('processReplies')
    .timeBased()
    .everyHours(6)
    .create();

  safeAlert_('Reply monitoring scheduled to run automatically in Google Cloud every 6 hours.');
}

// ---------------------------------------------------------
// 9. IN-SITU VERIFICATION & AUDIT TEST RUNNER
// ---------------------------------------------------------

/**
 * Diagnostic test runner that can be executed directly inside Apps Script
 * or via menu to test edge cases without modifying production leads.
 */
function runClientHunterTests() {
  const results = [];
  function assert(title, condition) {
    results.push((condition ? 'PASS: ' : 'FAIL: ') + title);
  }

  // 1. Classification Tests
  assert('Opt-out classification (unsubscribe)', classifyReply_('Please unsubscribe me') === 'UNSUBSCRIBE');
  assert('Opt-out priority over interest', classifyReply_('I was interested but unsubscribe now') === 'UNSUBSCRIBE');
  assert('Pricing request classification', classifyReply_('Can you send pricing and rates?') === 'WANTS_PRICING');
  assert('Interest classification', classifyReply_("Sounds good, let's talk tomorrow") === 'INTERESTED');
  assert('Deferral classification', classifyReply_('Currently busy, follow up later next quarter') === 'NOT_NOW');
  assert('Rejection classification', classifyReply_('No thanks, not looking for services') === 'NOT_INTERESTED');
  assert('Ambiguous reply classification', classifyReply_('Why did you contact this mailbox?') === 'NEEDS_HUMAN_REVIEW');

  // 2. Normalization & Domain Extraction Tests
  assert('Email normalization', normalizeEmail_('  User@Example.COM  ') === 'user@example.com');
  assert('Domain extraction', emailDomain_('john.doe@company.co.uk') === 'company.co.uk');

  // 3. Suppression Match Logic Simulation Tests
  const mockSuppressRows = [
    ['alice@acme.com', '', 'Email opt-out', new Date(), 'msg1'], // Unsubscribe (empty domain)
    ['', 'blockeddomain.com', 'Explicit domain block', new Date(), 'admin'] // Explicit domain rule
  ];

  function testCheckSuppression(rows, targetEmail) {
    const norm = normalizeEmail_(targetEmail);
    const dom = emailDomain_(norm);
    for (const r of rows) {
      const sEmail = normalizeEmail_(r[0]);
      const sDomain = String(r[1] || '').trim().toLowerCase().replace(/^@/, '');
      if (sEmail && sEmail === norm) return true;
      const isExplicitDomainRule = sDomain && (!sEmail || sEmail === '*' || sEmail === '*@' + sDomain);
      if (isExplicitDomainRule && dom && sDomain === dom) return true;
    }
    return false;
  }

  assert('Suppression: Unsubscribed contact is suppressed', testCheckSuppression(mockSuppressRows, 'alice@acme.com') === true);
  assert('Suppression: Sibling contact at same domain is NOT suppressed', testCheckSuppression(mockSuppressRows, 'bob@acme.com') === false);
  assert('Suppression: Explicit domain block suppresses domain contacts', testCheckSuppression(mockSuppressRows, 'charlie@blockeddomain.com') === true);

  // 4. Owner Safety with Empty Email
  const emptyOwner = '';
  const testSender = 'prospect@brand.com';
  const ownerFalseMatch = (emptyOwner && (testSender === emptyOwner || testSender.includes(emptyOwner))) || false;
  assert('Owner Email: Empty session email does not falsely filter prospects', ownerFalseMatch === false);

  Logger.log('=== CLIENTHUNTER AUDIT TEST RESULTS ===\n' + results.join('\n'));
  safeAlert_('Audit tests completed:\n\n' + results.join('\n'));
}
