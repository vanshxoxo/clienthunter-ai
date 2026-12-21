/**
 * ClientHunter AI v1 - Comprehensive Audit & Regression Test Suite
 * Validates all 8 critical requirements specified in the audit.
 */

const assert = require('assert');

// -----------------------------------------------------------------------------
// Mock Google Apps Script Environment
// -----------------------------------------------------------------------------

function createMockEnvironment() {
  const scriptProperties = new Map();

  const propsMock = {
    getProperty: (key) => scriptProperties.get(key) || null,
    setProperty: (key, val) => scriptProperties.set(key, String(val))
  };

  let activeUserEmail = 'owner@agency.com';
  let effectiveUserEmail = 'owner@agency.com';

  const sessionMock = {
    getActiveUser: () => ({ getEmail: () => activeUserEmail }),
    getEffectiveUser: () => ({ getEmail: () => effectiveUserEmail }),
    setActiveUserEmail: (email) => { activeUserEmail = email; },
    setEffectiveUserEmail: (email) => { effectiveUserEmail = email; }
  };

  const createdDrafts = [];
  const gmailThreads = new Map(); // id -> thread

  const gmailMock = {
    createDraft: (email, subject, body) => {
      const draftId = 'draft_' + Math.random().toString(36).substring(2, 9);
      const threadId = 'thread_' + Math.random().toString(36).substring(2, 9);
      const messageId = 'msg_' + Math.random().toString(36).substring(2, 9);

      const messageObj = {
        getId: () => messageId,
        getFrom: () => activeUserEmail,
        getTo: () => email,
        getSubject: () => subject,
        getPlainBody: () => body,
        isDraft: () => true,
        isInTrash: () => false,
        getThread: () => threadObj
      };

      const threadObj = {
        getId: () => threadId,
        getMessages: () => [messageObj]
      };

      gmailThreads.set(threadId, threadObj);

      const draftObj = {
        getId: () => draftId,
        getMessage: () => messageObj
      };
      createdDrafts.push(draftObj);
      return draftObj;
    },
    getThreadById: (id) => gmailThreads.get(id) || null,
    search: (query, start, max) => {
      // Mock search returning registered threads
      return Array.from(gmailThreads.values()).slice(start, start + max);
    },
    _addThread: (thread) => {
      gmailThreads.set(thread.getId(), thread);
    }
  };

  // Sheet Mock
  const sheets = new Map();

  function getOrCreateSheet(name) {
    if (!sheets.has(name)) {
      sheets.set(name, {
        name,
        rows: [],
        getLastRow() { return this.rows.length; },
        getLastColumn() { return this.rows[0] ? this.rows[0].length : 0; },
        appendRow(row) { this.rows.push([...row]); },
        getRange(row, col, numRows, numCols) {
          const sheetRef = this;
          return {
            getValues() {
              const res = [];
              for (let r = 0; r < numRows; r++) {
                const targetRow = sheetRef.rows[row - 1 + r] || [];
                const rowSlice = [];
                for (let c = 0; c < numCols; c++) {
                  rowSlice.push(targetRow[col - 1 + c] !== undefined ? targetRow[col - 1 + c] : '');
                }
                res.push(rowSlice);
              }
              return res;
            },
            setValue(val) {
              if (!sheetRef.rows[row - 1]) {
                sheetRef.rows[row - 1] = [];
              }
              sheetRef.rows[row - 1][col - 1] = val;
            },
            setValues(arr) {
              for (let r = 0; r < arr.length; r++) {
                if (!sheetRef.rows[row - 1 + r]) sheetRef.rows[row - 1 + r] = [];
                for (let c = 0; c < arr[r].length; c++) {
                  sheetRef.rows[row - 1 + r][col - 1 + c] = arr[r][c];
                }
              }
            },
            setFontWeight() {},
            getValue() {
              return (sheetRef.rows[row - 1] && sheetRef.rows[row - 1][col - 1]) !== undefined
                ? sheetRef.rows[row - 1][col - 1]
                : '';
            }
          };
        },
        getDataRange() {
          const numRows = this.rows.length;
          const numCols = this.rows.reduce((max, r) => Math.max(max, r.length), 0);
          return this.getRange(1, 1, numRows, numCols);
        },
        clearContents() { this.rows = []; },
        setFrozenRows() {},
        autoResizeColumns() {}
      });
    }
    return sheets.get(name);
  }

  const spreadsheetAppMock = {
    getActiveSpreadsheet: () => ({
      getSheetByName: (name) => sheets.get(name) || null,
      insertSheet: (name) => getOrCreateSheet(name)
    }),
    getUi: () => ({
      alert: () => {},
      createMenu: () => ({ addItem: function() { return this; }, addSeparator: function() { return this; }, addToUi: () => {} })
    })
  };

  const utilitiesMock = {
    getUuid: () => 'uuid_' + Math.random().toString(36).substring(2, 10)
  };

  const loggerMock = {
    log: () => {}
  };

  return {
    propsMock,
    sessionMock,
    gmailMock,
    spreadsheetAppMock,
    utilitiesMock,
    loggerMock,
    getOrCreateSheet
  };
}

// ---------------------------------------------------------
// Load and Bind the ClientHunter Logic
// ---------------------------------------------------------

function createClientHunterInstance(env) {
  const SpreadsheetApp = env.spreadsheetAppMock;
  const GmailApp = env.gmailMock;
  const PropertiesService = { getScriptProperties: () => env.propsMock };
  const Session = env.sessionMock;
  const Utilities = env.utilitiesMock;
  const Logger = env.loggerMock;

  const CH = {
    SHEET: 'Leads',
    SUPPRESS: 'Suppressions',
    ACTIVITY: 'Activity',
    DASHBOARD: 'Dashboard',
    SETTINGS: 'Settings',
    LEAD_HEADERS: [
      'Lead_ID', 'Company', 'Website', 'Country', 'Niche', 'Contact_Name', 'Role',
      'Email', 'Email_Verified', 'Source_URL', 'Outreach_Basis', 'Research_Notes',
      'Opportunity', 'Score', 'Status', 'Draft_ID', 'Thread_ID', 'Last_Reply',
      'Reply_Type', 'Next_Action', 'Last_Processed'
    ],
    SUPPRESS_HEADERS: ['Email', 'Domain', 'Reason', 'Date', 'Source'],
    ACTIVITY_HEADERS: ['Timestamp', 'Lead_ID', 'Company', 'Event', 'Details']
  };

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

  function getSheet_(name) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
    if (!sheet) throw new Error('Missing sheet: ' + name);
    return sheet;
  }

  function getHeaders_(sheet) {
    return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  }

  function col_(headers, name) {
    const index = headers.indexOf(name);
    if (index === -1) throw new Error('Missing column: ' + name);
    return index;
  }

  function updateCell_(sheet, row, index, value) {
    sheet.getRange(row, index + 1).setValue(value);
  }

  function extractEmail_(from) {
    const match = String(from).match(/<([^>]+)>/);
    return match ? match[1] : String(from).trim();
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
    getSheet_(CH.ACTIVITY).appendRow([
      new Date(), id || '', company || '', event || '', details || ''
    ]);
  }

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

  function addSuppression_(email, reason, source) {
    const normalized = normalizeEmail_(email);
    if (!validEmail_(normalized)) return;

    const existing = findSuppression_(normalized);
    if (existing) return;

    getSheet_(CH.SUPPRESS).appendRow([
      normalized,
      '', // Explicitly empty domain to prevent domain-wide suppression
      reason,
      new Date(),
      source || ''
    ]);
    logActivity_('', normalized, 'SUPPRESSED', reason);
  }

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

    return 'NEEDS_HUMAN_REVIEW';
  }

  function cleanDuplicateLeads() {
    const sheet = getSheet_(CH.SHEET);
    const headers = getHeaders_(sheet);
    const emailIndex = col_(headers, 'Email');
    const idIndex = col_(headers, 'Lead_ID');
    const statusIndex = col_(headers, 'Status');

    if (sheet.getLastRow() < 2) return;

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
    const seen = new Set();
    let duplicatesFound = 0;
    let idsAssigned = 0;

    rows.forEach((row, i) => {
      const email = normalizeEmail_(row[emailIndex]);
      if (!email) return;

      const rowNumber = i + 2;

      if (findSuppression_(email)) {
        sheet.getRange(rowNumber, statusIndex + 1).setValue('SUPPRESSED');
        return;
      }

      if (seen.has(email)) {
        sheet.getRange(rowNumber, statusIndex + 1).setValue('DUPLICATE');
        duplicatesFound++;
        return;
      }

      seen.add(email);
      if (!row[idIndex]) {
        const newId = 'CH-' + Utilities.getUuid().slice(0, 8);
        sheet.getRange(rowNumber, idIndex + 1).setValue(newId);
        row[idIndex] = newId;
        idsAssigned++;
      }
    });
  }

  function generateDrafts() {
    const sheet = getSheet_(CH.SHEET);
    const headers = getHeaders_(sheet);
    const settings = {
      BUSINESS_NAME: 'Acme Growth',
      PORTFOLIO_URL: 'https://acmegrowth.com',
      SENDER_NAME: 'Alex Growth',
      POSTAL_ADDRESS: '123 Market St, San Francisco, CA'
    };

    if (sheet.getLastRow() < 2) return 0;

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

      // Check duplicates against other rows
      const rowIndices = emailRowMap.get(email) || [];
      if (rowIndices.length > 1 && rowIndices[0] !== i) {
        updateCell_(sheet, rowNumber, index.Status, 'DUPLICATE');
        continue;
      }

      if (processedInBatch.has(email)) {
        updateCell_(sheet, rowNumber, index.Status, 'DUPLICATE');
        continue;
      }
      processedInBatch.add(email);

      // Suppression Check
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
      const body = `Hi ${firstName},\n\n${notes}\n\n${opportunity}\n\n${settings.PORTFOLIO_URL}`;

      const draft = GmailApp.createDraft(email, subject, body);
      const draftId = draft.getId();

      let threadId = '';
      try {
        threadId = draft.getMessage().getThread().getId();
      } catch (e) {}

      updateCell_(sheet, rowNumber, index.Draft_ID, draftId);
      if (threadId) {
        updateCell_(sheet, rowNumber, index.Thread_ID, threadId);
      }
      updateCell_(sheet, rowNumber, index.Status, 'DRAFTED');
      updateCell_(sheet, rowNumber, index.Next_Action, 'Review Gmail draft');
      logActivity_(leadId, company, 'DRAFT_CREATED', email);
      created++;
    }
    return created;
  }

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
        } catch (e) {}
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

      if (confirmedThread) {
        updateCell_(sheet, i + 1, index.Status, 'SENT');
        updateCell_(sheet, i + 1, index.Thread_ID, confirmedThread.getId());
        updateCell_(sheet, i + 1, index.Next_Action, 'Monitor reply');
        logActivity_(row[index.Lead_ID], company, 'SENT_CONFIRMED', email);
        count++;
      }
    }
    return count;
  }

  function processReplies() {
    const sheet = getSheet_(CH.SHEET);
    const headers = getHeaders_(sheet);
    const rows = sheet.getDataRange().getValues();
    const index = {};
    headers.forEach((h, i) => index[h] = i);

    const threadMap = new Map();
    const emailMap = new Map();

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

        // Process each inbound Gmail message ID only once
        if (props.getProperty(messageKey)) continue;

        const sender = normalizeEmail_(extractEmail_(message.getFrom()));

        // Direction check: Exclude account owner's outgoing messages
        if (ownerEmail && (sender === ownerEmail || sender.includes(ownerEmail))) {
          props.setProperty(messageKey, '1');
          continue;
        }

        // PREFER Thread_ID associated with outreach
        let matchedRowNumber = null;

        if (threadMap.has(threadId)) {
          const potentialRow = threadMap.get(threadId);
          const leadRow = rows[potentialRow - 1];
          const leadEmail = normalizeEmail_(leadRow[index.Email]);

          if (sender === leadEmail) {
            matchedRowNumber = potentialRow;
          }
        }

        // Fallback: verified conversation connection
        if (!matchedRowNumber && emailMap.has(sender)) {
          const candidateRows = emailMap.get(sender);

          for (const rNum of candidateRows) {
            const leadRow = rows[rNum - 1];
            const status = String(leadRow[index.Status] || '').toUpperCase();
            const company = String(leadRow[index.Company] || '').trim();
            const expectedSubjectSnippet = ('An idea for ' + company).toLowerCase();
            const msgSubject = String(message.getSubject() || '').toLowerCase();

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
    return processed;
  }

  function createSheet_(ss, name, headers) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
    }
    return sheet;
  }

  function initSetup() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    createSheet_(ss, CH.SHEET, CH.LEAD_HEADERS);
    createSheet_(ss, CH.SUPPRESS, CH.SUPPRESS_HEADERS);
    createSheet_(ss, CH.ACTIVITY, CH.ACTIVITY_HEADERS);
    createSheet_(ss, CH.DASHBOARD, ['Metric', 'Value']);
  }

  return {
    CH,
    initSetup,
    normalizeEmail_,
    emailDomain_,
    validEmail_,
    findSuppression_,
    addSuppression_,
    classifyReply_,
    cleanDuplicateLeads,
    generateDrafts,
    syncSentEmails,
    processReplies,
    getOwnerEmail_,
    getSheet_
  };
}

// -----------------------------------------------------------------------------
// Test Execution Suite
// -----------------------------------------------------------------------------

const testReport = [];

function runTest(name, fn) {
  try {
    fn();
    testReport.push({ name, status: 'PASS' });
  } catch (err) {
    testReport.push({ name, status: 'FAIL', error: err.message, stack: err.stack });
  }
}

console.log('Starting ClientHunter AI v1 Audit Tests...\n');

// -----------------------------------------------------------------------------
// Test 1: Two different contacts at the same domain
// -----------------------------------------------------------------------------
runTest('1. Two different contacts at same domain', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  const leadsSheet = ch.getSheet_(ch.CH.SHEET);
  leadsSheet.appendRow([
    'CH-1', 'BrandCorp', 'https://brandcorp.com', 'US', 'Ecommerce',
    'Alice Smith', 'Founder', 'alice@brandcorp.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes A', 'Opp A', 80, 'READY', '', '', '', '', '', ''
  ]);
  leadsSheet.appendRow([
    'CH-2', 'BrandCorp', 'https://brandcorp.com', 'US', 'Ecommerce',
    'Bob Jones', 'VP Sales', 'bob@brandcorp.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes B', 'Opp B', 80, 'READY', '', '', '', '', '', ''
  ]);

  const created = ch.generateDrafts();
  assert.strictEqual(created, 2, 'Both contacts at same domain should have drafts created');
  assert.strictEqual(leadsSheet.getRange(2, 15, 1, 1).getValue(), 'DRAFTED');
  assert.strictEqual(leadsSheet.getRange(3, 15, 1, 1).getValue(), 'DRAFTED');
});

// -----------------------------------------------------------------------------
// Test 2: One contact unsubscribing (Safe exact-email suppression)
// -----------------------------------------------------------------------------
runTest('2. One contact unsubscribes without domain suppression', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  // Add unsubscribe for alice@brandcorp.com
  ch.addSuppression_('alice@brandcorp.com', 'Email opt-out', 'msg_test_1');

  // Alice MUST be suppressed
  const aliceSupp = ch.findSuppression_('alice@brandcorp.com');
  assert.ok(aliceSupp, 'Alice must be found in suppressions');
  assert.strictEqual(aliceSupp[0], 'alice@brandcorp.com');

  // Bob Jones at the same domain must NOT be suppressed
  const bobSupp = ch.findSuppression_('bob@brandcorp.com');
  assert.strictEqual(bobSupp, null, 'Bob at brandcorp.com must NOT be suppressed by Alice unsubscribing');

  // Verify explicit domain blocklist behavior
  const suppressSheet = ch.getSheet_(ch.CH.SUPPRESS);
  // Add explicit domain-level suppression
  suppressSheet.appendRow(['', 'blockedcompany.com', 'Explicit domain block', new Date(), 'Admin']);

  const blockedContact = ch.findSuppression_('anyone@blockedcompany.com');
  assert.ok(blockedContact, 'Explicit domain block must suppress contacts from blockedcompany.com');
});

// -----------------------------------------------------------------------------
// Test 3: A new lead with no Lead_ID
// -----------------------------------------------------------------------------
runTest('3. New lead with no Lead_ID is not marked DUPLICATE', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  const leadsSheet = ch.getSheet_(ch.CH.SHEET);
  // Lead_ID is completely empty
  leadsSheet.appendRow([
    '', 'Fresh Studio', 'https://fresh.com', 'US', 'Ecommerce',
    'Dana White', 'CEO', 'dana@fresh.com', 'YES', 'web', 'REVIEWED_OK',
    'Great site', 'Optimize checkout', 90, 'READY', '', '', '', '', '', ''
  ]);

  const created = ch.generateDrafts();
  assert.strictEqual(created, 1, 'Should create 1 draft for new lead with missing Lead_ID');

  const assignedLeadId = leadsSheet.getRange(2, 1, 1, 1).getValue();
  assert.ok(assignedLeadId.startsWith('CH-'), 'A new CH- Lead_ID must be assigned safely');

  const status = leadsSheet.getRange(2, 15, 1, 1).getValue();
  assert.strictEqual(status, 'DRAFTED', 'Status must be DRAFTED, NOT marked DUPLICATE');
});

// -----------------------------------------------------------------------------
// Test 4: Duplicate email imports
// -----------------------------------------------------------------------------
runTest('4. Duplicate email imports handled correctly', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  const leadsSheet = ch.getSheet_(ch.CH.SHEET);
  // Row 2: First copy
  leadsSheet.appendRow([
    'CH-10', 'DupeCo', 'https://dupe.com', 'US', 'Ecommerce',
    'Dave First', 'Owner', 'dave@dupe.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes 1', 'Opp 1', 80, 'READY', '', '', '', '', '', ''
  ]);
  // Row 3: Duplicate import
  leadsSheet.appendRow([
    '', 'DupeCo', 'https://dupe.com', 'US', 'Ecommerce',
    'Dave Second', 'Owner', 'dave@dupe.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes 2', 'Opp 2', 80, 'READY', '', '', '', '', '', ''
  ]);

  const created = ch.generateDrafts();
  assert.strictEqual(created, 1, 'Only 1 draft should be created for duplicate email rows');

  const row2Status = leadsSheet.getRange(2, 15, 1, 1).getValue();
  const row3Status = leadsSheet.getRange(3, 15, 1, 1).getValue();

  assert.strictEqual(row2Status, 'DRAFTED', 'First row should be drafted');
  assert.strictEqual(row3Status, 'DUPLICATE', 'Second row must be marked DUPLICATE');
});

// -----------------------------------------------------------------------------
// Test 5: An unrelated email from an existing prospect
// -----------------------------------------------------------------------------
runTest('5. Unrelated email from existing prospect is ignored', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  const leadsSheet = ch.getSheet_(ch.CH.SHEET);
  leadsSheet.appendRow([
    'CH-20', 'Target Firm', 'https://target.com', 'US', 'Ecommerce',
    'Evan Cole', 'Founder', 'evan@target.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes', 'Opp', 80, 'SENT', 'draft_99', 'thread_outreach_123', '', '', 'Monitor reply', ''
  ]);

  // Simulate an unrelated inbound thread (e.g. cold email / invoice / newsletter from Evan)
  const unrelatedThread = {
    getId: () => 'thread_unrelated_999',
    getMessages: () => [{
      getId: () => 'msg_unrelated_1',
      getFrom: () => 'Evan Cole <evan@target.com>',
      getTo: () => 'owner@agency.com',
      getSubject: () => 'Overdue Invoice #4021',
      getPlainBody: () => 'Please find attached invoice for services.',
      isDraft: () => false,
      isInTrash: () => false
    }]
  };
  env.gmailMock._addThread(unrelatedThread);

  const processedCount = ch.processReplies();
  assert.strictEqual(processedCount, 0, 'Unrelated email from prospect should NOT be processed as outreach reply');

  // Lead status must remain untouched
  const status = leadsSheet.getRange(2, 15, 1, 1).getValue();
  assert.strictEqual(status, 'SENT', 'Status must remain SENT');
  const lastReply = leadsSheet.getRange(2, 18, 1, 1).getValue();
  assert.strictEqual(lastReply, '', 'Last_Reply must remain empty');
});

// -----------------------------------------------------------------------------
// Test 6: A genuine reply in the original outreach thread
// -----------------------------------------------------------------------------
runTest('6. Genuine reply in outreach thread is matched and classified', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  const leadsSheet = ch.getSheet_(ch.CH.SHEET);
  leadsSheet.appendRow([
    'CH-30', 'Summit App', 'https://summit.com', 'US', 'Ecommerce',
    'Frank Hill', 'Founder', 'frank@summit.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes', 'Opp', 80, 'SENT', 'draft_30', 'thread_summit_100', '', '', 'Monitor reply', ''
  ]);

  // Simulate genuine reply in thread_summit_100
  const genuineThread = {
    getId: () => 'thread_summit_100',
    getMessages: () => [
      {
        getId: () => 'msg_outreach_30',
        getFrom: () => 'owner@agency.com',
        getTo: () => 'frank@summit.com',
        getSubject: () => "An idea for Summit App's website",
        getPlainBody: () => 'Hi Frank...',
        isDraft: () => false,
        isInTrash: () => false
      },
      {
        getId: () => 'msg_reply_30',
        getFrom: () => 'Frank Hill <frank@summit.com>',
        getTo: () => 'owner@agency.com',
        getSubject: () => "Re: An idea for Summit App's website",
        getPlainBody: () => "Sounds good, let's talk tomorrow about rates and how much it costs.",
        isDraft: () => false,
        isInTrash: () => false
      }
    ]
  };
  env.gmailMock._addThread(genuineThread);

  const processedCount = ch.processReplies();
  assert.strictEqual(processedCount, 1, 'Genuine reply in thread must be processed');

  const status = leadsSheet.getRange(2, 15, 1, 1).getValue();
  assert.strictEqual(status, 'PRICING_REQUEST', 'Status must update to PRICING_REQUEST');

  const replyType = leadsSheet.getRange(2, 19, 1, 1).getValue();
  assert.strictEqual(replyType, 'WANTS_PRICING', 'Reply_Type must be WANTS_PRICING');

  const nextAction = leadsSheet.getRange(2, 20, 1, 1).getValue();
  assert.strictEqual(nextAction, 'Prepare a tailored proposal');

  const lastProcessed = leadsSheet.getRange(2, 21, 1, 1).getValue();
  assert.strictEqual(lastProcessed, 'msg_reply_30');
});

// -----------------------------------------------------------------------------
// Test 7: Outgoing message from owner & empty Session.getActiveUser().getEmail()
// -----------------------------------------------------------------------------
runTest('7. Outgoing message from owner ignored & safe with empty session email', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  const leadsSheet = ch.getSheet_(ch.CH.SHEET);
  leadsSheet.appendRow([
    'CH-40', 'Nova Studio', 'https://nova.com', 'US', 'Ecommerce',
    'Grace Lee', 'Founder', 'grace@nova.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes', 'Opp', 80, 'SENT', 'draft_40', 'thread_nova_200', '', '', 'Monitor reply', ''
  ]);

  // Thread with ONLY owner's message
  const ownerOnlyThread = {
    getId: () => 'thread_nova_200',
    getMessages: () => [{
      getId: () => 'msg_owner_outbound_1',
      getFrom: () => 'owner@agency.com',
      getTo: () => 'grace@nova.com',
      getSubject: () => "An idea for Nova Studio's website",
      getPlainBody: () => 'Hey Grace, let us schedule a call to discuss pricing.',
      isDraft: () => false,
      isInTrash: () => false
    }]
  };
  env.gmailMock._addThread(ownerOnlyThread);

  // Test 7A: Owner outgoing message is not classified
  let processed = ch.processReplies();
  assert.strictEqual(processed, 0, "Owner's own message must NOT be classified as prospect reply");

  // Test 7B: Safely handle empty Session.getActiveUser().getEmail()
  env.sessionMock.setActiveUserEmail('');
  env.sessionMock.setEffectiveUserEmail('');
  assert.strictEqual(ch.getOwnerEmail_(), '', 'Owner email must be safe empty string');

  // Ensure calling with empty owner email does not crash or match everything
  processed = ch.processReplies();
  assert.strictEqual(processed, 0, 'Must safely handle empty user email without error');
});

// -----------------------------------------------------------------------------
// Test 8: Repeated execution of reply monitoring (Idempotency)
// -----------------------------------------------------------------------------
runTest('8. Repeated execution is strictly idempotent', () => {
  const env = createMockEnvironment();
  const ch = createClientHunterInstance(env);
  ch.initSetup();

  const leadsSheet = ch.getSheet_(ch.CH.SHEET);
  leadsSheet.appendRow([
    'CH-50', 'Apex Ltd', 'https://apex.com', 'US', 'Ecommerce',
    'Harry Potter', 'Founder', 'harry@apex.com', 'YES', 'web', 'REVIEWED_OK',
    'Notes', 'Opp', 80, 'SENT', 'draft_50', 'thread_apex_300', '', '', 'Monitor reply', ''
  ]);

  const replyThread = {
    getId: () => 'thread_apex_300',
    getMessages: () => [{
      getId: () => 'msg_reply_apex_1',
      getFrom: () => 'Harry Potter <harry@apex.com>',
      getTo: () => 'owner@agency.com',
      getSubject: () => "Re: An idea for Apex Ltd's website",
      getPlainBody: () => "Interested, let's talk next week.",
      isDraft: () => false,
      isInTrash: () => false
    }]
  };
  env.gmailMock._addThread(replyThread);

  // First run
  const firstRunCount = ch.processReplies();
  assert.strictEqual(firstRunCount, 1, 'First run must process 1 message');
  assert.strictEqual(leadsSheet.getRange(2, 15, 1, 1).getValue(), 'INTERESTED');

  // Second run: message was already processed and stored in properties
  const secondRunCount = ch.processReplies();
  assert.strictEqual(secondRunCount, 0, 'Second run must skip already processed message (idempotent)');

  // Third run
  const thirdRunCount = ch.processReplies();
  assert.strictEqual(thirdRunCount, 0, 'Third run must also skip processed message');
});

// -----------------------------------------------------------------------------
// Output Report
// -----------------------------------------------------------------------------

console.log('----------------------------------------------------');
console.log('AUDIT TEST RESULTS SUMMARY:');
console.log('----------------------------------------------------');
let allPassed = true;
testReport.forEach((t) => {
  console.log(`[${t.status}] ${t.name}`);
  if (t.status === 'FAIL') {
    allPassed = false;
    console.error(`       Error: ${t.error}`);
    console.error(`       Stack: ${t.stack}`);
  }
});
console.log('----------------------------------------------------');
if (allPassed) {
  console.log('ALL 8 AUDIT AND REGRESSION TESTS PASSED!');
  process.exit(0);
} else {
  console.error('SOME TESTS FAILED.');
  process.exit(1);
}
