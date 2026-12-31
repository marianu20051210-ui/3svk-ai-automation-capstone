/**
 * ============================================================================
 * 3SVK Ecosystem Platform — Week 2: Automated Outreach Dispatch,
 * Webhook Ingestion & SLA Escalation Engine
 * Task ID: TSK-FACFFF7F | Due: 2027-01-01
 * ============================================================================
 * Tabs Used:
 *  - Clean_Leads     (Week 1 sheet, extended with Week 2 state columns)
 *  - Outreach_Queue  (Auto-created: rendered dry-run/live outreach log)
 *  - Escalations     (Auto-created: DISPATCHED leads breaching 48h SLA)
 *  - Run_Logs        (Week 1/2 sheet: execution metrics & audit trail)
 *
 * Script Properties Required (Project Settings -> Script Properties):
 *  - DRY_RUN         : "true" (default) or "false"
 *  - WEBHOOK_TOKEN   : Shared secret string for doPost(e) authentication
 *  - SLA_ALERT_EMAIL : Email address to receive single digest SLA alert
 * ============================================================================
 */

const W2_CONFIG = {
  SHEETS: {
    CLEAN_LEADS: 'Clean_Leads',
    OUTREACH_QUEUE: 'Outreach_Queue',
    ESCALATIONS: 'Escalations',
    RUN_LOGS: 'Run_Logs',
  },
  MIN_PRIORITY_SCORE: 70,
  SLA_HOURS: 48,
  MIN_DAILY_QUOTA_BUFFER: 10, // Reserve quota so account never hits 0
  MAX_RETRIES: 3,
  BASE_BACKOFF_MS: 500,
  LOCK_TIMEOUT_MS: 15000,
  STATES: {
    NEW: 'NEW',
    QUEUED: 'QUEUED',
    DISPATCHED: 'DISPATCHED',
    REPLIED: 'REPLIED',
    ESCALATED: 'ESCALATED',
    BOUNCED: 'BOUNCED',
  },
  // Valid state transitions to guarantee idempotency
  ALLOWED_TRANSITIONS: {
    '': ['NEW', 'QUEUED'],
    'NEW': ['QUEUED'],
    'QUEUED': ['DISPATCHED', 'REPLIED', 'BOUNCED'],
    'DISPATCHED': ['REPLIED', 'ESCALATED', 'BOUNCED'],
    'ESCALATED': ['REPLIED', 'BOUNCED'],
    'REPLIED': [],
    'BOUNCED': [],
  },
  TEMPLATES: {
    Workflow_Audit: {
      subject: 'Quick Workflow Audit idea for {{company}}',
      body:
        'Hi {{contact_name}},\n\n' +
        'I noticed {{company}} is scaling operations (Priority Score: {{score}}). ' +
        'At 3SVK Ecosystem Platform, we run quick automated workflow audits to eliminate manual handoffs and duplicate lead routing.\n\n' +
        'Would you be open to a 15-minute review this week?\n\n' +
        'Best regards,\n3SVK AI Automation Team\nRef: {{partner_ref_id}}',
    },
    Workshop_Sponsor: {
      subject: 'Partner with 3SVK: AI Workflow Workshop Sponsorship ({{company}})',
      body:
        'Hi {{contact_name}},\n\n' +
        'We are hosting an upcoming hands-on AI Automation & Workflow Engineering workshop and think {{company}} would be a great fit as a Workshop Sponsor.\n\n' +
        'Let me know if I can share the sponsorship deck and expected audience metrics.\n\n' +
        'Best regards,\n3SVK AI Automation Team\nRef: {{partner_ref_id}}',
    },
    Partner_Referral: {
      subject: 'Ecosystem Partner Referral — {{company}} x 3SVK',
      body:
        'Hi {{contact_name}},\n\n' +
        'Following up regarding a potential Partner Referral collaboration between {{company}} and the 3SVK Ecosystem Platform.\n\n' +
        'Our verified lead routing pipeline can seamlessly track referrals with zero duplicate outreach. Happy to send over the partner brief.\n\n' +
        'Best regards,\n3SVK AI Automation Team\nRef: {{partner_ref_id}}',
    },
  },
};

/* ============================================================================
 * 1. MAIN PIPELINE RUNNER (Safe to rerun — Idempotent)
 * ============================================================================ */

/**
 * Executes the full Week 2 outreach dispatch pipeline:
 * 1. Initializes required sheets & columns.
 * 2. Reads Clean_Leads where Score >= 70.
 * 3. Transitions NEW -> QUEUED -> DISPATCHED idempotently.
 * 4. Honors DRY_RUN flag and MailApp.getRemainingDailyQuota().
 * 5. Logs execution metrics to Run_Logs.
 */
function runWeek2Pipeline() {
  const startTime = Date.now();
  const lock = LockService.getScriptLock();
  const stats = {
    runId: 'W2-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    action: 'runWeek2Pipeline',
    dryRun: isDryRun_(),
    processed: 0,
    queued: 0,
    dispatched: 0,
    skippedIdempotent: 0,
    skippedQuota: 0,
    errors: 0,
    notes: '',
  };

  if (!lock.tryLock(W2_CONFIG.LOCK_TIMEOUT_MS)) {
    stats.notes = 'Could not acquire ScriptLock; concurrent execution skipped.';
    logRun_(stats, startTime);
    return stats;
  }

  try {
    ensureWorkbookSetup_();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const leadsSheet = ss.getSheetByName(W2_CONFIG.SHEETS.CLEAN_LEADS);
    const queueSheet = ss.getSheetByName(W2_CONFIG.SHEETS.OUTREACH_QUEUE);

    const data = leadsSheet.getDataRange().getValues();
    if (data.length < 2) {
      stats.notes = 'No rows found in Clean_Leads.';
      logRun_(stats, startTime);
      return stats;
    }

    const headers = data[0].map((h) => String(h).trim());
    const col = indexHeaders_(headers);

    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const rowNum = r + 1;
      const score = Number(row[col.score]) || 0;
      if (score < W2_CONFIG.MIN_PRIORITY_SCORE) continue;

      stats.processed++;

      const currentStatus = String(row[col.outreach_status] || W2_CONFIG.STATES.NEW)
        .trim()
        .toUpperCase();
      const email = String(row[col.email] || '').trim();
      const partnerRefId =
        String(row[col.partner_ref_id] || '').trim() ||
        'REF-' + String(rowNum).padStart(4, '0');
      const existingDispatchKey = String(row[col.idempotency_key] || '').trim();

      // Idempotency check: never re-email already dispatched/replied/escalated leads
      if (
        !canTransition_(currentStatus, W2_CONFIG.STATES.QUEUED) &&
        currentStatus !== W2_CONFIG.STATES.QUEUED
      ) {
        stats.skippedIdempotent++;
        continue;
      }

      const tier = resolveTier_(row[col.tier], score);
      const idempotencyKey =
        existingDispatchKey || computeIdempotencyKey_(partnerRefId, tier);

      // Build dynamic template payload
      const rendered = renderTemplate_(tier, {
        company: row[col.company] || 'your organization',
        contact_name: row[col.contact_name] || 'there',
        score: score,
        partner_ref_id: partnerRefId,
      });

      // Step A: Transition NEW -> QUEUED
      if (currentStatus === '' || currentStatus === W2_CONFIG.STATES.NEW) {
        leadsSheet.getRange(rowNum, col.outreach_status + 1).setValue(W2_CONFIG.STATES.QUEUED);
        leadsSheet.getRange(rowNum, col.tier + 1).setValue(tier);
        leadsSheet.getRange(rowNum, col.partner_ref_id + 1).setValue(partnerRefId);
        leadsSheet.getRange(rowNum, col.idempotency_key + 1).setValue(idempotencyKey);
        leadsSheet.getRange(rowNum, col.last_updated + 1).setValue(new Date().toISOString());
        stats.queued++;
      }

      // Step B: Dispatch (DRY_RUN logs safely without sending live email)
      const nowIso = new Date().toISOString();
      if (stats.dryRun) {
        appendOutreachQueue_(queueSheet, [
          nowIso,
          idempotencyKey,
          partnerRefId,
          email,
          tier,
          rendered.subject,
          rendered.body,
          'DRY_RUN_LOGGED',
          W2_CONFIG.STATES.DISPATCHED,
        ]);

        leadsSheet.getRange(rowNum, col.outreach_status + 1).setValue(W2_CONFIG.STATES.DISPATCHED);
        leadsSheet.getRange(rowNum, col.dispatched_at + 1).setValue(nowIso);
        leadsSheet.getRange(rowNum, col.last_updated + 1).setValue(nowIso);
        stats.dispatched++;
      } else {
        // Live mode quota guardrail
        const remainingQuota = MailApp.getRemainingDailyQuota();
        if (remainingQuota <= W2_CONFIG.MIN_DAILY_QUOTA_BUFFER) {
          stats.skippedQuota++;
          stats.notes = `Quota guardrail triggered (${remainingQuota} remaining).`;
          continue;
        }

        try {
          withExponentialBackoff_(() => {
            MailApp.sendEmail({
              to: email,
              subject: rendered.subject,
              body: rendered.body,
            });
          });

          appendOutreachQueue_(queueSheet, [
            nowIso,
            idempotencyKey,
            partnerRefId,
            email,
            tier,
            rendered.subject,
            rendered.body,
            'LIVE_SENT',
            W2_CONFIG.STATES.DISPATCHED,
          ]);

          leadsSheet.getRange(rowNum, col.outreach_status + 1).setValue(W2_CONFIG.STATES.DISPATCHED);
          leadsSheet.getRange(rowNum, col.dispatched_at + 1).setValue(nowIso);
          leadsSheet.getRange(rowNum, col.last_updated + 1).setValue(nowIso);
          stats.dispatched++;
        } catch (err) {
          stats.errors++;
          appendOutreachQueue_(queueSheet, [
            nowIso,
            idempotencyKey,
            partnerRefId,
            email,
            tier,
            rendered.subject,
            'ERROR: ' + err.message,
            'FAILED',
            W2_CONFIG.STATES.QUEUED,
          ]);
        }
      }
    }

    stats.notes = stats.notes || 'Week 2 pipeline completed cleanly.';
  } catch (err) {
    stats.errors++;
    stats.notes = 'Fatal pipeline error: ' + err.message;
  } finally {
    lock.releaseLock();
    logRun_(stats, startTime);
  }

  return stats;
}

/* ============================================================================
 * 2. WEBHOOK INGESTION ENDPOINT (doPost)
 * ============================================================================ */

/**
 * Accepts JSON POST callbacks for partner replies, meeting bookings, or bounces.
 * Expected JSON payload:
 * {
 *   "token": "<WEBHOOK_TOKEN>",
 *   "partner_ref_id": "REF-0002", // or "email": "partner@example.com"
 *   "event": "replied" | "meeting_booked" | "bounced",
 *   "note": "Optional callback summary"
 * }
 */
function doPost(e) {
  const startTime = Date.now();
  const lock = LockService.getScriptLock();
  const stats = {
    runId: 'WHK-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    action: 'doPost',
    dryRun: isDryRun_(),
    processed: 0,
    queued: 0,
    dispatched: 0,
    skippedIdempotent: 0,
    skippedQuota: 0,
    errors: 0,
    notes: '',
  };

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_(400, { ok: false, error: 'Missing JSON body' });
    }

    const payload = JSON.parse(e.postData.contents);
    const expectedToken = PropertiesService.getScriptProperties().getProperty('WEBHOOK_TOKEN');

    if (!expectedToken || payload.token !== expectedToken) {
      stats.errors++;
      stats.notes = 'Unauthorized webhook token attempt.';
      logRun_(stats, startTime);
      return jsonResponse_(401, { ok: false, error: 'Invalid webhook token' });
    }

    const eventType = String(payload.event || '').trim().toLowerCase();
    const targetStatus =
      eventType === 'bounced'
        ? W2_CONFIG.STATES.BOUNCED
        : W2_CONFIG.STATES.REPLIED;

    if (!lock.tryLock(W2_CONFIG.LOCK_TIMEOUT_MS)) {
      return jsonResponse_(503, { ok: false, error: 'Lock timeout, retry shortly' });
    }

    ensureWorkbookSetup_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const leadsSheet = ss.getSheetByName(W2_CONFIG.SHEETS.CLEAN_LEADS);
    const data = leadsSheet.getDataRange().getValues();
    const col = indexHeaders_(data[0].map((h) => String(h).trim()));

    const lookupRef = String(payload.partner_ref_id || '').trim();
    const lookupEmail = String(payload.email || '').trim().toLowerCase();

    let matchedRow = -1;
    for (let r = 1; r < data.length; r++) {
      const rowRef = String(data[r][col.partner_ref_id] || '').trim();
      const rowEmail = String(data[r][col.email] || '').trim().toLowerCase();
      if ((lookupRef && rowRef === lookupRef) || (lookupEmail && rowEmail === lookupEmail)) {
        matchedRow = r + 1;
        break;
      }
    }

    if (matchedRow === -1) {
      stats.notes = `No matching lead for ref=${lookupRef || 'N/A'} email=${lookupEmail || 'N/A'}`;
      logRun_(stats, startTime);
      return jsonResponse_(404, { ok: false, error: 'Lead not found' });
    }

    const currentStatus = String(
      leadsSheet.getRange(matchedRow, col.outreach_status + 1).getValue() || ''
    )
      .trim()
      .toUpperCase();

    if (!canTransition_(currentStatus, targetStatus)) {
      stats.skippedIdempotent++;
      stats.notes = `Ignored invalid transition ${currentStatus} -> ${targetStatus} on row ${matchedRow}`;
      logRun_(stats, startTime);
      return jsonResponse_(200, {
        ok: true,
        idempotent: true,
        message: stats.notes,
      });
    }

    const nowIso = new Date().toISOString();
    const noteSummary = `${eventType}: ${String(payload.note || '').slice(0, 200)}`;
    leadsSheet.getRange(matchedRow, col.outreach_status + 1).setValue(targetStatus);
    leadsSheet.getRange(matchedRow, col.webhook_event + 1).setValue(noteSummary);
    leadsSheet.getRange(matchedRow, col.last_updated + 1).setValue(nowIso);

    stats.processed = 1;
    stats.notes = `Updated row ${matchedRow} (${currentStatus} -> ${targetStatus}) via webhook.`;
    logRun_(stats, startTime);

    return jsonResponse_(200, {
      ok: true,
      row: matchedRow,
      previous_status: currentStatus,
      new_status: targetStatus,
      event: eventType,
    });
  } catch (err) {
    stats.errors++;
    stats.notes = 'Webhook error: ' + err.message;
    logRun_(stats, startTime);
    return jsonResponse_(400, { ok: false, error: err.message });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/* ============================================================================
 * 3. SLA ESCALATION ENGINE (Time-Driven Trigger — Every 6h or Daily)
 * ============================================================================ */

/**
 * Flags any DISPATCHED lead with no response after 48 hours into Escalations
 * and sends a single digest alert (or logs safely in DRY_RUN mode).
 */
function checkSlaBreaches() {
  const startTime = Date.now();
  const lock = LockService.getScriptLock();
  const stats = {
    runId: 'SLA-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    action: 'checkSlaBreaches',
    dryRun: isDryRun_(),
    processed: 0,
    queued: 0,
    dispatched: 0,
    skippedIdempotent: 0,
    skippedQuota: 0,
    errors: 0,
    notes: '',
  };

  if (!lock.tryLock(W2_CONFIG.LOCK_TIMEOUT_MS)) {
    stats.notes = 'Could not acquire ScriptLock for SLA check.';
    logRun_(stats, startTime);
    return stats;
  }

  try {
    ensureWorkbookSetup_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const leadsSheet = ss.getSheetByName(W2_CONFIG.SHEETS.CLEAN_LEADS);
    const escSheet = ss.getSheetByName(W2_CONFIG.SHEETS.ESCALATIONS);

    const data = leadsSheet.getDataRange().getValues();
    if (data.length < 2) return stats;

    const col = indexHeaders_(data[0].map((h) => String(h).trim()));
    const nowMs = Date.now();
    const slaMs = W2_CONFIG.SLA_HOURS * 60 * 60 * 1000;
    const breached = [];

    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const rowNum = r + 1;
      const status = String(row[col.outreach_status] || '').trim().toUpperCase();
      if (status !== W2_CONFIG.STATES.DISPATCHED) continue;

      const dispatchedRaw = row[col.dispatched_at];
      if (!dispatchedRaw) continue;

      const dispatchedMs = new Date(dispatchedRaw).getTime();
      if (isNaN(dispatchedMs)) continue;

      const elapsedMs = nowMs - dispatchedMs;
      if (elapsedMs < slaMs) continue;

      const hoursElapsed = Math.round((elapsedMs / (60 * 60 * 1000)) * 10) / 10;
      const partnerRefId = String(row[col.partner_ref_id] || '');
      const company = String(row[col.company] || 'Unknown');
      const email = String(row[col.email] || '');
      const nowIso = new Date().toISOString();

      // Update state DISPATCHED -> ESCALATED
      leadsSheet.getRange(rowNum, col.outreach_status + 1).setValue(W2_CONFIG.STATES.ESCALATED);
      leadsSheet.getRange(rowNum, col.last_updated + 1).setValue(nowIso);

      escSheet.appendRow([
        nowIso,
        partnerRefId,
        company,
        email,
        new Date(dispatchedMs).toISOString(),
        hoursElapsed,
        '48h SLA Breach — No Response',
        stats.dryRun ? 'DRY_RUN_DIGEST' : 'ALERT_SENT',
      ]);

      breached.push(`${partnerRefId} | ${company} (${hoursElapsed}h overdue)`);
      stats.processed++;
    }

    // Send a single digest alert for all breached leads
    if (breached.length > 0) {
      const alertEmail = PropertiesService.getScriptProperties().getProperty('SLA_ALERT_EMAIL');
      const digestBody =
        `3SVK SLA Escalation Digest (${breached.length} lead(s) > ${W2_CONFIG.SLA_HOURS}h):\n\n` +
        breached.map((b) => `- ${b}`).join('\n');

      if (!stats.dryRun && alertEmail && MailApp.getRemainingDailyQuota() > W2_CONFIG.MIN_DAILY_QUOTA_BUFFER) {
        withExponentialBackoff_(() => {
          MailApp.sendEmail({
            to: alertEmail,
            subject: `[3SVK SLA Alert] ${breached.length} Dispatched Lead(s) Escalated`,
            body: digestBody,
          });
        });
        stats.dispatched = 1;
      }
      stats.notes = `Escalated ${breached.length} lead(s).`;
    } else {
      stats.notes = 'No SLA breaches detected.';
    }
  } catch (err) {
    stats.errors++;
    stats.notes = 'SLA check error: ' + err.message;
  } finally {
    lock.releaseLock();
    logRun_(stats, startTime);
  }

  return stats;
}

/* ============================================================================
 * 4. SETUP & HELPER UTILITIES
 * ============================================================================ */

/**
 * Run once manually to initialize PropertiesService defaults (safe DRY_RUN=true)
 * and ensure all required tabs & headers exist.
 */
function setupWeek2Environment() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('DRY_RUN')) props.setProperty('DRY_RUN', 'true');
  if (!props.getProperty('WEBHOOK_TOKEN')) {
    props.setProperty('WEBHOOK_TOKEN', '3svk-demo-token-' + Utilities.getUuid().slice(0, 6));
  }
  ensureWorkbookSetup_();
  Logger.log('Week 2 setup complete. DRY_RUN=%s', props.getProperty('DRY_RUN'));
}

function ensureWorkbookSetup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Ensure Outreach_Queue
  let queueSheet = ss.getSheetByName(W2_CONFIG.SHEETS.OUTREACH_QUEUE);
  if (!queueSheet) {
    queueSheet = ss.insertSheet(W2_CONFIG.SHEETS.OUTREACH_QUEUE);
    queueSheet.appendRow([
      'Timestamp',
      'Idempotency_Key',
      'Partner_Ref_ID',
      'Recipient_Email',
      'Template_Tier',
      'Subject',
      'Rendered_Body',
      'Dispatch_Mode',
      'Result_Status',
    ]);
  }

  // Ensure Escalations
  let escSheet = ss.getSheetByName(W2_CONFIG.SHEETS.ESCALATIONS);
  if (!escSheet) {
    escSheet = ss.insertSheet(W2_CONFIG.SHEETS.ESCALATIONS);
    escSheet.appendRow([
      'Escalated_At',
      'Partner_Ref_ID',
      'Company',
      'Email',
      'Dispatched_At',
      'Hours_Elapsed',
      'Reason',
      'Alert_Status',
    ]);
  }

  // Ensure Run_Logs
  let logSheet = ss.getSheetByName(W2_CONFIG.SHEETS.RUN_LOGS);
  if (!logSheet) {
    logSheet = ss.insertSheet(W2_CONFIG.SHEETS.RUN_LOGS);
    logSheet.appendRow([
      'Timestamp',
      'Run_ID',
      'Action',
      'Dry_Run',
      'Processed',
      'Queued',
      'Dispatched',
      'Skipped_Idempotent',
      'Skipped_Quota',
      'Errors',
      'Duration_Ms',
      'Notes',
    ]);
  }

  // Ensure Clean_Leads exists with required Week 2 columns
  let leadsSheet = ss.getSheetByName(W2_CONFIG.SHEETS.CLEAN_LEADS);
  if (!leadsSheet) {
    leadsSheet = ss.insertSheet(W2_CONFIG.SHEETS.CLEAN_LEADS);
    leadsSheet.appendRow([
      'partner_ref_id',
      'company',
      'contact_name',
      'email',
      'score',
      'tier',
      'outreach_status',
      'idempotency_key',
      'dispatched_at',
      'webhook_event',
      'last_updated',
    ]);
  } else {
    const headers = leadsSheet
      .getRange(1, 1, 1, Math.max(leadsSheet.getLastColumn(), 1))
      .getValues()[0]
      .map((h) => String(h).trim());
    const requiredCols = [
      'partner_ref_id',
      'company',
      'contact_name',
      'email',
      'score',
      'tier',
      'outreach_status',
      'idempotency_key',
      'dispatched_at',
      'webhook_event',
      'last_updated',
    ];
    requiredCols.forEach((colName) => {
      if (!headers.includes(colName)) {
        headers.push(colName);
        leadsSheet.getRange(1, headers.length).setValue(colName);
      }
    });
  }
}

function indexHeaders_(headers) {
  const map = {};
  headers.forEach((h, i) => {
    map[String(h).trim().toLowerCase()] = i;
  });
  return map;
}

function resolveTier_(existingTier, score) {
  const t = String(existingTier || '').trim();
  if (W2_CONFIG.TEMPLATES[t]) return t;
  if (score >= 90) return 'Workshop_Sponsor';
  if (score >= 80) return 'Partner_Referral';
  return 'Workflow_Audit';
}

function renderTemplate_(tier, vars) {
  const tpl = W2_CONFIG.TEMPLATES[tier] || W2_CONFIG.TEMPLATES.Workflow_Audit;
  const replace = (str) =>
    str
      .replace(/\{\{company\}\}/g, vars.company)
      .replace(/\{\{contact_name\}\}/g, vars.contact_name)
      .replace(/\{\{score\}\}/g, String(vars.score))
      .replace(/\{\{partner_ref_id\}\}/g, vars.partner_ref_id);
  return { subject: replace(tpl.subject), body: replace(tpl.body) };
}

function computeIdempotencyKey_(partnerRefId, tier) {
  const raw = `${partnerRefId}|${tier}|W2`;
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  return digest
    .map((b) => ('0' + (b & 0xff).toString(16)).slice(-2))
    .join('')
    .slice(0, 16);
}

function canTransition_(fromState, toState) {
  const allowed = W2_CONFIG.ALLOWED_TRANSITIONS[fromState || ''] || [];
  return allowed.includes(toState);
}

function appendOutreachQueue_(sheet, rowValues) {
  sheet.appendRow(rowValues);
}

function isDryRun_() {
  const val = PropertiesService.getScriptProperties().getProperty('DRY_RUN');
  return String(val || 'true').toLowerCase() !== 'false';
}

function withExponentialBackoff_(fn) {
  let attempt = 0;
  while (attempt < W2_CONFIG.MAX_RETRIES) {
    try {
      return fn();
    } catch (err) {
      attempt++;
      if (attempt >= W2_CONFIG.MAX_RETRIES) throw err;
      Utilities.sleep(W2_CONFIG.BASE_BACKOFF_MS * Math.pow(2, attempt - 1));
    }
  }
}

function jsonResponse_(code, obj) {
  // Apps Script ContentService returns HTTP 200; status code is echoed inside JSON
  return ContentService.createTextOutput(
    JSON.stringify({ status_code: code, ...obj })
  ).setMimeType(ContentService.MimeType.JSON);
}

function logRun_(stats, startTime) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName(W2_CONFIG.SHEETS.RUN_LOGS);
    if (!logSheet) return;
    logSheet.appendRow([
      new Date().toISOString(),
      stats.runId,
      stats.action,
      stats.dryRun,
      stats.processed,
      stats.queued,
      stats.dispatched,
      stats.skippedIdempotent,
      stats.skippedQuota,
      stats.errors,
      Date.now() - startTime,
      stats.notes,
    ]);
  } catch (e) {
    Logger.log('Failed to write Run_Logs: ' + e.message);
  }
}

