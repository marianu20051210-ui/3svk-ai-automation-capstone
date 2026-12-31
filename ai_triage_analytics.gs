/**
 * 3SVK Ecosystem Platform — Week 3 Internship Task (TSK-979B8DDD)
 * File: ai_triage_analytics.gs
 * Author: Mari Anu M (Anu)
 * Due: 2027-01-08
 *
 * Scope:
 * 1. AI Reply Intent Classifier (with strict JSON validation + deterministic fallback)
 * 2. Human-in-the-Loop Approval Queue (Approval_Queue tab)
 * 3. Suppression & Opt-Out Compliance Engine (Suppression_List tab)
 * 4. Executive KPI & Funnel Summary Dashboard (Ops_Summary tab)
 * 5. LockService, exponential backoff, snippet masking, and Run_Logs auditing
 */

const W3_CONFIG = {
  DRY_RUN: true, // Keep true for evaluation — never sends live emails
  CONFIDENCE_THRESHOLD: 0.75,
  MAX_LLM_RETRIES: 3,
  BASE_BACKOFF_MS: 800,
  DAILY_EMAIL_QUOTA: 100,
  ALLOWED_INTENTS: [
    'INTERESTED_DEMO',
    'SPONSOR_INQUIRY',
    'NOT_NOW',
    'UNSUBSCRIBE',
    'UNKNOWN'
  ],
  TABS: {
    RAW: 'Raw_Leads',
    CLEAN: 'Clean_Leads',
    OUTREACH: 'Outreach_Queue',
    ESCALATIONS: 'Escalations',
    WEBHOOK: 'Webhook_Log',
    RUN_LOGS: 'Run_Logs',
    APPROVAL: 'Approval_Queue',
    SUPPRESSION: 'Suppression_List',
    OPS_SUMMARY: 'Ops_Summary'
  }
};

// ============================================================================
// 1. UTILITY & HYGIENE HELPERS
// ============================================================================

/**
 * Masks sensitive reply text before writing to Run_Logs so no PII leaks.
 */
function maskSnippet(text) {
  if (!text) return '[empty]';
  const cleaned = String(text).replace(/\s+/g, ' ').trim();
  const redacted = cleaned
    .replace(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g, '[email-redacted]')
    .replace(/\+?\d[\d\s\-()]{7,}\d/g, '[phone-redacted]');
  return redacted.length > 48 ? redacted.substring(0, 48) + '...' : redacted;
}

/**
 * Extracts normalized domain from an email address.
 */
function extractDomain(email) {
  if (!email || String(email).indexOf('@') === -1) return '';
  return String(email).split('@')[1].trim().toLowerCase();
}

/**
 * Ensures a sheet tab exists and has the expected header row.
 */
function ensureTab(ss, tabName, headers) {
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    if (headers && headers.length > 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  } else if (sheet.getLastRow() === 0 && headers && headers.length > 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Appends an audit row to Run_Logs.
 */
function logRun(stage, status, message, details) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ensureTab(ss, W3_CONFIG.TABS.RUN_LOGS, [
    'Timestamp', 'Stage', 'Status', 'Message', 'Details'
  ]);
  sheet.appendRow([
    new Date().toISOString(),
    stage,
    status,
    message,
    details ? String(details).substring(0, 300) : ''
  ]);
}

// ============================================================================
// 2. AI REPLY INTENT CLASSIFIER (WITH DETERMINISTIC FALLBACK)
// ============================================================================

/**
 * Validates that parsed JSON strictly matches {intent, confidence, next_action}.
 */
function validateClassificationSchema(obj) {
  if (!obj || typeof obj !== 'object') return { valid: false, reason: 'Not a JSON object' };
  if (W3_CONFIG.ALLOWED_INTENTS.indexOf(obj.intent) === -1) {
    return { valid: false, reason: 'Invalid intent: ' + obj.intent };
  }
  const conf = Number(obj.confidence);
  if (isNaN(conf) || conf < 0 || conf > 1) {
    return { valid: false, reason: 'Confidence out of [0, 1] range' };
  }
  if (!obj.next_action || typeof obj.next_action !== 'string') {
    return { valid: false, reason: 'Missing or invalid next_action' };
  }
  return {
    valid: true,
    data: {
      intent: obj.intent,
      confidence: Number(conf.toFixed(2)),
      next_action: obj.next_action.trim()
    }
  };
}

/**
 * Deterministic keyword/rule classifier used offline or when LLM fails.
 */
function deterministicClassify(replyText) {
  const text = String(replyText || '').toLowerCase();

  // Compliance-first: always check opt-out / bounce signals first
  if (/\b(unsubscribe|opt[\s-]?out|remove me|stop emailing|do not contact|bounce|undeliverable|invalid address)\b/.test(text)) {
    return {
      intent: 'UNSUBSCRIBE',
      confidence: 0.96,
      next_action: 'ADD_TO_SUPPRESSION_LIST',
      source: 'FALLBACK_RULE'
    };
  }
  if (/\b(sponsor|sponsorship|partner|partnership|co-brand|event package|tier)\b/.test(text)) {
    return {
      intent: 'SPONSOR_INQUIRY',
      confidence: 0.88,
      next_action: 'ROUTE_TO_APPROVAL_QUEUE',
      source: 'FALLBACK_RULE'
    };
  }
  if (/\b(demo|schedule|call|meeting|book|interested|walkthrough|pricing|show me)\b/.test(text)) {
    return {
      intent: 'INTERESTED_DEMO',
      confidence: 0.85,
      next_action: 'ROUTE_TO_APPROVAL_QUEUE',
      source: 'FALLBACK_RULE'
    };
  }
  if (/\b(not now|next quarter|busy|later|maybe next|no budget right now|follow up in)\b/.test(text)) {
    return {
      intent: 'NOT_NOW',
      confidence: 0.78,
      next_action: 'SCHEDULE_NURTURE_LATER',
      source: 'FALLBACK_RULE'
    };
  }

  return {
    intent: 'UNKNOWN',
    confidence: 0.45,
    next_action: 'ROUTE_TO_APPROVAL_QUEUE',
    source: 'FALLBACK_RULE'
  };
}

/**
 * Calls configurable LLM endpoint with exponential backoff.
 * Falls back cleanly to deterministicClassify() if keys are missing,
 * rate-limited, or response JSON fails schema validation.
 *
 * @param {string} replyText - Synthetic reply body
 * @param {Object} stats - Mutable stats object tracking llmCalls & fallbacks
 * @returns {{intent: string, confidence: number, next_action: string, source: string}}
 */
function classifyReplyIntent(replyText, stats) {
  if (stats) stats.totalClassified = (stats.totalClassified || 0) + 1;

  const props = PropertiesService.getScriptProperties();
  const apiUrl = props.getProperty('LLM_API_URL');
  const apiKey = props.getProperty('LLM_API_KEY');

  // If credentials are absent, fall back immediately without throwing
  if (!apiUrl || !apiKey) {
    if (stats) stats.fallbackCount = (stats.fallbackCount || 0) + 1;
    logRun('CLASSIFY', 'FALLBACK', 'Missing LLM_API_URL or LLM_API_KEY; using rule engine', maskSnippet(replyText));
    return deterministicClassify(replyText);
  }

  const prompt =
    'Classify this B2B reply into strict JSON only with keys ' +
    '{intent, confidence, next_action}. ' +
    'Allowed intents: INTERESTED_DEMO, SPONSOR_INQUIRY, NOT_NOW, UNSUBSCRIBE, UNKNOWN. ' +
    'confidence must be a number between 0 and 1. Reply: ' + JSON.stringify(replyText);

  const payload = {
    model: props.getProperty('LLM_MODEL') || 'gpt-4o-mini',
    messages: [
      { role: 'system', content: 'Return strict valid JSON only. No markdown fences.' },
      { role: 'user', content: prompt }
    ],
    temperature: 0
  };

  for (let attempt = 0; attempt < W3_CONFIG.MAX_LLM_RETRIES; attempt++) {
    try {
      const response = UrlFetchApp.fetch(apiUrl, {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + apiKey },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      const code = response.getResponseCode();
      if (code === 200) {
        const body = JSON.parse(response.getContentText());
        const rawContent =
          (body.choices && body.choices[0] && body.choices[0].message && body.choices[0].message.content) ||
          response.getContentText();
        const cleaned = String(rawContent).replace(/```json|```/g, '').trim();
        const parsed = JSON.parse(cleaned);
        const validation = validateClassificationSchema(parsed);

        if (validation.valid) {
          if (stats) stats.llmSuccessCount = (stats.llmSuccessCount || 0) + 1;
          return {
            intent: validation.data.intent,
            confidence: validation.data.confidence,
            next_action: validation.data.next_action,
            source: 'LLM_LIVE'
          };
        }
        logRun('CLASSIFY', 'SCHEMA_FAIL', validation.reason, maskSnippet(replyText));
        break; // Invalid schema — fall back immediately
      }

      if (code === 429 || code >= 500) {
        const sleepMs = W3_CONFIG.BASE_BACKOFF_MS * Math.pow(2, attempt);
        Utilities.sleep(sleepMs);
        continue;
      }

      logRun('CLASSIFY', 'HTTP_ERROR', 'HTTP ' + code + ' from LLM endpoint', maskSnippet(replyText));
      break;
    } catch (err) {
      logRun('CLASSIFY', 'RETRY_ERROR', 'Attempt ' + (attempt + 1) + ': ' + err.message, maskSnippet(replyText));
      if (attempt < W3_CONFIG.MAX_LLM_RETRIES - 1) {
        Utilities.sleep(W3_CONFIG.BASE_BACKOFF_MS * Math.pow(2, attempt));
      }
    }
  }

  if (stats) stats.fallbackCount = (stats.fallbackCount || 0) + 1;
  return deterministicClassify(replyText);
}

// ============================================================================
// 3. SUPPRESSION & OPT-OUT COMPLIANCE ENGINE
// ============================================================================

/**
 * Checks whether an email or its domain exists in Suppression_List.
 * Call this before queuing or dispatching any outreach message.
 */
function isSuppressed(email, domain) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ensureTab(ss, W3_CONFIG.TABS.SUPPRESSION, [
    'Suppressed_At', 'Email', 'Domain', 'Reason', 'Source', 'Permanent'
  ]);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const targetEmail = String(email || '').trim().toLowerCase();
  const targetDomain = String(domain || extractDomain(email)).trim().toLowerCase();
  const rows = sheet.getRange(2, 2, lastRow - 1, 2).getValues();

  for (let i = 0; i < rows.length; i++) {
    const rowEmail = String(rows[i][0] || '').trim().toLowerCase();
    const rowDomain = String(rows[i][1] || '').trim().toLowerCase();
    if ((targetEmail && rowEmail === targetEmail) || (targetDomain && rowDomain === targetDomain)) {
      return true;
    }
  }
  return false;
}

/**
 * Permanently adds an email/domain to Suppression_List (idempotent, LockService-safe).
 */
function addToSuppressionList(email, reason, source) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const normEmail = String(email || '').trim().toLowerCase();
    const domain = extractDomain(normEmail);
    if (!normEmail && !domain) return false;

    if (isSuppressed(normEmail, domain)) return false; // Already suppressed

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ensureTab(ss, W3_CONFIG.TABS.SUPPRESSION, [
      'Suppressed_At', 'Email', 'Domain', 'Reason', 'Source', 'Permanent'
    ]);
    sheet.appendRow([
      new Date().toISOString(),
      normEmail,
      domain,
      reason || 'UNSUBSCRIBE',
      source || 'AUTO_TRIAGE',
      'TRUE'
    ]);
    logRun('SUPPRESSION', 'ADDED', 'Suppressed ' + domain, 'Reason: ' + reason);
    return true;
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 4. HUMAN-IN-THE-LOOP APPROVAL QUEUE
// ============================================================================

/**
 * Generates a safe drafted follow-up template based on classified intent.
 */
function buildDraftFollowUp(leadName, intent) {
  const safeName = leadName || 'there';
  switch (intent) {
    case 'INTERESTED_DEMO':
      return 'Hi ' + safeName + ', thanks for your interest! Happy to walk you through a 15-minute demo. Would Tuesday or Thursday morning work for you?';
    case 'SPONSOR_INQUIRY':
      return 'Hi ' + safeName + ', thank you for reaching out about sponsorship opportunities. I can share our partnership deck and tier options once confirmed.';
    default:
      return 'Hi ' + safeName + ', thanks for your reply. Let us know how we can best support your team and we will follow up accordingly.';
  }
}

/**
 * Routes high-value (INTERESTED_DEMO, SPONSOR_INQUIRY) or low-confidence (< 0.75)
 * replies into Approval_Queue with PENDING_REVIEW status.
 */
function routeToApprovalQueue(replyObj, classification) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ensureTab(ss, W3_CONFIG.TABS.APPROVAL, [
      'Queue_ID', 'Timestamp', 'Lead_Email', 'Lead_Name', 'Tier',
      'Intent', 'Confidence', 'Classifier_Source', 'Draft_Follow_Up',
      'Approval_Status', 'Reviewer_Notes'
    ]);

    const queueId = 'APR-' + Utilities.getUuid().substring(0, 8).toUpperCase();
    const draft = buildDraftFollowUp(replyObj.name, classification.intent);

    sheet.appendRow([
      queueId,
      new Date().toISOString(),
      replyObj.email,
      replyObj.name,
      replyObj.tier || 'Tier 2',
      classification.intent,
      classification.confidence,
      classification.source,
      draft,
      'PENDING_REVIEW',
      ''
    ]);
    logRun('APPROVAL_QUEUE', 'ROUTED', queueId + ' -> ' + classification.intent, maskSnippet(replyObj.text));
    return queueId;
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 5. EXECUTIVE KPI & FUNNEL SUMMARY DASHBOARD (Ops_Summary)
// ============================================================================

/**
 * Populates Ops_Summary with funnel metrics, avg fit score by Tier,
 * LLM fallback rate, and daily quota health.
 */
function buildKpiSummary(stats) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ensureTab(ss, W3_CONFIG.TABS.OPS_SUMMARY, []);
  sheet.clear();

  const countDataRows = function(tabName) {
    const sh = ss.getSheetByName(tabName);
    return sh && sh.getLastRow() > 1 ? sh.getLastRow() - 1 : 0;
  };

  const rawCount = countDataRows(W3_CONFIG.TABS.RAW);
  const cleanCount = countDataRows(W3_CONFIG.TABS.CLEAN);
  const queuedCount = countDataRows(W3_CONFIG.TABS.OUTREACH);
  const escalatedCount = countDataRows(W3_CONFIG.TABS.ESCALATIONS);
  const webhookCount = countDataRows(W3_CONFIG.TABS.WEBHOOK);
  const suppressedCount = countDataRows(W3_CONFIG.TABS.SUPPRESSION);

  // Approval_Queue breakdown
  const aprSheet = ss.getSheetByName(W3_CONFIG.TABS.APPROVAL);
  let pendingCount = 0;
  let approvedCount = 0;
  let rejectedCount = 0;
  if (aprSheet && aprSheet.getLastRow() > 1) {
    const statuses = aprSheet.getRange(2, 10, aprSheet.getLastRow() - 1, 1).getValues();
    statuses.forEach(function(r) {
      const s = String(r[0] || '').trim().toUpperCase();
      if (s === 'APPROVED') approvedCount++;
      else if (s === 'REJECTED') rejectedCount++;
      else pendingCount++;
    });
  }

  // Average Fit Score by Tier from Clean_Leads (if present)
  const tierScores = {};
  const cleanSheet = ss.getSheetByName(W3_CONFIG.TABS.CLEAN);
  if (cleanSheet && cleanSheet.getLastRow() > 1) {
    const headers = cleanSheet.getRange(1, 1, 1, cleanSheet.getLastColumn()).getValues()[0];
    const tierIdx = headers.findIndex(h => /tier/i.test(String(h)));
    const scoreIdx = headers.findIndex(h => /score/i.test(String(h)));
    if (tierIdx !== -1 && scoreIdx !== -1) {
      const rows = cleanSheet.getRange(2, 1, cleanSheet.getLastRow() - 1, headers.length).getValues();
      rows.forEach(function(r) {
        const t = String(r[tierIdx] || 'Unassigned');
        const sc = Number(r[scoreIdx]);
        if (!isNaN(sc)) {
          if (!tierScores[t]) tierScores[t] = { sum: 0, count: 0 };
          tierScores[t].sum += sc;
          tierScores[t].count++;
        }
      });
    }
  }

  const totalClassified = (stats && stats.totalClassified) || 0;
  const fallbackCount = (stats && stats.fallbackCount) || 0;
  const fallbackRate = totalClassified > 0 ? ((fallbackCount / totalClassified) * 100).toFixed(1) + '%' : '0.0%';

  const dispatchedEst = Math.max(queuedCount - suppressedCount, 0);
  const quotaUsedPct = ((dispatchedEst / W3_CONFIG.DAILY_EMAIL_QUOTA) * 100).toFixed(1) + '%';

  const report = [
    ['3SVK Ops Summary Dashboard — Week 3 (TSK-979B8DDD)', '', 'Generated: ' + new Date().toISOString()],
    ['Mode', W3_CONFIG.DRY_RUN ? 'DRY_RUN (Safe Simulation)' : 'LIVE', ''],
    ['', '', ''],
    ['FUNNEL STAGE METRICS', 'Count', 'Notes'],
    ['Raw Leads', rawCount, 'From Raw_Leads (if present)'],
    ['Clean Leads', cleanCount, 'From Clean_Leads'],
    ['Queued Outreach', queuedCount, 'From Outreach_Queue'],
    ['Dispatched (est., post-suppression)', dispatchedEst, 'Queued minus Suppressed'],
    ['Replied / Webhook Events', webhookCount + totalClassified, 'Webhook_Log + current batch'],
    ['Escalated', escalatedCount, 'From Escalations'],
    ['Approval Queue — Pending', pendingCount, 'Awaiting human sign-off'],
    ['Approval Queue — Approved', approvedCount, 'Cleared for dispatch'],
    ['Approval Queue — Rejected', rejectedCount, 'Held back by reviewer'],
    ['Suppressed (Opt-Out / Bounce)', suppressedCount, 'Permanent Suppression_List'],
    ['', '', ''],
    ['AI / LLM & QUOTA HEALTH', 'Value', 'Target / Threshold'],
    ['Replies Classified (Current Run)', totalClassified, 'Synthetic batch'],
    ['LLM Fallback Rate', fallbackRate, '100% offline expected without API key'],
    ['Daily Email Quota Health', dispatchedEst + ' / ' + W3_CONFIG.DAILY_EMAIL_QUOTA + ' (' + quotaUsedPct + ')', 'Keep under 100%']
  ];

  // Append Average Fit Score by Tier
  report.push(['', '', '']);
  report.push(['AVERAGE FIT SCORE BY TIER', 'Avg Score', 'Lead Count']);
  const tierKeys = Object.keys(tierScores);
  if (tierKeys.length === 0) {
    report.push(['No Tier/Score columns found in Clean_Leads', 'N/A', 0]);
  } else {
    tierKeys.forEach(function(k) {
      const avg = (tierScores[k].sum / tierScores[k].count).toFixed(1);
      report.push([k, avg, tierScores[k].count]);
    });
  }

  sheet.getRange(1, 1, report.length, 3).setValues(report);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  sheet.getRange(4, 1, 1, 3).setFontWeight('bold');
  sheet.getRange(16, 1, 1, 3).setFontWeight('bold');
  sheet.autoResizeColumns(1, 3);

  logRun('OPS_SUMMARY', 'UPDATED', 'Built Ops_Summary KPI tab', 'Fallback rate: ' + fallbackRate);
}

// ============================================================================
// 6. MAIN SAMPLE RUNNER (SYNTHETIC DATA — 100% DRY_RUN SAFE)
// ============================================================================

/**
 * Runs the full Week 3 triage, compliance, approval queue, and KPI pipeline
 * using synthetic reply samples.
 */
function runWeek3Pipeline() {
  const stats = { totalClassified: 0, llmSuccessCount: 0, fallbackCount: 0 };

  const syntheticReplies = [
    {
      email: 'arjun.rao@example-tech.org',
      name: 'Arjun Rao',
      tier: 'Tier 1',
      text: 'Looks interesting! Could we schedule a quick 15-minute demo next week?'
    },
    {
      email: 'meera.iyer@example-events.org',
      name: 'Meera Iyer',
      tier: 'Tier 1',
      text: 'We would love to explore a sponsorship package for our annual summit.'
    },
    {
      email: 'karthik.n@example-corp.org',
      name: 'Karthik N',
      tier: 'Tier 2',
      text: 'Thanks for reaching out, not now — maybe follow up next quarter.'
    },
    {
      email: 'ops-noreply@example-mail.org',
      name: 'Ops Team',
      tier: 'Tier 3',
      text: 'Please unsubscribe me and remove this address from future emails.'
    },
    {
      email: 'priya.k@example-studio.org',
      name: 'Priya K',
      tier: 'Tier 2',
      text: 'Hello, received your note.' // Ambiguous -> LOW confidence -> Approval_Queue
    }
  ];

  logRun('WEEK3_PIPELINE', 'START', 'Starting runWeek3Pipeline (DRY_RUN=' + W3_CONFIG.DRY_RUN + ')', syntheticReplies.length + ' synthetic replies');

  syntheticReplies.forEach(function(reply) {
    // 1. Check suppression before processing
    if (isSuppressed(reply.email)) {
      logRun('DISPATCH_GUARD', 'BLOCKED', 'Already suppressed domain: ' + extractDomain(reply.email), maskSnippet(reply.text));
      return;
    }

    // 2. Classify reply intent
    const result = classifyReplyIntent(reply.text, stats);

    // 3. Compliance & routing logic
    if (result.intent === 'UNSUBSCRIBE') {
      addToSuppressionList(reply.email, 'UNSUBSCRIBE_REPLY', 'WEEK3_TRIAGE');
    } else if (
      result.intent === 'INTERESTED_DEMO' ||
      result.intent === 'SPONSOR_INQUIRY' ||
      result.confidence < W3_CONFIG.CONFIDENCE_THRESHOLD
    ) {
      routeToApprovalQueue(reply, result);
    } else {
      logRun('NURTURE', 'SKIPPED_APPROVAL', 'Intent=' + result.intent + ' conf=' + result.confidence, maskSnippet(reply.text));
    }
  });

  // 4. Refresh executive KPI dashboard
  buildKpiSummary(stats);

  logRun(
    'WEEK3_PIPELINE',
    'COMPLETE',
    'Classified=' + stats.totalClassified + ', Fallback=' + stats.fallbackCount + ', LLM=' + stats.llmSuccessCount,
    'Tabs updated: Approval_Queue, Suppression_List, Ops_Summary'
  );
}

