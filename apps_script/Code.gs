/**
 * Job Search Tracker — Google Apps Script Companion
 *
 * Features:
 *  1. Custom "Job Tracker" menu (onOpen)
 *  2. Immutable Activity_Log audit trail on manual edits (onEdit)
 *  3. Human-in-the-loop Gmail-to-Sheets bridge (syncJobEmailsToQueue)
 *     - Idempotent via Gmail_Message_ID Set across Gmail_Inbox_Queue & Activity_Log
 *     - Marketing/newsletter pre-filtering (headers + blocklist)
 *     - HTML-to-plaintext conversion & quoted-reply stripping
 *     - .ics / Calendar invitation detection
 *     - Gemini API structured JSON extraction + rule-based fallback
 *     - Entity resolution with multi-role ambiguity guard
 *     - Safe routing (auto-log outbound replies; stage inbound changes for review)
 *  4. One-click queue approval (applyApprovedQueueUpdates)
 *  5. 15-minute background trigger setup (setupFifteenMinuteTrigger)
 *
 * Script Properties (Project Settings -> Script Properties):
 *  - GEMINI_API_KEY : (Optional) Google Gemini API key for structured email parsing.
 *  - GEMINI_MODEL   : (Optional) Defaults to "gemini-2.5-flash".
 */

var SHEET_NAMES = {
  DASHBOARD: "Dashboard",
  COMPANIES: "Companies",
  APPLICATIONS: "Applications",
  CONTACTS: "Contacts",
  INTERVIEWS: "Interviews",
  OFFERS: "Offers",
  ACTIVITY_LOG: "Activity_Log",
  GMAIL_QUEUE: "Gmail_Inbox_Queue",
  CONFIG: "Config_Lists",
};

var BEYOND_APPLIED_STAGES = {
  Screening: true,
  "OA/Assessment": true,
  Technical: true,
  "Hiring Manager": true,
  Final: true,
  Offer: true,
};

var VALID_STAGES = [
  "Lead",
  "Applied",
  "Screening",
  "OA/Assessment",
  "Technical",
  "Hiring Manager",
  "Final",
  "Offer",
];

var VALID_OUTCOMES = [
  "Active",
  "Rejected",
  "Ghosted (Assumed)",
  "Withdrawn",
  "On Hold",
  "Accepted",
];

var VALID_EVENT_TYPES = [
  "APPLICATION_CONFIRMED",
  "ASSESSMENT_INVITE",
  "INTERVIEW_INVITE",
  "INTERVIEW_RESCHEDULED",
  "INTERVIEW_CANCELLED",
  "REJECTION",
  "OFFER",
  "FOLLOW_UP_NEEDED",
  "RECRUITER_OUTREACH",
  "NOISE",
];

var FREE_EMAIL_DOMAINS = {
  "gmail.com": true,
  "googlemail.com": true,
  "yahoo.com": true,
  "outlook.com": true,
  "hotmail.com": true,
  "icloud.com": true,
  "proton.me": true,
  "protonmail.com": true,
};

// ============================================================================
// 1. CUSTOM MENU
// ============================================================================

/**
 * Adds the custom "Job Tracker" menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Job Tracker")
    .addItem("Sync Gmail Now", "syncJobEmailsToQueue")
    .addItem("Apply Approved Queue Updates", "applyApprovedQueueUpdates")
    .addSeparator()
    .addItem("Setup 15-Min Gmail Trigger", "setupFifteenMinuteTrigger")
    .addToUi();
}

/**
 * Installs (or replaces) a 15-minute time-based trigger for syncJobEmailsToQueue.
 */
function setupFifteenMinuteTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "syncJobEmailsToQueue") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("syncJobEmailsToQueue")
    .timeBased()
    .everyMinutes(15)
    .create();

  SpreadsheetApp.getActiveSpreadsheet().toast(
    "15-minute Gmail sync trigger installed for syncJobEmailsToQueue.",
    "Job Tracker",
    5
  );
}

// ============================================================================
// 2. IMMUTABLE AUDIT TRAIL (onEdit)
// ============================================================================

/**
 * Automatically records changes to Stage_Reached, Outcome_Status, and Current_Role
 * on the Applications sheet into Activity_Log, and maintains Last_Activity_Date
 * and First_Response_Date.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function onEdit(e) {
  if (!e || !e.range) return;

  var sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAMES.APPLICATIONS) return;

  var startRow = e.range.getRow();
  var numRows = e.range.getNumRows();
  var startCol = e.range.getColumn();
  var numCols = e.range.getNumColumns();

  // Skip header row edits
  if (startRow + numRows - 1 < 2) return;

  var ss = e.source || SpreadsheetApp.getActiveSpreadsheet();
  var colMap = getHeaderMap_(sheet);
  var watchedCols = {};
  if (colMap.Stage_Reached) watchedCols[colMap.Stage_Reached] = "STAGE_CHANGE";
  if (colMap.Outcome_Status) watchedCols[colMap.Outcome_Status] = "OUTCOME_CHANGE";
  if (colMap.Current_Role) watchedCols[colMap.Current_Role] = "ROLE_PIVOT";

  // Quick exit if edited range doesn't intersect watched columns
  var intersects = false;
  for (var c = startCol; c < startCol + numCols; c++) {
    if (watchedCols[c]) {
      intersects = true;
      break;
    }
  }
  if (!intersects) return;

  var logSheet = ss.getSheetByName(SHEET_NAMES.ACTIVITY_LOG);
  if (!logSheet) return;
  var logColMap = getHeaderMap_(logSheet);

  var isSingleCell = numRows === 1 && numCols === 1;
  var now = new Date();
  var todayDateOnly = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  var timestampUtc = Utilities.formatDate(now, "UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");

  var lock = LockService.getDocumentLock();
  var hasLock = lock.tryLock(3000);
  try {
    var effectiveStartRow = Math.max(2, startRow);
    var effectiveEndRow = startRow + numRows - 1;
    var lastCol = sheet.getLastColumn();
    var rowValues = sheet
      .getRange(effectiveStartRow, 1, effectiveEndRow - effectiveStartRow + 1, lastCol)
      .getValues();

    var logsToAppend = [];

    for (var rOffset = 0; rOffset < rowValues.length; rOffset++) {
      var r = effectiveStartRow + rOffset;
      var row = rowValues[rOffset];
      var appId = safeStr_(row[colMap.App_ID - 1]);
      if (!appId) continue;

      var companyName = colMap.Company_Name ? safeStr_(row[colMap.Company_Name - 1]) : "";
      var rowTouched = false;

      for (var c = startCol; c < startCol + numCols; c++) {
        var eventType = watchedCols[c];
        if (!eventType) continue;

        var newVal = safeStr_(row[c - 1]);
        var oldVal = isSingleCell ? safeStr_(e.oldValue) : "";
        if (isSingleCell && oldVal === newVal) continue;

        logsToAppend.push(
          buildActivityLogRow_(logColMap, {
            logId: generateId_("LOG"),
            timestampUtc: timestampUtc,
            appId: appId,
            companyName: companyName,
            eventType: eventType,
            oldValue: oldVal,
            newValue: newVal,
            source: "Auto_onEdit",
            gmailMessageId: "",
            gmailDeepLink: "",
            notes: "Auto-recorded via onEdit on row " + r,
          })
        );
        rowTouched = true;

        // If Stage_Reached moved beyond Applied and First_Response_Date is blank, set it
        if (
          eventType === "STAGE_CHANGE" &&
          BEYOND_APPLIED_STAGES[newVal] &&
          colMap.First_Response_Date
        ) {
          var existingFirstResp = row[colMap.First_Response_Date - 1];
          if (!existingFirstResp) {
            sheet.getRange(r, colMap.First_Response_Date).setValue(todayDateOnly);
          }
        }
      }

      if (rowTouched && colMap.Last_Activity_Date) {
        sheet.getRange(r, colMap.Last_Activity_Date).setValue(todayDateOnly);
      }
    }

    if (logsToAppend.length > 0) {
      appendRowsToSheet_(logSheet, logsToAppend);
    }
  } finally {
    if (hasLock) lock.releaseLock();
  }
}

// ============================================================================
// 3. GMAIL BRIDGE (syncJobEmailsToQueue)
// ============================================================================

/**
 * Syncs job-related inbound emails and outbound replies on tracked threads
 * from Gmail into Gmail_Inbox_Queue (for human review) or Activity_Log
 * (auto-logged for matched outbound replies).
 */
function syncJobEmailsToQueue() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log("syncJobEmailsToQueue skipped: another sync is currently running.");
    return;
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var config = loadConfig_(ss);
    var entities = loadEntities_(ss);
    var seenMessageIds = loadSeenMessageIds_(ss);

    var userEmails = getUserEmailSet_();
    var lookbackDays = parseInt(config.settings.Gmail_Lookback_Days || "7", 10);
    if (isNaN(lookbackDays) || lookbackDays < 1) lookbackDays = 7;

    var threadsById = collectCandidateThreads_(config, entities, lookbackDays);
    var threadIds = Object.keys(threadsById);

    var queueSheet = ss.getSheetByName(SHEET_NAMES.GMAIL_QUEUE);
    var queueColMap = getHeaderMap_(queueSheet);
    var logSheet = ss.getSheetByName(SHEET_NAMES.ACTIVITY_LOG);
    var logColMap = getHeaderMap_(logSheet);
    var appsSheet = ss.getSheetByName(SHEET_NAMES.APPLICATIONS);
    var appsColMap = getHeaderMap_(appsSheet);

    var queueRowsToAppend = [];
    var logRowsToAppend = [];
    var processedCount = 0;

    for (var tIdx = 0; tIdx < threadIds.length; tIdx++) {
      var threadId = threadIds[tIdx];
      var thread = threadsById[threadId];
      var messages = thread.getMessages();

      for (var mIdx = 0; mIdx < messages.length; mIdx++) {
        var msg = messages[mIdx];
        var msgId = msg.getId();

        // Idempotency check
        if (seenMessageIds[msgId]) continue;

        var msgDate = msg.getDate();
        var cutoffMs = Date.now() - lookbackDays * 24 * 60 * 60 * 1000;
        if (msgDate.getTime() < cutoffMs) continue;

        var fromHeader = safeStr_(msg.getFrom());
        var replyToHeader = safeStr_(msg.getReplyTo());
        var toHeader = safeStr_(msg.getTo());
        var senderParts = parseAddressHeader_(fromHeader);
        var replyToParts = parseAddressHeader_(replyToHeader);
        var senderEmail = senderParts.email;
        var senderDisplay = senderParts.name || senderEmail;
        var subject = safeStr_(msg.getSubject());

        var isOutbound = !!userEmails[senderEmail];
        var direction = isOutbound ? "Outbound" : "Inbound";
        var isTrackedThread = !!entities.appsByThreadId[threadId];

        // Outbound messages outside tracked threads (and not explicitly labeled) are ignored
        if (isOutbound && !isTrackedThread && !hasSyncLabel_(thread, config.settings.Gmail_Sync_Label)) {
          continue;
        }

        // Extract & clean body
        var rawPlain = safeStr_(msg.getPlainBody());
        var rawHtml = safeStr_(msg.getBody());
        var cleanedText = rawPlain ? rawPlain : htmlToPlainText_(rawHtml);
        cleanedText = stripQuotedReplies_(cleanedText);

        // Pre-filter marketing/newsletter noise unless already on a tracked thread
        if (!isOutbound && !isTrackedThread && isMarketingNoise_(msg, subject, cleanedText, config.noiseKeywords)) {
          seenMessageIds[msgId] = true;
          continue;
        }

        // Detect .ics / calendar invitations
        var calendarSignal = detectCalendarInvite_(msg, subject);

        // Classify via Gemini API (with rule-based fallback)
        var extracted = extractEmailIntelligence_(
          subject,
          senderDisplay,
          senderEmail,
          replyToParts.email,
          direction,
          calendarSignal,
          cleanedText,
          config
        );

        // Skip clear non-job noise on inbound unless matched to tracked thread
        if (!isOutbound && !isTrackedThread && (!extracted.is_job_related || (extracted.event_type === "NOISE" && extracted.confidence >= 0.8))) {
          seenMessageIds[msgId] = true;
          continue;
        }

        // Resolve entity -> App_ID with multi-role ambiguity guard
        var matchResult = resolveApplicationMatch_(
          threadId,
          direction,
          senderEmail,
          replyToParts.email,
          toHeader,
          subject,
          extracted,
          entities
        );

        var deepLink = "https://mail.google.com/mail/u/0/#all/" + msgId;
        var receivedIso = Utilities.formatDate(msgDate, "UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");

        // Safe Routing:
        // Outbound replies on a single matched application auto-log directly to Activity_Log
        if (direction === "Outbound" && matchResult.matchedAppId) {
          var matchedApp = entities.appsById[matchResult.matchedAppId];
          logRowsToAppend.push(
            buildActivityLogRow_(logColMap, {
              logId: generateId_("LOG"),
              timestampUtc: receivedIso,
              appId: matchedApp.appId,
              companyName: matchedApp.companyName,
              eventType: "EMAIL_OUTBOUND",
              oldValue: "",
              newValue: subject,
              source: "Gmail_Bridge",
              gmailMessageId: msgId,
              gmailDeepLink: deepLink,
              notes: extracted.summary || "Outbound reply auto-logged on tracked thread",
            })
          );

          updateLastActivityIfNewer_(appsSheet, appsColMap, matchedApp, msgDate);
          seenMessageIds[msgId] = true;
          processedCount++;
          continue;
        }

        // All inbound stage changes, rejections, offers, invites, ambiguous or unmatched items
        // land in Gmail_Inbox_Queue for 1-click human review.
        queueRowsToAppend.push(
          buildQueueRow_(queueColMap, {
            queueId: generateId_("QUE"),
            reviewStatus: "Pending Review",
            gmailMessageId: msgId,
            gmailThreadId: threadId,
            receivedTimestampUtc: receivedIso,
            direction: direction,
            senderDisplay: senderDisplay,
            senderEmail: senderEmail,
            subject: subject,
            matchedAppId: matchResult.matchedAppId,
            matchMethod: matchResult.matchMethod,
            detectedEventType: extracted.event_type,
            confidenceScore: extracted.confidence,
            proposedStage: extracted.proposed_stage,
            proposedOutcome: extracted.proposed_outcome,
            extractedCompany: extracted.company_name || matchResult.companyName || "",
            extractedRole: extracted.role_title || "",
            actionRequired: extracted.action_required || (matchResult.matchMethod === "Ambiguous_Multi_Role" ? "Select Matched_App_ID and Approve" : ""),
            deadlineOrEventUtc: extracted.deadline_or_event_time || "",
            meetingLink: extracted.meeting_link || "",
            aiSummary: extracted.summary || "",
            gmailDeepLink: deepLink,
          })
        );

        seenMessageIds[msgId] = true;
        processedCount++;
      }
    }

    if (queueRowsToAppend.length > 0) {
      appendRowsToSheet_(queueSheet, queueRowsToAppend);
    }
    if (logRowsToAppend.length > 0) {
      appendRowsToSheet_(logSheet, logRowsToAppend);
    }

    try {
      ss.toast(
        "Gmail sync complete: " +
          queueRowsToAppend.length +
          " queued for review, " +
          logRowsToAppend.length +
          " outbound auto-logged.",
        "Job Tracker",
        6
      );
    } catch (uiErr) {
      // toast may throw in non-interactive trigger contexts; safe to ignore
    }
    Logger.log(
      "syncJobEmailsToQueue finished. Threads=" +
        threadIds.length +
        ", Queued=" +
        queueRowsToAppend.length +
        ", AutoLogged=" +
        logRowsToAppend.length
    );
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 4. ONE-CLICK APPROVAL (applyApprovedQueueUpdates)
// ============================================================================

/**
 * Applies rows in Gmail_Inbox_Queue marked "Approved" to Applications,
 * appends immutable records to Activity_Log, and marks queue rows "Auto-Logged".
 */
function applyApprovedQueueUpdates() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    SpreadsheetApp.getUi().alert("Sync or approval is already in progress. Try again shortly.");
    return;
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var queueSheet = ss.getSheetByName(SHEET_NAMES.GMAIL_QUEUE);
    var appsSheet = ss.getSheetByName(SHEET_NAMES.APPLICATIONS);
    var logSheet = ss.getSheetByName(SHEET_NAMES.ACTIVITY_LOG);

    var qMap = getHeaderMap_(queueSheet);
    var aMap = getHeaderMap_(appsSheet);
    var lMap = getHeaderMap_(logSheet);

    var qLastRow = queueSheet.getLastRow();
    if (qLastRow < 2) {
      ss.toast("No rows found in Gmail_Inbox_Queue.", "Job Tracker", 4);
      return;
    }

    var entities = loadEntities_(ss);
    var qData = queueSheet.getRange(2, 1, qLastRow - 1, queueSheet.getLastColumn()).getValues();

    var appliedCount = 0;
    var skippedMissingApp = 0;
    var logsToAppend = [];

    for (var i = 0; i < qData.length; i++) {
      var qRowNum = i + 2;
      var qRow = qData[i];
      var reviewStatus = safeStr_(qRow[qMap.Review_Status - 1]);
      if (reviewStatus !== "Approved") continue;

      var appId = safeStr_(qRow[qMap.Matched_App_ID - 1]);
      var targetApp = appId ? entities.appsById[appId] : null;
      if (!targetApp) {
        skippedMissingApp++;
        continue;
      }

      var appRow = targetApp.rowNum;
      var msgId = safeStr_(qRow[qMap.Gmail_Message_ID - 1]);
      var threadId = safeStr_(qRow[qMap.Gmail_Thread_ID - 1]);
      var deepLink = safeStr_(qRow[qMap.Gmail_Deep_Link - 1]);
      var receivedIso = safeStr_(qRow[qMap.Received_Timestamp_UTC - 1]);
      var proposedStage = safeStr_(qRow[qMap.Proposed_Stage - 1]);
      var proposedOutcome = safeStr_(qRow[qMap.Proposed_Outcome - 1]);
      var detectedEvent = safeStr_(qRow[qMap.Detected_Event_Type - 1]);
      var subject = safeStr_(qRow[qMap.Subject - 1]);
      var summary = safeStr_(qRow[qMap.AI_Summary - 1]);

      var activityDate = parseIsoToDateOnly_(receivedIso) || todayDateOnly_();
      var nowIso = Utilities.formatDate(new Date(), "UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");
      var changed = false;

      // Update Stage_Reached
      if (proposedStage && VALID_STAGES.indexOf(proposedStage) !== -1 && proposedStage !== targetApp.stageReached) {
        appsSheet.getRange(appRow, aMap.Stage_Reached).setValue(proposedStage);
        logsToAppend.push(
          buildActivityLogRow_(lMap, {
            logId: generateId_("LOG"),
            timestampUtc: nowIso,
            appId: appId,
            companyName: targetApp.companyName,
            eventType: "STAGE_CHANGE",
            oldValue: targetApp.stageReached,
            newValue: proposedStage,
            source: "Gmail_Bridge",
            gmailMessageId: msgId,
            gmailDeepLink: deepLink,
            notes: subject + (summary ? " | " + summary : ""),
          })
        );
        targetApp.stageReached = proposedStage;
        changed = true;

        if (BEYOND_APPLIED_STAGES[proposedStage] && aMap.First_Response_Date) {
          var existingFirstResp = appsSheet.getRange(appRow, aMap.First_Response_Date).getValue();
          if (!existingFirstResp) {
            appsSheet.getRange(appRow, aMap.First_Response_Date).setValue(activityDate);
          }
        }
      }

      // Update Outcome_Status
      if (proposedOutcome && VALID_OUTCOMES.indexOf(proposedOutcome) !== -1 && proposedOutcome !== targetApp.outcomeStatus) {
        appsSheet.getRange(appRow, aMap.Outcome_Status).setValue(proposedOutcome);
        logsToAppend.push(
          buildActivityLogRow_(lMap, {
            logId: generateId_("LOG"),
            timestampUtc: nowIso,
            appId: appId,
            companyName: targetApp.companyName,
            eventType: "OUTCOME_CHANGE",
            oldValue: targetApp.outcomeStatus,
            newValue: proposedOutcome,
            source: "Gmail_Bridge",
            gmailMessageId: msgId,
            gmailDeepLink: deepLink,
            notes: subject + (summary ? " | " + summary : ""),
          })
        );
        targetApp.outcomeStatus = proposedOutcome;
        changed = true;
      }

      // If neither stage nor outcome changed, still record EMAIL_INBOUND in Activity_Log
      if (!changed) {
        logsToAppend.push(
          buildActivityLogRow_(lMap, {
            logId: generateId_("LOG"),
            timestampUtc: nowIso,
            appId: appId,
            companyName: targetApp.companyName,
            eventType: "EMAIL_INBOUND",
            oldValue: "",
            newValue: detectedEvent || subject,
            source: "Gmail_Bridge",
            gmailMessageId: msgId,
            gmailDeepLink: deepLink,
            notes: subject + (summary ? " | " + summary : ""),
          })
        );
      }

      // Update Last_Activity_Date and Gmail linking columns
      updateLastActivityIfNewer_(appsSheet, aMap, targetApp, activityDate);
      if (aMap.Gmail_Thread_ID && threadId && !targetApp.gmailThreadId) {
        appsSheet.getRange(appRow, aMap.Gmail_Thread_ID).setValue(threadId);
        targetApp.gmailThreadId = threadId;
      }
      if (aMap.Gmail_Deep_Link && deepLink) {
        appsSheet.getRange(appRow, aMap.Gmail_Deep_Link).setValue(deepLink);
      }

      // Mark queue row Auto-Logged so it cannot be applied twice
      queueSheet.getRange(qRowNum, qMap.Review_Status).setValue("Auto-Logged");
      appliedCount++;
    }

    if (logsToAppend.length > 0) {
      appendRowsToSheet_(logSheet, logsToAppend);
    }

    var msgText = "Applied " + appliedCount + " approved queue update(s).";
    if (skippedMissingApp > 0) {
      msgText += " Skipped " + skippedMissingApp + " row(s) missing a valid Matched_App_ID.";
    }
    ss.toast(msgText, "Job Tracker", 6);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// DATA LOADERS & GMAIL QUERY HELPERS
// ============================================================================

function loadConfig_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  var colMap = getHeaderMap_(sheet);
  var lastRow = sheet.getLastRow();
  var values = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues() : [];

  var settings = {};
  var atsDomains = [];
  var noiseKeywords = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (colMap.Setting_Key && colMap.Setting_Value) {
      var k = safeStr_(row[colMap.Setting_Key - 1]);
      var v = safeStr_(row[colMap.Setting_Value - 1]);
      if (k) settings[k] = v;
    }
    if (colMap.ATS_Domains_Allowlist) {
      var dom = safeStr_(row[colMap.ATS_Domains_Allowlist - 1]).toLowerCase();
      if (dom) atsDomains.push(dom);
    }
    if (colMap.Noise_Blocklist_Keywords) {
      var kw = safeStr_(row[colMap.Noise_Blocklist_Keywords - 1]).toLowerCase();
      if (kw) noiseKeywords.push(kw);
    }
  }

  return {
    settings: settings,
    atsDomains: atsDomains,
    noiseKeywords: noiseKeywords,
  };
}

function loadEntities_(ss) {
  // Companies
  var compSheet = ss.getSheetByName(SHEET_NAMES.COMPANIES);
  var cMap = getHeaderMap_(compSheet);
  var cLast = compSheet.getLastRow();
  var cVals = cLast >= 2 ? compSheet.getRange(2, 1, cLast - 1, compSheet.getLastColumn()).getValues() : [];

  var companiesById = {};
  var companyIdsByDomain = {};
  var companyIdsByName = {};
  var companyDomains = [];

  for (var i = 0; i < cVals.length; i++) {
    var r = cVals[i];
    var cid = safeStr_(r[cMap.Company_ID - 1]);
    if (!cid) continue;
    var cname = safeStr_(r[cMap.Company_Name - 1]);
    var domain = safeStr_(r[cMap.Primary_Domain - 1]).toLowerCase();
    companiesById[cid] = { companyId: cid, companyName: cname, domain: domain };
    if (domain) {
      companyIdsByDomain[domain] = cid;
      companyDomains.push(domain);
    }
    if (cname) {
      companyIdsByName[cname.toLowerCase()] = cid;
    }
  }

  // Contacts
  var conSheet = ss.getSheetByName(SHEET_NAMES.CONTACTS);
  var kMap = getHeaderMap_(conSheet);
  var kLast = conSheet.getLastRow();
  var kVals = kLast >= 2 ? conSheet.getRange(2, 1, kLast - 1, conSheet.getLastColumn()).getValues() : [];

  var contactsByEmail = {};
  var contactEmails = [];
  for (var j = 0; j < kVals.length; j++) {
    var kr = kVals[j];
    var conId = safeStr_(kr[kMap.Contact_ID - 1]);
    var email = safeStr_(kr[kMap.Email - 1]).toLowerCase();
    var compId = safeStr_(kr[kMap.Company_ID - 1]);
    if (conId && email) {
      contactsByEmail[email] = { contactId: conId, companyId: compId };
      contactEmails.push(email);
    }
  }

  // Applications
  var appSheet = ss.getSheetByName(SHEET_NAMES.APPLICATIONS);
  var aMap = getHeaderMap_(appSheet);
  var aLast = appSheet.getLastRow();
  var aVals = aLast >= 2 ? appSheet.getRange(2, 1, aLast - 1, appSheet.getLastColumn()).getValues() : [];

  var appsById = {};
  var appsByThreadId = {};
  var activeAppsByCompany = {};
  var trackedThreadIds = [];

  for (var m = 0; m < aVals.length; m++) {
    var ar = aVals[m];
    var appId = safeStr_(ar[aMap.App_ID - 1]);
    if (!appId) continue;

    var appObj = {
      rowNum: m + 2,
      appId: appId,
      companyId: safeStr_(ar[aMap.Company_ID - 1]),
      companyName: safeStr_(ar[aMap.Company_Name - 1]),
      appliedRole: safeStr_(ar[aMap.Applied_Role - 1]),
      currentRole: safeStr_(ar[aMap.Current_Role - 1]),
      stageReached: safeStr_(ar[aMap.Stage_Reached - 1]),
      outcomeStatus: safeStr_(ar[aMap.Outcome_Status - 1]),
      lastActivityDate: ar[aMap.Last_Activity_Date - 1] || null,
      gmailThreadId: safeStr_(ar[aMap.Gmail_Thread_ID - 1]),
    };

    appsById[appId] = appObj;
    if (appObj.gmailThreadId) {
      appsByThreadId[appObj.gmailThreadId] = appObj;
      trackedThreadIds.push(appObj.gmailThreadId);
    }
    if (appObj.outcomeStatus === "Active" && appObj.companyId) {
      if (!activeAppsByCompany[appObj.companyId]) activeAppsByCompany[appObj.companyId] = [];
      activeAppsByCompany[appObj.companyId].push(appObj);
    }
  }

  return {
    companiesById: companiesById,
    companyIdsByDomain: companyIdsByDomain,
    companyIdsByName: companyIdsByName,
    companyDomains: companyDomains,
    contactsByEmail: contactsByEmail,
    contactEmails: contactEmails,
    appsById: appsById,
    appsByThreadId: appsByThreadId,
    activeAppsByCompany: activeAppsByCompany,
    trackedThreadIds: trackedThreadIds,
  };
}

function loadSeenMessageIds_(ss) {
  var seen = {};
  var sheets = [SHEET_NAMES.GMAIL_QUEUE, SHEET_NAMES.ACTIVITY_LOG];
  for (var s = 0; s < sheets.length; s++) {
    var sheet = ss.getSheetByName(sheets[s]);
    if (!sheet) continue;
    var map = getHeaderMap_(sheet);
    if (!map.Gmail_Message_ID) continue;
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) continue;
    var colVals = sheet.getRange(2, map.Gmail_Message_ID, lastRow - 1, 1).getValues();
    for (var i = 0; i < colVals.length; i++) {
      var id = safeStr_(colVals[i][0]);
      if (id) seen[id] = true;
    }
  }
  return seen;
}

function collectCandidateThreads_(config, entities, lookbackDays) {
  var threadsById = {};
  var queries = [];

  var labelName = safeStr_(config.settings.Gmail_Sync_Label);
  if (labelName) {
    queries.push('label:"' + labelName + '" newer_than:' + lookbackDays + "d");
  }

  // Combine ATS domains + Company domains + Contact emails into chunked Gmail queries
  var fromTerms = [];
  for (var i = 0; i < config.atsDomains.length; i++) {
    fromTerms.push("from:@" + config.atsDomains[i]);
  }
  for (var j = 0; j < entities.companyDomains.length; j++) {
    fromTerms.push("from:@" + entities.companyDomains[j]);
  }
  for (var k = 0; k < entities.contactEmails.length; k++) {
    fromTerms.push("from:" + entities.contactEmails[k]);
  }

  var chunkSize = 20;
  for (var c = 0; c < fromTerms.length; c += chunkSize) {
    var chunk = fromTerms.slice(c, c + chunkSize);
    queries.push("(" + chunk.join(" OR ") + ") newer_than:" + lookbackDays + "d");
  }

  // Outbound replies on tracked threads
  queries.push("in:sent newer_than:" + lookbackDays + "d");

  for (var q = 0; q < queries.length; q++) {
    var found = GmailApp.search(queries[q], 0, 100);
    for (var t = 0; t < found.length; t++) {
      var th = found[t];
      var tid = th.getId();
      // For the broad `in:sent` query (last query), keep only if it's a tracked thread
      if (q === queries.length - 1 && !entities.appsByThreadId[tid]) {
        continue;
      }
      threadsById[tid] = th;
    }
  }

  // Also explicitly inspect tracked thread IDs directly in case older query window missed one
  for (var idx = 0; idx < entities.trackedThreadIds.length; idx++) {
    var trackedId = entities.trackedThreadIds[idx];
    if (!threadsById[trackedId]) {
      try {
        var directThread = GmailApp.getThreadById(trackedId);
        if (directThread) threadsById[trackedId] = directThread;
      } catch (err) {
        // Thread may have been permanently deleted
      }
    }
  }

  return threadsById;
}

// ============================================================================
// PRE-FILTERING, HTML/REPLY STRIPPING & CALENDAR DETECTION
// ============================================================================

function isMarketingNoise_(msg, subject, bodyText, noiseKeywords) {
  try {
    var listUnsub = safeStr_(msg.getHeader("List-Unsubscribe"));
    var precedence = safeStr_(msg.getHeader("Precedence")).toLowerCase();
    if (listUnsub && (precedence === "bulk" || precedence === "list")) {
      return true;
    }
  } catch (err) {
    // Header access fallback
  }

  var combined = (subject + "\n" + bodyText.slice(0, 1200)).toLowerCase();
  for (var i = 0; i < noiseKeywords.length; i++) {
    if (noiseKeywords[i] && combined.indexOf(noiseKeywords[i]) !== -1) {
      return true;
    }
  }
  return false;
}

function htmlToPlainText_(html) {
  if (!html) return "";
  var text = html
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<head[\s\S]*?<\/head>/gi, " ")
    .replace(/<(br|\/p|\/div|\/tr|\/li|\/h[1-6])\b[^>]*>/gi, "\n")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'");
  return text.replace(/[ \t]+/g, " ").replace(/\n{3,}/g, "\n\n").trim();
}

function stripQuotedReplies_(text) {
  if (!text) return "";
  var normalized = text.replace(/\r\n/g, "\n");

  // Cut at common reply-chain delimiters so prior interview invites never re-trigger
  var delimiters = [
    /\nOn\s.+wrote:\s*\n/i,
    /\n-{2,}\s*Original Message\s*-{2,}/i,
    /\n_{10,}\s*\n/,
    /\nFrom:\s.+\n(?:Sent|Date):\s.+/i,
  ];
  for (var i = 0; i < delimiters.length; i++) {
    var match = normalized.search(delimiters[i]);
    if (match > 0) {
      normalized = normalized.slice(0, match);
    }
  }

  // Strip quoted lines starting with '>'
  var lines = normalized.split("\n");
  var kept = [];
  for (var j = 0; j < lines.length; j++) {
    if (/^\s*>/.test(lines[j])) continue;
    kept.push(lines[j]);
  }
  return kept.join("\n").replace(/\n{3,}/g, "\n\n").trim();
}

function detectCalendarInvite_(msg, subject) {
  var hasIcs = false;
  try {
    var atts = msg.getAttachments({ includeInlineImages: false, includeAttachments: true });
    for (var i = 0; i < atts.length; i++) {
      var name = safeStr_(atts[i].getName()).toLowerCase();
      var mime = safeStr_(atts[i].getContentType()).toLowerCase();
      if (name.indexOf(".ics") !== -1 || mime.indexOf("text/calendar") !== -1 || mime.indexOf("ics") !== -1) {
        hasIcs = true;
        break;
      }
    }
  } catch (err) {
    // Ignore attachment read failure
  }

  if (/^Updated invitation:/i.test(subject)) return { hasIcs: hasIcs, signal: "UPDATED" };
  if (/^(Canceled|Cancelled) event:/i.test(subject)) return { hasIcs: hasIcs, signal: "CANCELLED" };
  if (/^Invitation:/i.test(subject) || hasIcs) return { hasIcs: hasIcs, signal: "INVITE" };
  return { hasIcs: false, signal: "NONE" };
}

// ============================================================================
// GEMINI EXTRACTION + RULE-BASED FALLBACK
// ============================================================================

function extractEmailIntelligence_(
  subject,
  senderDisplay,
  senderEmail,
  replyToEmail,
  direction,
  calendarSignal,
  cleanedBody,
  config
) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = safeStr_(props.getProperty("GEMINI_API_KEY"));
  var model = safeStr_(props.getProperty("GEMINI_MODEL")) || "gemini-2.5-flash";

  if (apiKey) {
    try {
      var aiResult = callGeminiClassifier_(
        apiKey,
        model,
        subject,
        senderDisplay,
        senderEmail,
        replyToEmail,
        direction,
        calendarSignal,
        cleanedBody.slice(0, 4500)
      );
      if (aiResult) return normalizeExtraction_(aiResult);
    } catch (err) {
      Logger.log("Gemini API fallback triggered: " + err);
    }
  }

  return normalizeExtraction_(
    classifyEmailRuleBased_(subject, senderDisplay, senderEmail, direction, calendarSignal, cleanedBody)
  );
}

function callGeminiClassifier_(
  apiKey,
  model,
  subject,
  senderDisplay,
  senderEmail,
  replyToEmail,
  direction,
  calendarSignal,
  bodyExcerpt
) {
  var endpoint =
    "https://generativelanguage.googleapis.com/v1beta/models/" +
    encodeURIComponent(model) +
    ":generateContent";

  var prompt = [
    "You classify job-search emails and extract structured JSON.",
    "Return ONLY valid JSON matching this exact schema:",
    "{",
    '  "is_job_related": boolean,',
    '  "event_type": "APPLICATION_CONFIRMED|ASSESSMENT_INVITE|INTERVIEW_INVITE|INTERVIEW_RESCHEDULED|INTERVIEW_CANCELLED|REJECTION|OFFER|FOLLOW_UP_NEEDED|RECRUITER_OUTREACH|NOISE",',
    '  "confidence": number (0.0 to 1.0),',
    '  "company_name": string,',
    '  "role_title": string,',
    '  "proposed_stage": "Lead|Applied|Screening|OA/Assessment|Technical|Hiring Manager|Final|Offer|",',
    '  "proposed_outcome": "Active|Rejected|Ghosted (Assumed)|Withdrawn|On Hold|Accepted|",',
    '  "action_required": string,',
    '  "deadline_or_event_time": string (ISO-8601 UTC or empty string),',
    '  "meeting_link": string,',
    '  "summary": string (1-2 concise sentences)',
    "}",
    "",
    "Email Metadata:",
    "- Direction: " + direction,
    "- Sender Display: " + senderDisplay,
    "- Sender Email: " + senderEmail,
    "- Reply-To: " + replyToEmail,
    "- Calendar Signal: " + calendarSignal.signal + " (has_ics=" + calendarSignal.hasIcs + ")",
    "- Subject: " + subject,
    "",
    "Cleaned Body:",
    bodyExcerpt,
  ].join("\n");

  var payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      responseMimeType: "application/json",
      temperature: 0.1,
    },
  };

  var res = UrlFetchApp.fetch(endpoint, {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  if (res.getResponseCode() !== 200) {
    throw new Error("HTTP " + res.getResponseCode() + ": " + res.getContentText());
  }

  var parsedResp = JSON.parse(res.getContentText());
  var textOut =
    parsedResp &&
    parsedResp.candidates &&
    parsedResp.candidates[0] &&
    parsedResp.candidates[0].content &&
    parsedResp.candidates[0].content.parts &&
    parsedResp.candidates[0].content.parts[0] &&
    parsedResp.candidates[0].content.parts[0].text;

  if (!textOut) throw new Error("Empty Gemini response text");
  return JSON.parse(textOut);
}

function classifyEmailRuleBased_(subject, senderDisplay, senderEmail, direction, calendarSignal, bodyText) {
  var hay = (subject + "\n" + bodyText).toLowerCase();
  var meetingMatch = bodyText.match(/https?:\/\/(?:meet\.google\.com|[\w.-]*zoom\.us|teams\.microsoft\.com)\/[^\s)>"]+/i);
  var meetingLink = meetingMatch ? meetingMatch[0] : "";

  var eventType = "FOLLOW_UP_NEEDED";
  var proposedStage = "";
  var proposedOutcome = "";
  var confidence = 0.65;
  var isJobRelated = true;

  if (calendarSignal.signal === "CANCELLED" || /cancel(?:ed|led)\s+(?:the\s+)?interview/i.test(hay)) {
    eventType = "INTERVIEW_CANCELLED";
    confidence = 0.88;
  } else if (calendarSignal.signal === "UPDATED" || /reschedul/i.test(hay)) {
    eventType = "INTERVIEW_RESCHEDULED";
    confidence = 0.85;
  } else if (/unfortunately|not\s+moving\s+forward|other\s+candidates|decided\s+not\s+to\s+proceed|position\s+has\s+been\s+filled/i.test(hay)) {
    eventType = "REJECTION";
    proposedOutcome = "Rejected";
    confidence = 0.9;
  } else if (/formal\s+offer|pleased\s+to\s+offer|offer\s+letter|compensation\s+package/i.test(hay)) {
    eventType = "OFFER";
    proposedStage = "Offer";
    proposedOutcome = "Active";
    confidence = 0.9;
  } else if (calendarSignal.signal === "INVITE" || /schedule\s+(?:an?\s+)?interview|interview\s+(?:invite|confirmation)|technical\s+screen|hiring\s+manager\s+call/i.test(hay)) {
    eventType = "INTERVIEW_INVITE";
    proposedStage = /hiring\s+manager/i.test(hay) ? "Hiring Manager" : /final|onsite|panel/i.test(hay) ? "Final" : /technical|coding|system\s+design/i.test(hay) ? "Technical" : "Screening";
    proposedOutcome = "Active";
    confidence = 0.82;
  } else if (/hackerrank|codility|codesignal|take-home|online\s+assessment|coding\s+challenge/i.test(hay)) {
    eventType = "ASSESSMENT_INVITE";
    proposedStage = "OA/Assessment";
    proposedOutcome = "Active";
    confidence = 0.85;
  } else if (/thank\s+you\s+for\s+applying|application\s+received|we\s+received\s+your\s+application/i.test(hay)) {
    eventType = "APPLICATION_CONFIRMED";
    proposedStage = "Applied";
    proposedOutcome = "Active";
    confidence = 0.88;
  } else if (/reaching\s+out\s+about\s+(?:a|an)\s+opportunity|excited\s+about\s+your\s+background/i.test(hay)) {
    eventType = "RECRUITER_OUTREACH";
    proposedStage = "Lead";
    proposedOutcome = "Active";
    confidence = 0.72;
  }

  return {
    is_job_related: isJobRelated,
    event_type: eventType,
    confidence: confidence,
    company_name: senderDisplay,
    role_title: "",
    proposed_stage: proposedStage,
    proposed_outcome: proposedOutcome,
    action_required: eventType === "REJECTION" ? "Confirm rejection and start cooldown" : "Review and update pipeline",
    deadline_or_event_time: "",
    meeting_link: meetingLink,
    summary: bodyText.slice(0, 220).replace(/\s+/g, " ").trim(),
  };
}

function normalizeExtraction_(raw) {
  var eventType = VALID_EVENT_TYPES.indexOf(raw.event_type) !== -1 ? raw.event_type : "FOLLOW_UP_NEEDED";
  var stage = VALID_STAGES.indexOf(raw.proposed_stage) !== -1 ? raw.proposed_stage : "";
  var outcome = VALID_OUTCOMES.indexOf(raw.proposed_outcome) !== -1 ? raw.proposed_outcome : "";
  var conf = typeof raw.confidence === "number" ? Math.max(0, Math.min(1, raw.confidence)) : 0.7;

  return {
    is_job_related: raw.is_job_related !== false,
    event_type: eventType,
    confidence: conf,
    company_name: safeStr_(raw.company_name),
    role_title: safeStr_(raw.role_title),
    proposed_stage: stage,
    proposed_outcome: outcome,
    action_required: safeStr_(raw.action_required),
    deadline_or_event_time: safeStr_(raw.deadline_or_event_time),
    meeting_link: safeStr_(raw.meeting_link),
    summary: safeStr_(raw.summary),
  };
}

// ============================================================================
// ENTITY RESOLUTION & MULTI-ROLE AMBIGUITY GUARD
// ============================================================================

function resolveApplicationMatch_(
  threadId,
  direction,
  senderEmail,
  replyToEmail,
  toHeader,
  subject,
  extracted,
  entities
) {
  // Priority 1: Exact Gmail_Thread_ID match
  if (entities.appsByThreadId[threadId]) {
    var threadApp = entities.appsByThreadId[threadId];
    return {
      matchedAppId: threadApp.appId,
      matchMethod: "Thread_ID",
      companyName: threadApp.companyName,
    };
  }

  // Priority 2: Contacts!Email match
  var candidateEmails = [senderEmail, replyToEmail];
  if (direction === "Outbound" && toHeader) {
    var toMatches = toHeader.toLowerCase().match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/g) || [];
    candidateEmails = candidateEmails.concat(toMatches);
  }

  var resolvedCompanyId = "";
  var initialMethod = "";

  for (var i = 0; i < candidateEmails.length; i++) {
    var em = safeStr_(candidateEmails[i]).toLowerCase();
    if (em && entities.contactsByEmail[em]) {
      resolvedCompanyId = entities.contactsByEmail[em].companyId;
      initialMethod = "Contact_Email";
      break;
    }
  }

  // Priority 3: Companies!Primary_Domain match (or company name fallback from ATS email)
  if (!resolvedCompanyId) {
    for (var j = 0; j < candidateEmails.length; j++) {
      var addr = safeStr_(candidateEmails[j]).toLowerCase();
      var atIdx = addr.indexOf("@");
      if (atIdx === -1) continue;
      var dom = addr.slice(atIdx + 1);
      if (FREE_EMAIL_DOMAINS[dom]) continue;
      if (entities.companyIdsByDomain[dom]) {
        resolvedCompanyId = entities.companyIdsByDomain[dom];
        initialMethod = "Company_Domain";
        break;
      }
      // Subdomain match (e.g., mail.stripe.com -> stripe.com)
      var domainKeys = Object.keys(entities.companyIdsByDomain);
      for (var d = 0; d < domainKeys.length; d++) {
        if (dom.endsWith("." + domainKeys[d])) {
          resolvedCompanyId = entities.companyIdsByDomain[domainKeys[d]];
          initialMethod = "Company_Domain";
          break;
        }
      }
      if (resolvedCompanyId) break;
    }
  }

  if (!resolvedCompanyId && extracted.company_name) {
    var cnameKey = extracted.company_name.toLowerCase();
    if (entities.companyIdsByName[cnameKey]) {
      resolvedCompanyId = entities.companyIdsByName[cnameKey];
      initialMethod = "Company_Domain";
    }
  }

  if (!resolvedCompanyId) {
    return { matchedAppId: "", matchMethod: "Unmatched", companyName: extracted.company_name || "" };
  }

  var companyName = entities.companiesById[resolvedCompanyId]
    ? entities.companiesById[resolvedCompanyId].companyName
    : "";
  var activeApps = entities.activeAppsByCompany[resolvedCompanyId] || [];

  if (activeApps.length === 1) {
    return {
      matchedAppId: activeApps[0].appId,
      matchMethod: initialMethod,
      companyName: companyName,
    };
  }

  // Ambiguity Guard: 2+ active applications at the same company
  if (activeApps.length >= 2) {
    var disambiguated = disambiguateRole_(activeApps, extracted.role_title, subject);
    if (disambiguated) {
      return {
        matchedAppId: disambiguated.appId,
        matchMethod: initialMethod,
        companyName: companyName,
      };
    }
    // Leave Matched_App_ID blank for human selection — NEVER auto-reject multiple roles
    return {
      matchedAppId: "",
      matchMethod: "Ambiguous_Multi_Role",
      companyName: companyName,
    };
  }

  return {
    matchedAppId: "",
    matchMethod: "Unmatched",
    companyName: companyName,
  };
}

function disambiguateRole_(activeApps, extractedRole, subject) {
  var queryText = (safeStr_(extractedRole) + " " + safeStr_(subject)).toLowerCase();
  var tokens = queryText.split(/[^a-z0-9]+/).filter(function (t) {
    return t.length >= 4 && t !== "engineer" && t !== "software" && t !== "senior" && t !== "staff";
  });
  if (tokens.length === 0) return null;

  var bestApp = null;
  var bestScore = 0;
  var tie = false;

  for (var i = 0; i < activeApps.length; i++) {
    var roleHay = (activeApps[i].currentRole + " " + activeApps[i].appliedRole).toLowerCase();
    var score = 0;
    for (var j = 0; j < tokens.length; j++) {
      if (roleHay.indexOf(tokens[j]) !== -1) score++;
    }
    if (score > bestScore) {
      bestScore = score;
      bestApp = activeApps[i];
      tie = false;
    } else if (score > 0 && score === bestScore) {
      tie = true;
    }
  }

  if (bestScore >= 1 && !tie) return bestApp;
  return null;
}

// ============================================================================
// UTILITY HELPERS
// ============================================================================

function getHeaderMap_(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) return {};
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    var h = safeStr_(headers[i]);
    if (h) map[h] = i + 1;
  }
  return map;
}

function buildActivityLogRow_(colMap, data) {
  var width = maxColIndex_(colMap);
  var row = new Array(width).fill("");
  setIfCol_(row, colMap.Log_ID, data.logId);
  setIfCol_(row, colMap.Timestamp_UTC, data.timestampUtc);
  setIfCol_(row, colMap.App_ID, data.appId);
  setIfCol_(row, colMap.Company_Name, data.companyName);
  setIfCol_(row, colMap.Event_Type, data.eventType);
  setIfCol_(row, colMap.Old_Value, data.oldValue);
  setIfCol_(row, colMap.New_Value, data.newValue);
  setIfCol_(row, colMap.Source, data.source);
  setIfCol_(row, colMap.Gmail_Message_ID, data.gmailMessageId);
  setIfCol_(row, colMap.Gmail_Deep_Link, data.gmailDeepLink);
  setIfCol_(row, colMap.Notes, data.notes);
  return row;
}

function buildQueueRow_(colMap, data) {
  var width = maxColIndex_(colMap);
  var row = new Array(width).fill("");
  setIfCol_(row, colMap.Queue_ID, data.queueId);
  setIfCol_(row, colMap.Review_Status, data.reviewStatus);
  setIfCol_(row, colMap.Gmail_Message_ID, data.gmailMessageId);
  setIfCol_(row, colMap.Gmail_Thread_ID, data.gmailThreadId);
  setIfCol_(row, colMap.Received_Timestamp_UTC, data.receivedTimestampUtc);
  setIfCol_(row, colMap.Direction, data.direction);
  setIfCol_(row, colMap.Sender_Display, data.senderDisplay);
  setIfCol_(row, colMap.Sender_Email, data.senderEmail);
  setIfCol_(row, colMap.Subject, data.subject);
  setIfCol_(row, colMap.Matched_App_ID, data.matchedAppId);
  setIfCol_(row, colMap.Match_Method, data.matchMethod);
  setIfCol_(row, colMap.Detected_Event_Type, data.detectedEventType);
  setIfCol_(row, colMap.Confidence_Score, data.confidenceScore);
  setIfCol_(row, colMap.Proposed_Stage, data.proposedStage);
  setIfCol_(row, colMap.Proposed_Outcome, data.proposedOutcome);
  setIfCol_(row, colMap.Extracted_Company, data.extractedCompany);
  setIfCol_(row, colMap.Extracted_Role, data.extractedRole);
  setIfCol_(row, colMap.Action_Required, data.actionRequired);
  setIfCol_(row, colMap.Deadline_Or_Event_UTC, data.deadlineOrEventUtc);
  setIfCol_(row, colMap.Meeting_Link, data.meetingLink);
  setIfCol_(row, colMap.AI_Summary, data.aiSummary);
  setIfCol_(row, colMap.Gmail_Deep_Link, data.gmailDeepLink);
  return row;
}

function appendRowsToSheet_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  var startRow = getNextDataRow_(sheet, 1);
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

function getNextDataRow_(sheet, keyColIndex) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  var vals = sheet.getRange(2, keyColIndex, lastRow - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (safeStr_(vals[i][0]) !== "") return i + 3;
  }
  return 2;
}

function updateLastActivityIfNewer_(appsSheet, appsColMap, appObj, candidateDate) {
  if (!appsColMap.Last_Activity_Date || !candidateDate) return;
  var cand = new Date(candidateDate.getFullYear(), candidateDate.getMonth(), candidateDate.getDate());
  var existing = appObj.lastActivityDate instanceof Date ? appObj.lastActivityDate : null;
  if (!existing || cand.getTime() > existing.getTime()) {
    appsSheet.getRange(appObj.rowNum, appsColMap.Last_Activity_Date).setValue(cand);
    appObj.lastActivityDate = cand;
  }
}

function parseAddressHeader_(header) {
  if (!header) return { name: "", email: "" };
  var match = header.match(/^(.*?)\s*<([^>]+)>$/);
  if (match) {
    return {
      name: match[1].replace(/^["']|["']$/g, "").trim(),
      email: match[2].trim().toLowerCase(),
    };
  }
  var emailOnly = header.match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/i);
  return {
    name: "",
    email: emailOnly ? emailOnly[0].toLowerCase() : "",
  };
}

function getUserEmailSet_() {
  var set = {};
  try {
    var primary = safeStr_(Session.getActiveUser().getEmail()).toLowerCase();
    if (primary) set[primary] = true;
  } catch (err) {}
  try {
    var aliases = GmailApp.getAliases();
    for (var i = 0; i < aliases.length; i++) {
      set[safeStr_(aliases[i]).toLowerCase()] = true;
    }
  } catch (err) {}
  return set;
}

function hasSyncLabel_(thread, labelName) {
  if (!labelName) return false;
  var labels = thread.getLabels();
  var target = labelName.toLowerCase();
  for (var i = 0; i < labels.length; i++) {
    if (labels[i].getName().toLowerCase() === target) return true;
  }
  return false;
}

function generateId_(prefix) {
  var stamp = Utilities.formatDate(new Date(), "UTC", "yyMMddHHmmss");
  var rand = Math.floor(100 + Math.random() * 900);
  return prefix + "-" + stamp + "-" + rand;
}

function parseIsoToDateOnly_(isoStr) {
  if (!isoStr) return null;
  var d = new Date(isoStr);
  if (isNaN(d.getTime())) return null;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function todayDateOnly_() {
  var now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate());
}

function setIfCol_(arr, colIdx, val) {
  if (colIdx && colIdx >= 1) arr[colIdx - 1] = val !== undefined && val !== null ? val : "";
}

function maxColIndex_(colMap) {
  var max = 1;
  var keys = Object.keys(colMap);
  for (var i = 0; i < keys.length; i++) {
    if (colMap[keys[i]] > max) max = colMap[keys[i]];
  }
  return max;
}

function safeStr_(val) {
  if (val === null || val === undefined) return "";
  return String(val).trim();
}
