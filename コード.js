// ==========================================
// Agent Hub v2 - GAS Backend
// Phase 3: 全面改善版
// ==========================================

const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

function getResumeFolderId() {
  var props = PropertiesService.getScriptProperties();
  var folderId = props.getProperty("RESUME_FOLDER_ID");
  if (folderId) {
    try { DriveApp.getFolderById(folderId); return folderId; } catch(e) {}
  }
  var folder = DriveApp.createFolder("Agent Hub Resumes");
  props.setProperty("RESUME_FOLDER_ID", folder.getId());
  return folder.getId();
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Agent Hub v2 - 採用管理システム')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetDefs = {
    "Tenants":        ["id", "name", "created_at", "plan", "notes", "notification_email"],
    "Agents":         ["id", "tenant_id", "name", "email", "phone", "company_name", "status", "created_at"],
    "AgentContracts": ["contract_id", "agent_id", "tenant_id", "fee_type", "fee_rate", "fee_fixed_amount", "contract_start", "contract_end", "payment_terms", "notes"],
    "Jobs":           ["id", "tenant_id", "title", "department", "employment_type", "salary_min", "salary_max", "target_count", "url", "status", "created_at", "closed_at"],
    "PipelineSteps":  ["step_id", "tenant_id", "step_name", "step_order", "type", "is_terminal", "auto_notify_agent", "notify_template"],
    "Candidates":     ["id", "applicant_uuid", "tenant_id", "source_type", "source_company", "agent_id", "job_id", "name", "age", "email", "phone", "current_step_id", "status_label", "applied_at", "updated_at", "resume_url", "original_email", "notes"],
    "Logs":           ["log_id", "candidate_id", "old_step_id", "new_step_id", "changed_by", "timestamp", "notes"],
    "Emails":         ["email_id", "candidate_id", "tenant_id", "direction", "from_address", "to_address", "cc_address", "subject", "body", "timestamp", "gmail_message_id"]
  };
  Object.entries(sheetDefs).forEach(([name, headers]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) { sheet = ss.insertSheet(name); sheet.appendRow(headers); }
  });
}

function addEmailsSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!ss.getSheetByName("Emails")) {
    var sheet = ss.insertSheet("Emails");
    sheet.appendRow(["email_id", "candidate_id", "tenant_id", "direction", "from_address", "to_address", "cc_address", "subject", "body", "timestamp", "gmail_message_id"]);
  }
  var tenants = ss.getSheetByName("Tenants");
  if (tenants) {
    var headers = tenants.getRange(1, 1, 1, tenants.getLastColumn()).getValues()[0];
    if (headers.indexOf("notification_email") === -1) {
      tenants.getRange(1, tenants.getLastColumn() + 1).setValue("notification_email");
    }
  }
}

// ==========================================
// データ取得（D2: CacheService対応）
// ==========================================
function getAllData(tenantId) {
  tenantId = tenantId || "T-001";
  var cache = CacheService.getScriptCache();
  var cacheKey = "allData_" + tenantId;
  var cached = cache.get(cacheKey);
  if (cached) { try { return JSON.parse(cached); } catch(e) {} }

  var agents = getSheetDataAsObjects("Agents").filter(function(r){ return r.tenant_id === tenantId; });
  var jobs = getSheetDataAsObjects("Jobs").filter(function(r){ return r.tenant_id === tenantId; });
  var pipelineSteps = getSheetDataAsObjects("PipelineSteps")
    .filter(function(r){ return r.tenant_id === tenantId; })
    .sort(function(a, b){ return Number(a.step_order) - Number(b.step_order); });
  var contracts = getSheetDataAsObjects("AgentContracts").filter(function(r){ return r.tenant_id === tenantId; });
  var tenants = getSheetDataAsObjects("Tenants").filter(function(r){ return r.id === tenantId; });
  var tenant = tenants.length > 0 ? tenants[0] : null;
  var emailCounts = {};
  var emails = getSheetDataAsObjects("Emails").filter(function(r){ return r.tenant_id === tenantId; });
  emails.forEach(function(e) { emailCounts[e.candidate_id] = (emailCounts[e.candidate_id] || 0) + 1; });

  var rawCandidates = getSheetDataAsObjects("Candidates").filter(function(r){ return r.tenant_id === tenantId; });
  var candidates = rawCandidates.map(function(c) {
    var agent = agents.filter(function(a){ return a.id === c.agent_id; })[0];
    var job = jobs.filter(function(j){ return j.id === c.job_id; })[0];
    var step = pipelineSteps.filter(function(s){ return s.step_id === c.current_step_id; })[0];
    return {
      id: c.id, applicant_uuid: c.applicant_uuid || "", name: c.name,
      agentName: agent ? agent.name : (c.source_company || "不明"),
      agentId: c.agent_id, agentEmail: agent ? agent.email : "",
      agent_name: agent ? agent.name : "",
      ageCategory: c.age + "歳", age: c.age, email: c.email || "", phone: c.phone || "",
      jobTitle: job ? job.title : "不明", jobId: c.job_id,
      current_step_id: c.current_step_id || "", status_label: c.status_label || "",
      status: c.current_step_id ? (c.status_label || (step ? step.step_name : c.current_step_id)) : (c.status_label || "書類選考中"),
      source_type: c.source_type || "agent", source_company: c.source_company || "",
      originalEmail: c.original_email || "", resumeUrl: c.resume_url || "",
      applied_at: c.applied_at || "", updated_at: c.updated_at || "",
      emailCount: emailCounts[c.id] || 0
    };
  });

  var result = JSON.parse(JSON.stringify({
    jobs: jobs, candidates: candidates, agents: agents, pipelineSteps: pipelineSteps,
    contracts: contracts, tenant: tenant
  }));
  try { cache.put(cacheKey, JSON.stringify(result), 60); } catch(e) {}
  return result;
}

function invalidateCache(tenantId) {
  tenantId = tenantId || "T-001";
  CacheService.getScriptCache().remove("allData_" + tenantId);
}

function getEmailsForCandidate(candidateId) {
  var emails = getSheetDataAsObjects("Emails")
    .filter(function(r){ return r.candidate_id === candidateId; })
    .sort(function(a, b){ return new Date(a.timestamp) - new Date(b.timestamp); });
  return JSON.parse(JSON.stringify(emails));
}

// ==========================================
// 候補者操作
// ==========================================
function updateStep(candidateId, newStepId, oldStepId) {
  updateCandidateStep(candidateId, newStepId);
  addLogEntry(candidateId, oldStepId || "", newStepId, "user");
  invalidateCache();
  return { success: true };
}

function addCandidate(data) {
  var result = addCandidateV2(data);
  invalidateCache();
  return result;
}

// A5: 候補者情報の編集
function updateCandidateDetails(candidateId, details) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName("Candidates");
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === candidateId) {
      var setCol = function(name, val) {
        var idx = headers.indexOf(name);
        if (idx !== -1 && val !== undefined && val !== null) sheet.getRange(i + 1, idx + 1).setValue(val);
      };
      if (details.name !== undefined) setCol("name", details.name);
      if (details.age !== undefined) setCol("age", details.age);
      if (details.email !== undefined) setCol("email", details.email);
      if (details.phone !== undefined) setCol("phone", details.phone);
      if (details.job_id !== undefined) setCol("job_id", details.job_id);
      if (details.notes !== undefined) setCol("notes", details.notes);
      setCol("updated_at", new Date().toISOString());
      invalidateCache();
      return { success: true };
    }
  }
  throw new Error("候補者が見つかりませんでした");
}

// A6: 承認時に求人を紐づけ
function approveCandidateWithJob(candidateId, jobId) {
  var steps = getSheetDataAsObjects("PipelineSteps")
    .filter(function(s){ return s.tenant_id === "T-001"; })
    .sort(function(a, b){ return Number(a.step_order) - Number(b.step_order); });
  var firstStep = steps.length > 0 ? steps[0] : null;
  if (!firstStep) throw new Error("PipelineStepsが未設定です");

  // 求人を紐づけ
  if (jobId) {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName("Candidates");
    var data = sheet.getDataRange().getValues();
    var headers = data[0];
    var jobCol = headers.indexOf("job_id");
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === candidateId && jobCol !== -1) {
        sheet.getRange(i + 1, jobCol + 1).setValue(jobId);
        break;
      }
    }
  }

  updateCandidateStep(candidateId, firstStep.step_id);
  addLogEntry(candidateId, "__PENDING__", firstStep.step_id, "user_approved");
  invalidateCache();

  var jobs = getSheetDataAsObjects("Jobs");
  var job = jobId ? jobs.filter(function(j){ return j.id === jobId; })[0] : null;
  return { success: true, newStepId: firstStep.step_id, newStepName: firstStep.step_name, jobTitle: job ? job.title : "" };
}

function rejectPendingCandidate(candidateId) {
  addLogEntry(candidateId, "__PENDING__", "__REJECTED__", "user_rejected");
  var success = deleteCandidateInSheet(candidateId);
  if (!success) throw new Error("候補者が見つかりませんでした");
  invalidateCache();
  return { success: true };
}

function deleteCandidate(candidateId) {
  var success = deleteCandidateInSheet(candidateId);
  if (!success) throw new Error("候補者が見つかりませんでした");
  invalidateCache();
  return { success: true };
}

// ==========================================
// エージェント・求人
// ==========================================
function addAgent(name, email) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Agents");
  var newId = "AGT-" + new Date().getTime();
  sheet.appendRow([newId, "T-001", name, email, "", "", "有効", new Date().toISOString()]);
  invalidateCache();
  return { success: true, id: newId };
}

function addJob(title, department, target, url) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Jobs");
  var newId = "JOB-" + new Date().getTime();
  sheet.appendRow([newId, "T-001", title, department, "", "", "", target, url, "公開中", new Date().toISOString(), ""]);
  invalidateCache();
  return { success: true };
}

function updateJob(jobId, title, department, target, url) {
  var success = updateJobDetailsInSheet(jobId, { title: title, department: department, target: target, url: url });
  if (!success) throw new Error("求人が見つかりませんでした");
  invalidateCache();
  return { success: true };
}

function updateJobStatus(jobId, newStatus) {
  updateJobStatusInSheet(jobId, newStatus);
  invalidateCache();
  return { success: true };
}

// ==========================================
// メール送信
// ==========================================
function sendEmail(to, subject, text, candidateId, ccAddress) {
  var tenants = getSheetDataAsObjects("Tenants").filter(function(t){ return t.id === "T-001"; });
  var replyTo = (tenants.length > 0 && tenants[0].notification_email) ? tenants[0].notification_email : "";
  var options = {};
  if (replyTo) options.replyTo = replyTo;
  if (ccAddress) options.cc = ccAddress;
  GmailApp.sendEmail(to, subject, text, options);
  if (candidateId) {
    var emailSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Emails");
    if (emailSheet) {
      emailSheet.appendRow(["EM-" + new Date().getTime(), candidateId, "T-001", "outbound",
        Session.getActiveUser().getEmail(), to, ccAddress || "", subject, text, new Date().toISOString(), ""]);
    }
  }
  return { success: true };
}

function sendBulkEmail(bccList, subject, text) {
  var tenants = getSheetDataAsObjects("Tenants").filter(function(t){ return t.id === "T-001"; });
  var replyTo = (tenants.length > 0 && tenants[0].notification_email) ? tenants[0].notification_email : "";
  var options = { bcc: bccList.join(",") };
  if (replyTo) options.replyTo = replyTo;
  GmailApp.sendEmail(Session.getActiveUser().getEmail(), subject, text, options);
  return { success: true };
}

function updateTenantNotificationEmail(tenantId, email) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Tenants");
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var idCol = headers.indexOf("id");
  var emailCol = headers.indexOf("notification_email");
  if (emailCol === -1) { emailCol = headers.length; sheet.getRange(1, emailCol + 1).setValue("notification_email"); }
  for (var i = 1; i < data.length; i++) {
    if (data[i][idCol] === tenantId) {
      sheet.getRange(i + 1, emailCol + 1).setValue(email);
      invalidateCache();
      return { success: true };
    }
  }
  throw new Error("テナントが見つかりませんでした");
}

// ==========================================
// 契約管理
// ==========================================
function updateContract(contractData) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName("AgentContracts");
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var agentId = contractData.agent_id;
  var tenantId = contractData.tenant_id || "T-001";
  var foundRow = -1;
  for (var i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf("agent_id")] === agentId && data[i][headers.indexOf("tenant_id")] === tenantId) { foundRow = i; break; }
  }
  if (foundRow >= 0) {
    var setCol = function(name, val) { var idx = headers.indexOf(name); if (idx !== -1 && val !== undefined) sheet.getRange(foundRow + 1, idx + 1).setValue(val); };
    setCol("fee_type", contractData.fee_type); setCol("fee_rate", contractData.fee_rate);
    setCol("fee_fixed_amount", contractData.fee_fixed_amount); setCol("payment_terms", contractData.payment_terms); setCol("notes", contractData.notes);
  } else {
    sheet.appendRow(["CNT-" + new Date().getTime(), agentId, tenantId, contractData.fee_type || "percent",
      contractData.fee_rate || "", contractData.fee_fixed_amount || "", contractData.contract_start || "",
      contractData.contract_end || "", contractData.payment_terms || "", contractData.notes || ""]);
  }
  invalidateCache();
  return { success: true };
}

// ==========================================
// 候補者登録 v2
// ==========================================
function addCandidateV2(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName("Candidates");
  var tenantId = data.tenant_id || "T-001";
  var now = new Date().toISOString();
  var newId = "CAND-" + new Date().getTime();
  var uuid = Utilities.getUuid();
  var sourceType = data.sourceType || "agent";
  var sourceCompany = data.sourceCompany || "";
  var steps = getSheetDataAsObjects("PipelineSteps").filter(function(s){ return s.tenant_id === tenantId; })
    .sort(function(a, b){ return Number(a.step_order) - Number(b.step_order); });
  var firstStep = steps.length > 0 ? steps[0] : null;
  var initialStepId = firstStep ? firstStep.step_id : "";
  var initialStepName = firstStep ? firstStep.step_name : "書類選考中";
  var changedByMap = { "agent": "user", "indeed": "indeed_api", "direct": "form", "hp": "form", "other": "user" };
  sheet.appendRow([newId, uuid, tenantId, sourceType, sourceCompany, data.agentId || "", data.jobId || "",
    data.name || "", data.age || "", data.email || "", data.phone || "",
    initialStepId, initialStepName, now, now, "", data.originalEmail || "", data.notes || ""]);
  addLogEntry(newId, "", initialStepId, changedByMap[sourceType] || "user");
  return { success: true, id: newId, applicant_uuid: uuid };
}

// ==========================================
// 受信メール取込
// ==========================================
function fetchInboundEmails() {
  var tenants = getSheetDataAsObjects("Tenants").filter(function(t){ return t.id === "T-001"; });
  var notificationEmail = (tenants.length > 0 && tenants[0].notification_email) ? tenants[0].notification_email : "";
  if (!notificationEmail) return;
  var emailSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Emails");
  if (!emailSheet) return;
  var candidates = getSheetDataAsObjects("Candidates").filter(function(c){ return c.tenant_id === "T-001"; });
  if (candidates.length === 0) return;
  var existingEmails = getSheetDataAsObjects("Emails");
  var existingMsgIds = {};
  existingEmails.forEach(function(e) { if (e.gmail_message_id) existingMsgIds[String(e.gmail_message_id)] = true; });
  var searchQuery = 'newer_than:7d (to:' + notificationEmail + ' OR from:' + notificationEmail + ')';
  var threads = GmailApp.search(searchQuery, 0, 50);
  threads.forEach(function(thread) {
    var messages = thread.getMessages();
    messages.forEach(function(message) {
      var msgId = message.getId();
      if (existingMsgIds[msgId]) return;
      var from = message.getFrom(); var to = message.getTo();
      var subject = message.getSubject(); var body = message.getPlainBody();
      var date = message.getDate().toISOString();
      var matchedCandidate = null;
      for (var i = 0; i < candidates.length; i++) {
        var cName = candidates[i].name;
        if (cName && (subject.indexOf(cName) !== -1 || body.substring(0, 500).indexOf(cName) !== -1)) { matchedCandidate = candidates[i]; break; }
      }
      if (!matchedCandidate) return;
      var senderEmail = from.match(/<(.+)>/) ? from.match(/<(.+)>/)[1] : from;
      var isOutbound = (senderEmail === Session.getActiveUser().getEmail() || senderEmail === notificationEmail);
      var direction = isOutbound ? "outbound" : "inbound";
      if (direction === "outbound") {
        var isDuplicate = existingEmails.some(function(e) { return e.candidate_id === matchedCandidate.id && e.direction === "outbound" && e.subject === subject; });
        if (isDuplicate) return;
      }
      emailSheet.appendRow(["EM-" + new Date().getTime() + "-" + Math.floor(Math.random() * 1000),
        matchedCandidate.id, "T-001", direction, from, to, "", subject, body.substring(0, 5000), date, msgId]);
      existingMsgIds[msgId] = true;
    });
  });
}

// ==========================================
// エージェント推薦メール自動処理
// ==========================================
var RECOMMEND_KEYWORDS = ["推薦", "ご推薦", "応募", "紹介", "履歴", "選考", "エントリー", "レジュメ"];

function processInboundEmails() {
  var agents = getSheetDataAsObjects("Agents").filter(function(a){ return a.tenant_id === "T-001" && a.email; });
  if (agents.length === 0) return;
  var agentDomains = {};
  agents.forEach(function(a) { var domain = a.email.split("@")[1]; if (domain) agentDomains[domain.toLowerCase()] = a; });
  var searchQuery = "is:unread newer_than:3d";
  var threads = GmailApp.search(searchQuery, 0, 100);
  if (threads.length === 0) return;
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var candidatesSheet = ss.getSheetByName("Candidates");
  var existingEmails = getSheetDataAsObjects("Emails");
  var processedMsgIds = {};
  existingEmails.forEach(function(e) { if (e.gmail_message_id) processedMsgIds[String(e.gmail_message_id)] = true; });
  var existingCandidates = getSheetDataAsObjects("Candidates").filter(function(c){ return c.tenant_id === "T-001"; });
  var existingEmailBodies = {};
  existingCandidates.forEach(function(c) { if (c.original_email) existingEmailBodies[c.original_email.substring(0, 200)] = true; });

  threads.forEach(function(thread) {
    var messages = thread.getMessages();
    var message = messages[messages.length - 1];
    var msgId = message.getId();
    if (processedMsgIds[msgId]) return;
    var sender = message.getFrom(); var subject = message.getSubject() || ""; var body = message.getPlainBody() || "";
    var emailMatch = sender.match(/<(.+)>/);
    var senderEmail = emailMatch ? emailMatch[1] : sender;
    var senderDomain = senderEmail.split("@")[1];
    if (!senderDomain) return;
    var agent = agentDomains[senderDomain.toLowerCase()];
    if (!agent) return;
    var hasKeyword = RECOMMEND_KEYWORDS.some(function(kw) { return subject.indexOf(kw) !== -1; });
    if (!hasKeyword) return;
    var bodyKey = body.substring(0, 200);
    if (existingEmailBodies[bodyKey]) return;
    var nameMatch = body.match(/【氏名】\s*(.+)/) || body.match(/氏名[：:]\s*(.+)/) || body.match(/名前[：:]\s*(.+)/);
    var ageMatch = body.match(/【年齢】\s*(\d+)/) || body.match(/年齢[：:]\s*(\d+)/) || body.match(/(\d{2})歳/);
    var candidateName = nameMatch ? nameMatch[1].trim().split(/[\s　\n]/)[0] : "要確認（" + subject.substring(0, 20) + "）";
    var candidateAge = ageMatch ? ageMatch[1] : "";
    var resumeUrls = [];
    var attachments = message.getAttachments();
    if (attachments.length > 0) {
      try {
        var rootFolder = DriveApp.getFolderById(getResumeFolderId());
        var tenantFolder;
        var folders = rootFolder.searchFolders("title = 'T-001'");
        if (folders.hasNext()) { tenantFolder = folders.next(); } else { tenantFolder = rootFolder.createFolder("T-001"); }
        attachments.forEach(function(attachment, idx) {
          var file = tenantFolder.createFile(attachment);
          var origName = attachment.getName() || "file";
          var ext = origName.lastIndexOf(".") !== -1 ? origName.substring(origName.lastIndexOf(".")) : "";
          var safeCompany = (agent.company_name || agent.name || "unknown").replace(/[\/\\:*?"<>|]/g, "_");
          var safeName = (candidateName || "unknown").replace(/[\/\\:*?"<>|]/g, "_");
          file.setName(agent.id + "_" + safeCompany + "_" + safeName + (attachments.length > 1 ? "_" + (idx+1) : "") + ext);
          try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(shareErr) {}
          resumeUrls.push("https://drive.google.com/file/d/" + file.getId() + "/view");
        });
      } catch(e) {}
    }
    var urlMatches = body.match(/https?:\/\/[^\s\n\r<>"]+/g);
    if (urlMatches) { urlMatches.forEach(function(u) { if (resumeUrls.indexOf(u) === -1) resumeUrls.push(u); }); }
    var now = new Date().toISOString();
    var newId = "CAND-" + new Date().getTime() + "-" + Math.floor(Math.random() * 1000);
    var uuid = Utilities.getUuid();
    var agentCompany = agent.company_name || agent.name || "不明";
    candidatesSheet.appendRow([newId, uuid, "T-001", "agent", agentCompany, agent.id, "",
      candidateName, candidateAge, "", "", "__PENDING__", "承認待ち", now, now,
      resumeUrls.join(", "), body.substring(0, 5000), ""]);
    addLogEntry(newId, "", "__PENDING__", "email_auto");
    var emailSheet = ss.getSheetByName("Emails");
    if (emailSheet) {
      emailSheet.appendRow(["EM-" + new Date().getTime(), newId, "T-001", "inbound",
        sender, message.getTo() || "", "", subject, body.substring(0, 5000), now, msgId]);
    }
    processedMsgIds[msgId] = true; existingEmailBodies[bodyKey] = true;
    thread.markRead();
  });
  invalidateCache();
}

// ==========================================
// ユーティリティ
// ==========================================
function updateCandidateStep(candidateId, newStepId) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName("Candidates");
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var stepIdCol = headers.indexOf("current_step_id");
  var labelCol = headers.indexOf("status_label");
  var updatedCol = headers.indexOf("updated_at");
  var steps = getSheetDataAsObjects("PipelineSteps");
  var step = steps.filter(function(s){ return s.step_id === newStepId; })[0];
  var stepName = step ? step.step_name : newStepId;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === candidateId) {
      if (stepIdCol !== -1) sheet.getRange(i + 1, stepIdCol + 1).setValue(newStepId);
      if (labelCol !== -1) sheet.getRange(i + 1, labelCol + 1).setValue(stepName);
      if (updatedCol !== -1) sheet.getRange(i + 1, updatedCol + 1).setValue(new Date().toISOString());
      return true;
    }
  }
  return false;
}

function updateJobStatusInSheet(jobId, newStatus) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Jobs");
  var data = sheet.getDataRange().getValues();
  var col = data[0].indexOf('status');
  if (col === -1) return false;
  for (var i = 1; i < data.length; i++) { if (data[i][0] === jobId) { sheet.getRange(i + 1, col + 1).setValue(newStatus); return true; } }
  return false;
}

function updateJobDetailsInSheet(jobId, jobData) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Jobs");
  var data = sheet.getDataRange().getValues(); var headers = data[0];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === jobId) {
      var setCol = function(name, val) { var idx = headers.indexOf(name); if (idx !== -1 && val !== undefined) sheet.getRange(i + 1, idx + 1).setValue(val); };
      setCol("title", jobData.title); setCol("department", jobData.department); setCol("target_count", jobData.target); setCol("url", jobData.url);
      return true;
    }
  }
  return false;
}

function deleteCandidateInSheet(candidateId) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Candidates");
  var data = sheet.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) { if (data[i][0] === candidateId) { sheet.deleteRow(i + 1); return true; } }
  return false;
}

function addLogEntry(candidateId, oldStepId, newStepId, changedBy) {
  SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Logs").appendRow([
    "LOG-" + new Date().getTime(), candidateId, oldStepId || "", newStepId, changedBy || "user", new Date().toISOString(), ""]);
}

function getSheetDataAsObjects(sheetName) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var headers = data[0]; var result = [];
  for (var i = 1; i < data.length; i++) { var obj = {}; for (var j = 0; j < headers.length; j++) { obj[headers[j]] = data[i][j]; } result.push(obj); }
  return result;
}

function checkAllData() {
  var result = getAllData("T-001");
  Logger.log("Steps: " + result.pipelineSteps.length + ", Candidates: " + result.candidates.length +
    ", Jobs: " + result.jobs.length + ", Contracts: " + result.contracts.length);
}