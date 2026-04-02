// ==========================================
// Agent Hub v2 - GAS Backend (HTML Service版)
// Phase 2 対応版
// ==========================================

const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
const RESUME_FOLDER_ID = "ここにフォルダIDを貼り付けてください";

// ==========================================
// HTML Service配信
// ==========================================
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Agent Hub v2 - 採用管理システム')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// ==========================================
// 初期セットアップ
// ==========================================
function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetDefs = {
    "Tenants":        ["id", "name", "created_at", "plan", "notes"],
    "Agents":         ["id", "tenant_id", "name", "email", "phone", "company_name", "status", "created_at"],
    "AgentContracts": ["contract_id", "agent_id", "tenant_id", "fee_type", "fee_rate", "fee_fixed_amount", "contract_start", "contract_end", "payment_terms", "notes"],
    "Jobs":           ["id", "tenant_id", "title", "department", "employment_type", "salary_min", "salary_max", "target_count", "url", "status", "created_at", "closed_at"],
    "PipelineSteps":  ["step_id", "tenant_id", "step_name", "step_order", "type", "is_terminal", "auto_notify_agent", "notify_template"],
    "Candidates":     ["id", "applicant_uuid", "tenant_id", "source_type", "source_company", "agent_id", "job_id", "name", "age", "email", "phone", "current_step_id", "status_label", "applied_at", "updated_at", "resume_url", "original_email", "notes"],
    "Logs":           ["log_id", "candidate_id", "old_step_id", "new_step_id", "changed_by", "timestamp", "notes"]
  };
  Object.entries(sheetDefs).forEach(([name, headers]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(headers);
    }
  });
}

// ==========================================
// google.script.run から呼ばれるサーバーサイド関数
// ==========================================

function getAllData(tenantId) {
  tenantId = tenantId || "T-001";
  var agents = getSheetDataAsObjects("Agents").filter(function(r){ return r.tenant_id === tenantId; });
  var jobs = getSheetDataAsObjects("Jobs").filter(function(r){ return r.tenant_id === tenantId; });
  var pipelineSteps = getSheetDataAsObjects("PipelineSteps")
    .filter(function(r){ return r.tenant_id === tenantId; })
    .sort(function(a, b){ return Number(a.step_order) - Number(b.step_order); });
  var contracts = getSheetDataAsObjects("AgentContracts").filter(function(r){ return r.tenant_id === tenantId; });

  var rawCandidates = getSheetDataAsObjects("Candidates").filter(function(r){ return r.tenant_id === tenantId; });
  var candidates = rawCandidates.map(function(c) {
    var agent = agents.filter(function(a){ return a.id === c.agent_id; })[0];
    var job = jobs.filter(function(j){ return j.id === c.job_id; })[0];
    var step = pipelineSteps.filter(function(s){ return s.step_id === c.current_step_id; })[0];
    return {
      id: c.id,
      applicant_uuid: c.applicant_uuid || "",
      name: c.name,
      agentName: agent ? agent.name : (c.source_company || "不明"),
      agentId: c.agent_id,
      agentEmail: agent ? agent.email : "",
      agent_name: agent ? agent.name : "",
      ageCategory: c.age + "歳",
      age: c.age,
      jobTitle: job ? job.title : "不明",
      jobId: c.job_id,
      skills: ["未設定"],
      desiredSalary: 0,
      current_step_id: c.current_step_id || "",
      status_label: c.status_label || "",
      status: c.current_step_id ? (c.status_label || (step ? step.step_name : c.current_step_id)) : (c.status_label || "書類選考中"),
      source_type: c.source_type || "agent",
      source_company: c.source_company || "",
      originalEmail: c.original_email || "",
      resumeUrl: c.resume_url || "",
      applied_at: c.applied_at || "",
      updated_at: c.updated_at || ""
    };
  });

  return JSON.parse(JSON.stringify({
    jobs: jobs,
    candidates: candidates,
    agents: agents,
    pipelineSteps: pipelineSteps,
    contracts: contracts
  }));
}

function updateStep(candidateId, newStepId, oldStepId) {
  updateCandidateStep(candidateId, newStepId);
  addLogEntry(candidateId, oldStepId || "", newStepId, "user");
  return { success: true };
}

function addCandidate(data) {
  return addCandidateV2(data);
}

function addAgent(name, email) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Agents");
  var newId = "AGT-" + new Date().getTime();
  sheet.appendRow([newId, "T-001", name, email, "", "", "有効", new Date().toISOString()]);
  return { success: true, id: newId, agent: { id: newId, tenant_id: "T-001", name: name, email: email } };
}

function addJob(title, department, target, url) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Jobs");
  var newId = "JOB-" + new Date().getTime();
  sheet.appendRow([newId, "T-001", title, department, "", "", "", target, url, "公開中", new Date().toISOString(), ""]);
  return { success: true };
}

function updateJob(jobId, title, department, target, url) {
  var success = updateJobDetailsInSheet(jobId, { title: title, department: department, target: target, url: url });
  if (!success) throw new Error("求人が見つかりませんでした");
  return { success: true };
}

function updateJobStatus(jobId, newStatus) {
  updateJobStatusInSheet(jobId, newStatus);
  return { success: true };
}

function deleteCandidate(candidateId) {
  var success = deleteCandidateInSheet(candidateId);
  if (!success) throw new Error("候補者が見つかりませんでした");
  return { success: true };
}

function sendEmail(to, subject, text) {
  GmailApp.sendEmail(to, subject, text);
  return { success: true };
}

function sendBulkEmail(bccList, subject, text) {
  GmailApp.sendEmail(Session.getActiveUser().getEmail(), subject, text, { bcc: bccList.join(",") });
  return { success: true };
}

// ==========================================
// Phase 2: 契約更新
// ==========================================
function updateContract(contractData) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName("AgentContracts");
  var data = sheet.getDataRange().getValues();
  var headers = data[0];

  // 既存契約を検索（agent_id + tenant_idで一意）
  var agentId = contractData.agent_id;
  var tenantId = contractData.tenant_id || "T-001";
  var foundRow = -1;

  for (var i = 1; i < data.length; i++) {
    var agentIdCol = headers.indexOf("agent_id");
    var tenantIdCol = headers.indexOf("tenant_id");
    if (data[i][agentIdCol] === agentId && data[i][tenantIdCol] === tenantId) {
      foundRow = i;
      break;
    }
  }

  if (foundRow >= 0) {
    // 更新
    var setCol = function(name, val) {
      var idx = headers.indexOf(name);
      if (idx !== -1 && val !== undefined) sheet.getRange(foundRow + 1, idx + 1).setValue(val);
    };
    setCol("fee_type", contractData.fee_type);
    setCol("fee_rate", contractData.fee_rate);
    setCol("fee_fixed_amount", contractData.fee_fixed_amount);
    setCol("payment_terms", contractData.payment_terms);
    setCol("notes", contractData.notes);
  } else {
    // 新規
    var contractId = "CNT-" + new Date().getTime();
    sheet.appendRow([
      contractId, agentId, tenantId,
      contractData.fee_type || "percent",
      contractData.fee_rate || "",
      contractData.fee_fixed_amount || "",
      contractData.contract_start || "",
      contractData.contract_end || "",
      contractData.payment_terms || "",
      contractData.notes || ""
    ]);
  }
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

  var steps = getSheetDataAsObjects("PipelineSteps")
    .filter(function(s){ return s.tenant_id === tenantId; })
    .sort(function(a, b){ return Number(a.step_order) - Number(b.step_order); });
  var firstStep = steps.length > 0 ? steps[0] : null;
  var initialStepId = firstStep ? firstStep.step_id : "";
  var initialStepName = firstStep ? firstStep.step_name : "書類選考中";

  var changedByMap = { "agent": "user", "indeed": "indeed_api", "direct": "form", "hp": "form", "other": "user" };
  var changedBy = changedByMap[sourceType] || "user";

  sheet.appendRow([
    newId, uuid, tenantId, sourceType, sourceCompany,
    data.agentId || "", data.jobId || "", data.name || "", data.age || "",
    data.email || "", data.phone || "",
    initialStepId, initialStepName, now, now, "", data.originalEmail || "", data.notes || ""
  ]);
  addLogEntry(newId, "", initialStepId, changedBy);
  return { success: true, id: newId, applicant_uuid: uuid };
}

// ==========================================
// インバウンドメール自動処理
// ==========================================
function processInboundEmails() {
  var searchQuery = 'is:unread "【氏名】" "【年齢】"';
  var threads = GmailApp.search(searchQuery);
  if (threads.length === 0) return;

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var candidatesSheet = ss.getSheetByName("Candidates");
  var agents = getSheetDataAsObjects("Agents");
  var jobs = getSheetDataAsObjects("Jobs");
  var rootFolder = DriveApp.getFolderById(RESUME_FOLDER_ID);

  threads.forEach(function(thread) {
    var message = thread.getMessages()[thread.getMessages().length - 1];
    var sender = message.getFrom();
    var to = message.getTo();
    var body = message.getPlainBody();

    var tenantId = "T-001";
    var toMatch = to.match(/\+(T-\d+)/);
    if (toMatch) tenantId = toMatch[1];

    var emailMatch = sender.match(/<(.+)>/);
    var domain = (emailMatch ? emailMatch[1] : sender).split('@')[1];
    var agent = agents.filter(function(a){ return a.email.indexOf(domain) !== -1; })[0];
    var agentId = agent ? agent.id : "AGT-UNKNOWN";
    var agentCompany = agent ? (agent.company_name || agent.name) : "不明";

    var nameMatch = body.match(/【氏名】\s*(.+)/);
    var ageMatch = body.match(/【年齢】\s*(\d+)/);
    var jobMatch = body.match(/【希望求人】\s*(.+)/);

    var candidateName = nameMatch ? nameMatch[1].trim() : "抽出エラー";
    var candidateAge = ageMatch ? ageMatch[1].trim() : "0";
    var jobTitle = jobMatch ? jobMatch[1].trim() : "";
    var job = jobs.filter(function(j){ return j.title.indexOf(jobTitle) !== -1; })[0];
    var jobId = job ? job.id : "JOB-UNKNOWN";

    var attachments = message.getAttachments();
    var resumeUrls = [];
    if (attachments.length > 0) {
      var tenantFolder;
      var folders = rootFolder.searchFolders("title = '" + tenantId + "'");
      if (folders.hasNext()) { tenantFolder = folders.next(); }
      else { tenantFolder = rootFolder.createFolder(tenantId); }
      attachments.forEach(function(attachment) {
        var file = tenantFolder.createFile(attachment);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        resumeUrls.push(file.getUrl());
      });
    }

    var steps = getSheetDataAsObjects("PipelineSteps")
      .filter(function(s){ return s.tenant_id === tenantId; })
      .sort(function(a, b){ return Number(a.step_order) - Number(b.step_order); });
    var firstStep = steps.length > 0 ? steps[0] : null;
    var initialStepId = firstStep ? firstStep.step_id : "";
    var initialStepName = firstStep ? firstStep.step_name : "書類選考中";

    var now = new Date().toISOString();
    var newId = "CAND-" + new Date().getTime();
    var uuid = Utilities.getUuid();

    candidatesSheet.appendRow([
      newId, uuid, tenantId, "agent", agentCompany, agentId, jobId,
      candidateName, candidateAge, "", "",
      initialStepId, initialStepName, now, now, resumeUrls.join(", "), body, ""
    ]);
    addLogEntry(newId, "", initialStepId, "email_auto");
    thread.markRead();
  });
}

// ==========================================
// ユーティリティ関数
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
  var statusColIndex = data[0].indexOf('status');
  if (statusColIndex === -1) return false;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === jobId) {
      sheet.getRange(i + 1, statusColIndex + 1).setValue(newStatus);
      return true;
    }
  }
  return false;
}

function updateJobDetailsInSheet(jobId, jobData) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Jobs");
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === jobId) {
      var setCol = function(name, val) {
        var idx = headers.indexOf(name);
        if (idx !== -1 && val !== undefined) sheet.getRange(i + 1, idx + 1).setValue(val);
      };
      setCol("title", jobData.title);
      setCol("department", jobData.department);
      setCol("target_count", jobData.target);
      setCol("url", jobData.url);
      return true;
    }
  }
  return false;
}

function deleteCandidateInSheet(candidateId) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Candidates");
  var data = sheet.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === candidateId) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function addLogEntry(candidateId, oldStepId, newStepId, changedBy) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Logs");
  sheet.appendRow([
    "LOG-" + new Date().getTime(), candidateId,
    oldStepId || "", newStepId, changedBy || "user",
    new Date().toISOString(), ""
  ]);
}

function getSheetDataAsObjects(sheetName) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var headers = data[0];
  var result = [];
  for (var i = 1; i < data.length; i++) {
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    result.push(obj);
  }
  return result;
}

// デバッグ用
function checkSpreadsheet() {
  Logger.log(SpreadsheetApp.getActiveSpreadsheet().getUrl());
}

function checkPipelineSteps() {
  var data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("PipelineSteps").getDataRange().getValues();
  Logger.log("行数: " + data.length);
  Logger.log("ヘッダー: " + JSON.stringify(data[0]));
  Logger.log("1行目データ: " + JSON.stringify(data[1]));
}

function checkAllData() {
  var result = getAllData("T-001");
  Logger.log("ステップ数: " + result.pipelineSteps.length);
  Logger.log("候補者数: " + result.candidates.length);
  Logger.log("求人数: " + result.jobs.length);
  Logger.log("契約数: " + result.contracts.length);
}
