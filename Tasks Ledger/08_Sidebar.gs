/**
 * Manages the persistent right-hand sidebar for Tasks Ledger.
 * Provides unified access to Add Task (for monthly sheets) and Generate DSR (for Dashboard).
 */

/**
 * Opens the right-side sidebar, auto-selecting the appropriate tab (Add Task or DSR)
 * based on the active sheet or requested tab.
 * @param {string=} requestedTab Optional 'task' or 'dsr'.
 */
function showSidebar(requestedTab) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheet = ss ? ss.getActiveSheet() : null;
  const activeSheetName = activeSheet ? activeSheet.getName() : '';
  const defaultTab = requestedTab || (activeSheetName === 'Dashboard' ? 'dsr' : 'task');

  // Persist requestedTab preference for client-side bootstrapping
  if (requestedTab) {
    try {
      PropertiesService.getUserProperties().setProperty('LAST_REQUESTED_SIDEBAR_TAB', requestedTab);
    } catch (e) {
      // Graceful fallback if user properties unavailable
    }
  }

  const html = getSidebarHtmlOutput()
    .setTitle('Tasks Ledger Command Center');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Opens the right-side sidebar explicitly focused on the Add Task form.
 */
function showAddTaskSidebar() {
  showSidebar('task');
}

/**
 * Opens the right-side sidebar explicitly focused on the DSR Generator.
 */
function showDSRSidebar() {
  showSidebar('dsr');
}

/**
 * Loads the Sidebar HTML safely with multi-path probe and inline fallback.
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function getSidebarHtmlOutput() {
  const possiblePaths = ['09_Sidebar', 'Sidebar', 'Tasks Ledger/09_Sidebar', 'Tasks Ledger/Sidebar'];
  for (let i = 0; i < possiblePaths.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(possiblePaths[i]);
    } catch (e) {
      // Continue to next candidate path
    }
  }
  return HtmlService.createHtmlOutput(getInlineSidebarHtml());
}

/**
 * Returns contextual initialization data for the sidebar:
 * active sheet name, date metadata, available projects, and status choices.
 * @return {{activeSheetName: string, todayStr: string, yesterdayStr: string, projects: string[], statuses: string[], defaultStatus: string, initialView: string}}
 */
function getSidebarInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheet = ss ? ss.getActiveSheet() : null;
  const activeSheetName = activeSheet ? activeSheet.getName() : '';
  const { todayStr } = getTodayContext(ss);
  const yesterdayCtx = getYesterdayContext(ss);

  const projects = getProjectList(ss);
  const statuses = getStatusList(ss);
  const isDashboard = activeSheetName === 'Dashboard';

  let requestedTab = null;
  try {
    const userProps = PropertiesService.getUserProperties();
    requestedTab = userProps.getProperty('LAST_REQUESTED_SIDEBAR_TAB');
    if (requestedTab) {
      userProps.deleteProperty('LAST_REQUESTED_SIDEBAR_TAB');
    }
  } catch (e) {
    // Graceful fallback
  }

  return {
    activeSheetName: activeSheetName,
    todayStr: todayStr,
    yesterdayStr: yesterdayCtx.dateStr,
    projects: projects,
    statuses: statuses,
    defaultStatus: statuses.includes('Not Started') ? 'Not Started' : (statuses[0] || 'Not Started'),
    initialView: requestedTab || (isDashboard ? 'dsr' : 'task')
  };
}

/**
 * Returns inline HTML for the right sidebar as a resilient fallback.
 * Guarantees that the right sidebar works even if Sidebar.html was not created in Apps Script.
 * @return {string}
 */
function getInlineSidebarHtml() {
  return '<!DOCTYPE html>\n' +
    '<html>\n' +
    '  <head>\n' +
    '    <base target="_top" />\n' +
    '    <link rel="preconnect" href="https://fonts.googleapis.com" />\n' +
    '    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />\n' +
    '    <link href="https://fonts.googleapis.com/css2?family=Roboto+Mono:wght@400;500;600;700&display=swap" rel="stylesheet" />\n' +
    '    <style>\n' +
    '      * { box-sizing: border-box; }\n' +
    '      body { margin: 0; padding: 12px; font-family: "Roboto Mono", monospace; font-size: 12px; color: #1f2933; background: #f8fafc; overflow-x: hidden; }\n' +
    '      .header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; padding-bottom: 6px; border-bottom: 1px solid #e2e8f0; }\n' +
    '      .brand { font-weight: 700; font-size: 13px; color: #243b53; }\n' +
    '      .refresh-btn { background: none; border: 1px solid #cbd2d9; border-radius: 4px; padding: 2px 6px; font-size: 11px; cursor: pointer; color: #52606d; font-family: inherit; }\n' +
    '      .tabs { display: flex; gap: 4px; background: #e2e8f0; padding: 3px; border-radius: 6px; margin-bottom: 12px; }\n' +
    '      .tab-btn { flex: 1; padding: 6px 8px; border: none; border-radius: 4px; background: transparent; font-family: inherit; font-size: 11px; font-weight: 600; color: #52606d; cursor: pointer; text-align: center; }\n' +
    '      .tab-btn.active { background: #ffffff; color: #243b53; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }\n' +
    '      .panel { display: none; }\n' +
    '      .panel.active { display: block; }\n' +
    '      .field { margin-bottom: 10px; }\n' +
    '      label { display: block; font-weight: 600; color: #334e68; margin-bottom: 4px; font-size: 11px; }\n' +
    '      .required { color: #d64545; }\n' +
    '      .date-group { display: flex; gap: 4px; align-items: center; }\n' +
    '      .date-group input[type="date"] { flex: 1; min-width: 0; }\n' +
    '      .quick-date-btn { background: #f0f4f8; border: 1px solid #cbd2d9; border-radius: 4px; padding: 6px 7px; font-family: inherit; font-size: 10px; font-weight: 600; color: #243b53; cursor: pointer; white-space: nowrap; }\n' +
    '      input[type="text"], input[type="date"], select, textarea { width: 100%; padding: 6px 8px; border: 1px solid #cbd2d9; border-radius: 5px; font-size: 11px; font-family: inherit; color: #102a43; background: #ffffff; }\n' +
    '      input[type="text"]:focus, input[type="date"]:focus, select:focus, textarea:focus { outline: none; border-color: #243b53; }\n' +
    '      textarea { resize: vertical; min-height: 52px; }\n' +
    '      .badge { display: block; background: #eef2ff; color: #3730a3; border: 1px solid #c7d2fe; border-radius: 4px; padding: 5px 8px; font-size: 10px; font-weight: 600; margin-bottom: 10px; text-align: center; }\n' +
    '      .badge.off-day { background: #fef3c7; color: #92400e; border-color: #fde68a; }\n' +
    '      .btn { width: 100%; border: none; border-radius: 5px; padding: 8px 10px; font-family: inherit; font-size: 11px; font-weight: 600; cursor: pointer; margin-bottom: 6px; }\n' +
    '      .btn:disabled { opacity: 0.6; cursor: not-allowed; }\n' +
    '      .btn-primary { background: #243b53; color: #ffffff; }\n' +
    '      .btn-secondary { background: #ffffff; color: #243b53; border: 1px solid #243b53; }\n' +
    '      .btn-success { background: #10b981; color: #ffffff; }\n' +
    '      .action-row { display: flex; gap: 6px; margin-top: 6px; }\n' +
    '      .action-row .btn { flex: 1; margin-bottom: 0; }\n' +
    '      .msg { min-height: 16px; font-size: 10.5px; margin-top: 6px; text-align: center; }\n' +
    '      .msg.error { color: #c53030; }\n' +
    '      .msg.success { color: #2f855a; }\n' +
    '      .task-row-card { background: #ffffff; border: 1px solid #cbd2d9; border-radius: 6px; padding: 8px; margin-bottom: 8px; }\n' +
    '      .task-row-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; }\n' +
    '      .task-row-title { font-size: 10px; font-weight: 700; color: #52606d; text-transform: uppercase; }\n' +
    '      .remove-row-btn { background: none; border: none; color: #c53030; font-size: 14px; font-weight: 700; line-height: 1; padding: 0 4px; cursor: pointer; }\n' +
    '      .task-row-card .field { margin-bottom: 7px; }\n' +
    '      .task-row-card .field:last-child { margin-bottom: 0; }\n' +
    '      .task-row-card textarea { min-height: 38px; }\n' +
    '      .btn-dashed { background: #f0f4f8; color: #243b53; border: 1px dashed #9fb3c8; margin-bottom: 8px; }\n' +
    '      .dsr-preview-box { width: 100%; height: 180px; font-size: 10px; line-height: 1.4; background: #f8fafc; border: 1px solid #cbd2d9; border-radius: 5px; padding: 6px; white-space: pre-wrap; word-break: break-word; font-family: inherit; resize: vertical; margin-bottom: 8px; }\n' +
    '    </style>\n' +
    '  </head>\n' +
    '  <body>\n' +
    '    <div class="header">\n' +
    '      <span class="brand">⚡ Tasks Ledger</span>\n' +
    '      <button type="button" class="refresh-btn" id="btnSync" title="Sync with active sheet" onclick="syncActiveSheet(true)">🔄 Sync</button>\n' +
    '    </div>\n' +
    '    <div class="tabs">\n' +
    '      <button type="button" class="tab-btn active" id="tabBtnTask" onclick="switchView(\'task\')">➕ Add Task</button>\n' +
    '      <button type="button" class="tab-btn" id="tabBtnDSR" onclick="switchView(\'dsr\')">📄 DSR</button>\n' +
    '    </div>\n' +
    '    <div class="panel active" id="panelTask">\n' +
    '      <div class="badge" id="taskBadge">Initializing Tasks Ledger...</div>\n' +
    '      <form id="sidebarTaskForm">\n' +
    '        <div class="field">\n' +
    '          <label for="sbDate">Date <span class="required">*</span></label>\n' +
    '          <div class="date-group">\n' +
    '            <input id="sbDate" name="sbDate" type="date" required />\n' +
    '            <button type="button" class="quick-date-btn" id="btnDateToday">Today</button>\n' +
    '            <button type="button" class="quick-date-btn" id="btnDateYest">Yest</button>\n' +
    '          </div>\n' +
    '        </div>\n' +
    '        <div class="field">\n' +
    '          <label for="sbProject">Project</label>\n' +
    '          <select id="sbProject" name="sbProject"><option value="">Select project...</option></select>\n' +
    '        </div>\n' +
    '        <div class="field">\n' +
    '          <label for="sbStatus">Status</label>\n' +
    '          <select id="sbStatus" name="sbStatus"><option value="Not Started" selected>Not Started</option></select>\n' +
    '        </div>\n' +
    '        <div class="field">\n' +
    '          <label>Tasks <span class="required">*</span></label>\n' +
    '          <div id="sbTaskRows"></div>\n' +
    '          <button type="button" class="btn btn-dashed" id="btnAddRow">+ Add Another Task</button>\n' +
    '        </div>\n' +
    '        <div class="msg" id="taskMsg"></div>\n' +
    '        <button type="submit" class="btn btn-primary" id="btnSaveTask">Save Task</button>\n' +
    '        <button type="button" class="btn btn-secondary" id="btnSaveAnother" onclick="saveTaskFromSidebar(false)">Save &amp; Add Another</button>\n' +
    '      </form>\n' +
    '    </div>\n' +
    '    <div class="panel" id="panelDSR">\n' +
    '      <div class="badge" id="dsrBadge">Generate Daily Status Report</div>\n' +
    '      <div class="field">\n' +
    '        <label for="sbDsrDate">Report Date</label>\n' +
    '        <div class="date-group">\n' +
    '          <input id="sbDsrDate" type="date" />\n' +
    '          <button type="button" class="quick-date-btn" id="btnDsrToday">Today</button>\n' +
    '          <button type="button" class="quick-date-btn" id="btnDsrYest">Yest</button>\n' +
    '        </div>\n' +
    '      </div>\n' +
    '      <button type="button" class="btn btn-primary" id="btnGenDsr" onclick="loadSidebarDSR()">Generate DSR Report</button>\n' +
    '      <textarea id="sbDsrText" class="dsr-preview-box" placeholder="Click \'Generate DSR Report\' to preview text..."></textarea>\n' +
    '      <button type="button" class="btn btn-success" id="btnCopyDsr" onclick="copySidebarDSR()">📋 Copy</button>\n' +
    '      <div class="msg" id="dsrMsg"></div>\n' +
    '    </div>\n' +
    '    <script>\n' +
    '      function getLocalISODate(offset) {\n' +
    '        const d = new Date(); if (offset) d.setDate(d.getDate() + offset);\n' +
    '        return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;\n' +
    '      }\n' +
    '      const clientToday = getLocalISODate(0);\n' +
    '      const clientYest = getLocalISODate(-1);\n' +
    '      let state = { activeSheetName: "", todayStr: clientToday, yesterdayStr: clientYest, projects: [], statuses: ["Not Started", "Pending", "In Progress", "On Hold", "Completed", "Cancelled"], defaultStatus: "Not Started", initialView: "task" };\n' +
    '      const panelTask = document.getElementById("panelTask");\n' +
    '      const panelDSR = document.getElementById("panelDSR");\n' +
    '      const tabBtnTask = document.getElementById("tabBtnTask");\n' +
    '      const tabBtnDSR = document.getElementById("tabBtnDSR");\n' +
    '      const taskBadge = document.getElementById("taskBadge");\n' +
    '      const dsrBadge = document.getElementById("dsrBadge");\n' +
    '      const sbDate = document.getElementById("sbDate");\n' +
    '      const sbProject = document.getElementById("sbProject");\n' +
    '      const sbStatus = document.getElementById("sbStatus");\n' +
    '      const sbTaskRows = document.getElementById("sbTaskRows");\n' +
    '      const btnAddRow = document.getElementById("btnAddRow");\n' +
    '      const taskMsg = document.getElementById("taskMsg");\n' +
    '      const btnSaveTask = document.getElementById("btnSaveTask");\n' +
    '      const btnSaveAnother = document.getElementById("btnSaveAnother");\n' +
    '      const sbDsrDate = document.getElementById("sbDsrDate");\n' +
    '      const sbDsrText = document.getElementById("sbDsrText");\n' +
    '      const dsrMsg = document.getElementById("dsrMsg");\n' +
    '      const btnGenDsr = document.getElementById("btnGenDsr");\n' +
    '      const btnCopyDsr = document.getElementById("btnCopyDsr");\n' +
    '      sbDate.value = clientToday; sbDsrDate.value = clientToday; updateTaskBadge(clientToday);\n' +
    '      function buildStatusSelectOptions(selectEl, selectedValue) {\n' +
    '        const statuses = (Array.isArray(state.statuses) && state.statuses.length > 0) ? state.statuses : ["Not Started", "Pending", "In Progress", "On Hold", "Completed", "Cancelled"];\n' +
    '        const targetVal = selectedValue || state.defaultStatus || "Not Started";\n' +
    '        selectEl.innerHTML = "";\n' +
    '        statuses.forEach(s => { const opt = document.createElement("option"); opt.value = s; opt.textContent = s; if (s === targetVal) opt.selected = true; selectEl.appendChild(opt); });\n' +
    '      }\n' +
    '      function createTaskRowCard() {\n' +
    '        const card = document.createElement("div");\n' +
    '        card.className = "task-row-card";\n' +
    '        card.innerHTML = "<div class=\\"task-row-top\\"><span class=\\"task-row-title\\">Task</span><button type=\\"button\\" class=\\"remove-row-btn\\" title=\\"Remove task\\">&times;</button></div><div class=\\"field\\"><input type=\\"text\\" class=\\"row-task-name\\" placeholder=\\"Enter task name\\" /></div><div class=\\"field\\"><textarea class=\\"row-notes\\" placeholder=\\"Optional notes...\\"></textarea></div>";\n' +
    '        card.querySelector(".remove-row-btn").onclick = () => { card.remove(); refreshTaskRowsUI(); };\n' +
    '        return card;\n' +
    '      }\n' +
    '      function addTaskRow(focusNew) { const card = createTaskRowCard(); sbTaskRows.appendChild(card); refreshTaskRowsUI(); if (focusNew) card.querySelector(".row-task-name").focus(); }\n' +
    '      function resetTaskRows(focusFirst) { sbTaskRows.innerHTML = ""; addTaskRow(focusFirst); }\n' +
    '      function refreshTaskRowsUI() {\n' +
    '        const cards = sbTaskRows.querySelectorAll(".task-row-card");\n' +
    '        cards.forEach((card, idx) => { card.querySelector(".task-row-title").textContent = "Task #" + (idx + 1); card.querySelector(".remove-row-btn").style.display = cards.length > 1 ? "inline-block" : "none"; });\n' +
    '        btnSaveTask.textContent = cards.length > 1 ? "Save Tasks (" + cards.length + ")" : "Save Task";\n' +
    '      }\n' +
    '      btnAddRow.onclick = () => addTaskRow(true);\n' +
    '      buildStatusSelectOptions(sbStatus);\n' +
    '      resetTaskRows(false);\n' +
    '      function switchView(view) {\n' +
    '        if (view === "dsr") {\n' +
    '          panelTask.classList.remove("active"); panelDSR.classList.add("active");\n' +
    '          tabBtnTask.classList.remove("active"); tabBtnDSR.classList.add("active");\n' +
    '          if (!sbDsrText.value.trim()) loadSidebarDSR();\n' +
    '        } else {\n' +
    '          panelDSR.classList.remove("active"); panelTask.classList.add("active");\n' +
    '          tabBtnDSR.classList.remove("active"); tabBtnTask.classList.add("active");\n' +
    '          const firstInput = sbTaskRows.querySelector(".row-task-name"); if (firstInput) firstInput.focus();\n' +
    '        }\n' +
    '      }\n' +
    '      function updateTaskBadge(dateVal) {\n' +
    '        if (!dateVal) return;\n' +
    '        const parts = dateVal.split("-");\n' +
    '        if (parts.length === 3) {\n' +
    '          const y = Number(parts[0]); const m = Number(parts[1]); const d = Number(parts[2]);\n' +
    '          const dayNames = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];\n' +
    '          const dt = new Date(y, m - 1, d);\n' +
    '          const dayName = dayNames[dt.getDay()];\n' +
    '          const isOffDay = dt.getDay() === 0 || dt.getDay() === 6;\n' +
    '          const sheetName = String(m).padStart(2, "0") + "-" + String(y).slice(-2);\n' +
    '          taskBadge.textContent = "Target: " + sheetName + " • " + dateVal + " (" + dayName + (isOffDay ? " • Off Day" : "") + ")";\n' +
    '          taskBadge.className = "badge" + (isOffDay ? " off-day" : "");\n' +
    '        }\n' +
    '      }\n' +
    '      function initSidebar(data, isBackgroundSync) {\n' +
    '        if (!data) return;\n' +
    '        state = Object.assign({}, state, data);\n' +
    '        if (!isBackgroundSync && data.todayStr) { sbDate.value = data.todayStr; sbDsrDate.value = data.todayStr; updateTaskBadge(data.todayStr); }\n' +
    '        if (Array.isArray(data.projects)) {\n' +
    '          const prevProject = sbProject.value;\n' +
    '          sbProject.innerHTML = "<option value=\\"\\">Select project...</option>";\n' +
    '          data.projects.forEach(p => { const opt = document.createElement("option"); opt.value = p; opt.textContent = p; sbProject.appendChild(opt); });\n' +
    '          if (prevProject && data.projects.includes(prevProject)) sbProject.value = prevProject;\n' +
    '        }\n' +
    '        if (Array.isArray(data.statuses) && data.statuses.length > 0) buildStatusSelectOptions(sbStatus, sbStatus.value);\n' +
    '        document.getElementById("btnDateToday").onclick = () => { sbDate.value = state.todayStr; updateTaskBadge(state.todayStr); };\n' +
    '        document.getElementById("btnDateYest").onclick = () => { sbDate.value = state.yesterdayStr; updateTaskBadge(state.yesterdayStr); };\n' +
    '        document.getElementById("btnDsrToday").onclick = () => { sbDsrDate.value = state.todayStr; loadSidebarDSR(); };\n' +
    '        document.getElementById("btnDsrYest").onclick = () => { sbDsrDate.value = state.yesterdayStr; loadSidebarDSR(); };\n' +
    '        sbDate.onchange = () => updateTaskBadge(sbDate.value);\n' +
    '        if (!isBackgroundSync) {\n' +
    '          if (data.initialView === "dsr" || data.activeSheetName === "Dashboard") switchView("dsr"); else switchView("task");\n' +
    '        }\n' +
    '      }\n' +
    '      function syncActiveSheet(showNotification) {\n' +
    '        google.script.run\n' +
    '          .withSuccessHandler(data => { initSidebar(data, !showNotification); if (showNotification) setTaskMessage("Synced with: " + data.activeSheetName, "success"); })\n' +
    '          .withFailureHandler(err => { if (showNotification) setTaskMessage("Sync note: " + (err.message || "current values"), "error"); })\n' +
    '          .getSidebarInitData();\n' +
    '      }\n' +
    '      document.getElementById("sidebarTaskForm").onsubmit = (e) => { e.preventDefault(); saveTaskFromSidebar(true); };\n' +
    '      function saveTaskFromSidebar(clearAll) {\n' +
    '        const cards = Array.from(sbTaskRows.querySelectorAll(".task-row-card"));\n' +
    '        const tasks = cards.map(card => ({\n' +
    '          taskName: card.querySelector(".row-task-name").value.trim(),\n' +
    '          notes: card.querySelector(".row-notes").value.trim()\n' +
    '        })).filter(t => t.taskName.length > 0);\n' +
    '        if (tasks.length === 0) { setTaskMessage("At least one Task Name is required.", "error"); const fi = sbTaskRows.querySelector(".row-task-name"); if (fi) fi.focus(); return; }\n' +
    '        setTaskBusy(true); setTaskMessage("", "");\n' +
    '        const payload = { taskDate: sbDate.value || state.todayStr, projectName: sbProject.value.trim(), status: sbStatus.value || state.defaultStatus || "Not Started", tasks: tasks };\n' +
    '        google.script.run\n' +
    '          .withSuccessHandler(res => {\n' +
    '            setTaskBusy(false);\n' +
    '            setTaskMessage("Saved " + res.count + " " + (res.count === 1 ? "task" : "tasks") + " to " + res.monthName + " (Row " + res.row + ").", "success");\n' +
    '            if (clearAll) { sbProject.value = ""; sbStatus.value = state.defaultStatus || "Not Started"; }\n' +
    '            resetTaskRows(true);\n' +
    '          })\n' +
    '          .withFailureHandler(err => { setTaskBusy(false); setTaskMessage(err.message || "Error saving tasks.", "error"); })\n' +
    '          .addMultipleTasksForProject(payload);\n' +
    '      }\n' +
    '      function setTaskBusy(busy) {\n' +
    '        btnSaveTask.disabled = busy; btnSaveAnother.disabled = busy; btnAddRow.disabled = busy;\n' +
    '        if (busy) btnSaveTask.textContent = "Saving..."; else refreshTaskRowsUI();\n' +
    '      }\n' +
    '      function setTaskMessage(txt, type) { taskMsg.textContent = txt; taskMsg.className = "msg " + (type || ""); }\n' +
    '      function loadSidebarDSR() {\n' +
    '        const dateVal = sbDsrDate.value || state.todayStr;\n' +
    '        btnGenDsr.disabled = true; btnGenDsr.textContent = "Generating..."; setDsrMessage("", "");\n' +
    '        google.script.run\n' +
    '          .withSuccessHandler(res => {\n' +
    '            btnGenDsr.disabled = false; btnGenDsr.textContent = "Generate DSR Report";\n' +
    '            sbDsrText.value = (res && res.dsrText) || ""; dsrBadge.textContent = "DSR for " + ((res && res.formattedDate) || dateVal);\n' +
    '            setDsrMessage("Generated report for " + ((res && res.formattedDate) || dateVal), "success");\n' +
    '          })\n' +
    '          .withFailureHandler(err => {\n' +
    '            btnGenDsr.disabled = false; btnGenDsr.textContent = "Generate DSR Report";\n' +
    '            setDsrMessage(err.message || "Error generating DSR.", "error");\n' +
    '          })\n' +
    '          .getDSRInitData(dateVal);\n' +
    '      }\n' +
    '      function copySidebarDSR() {\n' +
    '        const text = sbDsrText.value;\n' +
    '        if (!text) { setDsrMessage("Generate report first.", "error"); return; }\n' +
    '        navigator.clipboard.writeText(text).then(() => { setDsrMessage("Copied to clipboard!", "success"); }).catch(() => {\n' +
    '          sbDsrText.select(); document.execCommand("copy"); setDsrMessage("Copied via fallback!", "success");\n' +
    '        });\n' +
    '      }\n' +
    '      function setDsrMessage(txt, type) { dsrMsg.textContent = txt; dsrMsg.className = "msg " + (type || ""); }\n' +
    '      google.script.run\n' +
    '        .withSuccessHandler(initSidebar)\n' +
    '        .withFailureHandler(err => setTaskMessage(err.message || "Loaded with defaults.", ""))\n' +
    '        .getSidebarInitData();\n' +
    '      window.addEventListener("focus", function() { syncActiveSheet(false); });\n' +
    '    </script>\n' +
    '  </body>\n' +
    '</html>';
}