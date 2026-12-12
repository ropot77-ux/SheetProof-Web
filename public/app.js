(() => {
  "use strict";

  const token = document.querySelector('meta[name="sheetproof-token"]')?.content || "";
  const $ = (id) => document.getElementById(id);
  const state = {
    language: "ar", uploaded: null, selectedFile: null, selectedSheets: null,
    jobId: null, pendingJobId: null, reportName: null, uploading: false,
    operationActive: false, retryMode: null, issueTotal: 0,
    uploadSequence: 0, shuttingDown: false
  };

  const translations = {
    ar: {
      retry: "إعادة المحاولة", retrying: "جارٍ إعادة المحاولة…", retryNeeded: "تعذر إكمال العملية؛ أعد المحاولة.", operationBusy: "انتظر حتى تنتهي العملية الحالية.",
      brandTag: "فحص بياناتك بثقة", localOnly: "معالجة محلية", themeDark: "الوضع الداكن", themeLight: "الوضع الفاتح", exit: "إغلاق البرنامج", exitConfirm: "هل تريد إغلاق SheetProof؟", closing: "جارٍ إغلاق SheetProof…", readyLog: "SheetProof جاهز.", eyebrow: "جودة بيانات أوضح، في لحظات",
      title: "افحص جدول بياناتك", subtitle: "اكتشف القيم الناقصة والتكرارات ومشكلات البريد الإلكتروني، ثم راجع تقريراً منظماً.",
      chooseTitle: "اختر ملفاً للفحص", chooseHint: "ملفات CSV وExcel بصيغة XLSX، حتى 200 ميغابايت", dropTitle: "اسحب الملف وأفلته هنا",
      dropHint: "أو اختره من جهازك", browse: "اختيار ملف", ready: "جاهز", sheetsTitle: "أوراق المصنف",
      selectAll: "تحديد الكل", sheetsHint: "ستُفحص الأوراق المحددة فقط.", start: "بدء الفحص", privacy: "ملفاتك لا تغادر هذا الجهاز",
      uploading: "جارٍ رفع الملف محلياً…", processing: "جارٍ فحص البيانات…", complete: "اكتمل الفحص",
      resultsTitle: "نتائج الفحص", resultsHint: "ستظهر الملخصات والتفاصيل هنا بعد الفحص.", download: "تنزيل التقرير",
      openReport: "فتح في Excel", rows: "صفوف البيانات", issues: "المشكلات المكتشفة", sheetsInspected: "الأوراق المفحوصة",
      detailsTitle: "تفاصيل المشكلات", detailsHint: "اختر ملفاً وابدأ الفحص لعرض التفاصيل.", colType: "نوع المشكلة",
      colSheet: "الورقة", colRow: "الصف", colColumn: "العمود", colValue: "القيمة", colDescription: "الوصف",
      emptyTable: "لا توجد نتائج لعرضها بعد.", activityTitle: "سجل النشاط", clearLog: "مسح السجل",
      activityEmpty: "ستظهر هنا حالة الفحص والرسائل المهمة.", footer: "أداة محلية لفحص ملفات الجداول",
      noIssues: "لم تُكتشف مشكلات في الملف.", issuesFound: "مشكلات مسجلة في التقرير.", tooMany: "يُعرض أول {shown} من أصل {total} مشكلة.",
      uploadDone: "تم تحميل الملف محلياً.", uploadStarted: "جارٍ تحميل الملف…", inspectStarted: "بدأ فحص الملف.",
      reportReady: "تم إنشاء التقرير بنجاح.", cancelled: "أُلغي اختيار الملف.", unsupported: "اختر ملف CSV أو XLSX صالحاً.",
      uploadError: "تعذر تحميل الملف.", inspectError: "تعذر إكمال الفحص.", reselectFile: "اختر الملف مرة أخرى لبدء فحص جديد.", pickFirst: "اختر ملفاً أولاً.",
      selectSheet: "اختر ورقة واحدة على الأقل.", openStarted: "جارٍ فتح التقرير في Excel…", openDone: "تم إرسال التقرير إلى Excel.",
      downloadError: "تعذر تنزيل التقرير.", openError: "تعذر فتح التقرير. يمكنك تنزيله بدلاً من ذلك.",
      rowsLabel: "صفوف", issuesLabel: "مشكلة", sheetLabel: "ورقة", sheetsLabel: "أوراق",
      issueNames: { "Missing value": "قيمة ناقصة", "Duplicate row": "صف مكرر", "Duplicate email": "بريد مكرر", "Invalid email": "بريد غير صالح", "Missing header": "عنوان ناقص", "Duplicate header": "عنوان مكرر", "Unexpected column": "عمود زائد" },
      issueDescriptions: { "This cell is empty": "هذه الخلية فارغة", "Email format is invalid": "صيغة البريد الإلكتروني غير صالحة", "Header cell is empty": "خلية العنوان فارغة", "Row has more cells than the header": "يحتوي الصف على خلايا أكثر من العناوين" }
    },
    en: {
      retry: "Retry", retrying: "Retrying…", retryNeeded: "The operation failed. Try again.", operationBusy: "Wait for the current operation to finish.",
      brandTag: "Confident data checks", localOnly: "Processed locally", themeDark: "Dark mode", themeLight: "Light mode", exit: "Quit", exitConfirm: "Close SheetProof?", closing: "Closing SheetProof…", readyLog: "SheetProof is ready.", eyebrow: "Clearer data quality, in moments",
      title: "Inspect your spreadsheet", subtitle: "Find missing values, duplicates, and email issues, then review a clear report.",
      chooseTitle: "Choose a file to inspect", chooseHint: "CSV and Excel XLSX files, up to 200 MB", dropTitle: "Drag and drop a file here",
      dropHint: "or choose it from your device", browse: "Choose file", ready: "Ready", sheetsTitle: "Workbook sheets",
      selectAll: "Select all", sheetsHint: "Only checked sheets will be inspected.", start: "Start inspection", privacy: "Your files stay on this device",
      uploading: "Uploading locally…", processing: "Inspecting data…", complete: "Inspection complete",
      resultsTitle: "Inspection results", resultsHint: "Summary and issue details will appear here.", download: "Download report",
      openReport: "Open in Excel", rows: "Data rows", issues: "Issues found", sheetsInspected: "Sheets inspected",
      detailsTitle: "Issue details", detailsHint: "Choose a file and start an inspection to see details.", colType: "Issue type",
      colSheet: "Sheet", colRow: "Row", colColumn: "Column", colValue: "Value", colDescription: "Description",
      emptyTable: "No results to show yet.", activityTitle: "Activity log", clearLog: "Clear log",
      activityEmpty: "Inspection status and important messages will appear here.", footer: "A local spreadsheet inspection tool",
      noIssues: "No issues were found in this file.", issuesFound: "Issues recorded in the report.", tooMany: "Showing the first {shown} of {total} issues.",
      uploadDone: "File uploaded locally.", uploadStarted: "Uploading file…", inspectStarted: "Inspection started.",
      reportReady: "Report created successfully.", cancelled: "File selection was cancelled.", unsupported: "Choose a valid CSV or XLSX file.",
      uploadError: "Could not upload the file.", inspectError: "Inspection could not be completed.", reselectFile: "Choose the file again to start a new inspection.", pickFirst: "Choose a file first.",
      selectSheet: "Select at least one worksheet.", openStarted: "Opening the report in Excel…", openDone: "Report sent to Excel.",
      downloadError: "Could not download the report.", openError: "Could not open the report. You can download it instead.",
      rowsLabel: "rows", issuesLabel: "issues", sheetLabel: "sheet", sheetsLabel: "sheets",
      issueNames: { "Missing value": "Missing value", "Duplicate row": "Duplicate row", "Duplicate email": "Duplicate email", "Invalid email": "Invalid email", "Missing header": "Missing header", "Duplicate header": "Duplicate header", "Unexpected column": "Unexpected column" },
      issueDescriptions: { "This cell is empty": "This cell is empty", "Email format is invalid": "Email format is invalid", "Header cell is empty": "Header cell is empty", "Row has more cells than the header": "Row has more cells than the header" }
    }
  };

  function t(key) { return translations[state.language][key] || key; }

  function updateThemeControl() {
    const dark = document.documentElement.dataset.theme === "dark";
    $("themeLabel").textContent = t(dark ? "themeLight" : "themeDark");
    $("themeIcon").textContent = dark ? "☀" : "◐";
    $("themeButton").setAttribute("aria-pressed", String(dark));
    $("themeButton").setAttribute("aria-label", t(dark ? "themeLight" : "themeDark"));
  }

  function setTheme(theme, persist = true) {
    const selected = theme === "dark" ? "dark" : "light";
    document.documentElement.dataset.theme = selected;
    const themeColor = document.querySelector('meta[name="theme-color"]');
    if (themeColor) themeColor.content = selected === "dark" ? "#0A1D16" : "#F2F8F5";
    updateThemeControl();
    if (persist) {
      try { localStorage.setItem("sheetproof-theme", selected); } catch (_) { /* theme still applies for this session */ }
    }
  }

  function setLanguage(language) {
    state.language = language;
    document.documentElement.lang = language;
    document.documentElement.dir = language === "ar" ? "rtl" : "ltr";
    document.querySelectorAll("[data-i18n]").forEach((node) => { node.textContent = t(node.dataset.i18n); });
    $("languageButton").textContent = language === "ar" ? "EN" : "عربي";
    $("languageButton").setAttribute("aria-label", language === "ar" ? "Switch to English" : "التبديل إلى العربية");
    updateThemeControl();
    if (state.uploaded?.sheets?.length) renderSheets(state.uploaded.sheets);
    if (state.jobId) renderIssues(state.lastIssues || [], state.issueTotal);
  }

  function log(message, kind = "info") {
    const list = $("activityList");
    list.querySelector(".activity-empty")?.remove();
    const item = document.createElement("li");
    const time = document.createElement("span");
    time.className = "activity-time";
    time.textContent = new Intl.DateTimeFormat(state.language === "ar" ? "ar" : "en", { hour: "2-digit", minute: "2-digit" }).format(new Date());
    const text = document.createElement("span");
    text.textContent = message;
    if (kind === "error") text.className = "log-error";
    item.append(time, text);
    list.prepend(item);
    while (list.children.length > 20) list.lastElementChild.remove();
  }

  function toast(message, kind = "info") {
    const node = document.createElement("div");
    node.className = `toast${["error", "success", "warning"].includes(kind) ? ` ${kind}` : ""}`;
    node.textContent = message;
    $("toastRegion").append(node);
    window.setTimeout(() => node.remove(), 3800);
  }

  async function api(path, options = {}) {
    const headers = new Headers(options.headers || {});
    headers.set("X-SheetProof-Token", token);
    const response = await fetch(path, { ...options, headers });
    const data = await response.json().catch(() => ({}));
    if (!response.ok) {
      const error = new Error(data.error || `HTTP ${response.status}`);
      error.status = response.status;
      throw error;
    }
    return data;
  }

  function formatSize(size) {
    if (size < 1024) return `${size} B`;
    if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
    return `${(size / (1024 * 1024)).toFixed(2)} MB`;
  }

  function setProgress(percent, label, indeterminate = false) {
    $("progressArea").classList.remove("hidden");
    $("progressLabel").textContent = label;
    $("progressPercent").textContent = indeterminate ? "" : `${Math.round(percent)}%`;
    $("progressFill").classList.toggle("indeterminate", indeterminate);
    if (!indeterminate) $("progressFill").style.width = `${Math.max(0, Math.min(100, percent))}%`;
  }

  function resetResults() {
    state.jobId = null;
    state.pendingJobId = null;
    state.reportName = null;
    state.issueTotal = 0;
    state.lastIssues = [];
    state.retryMode = null;
    $("retryButton").classList.add("hidden");
    $("retryButton").disabled = false;
    $("reportActions").classList.add("hidden");
    $("rowCount").textContent = "—";
    $("issueCount").textContent = "—";
    $("sheetCount").textContent = "—";
    $("tableCount").textContent = "0";
    $("issueCaption").textContent = t("detailsHint");
    $("issuesBody").replaceChildren(emptyRow());
    $("tableFooter").classList.add("hidden");
  }

  function emptyRow(text = t("emptyTable")) {
    const row = document.createElement("tr");
    row.className = "empty-row";
    const cell = document.createElement("td");
    cell.colSpan = 6;
    cell.textContent = text;
    row.append(cell);
    return row;
  }

  function issueDescription(issue) {
    const translated = t("issueDescriptions")[issue.description];
    if (translated) return translated;
    if (state.language === "ar") {
      const duplicate = issue.description.match(/Duplicate of row (\d+)/);
      if (duplicate) return `مكرر من الصف ${duplicate[1]}`;
      const header = issue.description.match(/Same header as column (\d+)/);
      if (header) return `نفس عنوان العمود ${header[1]}`;
    }
    return issue.description;
  }

  function renderSheets(sheets, selectedSheets = null) {
    const panel = $("sheetsPanel");
    const list = $("sheetList");
    list.replaceChildren();
    if (!sheets?.length) { panel.classList.add("hidden"); return; }
    panel.classList.remove("hidden");
    sheets.forEach((name, index) => {
      const label = document.createElement("label");
      label.className = "sheet-option";
      const input = document.createElement("input");
      input.type = "checkbox";
      input.value = name;
      input.checked = selectedSheets === null || selectedSheets.includes(name);
      input.id = `sheet-${index}`;
      const text = document.createElement("span");
      text.textContent = name;
      label.append(input, text);
      list.append(label);
    });
  }

  function renderIssues(issues, total = issues.length) {
    state.lastIssues = issues;
    const body = $("issuesBody");
    body.replaceChildren();
    if (!issues.length) {
      body.append(emptyRow(t("noIssues")));
      $("tableFooter").classList.add("hidden");
      return;
    }
    const shown = issues.slice(0, 5000);
    shown.forEach((issue) => {
      const row = document.createElement("tr");
      const values = [t("issueNames")[issue.type] || issue.type, issue.sheet, issue.row, issue.column, issue.value, issueDescription(issue)];
      values.forEach((value, index) => {
        const cell = document.createElement("td");
        if (index === 0) {
          const badge = document.createElement("span");
          badge.className = `issue-badge${issue.type === "Invalid email" ? " error" : issue.type.includes("Duplicate") ? " info" : ""}`;
          badge.textContent = String(value ?? "");
          cell.append(badge);
        } else cell.textContent = String(value ?? "");
        row.append(cell);
      });
      body.append(row);
    });
    const footer = $("tableFooter");
    footer.classList.toggle("hidden", total <= shown.length);
    footer.textContent = t("tooMany").replace("{shown}", shown.length).replace("{total}", total);
  }

  function discardUpload(uploadId) {
    const headers = new Headers({ "X-SheetProof-Token": token });
    return fetch(`/api/uploads/${encodeURIComponent(uploadId)}`, { method: "DELETE", headers }).catch(() => {});
  }

  function setOperationActive(active) {
    state.operationActive = active;
    $("inspectButton").disabled = active || !state.uploaded;
    $("retryButton").disabled = active;
  }

  function hideRetry() {
    state.retryMode = null;
    $("retryButton").classList.add("hidden");
    $("retryButton").disabled = false;
    $("retryButton").removeAttribute("title");
  }

  function showRetry(mode, message) {
    if (!state.selectedFile) return;
    state.retryMode = mode;
    $("retryButton").classList.remove("hidden");
    $("retryButton").disabled = false;
    $("retryButton").setAttribute("title", message || t("retryNeeded"));
    $("fileReady").textContent = t("retryNeeded");
    $("inspectButton").disabled = true;
    const detail = message || t("inspectError");
    toast(detail, "error");
    log(detail, "error");
  }

  function setFile(file) {
    if (!file) { log(t("cancelled")); return; }
    if (state.operationActive || state.pendingJobId || state.retryMode === "submit") {
      toast(t("operationBusy"), "warning");
      return;
    }
    const suffix = file.name.split(".").pop().toLowerCase();
    if (!["csv", "xlsx"].includes(suffix)) { toast(t("unsupported"), "error"); log(t("unsupported"), "error"); return; }
    if (state.uploaded) discardUpload(state.uploaded.id);
    state.selectedFile = file;
    state.selectedSheets = null;
    state.uploaded = null;
    resetResults();
    $("fileCard").classList.remove("hidden");
    $("fileName").textContent = file.name;
    $("fileSize").textContent = formatSize(file.size);
    $("fileIcon").textContent = suffix.toUpperCase();
    $("fileIcon").classList.toggle("xlsx", suffix === "xlsx");
    uploadSelectedFile();
  }

  function uploadSelectedFile({ autoInspect = false } = {}) {
    const file = state.selectedFile;
    if (!file || state.operationActive) return;
    const sequence = ++state.uploadSequence;
    const savedSheets = state.selectedSheets ? [...state.selectedSheets] : null;
    if (state.uploaded) discardUpload(state.uploaded.id);
    state.uploaded = null;
    state.uploading = true;
    hideRetry();
    setOperationActive(true);
    $("fileReady").textContent = t("uploading");
    $("sheetsPanel").classList.add("hidden");
    setProgress(0, t("uploading"));
    log(`${t("uploadStarted")} ${file.name}`);

    const request = new XMLHttpRequest();
    let settled = false;
    const failUpload = (message) => {
      if (settled || state.shuttingDown || sequence !== state.uploadSequence) return;
      settled = true;
      state.uploading = false;
      setOperationActive(false);
      $("progressArea").classList.add("hidden");
      showRetry("upload", message || t("uploadError"));
    };
    request.open("POST", "/api/upload", true);
    request.setRequestHeader("X-SheetProof-Token", token);
    request.setRequestHeader("X-File-Name", encodeURIComponent(file.name));
    request.upload.addEventListener("progress", (event) => {
      if (event.lengthComputable) setProgress(event.loaded / event.total * 100, t("uploading"));
    });
    request.addEventListener("load", () => {
      if (settled || state.shuttingDown) return;
      settled = true;
      let response = {};
      try { response = JSON.parse(request.responseText); } catch (_) { /* handled below */ }
      if (sequence !== state.uploadSequence) {
        if (request.status >= 200 && request.status < 300 && response.id) discardUpload(response.id);
        return;
      }
      state.uploading = false;
      if (request.status < 200 || request.status >= 300 || !response.id) {
        setOperationActive(false);
        $("progressArea").classList.add("hidden");
        showRetry("upload", response.error || t("uploadError"));
        return;
      }
      state.uploaded = response;
      $("fileReady").textContent = t("ready");
      $("progressArea").classList.add("hidden");
      renderSheets(response.sheets, savedSheets);
      log(`${t("uploadDone")} ${response.name}`);
      setOperationActive(false);
      if (autoInspect) startInspection();
    });
    request.addEventListener("error", () => failUpload(t("uploadError")));
    request.addEventListener("timeout", () => failUpload(t("uploadError")));
    request.addEventListener("abort", () => failUpload(t("uploadError")));
    request.timeout = 120000;
    request.send(file);
  }

  async function pollJob(jobId) {
    while (!state.shuttingDown) {
      let job;
      try {
        job = await api(`/api/jobs/${encodeURIComponent(jobId)}`);
      } catch (error) {
        if (state.shuttingDown) return;
        $("progressArea").classList.add("hidden");
        setOperationActive(false);
        if (error.status === 404) {
          state.pendingJobId = null;
          state.uploaded = null;
          showRetry("uploadAndInspect", error.message || t("inspectError"));
        } else {
          state.pendingJobId = jobId;
          showRetry("resume", error.message || t("inspectError"));
        }
        return;
      }
      if (job.status === "processing") {
        setProgress(0, t("processing"), true);
        await new Promise((resolve) => window.setTimeout(resolve, 650));
        continue;
      }

      $("progressArea").classList.add("hidden");
      state.pendingJobId = null;
      setOperationActive(false);
      if (job.status === "error") {
        state.uploaded = null;
        showRetry("uploadAndInspect", job.error || t("inspectError"));
        return;
      }

      state.reportName = job.report_name;
      state.jobId = jobId;
      state.issueTotal = Number(job.total_issues) || 0;
      $("rowCount").textContent = Number(job.total_rows).toLocaleString(state.language);
      $("issueCount").textContent = Number(job.total_issues).toLocaleString(state.language);
      $("sheetCount").textContent = Number(job.sheets.length).toLocaleString(state.language);
      $("tableCount").textContent = Number(job.total_issues).toLocaleString(state.language);
      $("issueCaption").textContent = job.total_issues ? t("issuesFound") : t("noIssues");
      $("reportActions").classList.remove("hidden");
      renderIssues(job.issues || [], state.issueTotal);
      state.uploaded = null;
      state.selectedFile = null;
      state.selectedSheets = null;
      hideRetry();
      $("inspectButton").disabled = true;
      log(`${t("complete")}: ${job.source} ?? ${job.total_rows} ${t("rowsLabel")} ?? ${job.total_issues} ${t("issuesLabel")}`);
      log(t("reportReady"));
      return;
    }
  }

  async function startInspection() {
    if (state.operationActive) return;
    if (!state.uploaded) { toast(t("pickFirst"), "error"); return; }
    const selected = Array.from(document.querySelectorAll("#sheetList input:checked")).map((input) => input.value);
    if (state.uploaded.sheets.length && !selected.length) { toast(t("selectSheet"), "error"); return; }
    state.selectedSheets = selected;
    setOperationActive(true);
    hideRetry();
    setProgress(0, t("processing"), true);
    log(`${t("inspectStarted")} ${state.uploaded.name}`);
    try {
      const accepted = await api("/api/inspect", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ upload_id: state.uploaded.id, sheets: state.uploaded.sheets.length ? selected : null })
      });
      state.pendingJobId = accepted.job_id;
      await pollJob(accepted.job_id);
    } catch (error) {
      if (state.shuttingDown) return;
      $("progressArea").classList.add("hidden");
      setOperationActive(false);
      if (error.status === 400) {
        if (state.uploaded) discardUpload(state.uploaded.id);
        state.uploaded = null;
        showRetry("uploadAndInspect", error.message || t("inspectError"));
      } else {
        showRetry("submit", error.message || t("inspectError"));
      }
    }
  }

  function retryOperation() {
    if (state.operationActive || !state.retryMode || !state.selectedFile) return;
    const mode = state.retryMode;
    hideRetry();
    $("fileReady").textContent = t("retrying");
    if (mode === "resume" && state.pendingJobId) {
      setOperationActive(true);
      setProgress(0, t("processing"), true);
      pollJob(state.pendingJobId);
      return;
    }
    if (mode === "submit" && state.uploaded) {
      startInspection();
      return;
    }
    uploadSelectedFile({ autoInspect: true });
  }

  async function downloadReport() {
    if (!state.jobId) return;
    try {
      const response = await fetch(`/api/reports/${encodeURIComponent(state.jobId)}`, { headers: { "X-SheetProof-Token": token } });
      if (!response.ok) { const data = await response.json().catch(() => ({})); throw new Error(data.error || t("downloadError")); }
      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url; anchor.download = state.reportName || "SheetProof_Report.xlsx";
      document.body.append(anchor); anchor.click(); anchor.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
      log(`${t("download")} · ${state.reportName}`);
    } catch (error) { if (state.shuttingDown) return; toast(error.message || t("downloadError"), "error"); log(error.message || t("downloadError"), "error"); }
  }

  async function openReport() {
    if (!state.jobId) return;
    log(t("openStarted"));
    try {
      await api("/api/open-report", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ job_id: state.jobId }) });
      toast(t("openDone"), "success"); log(t("openDone"));
    } catch (error) { if (state.shuttingDown) return; toast(error.message || t("openError"), "error"); log(error.message || t("openError"), "error"); }
  }

  async function closeApplication() {
    if (!window.confirm(t("exitConfirm"))) return;
    state.shuttingDown = true;
    $("exitButton").disabled = true;
    try {
      const result = await api("/api/shutdown", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" });
      if (!result.ok || result.status !== "closing") throw new Error(t("inspectError"));
      toast(t("closing"), "success");
    } catch (error) {
      state.shuttingDown = false;
      $("exitButton").disabled = false;
      toast(error.message || t("inspectError"), "error");
    }
  }
  $("languageButton").addEventListener("click", () => setLanguage(state.language === "ar" ? "en" : "ar"));
  $("themeButton").addEventListener("click", () => setTheme(document.documentElement.dataset.theme === "dark" ? "light" : "dark"));
  
  $("retryButton").addEventListener("click", retryOperation);
  $("browseButton").addEventListener("click", () => $("fileInput").click());
  $("fileInput").addEventListener("change", (event) => { setFile(event.target.files?.[0]); event.target.value = ""; });
  $("removeFileButton").addEventListener("click", () => {
    if (state.operationActive || state.pendingJobId || state.retryMode === "submit") {
      toast(t("operationBusy"), "warning");
      return;
    }
    state.uploadSequence += 1;
    if (state.uploaded) discardUpload(state.uploaded.id);
    state.uploaded = null; state.selectedFile = null; state.selectedSheets = null;
    state.uploading = false; resetResults();
    $("fileCard").classList.add("hidden"); $("sheetsPanel").classList.add("hidden");
    $("progressArea").classList.add("hidden"); $("inspectButton").disabled = true;
    log(t("cancelled"));
  });
  $("inspectButton").addEventListener("click", startInspection);
  $("downloadButton").addEventListener("click", downloadReport);
  
  $("clearLogButton").addEventListener("click", () => {
    $("activityList").replaceChildren();
    const empty = document.createElement("li"); empty.className = "activity-empty"; empty.dataset.i18n = "activityEmpty"; empty.textContent = t("activityEmpty"); $("activityList").append(empty);
  });
  $("selectAllSheets").addEventListener("click", () => document.querySelectorAll("#sheetList input").forEach((input) => { input.checked = true; }));

  const dropZone = $("dropZone");
  dropZone.addEventListener("click", (event) => { if (!event.target.closest("button")) $("fileInput").click(); });
  dropZone.addEventListener("keydown", (event) => { if (event.key === "Enter" || event.key === " ") { event.preventDefault(); $("fileInput").click(); } });
  ["dragenter", "dragover"].forEach((type) => dropZone.addEventListener(type, (event) => { event.preventDefault(); dropZone.classList.add("dragging"); }));
  ["dragleave", "drop"].forEach((type) => dropZone.addEventListener(type, (event) => { event.preventDefault(); dropZone.classList.remove("dragging"); }));
  dropZone.addEventListener("drop", (event) => setFile(event.dataTransfer?.files?.[0]));

  let preferredTheme = "light";
  try {
    const storedTheme = localStorage.getItem("sheetproof-theme");
    if (storedTheme === "dark" || storedTheme === "light") preferredTheme = storedTheme;
  } catch (_) { /* use the light theme when storage is unavailable */ }
  setTheme(preferredTheme, false);
  log(t("readyLog"));
})();
