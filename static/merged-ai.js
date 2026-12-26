"use strict";

const RULES = window.MESSAGE_ORGANIZER_CLASSIFICATION_RULES;
const AI_PROCESSING = window.MergedAiProcessing;
const AI_FIELDS = [
  { key: "category", title: "AI留言分类", aliases: ["AI留言分类", "AI分类", "AI类别", "AIcategory"] },
  { key: "country", title: "AI标准国家", aliases: ["AI标准国家", "AI国家", "AIstandardcountry", "AIcountry"] },
  { key: "review", title: "AI是否需复核", aliases: ["AI是否需复核", "AI需复核", "AIreviewrequired", "AIreview"] },
  { key: "basis", title: "AI判断依据", aliases: ["AI判断依据", "AI依据", "AI判断理由", "AIrationale", "AIbasis"] },
];
const AI_STATUS_FIELD = "AI处理状态";
const AI_ERROR_FIELD = "AI处理错误";
const state = {
  files: [],
  records: [],
  busy: false,
  loading: false,
  controller: null,
  pendingSources: null,
  lastMessage: "",
  selectedFieldKeys: new Set(),
};
const $ = (selector) => document.querySelector(selector);
let excelJsLoadPromise = null;

function ensureExcelJs() {
  if (window.ExcelJS) return Promise.resolve();
  if (excelJsLoadPromise) return excelJsLoadPromise;

  excelJsLoadPromise = new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = "/static/vendor/exceljs.min.js";
    script.onload = () => resolve();
    script.onerror = () => {
      excelJsLoadPromise = null;
      script.remove();
      reject(new Error("无法加载 Excel 处理组件，请刷新页面后重试。"));
    };
    document.head.append(script);
  });
  return excelJsLoadPromise;
}

$("#aiRules").value = RULES.defaultRules;
window.addEventListener("merged-filter-ready", (event) => {
  void loadFiles(event.detail);
});
window.addEventListener("merged-filter-cleared", () => {
  $("#aiPanel").hidden = true;
  $("#aiResultsBody").replaceChildren();
  void loadFiles([]);
});
$("#aiRunButton").addEventListener("click", () => {
  void runClassification();
});
$("#aiStopButton").addEventListener("click", stopClassification);
$("#aiRetryButton").addEventListener("click", () => {
  void runClassification({ retryFailedOnly: true });
});
$("#aiExportButton").addEventListener("click", () => {
  void exportFiles();
});
$("#aiExportSummaryButton").addEventListener("click", () => {
  void exportSummary();
});
$("#aiResultsBody").addEventListener("change", editResult);
$("#aiFieldSelection").addEventListener("change", () => {
  state.selectedFieldKeys = getSelectedFieldKeys();
  const fieldCount = getAvailableFields().length;
  $("#aiSelectedFieldsCount").textContent = "已选择 " + state.selectedFieldKeys.size + " / " + fieldCount + " 个字段";
  updateRequestPreview();
  renderControls();
});
$("#aiSelectAllFieldsButton").addEventListener("click", () => {
  setSelectedFields(getAvailableFieldKeys());
});
$("#aiSelectRecommendedFieldsButton").addEventListener("click", () => {
  const recommended = getRecommendedFieldKeys();
  setSelectedFields(recommended);
  if (!recommended.length) {
    state.lastMessage = "未识别常见分类字段，请手动选择要发送的来源字段。";
    renderSummary();
  }
});
$("#aiClearFieldsButton").addEventListener("click", () => {
  setSelectedFields([]);
});
$("#aiTestButton").addEventListener("click", () => {
  void testSingleRecord();
});

function normalizeHeader(value) {
  return String(value ?? "").trim().toLowerCase().replace(/[\s_\-]/g, "");
}

function getAvailableFields() {
  const fields = new Map();
  for (const record of state.records) {
    for (const field of record.sourceFields) {
      if (!fields.has(field.fieldKey)) {
        fields.set(field.fieldKey, {
          key: field.fieldKey,
          label: field.selectionLabel,
          header: field.header,
        });
      }
    }
  }
  return [...fields.values()];
}

function getAvailableFieldKeys() {
  return getAvailableFields().map((field) => field.key);
}

function getRecommendedFieldKeys() {
  const pattern = /内容|需求|咨询|问题|主题|描述|备注|产品|行业|公司|企业|市场|国家|地区|来源|渠道|subject|message|content|inquiry|enquiry|request|requirement|description|comment|product|industry|company|market|country|region|channel|source/i;
  return getAvailableFields()
    .filter((field) => {
      const isMessageField = /留言/.test(field.header) && !/(时间|日期|姓名|联系人)/.test(field.header);
      return isMessageField || pattern.test(field.header);
    })
    .map((field) => field.key);
}

function initializeFieldSelection() {
  const recommended = getRecommendedFieldKeys();
  state.selectedFieldKeys = new Set(recommended);
  return recommended.length || !state.records.length
    ? ""
    : "未识别常见分类字段，请手动选择要发送的来源字段。";
}

function getSelectedFieldKeys() {
  return new Set([...$("#aiFieldSelection").querySelectorAll("input[type=checkbox]:checked")]
    .map((input) => input.dataset.fieldKey));
}

function setSelectedFields(fieldKeys) {
  state.selectedFieldKeys = new Set(fieldKeys);
  renderFieldSelection();
  renderControls();
}

function renderFieldSelection() {
  const container = $("#aiFieldSelection");
  const fields = getAvailableFields();
  container.replaceChildren();
  if (!fields.length) {
    const empty = document.createElement("p");
    empty.className = "ai-field-empty";
    empty.textContent = "筛选结果没有可发送的来源字段。";
    container.append(empty);
  } else {
    for (const field of fields) {
      const label = document.createElement("label");
      label.className = "ai-field-option";
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.dataset.fieldKey = field.key;
      checkbox.checked = state.selectedFieldKeys.has(field.key);
      const text = document.createElement("span");
      text.textContent = field.label;
      label.append(checkbox, text);
      container.append(label);
    }
  }
  $("#aiSelectedFieldsCount").textContent = `已选择 ${state.selectedFieldKeys.size} / ${fields.length} 个字段`;
  updateRequestPreview();
}

function updateRequestPreview() {
  const preview = $("#aiRequestPreview");
  const record = state.records.find((item) =>
    item.sourceFields.some((field) => state.selectedFieldKeys.has(field.fieldKey)));
  if (!record || !state.selectedFieldKeys.size) {
    preview.textContent = "请选择要发送的来源字段。";
    return;
  }
  preview.textContent = JSON.stringify(AI_PROCESSING.buildRequestRecord(record, state.selectedFieldKeys), null, 2);
}

function isAiHeader(value, field) {
  const normalized = normalizeHeader(value);
  return field.aliases.some((alias) => normalizeHeader(alias) === normalized);
}

function cellText(cell) {
  const value = cell?.value;
  if (value === null || value === undefined) return "";
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.toISOString().slice(0, 19).replace("T", " ");
  }
  if (typeof value === "object" && value.text !== undefined) return String(value.text);
  if (typeof value === "object" && value.result !== undefined) return String(value.result);
  if (typeof value === "object" && (value.formula !== undefined || value.sharedFormula !== undefined)) return "";
  return String(value);
}

function exportCellValue(cell) {
  const value = cell?.value;
  if (value instanceof Date || value === null || value === undefined || typeof value !== "object") {
    return value;
  }
  return value.result ?? cellText(cell);
}

async function loadFiles(sources) {
  if (state.busy || state.loading) {
    state.pendingSources = sources;
    state.controller?.abort();
    state.lastMessage = state.busy ? "正在停止当前整理任务，然后载入新的筛选结果。" : "正在完成当前文件读取。";
    renderSummary();
    return;
  }

  state.loading = true;
  state.files = [];
  state.records = [];
  state.selectedFieldKeys = new Set();
  state.lastMessage = "正在读取筛选结果…";
  $("#aiPanel").hidden = !sources.length;
  $("#aiResultsBody").replaceChildren();
  renderControls();
  renderSummary();

  try {
    if (sources.length) await ensureExcelJs();
    for (const source of sources) {
      const workbook = new window.ExcelJS.Workbook();
      await workbook.xlsx.load(await source.blob.arrayBuffer());
      const fileIndex = state.files.push({ ...source, workbook }) - 1;
      workbook.worksheets.forEach((worksheet, sheetIndex) => {
        const headerRow = worksheet.getRow(1);
        const columnCount = Math.max(worksheet.columnCount, headerRow.cellCount, 1);
        const headers = Array.from({ length: columnCount }, (_, index) =>
          cellText(headerRow.getCell(index + 1)).trim());
        const sourceRowHeader = source.source_row_headers?.[worksheet.name];
        const metadataColumnIndex = sourceRowHeader
          ? headers.findIndex((header) => header === sourceRowHeader)
          : -1;
        const headerOccurrences = new Map();
        const fieldDefinitions = headers.map((header, index) => {
          const normalized = normalizeHeader(header);
          const occurrence = (headerOccurrences.get(normalized) || 0) + 1;
          headerOccurrences.set(normalized, occurrence);
          const fieldKey = normalized ? `header:${normalized}:${occurrence}` : `column:${index + 1}`;
          const label = header || `未命名列 ${index + 1}`;
          return { header, columnIndex: index + 1, fieldKey, selectionLabel: occurrence > 1 ? `${label}（重复 ${occurrence}）` : label };
        });

        for (let rowNumber = 2; rowNumber <= worksheet.rowCount; rowNumber += 1) {
          const row = worksheet.getRow(rowNumber);
          if (row.values.slice(1).every((value) => cellText({ value }).trim() === "")) continue;
          const sourceFields = fieldDefinitions
            .map((definition, index) => {
              const cell = row.getCell(index + 1);
              return {
                ...definition,
                value: cellText(cell),
                rawValue: exportCellValue(cell),
                numFmt: cell.numFmt,
              };
            })
            .filter((field, index) => index !== metadataColumnIndex
              && !AI_FIELDS.some((spec) => isAiHeader(field.header, spec)));
          const storedSourceRow = metadataColumnIndex >= 0
            ? Number(cellText(row.getCell(metadataColumnIndex + 1)))
            : NaN;
          state.records.push({
            fileIndex,
            sheetIndex,
            sheetName: worksheet.name,
            rowNumber,
            outputRowNumber: rowNumber,
            sourceRowNumber: Number.isInteger(storedSourceRow) && storedSourceRow > 0 ? storedSourceRow : rowNumber,
            sourceFields,
            result: null,
            status: "pending",
            error: "",
            compatibilityFallback: false,
          });
        }
      });
    }
    state.lastMessage = initializeFieldSelection();
    renderFieldSelection();
    renderResults();
  } catch (error) {
    state.files = [];
    state.records = [];
    state.selectedFieldKeys = new Set();
    $("#aiResultsBody").replaceChildren();
    state.lastMessage = `读取筛选结果失败：${error.message}`;
  } finally {
    state.loading = false;
    renderControls();
    renderSummary();
    const pendingSources = state.pendingSources;
    state.pendingSources = null;
    if (pendingSources) {
      void loadFiles(pendingSources);
    }
  }
}

async function runClassification(options = {}) {
  if (state.busy || state.loading || !state.records.length) return;
  const settings = readSettings();
  const settingsError = validateSettings(settings);
  if (settingsError) {
    state.lastMessage = settingsError;
    renderSummary();
    return;
  }
  const selectedFieldKeys = new Set(state.selectedFieldKeys);
  if (!selectedFieldKeys.size) {
    state.lastMessage = "请至少选择一个发送给模型的来源字段。";
    renderSummary();
    return;
  }

  const allComplete = state.records.length > 0
    && state.records.every((record) => record.status === "completed");
  let targets;
  if (options.retryFailedOnly) {
    targets = state.records.filter((record) => record.status === "failed");
  } else if (allComplete) {
    targets = state.records;
    for (const record of targets) {
      record.status = "pending";
      record.result = null;
      record.error = "";
    }
  } else {
    targets = state.records.filter((record) =>
      record.status === "pending" || record.status === "stopped" || record.status === "needs_review");
  }
  if (!targets.length) {
    state.lastMessage = options.retryFailedOnly ? "当前没有失败记录需要重试。" : "当前没有待处理记录。";
    renderSummary();
    return;
  }

  state.busy = true;
  state.controller = new AbortController();
  state.lastMessage = "";
  renderControls();
  renderSummary();

  try {
    await AI_PROCESSING.processRecords(targets, {
      concurrency: AI_PROCESSING.DEFAULT_CONCURRENCY,
      signal: state.controller.signal,
      classify: async (record, signal) => {
        record.compatibilityFallback = false;
        const payload = await requestResult(record, settings, signal, selectedFieldKeys);
        return parseClassificationPayload(payload);
      },
      shouldStopOnError: (error) => Number.isInteger(error?.status) && error.status >= 400,
      onFatalError: (error) => {
        state.lastMessage = `模型接口返回 HTTP ${error.status}，后续请求已暂停。修正接口配置后继续处理。`;
        state.controller?.abort();
      },
      onChange: (record) => {
        updateRecordRow(record);
        renderSummary();
      },
    });
  } catch (error) {
    state.lastMessage = `整理任务未能启动：${error.message}`;
  } finally {
    state.busy = false;
    state.controller = null;
    const pendingSources = state.pendingSources;
    state.pendingSources = null;
    if (pendingSources) {
      state.lastMessage = "";
      renderControls();
      renderSummary();
      void loadFiles(pendingSources);
      return;
    }
    if (!state.lastMessage) {
      const failed = state.records.filter((record) => record.status === "failed").length;
      const stopped = state.records.filter((record) => record.status === "stopped").length;
      state.lastMessage = stopped
        ? `任务已停止，${stopped} 条记录待继续处理。`
        : failed
          ? `${failed} 条记录失败，可单独重试。`
          : state.records.some((record) => record.compatibilityFallback)
            ? "本轮处理完成，部分记录使用了 JSON 兼容模式。"
            : "本轮处理完成。";
    }
    renderControls();
    renderSummary();
  }
}

function stopClassification() {
  if (!state.busy) return;
  state.lastMessage = "正在停止当前请求…";
  state.controller?.abort();
  renderSummary();
}

function readSettings() {
  return {
    apiBase: $("#aiApiBase").value.trim().replace(/\/+$/, ""),
    apiKey: $("#aiKey").value.trim(),
    model: $("#aiModel").value.trim(),
    rules: $("#aiRules").value,
  };
}

function validateSettings(settings) {
  if (!settings.apiBase || !settings.apiKey || !settings.model) {
    return "调用模型前请填写 API 地址、模型 ID 和 API Key。";
  }
  let endpoint;
  try {
    endpoint = new URL(settings.apiBase);
  } catch {
    return "模型接口地址格式无效，请填写完整的 HTTP 或 HTTPS 地址。";
  }
  if (!["http:", "https:"].includes(endpoint.protocol)) {
    return "模型接口地址必须使用 HTTP 或 HTTPS。";
  }
  return "";
}

async function requestResult(
  record,
  settings,
  signal,
  selectedFieldKeys = state.selectedFieldKeys,
  trackCompatibilityFallback = true,
  onCompatibilityFallback = () => {},
) {
  const url = settings.apiBase.endsWith("/chat/completions")
    ? settings.apiBase
    : `${settings.apiBase}/chat/completions`;
  const body = {
    model: settings.model,
    temperature: 0,
    response_format: { type: "json_object" },
    messages: [
      { role: "system", content: `${settings.rules}\n只返回四个 AI 字段的 JSON 对象。` },
      {
        role: "user",
        content: JSON.stringify(AI_PROCESSING.buildRequestRecord(record, selectedFieldKeys)),
      },
    ],
  };
  const requestOptions = {
    url,
    apiKey: settings.apiKey,
    signal,
    onRetry: ({ nextAttempt, maxAttempts, delayMs, status }) => {
      const seconds = Math.ceil(delayMs / 1000);
      state.lastMessage = status
        ? `模型接口返回 HTTP ${status}，${seconds} 秒后进行第 ${nextAttempt}/${maxAttempts} 次请求…`
        : `模型请求暂时失败，${seconds} 秒后进行第 ${nextAttempt}/${maxAttempts} 次请求…`;
      renderSummary();
    },
  };
  const response = await AI_PROCESSING.requestJsonWithCompatibilityFallback({ ...requestOptions, body });
  if (response.usedJsonFallback) {
    if (trackCompatibilityFallback) record.compatibilityFallback = true;
    onCompatibilityFallback();
    state.lastMessage = "该接口不支持 JSON 模式，已移除该参数并成功重试。";
    renderSummary();
  }
  return response.payload;
}

function parseClassificationPayload(payload) {
  const content = payload?.choices?.[0]?.message?.content;
  const parsed = typeof content === "string"
    ? JSON.parse(content.replace(/^```json\s*|\s*```$/g, ""))
    : content;
  return validateResult(parsed);
}

async function testSingleRecord() {
  if (state.busy || state.loading || !state.records.length) return;
  const settings = readSettings();
  const settingsError = validateSettings(settings);
  if (settingsError) {
    state.lastMessage = settingsError;
    renderSummary();
    return;
  }
  if (!state.selectedFieldKeys.size) {
    state.lastMessage = "请至少选择一个发送给模型的来源字段。";
    renderSummary();
    return;
  }
  const record = state.records.find((item) =>
    item.sourceFields.some((field) => state.selectedFieldKeys.has(field.fieldKey)));
  if (!record) {
    state.lastMessage = "所选字段在命中记录中没有可发送的值。";
    renderSummary();
    return;
  }

  state.busy = true;
  state.controller = new AbortController();
  state.lastMessage = "正在用一条命中记录测试接口…";
  renderControls();
  renderSummary();
  let usedJsonFallback = false;
  try {
    const payload = await requestResult(
      record,
      settings,
      state.controller.signal,
      state.selectedFieldKeys,
      false,
      () => { usedJsonFallback = true; },
    );
    const result = parseClassificationPayload(payload);
    state.lastMessage = "试请求成功，返回分类“" + (result.category || "待复核")
      + "”，国家“" + result.country + "”" + (usedJsonFallback ? "。接口不支持 JSON 模式，已自动降级。" : "。");
  } catch (error) {
    state.lastMessage = error?.name === "AbortError"
      ? "试请求已停止。"
      : `试请求失败：${error.message}`;
  } finally {
    state.busy = false;
    state.controller = null;
    const pendingSources = state.pendingSources;
    state.pendingSources = null;
    renderControls();
    renderSummary();
    if (pendingSources) void loadFiles(pendingSources);
  }
}

function validateResult(value) {
  const result = {
    category: String(value?.["AI留言分类"] ?? value?.category ?? "").trim(),
    country: String(value?.["AI标准国家"] ?? value?.country ?? "").trim(),
    review: String(value?.["AI是否需复核"] ?? value?.review ?? "").trim(),
    basis: String(value?.["AI判断依据"] ?? value?.basis ?? "").trim(),
  };
  if (result.category && !RULES.categories.includes(result.category)) {
    throw new Error("模型返回了不在规则中的分类。");
  }
  if (!result.country || !["是", "否"].includes(result.review) || !result.basis) {
    throw new Error("模型返回字段不完整或取值无效。");
  }
  if (!result.category && result.review !== "是") result.review = "是";
  return result;
}

function renderResults() {
  $("#aiResultsBody").replaceChildren(...state.records.map((record, index) => {
    record.index = index;
    const row = document.createElement("tr");
    row.dataset.index = String(index);
    const source = document.createElement("td");
    source.textContent = `${record.sheetName} · 第 ${record.sourceRowNumber} 行`;
    row.append(source);
    const result = record.result || { category: "", country: "", review: "是", basis: "" };
    row.append(
      makeSelect("category", RULES.categories, result.category),
      makeInput("country", result.country),
      makeSelect("review", ["是", "否"], result.review),
      makeInput("basis", result.basis, true),
    );
    row.append(renderOutcomeCell(record));
    return row;
  }));
  renderControls();
  renderSummary();
}

function updateRecordRow(record) {
  const row = $("#aiResultsBody").children[record.index];
  if (!row) return;
  const result = record.result || { category: "", country: "", review: "是", basis: "" };
  for (const control of row.querySelectorAll("[data-field]")) {
    control.value = result[control.dataset.field] || "";
  }
  updateOutcomeCell(row.children[5], record);
  updateControls();
}

function renderOutcomeCell(record) {
  const cell = document.createElement("td");
  cell.className = "ai-record-outcome";
  updateOutcomeCell(cell, record);
  return cell;
}

function updateOutcomeCell(cell, record) {
  cell.replaceChildren();
  const status = document.createElement("span");
  status.className = "ai-record-status";
  status.dataset.status = record.status;
  status.textContent = statusLabel(record);
  cell.append(status);
  if (record.error) {
    const error = document.createElement("p");
    error.className = "ai-record-error";
    error.textContent = record.error;
    error.title = record.error;
    cell.append(error);
  }
}

function statusLabel(record) {
  const label = ({
    pending: "未处理",
    processing: "处理中",
    completed: "已整理",
    failed: "失败",
    stopped: "已停止",
    needs_review: "待完善",
  })[record.status] || "未处理";
  return record.compatibilityFallback && ["completed", "failed"].includes(record.status)
    ? label + "（JSON兼容模式）"
    : label;
}

function makeSelect(key, choices, selected) {
  const cell = document.createElement("td");
  const select = document.createElement("select");
  select.dataset.field = key;
  for (const value of ["", ...choices]) {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value || "选择";
    select.append(option);
  }
  select.value = selected;
  cell.append(select);
  return cell;
}

function makeInput(key, value, multiline = false) {
  const cell = document.createElement("td");
  const input = document.createElement(multiline ? "textarea" : "input");
  input.dataset.field = key;
  input.value = value || "";
  cell.append(input);
  return cell;
}

function editResult(event) {
  const control = event.target.closest("[data-field]");
  if (!control || state.busy) return;
  const row = control.closest("tr");
  const record = state.records[Number(row.dataset.index)];
  record.result ||= { category: "", country: "未知", review: "是", basis: "" };
  record.result[control.dataset.field] = control.value;
  record.error = "";
  try {
    record.result = validateResult(record.result);
    record.status = "completed";
  } catch {
    record.status = "needs_review";
  }
  updateRecordRow(record);
  renderSummary();
}

function renderControls() {
  const busy = state.busy || state.loading;
  for (const control of document.querySelectorAll(".ai-settings input, #aiRules")) {
    control.disabled = busy;
  }
  for (const control of document.querySelectorAll("#aiFieldSelection input, .ai-field-actions button")) {
    control.disabled = busy;
  }
  updateControls();
}

function updateControls() {
  const busy = state.busy || state.loading;
  const hasPending = state.records.some((record) =>
    record.status === "pending" || record.status === "stopped" || record.status === "needs_review");
  const allComplete = state.records.length > 0
    && state.records.every((record) => record.status === "completed");
  const hasCompleted = state.records.some((record) => record.status === "completed");
  const hasStopped = state.records.some((record) => record.status === "stopped");
  const hasFailed = state.records.some((record) => record.status === "failed");
  const hasSelectedFields = state.selectedFieldKeys.size > 0;
  $("#aiRunButton").disabled = busy || !state.records.length || !hasSelectedFields || (!hasPending && !allComplete);
  $("#aiRunButton").textContent = allComplete
    ? "重新整理全部记录"
    : hasCompleted || hasStopped || state.records.some((record) => record.status === "needs_review")
      ? "继续整理未完成记录"
      : "开始整理命中记录";
  $("#aiStopButton").disabled = !state.busy;
  $("#aiTestButton").disabled = busy || !state.records.length || !hasSelectedFields;
  $("#aiRetryButton").disabled = busy || !hasFailed;
  $("#aiExportButton").disabled = busy || !hasCompleted;
  $("#aiExportSummaryButton").disabled = busy || !hasCompleted;
}

function renderSummary() {
  const counts = { completed: 0, failed: 0, processing: 0, pending: 0, stopped: 0, needs_review: 0 };
  for (const record of state.records) {
    counts[record.status] = (counts[record.status] || 0) + 1;
  }
  $("#aiDescription").textContent = `${state.records.length} 条命中记录 · 已整理 ${counts.completed} · 处理中 ${counts.processing} · 失败 ${counts.failed} · 待完善 ${counts.needs_review} · 未处理 ${counts.pending + counts.stopped}`;
  $("#aiStatus").textContent = state.lastMessage;
}

async function exportFiles() {
  const completeRecords = state.records.filter((record) => record.status === "completed");
  if (!completeRecords.length || state.busy) return;

  try {
    for (const record of completeRecords) {
      record.result = validateResult(record.result);
    }
    const columnsByWorksheet = new Map();
    for (const record of state.records) {
      const file = state.files[record.fileIndex];
      const worksheet = file.workbook.worksheets[record.sheetIndex];
      const key = `${record.fileIndex}:${record.sheetIndex}`;
      let columns = columnsByWorksheet.get(key);
      if (!columns) {
        columns = ensureOutputColumns(worksheet);
        columnsByWorksheet.set(key, columns);
      }
      for (const field of AI_FIELDS) {
        worksheet.getRow(record.outputRowNumber).getCell(columns[field.key]).value = record.status === "completed" || record.status === "needs_review"
          ? record.result[field.key]
          : "";
      }
      worksheet.getRow(record.outputRowNumber).getCell(columns.status).value = exportStatus(record);
      worksheet.getRow(record.outputRowNumber).getCell(columns.error).value = record.error;
    }

    for (const file of state.files) {
      const bytes = await file.workbook.xlsx.writeBuffer();
      const baseName = String(file.download_filename || "筛选结果.xlsx")
        .replace(/(?:_筛选结果)?\.xlsx$/i, "");
      downloadBlob(
        new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
        `${baseName}_整理结果.xlsx`,
      );
    }
    state.lastMessage = `已生成 ${state.files.length} 份按来源文件整理的工作簿，未完成行已标记。`;
  } catch (error) {
    state.lastMessage = `导出失败：${error.message}`;
  }
  renderSummary();
}

function ensureOutputColumns(worksheet) {
  const headerRow = worksheet.getRow(1);
  let next = Math.max(worksheet.columnCount, headerRow.cellCount, 0) + 1;
  const columns = {};
  for (const field of AI_FIELDS) {
    let column = 0;
    for (let index = 1; index <= Math.max(worksheet.columnCount, headerRow.cellCount, 1); index += 1) {
      if (isAiHeader(cellText(headerRow.getCell(index)), field)) {
        column = index;
        break;
      }
    }
    columns[field.key] = column || next++;
    headerRow.getCell(columns[field.key]).value = field.title;
    headerRow.getCell(columns[field.key]).font = { ...(headerRow.getCell(columns[field.key]).font || {}), bold: true };
  }
  columns.status = ensureHeaderColumn(worksheet, AI_STATUS_FIELD, next);
  if (columns.status === next) next += 1;
  columns.error = ensureHeaderColumn(worksheet, AI_ERROR_FIELD, next);
  headerRow.getCell(columns.status).font = { ...(headerRow.getCell(columns.status).font || {}), bold: true };
  headerRow.getCell(columns.error).font = { ...(headerRow.getCell(columns.error).font || {}), bold: true };
  return columns;
}

function ensureHeaderColumn(worksheet, title, nextColumn) {
  const headerRow = worksheet.getRow(1);
  for (let index = 1; index <= Math.max(worksheet.columnCount, headerRow.cellCount, 1); index += 1) {
    if (cellText(headerRow.getCell(index)).trim() === title) return index;
  }
  headerRow.getCell(nextColumn).value = title;
  return nextColumn;
}

async function exportSummary() {
  if (state.busy || !state.records.some((record) => record.status === "completed")) return;
  try {
    for (const record of state.records) {
      if (record.status === "completed") record.result = validateResult(record.result);
    }
    const workbook = new window.ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("全部命中记录");
    const sourceColumns = collectSourceColumns(state.records);
    worksheet.columns = [
      { header: "来源文件", key: "sourceFile", width: 30 },
      { header: "来源工作表", key: "sourceSheet", width: 22 },
      { header: "来源行号", key: "sourceRow", width: 12 },
      ...sourceColumns.map(({ key, header, numFmt }) => ({
        header,
        key,
        width: Math.min(36, Math.max(16, header.length + 2)),
        ...(numFmt ? { style: { numFmt } } : {}),
      })),
      ...AI_FIELDS.map(({ key, title }) => ({ header: title, key: `ai_${key}`, width: 18 })),
      { header: AI_STATUS_FIELD, key: "aiStatus", width: 14 },
      { header: AI_ERROR_FIELD, key: "aiError", width: 36 },
    ];
    for (const record of state.records) {
      const sourceValues = getSourceValues(record);
      const result = record.status === "completed" || record.status === "needs_review" ? record.result : {};
      worksheet.addRow({
        sourceFile: state.files[record.fileIndex].source_filename,
        sourceSheet: record.sheetName,
        sourceRow: record.sourceRowNumber,
        ...Object.fromEntries(sourceValues),
        ai_category: result.category || "",
        ai_country: result.country || "",
        ai_review: result.review || "",
        ai_basis: result.basis || "",
        aiStatus: exportStatus(record),
        aiError: record.error,
      });
    }
    worksheet.getRow(1).font = { bold: true };
    worksheet.views = [{ state: "frozen", ySplit: 1 }];
    const bytes = await workbook.xlsx.writeBuffer();
    downloadBlob(
      new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
      `日期筛选_整理汇总_${dateRangeFilePart()}.xlsx`,
    );
    state.lastMessage = `已生成包含 ${state.records.length} 条命中记录的汇总表。`;
  } catch (error) {
    state.lastMessage = `汇总表导出失败：${error.message}`;
  }
  renderSummary();
}

function collectSourceColumns(records) {
  const columns = new Map();
  for (const record of records) {
    const counts = new Map();
    for (const field of record.sourceFields) {
      const label = String(field.header || `未命名列 ${field.columnIndex}`).trim();
      const base = normalizeHeader(label);
      const occurrence = (counts.get(base) || 0) + 1;
      counts.set(base, occurrence);
      const key = `source_${base}_${occurrence}`;
      const header = occurrence === 1 ? label : `${label}（重复 ${occurrence}）`;
      if (!columns.has(key)) columns.set(key, { key, header, numFmt: field.numFmt });
      else if (!columns.get(key).numFmt && field.numFmt) columns.get(key).numFmt = field.numFmt;
    }
  }
  return [...columns.values()];
}

function getSourceValues(record) {
  const values = new Map();
  const counts = new Map();
  for (const field of record.sourceFields) {
    const label = String(field.header || `未命名列 ${field.columnIndex}`).trim();
    const base = normalizeHeader(label);
    const occurrence = (counts.get(base) || 0) + 1;
    counts.set(base, occurrence);
    values.set(`source_${base}_${occurrence}`, field.rawValue ?? field.value);
  }
  return values;
}

function exportStatus(record) {
  const label = ({
    completed: "已整理",
    needs_review: "待完善",
    failed: "失败",
    processing: "处理中",
  })[record.status] || "未完成";
  return record.compatibilityFallback && ["completed", "failed"].includes(record.status)
    ? label + "（JSON兼容模式）"
    : label;
}

function dateRangeFilePart() {
  const start = $("#startDate").value.split("T")[0].replaceAll("-", "") || "未设置开始日";
  const end = $("#endDate").value.split("T")[0].replaceAll("-", "") || "未设置结束日";
  return `${start}-${end}`;
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  anchor.rel = "noopener";
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}
