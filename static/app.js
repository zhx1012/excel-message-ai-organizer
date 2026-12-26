const MAX_FILES = 20;
const MAX_FILE_BYTES = 25 * 1024 * 1024;
const BATCH_WARNING_BYTES = 100 * 1024 * 1024;
const BATCH_WARNING_CELLS = 5_000_000;
const ACCEPTED_EXTENSIONS = new Set([".xlsx", ".xlsm", ".xls", ".csv"]);

const fileInput = document.querySelector("#fileInput");
const dropZone = document.querySelector("#dropZone");
const chooseFilesButton = document.querySelector("#chooseFilesButton");
const clearFilesButton = document.querySelector("#clearFilesButton");
const fileConfigurations = document.querySelector("#fileConfigurations");
const statusMessage = document.querySelector("#statusMessage");
const startDateInput = document.querySelector("#startDate");
const endDateInput = document.querySelector("#endDate");
const rangeDateButton = document.querySelector("#rangeDateButton");
const dateTimeDialog = document.querySelector("#dateTimeDialog");
const helpDialog = document.querySelector("#helpDialog");
const dateTimeDialogTitle = document.querySelector("#dateTimeDialogTitle");
const calendarMonthLabel = document.querySelector("#calendarMonthLabel");
const calendarDays = document.querySelector("#calendarDays");
const startHourSelect = document.querySelector("#startHourSelect");
const startMinuteSelect = document.querySelector("#startMinuteSelect");
const startSecondSelect = document.querySelector("#startSecondSelect");
const endHourSelect = document.querySelector("#endHourSelect");
const endMinuteSelect = document.querySelector("#endMinuteSelect");
const endSecondSelect = document.querySelector("#endSecondSelect");
const confirmDateTimeButton = document.querySelector("#confirmDateTimeButton");
const rangeSelectionSummary = document.querySelector("#rangeSelectionSummary");
const dateTimeDialogSubtitle = document.querySelector("#dateTimeDialogSubtitle");
const filterButton = document.querySelector("#filterButton");
const resultsPanel = document.querySelector("#resultsPanel");
const resultsSummary = document.querySelector("#resultsSummary");
const resultFiles = document.querySelector("#resultFiles");
const downloadAllButton = document.querySelector("#downloadAllButton");
const batchSummary = document.querySelector("#batchSummary");
const cancelLocalTaskButton = document.querySelector("#cancelLocalTaskButton");

let selectedFiles = [];
let inspectedFiles = [];
let processedResults = [];
let isInspecting = false;
let isFiltering = false;
let activeLocalTask = null;
let selectionRevision = 0;
let lastFilteredRecordCount = null;
let selectedRangeStart = "";
let selectedRangeEnd = "";
let rangeSelectionPhase = "start";
let draftStartTime = ["00", "00", "00"];
let draftEndTime = ["23", "59", "59"];
let displayedMonth = new Date();

for (const select of [startHourSelect, endHourSelect]) populateTimeOptions(select, 23);
for (const select of [startMinuteSelect, startSecondSelect, endMinuteSelect, endSecondSelect]) populateTimeOptions(select, 59);

chooseFilesButton.addEventListener("click", () => fileInput.click());
dropZone.addEventListener("click", (event) => {
  if (!event.target.closest("button")) {
    fileInput.click();
  }
});
fileInput.addEventListener("change", () => {
  setSelectedFiles([...fileInput.files]);
  fileInput.value = "";
});

clearFilesButton.addEventListener("click", () => {
  setSelectedFiles([]);
});

for (const eventName of ["dragenter", "dragover"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add("is-dragging");
  });
}

for (const eventName of ["dragleave", "drop"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove("is-dragging");
  });
}

dropZone.addEventListener("drop", (event) => {
  setSelectedFiles([...event.dataTransfer.files]);
});

fileConfigurations.addEventListener("change", (event) => {
  const changedSelect = event.target.closest(".header-row-select");
  if (changedSelect) {
    const sheetConfig = changedSelect.closest(".sheet-config");
    const fileIndex = Number(sheetConfig.dataset.fileIndex);
    const sheetIndex = Number(sheetConfig.dataset.sheetIndex);
    const file = inspectedFiles.find((item) => item.file_index === fileIndex);
    const sheet = file?.sheets.find((item) => item.sheet_index === sheetIndex);
    populateDateColumns(sheetConfig, sheet, Number(changedSelect.value));
  }
  clearResults();
  renderBatchSummary();
  updateFilterButton();
});

rangeDateButton.addEventListener("click", openDateRangePicker);
document.querySelector("#openHelpButton").addEventListener("click", () => helpDialog.showModal());
document.querySelector("#closeHelpDialog").addEventListener("click", () => helpDialog.close());
document.querySelector("#dismissHelpButton").addEventListener("click", () => helpDialog.close());
document.querySelector("#closeDateTimeDialog").addEventListener("click", () => dateTimeDialog.close());
document.querySelector("#cancelDateTimeButton").addEventListener("click", () => dateTimeDialog.close());
document.querySelector("#previousMonthButton").addEventListener("click", () => changeCalendarMonth(-1));
document.querySelector("#nextMonthButton").addEventListener("click", () => changeCalendarMonth(1));
calendarDays.addEventListener("click", selectCalendarDate);
confirmDateTimeButton.addEventListener("click", confirmDateTime);
dateTimeDialog.addEventListener("click", (event) => {
  if (event.target === dateTimeDialog) {
    dateTimeDialog.close();
  }
});
helpDialog.addEventListener("click", (event) => {
  if (event.target === helpDialog) {
    helpDialog.close();
  }
});

filterButton.addEventListener("click", filterSelectedFiles);
downloadAllButton.addEventListener("click", downloadAllResults);
cancelLocalTaskButton.addEventListener("click", cancelLocalProcessing);

function setSelectedFiles(files) {
  const validFiles = [];
  const errors = [];

  for (const file of files) {
    const extension = `.${file.name.split(".").pop()}`.toLowerCase();
    if (!ACCEPTED_EXTENSIONS.has(extension)) {
      errors.push(`${file.name} 的格式不受支持。`);
      continue;
    }
    if (file.size > MAX_FILE_BYTES) {
      errors.push(`${file.name} 超过 25 MB。`);
      continue;
    }
    validFiles.push(file);
  }

  if (files.length > MAX_FILES) {
    showStatus(`一次最多选择 ${MAX_FILES} 个文件，请重新选择。`, "error");
    return;
  }

  selectionRevision += 1;
  cancelLocalProcessing();
  isInspecting = false;
  isFiltering = false;
  selectedFiles = validFiles;
  inspectedFiles = [];
  lastFilteredRecordCount = null;
  clearResults();
  renderFileConfigurations();
  renderBatchSummary();

  if (errors.length) {
    showStatus(errors.join(" "), "error");
  } else if (!selectedFiles.length) {
    showStatus("请选择 Excel 或 CSV 文件后开始。", "info");
  } else {
    hideStatus();
  }

  updateFileControls();
  updateFilterButton();
  if (selectedFiles.length) {
    inspectSelectedFiles();
  }
}

async function inspectSelectedFiles() {
  const revision = selectionRevision;
  isInspecting = true;
  inspectedFiles = [];
  renderFileConfigurations();
  renderBatchSummary();
  updateFileControls();
  updateFilterButton();
  showStatus("正在本地读取工作表、表头和 CSV 内容…", "loading");

  try {
    const inspected = await runLocalTask("inspect", { files: selectedFiles }, (progress) => {
      showStatus(`正在本地读取第 ${progress.current} / ${progress.total} 份表格…`, "loading");
    });
    if (revision !== selectionRevision) return;
    inspectedFiles = inspected;
    renderFileConfigurations();
    renderBatchSummary();
    const failedFiles = inspectedFiles.filter((file) => file.error);
    if (failedFiles.length) {
      showStatus(
        `${failedFiles.length} 份文件无法读取。请检查格式、文件状态或加密设置。`,
        "error",
      );
    } else {
      showStatus("文件已在本地读取。请确认每个工作表的表头行和日期列。", "success");
    }
  } catch (error) {
    if (revision !== selectionRevision) return;
    showStatus(error.message || "读取文件失败，请重试。", "error");
  } finally {
    if (revision === selectionRevision) {
      isInspecting = false;
      renderFileConfigurations();
      renderBatchSummary();
      updateFileControls();
      updateFilterButton();
    }
  }
}

function runLocalTask(task, payload, onProgress) {
  return new Promise((resolve, reject) => {
    const worker = new Worker("/static/processor-worker.js?v=20261226-optimization-3");
    const fileResults = [];
    let settled = false;
    const activeTask = {
      cancel: () => finish(new DOMException("本地处理已取消。", "AbortError")),
    };
    activeLocalTask = activeTask;
    cancelLocalTaskButton.hidden = false;
    cancelLocalTaskButton.textContent = "取消当前本地处理";

    function finish(error, result) {
      if (settled) return;
      settled = true;
      worker.terminate();
      if (activeLocalTask === activeTask) {
        activeLocalTask = null;
        cancelLocalTaskButton.hidden = true;
      }
      if (error) reject(error);
      else resolve(result);
    }

    worker.addEventListener("message", (event) => {
      const message = event.data;
      if (message.type === "progress") {
        onProgress?.(message);
      } else if (message.type === "file-result") {
        fileResults[message.result.file_index] = message.result;
      } else if (message.type === "complete") {
        finish(null, fileResults);
      } else if (message.type === "fatal") {
        finish(new Error(message.message));
      }
    });

    worker.addEventListener("error", () => {
      finish(new Error("本地处理程序启动失败，请刷新页面后重试。"));
    }, { once: true });

    worker.postMessage({ task, ...payload });
  });
}

function cancelLocalProcessing() {
  activeLocalTask?.cancel();
}

function renderFileConfigurations() {
  clearResults();
  clearFilesButton.hidden = selectedFiles.length === 0;
  if (!selectedFiles.length) {
    fileConfigurations.replaceChildren();
    return;
  }

  if (isInspecting || !inspectedFiles.length) {
    fileConfigurations.replaceChildren();
    return;
  }

  const cards = inspectedFiles.map((file) => {
    const card = document.createElement("article");
    card.className = "file-card";
    card.innerHTML = `
      <div class="file-card-header">
        <div class="file-card-title">
          <p class="file-name" title="${escapeHtml(file.filename)}">${escapeHtml(file.filename)}</p>
          <p class="file-meta">${file.sheets ? `${file.sheets.length} 个工作表` : "无法读取"}</p>
        </div>
      </div>
      ${file.error ? `<p class="file-error">${escapeHtml(file.error)}</p>` : ""}
      ${file.sheets ? file.sheets.map((sheet) => renderSheetConfiguration(file, sheet)).join("") : ""}
    `;
    return card;
  });
  fileConfigurations.replaceChildren(...cards);
  updateFilterButton();
}

function renderSheetConfiguration(file, sheet) {
  const headerOptions = sheet.header_options || [];
  const selectedHeaderRow = sheet.default_header_row ?? headerOptions[0]?.row_number;
  const selectedOption = headerOptions.find((option) => option.row_number === selectedHeaderRow);
  const dateColumns = selectedOption?.columns || [];
  const selectedDateColumn =
    selectedOption?.suggested_date_column_index ?? dateColumns[0]?.column_index;
  const hasAutomaticDateColumn = sheet.default_date_column_index !== null;
  const checked = sheet.include_by_default;
  const headerChoices = headerOptions
    .map(
      (option) =>
        `<option value="${option.row_number}" ${option.row_number === selectedHeaderRow ? "selected" : ""}>第 ${option.row_number} 行</option>`,
    )
    .join("");
  const dateChoices = dateColumns
    .map(
      (column) =>
        `<option value="${column.column_index}" ${column.column_index === selectedDateColumn ? "selected" : ""}>${escapeHtml(column.label)}</option>`,
    )
    .join("");

  return `
    <div class="sheet-config" data-file-index="${file.file_index}" data-sheet-index="${sheet.sheet_index}">
      <label class="sheet-toggle">
        <input class="include-sheet" type="checkbox" ${checked ? "checked" : ""} ${headerOptions.length ? "" : "disabled"} />
        <span title="${escapeHtml(sheet.sheet_name)}">${escapeHtml(sheet.sheet_name)}</span>
      </label>
      <label class="sheet-control">
        <span>表头行</span>
        <select class="header-row-select" ${headerOptions.length ? "" : "disabled"}>
          ${headerChoices || '<option value="">未找到表头</option>'}
        </select>
      </label>
      <label class="sheet-control">
        <span>日期列</span>
        <select class="date-column-select" ${dateColumns.length ? "" : "disabled"}>
          ${dateChoices || '<option value="">请选择表头行</option>'}
        </select>
      </label>
      <p class="sheet-hint">${
        hasAutomaticDateColumn
          ? "已根据列名预选日期列，请确认后筛选。"
          : "未自动识别日期列，请手动选择日期所在列。"
      }</p>
    </div>
  `;
}

function populateDateColumns(sheetConfig, sheet, headerRow) {
  const dateSelect = sheetConfig.querySelector(".date-column-select");
  const option = sheet?.header_options.find((item) => item.row_number === headerRow);
  const columns = option?.columns || [];
  dateSelect.replaceChildren();
  for (const column of columns) {
    const element = document.createElement("option");
    element.value = String(column.column_index);
    element.textContent = column.label;
    dateSelect.append(element);
  }
  dateSelect.disabled = columns.length === 0;
}

async function filterSelectedFiles() {
  if (isFiltering || !selectedFiles.length) {
    return;
  }
  const revision = selectionRevision;
  const startDateTime = startDateInput.value;
  const endDateTime = endDateInput.value;
  if (!startDateTime || !endDateTime) {
    showStatus("请选择开始和结束日期。", "error");
    return;
  }
  if (startDateTime > endDateTime) {
    showStatus("开始时间不能晚于结束时间。", "error");
    return;
  }

  const selections = selectedFiles.map((_, fileIndex) => {
    const sheetNodes = [...fileConfigurations.querySelectorAll(
      `.sheet-config[data-file-index="${fileIndex}"]`,
    )];
    return sheetNodes
      .filter((node) => node.querySelector(".include-sheet").checked)
      .map((node) => ({
        sheet_index: Number(node.dataset.sheetIndex),
        header_row: Number(node.querySelector(".header-row-select").value),
        date_column_index: Number(node.querySelector(".date-column-select").value),
      }));
  });

  if (!selections.some((fileSelections) => fileSelections.length)) {
    showStatus("请至少勾选一个工作表。", "error");
    return;
  }

  isFiltering = true;
  lastFilteredRecordCount = null;
  clearResults();
  renderBatchSummary();
  updateFilterButton();
  showStatus("正在浏览器本地筛选并生成结果…", "loading");

  try {
    const fileResults = await runLocalTask("filter", {
      files: selectedFiles,
      selections,
      startDateTime,
      endDateTime,
    }, (progress) => {
      showStatus(`正在本地筛选第 ${progress.current} / ${progress.total} 份表格…`, "loading");
    });
    if (revision !== selectionRevision) return;
    const errors = fileResults.filter((result) => result.error);
    processedResults = fileResults
      .filter((result) => result.outputBytes)
      .map((result) => {
        const { outputBytes, ...resultMetadata } = result;
        const blob = new Blob([outputBytes], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        });
        return { ...resultMetadata, blob, objectUrl: URL.createObjectURL(blob) };
      });
    lastFilteredRecordCount = processedResults.reduce((sum, result) => sum + result.record_count, 0);
    renderResults(errors);
    renderBatchSummary();
    window.dispatchEvent(new CustomEvent("merged-filter-ready", {
      detail: processedResults.map((result) => ({
        source_filename: result.source_filename,
        download_filename: result.download_filename,
        source_row_headers: Object.fromEntries(result.sheets.map((sheet) => [sheet.output_sheet_name, sheet.source_row_header])),
        blob: result.blob,
      })),
    }));
    if (processedResults.length) {
      const errorCount = errors.length;
      showStatus(
        errorCount
          ? `已生成 ${processedResults.length} 份结果，另有 ${errorCount} 份文件未能处理。`
          : `本地筛选完成，已生成 ${processedResults.length} 份独立结果。`,
        errorCount ? "error" : "success",
      );
    } else {
      showStatus(getProcessingErrors(errors), "error");
    }
  } catch (error) {
    if (revision === selectionRevision) {
      showStatus(error.message || "筛选失败，请检查设置后重试。", "error");
    }
  } finally {
    if (revision === selectionRevision) {
      isFiltering = false;
      renderBatchSummary();
      updateFilterButton();
    }
  }
}

function renderBatchSummary() {
  if (!selectedFiles.length) {
    batchSummary.hidden = true;
    batchSummary.classList.remove("is-warning");
    return;
  }

  const totalBytes = selectedFiles.reduce((sum, file) => sum + file.size, 0);
  const sheets = inspectedFiles.flatMap((file) => file.sheets || []);
  const totalRows = sheets.reduce((sum, sheet) => sum + (sheet.row_count || 0), 0);
  const totalCells = sheets.reduce((sum, sheet) => sum + (sheet.cell_count || 0), 0);
  const details = [`已选 ${selectedFiles.length} 份文件，总大小 ${formatSize(totalBytes)}`];
  if (sheets.length) {
    details.push(`约 ${sheets.length} 个工作表、${totalRows.toLocaleString("zh-CN")} 行、${totalCells.toLocaleString("zh-CN")} 个单元格`);
  } else if (isInspecting) {
    details.push("正在读取工作表规模");
  }
  if (lastFilteredRecordCount !== null) {
    details.push(`筛选命中 ${lastFilteredRecordCount.toLocaleString("zh-CN")} 条`);
  }

  const shouldWarn = totalBytes > BATCH_WARNING_BYTES || totalCells > BATCH_WARNING_CELLS;
  if (shouldWarn) {
    details.push("批次规模较大，建议拆分后处理");
  }
  batchSummary.textContent = `${details.join(" · ")}。`;
  batchSummary.classList.toggle("is-warning", shouldWarn);
  batchSummary.hidden = false;
}

function renderResults(errors) {
  if (!processedResults.length) {
    resultsPanel.hidden = true;
    return;
  }

  const totalRecords = processedResults.reduce((sum, result) => sum + result.record_count, 0);
  resultsSummary.textContent = `已筛出 ${totalRecords.toLocaleString("zh-CN")} 条留言，生成 ${processedResults.length} 份 Excel 文件。`;
  downloadAllButton.disabled = processedResults.length === 0;
  resultFiles.innerHTML = processedResults.map(renderResultFile).join("");
  resultsPanel.hidden = false;

  resultFiles.querySelectorAll("[data-download-index]").forEach((button) => {
    button.addEventListener("click", () => {
      const result = processedResults[Number(button.dataset.downloadIndex)];
      triggerDownload(result);
    });
  });

  if (errors.length) {
    const errorBlock = document.createElement("div");
    errorBlock.className = "status-message is-error";
    errorBlock.textContent = errors
      .map((error) => `${error.filename}（${error.error}）`)
      .join(" ");
    resultFiles.append(errorBlock);
  }
}

function renderResultFile(result, index) {
  const sheetResults = result.sheets
    .map((sheet) => {
      const rows = sheet.preview_rows;
      const preview = rows.length
        ? `<details class="preview-details">
             <summary>预览前 ${rows.length} 条记录</summary>
             <div class="preview-table-wrap">${renderPreviewTable(sheet.header, rows)}</div>
           </details>`
        : '<p class="result-notes">该工作表没有符合日期范围的留言。</p>';
      return `
        <div class="sheet-result">
          <p class="sheet-result-title">${escapeHtml(sheet.sheet_name)}，筛出 ${sheet.match_count.toLocaleString("zh-CN")} 条</p>
          ${preview}
        </div>
      `;
    })
    .join("");
  const unreadableNote = result.unreadable_dates
    ? `<p class="result-notes">${result.unreadable_dates.toLocaleString("zh-CN")} 行没有可识别的日期，已跳过。</p>`
    : "";

  return `
    <article class="result-file">
      <div class="result-file-head">
        <div>
          <p class="file-name" title="${escapeHtml(result.source_filename)}">${escapeHtml(result.source_filename)}</p>
          <p class="result-count"><strong>${result.record_count.toLocaleString("zh-CN")}</strong> 条留言</p>
        </div>
        <button class="button button-small" type="button" data-download-index="${index}">下载此文件</button>
      </div>
      ${unreadableNote}
      ${sheetResults}
    </article>
  `;
}

function renderPreviewTable(header, rows) {
  const headerCells = header
    .map((value, index) => `<th scope="col">${escapeHtml(value ?? `第 ${index + 1} 列`)}</th>`)
    .join("");
  const bodyRows = rows
    .map(
      (row) =>
        `<tr>${row.map((value) => `<td>${escapeHtml(formatCell(value))}</td>`).join("")}</tr>`,
    )
    .join("");
  return `<table class="preview-table"><thead><tr>${headerCells}</tr></thead><tbody>${bodyRows}</tbody></table>`;
}

async function downloadAllResults() {
  if (!processedResults.length || downloadAllButton.disabled) {
    return;
  }
  downloadAllButton.disabled = true;
  try {
    for (let index = 0; index < processedResults.length; index += 1) {
      showStatus(`正在发起第 ${index + 1} / ${processedResults.length} 份下载…`, "loading");
      triggerDownload(processedResults[index]);
      if (index < processedResults.length - 1) {
        await delay(650);
      }
    }
    showStatus(`已逐份发起 ${processedResults.length} 个文件的下载。`, "success");
  } finally {
    downloadAllButton.disabled = false;
  }
}

function triggerDownload(result) {
  const anchor = document.createElement("a");
  anchor.href = result.objectUrl;
  anchor.download = result.download_filename;
  anchor.rel = "noopener";
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
}

function updateFileControls() {
  clearFilesButton.hidden = selectedFiles.length === 0;
  if (selectedFiles.length) {
    const totalSize = selectedFiles.reduce((sum, file) => sum + file.size, 0);
    const inspectionComplete = inspectedFiles.length === selectedFiles.length;
    const statusText = isInspecting
      ? "正在检查工作表"
      : inspectionComplete
        ? "工作表检查完成"
        : "准备读取工作表";
    document.querySelector(".drop-title").textContent = `已选择 ${selectedFiles.length} 份表格`;
    document.querySelector(".drop-subtitle").textContent = `共 ${formatSize(totalSize)}，${statusText}`;
  } else {
    document.querySelector(".drop-title").textContent = "把表格拖到这里";
    document.querySelector(".drop-subtitle").textContent = "或从电脑中选择文件";
  }
}

function updateFilterButton() {
  const startDateTime = startDateInput.value;
  const endDateTime = endDateInput.value;
  const datesReady = Boolean(startDateTime && endDateTime);
  const dateOrderValid = !datesReady || startDateTime <= endDateTime;
  const hasIncludedSheet = [...fileConfigurations.querySelectorAll(".include-sheet")].some(
    (checkbox) => checkbox.checked && !checkbox.disabled,
  );
  filterButton.disabled =
    !selectedFiles.length ||
    isInspecting ||
    isFiltering ||
    inspectedFiles.length !== selectedFiles.length ||
    !datesReady ||
    !dateOrderValid ||
    !hasIncludedSheet;
  filterButton.textContent = isFiltering ? "正在筛选…" : "筛选并预览";
}

function populateTimeOptions(select, lastValue) {
  for (let value = 0; value <= lastValue; value += 1) {
    const option = document.createElement("option");
    option.value = String(value).padStart(2, "0");
    option.textContent = option.value;
    select.append(option);
  }
}

function openDateRangePicker() {
  selectedRangeStart = startDateInput.value.split("T")[0] || "";
  selectedRangeEnd = endDateInput.value.split("T")[0] || "";
  rangeSelectionPhase = selectedRangeStart && !selectedRangeEnd ? "end" : "start";
  draftStartTime = getTimeParts(startDateInput.value, ["00", "00", "00"]);
  draftEndTime = getTimeParts(endDateInput.value, ["23", "59", "59"]);
  setTimeSelects();
  const focusDate = selectedRangeStart || formatCalendarDate(new Date());
  const [year, month] = focusDate.split("-").map(Number);
  displayedMonth = new Date(year, month - 1, 1);
  dateTimeDialogTitle.textContent = "选择日期范围";
  renderCalendar();
  updateRangePickerSummary();
  dateTimeDialog.showModal();
}

function changeCalendarMonth(offset) {
  displayedMonth = new Date(
    displayedMonth.getFullYear(),
    displayedMonth.getMonth() + offset,
    1,
  );
  renderCalendar();
}

function renderCalendar() {
  const year = displayedMonth.getFullYear();
  const month = displayedMonth.getMonth();
  const firstDay = new Date(year, month, 1);
  const mondayFirstOffset = (firstDay.getDay() + 6) % 7;
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const today = formatCalendarDate(new Date());

  calendarMonthLabel.textContent = `${year}年${month + 1}月`;
  calendarDays.replaceChildren();
  for (let emptyDay = 0; emptyDay < mondayFirstOffset; emptyDay += 1) {
    const spacer = document.createElement("span");
    spacer.className = "calendar-day-spacer";
    spacer.setAttribute("aria-hidden", "true");
    calendarDays.append(spacer);
  }

  for (let day = 1; day <= daysInMonth; day += 1) {
    const currentDate = new Date(year, month, day);
    const dateValue = formatCalendarDate(currentDate);
    const dayButton = document.createElement("button");
    dayButton.className = "calendar-day";
    dayButton.type = "button";
    dayButton.textContent = String(day);
    dayButton.dataset.date = dateValue;
    dayButton.setAttribute("aria-label", `${year}年${month + 1}月${day}日`);
    const inRange = selectedRangeStart && selectedRangeEnd && dateValue >= selectedRangeStart && dateValue <= selectedRangeEnd;
    dayButton.setAttribute("aria-pressed", String(dateValue === selectedRangeStart || dateValue === selectedRangeEnd));
    if (inRange) dayButton.classList.add("is-in-range");
    if (dateValue === selectedRangeStart || dateValue === selectedRangeEnd) dayButton.classList.add("is-selected");
    if (dateValue === selectedRangeStart) dayButton.classList.add("is-range-start");
    if (dateValue === selectedRangeEnd) dayButton.classList.add("is-range-end");
    if (dateValue === today) {
      dayButton.classList.add("is-today");
    }
    calendarDays.append(dayButton);
  }
}

function selectCalendarDate(event) {
  const dayButton = event.target.closest("button[data-date]");
  if (!dayButton) {
    return;
  }
  const dateValue = dayButton.dataset.date;
  if (rangeSelectionPhase === "start" || (selectedRangeStart && selectedRangeEnd)) {
    selectedRangeStart = dateValue;
    selectedRangeEnd = "";
    rangeSelectionPhase = "end";
  } else {
    if (dateValue < selectedRangeStart) {
      selectedRangeStart = dateValue;
      selectedRangeEnd = "";
      rangeSelectionPhase = "end";
    } else {
      selectedRangeEnd = dateValue;
      rangeSelectionPhase = "complete";
    }
  }
  updateRangePickerSummary();
  confirmDateTimeButton.disabled = !(selectedRangeStart && selectedRangeEnd);
  renderCalendar();
}

function confirmDateTime() {
  if (!selectedRangeStart || !selectedRangeEnd) {
    return;
  }
  const startValue = `${selectedRangeStart}T${startHourSelect.value}:${startMinuteSelect.value}:${startSecondSelect.value}`;
  const endValue = `${selectedRangeEnd}T${endHourSelect.value}:${endMinuteSelect.value}:${endSecondSelect.value}`;
  if (startValue > endValue) {
    dateTimeDialogSubtitle.textContent = "结束时间必须晚于开始时间";
    return;
  }
  startDateInput.value = startValue;
  endDateInput.value = endValue;
  rangeDateButton.querySelector(".date-time-value").textContent = `${formatDateTime(startValue)}  →  ${formatDateTime(endValue)}`;
  rangeDateButton.setAttribute("aria-label", `日期范围，${formatDateTime(startValue)} 到 ${formatDateTime(endValue)}`);
  dateTimeDialog.close();
  clearResults();
  updateFilterButton();
}

function getTimeParts(value, fallback) {
  if (!value || !value.includes("T")) return [...fallback];
  const parts = value.split("T")[1].split(":");
  return [parts[0] || fallback[0], parts[1] || fallback[1], parts[2] || fallback[2]];
}

function setTimeSelects() {
  [startHourSelect.value, startMinuteSelect.value, startSecondSelect.value] = draftStartTime;
  [endHourSelect.value, endMinuteSelect.value, endSecondSelect.value] = draftEndTime;
}

function updateRangePickerSummary() {
  if (!selectedRangeStart) {
    rangeSelectionSummary.textContent = "请选择开始日期";
    dateTimeDialogSubtitle.textContent = "先选开始日期，再选结束日期";
  } else if (!selectedRangeEnd) {
    rangeSelectionSummary.textContent = `${formatCalendarLabel(selectedRangeStart)}  →  请选择结束日期`;
    dateTimeDialogSubtitle.textContent = "请选择结束日期";
  } else {
    rangeSelectionSummary.textContent = `${formatCalendarLabel(selectedRangeStart)}  →  ${formatCalendarLabel(selectedRangeEnd)}`;
    dateTimeDialogSubtitle.textContent = "已选择日期范围，可调整精确时间";
  }
}

function formatCalendarLabel(value) {
  const [year, month, day] = value.split("-");
  return `${year}/${month}/${day}`;
}

function formatCalendarDate(value) {
  const year = value.getFullYear();
  const month = String(value.getMonth() + 1).padStart(2, "0");
  const day = String(value.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function formatDateTime(value) {
  return value.replace("T", " ").replaceAll("-", "/");
}

function clearResults() {
  for (const result of processedResults) {
    if (result.objectUrl) {
      URL.revokeObjectURL(result.objectUrl);
    }
  }
  processedResults = [];
  lastFilteredRecordCount = null;
  resultsPanel.hidden = true;
  resultFiles.replaceChildren();
  window.dispatchEvent(new CustomEvent("merged-filter-cleared"));
}

function showStatus(message, kind) {
  statusMessage.hidden = false;
  statusMessage.textContent = message;
  statusMessage.className = "status-message";
  if (kind === "error") {
    statusMessage.classList.add("is-error");
  } else if (kind === "loading") {
    statusMessage.classList.add("is-loading");
  }
}

function hideStatus() {
  statusMessage.hidden = true;
  statusMessage.textContent = "";
  statusMessage.className = "status-message";
}

function getProcessingErrors(errors = []) {
  if (!errors.length) {
    return "没有生成结果，请确认至少选中一个工作表。";
  }
  return errors.map((error) => `${error.filename}（${error.error}）`).join(" ");
}

function formatSize(bytes) {
  if (bytes < 1024 * 1024) {
    return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  }
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatCell(value) {
  if (value === null || value === undefined || value === "") {
    return "—";
  }
  return String(value);
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function delay(milliseconds) {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}
