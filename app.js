const core = window.TableConvertCore;

const state = {
  document: core.createEmptyDocument("Sheet1"),
  sourceFormat: "auto",
  targetFormat: "markdown",
  outputOptions: JSON.parse(JSON.stringify(core.DEFAULT_OUTPUT_OPTIONS)),
  importOptions: {
    excelMergeMode: "keep",
    ocrProfile: "accurate",
  },
  batchFiles: [],
  batchResults: [],
  batchZipBlob: null,
  batchZipName: "",
  batchRunning: false,
  editorPage: 1,
  editorPageSize: 50,
  step3Collapsed: true,
};

const LARGE_SHEET_ROW_THRESHOLD = 200;
const LARGE_SHEET_CELL_THRESHOLD = 5000;
const EDITOR_MIN_COLUMN_WIDTH = 128;
const EDITOR_MAX_COLUMN_WIDTH = 420;
const EDITOR_COLUMN_PADDING = 34;
const EDITOR_HEADER_EXTRA_WIDTH = 62;

const el = {
  sourceFormat: document.getElementById("source-format"),
  excelMergeMode: document.getElementById("excel-merge-mode"),
  ocrProfile: document.getElementById("ocr-profile"),
  fileInput: document.getElementById("file-input"),
  rawInput: document.getElementById("raw-input"),
  parseText: document.getElementById("parse-text"),
  loadDemo: document.getElementById("load-demo"),
  batchFileInput: document.getElementById("batch-file-input"),
  batchConvert: document.getElementById("batch-convert"),
  batchDownload: document.getElementById("batch-download"),
  batchClear: document.getElementById("batch-clear"),
  batchSummary: document.getElementById("batch-summary"),
  batchResults: document.getElementById("batch-results"),
  status: document.getElementById("status"),
  metaGrid: document.getElementById("meta-grid"),
  sheetSelect: document.getElementById("sheet-select"),
  sheetName: document.getElementById("sheet-name"),
  addSheet: document.getElementById("add-sheet"),
  duplicateSheet: document.getElementById("duplicate-sheet"),
  deleteSheet: document.getElementById("delete-sheet"),
  step3Panel: document.getElementById("step3-panel"),
  step3Body: document.getElementById("step3-body"),
  step3Toggle: document.getElementById("step3-toggle"),
  addRow: document.getElementById("add-row"),
  addColumn: document.getElementById("add-column"),
  transpose: document.getElementById("transpose"),
  deleteEmpty: document.getElementById("delete-empty"),
  dedupe: document.getElementById("dedupe"),
  trimCells: document.getElementById("trim-cells"),
  upperCase: document.getElementById("upper-case"),
  lowerCase: document.getElementById("lower-case"),
  capitalizeCase: document.getElementById("capitalize-case"),
  replaceFind: document.getElementById("replace-find"),
  replaceWith: document.getElementById("replace-with"),
  replaceAll: document.getElementById("replace-all"),
  mergeSummary: document.getElementById("merge-summary"),
  splitMerges: document.getElementById("split-merges"),
  pagePrev: document.getElementById("page-prev"),
  pageNext: document.getElementById("page-next"),
  pageSummary: document.getElementById("page-summary"),
  pageSize: document.getElementById("page-size"),
  tableEditor: document.getElementById("table-editor"),
  targetFormat: document.getElementById("target-format"),
  outputNote: document.getElementById("output-note"),
  markdownControls: document.getElementById("markdown-controls"),
  sqlControls: document.getElementById("sql-controls"),
  markdownAlign: document.getElementById("markdown-align"),
  markdownMultiline: document.getElementById("markdown-multiline"),
  markdownPretty: document.getElementById("markdown-pretty"),
  markdownEscape: document.getElementById("markdown-escape"),
  markdownLines: document.getElementById("markdown-lines"),
  markdownBoldFirstColumn: document.getElementById("markdown-bold-first-column"),
  sqlTableName: document.getElementById("sql-table-name"),
  copyOutput: document.getElementById("copy-output"),
  downloadOutput: document.getElementById("download-output"),
  outputPreview: document.getElementById("output-preview"),
};

init();

function init() {
  populateSelect(el.sourceFormat, core.SOURCE_FORMATS, state.sourceFormat);
  populateSelect(el.targetFormat, core.TARGET_FORMATS, state.targetFormat);
  el.excelMergeMode.value = state.importOptions.excelMergeMode;
  el.ocrProfile.value = state.importOptions.ocrProfile;
  el.pageSize.value = String(state.editorPageSize);
  syncOptionInputs();
  bindEvents();
  renderAll();
}

function populateSelect(select, items, value) {
  select.innerHTML = items
    .map((item) => `<option value="${escapeHtml(item.id)}">${escapeHtml(item.label)}</option>`)
    .join("");
  select.value = value;
}

function bindEvents() {
  el.sourceFormat.addEventListener("change", () => {
    state.sourceFormat = el.sourceFormat.value;
  });

  el.excelMergeMode.addEventListener("change", () => {
    state.importOptions.excelMergeMode = el.excelMergeMode.value;
  });

  el.ocrProfile.addEventListener("change", () => {
    state.importOptions.ocrProfile = el.ocrProfile.value;
  });

  el.targetFormat.addEventListener("change", () => {
    state.targetFormat = el.targetFormat.value;
    renderOutput();
  });

  el.parseText.addEventListener("click", parseTextInput);
  el.loadDemo.addEventListener("click", () => {
    state.document = core.createDemoDocument();
    state.editorPage = 1;
    setStatus("已加载演示数据。", "good");
    renderAll();
  });

  el.batchFileInput.addEventListener("change", (event) => {
    state.batchFiles = Array.from(event.target.files || []);
    state.batchResults = [];
    state.batchZipBlob = null;
    state.batchZipName = "";
    renderBatchPanel();
  });

  el.batchConvert.addEventListener("click", runBatchMarkdownConversion);
  el.batchDownload.addEventListener("click", downloadBatchZip);
  el.batchClear.addEventListener("click", clearBatchConversion);

  el.step3Toggle.addEventListener("click", () => {
    state.step3Collapsed = !state.step3Collapsed;
    renderStep3Panel();
  });

  el.fileInput.addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    if (file) {
      await importFile(file);
      el.fileInput.value = "";
    }
  });

  document.addEventListener("dragover", (event) => {
    event.preventDefault();
  });

  document.addEventListener("drop", async (event) => {
    event.preventDefault();
    const file = event.dataTransfer?.files?.[0];
    if (file) {
      await importFile(file);
    }
  });

  el.sheetSelect.addEventListener("change", () => {
    state.document.activeSheet = Number(el.sheetSelect.value) || 0;
    state.editorPage = 1;
    renderAll();
  });

  el.sheetName.addEventListener("input", () => {
    currentSheet().name = el.sheetName.value;
    renderOutput();
  });

  el.addSheet.addEventListener("click", () => {
    const next = core.cloneDocument(state.document);
    next.sheets.push(core.createBlankSheet(`Sheet${next.sheets.length + 1}`));
    next.activeSheet = next.sheets.length - 1;
    state.document = core.normalizeDocument(next);
    state.editorPage = 1;
    setStatus("已新增工作表。", "good");
    renderAll();
  });

  el.duplicateSheet.addEventListener("click", () => {
    const next = core.cloneDocument(state.document);
    const sheet = core.cloneDocument(currentSheet());
    sheet.name = `${sheet.name} Copy`;
    next.sheets.push(sheet);
    next.activeSheet = next.sheets.length - 1;
    state.document = core.normalizeDocument(next);
    state.editorPage = 1;
    setStatus("已复制当前工作表。", "good");
    renderAll();
  });

  el.deleteSheet.addEventListener("click", () => {
    const next = core.cloneDocument(state.document);
    if (next.sheets.length === 1) {
      setStatus("至少保留一个工作表。", "bad");
      return;
    }
    next.sheets.splice(next.activeSheet, 1);
    next.activeSheet = Math.max(0, next.activeSheet - 1);
    state.document = core.normalizeDocument(next);
    state.editorPage = 1;
    setStatus("已删除当前工作表。", "good");
    renderAll();
  });

  el.addRow.addEventListener("click", () => {
    withActiveSheet((sheet) => {
      sheet.rows.push(Array(sheet.columns.length).fill(""));
    }, "已新增一行。", { invalidateMerges: true });
  });

  el.addColumn.addEventListener("click", () => {
    withActiveSheet((sheet) => {
      sheet.columns.push(`Column ${sheet.columns.length + 1}`);
      sheet.rows.forEach((row) => row.push(""));
    }, "已新增一列。", { invalidateMerges: true });
  });

  el.transpose.addEventListener("click", () => applySheetOperation(core.operations.transposeSheet, "已转置当前工作表。"));
  el.deleteEmpty.addEventListener("click", () => applySheetOperation(core.operations.dropEmptyRowsAndColumns, "已清理空行空列。"));
  el.dedupe.addEventListener("click", () => applySheetOperation(core.operations.dedupeRows, "已执行去重。"));
  el.trimCells.addEventListener("click", () => applySheetOperation(core.operations.trimSheet, "已去除首尾空白。"));
  el.upperCase.addEventListener("click", () => applySheetOperation((sheet) => core.operations.transformSheetCase(sheet, "upper"), "已转换为大写。"));
  el.lowerCase.addEventListener("click", () => applySheetOperation((sheet) => core.operations.transformSheetCase(sheet, "lower"), "已转换为小写。"));
  el.capitalizeCase.addEventListener("click", () => applySheetOperation((sheet) => core.operations.transformSheetCase(sheet, "capitalize"), "已执行首字母大写。"));
  el.splitMerges.addEventListener("click", () => {
    if (!getCurrentMergeCount()) {
      setStatus("当前工作表没有需要拆分的合并单元格。", "bad");
      return;
    }
    applySheetOperation(core.operations.expandMergedCells, "已拆分合并单元格并填充区域内容。");
  });

  el.replaceAll.addEventListener("click", () => {
    if (!el.replaceFind.value) {
      setStatus("请输入要查找的文本。", "bad");
      return;
    }
    applySheetOperation(
      (sheet) => core.operations.replaceAllInSheet(sheet, el.replaceFind.value, el.replaceWith.value),
      "已完成全部替换。"
    );
  });

  el.pagePrev.addEventListener("click", () => {
    state.editorPage = Math.max(1, state.editorPage - 1);
    renderTable();
    renderOutput();
  });

  el.pageNext.addEventListener("click", () => {
    const pageInfo = getEditorPageInfo();
    state.editorPage = Math.min(pageInfo.pageCount, state.editorPage + 1);
    renderTable();
    renderOutput();
  });

  el.pageSize.addEventListener("change", () => {
    state.editorPageSize = Number(el.pageSize.value) || 50;
    state.editorPage = 1;
    renderTable();
    renderOutput();
  });

  bindOptionEvents();
  bindEditorEvents();

  el.copyOutput.addEventListener("click", async () => {
    if (state.targetFormat === "excel") {
      setStatus("Excel 为二进制格式，请直接下载。", "bad");
      return;
    }
    try {
      const result = serializeFullOutput();
      await navigator.clipboard.writeText(result.text);
      setStatus("输出内容已复制到剪贴板。", "good");
    } catch (error) {
      setStatus(`复制失败: ${error.message}`, "bad");
    }
  });

  el.downloadOutput.addEventListener("click", () => {
    const result = serializeFullOutput();
    const base = safeBaseName(state.document.filename || currentSheet().name || "table-export");
    const blob = new Blob([result.kind === "binary" ? result.data : result.text], { type: result.mime });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `${base}.${result.extension}`;
    anchor.click();
    URL.revokeObjectURL(url);
    setStatus(`已生成 ${anchor.download}。`, "good");
  });
}

function bindOptionEvents() {
  const sync = () => {
    state.outputOptions.markdown = {
      pretty: el.markdownPretty.checked,
      align: el.markdownAlign.value,
      escapeMarkdown: el.markdownEscape.checked,
      lineNumbers: el.markdownLines.checked,
      boldFirstColumn: el.markdownBoldFirstColumn.checked,
      multiline: el.markdownMultiline.value,
    };
    state.outputOptions.sql = {
      tableName: el.sqlTableName.value || "converted_table",
    };
    renderOutput();
  };

  [
    el.markdownPretty,
    el.markdownAlign,
    el.markdownEscape,
    el.markdownLines,
    el.markdownBoldFirstColumn,
    el.markdownMultiline,
    el.sqlTableName,
  ].forEach((node) => node.addEventListener("change", sync));
  el.sqlTableName.addEventListener("input", sync);
}

function bindEditorEvents() {
  el.tableEditor.addEventListener("input", (event) => {
    const target = event.target;
    if (!(target instanceof HTMLTextAreaElement)) {
      return;
    }
    autoGrow(target);
    const headerIndex = target.dataset.headerIndex;
    const cellRow = target.dataset.cellRow;
    const cellCol = target.dataset.cellCol;
    if (headerIndex !== undefined) {
      currentSheet().columns[Number(headerIndex)] = target.value;
      syncVisibleColumnWidths(Number(headerIndex));
    }
    if (cellRow !== undefined && cellCol !== undefined) {
      currentSheet().rows[Number(cellRow)][Number(cellCol)] = target.value;
      syncVisibleColumnWidths(Number(cellCol));
    }
    renderMeta();
    renderOutput();
  });

  el.tableEditor.addEventListener("click", (event) => {
    const target = event.target;
    if (!(target instanceof HTMLElement)) {
      return;
    }
    if (target.dataset.deleteRow !== undefined) {
      withActiveSheet((sheet) => {
        sheet.rows.splice(Number(target.dataset.deleteRow), 1);
      }, "已删除一行。", { invalidateMerges: true });
      return;
    }
    if (target.dataset.deleteCol !== undefined) {
      withActiveSheet((sheet) => {
        const index = Number(target.dataset.deleteCol);
        sheet.columns.splice(index, 1);
        sheet.rows.forEach((row) => row.splice(index, 1));
      }, "已删除一列。", { invalidateMerges: true });
    }
  });
}

function resolveImportFormat(filename, options = {}) {
  if (state.sourceFormat !== "auto") {
    return state.sourceFormat;
  }
  const detected = core.detectFormatFromFilename(filename);
  if (detected) {
    return detected;
  }
  if (options.strictAuto) {
    throw new Error(`无法自动识别 ${filename} 的格式，请先选择源格式。`);
  }
  return "csv";
}

async function loadDocumentFromFile(file, options = {}) {
  const format = resolveImportFormat(file.name, options);
  let documentModel;
  if (format === "excel") {
    documentModel = core.importExcel(await file.arrayBuffer(), file.name, {
      mergeMode: state.importOptions.excelMergeMode,
    });
  } else if (format === "word") {
    documentModel = await core.importWord(await file.arrayBuffer(), file.name);
  } else if (format === "powerpoint") {
    documentModel = await core.importPowerPoint(await file.arrayBuffer(), file.name);
  } else if (format === "pdf") {
    documentModel = await core.importPdf(await file.arrayBuffer(), file.name, {
      ocrProfile: state.importOptions.ocrProfile,
    });
  } else if (format === "image") {
    documentModel = await core.importImage(file, file.name, {
      ocrProfile: state.importOptions.ocrProfile,
    });
  } else {
    documentModel = core.parseText(await file.text(), format, {
      filename: file.name,
      sheetName: baseName(file.name),
    });
  }
  return { documentModel, format };
}

async function importFile(file) {
  try {
    const previewFormat = resolveImportFormat(file.name);
    if (previewFormat === "pdf") {
      setStatus(`正在使用 ${formatOcrProfile(state.importOptions.ocrProfile)} 识别 ${file.name}。文本页直接提取，扫描页会做本地增强和多轮 OCR。`, "");
    } else if (previewFormat === "image") {
      setStatus(`正在使用 ${formatOcrProfile(state.importOptions.ocrProfile)} 识别 ${file.name}。会先做本地图像增强，再进行多轮 OCR。`, "");
    }
    const { documentModel, format } = await loadDocumentFromFile(file);
    state.document = documentModel;
    if (["word", "powerpoint", "pdf", "image"].includes(format)) {
      state.targetFormat = "markdown";
    }
    state.editorPage = 1;
    setStatus(buildImportStatus(file.name, format), "good");
    renderAll();
  } catch (error) {
    setStatus(`导入失败: ${error.message}`, "bad");
  }
}

function parseTextInput() {
  try {
    if (["word", "powerpoint", "pdf", "image"].includes(state.sourceFormat)) {
      setStatus("Word / PowerPoint / PDF / 图片 OCR 仅支持通过文件上传导入。", "bad");
      return;
    }
    state.document = core.parseText(el.rawInput.value, state.sourceFormat, {
      sheetName: "Pasted Table",
      filename: "pasted-data",
    });
    state.editorPage = 1;
    setStatus("已解析粘贴内容。", "good");
    renderAll();
  } catch (error) {
    setStatus(`解析失败: ${error.message}`, "bad");
  }
}

function currentSheet() {
  return state.document.sheets[state.document.activeSheet];
}

function withActiveSheet(mutator, message, options = {}) {
  const next = core.cloneDocument(state.document);
  const sheet = next.sheets[next.activeSheet];
  mutator(sheet);
  const mergesCleared = options.invalidateMerges ? clearSheetMerges(sheet) : false;
  state.document = core.normalizeDocument(next);
  if (message) {
    const suffix = mergesCleared ? " 原有合并区域已清除，以避免结构错位。" : "";
    setStatus(`${message}${suffix}`, "good");
  }
  renderAll();
}

function applySheetOperation(operation, message) {
  const previousMergeCount = getCurrentMergeCount();
  withActiveSheet((sheet) => {
    const result = operation(sheet);
    sheet.name = result.name;
    sheet.columns = result.columns;
    sheet.rows = result.rows;
    sheet.merges = result.merges || [];
  }, message);
  const currentMergeCount = getCurrentMergeCount();
  if (previousMergeCount > 0 && currentMergeCount === 0 && !message.includes("拆分合并单元格")) {
    setStatus(`${message} 原有合并区域已重置。`, "good");
  }
}

function renderAll() {
  state.document = core.normalizeDocument(state.document);
  clampEditorPage();
  renderStep3Panel();
  renderDocumentMode();
  renderBatchPanel();
  renderMeta();
  renderSheetControls();
  renderMergeControls();
  renderTable();
  renderOutput();
}

function renderMeta() {
  const sheet = currentSheet();
  const rowLabel = isMarkdownDocument() ? "Lines" : "Rows";
  const stats = [
    { label: "Source", value: state.document.sourceFormat || "manual" },
    { label: "Sheets", value: String(state.document.sheets.length) },
    { label: rowLabel, value: String(sheet.rows.length) },
    { label: "Columns", value: String(sheet.columns.length) },
    { label: "Merged", value: String(sheet.merges?.length || 0) },
  ];
  el.metaGrid.innerHTML = stats
    .map(
      (item) =>
        `<div class="meta-card"><span>${escapeHtml(item.label)}</span><strong>${escapeHtml(item.value)}</strong></div>`
    )
    .join("");
}

function renderSheetControls() {
  el.sheetSelect.innerHTML = state.document.sheets
    .map(
      (sheet, index) =>
        `<option value="${index}">${escapeHtml(`${index + 1}. ${sheet.name}`)}</option>`
    )
    .join("");
  el.sheetSelect.value = String(state.document.activeSheet);
  el.sheetName.value = currentSheet().name;
  const markdownDocument = isMarkdownDocument();
  el.sheetSelect.disabled = markdownDocument;
  el.sheetName.disabled = markdownDocument;
  el.addSheet.disabled = markdownDocument;
  el.duplicateSheet.disabled = markdownDocument;
  el.deleteSheet.disabled = markdownDocument;
}

function renderStep3Panel() {
  const collapsed = state.step3Collapsed;
  el.step3Panel.classList.toggle("is-collapsed", collapsed);
  el.step3Body.hidden = collapsed;
  el.step3Toggle.textContent = collapsed ? "展开编辑区" : "折叠编辑区";
  el.step3Toggle.setAttribute("aria-expanded", String(!collapsed));
}

function renderMergeControls() {
  if (isMarkdownDocument()) {
    el.mergeSummary.textContent = "Markdown 文档模式不涉及合并单元格处理。";
    el.splitMerges.disabled = true;
    return;
  }
  const mergeCount = getCurrentMergeCount();
  if (mergeCount) {
    el.mergeSummary.textContent = `当前工作表检测到 ${mergeCount} 个合并区域。编辑网格默认仅保留左上角值；点击右侧可拆分并把内容填充到区域内所有子单元格。`;
  } else {
    el.mergeSummary.textContent = "当前工作表没有待拆分的合并单元格。";
  }
  el.splitMerges.disabled = mergeCount === 0;
}

function renderTable() {
  const sheet = currentSheet();
  const markdownDocument = isMarkdownDocument();
  const pageInfo = getEditorPageInfo();
  const visibleRows = sheet.rows.slice(pageInfo.start, pageInfo.end);
  const columnWidths = computeVisibleColumnWidths(sheet, visibleRows);
  const head = sheet.columns
    .map(
      (column, index) =>
        `<th><div class="header-cell"><textarea data-header-index="${index}" rows="1"${markdownDocument ? " readonly" : ""}>${escapeHtml(column)}</textarea>${markdownDocument ? "" : `<button class="tiny-button" data-delete-col="${index}" title="删除列">×</button>`}</div></th>`
    )
    .join("");

  const body = visibleRows.length
    ? visibleRows
        .map(
          (row, offset) => {
            const rowIndex = pageInfo.start + offset;
            return `<tr><th class="row-head"><div class="row-actions"><span class="row-index">${rowIndex + 1}</span><button class="tiny-button" data-delete-row="${rowIndex}" title="删除行">×</button></div></th>${row
              .map(
                (cell, columnIndex) =>
                  `<td><div class="cell-wrap"><textarea class="cell-input" data-cell-row="${rowIndex}" data-cell-col="${columnIndex}" rows="1">${escapeHtml(cell)}</textarea></div></td>`
              )
              .join("")}</tr>`;
          }
        )
        .join("")
    : `<tr><td colspan="${sheet.columns.length + 1}" class="cell-wrap">${markdownDocument ? "当前没有 Markdown 行，点击“新增行”开始编辑。" : "当前没有数据行，点击“新增行”开始编辑。"}</td></tr>`;

  const colgroup = `<colgroup><col class="row-number-col" style="width: 92px;" />${columnWidths
    .map((width, index) => `<col data-col-index="${index}" style="width: ${width}px;" />`)
    .join("")}</colgroup>`;

  el.tableEditor.innerHTML = `<div class="table-scroll"><table class="editor-table">${colgroup}<thead><tr><th class="row-head">#</th>${head}</tr></thead><tbody>${body}</tbody></table></div>`;
  el.tableEditor.querySelectorAll("textarea").forEach((node) => autoGrow(node));
  renderPager(pageInfo);
}

function renderOutput() {
  const markdownDocument = isMarkdownDocument();
  el.markdownControls.classList.toggle("hidden", state.targetFormat !== "markdown" || markdownDocument);
  el.sqlControls.classList.toggle("hidden", state.targetFormat !== "sql" || markdownDocument);
  el.outputNote.textContent = markdownDocument
    ? "Word / PowerPoint 文档当前仅支持导出为 `.md`；预览、复制和下载输出的都是完整 Markdown 文本。"
    : "输出预览会随着编辑实时刷新；Excel 导出显示摘要，点击下载生成 `.xlsx`。";

  const preview = buildPreviewOutput();
  const result = preview.result;
  if (result.kind === "binary") {
    const sheet = currentSheet();
    el.outputPreview.value = [
      "Excel workbook preview",
      `- sheets: ${state.document.sheets.length}`,
      `- current sheet: ${sheet.name}`,
      `- rows: ${sheet.rows.length}`,
      `- columns: ${sheet.columns.length}`,
      "",
      "点击“下载文件”生成 .xlsx",
    ].join("\n");
  } else {
    el.outputPreview.value = preview.note ? `${preview.note}\n\n${result.text}` : result.text;
  }

  el.copyOutput.disabled = state.targetFormat === "excel";
}

function serializeFullOutput() {
  return core.serializeDocument(state.document, state.targetFormat, state.outputOptions);
}

function buildPreviewOutput() {
  if (isMarkdownDocument()) {
    return {
      note: "",
      result: serializeFullOutput(),
    };
  }
  const sheet = currentSheet();
  const cells = sheet.rows.length * sheet.columns.length;
  const isLargeSheet = sheet.rows.length > LARGE_SHEET_ROW_THRESHOLD || cells > LARGE_SHEET_CELL_THRESHOLD;
  if (state.targetFormat === "excel" || !isLargeSheet) {
    return {
      note: "",
      result: serializeFullOutput(),
    };
  }

  const pageInfo = getEditorPageInfo();
  const previewDocument = core.cloneDocument(state.document);
  previewDocument.sheets[previewDocument.activeSheet].rows = previewDocument.sheets[
    previewDocument.activeSheet
  ].rows.slice(pageInfo.start, pageInfo.end);

  return {
    note: `预览已切换为当前编辑页，第 ${pageInfo.start + 1}-${pageInfo.end} 行，共 ${pageInfo.totalRows} 行。复制或下载仍会导出完整数据。`,
    result: core.serializeDocument(previewDocument, state.targetFormat, state.outputOptions),
  };
}

function clampEditorPage() {
  const pageInfo = getEditorPageInfo();
  state.editorPage = pageInfo.page;
}

function getEditorPageInfo() {
  const totalRows = currentSheet().rows.length;
  const pageSize = Math.max(1, state.editorPageSize);
  const pageCount = Math.max(1, Math.ceil(totalRows / pageSize));
  const page = Math.min(Math.max(state.editorPage, 1), pageCount);
  const start = totalRows ? (page - 1) * pageSize : 0;
  const end = totalRows ? Math.min(start + pageSize, totalRows) : 0;
  return { page, pageCount, pageSize, start, end, totalRows };
}

function renderPager(pageInfo) {
  if (!pageInfo.totalRows) {
    el.pageSummary.textContent = "当前工作表没有数据行。";
  } else {
    el.pageSummary.textContent = `显示第 ${pageInfo.start + 1}-${pageInfo.end} 行，共 ${pageInfo.totalRows} 行，第 ${pageInfo.page} / ${pageInfo.pageCount} 页。`;
  }
  el.pagePrev.disabled = pageInfo.page <= 1;
  el.pageNext.disabled = pageInfo.page >= pageInfo.pageCount;
  el.pageSize.value = String(state.editorPageSize);
}

function computeVisibleColumnWidths(sheet, visibleRows) {
  return sheet.columns.map((column, columnIndex) => {
    let width = measureEditorTextWidth(column) + EDITOR_COLUMN_PADDING + EDITOR_HEADER_EXTRA_WIDTH;
    visibleRows.forEach((row) => {
      width = Math.max(width, measureEditorTextWidth(row[columnIndex] || "") + EDITOR_COLUMN_PADDING);
    });
    return Math.max(EDITOR_MIN_COLUMN_WIDTH, Math.min(EDITOR_MAX_COLUMN_WIDTH, Math.ceil(width)));
  });
}

function buildImportStatus(filename, format) {
  if (format === "word") {
    return `已导入 ${filename}，并转换为 Markdown 文档。`;
  }
  if (format === "powerpoint") {
    return `已导入 ${filename}，并提取幻灯片内容生成 Markdown 文档。`;
  }
  if (format === "pdf") {
    return `已导入 ${filename}，并提取 PDF 内容生成 Markdown。当前使用 ${formatOcrProfile(state.importOptions.ocrProfile)}。`;
  }
  if (format === "image") {
    return `已导入 ${filename}，并通过本地 OCR 提取图片文字生成 Markdown。当前使用 ${formatOcrProfile(state.importOptions.ocrProfile)}。`;
  }
  const mergeCount = state.document.sheets.reduce(
    (total, sheet) => total + (Array.isArray(sheet.merges) ? sheet.merges.length : 0),
    0
  );
  if (format !== "excel") {
    return `已导入 ${filename}。`;
  }
  if (state.importOptions.excelMergeMode === "expand") {
    return mergeCount
      ? `已导入 ${filename}，并自动拆分 ${mergeCount} 个合并区域。`
      : `已导入 ${filename}，并按“拆分填充”策略处理了合并单元格。`;
  }
  if (mergeCount === 0) {
    return `已导入 ${filename}。`;
  }
  return `已导入 ${filename}，检测到 ${mergeCount} 个合并区域，可在 Step 3 手动拆分。`;
}

function getCurrentMergeCount() {
  return Array.isArray(currentSheet().merges) ? currentSheet().merges.length : 0;
}

function clearSheetMerges(sheet) {
  if (!Array.isArray(sheet.merges) || !sheet.merges.length) {
    return false;
  }
  sheet.merges = [];
  return true;
}

function renderBatchPanel() {
  const total = state.batchFiles.length;
  const completed = state.batchResults.filter((item) => item.status === "ok" || item.status === "bad").length;
  const successCount = state.batchResults.filter((item) => item.status === "ok").length;
  const failureCount = state.batchResults.filter((item) => item.status === "bad").length;

  if (!total) {
    el.batchSummary.textContent = "等待选择多个文件。";
  } else if (state.batchRunning) {
    el.batchSummary.textContent = `正在批量转换 Markdown，共 ${total} 个文件，已完成 ${completed} / ${total} 个。`;
  } else if (state.batchResults.length) {
    el.batchSummary.textContent = `本次批量转换共处理 ${total} 个文件，成功 ${successCount} 个，失败 ${failureCount} 个。${state.batchZipBlob ? ` 可直接下载 ${state.batchZipName}。` : ""}`;
  } else {
    el.batchSummary.textContent = `已选择 ${total} 个文件。点击“开始批量转换”后，会为每个文件单独生成一个 .md，并打包下载。`;
  }

  el.batchConvert.disabled = !total || state.batchRunning;
  el.batchDownload.disabled = !state.batchZipBlob || state.batchRunning;
  el.batchClear.disabled = (!total && !state.batchResults.length && !state.batchZipBlob) || state.batchRunning;
  el.batchFileInput.disabled = state.batchRunning;

  if (!state.batchResults.length) {
    el.batchResults.innerHTML = `<div class="batch-empty">支持 Excel / CSV / TSV / JSON / Markdown Table / HTML / XML / SQL / Word / PowerPoint / PDF / PNG-JPG 图片 OCR。批量模式不会覆盖上方当前编辑中的单文件内容。</div>`;
    return;
  }

  el.batchResults.innerHTML = state.batchResults
    .map((item) => {
      const badgeLabel = item.status === "ok" ? "成功" : item.status === "bad" ? "失败" : "处理中";
      const badgeClass = item.status === "ok" ? "ok" : item.status === "bad" ? "bad" : "pending";
      const output = item.outputName ? `<div class="batch-output">输出: ${escapeHtml(item.outputName)}</div>` : "";
      const detail = item.detail ? `<div class="batch-detail">${escapeHtml(item.detail)}</div>` : "";
      return `<div class="batch-item"><div class="batch-badge ${badgeClass}">${badgeLabel}</div><div class="batch-main"><div class="batch-title">${escapeHtml(item.inputName)}</div>${output}${detail}</div></div>`;
    })
    .join("");
}

async function runBatchMarkdownConversion() {
  if (!state.batchFiles.length) {
    setStatus("请先选择要批量转换的文件。", "bad");
    renderBatchPanel();
    return;
  }
  if (!window.JSZip) {
    setStatus("批量打包依赖未加载，无法生成 ZIP。", "bad");
    return;
  }

  state.batchRunning = true;
  state.batchZipBlob = null;
  state.batchZipName = "";
  state.batchResults = state.batchFiles.map((file) => ({
    inputName: file.name,
    status: "pending",
    detail: "等待转换",
  }));
  renderBatchPanel();

  const zip = new window.JSZip();
  const usedOutputNames = new Set();
  const reportLines = [
    "Vault Table Convert Batch Markdown",
    `Generated: ${new Date().toLocaleString("zh-CN", { hour12: false })}`,
    "",
  ];
  let successCount = 0;
  let failureCount = 0;

  try {
    for (let index = 0; index < state.batchFiles.length; index += 1) {
      const file = state.batchFiles[index];
      state.batchResults[index] = {
        inputName: file.name,
        status: "pending",
        detail: "正在转换...",
      };
      renderBatchPanel();

      try {
        const { documentModel, format } = await loadDocumentFromFile(file, { strictAuto: true });
        const result = core.serializeDocument(documentModel, "markdown", state.outputOptions);
        const outputName = uniqueBatchOutputName(`${baseName(file.name)}.md`, usedOutputNames);
        zip.file(outputName, result.text);
        state.batchResults[index] = {
          inputName: file.name,
          outputName,
          status: "ok",
          detail: buildBatchResultDetail(documentModel, format),
        };
        reportLines.push(`[OK] ${file.name} -> ${outputName} (${format})`);
        successCount += 1;
      } catch (error) {
        state.batchResults[index] = {
          inputName: file.name,
          status: "bad",
          detail: error.message || "转换失败",
        };
        reportLines.push(`[ERROR] ${file.name}: ${error.message}`);
        failureCount += 1;
      }
      renderBatchPanel();
    }

    if (!successCount) {
      setStatus("批量转换未成功生成任何 Markdown 文件。", "bad");
      return;
    }

    reportLines.push("");
    reportLines.push(`Summary: success=${successCount}, failed=${failureCount}`);
    zip.file("batch-report.txt", reportLines.join("\n"));
    state.batchZipBlob = await zip.generateAsync({ type: "blob" });
    state.batchZipName = buildBatchZipName();
    setStatus(`批量转换完成，成功 ${successCount} 个，失败 ${failureCount} 个。`, "good");
  } catch (error) {
    state.batchZipBlob = null;
    state.batchZipName = "";
    setStatus(`批量转换失败: ${error.message}`, "bad");
  } finally {
    state.batchRunning = false;
    renderBatchPanel();
  }
}

function downloadBatchZip() {
  if (!state.batchZipBlob || !state.batchZipName) {
    setStatus("当前没有可下载的批量结果。", "bad");
    return;
  }
  const url = URL.createObjectURL(state.batchZipBlob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = state.batchZipName;
  anchor.click();
  URL.revokeObjectURL(url);
  setStatus(`已生成 ${state.batchZipName}。`, "good");
}

function clearBatchConversion() {
  state.batchFiles = [];
  state.batchResults = [];
  state.batchZipBlob = null;
  state.batchZipName = "";
  state.batchRunning = false;
  el.batchFileInput.value = "";
  renderBatchPanel();
}

function buildBatchResultDetail(documentModel, format) {
  if (documentModel.contentKind === "markdown") {
    const lineCount = documentModel.sheets[documentModel.activeSheet].rows.length;
    return `${formatSourceLabel(format)} -> 已生成 Markdown 文档，共 ${lineCount} 行。`;
  }
  const activeSheet = documentModel.sheets[documentModel.activeSheet];
  return `${formatSourceLabel(format)} -> ${documentModel.sheets.length} 个工作表，当前表 ${activeSheet.rows.length} 行 ${activeSheet.columns.length} 列。`;
}

function formatSourceLabel(format) {
  const mapping = {
    auto: "自动识别",
    excel: "Excel",
    word: "Word",
    powerpoint: "PowerPoint",
    pdf: "PDF",
    image: "Image OCR",
    csv: "CSV",
    tsv: "TSV",
    json: "JSON",
    markdown: "Markdown Table",
    html: "HTML",
    xml: "XML",
    sql: "SQL",
  };
  return mapping[format] || format;
}

function formatOcrProfile(profile) {
  const mapping = {
    accurate: "高精度 OCR",
    balanced: "均衡 OCR",
    table: "表格/截图 OCR",
    sparse: "散排 OCR",
  };
  return mapping[profile] || "高精度 OCR";
}

function uniqueBatchOutputName(filename, usedNames) {
  const extensionMatch = filename.match(/(\.[^.]+)$/);
  const extension = extensionMatch ? extensionMatch[1] : "";
  const stem = extension ? filename.slice(0, -extension.length) : filename;
  let candidate = filename;
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    candidate = `${stem}_${counter}${extension}`;
    counter += 1;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

function buildBatchZipName() {
  const now = new Date();
  const pad = (value) => String(value).padStart(2, "0");
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}-${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
  return `vault-markdown-batch-${stamp}.zip`;
}

function renderDocumentMode() {
  const markdownDocument = isMarkdownDocument();
  if (markdownDocument) {
    state.targetFormat = "markdown";
  }
  el.targetFormat.disabled = markdownDocument;
  el.targetFormat.value = state.targetFormat;

  [
    el.addColumn,
    el.transpose,
    el.deleteEmpty,
    el.dedupe,
    el.trimCells,
    el.upperCase,
    el.lowerCase,
    el.capitalizeCase,
  ].forEach((button) => {
    button.disabled = markdownDocument;
  });
}

function isMarkdownDocument() {
  return state.document.contentKind === "markdown";
}

function syncVisibleColumnWidths(targetIndex) {
  const table = el.tableEditor.querySelector(".editor-table");
  if (!table) {
    return;
  }

  const pageInfo = getEditorPageInfo();
  const visibleRows = currentSheet().rows.slice(pageInfo.start, pageInfo.end);
  const widths = computeVisibleColumnWidths(currentSheet(), visibleRows);
  const applyIndexes = targetIndex === undefined ? widths.map((_, index) => index) : [targetIndex];

  applyIndexes.forEach((columnIndex) => {
    const col = table.querySelector(`col[data-col-index="${columnIndex}"]`);
    if (col) {
      col.style.width = `${widths[columnIndex]}px`;
    }
    table
      .querySelectorAll(`textarea[data-cell-col="${columnIndex}"], textarea[data-header-index="${columnIndex}"]`)
      .forEach((node) => autoGrow(node));
  });
}

function measureEditorTextWidth(value) {
  const canvas = measureEditorTextWidth.canvas || (measureEditorTextWidth.canvas = document.createElement("canvas"));
  const context = canvas.getContext("2d");
  const sample = el.tableEditor.querySelector(".cell-input, .header-cell textarea");
  const style = sample ? getComputedStyle(sample) : getComputedStyle(document.body);
  context.font = `${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
  return normalizeMeasurementLines(String(value))
    .reduce((max, line) => Math.max(max, context.measureText(line).width), 0);
}

function normalizeMeasurementLines(value) {
  const lines = value.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
  return lines.length ? lines : [""];
}

function syncOptionInputs() {
  el.markdownAlign.value = state.outputOptions.markdown.align;
  el.markdownMultiline.value = state.outputOptions.markdown.multiline;
  el.markdownPretty.checked = state.outputOptions.markdown.pretty;
  el.markdownEscape.checked = state.outputOptions.markdown.escapeMarkdown;
  el.markdownLines.checked = state.outputOptions.markdown.lineNumbers;
  el.markdownBoldFirstColumn.checked = state.outputOptions.markdown.boldFirstColumn;
  el.sqlTableName.value = state.outputOptions.sql.tableName;
}

function setStatus(message, tone) {
  el.status.textContent = message;
  el.status.className = `status${tone ? ` ${tone}` : ""}`;
}

function autoGrow(node) {
  node.style.height = "0px";
  node.style.height = `${Math.max(48, node.scrollHeight)}px`;
}

function baseName(filename) {
  return safeBaseName(filename.replace(/\.[^.]+$/, ""));
}

function safeBaseName(value) {
  return value.replace(/[\\/:*?"<>|]+/g, "_").trim() || "table-export";
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}
