(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory(
      require("xlsx"),
      require("jszip"),
      require("@xmldom/xmldom").DOMParser,
      require("tesseract.js"),
      require("path"),
      require("url")
    );
  } else {
    root.TableConvertCore = factory(root.XLSX, root.JSZip, root.DOMParser, root.Tesseract);
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function (XLSX, JSZip, DOMParserImpl, Tesseract, pathModule, urlModule) {
  if (!XLSX) {
    throw new Error("XLSX dependency is required.");
  }

  const SOURCE_FORMATS = [
    { id: "auto", label: "Auto Detect" },
    { id: "excel", label: "Excel Workbook" },
    { id: "word", label: "Word (.docx)" },
    { id: "powerpoint", label: "PowerPoint (.pptx)" },
    { id: "pdf", label: "PDF (.pdf)" },
    { id: "image", label: "Image OCR (.png/.jpg/.jpeg/.webp/.bmp)" },
    { id: "csv", label: "CSV" },
    { id: "tsv", label: "TSV" },
    { id: "json", label: "JSON Array" },
    { id: "markdown", label: "Markdown Table" },
    { id: "html", label: "HTML Table" },
    { id: "xml", label: "XML Table" },
    { id: "sql", label: "Insert SQL" }
  ];

  const TARGET_FORMATS = [
    { id: "markdown", label: "Markdown" },
    { id: "csv", label: "CSV" },
    { id: "tsv", label: "TSV" },
    { id: "json", label: "JSON" },
    { id: "html", label: "HTML" },
    { id: "xml", label: "XML" },
    { id: "yaml", label: "YAML" },
    { id: "sql", label: "SQL" },
    { id: "excel", label: "Excel" }
  ];

  const DEFAULT_OUTPUT_OPTIONS = {
    markdown: {
      pretty: true,
      align: "left",
      escapeMarkdown: true,
      lineNumbers: false,
      boldFirstColumn: false,
      multiline: "br"
    },
    sql: {
      tableName: "converted_table"
    }
  };

  const OCR_LANGS = ["eng", "chi_sim"];
  const PDF_TEXT_MIN_LENGTH = 24;
  const PDF_RENDER_SCALE = 2;
  const OCR_PROFILE_DEFAULT = "accurate";
  const OCR_LOW_SCORE_THRESHOLD = 84;
  const OCR_LOW_CHAR_THRESHOLD = 18;
  const OCR_PSM = {
    AUTO: "3",
    SINGLE_BLOCK: "6",
    SINGLE_LINE: "7",
    SPARSE_TEXT: "11"
  };
  const OCR_PROFILE_SETTINGS = {
    balanced: {
      id: "balanced",
      label: "Balanced",
      maxLongSide: 2100,
      maxUpscale: 2.4,
      contrastBoost: 1.14,
      pdfRenderScale: 2.5,
      plans: [
        { variant: "normalized", psm: OCR_PSM.AUTO },
        { variant: "binary", psm: OCR_PSM.SINGLE_BLOCK }
      ],
      fallbackPlans: []
    },
    accurate: {
      id: "accurate",
      label: "Accurate",
      maxLongSide: 2600,
      maxUpscale: 3.2,
      contrastBoost: 1.24,
      pdfRenderScale: 3,
      plans: [
        { variant: "normalized", psm: OCR_PSM.AUTO },
        { variant: "binary", psm: OCR_PSM.SINGLE_BLOCK }
      ],
      fallbackPlans: [
        { variant: "binaryAlt", psm: OCR_PSM.AUTO },
        { variant: "original", psm: OCR_PSM.SPARSE_TEXT }
      ]
    },
    table: {
      id: "table",
      label: "Table",
      maxLongSide: 2500,
      maxUpscale: 3,
      contrastBoost: 1.28,
      pdfRenderScale: 3.1,
      plans: [
        { variant: "binary", psm: OCR_PSM.SINGLE_BLOCK },
        { variant: "normalized", psm: OCR_PSM.SINGLE_BLOCK }
      ],
      fallbackPlans: [
        { variant: "binaryAlt", psm: OCR_PSM.AUTO }
      ]
    },
    sparse: {
      id: "sparse",
      label: "Sparse",
      maxLongSide: 2300,
      maxUpscale: 2.8,
      contrastBoost: 1.18,
      pdfRenderScale: 2.8,
      plans: [
        { variant: "normalized", psm: OCR_PSM.SPARSE_TEXT },
        { variant: "original", psm: OCR_PSM.AUTO }
      ],
      fallbackPlans: [
        { variant: "binary", psm: OCR_PSM.AUTO }
      ]
    }
  };
  let pdfJsLoader = null;
  let ocrWorkerLoader = null;

  function cloneDocument(document) {
    return JSON.parse(JSON.stringify(document));
  }

  function resolveResourcePath(relativePath) {
    const normalized = normalizeCell(relativePath).replace(/\//g, pathModule?.sep || "/");
    if (!pathModule) {
      return normalized;
    }
    return pathModule.resolve(__dirname, normalized);
  }

  function resolveResourceUrl(relativePath) {
    const normalized = normalizeCell(relativePath).replace(/\\/g, "/").replace(/^\.?\//, "");
    if (typeof document !== "undefined" && document.baseURI) {
      return new URL(normalized, document.baseURI).href;
    }
    if (typeof location !== "undefined" && location.href) {
      return new URL(normalized, location.href).href;
    }
    if (pathModule && urlModule?.pathToFileURL) {
      return urlModule.pathToFileURL(resolveResourcePath(normalized)).href;
    }
    return normalized;
  }

  async function loadPdfLibrary() {
    if (!pdfJsLoader) {
      pdfJsLoader = (async () => {
        const isNode = Boolean(pathModule && urlModule?.pathToFileURL);
        const moduleUrl = isNode
          ? urlModule.pathToFileURL(resolveResourcePath("node_modules/pdfjs-dist/legacy/build/pdf.mjs")).href
          : resolveResourceUrl("node_modules/pdfjs-dist/build/pdf.mjs");
        const workerUrl = isNode
          ? urlModule.pathToFileURL(resolveResourcePath("node_modules/pdfjs-dist/legacy/build/pdf.worker.mjs")).href
          : resolveResourceUrl("node_modules/pdfjs-dist/build/pdf.worker.mjs");
        const pdfjs = await import(moduleUrl);
        if (pdfjs?.GlobalWorkerOptions) {
          pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
        }
        return pdfjs;
      })();
    }
    return pdfJsLoader;
  }

  function ensureOcrDependency() {
    if (!Tesseract || typeof Tesseract.createWorker !== "function") {
      throw new Error("Offline OCR engine is not available.");
    }
  }

  async function getOcrWorker(options) {
    ensureOcrDependency();
    if (!ocrWorkerLoader) {
      ocrWorkerLoader = (async () => {
        const workerOptions = {
          gzip: true
        };
        if (typeof options?.logger === "function") {
          workerOptions.logger = options.logger;
        }
        if (pathModule) {
          workerOptions.langPath = resolveResourcePath("ocr-data");
        } else {
          workerOptions.workerPath = resolveResourceUrl("node_modules/tesseract.js/dist/worker.min.js");
          workerOptions.corePath = resolveResourceUrl("node_modules/tesseract.js-core");
          workerOptions.langPath = resolveResourceUrl("ocr-data/");
        }
        const worker = await Tesseract.createWorker(OCR_LANGS, 1, workerOptions);
        if (typeof worker?.setParameters === "function") {
          await worker.setParameters({
            preserve_interword_spaces: "1"
          });
        }
        return worker;
      })();
    }
    return ocrWorkerLoader;
  }

  async function shutdown() {
    if (!ocrWorkerLoader) {
      return;
    }
    try {
      const worker = await ocrWorkerLoader;
      await worker?.terminate?.();
    } catch (error) {
      // Ignore OCR worker shutdown failures.
    } finally {
      ocrWorkerLoader = null;
    }
  }

  function toUint8Array(binary) {
    if (typeof Buffer !== "undefined" && typeof Buffer.isBuffer === "function" && Buffer.isBuffer(binary)) {
      return new Uint8Array(binary.buffer, binary.byteOffset, binary.byteLength);
    }
    if (binary instanceof Uint8Array) {
      return binary;
    }
    if (ArrayBuffer.isView(binary)) {
      return new Uint8Array(binary.buffer, binary.byteOffset, binary.byteLength);
    }
    if (binary instanceof ArrayBuffer) {
      return new Uint8Array(binary);
    }
    throw new Error("Binary input must be an ArrayBuffer, Uint8Array, or Buffer.");
  }

  function resolveOcrProfile(options) {
    const profileId = normalizeCell(options?.ocrProfile).trim().toLowerCase() || OCR_PROFILE_DEFAULT;
    return OCR_PROFILE_SETTINGS[profileId] || OCR_PROFILE_SETTINGS[OCR_PROFILE_DEFAULT];
  }

  function normalizeCell(value) {
    if (value === null || value === undefined) {
      return "";
    }
    if (typeof value === "string") {
      return value.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
    }
    if (value instanceof Date) {
      return value.toISOString();
    }
    if (typeof value === "object") {
      return JSON.stringify(value);
    }
    return String(value);
  }

  function clamp(value, min, max) {
    return Math.min(Math.max(Number(value) || 0, min), max);
  }

  function padRow(row, width) {
    const values = [];
    for (let index = 0; index < width; index += 1) {
      values.push(normalizeCell(Array.isArray(row) ? row[index] : ""));
    }
    return values;
  }

  function makeUniqueHeaders(rawHeaders, width) {
    const headers = [];
    const seen = new Map();
    for (let index = 0; index < width; index += 1) {
      const base = normalizeCell(rawHeaders[index]).trim() || `Column ${index + 1}`;
      const count = seen.get(base) || 0;
      seen.set(base, count + 1);
      headers.push(count ? `${base}_${count + 1}` : base);
    }
    return headers;
  }

  function normalizeMergeRange(merge, maxRows, maxCols) {
    if (!merge) {
      return null;
    }
    const lastRowIndex = Math.max(maxRows - 1, 0);
    const lastColIndex = Math.max(maxCols - 1, 0);
    const startRow = clamp(merge.startRow ?? merge.s?.r ?? 0, 0, lastRowIndex);
    const endRow = clamp(merge.endRow ?? merge.e?.r ?? startRow, startRow, lastRowIndex);
    const startCol = clamp(merge.startCol ?? merge.s?.c ?? 0, 0, lastColIndex);
    const endCol = clamp(merge.endCol ?? merge.e?.c ?? startCol, startCol, lastColIndex);
    if (startRow === endRow && startCol === endCol) {
      return null;
    }
    return { startRow, startCol, endRow, endCol };
  }

  function normalizeMerges(merges, maxRows, maxCols) {
    if (!Array.isArray(merges) || maxRows <= 0 || maxCols <= 0) {
      return [];
    }
    const seen = new Set();
    return merges.reduce((items, merge) => {
      const normalized = normalizeMergeRange(merge, maxRows, maxCols);
      if (!normalized) {
        return items;
      }
      const key = `${normalized.startRow}:${normalized.startCol}:${normalized.endRow}:${normalized.endCol}`;
      if (!seen.has(key)) {
        seen.add(key);
        items.push(normalized);
      }
      return items;
    }, []);
  }

  function fillMergedMatrixCells(matrix, merges) {
    const normalizedMatrix = Array.isArray(matrix)
      ? matrix.map((row) => (Array.isArray(row) ? row.slice() : []))
      : [];
    const height = Math.max(normalizedMatrix.length, 1);
    const width = Math.max(
      normalizedMatrix.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0),
      1
    );
    normalizeMerges(merges, height, width).forEach((merge) => {
      const topLeftValue = normalizedMatrix[merge.startRow]?.[merge.startCol] || "";
      for (let rowIndex = merge.startRow; rowIndex <= merge.endRow; rowIndex += 1) {
        if (!Array.isArray(normalizedMatrix[rowIndex])) {
          normalizedMatrix[rowIndex] = [];
        }
        for (let columnIndex = merge.startCol; columnIndex <= merge.endCol; columnIndex += 1) {
          normalizedMatrix[rowIndex][columnIndex] = topLeftValue;
        }
      }
    });
    return normalizedMatrix;
  }

  function normalizeSheet(sheet) {
    const rawColumns = Array.isArray(sheet?.columns) ? sheet.columns : [];
    const rawRows = Array.isArray(sheet?.rows) ? sheet.rows : [];
    const width = Math.max(
      rawColumns.length,
      rawRows.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0),
      1
    );
    const height = Math.max(rawRows.length + 1, 1);

    return {
      name: normalizeCell(sheet?.name).trim() || "Sheet1",
      columns: makeUniqueHeaders(rawColumns, width),
      rows: rawRows.map((row) => padRow(row, width)),
      merges: normalizeMerges(sheet?.merges, height, width)
    };
  }

  function createBlankSheet(name) {
    return normalizeSheet({
      name: name || "Sheet1",
      columns: ["Column 1"],
      rows: []
    });
  }

  function createEmptyDocument(name) {
    return {
      version: 1,
      contentKind: "table",
      sourceFormat: "manual",
      filename: "",
      activeSheet: 0,
      sheets: [createBlankSheet(name)]
    };
  }

  function normalizeDocument(document) {
    const rawSheets = Array.isArray(document?.sheets) && document.sheets.length
      ? document.sheets
      : [createBlankSheet("Sheet1")];
    const sheets = rawSheets.map(normalizeSheet);
    return {
      version: 1,
      contentKind: normalizeCell(document?.contentKind).trim() === "markdown" ? "markdown" : "table",
      sourceFormat: normalizeCell(document?.sourceFormat).trim() || "manual",
      filename: normalizeCell(document?.filename).trim(),
      activeSheet: clamp(document?.activeSheet ?? 0, 0, sheets.length - 1),
      sheets
    };
  }

  function createDocumentFromSheet(sheet, sourceFormat, filename) {
    return normalizeDocument({
      contentKind: "table",
      sourceFormat: sourceFormat || "manual",
      filename: filename || "",
      activeSheet: 0,
      sheets: [sheet]
    });
  }

  function createMarkdownDocument(markdown, sourceFormat, filename, sheetName) {
    const text = normalizeCell(markdown);
    const lines = text.length ? text.split("\n") : [];
    return normalizeDocument({
      contentKind: "markdown",
      sourceFormat: sourceFormat || "markdown",
      filename: filename || "",
      activeSheet: 0,
      sheets: [
        normalizeSheet({
          name: sheetName || "Document",
          columns: ["Markdown"],
          rows: lines.map((line) => [line])
        })
      ]
    });
  }

  function serializeMarkdownDocument(document) {
    const normalized = normalizeDocument(document);
    const sheet = normalized.sheets[normalized.activeSheet];
    return sheet.rows.map((row) => normalizeCell(row[0])).join("\n");
  }

  function getActiveSheet(document) {
    const normalized = normalizeDocument(document);
    return normalized.sheets[normalized.activeSheet];
  }

  function matrixToSheet(matrix, name, options) {
    const rows = Array.isArray(matrix) ? matrix : [];
    if (!rows.length) {
      return createBlankSheet(name);
    }
    const width = Math.max(
      rows.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0),
      1
    );
    const normalizedRows = rows.map((row) => padRow(row, width));
    if (options?.firstRowHeader !== false) {
      return normalizeSheet({
        name,
        columns: normalizedRows[0],
        rows: normalizedRows.slice(1),
        merges: options?.merges
      });
    }
    return normalizeSheet({
      name,
      columns: makeUniqueHeaders([], width),
      rows: normalizedRows
    });
  }

  function createDemoDocument() {
    return createDocumentFromSheet(
      normalizeSheet({
        name: "Ops Summary",
        columns: ["Team", "Month", "Tickets", "SLA %", "Owner"],
        rows: [
          ["Platform", "Jan", "182", "99.1", "Mina"],
          ["Security", "Jan", "64", "100", "Arun"],
          ["Platform", "Feb", "205", "98.4", "Mina"],
          ["Data", "Feb", "91", "97.8", "Lena"],
          ["Security", "Mar", "71", "100", "Arun"]
        ]
      }),
      "manual",
      "demo-table"
    );
  }

  function ensureOfficeParser() {
    if (!JSZip) {
      throw new Error("JSZip dependency is required for Word and PowerPoint import.");
    }
    if (!DOMParserImpl) {
      throw new Error("DOMParser dependency is required for Word and PowerPoint import.");
    }
  }

  function parseXmlDocument(source) {
    ensureOfficeParser();
    return new DOMParserImpl().parseFromString(source, "application/xml");
  }

  function getNodeLocalName(node) {
    return normalizeCell(node?.localName || node?.nodeName).replace(/^.*:/, "");
  }

  function getAttributeByLocalName(node, name) {
    if (!node?.attributes) {
      return "";
    }
    for (let index = 0; index < node.attributes.length; index += 1) {
      const attribute = node.attributes[index];
      if (getNodeLocalName(attribute) === name) {
        return normalizeCell(attribute.value);
      }
    }
    return "";
  }

  function getChildElements(node, localName) {
    const items = [];
    if (!node?.childNodes) {
      return items;
    }
    for (let index = 0; index < node.childNodes.length; index += 1) {
      const child = node.childNodes[index];
      if (child.nodeType === 1 && (!localName || getNodeLocalName(child) === localName)) {
        items.push(child);
      }
    }
    return items;
  }

  function getFirstChildElement(node, localName) {
    return getChildElements(node, localName)[0] || null;
  }

  function getDescendantElements(node, localName) {
    const items = [];
    if (!node) {
      return items;
    }
    const walker = [node];
    while (walker.length) {
      const current = walker.shift();
      if (!current?.childNodes) {
        continue;
      }
      for (let index = 0; index < current.childNodes.length; index += 1) {
        const child = current.childNodes[index];
        if (child.nodeType !== 1) {
          continue;
        }
        if (!localName || getNodeLocalName(child) === localName) {
          items.push(child);
        }
        walker.push(child);
      }
    }
    return items;
  }

  function collapseWhitespace(value) {
    return normalizeCell(value).replace(/\s+/g, " ").trim();
  }

  function joinMarkdownBlocks(blocks) {
    const lines = [];
    let previousType = "";
    blocks.forEach((block) => {
      if (!block) {
        return;
      }
      if (block.type === "blank") {
        if (lines.length && lines[lines.length - 1] !== "") {
          lines.push("");
        }
        previousType = "blank";
        return;
      }
      if (lines.length) {
        const joinTightly = block.type === "list" && previousType === "list";
        if (!joinTightly && lines[lines.length - 1] !== "") {
          lines.push("");
        }
      }
      lines.push(block.text);
      previousType = block.type;
    });
    return lines.join("\n").replace(/\n{3,}/g, "\n\n").trim();
  }

  function buildDocumentTitle(filename, fallback) {
    return normalizeCell(filename).replace(/\.[^.]+$/, "").trim() || fallback;
  }

  function cleanRecognizedText(text) {
    return normalizeCell(text)
      .replace(/\u00A0/g, " ")
      .split("\n")
      .map((line) => line.replace(/[ \t]+/g, " ").trim())
      .join("\n")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  function buildMarkdownDocumentText(title, blocks) {
    const content = cleanRecognizedText(Array.isArray(blocks) ? blocks.join("\n\n") : blocks);
    if (!content) {
      return `# ${title}`;
    }
    if (content.startsWith("# ")) {
      return content;
    }
    return `# ${title}\n\n${content}`;
  }

  function flushPdfLine(lines, value) {
    const text = collapseWhitespace(value);
    if (text) {
      lines.push(text);
    }
  }

  function extractPdfPageText(textContent) {
    const items = Array.isArray(textContent?.items) ? textContent.items : [];
    const lines = [];
    let currentLine = "";
    let currentY = null;
    let lastRight = 0;
    let lastHeight = 0;

    items.forEach((item) => {
      const rawText = normalizeCell(item?.str).replace(/\s+/g, " ").trim();
      if (!rawText) {
        if (item?.hasEOL) {
          flushPdfLine(lines, currentLine);
          currentLine = "";
          currentY = null;
          lastRight = 0;
          lastHeight = 0;
        }
        return;
      }

      const transform = Array.isArray(item.transform) ? item.transform : [];
      const x = Number(transform[4] || 0);
      const y = Number(transform[5] || 0);
      const height = Math.abs(Number(item.height || transform[0] || transform[3] || 0)) || 12;
      const needsNewLine =
        currentLine &&
        currentY !== null &&
        Math.abs(y - currentY) > Math.max(4, Math.min(height, lastHeight || height) * 0.6);

      if (needsNewLine) {
        flushPdfLine(lines, currentLine);
        currentLine = "";
      }

      const gap = x - lastRight;
      const needsSpace =
        currentLine &&
        gap > Math.max(3, height * 0.18) &&
        !/[\s\-\/\[(]$/.test(currentLine) &&
        !/^[,.;:!?%\]\)-]/.test(rawText);

      currentLine += `${needsSpace ? " " : ""}${rawText}`;
      currentY = y;
      lastHeight = height;
      lastRight = x + Math.max(Number(item.width) || 0, rawText.length * Math.max(height * 0.35, 5));

      if (item?.hasEOL) {
        flushPdfLine(lines, currentLine);
        currentLine = "";
        currentY = null;
        lastRight = 0;
        lastHeight = 0;
      }
    });

    flushPdfLine(lines, currentLine);
    return cleanRecognizedText(lines.join("\n"));
  }

  function canRasterizePdfPages() {
    return typeof document !== "undefined" || typeof OffscreenCanvas !== "undefined";
  }

  function createCanvasSurface(width, height) {
    const safeWidth = Math.max(1, Math.ceil(width));
    const safeHeight = Math.max(1, Math.ceil(height));
    if (typeof document !== "undefined") {
      const canvas = document.createElement("canvas");
      canvas.width = safeWidth;
      canvas.height = safeHeight;
      return canvas;
    }
    if (typeof OffscreenCanvas !== "undefined") {
      return new OffscreenCanvas(safeWidth, safeHeight);
    }
    throw new Error("Canvas surface is unavailable.");
  }

  function getCanvasContext2d(canvas) {
    const context = canvas.getContext("2d", { alpha: false, willReadFrequently: true });
    if (!context) {
      throw new Error("Canvas rendering context is unavailable.");
    }
    return context;
  }

  function isCanvasSurface(input) {
    return (
      (typeof HTMLCanvasElement !== "undefined" && input instanceof HTMLCanvasElement) ||
      (typeof OffscreenCanvas !== "undefined" && input instanceof OffscreenCanvas)
    );
  }

  async function decodeImageBitmapFromBlob(blob) {
    if (typeof createImageBitmap === "function") {
      return createImageBitmap(blob);
    }
    if (typeof document === "undefined") {
      throw new Error("Image decoding is unavailable.");
    }
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(blob);
      const image = new Image();
      image.onload = () => {
        URL.revokeObjectURL(url);
        resolve(image);
      };
      image.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error("Unable to decode the image for OCR."));
      };
      image.src = url;
    });
  }

  async function rasterizeImageForOcr(imageInput, profile) {
    if (pathModule) {
      return null;
    }
    let source = null;
    let width = 0;
    let height = 0;

    if (isCanvasSurface(imageInput)) {
      source = imageInput;
      width = imageInput.width;
      height = imageInput.height;
    } else if (
      (typeof Blob !== "undefined" && imageInput instanceof Blob) ||
      (typeof File !== "undefined" && imageInput instanceof File)
    ) {
      source = await decodeImageBitmapFromBlob(imageInput);
      width = source.width;
      height = source.height;
    } else {
      return null;
    }

    const longSide = Math.max(width, height, 1);
    const targetScale = Math.min(profile.maxUpscale, Math.max(1, profile.maxLongSide / longSide));
    const canvas = createCanvasSurface(width * targetScale, height * targetScale);
    const context = getCanvasContext2d(canvas);
    context.imageSmoothingEnabled = true;
    context.imageSmoothingQuality = "high";
    context.fillStyle = "#ffffff";
    context.fillRect(0, 0, canvas.width, canvas.height);
    context.drawImage(source, 0, 0, canvas.width, canvas.height);
    if (source && typeof source.close === "function") {
      source.close();
    }
    return canvas;
  }

  function percentileFromHistogram(histogram, total, percentile) {
    const target = Math.max(0, Math.min(total - 1, Math.floor(total * percentile)));
    let seen = 0;
    for (let index = 0; index < histogram.length; index += 1) {
      seen += histogram[index];
      if (seen > target) {
        return index;
      }
    }
    return histogram.length - 1;
  }

  function computeOtsuThreshold(histogram, total) {
    let sum = 0;
    for (let index = 0; index < histogram.length; index += 1) {
      sum += index * histogram[index];
    }

    let sumBackground = 0;
    let weightBackground = 0;
    let maxVariance = -1;
    let threshold = 128;

    for (let index = 0; index < histogram.length; index += 1) {
      weightBackground += histogram[index];
      if (!weightBackground) {
        continue;
      }
      const weightForeground = total - weightBackground;
      if (!weightForeground) {
        break;
      }
      sumBackground += index * histogram[index];
      const meanBackground = sumBackground / weightBackground;
      const meanForeground = (sum - sumBackground) / weightForeground;
      const variance = weightBackground * weightForeground * (meanBackground - meanForeground) ** 2;
      if (variance > maxVariance) {
        maxVariance = variance;
        threshold = index;
      }
    }
    return threshold;
  }

  function renderGrayscaleVariant(width, height, luminanceValues) {
    const canvas = createCanvasSurface(width, height);
    const context = getCanvasContext2d(canvas);
    const imageData = context.createImageData(width, height);
    for (let index = 0; index < luminanceValues.length; index += 1) {
      const offset = index * 4;
      const value = luminanceValues[index];
      imageData.data[offset] = value;
      imageData.data[offset + 1] = value;
      imageData.data[offset + 2] = value;
      imageData.data[offset + 3] = 255;
    }
    context.putImageData(imageData, 0, 0);
    return canvas;
  }

  function analyzeCanvasForOcr(canvas, profile) {
    const context = getCanvasContext2d(canvas);
    const imageData = context.getImageData(0, 0, canvas.width, canvas.height);
    const totalPixels = canvas.width * canvas.height;
    const grayscale = new Uint8ClampedArray(totalPixels);
    const histogram = new Uint32Array(256);
    let luminanceSum = 0;

    for (let offset = 0, pixelIndex = 0; offset < imageData.data.length; offset += 4, pixelIndex += 1) {
      const red = imageData.data[offset];
      const green = imageData.data[offset + 1];
      const blue = imageData.data[offset + 2];
      const alpha = imageData.data[offset + 3] / 255;
      const value = Math.round((0.299 * red + 0.587 * green + 0.114 * blue) * alpha + 255 * (1 - alpha));
      grayscale[pixelIndex] = value;
      histogram[value] += 1;
      luminanceSum += value;
    }

    const average = totalPixels ? luminanceSum / totalPixels : 255;
    const invert = average < 118;
    const lowSource = percentileFromHistogram(histogram, totalPixels, 0.02);
    const highSource = percentileFromHistogram(histogram, totalPixels, 0.98);
    const low = invert ? 255 - highSource : lowSource;
    const high = invert ? 255 - lowSource : highSource;
    const normalized = new Uint8ClampedArray(totalPixels);
    const normalizedHistogram = new Uint32Array(256);
    const range = Math.max(8, high - low);

    for (let index = 0; index < grayscale.length; index += 1) {
      let value = invert ? 255 - grayscale[index] : grayscale[index];
      value = ((value - low) * 255) / range;
      value = clamp(Math.round((value - 128) * profile.contrastBoost + 128), 0, 255);
      normalized[index] = value;
      normalizedHistogram[value] += 1;
    }

    const threshold = computeOtsuThreshold(normalizedHistogram, totalPixels);
    const secondaryThreshold = clamp(threshold + (threshold < 128 ? 10 : -10), 24, 232);
    const binary = new Uint8ClampedArray(totalPixels);
    const binaryAlt = new Uint8ClampedArray(totalPixels);

    for (let index = 0; index < normalized.length; index += 1) {
      binary[index] = normalized[index] > threshold ? 255 : 0;
      binaryAlt[index] = normalized[index] > secondaryThreshold ? 255 : 0;
    }

    return {
      original: canvas,
      normalized: renderGrayscaleVariant(canvas.width, canvas.height, normalized),
      binary: renderGrayscaleVariant(canvas.width, canvas.height, binary),
      binaryAlt: renderGrayscaleVariant(canvas.width, canvas.height, binaryAlt)
    };
  }

  async function buildOcrVariants(imageInput, options) {
    const profile = resolveOcrProfile(options);
    const rasterized = await rasterizeImageForOcr(imageInput, profile);
    if (!rasterized) {
      return {
        profile,
        variants: {
          original: imageInput
        }
      };
    }
    return {
      profile,
      variants: analyzeCanvasForOcr(rasterized, profile)
    };
  }

  function scoreOcrResult(text, confidence) {
    const normalized = cleanRecognizedText(text);
    const compact = normalized.replace(/\s+/g, "");
    const useful = (compact.match(/[A-Za-z0-9\u3400-\u9FFF]/g) || []).length;
    const punctuation = (compact.match(/[.,:;!?()\[\]{}<>\-_/\\+=%]/g) || []).length;
    const noise = Math.max(compact.length - useful - punctuation, 0);
    const lineCount = normalized ? normalized.split("\n").filter(Boolean).length : 0;
    return (Number(confidence) || 0) + useful * 0.24 + Math.min(lineCount, 12) * 1.2 - noise * 0.12;
  }

  function shouldRunFallbackOcr(bestResult, profile) {
    return (
      Array.isArray(profile.fallbackPlans) &&
      profile.fallbackPlans.length > 0 &&
      (
        !bestResult ||
        bestResult.score < OCR_LOW_SCORE_THRESHOLD ||
        bestResult.charCount < OCR_LOW_CHAR_THRESHOLD
      )
    );
  }

  async function renderPdfPageForOcr(page, scale) {
    const viewport = page.getViewport({ scale: scale || PDF_RENDER_SCALE });
    if (typeof document !== "undefined") {
      const canvas = createCanvasSurface(viewport.width, viewport.height);
      const context = getCanvasContext2d(canvas);
      await page.render({ canvasContext: context, viewport }).promise;
      return canvas;
    }
    if (typeof OffscreenCanvas !== "undefined") {
      const canvas = createCanvasSurface(viewport.width, viewport.height);
      const context = getCanvasContext2d(canvas);
      await page.render({ canvasContext: context, viewport }).promise;
      return canvas;
    }
    throw new Error("PDF OCR fallback requires a browser canvas environment.");
  }

  async function recognizeImageText(imageInput, options) {
    const worker = await getOcrWorker(options);
    const { profile, variants } = await buildOcrVariants(imageInput, options);
    const plans = profile.plans.slice();
    let bestResult = null;

    async function runPlans(planList) {
      for (const plan of planList) {
        const imageVariant = variants[plan.variant] || variants.normalized || variants.original || imageInput;
        await worker.setParameters({
          preserve_interword_spaces: "1",
          user_defined_dpi: String(options?.userDefinedDpi || 300),
          tessedit_pageseg_mode: plan.psm
        });
        const result = await worker.recognize(imageVariant, { rotateAuto: true });
        const text = cleanRecognizedText(result?.data?.text || "");
        const confidence = Number(result?.data?.confidence || 0);
        const score = scoreOcrResult(text, confidence);
        const candidate = {
          text,
          confidence,
          score,
          charCount: text.replace(/\s+/g, "").length
        };
        if (!bestResult || candidate.score > bestResult.score) {
          bestResult = candidate;
        }
      }
    }

    await runPlans(plans);
    if (shouldRunFallbackOcr(bestResult, profile)) {
      await runPlans(profile.fallbackPlans);
    }
    return cleanRecognizedText(bestResult?.text || "");
  }

  function markdownTableFromRows(rows) {
    if (!rows.length) {
      return "";
    }
    const sheet = matrixToSheet(rows, "Imported", { firstRowHeader: true });
    return serializeMarkdown(sheet, { ...DEFAULT_OUTPUT_OPTIONS.markdown, pretty: false });
  }

  function extractOfficeText(node) {
    if (!node) {
      return "";
    }
    if (node.nodeType === 3) {
      return normalizeCell(node.nodeValue);
    }
    if (node.nodeType !== 1) {
      return "";
    }
    const name = getNodeLocalName(node);
    if (name === "t" || name === "instrText") {
      return normalizeCell(node.textContent);
    }
    if (name === "tab") {
      return "\t";
    }
    if (name === "br" || name === "cr") {
      return "\n";
    }
    let text = "";
    for (let index = 0; index < node.childNodes.length; index += 1) {
      text += extractOfficeText(node.childNodes[index]);
    }
    return text;
  }

  function parseWordNumbering(numberingXml) {
    const result = {
      abstracts: new Map(),
      nums: new Map()
    };
    if (!numberingXml) {
      return result;
    }
    const document = parseXmlDocument(numberingXml);
    getDescendantElements(document, "abstractNum").forEach((abstractNum) => {
      const abstractId = getAttributeByLocalName(abstractNum, "abstractNumId");
      const levels = new Map();
      getChildElements(abstractNum, "lvl").forEach((levelNode) => {
        const level = getAttributeByLocalName(levelNode, "ilvl") || "0";
        const format = getAttributeByLocalName(getFirstChildElement(levelNode, "numFmt"), "val") || "bullet";
        levels.set(level, format);
      });
      result.abstracts.set(abstractId, levels);
    });
    getDescendantElements(document, "num").forEach((numNode) => {
      const numId = getAttributeByLocalName(numNode, "numId");
      const abstractRef = getAttributeByLocalName(getFirstChildElement(numNode, "abstractNumId"), "val");
      result.nums.set(numId, abstractRef);
    });
    return result;
  }

  function resolveWordListFormat(numberingMap, numId, level) {
    const abstractId = numberingMap.nums.get(numId);
    if (!abstractId) {
      return "bullet";
    }
    const levels = numberingMap.abstracts.get(abstractId);
    return levels?.get(level) || "bullet";
  }

  function getWordParagraphStyle(paragraph) {
    const properties = getFirstChildElement(paragraph, "pPr");
    return getAttributeByLocalName(getFirstChildElement(properties, "pStyle"), "val");
  }

  function getWordParagraphNumbering(paragraph) {
    const properties = getFirstChildElement(paragraph, "pPr");
    const numbering = getFirstChildElement(properties, "numPr");
    if (!numbering) {
      return null;
    }
    return {
      level: getAttributeByLocalName(getFirstChildElement(numbering, "ilvl"), "val") || "0",
      numId: getAttributeByLocalName(getFirstChildElement(numbering, "numId"), "val") || ""
    };
  }

  function convertWordParagraph(paragraph, numberingMap) {
    const rawText = extractOfficeText(paragraph).replace(/\u00A0/g, " ");
    const text = rawText.trim();
    if (!text) {
      return { type: "blank", text: "" };
    }
    const style = getWordParagraphStyle(paragraph);
    const headingMatch = style.match(/^Heading([1-6])$/i);
    if (headingMatch) {
      return { type: "block", text: `${"#".repeat(Number(headingMatch[1]))} ${text}` };
    }
    if (/^Title$/i.test(style)) {
      return { type: "block", text: `# ${text}` };
    }
    if (/^Subtitle$/i.test(style)) {
      return { type: "block", text: `## ${text}` };
    }
    const numbering = getWordParagraphNumbering(paragraph);
    if (numbering?.numId) {
      const format = resolveWordListFormat(numberingMap, numbering.numId, numbering.level);
      const marker = /decimal|letter|roman/i.test(format) ? "1." : "-";
      return {
        type: "list",
        text: `${"  ".repeat(Number(numbering.level) || 0)}${marker} ${text}`
      };
    }
    return { type: "paragraph", text };
  }

  function extractWordTableCellText(cell) {
    return getChildElements(cell, "p")
      .map((paragraph) => collapseWhitespace(extractOfficeText(paragraph)))
      .filter(Boolean)
      .join("<br>");
  }

  function convertWordTable(table) {
    const rows = getChildElements(table, "tr")
      .map((row) => getChildElements(row, "tc").map(extractWordTableCellText))
      .filter((row) => row.length);
    if (!rows.length) {
      return null;
    }
    return {
      type: "table",
      text: markdownTableFromRows(rows)
    };
  }

  async function importWord(binary, filename) {
    ensureOfficeParser();
    const zip = await JSZip.loadAsync(binary);
    const documentXml = await zip.file("word/document.xml")?.async("string");
    if (!documentXml) {
      throw new Error("No Word document.xml content was found.");
    }
    const numberingXml = await zip.file("word/numbering.xml")?.async("string");
    const numberingMap = parseWordNumbering(numberingXml || "");
    const document = parseXmlDocument(documentXml);
    const body = getDescendantElements(document, "body")[0];
    if (!body) {
      throw new Error("No Word document body was found.");
    }

    const blocks = [];
    getChildElements(body).forEach((node) => {
      const name = getNodeLocalName(node);
      if (name === "p") {
        blocks.push(convertWordParagraph(node, numberingMap));
      } else if (name === "tbl") {
        const table = convertWordTable(node);
        if (table) {
          blocks.push(table);
        }
      }
    });

    const markdown = joinMarkdownBlocks(blocks) || `# ${normalizeCell(filename).replace(/\.[^.]+$/, "") || "Document"}`;
    return createMarkdownDocument(markdown, "word", filename, normalizeCell(filename).replace(/\.[^.]+$/, "") || "Document");
  }

  function extractPowerPointParagraphs(shape) {
    return getDescendantElements(shape, "p")
      .map((paragraph) => collapseWhitespace(extractOfficeText(paragraph)))
      .filter(Boolean);
  }

  function extractPowerPointTableCellText(cell) {
    return getDescendantElements(cell, "p")
      .map((paragraph) => collapseWhitespace(extractOfficeText(paragraph)))
      .filter(Boolean)
      .join("<br>");
  }

  function convertPowerPointTable(table) {
    const rows = getChildElements(table, "tr")
      .map((row) => getChildElements(row, "tc").map(extractPowerPointTableCellText))
      .filter((row) => row.length);
    if (!rows.length) {
      return null;
    }
    return {
      type: "table",
      text: markdownTableFromRows(rows)
    };
  }

  function convertPowerPointSlide(slideXml, index) {
    const document = parseXmlDocument(slideXml);
    const spTree = getDescendantElements(document, "spTree")[0];
    if (!spTree) {
      return [{ type: "block", text: `# Slide ${index + 1}` }];
    }

    const blocks = [];
    let title = "";

    getChildElements(spTree).forEach((node) => {
      const name = getNodeLocalName(node);
      if (name === "sp") {
        const paragraphs = extractPowerPointParagraphs(node);
        if (!paragraphs.length) {
          return;
        }
        if (!title) {
          title = paragraphs.shift() || "";
        }
        paragraphs.forEach((paragraph) => {
          blocks.push({ type: "list", text: `- ${paragraph}` });
        });
        return;
      }
      if (name === "graphicFrame") {
        const table = getDescendantElements(node, "tbl")[0];
        const block = table ? convertPowerPointTable(table) : null;
        if (block) {
          blocks.push(block);
        }
      }
    });

    return [
      { type: "block", text: `# ${title || `Slide ${index + 1}`}` },
      ...blocks
    ];
  }

  async function importPowerPoint(binary, filename) {
    ensureOfficeParser();
    const zip = await JSZip.loadAsync(binary);
    const slideNames = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
      .sort((left, right) => Number(left.match(/\d+/)?.[0] || 0) - Number(right.match(/\d+/)?.[0] || 0));
    if (!slideNames.length) {
      throw new Error("No PowerPoint slide XML was found.");
    }

    const blocks = [];
    for (let index = 0; index < slideNames.length; index += 1) {
      const slideXml = await zip.file(slideNames[index])?.async("string");
      if (!slideXml) {
        continue;
      }
      blocks.push(...convertPowerPointSlide(slideXml, index));
    }

    const markdown = joinMarkdownBlocks(blocks) || `# ${normalizeCell(filename).replace(/\.[^.]+$/, "") || "Presentation"}`;
    return createMarkdownDocument(
      markdown,
      "powerpoint",
      filename,
      normalizeCell(filename).replace(/\.[^.]+$/, "") || "Presentation"
    );
  }

  async function importPdf(binary, filename, options) {
    const pdfjs = await loadPdfLibrary();
    const title = buildDocumentTitle(filename, "PDF Document");
    const ocrProfile = resolveOcrProfile(options);
    const cMapLocation = pathModule
      ? `${resolveResourcePath("node_modules/pdfjs-dist/cmaps").replace(/\\/g, "/").replace(/\/?$/, "/")}`
      : `${resolveResourceUrl("node_modules/pdfjs-dist/cmaps/").replace(/\/?$/, "/")}`;
    const standardFontLocation = pathModule
      ? `${resolveResourcePath("node_modules/pdfjs-dist/standard_fonts").replace(/\\/g, "/").replace(/\/?$/, "/")}`
      : `${resolveResourceUrl("node_modules/pdfjs-dist/standard_fonts/").replace(/\/?$/, "/")}`;
    const loadingTask = pdfjs.getDocument({
      data: toUint8Array(binary),
      cMapUrl: cMapLocation,
      cMapPacked: true,
      standardFontDataUrl: standardFontLocation
    });
    let pdfDocument = null;

    try {
      pdfDocument = await loadingTask.promise;
      const sections = [];
      for (let pageNumber = 1; pageNumber <= pdfDocument.numPages; pageNumber += 1) {
        const page = await pdfDocument.getPage(pageNumber);
        let pageText = "";
        try {
          pageText = extractPdfPageText(await page.getTextContent());
          if ((!pageText || pageText.length < PDF_TEXT_MIN_LENGTH) && !pathModule && canRasterizePdfPages()) {
            const canvas = await renderPdfPageForOcr(page, options?.pdfRenderScale || ocrProfile.pdfRenderScale || PDF_RENDER_SCALE);
            pageText = await recognizeImageText(canvas, options);
          }
        } finally {
          page.cleanup?.();
        }
        if (!pageText) {
          continue;
        }
        if (pdfDocument.numPages > 1) {
          sections.push(`## Page ${pageNumber}`);
        }
        sections.push(pageText);
      }

      if (!sections.length) {
        if (pathModule) {
          throw new Error("No extractable text was found. Image-only PDFs currently need the browser or desktop app to run local OCR.");
        }
        throw new Error("No extractable text or OCR result was found in the PDF.");
      }

      return createMarkdownDocument(buildMarkdownDocumentText(title, sections), "pdf", filename, title);
    } finally {
      try {
        await pdfDocument?.destroy?.();
      } catch (error) {
        // Ignore cleanup failures from pdf.js.
      }
      try {
        await loadingTask?.destroy?.();
      } catch (error) {
        // Ignore cleanup failures from pdf.js.
      }
    }
  }

  async function importImage(binaryOrFile, filename, options) {
    const title = buildDocumentTitle(filename, "Image");
    const text = await recognizeImageText(binaryOrFile, options);
    if (!text) {
      throw new Error("No text was recognized in the image.");
    }
    return createMarkdownDocument(buildMarkdownDocumentText(title, [text]), "image", filename, title);
  }

  function parseDelimited(text, delimiter, options) {
    const source = normalizeCell(text).replace(/^\uFEFF/, "");
    const rows = [];
    let current = "";
    let row = [];
    let inQuotes = false;

    for (let index = 0; index < source.length; index += 1) {
      const char = source[index];
      const next = source[index + 1];

      if (char === "\"") {
        if (inQuotes && next === "\"") {
          current += "\"";
          index += 1;
        } else {
          inQuotes = !inQuotes;
        }
        continue;
      }

      if (char === delimiter && !inQuotes) {
        row.push(current);
        current = "";
        continue;
      }

      if ((char === "\n" || char === "\r") && !inQuotes) {
        row.push(current);
        rows.push(row);
        row = [];
        current = "";
        if (char === "\r" && next === "\n") {
          index += 1;
        }
        continue;
      }

      current += char;
    }

    if (current.length || row.length) {
      row.push(current);
      rows.push(row);
    }

    return matrixToSheet(rows, options?.sheetName || "Imported", {
      firstRowHeader: options?.firstRowHeader !== false
    });
  }

  function parseJson(text, options) {
    const data = JSON.parse(text);
    const sheetName = options?.sheetName || "Imported";
    if (!Array.isArray(data)) {
      throw new Error("JSON must be an array.");
    }
    if (!data.length) {
      return createBlankSheet(sheetName);
    }
    if (Array.isArray(data[0])) {
      return matrixToSheet(data, sheetName, { firstRowHeader: options?.firstRowHeader !== false });
    }

    const columns = [];
    const seen = new Set();
    data.forEach((entry) => {
      if (entry && typeof entry === "object" && !Array.isArray(entry)) {
        Object.keys(entry).forEach((key) => {
          if (!seen.has(key)) {
            seen.add(key);
            columns.push(key);
          }
        });
      } else if (!seen.has("value")) {
        seen.add("value");
        columns.push("value");
      }
    });

    const rows = data.map((entry) => {
      if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
        return [normalizeCell(entry)];
      }
      return columns.map((column) => normalizeCell(entry[column]));
    });

    return normalizeSheet({ name: sheetName, columns, rows });
  }

  function splitMarkdownRow(line) {
    const trimmed = line.trim().replace(/^\|/, "").replace(/\|$/, "");
    const cells = [];
    let current = "";

    for (let index = 0; index < trimmed.length; index += 1) {
      const char = trimmed[index];
      const next = trimmed[index + 1];
      if (char === "\\" && next === "|") {
        current += "|";
        index += 1;
        continue;
      }
      if (char === "|") {
        cells.push(current.trim());
        current = "";
        continue;
      }
      current += char;
    }

    cells.push(current.trim());
    return cells.map((cell) =>
      cell
        .replace(/\\\|/g, "|")
        .replace(/\\_/g, "_")
        .replace(/\\\*/g, "*")
        .replace(/\\\\/g, "\\")
        .replace(/<br\s*\/?>/gi, "\n")
    );
  }

  function isMarkdownSeparator(cells) {
    return cells.length > 0 && cells.every((cell) => /^:?-{3,}:?$/.test(cell.replace(/\s+/g, "")));
  }

  function parseMarkdown(text, options) {
    const rows = normalizeCell(text)
      .split("\n")
      .map((line) => line.trimEnd())
      .filter((line) => line.trim() && line.includes("|"))
      .map(splitMarkdownRow);

    if (!rows.length) {
      throw new Error("No Markdown table rows were found.");
    }

    const filtered = rows.filter((row, index) => !(index === 1 && isMarkdownSeparator(row)));
    return matrixToSheet(filtered, options?.sheetName || "Imported", { firstRowHeader: true });
  }

  function decodeHtmlEntities(text) {
    return normalizeCell(text)
      .replace(/&nbsp;/gi, " ")
      .replace(/&amp;/gi, "&")
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/&quot;/gi, "\"")
      .replace(/&#39;/gi, "'")
      .replace(/&#x([0-9a-f]+);/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)))
      .replace(/&#([0-9]+);/g, (_, code) => String.fromCharCode(parseInt(code, 10)));
  }

  function htmlFragmentToText(fragment) {
    return decodeHtmlEntities(
      normalizeCell(fragment)
        .replace(/<br\s*\/?>/gi, "\n")
        .replace(/<\/p>/gi, "\n")
        .replace(/<[^>]+>/g, "")
    ).trim();
  }

  function parseHtmlTable(text, options) {
    const tableMatch = normalizeCell(text).match(/<table\b[\s\S]*?<\/table>/i);
    const tableSource = tableMatch ? tableMatch[0] : normalizeCell(text);
    const rowMatches = tableSource.match(/<tr\b[\s\S]*?<\/tr>/gi) || [];
    const matrix = [];
    let firstRowUsesTh = false;

    rowMatches.forEach((rowMarkup, rowIndex) => {
      const cells = [];
      let allHeaders = true;
      const pattern = /<(td|th)\b[^>]*>([\s\S]*?)<\/\1>/gi;
      let match = pattern.exec(rowMarkup);
      while (match) {
        if (match[1].toLowerCase() !== "th") {
          allHeaders = false;
        }
        cells.push(htmlFragmentToText(match[2]));
        match = pattern.exec(rowMarkup);
      }
      if (cells.length) {
        if (rowIndex === 0) {
          firstRowUsesTh = allHeaders;
        }
        matrix.push(cells);
      }
    });

    if (!matrix.length) {
      throw new Error("No HTML table data was found.");
    }

    return matrixToSheet(matrix, options?.sheetName || "Imported", {
      firstRowHeader: firstRowUsesTh || options?.firstRowHeader !== false
    });
  }

  function parseXmlTable(text, options) {
    const source = normalizeCell(text);
    const columns = [];
    const rows = [];
    const tableName = source.match(/<table\b[^>]*name="([^"]+)"/i)?.[1];
    const columnMatches = source.match(/<column\b[^>]*>[\s\S]*?<\/column>/gi) || [];
    columnMatches.forEach((tag) => {
      const value = tag.match(/<column\b[^>]*>([\s\S]*?)<\/column>/i);
      columns.push(decodeHtmlEntities(value ? value[1] : ""));
    });

    const rowMatches = source.match(/<row\b[\s\S]*?<\/row>/gi) || [];
    rowMatches.forEach((rowMarkup) => {
      const cellMatches = rowMarkup.match(/<cell\b[\s\S]*?<\/cell>/gi) || [];
      if (!cellMatches.length) {
        return;
      }
      rows.push(
        cellMatches.map((tag) => {
          const value = tag.match(/<cell\b[^>]*>([\s\S]*?)<\/cell>/i);
          return decodeHtmlEntities(value ? value[1] : "");
        })
      );
    });

    if (!columns.length && !rows.length) {
      throw new Error("No XML table data was found.");
    }

    return normalizeSheet({
      name: options?.sheetName || tableName || "Imported",
      columns,
      rows
    });
  }

  function splitSqlStatements(text) {
    const statements = [];
    let current = "";
    let inString = false;

    for (let index = 0; index < text.length; index += 1) {
      const char = text[index];
      const next = text[index + 1];
      current += char;
      if (char === "'") {
        if (inString && next === "'") {
          current += next;
          index += 1;
          continue;
        }
        inString = !inString;
      }
      if (char === ";" && !inString) {
        statements.push(current);
        current = "";
      }
    }

    if (current.trim()) {
      statements.push(current);
    }
    return statements;
  }

  function cleanSqlIdentifier(value) {
    return normalizeCell(value)
      .trim()
      .replace(/^[`"'[]+/, "")
      .replace(/[`"'\]]+$/, "");
  }

  function parseSqlValue(token) {
    const trimmed = normalizeCell(token).trim();
    if (!trimmed || /^null$/i.test(trimmed)) {
      return "";
    }
    if (/^n'.*'$/is.test(trimmed)) {
      return trimmed.slice(2, -1).replace(/''/g, "'");
    }
    if (/^'.*'$/is.test(trimmed)) {
      return trimmed.slice(1, -1).replace(/''/g, "'");
    }
    if (/^".*"$/s.test(trimmed)) {
      return trimmed.slice(1, -1).replace(/""/g, "\"");
    }
    return trimmed;
  }

  function parseSqlTuples(valuesText) {
    const tuples = [];
    let token = "";
    let tuple = [];
    let depth = 0;
    let inString = false;

    for (let index = 0; index < valuesText.length; index += 1) {
      const char = valuesText[index];
      const next = valuesText[index + 1];

      if (inString) {
        token += char;
        if (char === "'") {
          if (next === "'") {
            token += next;
            index += 1;
          } else {
            inString = false;
          }
        }
        continue;
      }

      if (char === "'") {
        inString = true;
        token += char;
        continue;
      }

      if (char === "(") {
        if (depth === 0) {
          tuple = [];
          token = "";
        } else {
          token += char;
        }
        depth += 1;
        continue;
      }

      if (char === ")") {
        depth -= 1;
        if (depth === 0) {
          tuple.push(parseSqlValue(token));
          tuples.push(tuple);
          tuple = [];
          token = "";
        } else {
          token += char;
        }
        continue;
      }

      if (char === "," && depth === 1) {
        tuple.push(parseSqlValue(token));
        token = "";
        continue;
      }

      if (depth > 0) {
        token += char;
      }
    }

    return tuples;
  }

  function parseSqlInsert(text, options) {
    const statements = splitSqlStatements(normalizeCell(text));
    let columns = null;
    const rows = [];

    statements.forEach((statement) => {
      const match = statement.match(
        /insert\s+into\s+([^\s(]+)\s*\(([\s\S]*?)\)\s*values\s*([\s\S]*)/i
      );
      if (!match) {
        return;
      }
      const parsedColumns = match[2].split(",").map(cleanSqlIdentifier);
      if (!columns) {
        columns = parsedColumns;
      } else if (JSON.stringify(columns) !== JSON.stringify(parsedColumns)) {
        throw new Error("All INSERT statements must use the same columns.");
      }
      parseSqlTuples(match[3]).forEach((tuple) => rows.push(tuple));
    });

    if (!columns) {
      throw new Error("No INSERT INTO statements were found.");
    }

    return normalizeSheet({
      name: options?.sheetName || "Imported",
      columns,
      rows
    });
  }

  function detectFormatFromFilename(filename) {
    const extension = normalizeCell(filename).toLowerCase().match(/\.([a-z0-9]+)$/)?.[1] || "";
    if (extension === "xls" || extension === "xlsx" || extension === "xlsm") {
      return "excel";
    }
    if (["docx", "docm", "dotx", "dotm"].includes(extension)) {
      return "word";
    }
    if (["pptx", "pptm", "potx", "potm"].includes(extension)) {
      return "powerpoint";
    }
    if (extension === "pdf") {
      return "pdf";
    }
    if (["png", "jpg", "jpeg", "webp", "bmp", "gif", "tif", "tiff"].includes(extension)) {
      return "image";
    }
    if (["csv", "tsv", "json", "xml", "sql"].includes(extension)) {
      return extension;
    }
    if (extension === "md" || extension === "markdown") {
      return "markdown";
    }
    if (extension === "html" || extension === "htm") {
      return "html";
    }
    if (extension === "txt") {
      return "csv";
    }
    return null;
  }

  function detectFormatFromText(text) {
    const source = normalizeCell(text).trim();
    if (!source) {
      return "csv";
    }
    if (/^\s*[\[{]/.test(source)) {
      return "json";
    }
    if (/<table\b/i.test(source)) {
      return "html";
    }
    if (/^\s*<\?xml/i.test(source)) {
      return "xml";
    }
    if (/insert\s+into/i.test(source)) {
      return "sql";
    }
    if (/\|\s*:?-{3,}:?\s*\|?/.test(source)) {
      return "markdown";
    }
    if (source.includes("\t")) {
      return "tsv";
    }
    return "csv";
  }

  function parseText(text, format, options) {
    const actualFormat = format === "auto" || !format ? detectFormatFromText(text) : format;
    const sheetName = options?.sheetName || "Imported";

    switch (actualFormat) {
      case "csv":
        return createDocumentFromSheet(parseDelimited(text, ",", { sheetName }), "csv", options?.filename);
      case "tsv":
        return createDocumentFromSheet(parseDelimited(text, "\t", { sheetName }), "tsv", options?.filename);
      case "json":
        return createDocumentFromSheet(parseJson(text, { sheetName }), "json", options?.filename);
      case "markdown":
        return createDocumentFromSheet(parseMarkdown(text, { sheetName }), "markdown", options?.filename);
      case "html":
        return createDocumentFromSheet(parseHtmlTable(text, { sheetName }), "html", options?.filename);
      case "xml":
        return createDocumentFromSheet(parseXmlTable(text, { sheetName }), "xml", options?.filename);
      case "sql":
        return createDocumentFromSheet(parseSqlInsert(text, { sheetName }), "sql", options?.filename);
      default:
        throw new Error(`Unsupported text format: ${actualFormat}`);
    }
  }

  function worksheetToSheet(worksheet, name, options) {
    const rangeRef = worksheet["!ref"];
    if (!rangeRef) {
      return createBlankSheet(name);
    }
    const range = XLSX.utils.decode_range(rangeRef);
    const merges = normalizeMerges(
      (worksheet["!merges"] || []).map((merge) => ({
        startRow: merge.s.r - range.s.r,
        startCol: merge.s.c - range.s.c,
        endRow: merge.e.r - range.s.r,
        endCol: merge.e.c - range.s.c
      })),
      range.e.r - range.s.r + 1,
      range.e.c - range.s.c + 1
    );
    const matrix = [];
    for (let rowIndex = range.s.r; rowIndex <= range.e.r; rowIndex += 1) {
      const row = [];
      for (let columnIndex = range.s.c; columnIndex <= range.e.c; columnIndex += 1) {
        const cell = worksheet[XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })];
        row.push(cell ? normalizeCell(cell.w != null ? cell.w : cell.v) : "");
      }
      matrix.push(row);
    }
    if (options?.mergeMode === "expand") {
      return matrixToSheet(fillMergedMatrixCells(matrix, merges), name, { firstRowHeader: true });
    }
    return matrixToSheet(matrix, name, { firstRowHeader: true, merges });
  }

  function importExcel(binary, filename, options) {
    const isNodeBuffer = typeof Buffer !== "undefined" && typeof Buffer.isBuffer === "function" && Buffer.isBuffer(binary);
    const workbook = XLSX.read(binary, { type: isNodeBuffer ? "buffer" : "array" });
    const sheets = workbook.SheetNames.length
      ? workbook.SheetNames.map((sheetName) => worksheetToSheet(workbook.Sheets[sheetName], sheetName, options))
      : [createBlankSheet("Sheet1")];
    return normalizeDocument({
      sourceFormat: "excel",
      filename: filename || "",
      activeSheet: 0,
      sheets
    });
  }

  function sheetToMatrix(sheet) {
    const normalized = normalizeSheet(sheet);
    return [normalized.columns, ...normalized.rows];
  }

  function makeSafeSheetName(name, index, used) {
    const base = normalizeCell(name).replace(/[\\/?*:[\]]/g, " ").trim() || `Sheet${index + 1}`;
    const trimmed = base.slice(0, 31) || `Sheet${index + 1}`;
    if (!used.has(trimmed)) {
      return trimmed;
    }
    let counter = 2;
    let candidate = trimmed;
    while (used.has(candidate)) {
      const suffix = `_${counter}`;
      candidate = `${trimmed.slice(0, Math.max(1, 31 - suffix.length))}${suffix}`;
      counter += 1;
    }
    return candidate;
  }

  function buildWorkbook(document) {
    const normalized = normalizeDocument(document);
    const workbook = XLSX.utils.book_new();
    const usedNames = new Set();
    normalized.sheets.forEach((sheet, index) => {
      const normalizedSheet = normalizeSheet(sheet);
      const worksheet = XLSX.utils.aoa_to_sheet(sheetToMatrix(normalizedSheet));
      if (normalizedSheet.merges.length) {
        worksheet["!merges"] = normalizedSheet.merges.map((merge) => ({
          s: { r: merge.startRow, c: merge.startCol },
          e: { r: merge.endRow, c: merge.endCol }
        }));
      }
      const safeName = makeSafeSheetName(normalizedSheet.name, index, usedNames);
      usedNames.add(safeName);
      XLSX.utils.book_append_sheet(workbook, worksheet, safeName);
    });
    return workbook;
  }

  function escapeDelimitedCell(value, delimiter) {
    const text = normalizeCell(value);
    if (text.includes("\"") || text.includes(delimiter) || /[\n\r]/.test(text)) {
      return `"${text.replace(/"/g, "\"\"")}"`;
    }
    return text;
  }

  function serializeDelimited(sheet, delimiter) {
    return sheetToMatrix(sheet)
      .map((row) => row.map((cell) => escapeDelimitedCell(cell, delimiter)).join(delimiter))
      .join("\r\n");
  }

  function escapeMarkdownContent(value) {
    return normalizeCell(value)
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/\*/g, "\\*")
      .replace(/_/g, "\\_");
  }

  function applyMarkdownMultiline(value, mode) {
    if (mode === "escape") {
      return normalizeCell(value).replace(/\n/g, "\\n");
    }
    if (mode === "space") {
      return normalizeCell(value).replace(/\n+/g, " / ");
    }
    return normalizeCell(value).replace(/\n/g, "<br>");
  }

  function formatMarkdownCell(value, options, makeBold) {
    const processed = applyMarkdownMultiline(value, options.multiline);
    const escaped = options.escapeMarkdown ? escapeMarkdownContent(processed) : processed;
    return makeBold ? `**${escaped}**` : escaped;
  }

  function buildMarkdownSeparator(widths, align) {
    return widths.map((width) => {
      const size = Math.max(width, 3);
      if (align === "center") {
        return `:${"-".repeat(Math.max(size - 2, 1))}:`;
      }
      if (align === "right") {
        return `${"-".repeat(Math.max(size - 1, 2))}:`;
      }
      return `:${"-".repeat(Math.max(size - 1, 2))}`;
    });
  }

  function serializeMarkdown(sheet, options) {
    const settings = { ...DEFAULT_OUTPUT_OPTIONS.markdown, ...(options || {}) };
    const normalized = normalizeSheet(sheet);
    const header = normalized.columns.map((value) => formatMarkdownCell(value, settings, false));
    const rows = normalized.rows.map((row) =>
      row.map((value, columnIndex) =>
        formatMarkdownCell(value, settings, settings.boldFirstColumn && columnIndex === 0)
      )
    );

    if (settings.lineNumbers) {
      header.unshift("#");
      rows.forEach((row, index) => row.unshift(String(index + 1)));
    }

    const rendered = [header, ...rows];
    const widths = header.map((_, columnIndex) =>
      rendered.reduce((max, row) => Math.max(max, normalizeCell(row[columnIndex]).length), 3)
    );
    const separator = buildMarkdownSeparator(widths, settings.align);

    function renderRow(row) {
      const cells = row.map((cell, columnIndex) =>
        settings.pretty ? normalizeCell(cell).padEnd(widths[columnIndex], " ") : normalizeCell(cell)
      );
      return `| ${cells.join(" | ")} |`;
    }

    return [renderRow(header), renderRow(separator), ...rows.map(renderRow)].join("\n");
  }

  function escapeHtml(value) {
    return normalizeCell(value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function serializeJson(sheet) {
    const normalized = normalizeSheet(sheet);
    const rows = normalized.rows.map((row) => {
      const entry = {};
      normalized.columns.forEach((column, columnIndex) => {
        entry[column] = row[columnIndex];
      });
      return entry;
    });
    return JSON.stringify(rows, null, 2);
  }

  function serializeHtml(sheet) {
    const normalized = normalizeSheet(sheet);
    const header = normalized.columns.map((column) => `      <th>${escapeHtml(column)}</th>`).join("\n");
    const rows = normalized.rows
      .map(
        (row) =>
          "    <tr>\n" +
          row.map((cell) => `      <td>${escapeHtml(cell).replace(/\n/g, "<br>")}</td>`).join("\n") +
          "\n    </tr>"
      )
      .join("\n");

    return [
      "<table>",
      "  <thead>",
      "    <tr>",
      header,
      "    </tr>",
      "  </thead>",
      "  <tbody>",
      rows,
      "  </tbody>",
      "</table>"
    ].join("\n");
  }

  function escapeXml(value) {
    return normalizeCell(value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function serializeXml(sheet) {
    const normalized = normalizeSheet(sheet);
    const columns = normalized.columns.map((column) => `    <column>${escapeXml(column)}</column>`).join("\n");
    const rows = normalized.rows
      .map((row, rowIndex) => {
        const cells = row
          .map(
            (cell, columnIndex) =>
              `      <cell column="${escapeXml(normalized.columns[columnIndex])}">${escapeXml(cell)}</cell>`
          )
          .join("\n");
        return `    <row index="${rowIndex + 1}">\n${cells}\n    </row>`;
      })
      .join("\n");

    return [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      `<table name="${escapeXml(normalized.name)}">`,
      "  <columns>",
      columns,
      "  </columns>",
      "  <rows>",
      rows,
      "  </rows>",
      "</table>"
    ].join("\n");
  }

  function serializeYaml(sheet) {
    const normalized = normalizeSheet(sheet);
    if (!normalized.rows.length) {
      return "[]";
    }
    return normalized.rows
      .map((row) =>
        row
          .map((cell, columnIndex) => {
            const prefix = columnIndex === 0 ? "- " : "  ";
            return `${prefix}${normalized.columns[columnIndex]}: ${JSON.stringify(normalizeCell(cell))}`;
          })
          .join("\n")
      )
      .join("\n");
  }

  function sanitizeTableName(name) {
    const compact = normalizeCell(name).trim().replace(/[^\w]+/g, "_").replace(/^_+|_+$/g, "");
    return compact || "converted_table";
  }

  function serializeSql(sheet, options) {
    const normalized = normalizeSheet(sheet);
    const tableName = sanitizeTableName(options?.tableName || DEFAULT_OUTPUT_OPTIONS.sql.tableName);
    const columns = normalized.columns.map((column) => `\`${column.replace(/`/g, "``")}\``).join(", ");
    const values = normalized.rows
      .map(
        (row) =>
          "  (" +
          row
            .map((cell) => (cell === "" ? "NULL" : `'${normalizeCell(cell).replace(/'/g, "''")}'`))
            .join(", ") +
          ")"
      )
      .join(",\n");
    return `INSERT INTO ${tableName} (${columns}) VALUES\n${values || "  ()"};`;
  }

  function serializeExcel(document) {
    const workbook = buildWorkbook(document);
    const type = typeof window === "undefined" ? "buffer" : "array";
    return XLSX.write(workbook, { bookType: "xlsx", type });
  }

  function getOutputDescriptor(format) {
    switch (format) {
      case "markdown":
        return { extension: "md", mime: "text/markdown" };
      case "csv":
        return { extension: "csv", mime: "text/csv" };
      case "tsv":
        return { extension: "tsv", mime: "text/tab-separated-values" };
      case "json":
        return { extension: "json", mime: "application/json" };
      case "html":
        return { extension: "html", mime: "text/html" };
      case "xml":
        return { extension: "xml", mime: "application/xml" };
      case "yaml":
        return { extension: "yaml", mime: "application/yaml" };
      case "sql":
        return { extension: "sql", mime: "text/plain" };
      case "excel":
        return {
          extension: "xlsx",
          mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        };
      default:
        return { extension: "txt", mime: "text/plain" };
    }
  }

  function serializeDocument(document, format, options) {
    const normalized = normalizeDocument(document);
    const sheet = normalized.sheets[normalized.activeSheet];
    const descriptor = getOutputDescriptor(format);

    if (normalized.contentKind === "markdown" && format === "markdown") {
      return {
        kind: "text",
        format,
        extension: descriptor.extension,
        mime: descriptor.mime,
        text: serializeMarkdownDocument(normalized)
      };
    }

    if (format === "excel") {
      return {
        kind: "binary",
        format,
        extension: descriptor.extension,
        mime: descriptor.mime,
        data: serializeExcel(normalized)
      };
    }

    let text = "";
    if (format === "markdown") {
      text = serializeMarkdown(sheet, options?.markdown || options);
    } else if (format === "csv") {
      text = serializeDelimited(sheet, ",");
    } else if (format === "tsv") {
      text = serializeDelimited(sheet, "\t");
    } else if (format === "json") {
      text = serializeJson(sheet);
    } else if (format === "html") {
      text = serializeHtml(sheet);
    } else if (format === "xml") {
      text = serializeXml(sheet);
    } else if (format === "yaml") {
      text = serializeYaml(sheet);
    } else if (format === "sql") {
      text = serializeSql(sheet, options?.sql || options);
    } else {
      throw new Error(`Unsupported export format: ${format}`);
    }

    return {
      kind: "text",
      format,
      extension: descriptor.extension,
      mime: descriptor.mime,
      text
    };
  }

  function transformSheetCase(sheet, mode) {
    const normalized = normalizeSheet(sheet);
    const mapper = (value) => {
      if (mode === "upper") {
        return normalizeCell(value).toUpperCase();
      }
      if (mode === "lower") {
        return normalizeCell(value).toLowerCase();
      }
      return normalizeCell(value)
        .toLowerCase()
        .replace(/\b([a-z])/g, (match) => match.toUpperCase());
    };
    return normalizeSheet({
      name: normalized.name,
      columns: normalized.columns.map(mapper),
      rows: normalized.rows.map((row) => row.map(mapper)),
      merges: normalized.merges
    });
  }

  function trimSheet(sheet) {
    const normalized = normalizeSheet(sheet);
    return normalizeSheet({
      name: normalized.name,
      columns: normalized.columns.map((column) => normalizeCell(column).trim()),
      rows: normalized.rows.map((row) => row.map((cell) => normalizeCell(cell).trim())),
      merges: normalized.merges
    });
  }

  function replaceAllInSheet(sheet, searchValue, replacementValue) {
    const search = normalizeCell(searchValue);
    if (!search) {
      return normalizeSheet(sheet);
    }
    const replacement = normalizeCell(replacementValue);
    const normalized = normalizeSheet(sheet);
    const mapper = (value) => normalizeCell(value).split(search).join(replacement);
    return normalizeSheet({
      name: mapper(normalized.name),
      columns: normalized.columns.map(mapper),
      rows: normalized.rows.map((row) => row.map(mapper)),
      merges: normalized.merges
    });
  }

  function dropEmptyRowsAndColumns(sheet) {
    const normalized = normalizeSheet(sheet);
    const keepIndexes = normalized.columns
      .map((column, columnIndex) => {
        const hasHeader = normalizeCell(column).trim() !== "";
        const hasData = normalized.rows.some((row) => normalizeCell(row[columnIndex]).trim() !== "");
        return hasHeader || hasData ? columnIndex : -1;
      })
      .filter((index) => index >= 0);
    const indexes = keepIndexes.length ? keepIndexes : [0];
    const rows = normalized.rows
      .filter((row) => row.some((cell) => normalizeCell(cell).trim() !== ""))
      .map((row) => indexes.map((index) => row[index] || ""));
    return normalizeSheet({
      name: normalized.name,
      columns: indexes.map((index) => normalized.columns[index] || `Column ${index + 1}`),
      rows
    });
  }

  function dedupeRows(sheet) {
    const normalized = normalizeSheet(sheet);
    const seen = new Set();
    const rows = normalized.rows.filter((row) => {
      const key = JSON.stringify(row);
      if (seen.has(key)) {
        return false;
      }
      seen.add(key);
      return true;
    });
    return normalizeSheet({
      name: normalized.name,
      columns: normalized.columns,
      rows
    });
  }

  function transposeSheet(sheet) {
    const matrix = sheetToMatrix(sheet);
    const width = Math.max(...matrix.map((row) => row.length), 1);
    const padded = matrix.map((row) => padRow(row, width));
    const transposed = [];
    for (let columnIndex = 0; columnIndex < width; columnIndex += 1) {
      const row = [];
      for (let rowIndex = 0; rowIndex < padded.length; rowIndex += 1) {
        row.push(padded[rowIndex][columnIndex]);
      }
      transposed.push(row);
    }
    return matrixToSheet(transposed, normalizeSheet(sheet).name, { firstRowHeader: true });
  }

  function expandMergedCells(sheet) {
    const normalized = normalizeSheet(sheet);
    if (!normalized.merges.length) {
      return normalized;
    }
    const matrix = fillMergedMatrixCells(sheetToMatrix(normalized), normalized.merges);
    return matrixToSheet(matrix, normalized.name, { firstRowHeader: true });
  }

  return {
    SOURCE_FORMATS,
    TARGET_FORMATS,
    DEFAULT_OUTPUT_OPTIONS,
    cloneDocument,
    createBlankSheet,
    createDemoDocument,
    createDocumentFromSheet,
    createEmptyDocument,
    detectFormatFromFilename,
    detectFormatFromText,
    getActiveSheet,
    getOutputDescriptor,
    importExcel,
    importImage,
    importPdf,
    importPowerPoint,
    importWord,
    createMarkdownDocument,
    matrixToSheet,
    normalizeDocument,
    normalizeSheet,
    parseText,
    serializeDocument,
    shutdown,
    operations: {
      expandMergedCells,
      dedupeRows,
      dropEmptyRowsAndColumns,
      replaceAllInSheet,
      transformSheetCase,
      transposeSheet,
      trimSheet
    }
  };
});
