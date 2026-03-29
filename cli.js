const fs = require("fs");
const path = require("path");
const core = require("./table-core");

if (require.main === module) {
  const args = parseArgs(process.argv.slice(2));

  if (args.help || !args.input || !args.to) {
    printHelp();
    process.exit(args.help ? 0 : 1);
  }

  run(args)
    .catch((error) => {
      console.error(`Error: ${error.message}`);
      process.exitCode = 1;
    })
    .finally(async () => {
      await core.shutdown?.();
      if (process.exitCode) {
        process.exit(process.exitCode);
      }
    });
}

async function run(args) {
  const inputPath = path.resolve(args.input);
  const outputOptions = {
    markdown: {
      ...core.DEFAULT_OUTPUT_OPTIONS.markdown,
      pretty: args.pretty !== "false",
      align: args.align || core.DEFAULT_OUTPUT_OPTIONS.markdown.align,
      multiline: args.multiline || core.DEFAULT_OUTPUT_OPTIONS.markdown.multiline,
      escapeMarkdown: args.escape !== "false",
      lineNumbers: args.lines === "true",
      boldFirstColumn: args.boldFirstColumn === "true",
    },
    sql: {
      tableName: args.table || core.DEFAULT_OUTPUT_OPTIONS.sql.tableName,
    },
  };

  if (!fs.existsSync(inputPath)) {
    throw new Error(`Input path not found: ${inputPath}`);
  }

  if (fs.statSync(inputPath).isDirectory()) {
    await runBatchDirectory(inputPath, outputOptions, args);
    return;
  }

  const { document } = await loadDocumentFromPath(inputPath, args.from, {
    ocrProfile: args.ocrProfile,
  });

  if (args.sheet && document.contentKind !== "markdown") {
    const byIndex = Number(args.sheet);
    if (!Number.isNaN(byIndex) && document.sheets[byIndex]) {
      document.activeSheet = byIndex;
    } else {
      const found = document.sheets.findIndex((sheet) => sheet.name === args.sheet);
      if (found >= 0) {
        document.activeSheet = found;
      }
    }
  }

  const result = core.serializeDocument(document, args.to, outputOptions);
  if (args.output) {
    const outputPath = path.resolve(args.output);
    fs.writeFileSync(outputPath, result.kind === "binary" ? result.data : result.text);
    console.log(`Wrote ${outputPath}`);
    return;
  }

  if (result.kind === "binary") {
    const fallback = path.resolve(`${stripExtension(path.basename(inputPath))}.${result.extension}`);
    fs.writeFileSync(fallback, result.data);
    console.log(`Wrote ${fallback}`);
    return;
  }

  process.stdout.write(result.text);
}

async function loadDocumentFromPath(inputPath, explicitFormat, options = {}) {
  const filename = path.basename(inputPath);
  const sourceFormat = explicitFormat || core.detectFormatFromFilename(inputPath) || "csv";
  let document;

  if (sourceFormat === "excel") {
    document = core.importExcel(fs.readFileSync(inputPath), filename);
  } else if (sourceFormat === "word") {
    document = await core.importWord(fs.readFileSync(inputPath), filename);
  } else if (sourceFormat === "powerpoint") {
    document = await core.importPowerPoint(fs.readFileSync(inputPath), filename);
  } else if (sourceFormat === "pdf") {
    document = await core.importPdf(fs.readFileSync(inputPath), filename, {
      ocrProfile: options.ocrProfile,
    });
  } else if (sourceFormat === "image") {
    document = await core.importImage(fs.readFileSync(inputPath), filename, {
      ocrProfile: options.ocrProfile,
    });
  } else {
    document = core.parseText(fs.readFileSync(inputPath, "utf8"), sourceFormat, {
      filename,
      sheetName: stripExtension(filename),
    });
  }

  return { document, sourceFormat };
}

async function runBatchDirectory(inputDir, outputOptions, args) {
  if (args.to !== "markdown") {
    throw new Error("Directory batch mode currently supports only --to markdown.");
  }

  const outputDir = path.resolve(args.output || path.join(inputDir, "_markdown_batch"));
  const recursive = args.recursive === "true";
  const files = collectInputFiles(inputDir, recursive);
  const supported = [];
  const skipped = [];

  files.forEach((filePath) => {
    const detected = args.from || core.detectFormatFromFilename(filePath);
    if (detected) {
      supported.push({ filePath, format: detected });
    } else {
      skipped.push(filePath);
    }
  });

  if (!supported.length) {
    throw new Error("No supported files were found in the input directory.");
  }

  fs.mkdirSync(outputDir, { recursive: true });
  const usedNames = new Set();
  const reportLines = [
    "Vault Table Convert Batch Markdown",
    `Input: ${inputDir}`,
    `Output: ${outputDir}`,
    `Generated: ${new Date().toLocaleString("zh-CN", { hour12: false })}`,
    "",
  ];

  let successCount = 0;
  let failureCount = 0;

  for (const item of supported) {
    const relative = path.relative(inputDir, item.filePath) || path.basename(item.filePath);
    try {
      const { document } = await loadDocumentFromPath(item.filePath, item.format, {
        ocrProfile: args.ocrProfile,
      });
      const result = core.serializeDocument(document, "markdown", outputOptions);
      const outputName = uniqueOutputName(`${stripExtension(path.basename(item.filePath))}.md`, usedNames);
      const outputPath = path.join(outputDir, outputName);
      fs.writeFileSync(outputPath, result.text);
      reportLines.push(`[OK] ${relative} -> ${outputName}`);
      successCount += 1;
    } catch (error) {
      reportLines.push(`[ERROR] ${relative}: ${error.message}`);
      failureCount += 1;
    }
  }

  skipped.forEach((filePath) => {
    reportLines.push(`[SKIP] ${path.relative(inputDir, filePath) || path.basename(filePath)}: unsupported format`);
  });

  reportLines.push("");
  reportLines.push(`Summary: success=${successCount}, failed=${failureCount}, skipped=${skipped.length}`);
  fs.writeFileSync(path.join(outputDir, "batch-report.txt"), reportLines.join("\n"));

  console.log(`Batch markdown conversion finished. Success=${successCount}, Failed=${failureCount}, Skipped=${skipped.length}`);
  console.log(`Output directory: ${outputDir}`);
}

function collectInputFiles(directory, recursive) {
  const items = [];
  const entries = fs.readdirSync(directory, { withFileTypes: true });
  entries.forEach((entry) => {
    const fullPath = path.join(directory, entry.name);
    if (entry.isDirectory()) {
      if (recursive) {
        items.push(...collectInputFiles(fullPath, true));
      }
      return;
    }
    items.push(fullPath);
  });
  return items;
}

function uniqueOutputName(filename, usedNames) {
  const extension = path.extname(filename);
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

function parseArgs(values) {
  const parsed = {};
  for (let index = 0; index < values.length; index += 1) {
    const token = values[index];
    if (token === "--help" || token === "-h") {
      parsed.help = true;
      continue;
    }
    if (!token.startsWith("--")) {
      continue;
    }
    const key = token.slice(2);
    const next = values[index + 1];
    if (!next || next.startsWith("--")) {
      parsed[key] = "true";
      continue;
    }
    parsed[key] = next;
    index += 1;
  }
  return parsed;
}

function stripExtension(filename) {
  return filename.replace(/\.[^.]+$/, "");
}

function printHelp() {
  console.log(`Vault Table Convert CLI

Usage:
  node cli.js --input <file> --to <format> [--output out.ext]
  node cli.js --input <directory> --to markdown [--output out-dir] [--recursive true]

Options:
  --from <format>          Source format override
  --to <format>            markdown | csv | tsv | json | html | xml | yaml | sql | excel
  --sheet <name|index>     Pick worksheet when importing Excel
  --ocrProfile <name>      accurate | balanced | table | sparse
  --recursive <true|false> Recurse into subdirectories in batch mode
  --table <name>           SQL output table name
  --align <left|center|right>
  --multiline <br|escape|space>
  --pretty <true|false>
  --escape <true|false>
  --lines <true|false>
  --boldFirstColumn <true|false>

File support:
  .xlsx/.xlsm -> table document
  .docx/.docm -> markdown document
  .pptx/.pptm -> markdown document
  .pdf -> markdown document (text PDF in CLI, scanned PDF via app/desktop local OCR)
  .png/.jpg/.jpeg/.webp/.bmp/.tif/.tiff -> markdown document via offline OCR

Batch mode:
  When --input points to a directory, the CLI converts each supported file to a separate .md file.
  In batch mode, --output is treated as an output directory and only --to markdown is supported.
`);
}

module.exports = {
  collectInputFiles,
  loadDocumentFromPath,
  parseArgs,
  printHelp,
  run,
  runBatchDirectory,
  stripExtension,
  uniqueOutputName,
};
