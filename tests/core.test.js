const assert = require("assert");
const fs = require("fs");
const JSZip = require("jszip");
const os = require("os");
const path = require("path");
const XLSX = require("xlsx");
const cli = require("../cli");
const core = require("../table-core");

run().catch((error) => {
  console.error(error);
  process.exit(1);
});

async function run() {
  testCsvToMarkdown();
  testMarkdownEscapes();
  testSqlImport();
  testHtmlImport();
  testExcelRoundTrip();
  testExcelMergedCellsImportOptions();
  await testWordImportToMarkdown();
  await testPowerPointImportToMarkdown();
  await testPdfImportToMarkdown();
  await testCliBatchMarkdownDirectory();
  console.log("All tests passed.");
}

function testCsvToMarkdown() {
  const document = core.parseText("Name,Score\nAlice,91\nBob,88", "csv", { sheetName: "Scores" });
  const output = core.serializeDocument(document, "markdown", {
    markdown: { ...core.DEFAULT_OUTPUT_OPTIONS.markdown, pretty: false },
  });
  assert.ok(output.text.includes("| Name | Score |"));
  assert.ok(output.text.includes("| Alice | 91 |"));
}

function testMarkdownEscapes() {
  const text = "| Team | Note |\n| :--- | :--- |\n| Ops | Pipe \\\\| kept |\n| Data | multi<br>line |";
  const document = core.parseText(text, "markdown");
  const json = core.serializeDocument(document, "json").text;
  assert.ok(json.includes("Pipe | kept"));
  assert.ok(json.includes("multi\\nline"));
}

function testSqlImport() {
  const sql = "INSERT INTO demo (`name`, `qty`) VALUES ('alpha', 3), ('beta', NULL);";
  const document = core.parseText(sql, "sql");
  assert.strictEqual(document.sheets[0].rows[0][0], "alpha");
  assert.strictEqual(document.sheets[0].rows[1][1], "");
}

function testHtmlImport() {
  const html = "<table><thead><tr><th>City</th><th>Country</th></tr></thead><tbody><tr><td>Paris</td><td>FR</td></tr></tbody></table>";
  const document = core.parseText(html, "html");
  const xml = core.serializeDocument(document, "xml").text;
  assert.ok(xml.includes("<column>City</column>"));
  assert.ok(xml.includes("<cell column=\"Country\">FR</cell>"));
}

function testExcelRoundTrip() {
  const document = core.normalizeDocument({
    sourceFormat: "manual",
    filename: "book",
    activeSheet: 0,
    sheets: [
      { name: "First", columns: ["A", "B"], rows: [["1", "2"]] },
      { name: "Second", columns: ["X"], rows: [["9"]] },
    ],
  });
  const binary = core.serializeDocument(document, "excel");
  const roundTrip = core.importExcel(binary.data, "book.xlsx");
  assert.strictEqual(roundTrip.sheets.length, 2);
  assert.strictEqual(roundTrip.sheets[0].rows[0][0], "1");
  assert.strictEqual(roundTrip.sheets[1].columns[0], "X");
}

function testExcelMergedCellsImportOptions() {
  const worksheet = XLSX.utils.aoa_to_sheet([
    ["Region", "Owner"],
    ["North", "Ava"],
    ["", "Luca"],
  ]);
  worksheet["!merges"] = [XLSX.utils.decode_range("A2:A3")];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Merged");
  const binary = XLSX.write(workbook, { bookType: "xlsx", type: "buffer" });

  const kept = core.importExcel(binary, "merged.xlsx", { mergeMode: "keep" });
  assert.strictEqual(kept.sheets[0].merges.length, 1);
  assert.strictEqual(kept.sheets[0].rows[0][0], "North");
  assert.strictEqual(kept.sheets[0].rows[1][0], "");

  const split = core.operations.expandMergedCells(kept.sheets[0]);
  assert.strictEqual(split.merges.length, 0);
  assert.strictEqual(split.rows[1][0], "North");

  const expanded = core.importExcel(binary, "merged.xlsx", { mergeMode: "expand" });
  assert.strictEqual(expanded.sheets[0].merges.length, 0);
  assert.strictEqual(expanded.sheets[0].rows[1][0], "North");

  const exported = core.serializeDocument(kept, "excel");
  const roundTrip = core.importExcel(exported.data, "merged-roundtrip.xlsx", { mergeMode: "keep" });
  assert.strictEqual(roundTrip.sheets[0].merges.length, 1);
}

async function testWordImportToMarkdown() {
  const zip = new JSZip();
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        <w:p>
          <w:pPr><w:pStyle w:val="Heading1" /></w:pPr>
          <w:r><w:t>Quarterly Update</w:t></w:r>
        </w:p>
        <w:p><w:r><w:t>Status overview</w:t></w:r></w:p>
        <w:tbl>
          <w:tr>
            <w:tc><w:p><w:r><w:t>Team</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>Score</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:r><w:t>Ops</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>98</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
      </w:body>
    </w:document>`
  );
  const binary = await zip.generateAsync({ type: "nodebuffer" });
  const document = await core.importWord(binary, "report.docx");
  const markdown = core.serializeDocument(document, "markdown").text;
  assert.strictEqual(document.contentKind, "markdown");
  assert.ok(markdown.includes("# Quarterly Update"));
  assert.ok(markdown.includes("Status overview"));
  assert.ok(markdown.includes("| Team | Score |"));
}

async function testPowerPointImportToMarkdown() {
  const zip = new JSZip();
  zip.file(
    "ppt/slides/slide1.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:cSld>
        <p:spTree>
          <p:sp>
            <p:txBody>
              <a:p><a:r><a:t>Roadmap</a:t></a:r></a:p>
            </p:txBody>
          </p:sp>
          <p:sp>
            <p:txBody>
              <a:p><a:r><a:t>Launch in April</a:t></a:r></a:p>
              <a:p><a:r><a:t>Owner: Ops</a:t></a:r></a:p>
            </p:txBody>
          </p:sp>
        </p:spTree>
      </p:cSld>
    </p:sld>`
  );
  const binary = await zip.generateAsync({ type: "nodebuffer" });
  const document = await core.importPowerPoint(binary, "deck.pptx");
  const markdown = core.serializeDocument(document, "markdown").text;
  assert.strictEqual(document.contentKind, "markdown");
  assert.ok(markdown.includes("# Roadmap"));
  assert.ok(markdown.includes("- Launch in April"));
  assert.ok(markdown.includes("- Owner: Ops"));
}

async function testPdfImportToMarkdown() {
  const document = await core.importPdf(createTextPdfBuffer("Hello PDF Offline"), "brief.pdf");
  const markdown = core.serializeDocument(document, "markdown").text;
  assert.strictEqual(document.contentKind, "markdown");
  assert.ok(markdown.includes("# brief"));
  assert.ok(markdown.includes("Hello PDF Offline"));
}

async function testCliBatchMarkdownDirectory() {
  const tempRoot = fs.mkdtempSync(path.join(os.tmpdir(), "vault-batch-"));
  const inputDir = path.join(tempRoot, "input");
  const outputDir = path.join(tempRoot, "output");
  fs.mkdirSync(inputDir, { recursive: true });

  fs.writeFileSync(path.join(inputDir, "scores.csv"), "Name,Score\nAlice,91\nBob,88");
  fs.writeFileSync(path.join(inputDir, "ignore.bin"), Buffer.from([0, 1, 2, 3]));
  fs.writeFileSync(path.join(inputDir, "report.docx"), await createWordDocxBuffer());
  fs.writeFileSync(path.join(inputDir, "brief.pdf"), createTextPdfBuffer("Hello PDF Offline"));

  await cli.run({
    input: inputDir,
    to: "markdown",
    output: outputDir,
  });

  const scoresMarkdown = fs.readFileSync(path.join(outputDir, "scores.md"), "utf8");
  const reportMarkdown = fs.readFileSync(path.join(outputDir, "report.md"), "utf8");
  const briefMarkdown = fs.readFileSync(path.join(outputDir, "brief.md"), "utf8");
  const batchReport = fs.readFileSync(path.join(outputDir, "batch-report.txt"), "utf8");

  assert.ok(scoresMarkdown.includes("Name"));
  assert.ok(scoresMarkdown.includes("Alice"));
  assert.ok(reportMarkdown.includes("# Quarterly Update"));
  assert.ok(briefMarkdown.includes("Hello PDF Offline"));
  assert.ok(batchReport.includes("[OK] scores.csv -> scores.md"));
  assert.ok(batchReport.includes("[OK] brief.pdf -> brief.md"));
  assert.ok(batchReport.includes("[SKIP] ignore.bin: unsupported format"));
}

async function createWordDocxBuffer() {
  const zip = new JSZip();
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        <w:p>
          <w:pPr><w:pStyle w:val="Heading1" /></w:pPr>
          <w:r><w:t>Quarterly Update</w:t></w:r>
        </w:p>
        <w:p><w:r><w:t>Status overview</w:t></w:r></w:p>
      </w:body>
    </w:document>`
  );
  return zip.generateAsync({ type: "nodebuffer" });
}

function createTextPdfBuffer(text) {
  const content = `BT
/F1 18 Tf
72 120 Td
(${escapePdfText(text)}) Tj
ET`;
  const objects = [
    "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
    "2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj",
    "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 320 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>\nendobj",
    `4 0 obj\n<< /Length ${Buffer.byteLength(content, "utf8")} >>\nstream\n${content}\nendstream\nendobj`,
    "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
  ];

  let pdf = "%PDF-1.4\n";
  const offsets = [0];
  objects.forEach((objectText) => {
    offsets.push(Buffer.byteLength(pdf, "utf8"));
    pdf += `${objectText}\n`;
  });

  const xrefOffset = Buffer.byteLength(pdf, "utf8");
  pdf += `xref
0 ${objects.length + 1}
0000000000 65535 f 
`;
  for (let index = 1; index < offsets.length; index += 1) {
    pdf += `${String(offsets[index]).padStart(10, "0")} 00000 n 
`;
  }
  pdf += `trailer
<< /Size ${objects.length + 1} /Root 1 0 R >>
startxref
${xrefOffset}
%%EOF`;
  return Buffer.from(pdf, "utf8");
}

function escapePdfText(text) {
  return String(text)
    .replace(/\\/g, "\\\\")
    .replace(/\(/g, "\\(")
    .replace(/\)/g, "\\)");
}
