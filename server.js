const express = require("express");
const multer = require("multer");
const ExcelJS = require("exceljs");
const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");

const app = express();
app.use(express.static("public"));
app.use("/output", express.static("output"));

if (!fs.existsSync("uploads")) fs.mkdirSync("uploads");
if (!fs.existsSync("output")) fs.mkdirSync("output");

const upload = multer({ dest: "uploads/" });

/* ================= XLS → XLSX ================= */
function convertXlsToXlsx(inputPath) {
  const wb = XLSX.readFile(inputPath, { type: "binary" });
  const outPath = inputPath + ".xlsx";
  XLSX.writeFile(wb, outPath, { bookType: "xlsx" });
  return outPath;
}

const DEBUG_PT = true;

const ADDRESS_STOPWORDS = [
  "JL",
  "JALAN",
  "STREET",
  "RT",
  "RW",
  "KEL",
  "DESA",
  "KEC",
  "KAB",
  "KOTA",
  "PROVINSI",
  "ZIP",
  "BREBES",
  "JAWA",
  "TENGAH",
];

/* ================= COMPANY ================= */
function extractCompanyName(workbook) {
  console.log("\n========== PT DETECTION DEBUG ==========");
  const blacklist = ["CHINLI PLASTIC MATERIALS"];

  for (const sheet of workbook.worksheets) {
    console.log("\nSheet:", sheet.name);

    for (let r = 1; r <= Math.min(sheet.rowCount, 50); r++) {
      const row = sheet.getRow(r);

      for (let c = 1; c <= row.cellCount; c++) {
        const cell = row.getCell(c);
        const raw = getCellText(cell);
        if (!raw) continue;

        const text = raw.replace(/\s+/g, " ").toUpperCase().trim();

        if (!text.includes("PT")) continue;

        console.log(`\n[${sheet.name}] R${r}C${c}`);
        console.log("RAW:", raw);
        console.log("TEXT:", text);

        if (/PT\.?\s+[A-Z]{2,5}[-\d]/.test(text)) {
          console.log("⛔ SKIPPED (looks like code: PT CPMI / PT CPM-xxx)");
          continue;
        }

        const m = text.match(/\bPT\.?\s+([A-Z ]{5,})/);

        if (!m) {
          console.log("❌ PT found but regex failed");
          continue;
        }

        let name = m[1];

        // potong jika mulai alamat
        for (const w of ADDRESS_STOPWORDS) {
          const i = name.indexOf(" " + w);
          if (i !== -1) {
            name = name.substring(0, i);
          }
        }

        name = name
          .split("INDONESIA")[0]
          .split("TBK")[0]
          .split("LTD")[0]
          .split("LIMITED")[0]
          .trim();

        // ❌ blacklist filter
        if (blacklist.some((b) => name.includes(b))) {
          console.log("⛔ BLACKLISTED:", name);
          continue;
        }

        console.log("➡️ Parsed name:", name);

        if (name.split(" ").length >= 2) {
          console.log("✅ ACCEPTED:", name);
          console.log("=======================================\n");
          return name;
        } else {
          console.log("❌ Rejected: only one word");
        }
      }
    }
  }

  console.log("❌ NO COMPANY FOUND");
  console.log("=======================================\n");
  return "UNKNOWN";
}

function makeInitials(name) {
  return name
    .replace(/PT\.?/i, "")
    .trim()
    .split(/\s+/)
    .filter((w) => w.length > 1)
    .map((w) => w[0])
    .join("")
    .toUpperCase();
}

function getCellText(cell) {
  if (!cell || cell.value == null) return "";

  if (typeof cell.value === "string") return cell.value;

  // formula cell
  if (cell.value.result) return String(cell.value.result);

  // rich text
  if (cell.value.richText) {
    return cell.value.richText.map((t) => t.text).join("");
  }

  return "";
}

/* ================= DETECT DOC TYPE ================= */
function detectSheetType(sheet) {
  const max = Math.min(sheet.rowCount, 50);
  for (let r = 1; r <= max; r++) {
    const row = sheet.getRow(r);
    for (let c = 1; c <= row.cellCount; c++) {
      const cell = row.getCell(c);
      if (typeof cell.value !== "string") continue;

      const t = cell.value.toUpperCase();
      if (t.includes("INVOICE")) return "INV";
      if (t.includes("PACKING LIST") || t.includes("PACKINGLIST")) return "PL";
      if (t.includes("SURAT JALAN")) return "SJ";
    }
  }
  return null;
}

/* ================= DOC NUMBER ================= */
function extractDocNumber(sheet, type) {
  const patterns = {
    INV: /(CPMI[\- ]?\d{4}[\- ]?\d+[A-Z]*)/i,
    PL: /(CPMI[\- ]?\d{4}[\- ]?\d+[A-Z]*)/i,
    SJ: /(CM[\- ]?\d+)/i,
  };
  const regex = patterns[type];
  if (!regex) return "";

  for (const row of sheet._rows || []) {
    if (!row) continue;
    for (const cell of row._cells || []) {
      if (!cell || typeof cell.value !== "string") continue;
      const m = cell.value.match(regex);
      if (m) return m[1].replace(/\s+/g, "-");
    }
  }
  return "";
}

/* ================= UPLOAD ================= */
app.post("/upload", upload.single("file"), async (req, res) => {
  try {
    let filePath = req.file.path;
    if (path.extname(req.file.originalname).toLowerCase() === ".xls") {
      filePath = convertXlsToXlsx(filePath);
    }

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);

    const company = extractCompanyName(workbook);
    const initials = makeInitials(company);

    const files = [];

    for (const sheet of workbook.worksheets) {
      const docType = detectSheetType(sheet);
      if (!docType) continue; // skip non document sheets

      const docNo = extractDocNumber(sheet, docType);

      const newWB = new ExcelJS.Workbook();
      const newWS = newWB.addWorksheet(sheet.name);

      sheet.columns.forEach((col) => {
        newWS.getColumn(col.number).width = col.width;
      });

      sheet.eachRow({ includeEmpty: true }, (row, r) => {
        const newRow = newWS.getRow(r);
        row.eachCell({ includeEmpty: true }, (cell, c) => {
          const newCell = newRow.getCell(c);
          if (cell.model?.result !== undefined)
            newCell.value = cell.model.result;
          else newCell.value = cell.value;
          newCell.style = JSON.parse(JSON.stringify(cell.style || {}));
        });
        newRow.height = row.height;
      });

      if (sheet._merges) {
        const merges =
          sheet._merges instanceof Map
            ? Array.from(sheet._merges.values())
            : Object.values(sheet._merges);
        merges.forEach((m) => {
          if (m?.model)
            newWS.mergeCells(
              m.model.top,
              m.model.left,
              m.model.bottom,
              m.model.right
            );
        });
      }

      const label = docNo ? `PT. ${initials}-${docNo}` : `PT. ${initials}`;

      const outFile = path.join("output", `${label} ${docType}.xlsx`);
      await newWB.xlsx.writeFile(outFile);

      files.push({
        name: path.basename(outFile),
        file: "/output/" + path.basename(outFile),
      });
    }

    fs.unlinkSync(filePath);
    res.json(files);
  } catch (e) {
    console.error(e);
    res.status(500).json({ error: e.message });
  }
});

app.listen(3000, () => {
  console.log("Excel Splitter PRO running at http://localhost:3000");
});
