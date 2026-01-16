const express = require("express");
const multer = require("multer");
const ExcelJS = require("exceljs");
const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");

const app = express();
app.use(express.static("public"));
app.use("/output", express.static("output"));

/* ================= INIT ================= */
["uploads", "output"].forEach((dir) => {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir);
});

const upload = multer({ dest: "uploads/" });

/* ================= XLS → XLSX ================= */
function convertXlsToXlsx(inputPath) {
  const wb = XLSX.readFile(inputPath, { type: "binary" });
  const outPath = inputPath + ".xlsx";
  XLSX.writeFile(wb, outPath, { bookType: "xlsx" });
  return outPath;
}

/* ================= CELL UTIL ================= */
function getCellText(cell) {
  if (!cell) return "";

  // 🔥 ExcelJS merge-safe handling
  if (cell.master) cell = cell.master;

  const v = cell.value;
  if (v == null) return "";

  if (typeof v === "string") return v;

  if (v.richText) return v.richText.map((t) => t.text).join("");

  if (v.result !== undefined) return String(v.result);

  return String(v);
}

/* ================= COMPANY ================= */
const ADDRESS_STOPWORDS = [
  "JL",
  "JALAN",
  "RT",
  "RW",
  "DESA",
  "KEC",
  "KAB",
  "KOTA",
  "PROVINSI",
  "ZIP",
  "JAWA",
];

function extractCompanyName(workbook) {
  const blacklist = ["CHINLI PLASTIC MATERIALS"];

  for (const sheet of workbook.worksheets) {
    for (let r = 1; r <= Math.min(sheet.rowCount, 50); r++) {
      const row = sheet.getRow(r);
      for (let c = 1; c <= row.cellCount; c++) {
        let text = getCellText(row.getCell(c))
          .replace(/\s+/g, " ")
          .toUpperCase()
          .trim();

        if (!text.includes("PT")) continue;
        if (/PT\.?\s+[A-Z]{2,5}[-\d]/.test(text)) continue;

        const m = text.match(/\bPT\.?\s+([A-Z ]{5,})/);
        if (!m) continue;

        let name = m[1];

        for (const w of ADDRESS_STOPWORDS) {
          const i = name.indexOf(" " + w);
          if (i !== -1) name = name.substring(0, i);
        }

        name = name
          .split("INDONESIA")[0]
          .split("TBK")[0]
          .split("LTD")[0]
          .trim();

        if (blacklist.some((b) => name.includes(b))) continue;
        if (name.split(" ").length >= 2) return name;
      }
    }
  }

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

/* ================= SHEET TYPE ================= */
function normalizeSheetName(name) {
  return name
    .toUpperCase()
    .replace(/[\s_\-]+/g, " ")
    .trim();
}

function findItemColumn(sheet) {
  for (let r = 1; r <= 15; r++) {
    const row = sheet.getRow(r);
    for (let c = 1; c <= row.cellCount; c++) {
      const t = getCellText(row.getCell(c)).toUpperCase();
      if (
        t.includes("ITEM") ||
        t.includes("DESCRIPTION") ||
        t.includes("URAIAN") ||
        t.includes("NAMA BARANG")
      ) {
        return c;
      }
    }
  }
  return null;
}

function isInvoiceJasa(sheet) {
  const itemCol = findItemColumn(sheet);
  if (!itemCol) return false;

  let jasaRows = 0;

  for (let r = 1; r <= sheet.rowCount; r++) {
    const text = getCellText(sheet.getRow(r).getCell(itemCol))
      .toUpperCase()
      .trim();

    if (text.startsWith("JASA ") || text.includes(" JASA")) jasaRows++;
  }

  return jasaRows >= 2;
}

function detectSheetType(sheet) {
  const name = normalizeSheetName(sheet.name);

  // ================= PRIORITY 1: NAMA SHEET =================
  if (name === "INV JASA" || name.startsWith("INV JASA") || name === "JASA")
    return "INVJASA";

  if (name === "INV" || name.startsWith("INV ")) return "INV";
  if (name === "SJ" || name.startsWith("SJ")) return "SJ";
  if (name === "PL" || name.startsWith("PL")) return "PL";

  // ================= PRIORITY 2: HEADER SAJA =================
  let hasInvoice = false;
  let hasPL = false;
  let hasSJ = false;

  // 🔥 BATASI KE HEADER (misal 10 baris pertama)
  const HEADER_ROWS = Math.min(sheet.rowCount, 10);

  for (let r = 1; r <= HEADER_ROWS; r++) {
    const row = sheet.getRow(r);
    for (let c = 1; c <= row.cellCount; c++) {
      const t = getCellText(row.getCell(c)).toUpperCase();
      if (!t) continue;

      // Judul dokumen
      if (t === "INVOICE") hasInvoice = true;
      if (t === "PACKING LIST") hasPL = true;
      if (t === "SURAT JALAN") hasSJ = true;
    }
  }

  if (hasInvoice) return "INV";
  if (hasPL) return "PL";
  if (hasSJ) return "SJ";

  return null;
}

/* ================= DOC NUMBER ================= */
function normalizeText(text) {
  if (!text) return "";

  return (
    text
      // samakan semua dash (– — ‐ dll) jadi "-"
      .replace(/[‐-‒–—―]/g, "-")
      // colon fullwidth → colon biasa
      .replace(/[：]/g, ":")
      // non-breaking space → space
      .replace(/\u00A0/g, " ")
      // rapikan spasi
      .replace(/\s+/g, " ")
      .trim()
  );
}

function extractDocNumber(sheet, type) {
  const patterns = {
    INV: {
      allow: /^CPMI-/,
      regex: /(CPMI-\d{4}-\d{5})/i,
    },
    INVJASA: {
      allow: /^CPMI-/,
      regex: /(CPMI-\d{4}-\d{5})/i,
    },
    PL: {
      allow: /^CPMI-/,
      regex: /(CPMI-\d{4}-\d{5})/i,
    },
    SJ: {
      allow: /^CM-/,
      regex: /(CM-\d{4}-\d+)/i,
    },
  };

  const rule = patterns[type];
  if (!rule) return "";

  for (let r = 1; r <= Math.min(sheet.rowCount, 40); r++) {
    const row = sheet.getRow(r);

    let rowText = "";
    for (let c = 1; c <= row.cellCount; c++) {
      rowText += " " + getCellText(row.getCell(c));
    }

    rowText = normalizeText(rowText).toUpperCase();

    const match = rowText.match(rule.regex);
    if (!match) continue;

    const found = match[1];

    // 🔥 FILTER FINAL: pastikan prefix sesuai sheet type
    if (!rule.allow.test(found)) continue;

    return found;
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
      const type = detectSheetType(sheet);
      if (!type) continue;

      const docNo = extractDocNumber(sheet, type);

      const newWB = new ExcelJS.Workbook();
      const newWS = newWB.addWorksheet(sheet.name);

      sheet.columns.forEach((c) => {
        newWS.getColumn(c.number).width = c.width;
      });

      sheet.eachRow({ includeEmpty: true }, (row, r) => {
        const newRow = newWS.getRow(r);
        row.eachCell({ includeEmpty: true }, (cell, c) => {
          newRow.getCell(c).value =
            cell.model?.result !== undefined ? cell.model.result : cell.value;
          newRow.getCell(c).style = JSON.parse(
            JSON.stringify(cell.style || {})
          );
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

      const suffix = type === "INVJASA" ? "INV JASA" : type;
      const outFile = path.join("output", `${label} ${suffix}.xlsx`);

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

/* ================= SERVER ================= */
app.listen(3000, () => {
  console.log("Excel Splitter PRO running at http://localhost:3000");
});
