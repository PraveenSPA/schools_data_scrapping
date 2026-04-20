const fs = require("fs");
const path = require("path");
const xlsx = require("xlsx");

const rootFolder = "./files";
const outputFile = "report.txt";

// Reset report file
fs.writeFileSync(outputFile, "Excel Records Report\n\n", "utf8");

/* -------------------- helpers -------------------- */

function logToFile(message) {
  fs.appendFileSync(outputFile, message + "\n", "utf8");
}

/**
 * Fast row counter using sheet !ref
 * Skips bad / corrupted Excel files safely
 */
function getRowCountFromExcel(filePath) {
  try {
    const workbook = xlsx.readFile(filePath, {
      cellDates: false,
      cellNF: false,
      cellText: false,
      dense: false,
    });

    let totalRows = 0;

    workbook.SheetNames.forEach((sheetName) => {
      const sheet = workbook.Sheets[sheetName];
      if (!sheet || !sheet["!ref"]) return;

      const range = xlsx.utils.decode_range(sheet["!ref"]);

      // range.e.r is zero-based, header usually on row 1
      totalRows += range.e.r;
    });

    return totalRows;
  } catch (err) {
    logToFile(`❌ ERROR: ${path.basename(filePath)}`);
    logToFile(`   Reason: ${err.message}\n`);
    return 0;
  }
}

/* -------------------- main logic -------------------- */

function countRecords() {
  let grandTotal = 0;

  if (!fs.existsSync(rootFolder)) {
    console.error("Root folder does not exist:", rootFolder);
    return;
  }

  const folders = fs
    .readdirSync(rootFolder)
    .filter((name) =>
      fs.statSync(path.join(rootFolder, name)).isDirectory()
    );

  folders.forEach((folder) => {
    const folderPath = path.join(rootFolder, folder);
    let folderTotal = 0;

    const files = fs
      .readdirSync(folderPath)
      .filter(
        (file) =>
          file.endsWith(".xlsx") &&
          !file.startsWith("~$") // skip temp Excel files
      );

    logToFile(`📁 Folder: ${folder}`);

    files.forEach((file) => {
      const filePath = path.join(folderPath, file);
      const rows = getRowCountFromExcel(filePath);

      logToFile(`  📄 ${file} → ${rows} records`);
      folderTotal += rows;
    });

    logToFile(`📂 Folder "${folder}" Total → ${folderTotal} records\n`);
    grandTotal += folderTotal;
  });

  logToFile(`✅ GRAND TOTAL RECORDS: ${grandTotal}`);
  console.log("✔ Report generated:", outputFile);
}

/* -------------------- run -------------------- */

countRecords();
