"use strict";

const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");
const pLimit = require("p-limit").default;

/* ===================== CONFIG ===================== */

const ROOT_DIR = path.join(__dirname, "files");
const FILTER_ROOT = path.join(__dirname, "filtered");

// ✅ Only run for completed states (edit this list)
const completedStates = [
"WEST BENGAL"
];

// Parallel district processing limit
const limit = pLimit(5);

/* ===================== MAIN ===================== */

async function splitAllStates() {

  for (const stateName of completedStates) {

    const stateFolder = path.join(ROOT_DIR, stateName);
    if (!fs.existsSync(stateFolder)) {
      console.log(`⚠ State folder not found: ${stateName}`);
      continue;
    }

    const files = fs.readdirSync(stateFolder)
      .filter(f => f.endsWith(".xlsx"));

    console.log(`\n📍 STATE: ${stateName} (${files.length} districts)`);

    await Promise.all(
      files.map(file =>
        limit(() => processDistrict(stateName, file))
      )
    );
  }

  console.log("\n🎉 ALL STATES SPLIT SUCCESSFULLY");
}

/* ===================== DISTRICT PROCESS ===================== */

async function processDistrict(stateName, file) {

  const districtName = path.parse(file).name;
  const filePath = path.join(ROOT_DIR, stateName, file);
  const districtFolder = path.join(FILTER_ROOT, stateName, districtName);

  if (fs.existsSync(districtFolder)) {
    console.log(`✔ Skipped: ${districtName}`);
    return;
  }

  fs.mkdirSync(districtFolder, { recursive: true });

  const reader = new ExcelJS.stream.xlsx.WorkbookReader(filePath);

 const wb9 = new ExcelJS.stream.xlsx.WorkbookWriter({
  filename: path.join(districtFolder, `${districtName}_9to10.xlsx`)
});

const wb11 = new ExcelJS.stream.xlsx.WorkbookWriter({
  filename: path.join(districtFolder, `${districtName}_11to12.xlsx`)
});

const wbOther = new ExcelJS.stream.xlsx.WorkbookWriter({
  filename: path.join(districtFolder, `${districtName}_others.xlsx`)
});

  const sh9 = wb9.addWorksheet("Schools");
  const sh11 = wb11.addWorksheet("Schools");
  const shOther = wbOther.addWorksheet("Schools");

  let headers = [];
  let lowIndex = 0;
  let highIndex = 0;

  for await (const worksheet of reader) {
    for await (const row of worksheet) {

      if (row.number === 1) {

        headers = row.values.slice(1);

        lowIndex = headers.indexOf("Low Class") + 1;
        highIndex = headers.indexOf("High Class") + 1;

        sh9.addRow(headers).commit();
        sh11.addRow(headers).commit();
        shOther.addRow(headers).commit();

        continue;
      }

      const values = row.values.slice(1);

      const low = Number(row.getCell(lowIndex).value);
      const high = Number(row.getCell(highIndex).value);

      // Allow duplicates (1–12 appears in both)

      if (low <= 10 && high >= 9) {
        sh9.addRow(values).commit();
      }

      if (low <= 12 && high >= 11) {
        sh11.addRow(values).commit();
      }

      if (!(low <= 10 && high >= 9) &&
          !(low <= 12 && high >= 11)) {
        shOther.addRow(values).commit();
      }
    }
  }

  await wb9.commit();
  await wb11.commit();
  await wbOther.commit();

  console.log(`✔ Done: ${districtName}`);
}



/* ===================== RUN ===================== */

splitAllStates();



