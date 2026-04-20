"use strict";

const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");
const pLimit = require("p-limit").default;

const ROOT_DIR = path.join(__dirname, "files");
const FILTER_ROOT = path.join(__dirname, "filtered_csv");

const completedStates = [
  "ANDAMAN & NICOBAR ISLANDS",
  "ANDHRA PRADESH",
  "ARUNACHAL PRADESH"
];

const limit = pLimit(2); // lower = faster disk stability

async function splitAllStates() {

  for (const stateName of completedStates) {

    const stateFolder = path.join(ROOT_DIR, stateName);
    if (!fs.existsSync(stateFolder)) continue;

    const files = fs.readdirSync(stateFolder)
      .filter(f => f.endsWith(".xlsx"));

    console.log(`\n📍 STATE: ${stateName}`);

    await Promise.all(
      files.map(file =>
        limit(() => processDistrict(stateName, file))
      )
    );
  }

  console.log("\n🎉 CSV SPLIT COMPLETED");
}

async function processDistrict(stateName, file) {

  const districtName = path.parse(file).name;
  const filePath = path.join(ROOT_DIR, stateName, file);

  const districtFolder = path.join(
    FILTER_ROOT,
    stateName,
    districtName
  );

  if (fs.existsSync(districtFolder)) {
    console.log(`✔ Skipping ${districtName}`);
    return;
  }

  console.log(`📄 Processing ${districtName}`);

  fs.mkdirSync(districtFolder, { recursive: true });

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  const sheet = workbook.worksheets[0];

  const headers = [];
  const headerRow = sheet.getRow(1);

  for (let i = 1; i <= sheet.columnCount; i++) {
    headers.push(headerRow.getCell(i).value);
  }

  const lowIndex = headers.indexOf("Low Class") + 1;
  const highIndex = headers.indexOf("High Class") + 1;

  if (!lowIndex || !highIndex) {
    console.log(`⚠ Missing columns in ${districtName}`);
    return;
  }

  const file9 = fs.createWriteStream(
    path.join(districtFolder, "9to10.csv")
  );

  const file11 = fs.createWriteStream(
    path.join(districtFolder, "11to12.csv")
  );

  const fileOthers = fs.createWriteStream(
    path.join(districtFolder, "others.csv")
  );

  // Write headers
  file9.write(headers.join(",") + "\n");
  file11.write(headers.join(",") + "\n");
  fileOthers.write(headers.join(",") + "\n");

  for (let r = 2; r <= sheet.rowCount; r++) {

    const row = sheet.getRow(r);

    const values = [];
    for (let c = 1; c <= sheet.columnCount; c++) {
      values.push(row.getCell(c).value ?? "");
    }

    const low = Number(row.getCell(lowIndex).value);
    const high = Number(row.getCell(highIndex).value);

    const line = values.join(",") + "\n";

    // Exclusive logic (no duplicates)
    if (high >= 11) {
      file11.write(line);
    }
    else if (high >= 9) {
      file9.write(line);
    }
    else {
      fileOthers.write(line);
    }
  }

  file9.end();
  file11.end();
  fileOthers.end();

  console.log(`   ✔ Done ${districtName}`);
}

splitAllStates();
