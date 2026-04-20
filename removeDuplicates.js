"use strict";

const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");
const { states } = require("./util");

const FILTER_ROOT = path.join(__dirname, "filtered");

const completedStates = states
  .map(s => s.stateName)
  .filter(stateName =>
    fs.existsSync(path.join(FILTER_ROOT, stateName))
  );

async function processState() {

  for (const stateName of completedStates) {

    const stateFolder = path.join(FILTER_ROOT, stateName);
    if (!fs.existsSync(stateFolder)) continue;

    const districts = fs.readdirSync(stateFolder);

    for (const district of districts) {

      const districtFolder = path.join(stateFolder, district);
      if (!fs.statSync(districtFolder).isDirectory()) continue;

      await processDistrict(districtFolder, district);
    }
  }

  console.log("\n🎉 Duplicate separation completed");
}

async function processDistrict(folder, districtName) {

  const file9Path = path.join(folder, `${districtName}_9to10.xlsx`);
  const file11Path = path.join(folder, `${districtName}_11to12.xlsx`);

  if (!fs.existsSync(file9Path) || !fs.existsSync(file11Path)) return;

  console.log(`📄 Processing: ${districtName}`);

  const wb9 = new ExcelJS.Workbook();
  const wb11 = new ExcelJS.Workbook();

  await wb9.xlsx.readFile(file9Path);
  await wb11.xlsx.readFile(file11Path);

  const sh9 = wb9.worksheets[0];
  const sh11 = wb11.worksheets[0];

  const headers = sh9.getRow(1).values.slice(1);

  const idIndex = headers.indexOf("School ID") + 1;

  if (!idIndex) {
    console.log("⚠ School ID column missing");
    return;
  }

  const map9 = new Map();
  const map11 = new Map();

  // Store rows from 9to10
  for (let i = 2; i <= sh9.rowCount; i++) {
    const row = sh9.getRow(i);
    const id = row.getCell(idIndex).value;
    if (id) map9.set(id, row.values.slice(1));
  }

  // Store rows from 11to12
  for (let i = 2; i <= sh11.rowCount; i++) {
    const row = sh11.getRow(i);
    const id = row.getCell(idIndex).value;
    if (id) map11.set(id, row.values.slice(1));
  }

  const duplicates = [];
  const unique9 = [];
  const unique11 = [];

  for (const [id, row] of map9) {
    if (map11.has(id)) {
      duplicates.push(row);
    } else {
      unique9.push(row);
    }
  }

  for (const [id, row] of map11) {
    if (!map9.has(id)) {
      unique11.push(row);
    }
  }

  // Create new workbooks
  const out9 = new ExcelJS.Workbook();
  const out11 = new ExcelJS.Workbook();
  const outDup = new ExcelJS.Workbook();

  const s9 = out9.addWorksheet("Schools");
  const s11 = out11.addWorksheet("Schools");
  const sDup = outDup.addWorksheet("Schools");

  s9.addRow(headers);
  s11.addRow(headers);
  sDup.addRow(headers);

  unique9.forEach(r => s9.addRow(r));
  unique11.forEach(r => s11.addRow(r));
  duplicates.forEach(r => sDup.addRow(r));

  await out9.xlsx.writeFile(file9Path);
  await out11.xlsx.writeFile(file11Path);
  await outDup.xlsx.writeFile(
    path.join(folder, `${districtName}_9to10_and_11to12.xlsx`)
  );

  console.log(
    `   ✔ Unique 9-10: ${unique9.length}, Unique 11-12: ${unique11.length}, Duplicates: ${duplicates.length}`
  );
}

processState();
