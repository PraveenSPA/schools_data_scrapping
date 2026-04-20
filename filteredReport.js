const fs = require("fs");
const path = require("path");
const xlsx = require("xlsx");

const rootFolder = "./filtered";   

/* ============================= */
/* ⚡ FAST ROW COUNTER (Accurate) */
/* ============================= */

function getRowCount(filePath) {
  try {
    const workbook = xlsx.readFile(filePath);

    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    if (!sheet || !sheet["!ref"]) return 0;

    const range = xlsx.utils.decode_range(sheet["!ref"]);

    // subtract header row
    return range.e.r;
  } catch (err) {
    return 0;
  }
}


/* ============================= */
/* ⚡ PARALLEL LIMITER */
/* ============================= */

async function processWithLimit(items, limit, handler) {
  const results = [];
  const executing = [];

  for (const item of items) {
    const p = Promise.resolve().then(() => handler(item));
    results.push(p);

    if (limit <= items.length) {
      const e = p.then(() =>
        executing.splice(executing.indexOf(e), 1)
      );
      executing.push(e);
      if (executing.length >= limit) {
        await Promise.race(executing);
      }
    }
  }

  return Promise.all(results);
}

/* ============================= */
/* 🚀 MAIN REPORT FUNCTION */
/* ============================= */

async function generateReport() {

  let total9to10 = 0;
  let total11to12 = 0;
  let totalDuplicates = 0;
  let totalOthers = 0;

  if (!fs.existsSync(rootFolder)) {
    console.log("❌ Filtered folder not found");
    return;
  }

  const states = fs.readdirSync(rootFolder)
    .filter(name =>
      fs.statSync(path.join(rootFolder, name)).isDirectory()
    );

  for (const state of states) {

    console.log(`\n🔄 Processing State: ${state}`);

    const statePath = path.join(rootFolder, state);

    const districts = fs.readdirSync(statePath)
      .filter(name =>
        fs.statSync(path.join(statePath, name)).isDirectory()
      );

    const filesToProcess = [];

    districts.forEach(district => {

      const districtPath = path.join(statePath, district);

      filesToProcess.push({
        type: "duplicates",
        path: path.join(districtPath, `${district}_9to10_and_11to12.xlsx`)
      });

      filesToProcess.push({
        type: "9to10",
        path: path.join(districtPath, `${district}_9to10.xlsx`)
      });

      filesToProcess.push({
        type: "11to12",
        path: path.join(districtPath, `${district}_11to12.xlsx`)
      });

      filesToProcess.push({
        type: "others",
        path: path.join(districtPath, `${district}_others.xlsx`)
      });

    });

    await processWithLimit(filesToProcess, 15, async (file) => {

      if (!fs.existsSync(file.path)) return;

      const count = getRowCount(file.path);

      if (file.type === "duplicates")
        totalDuplicates += count;

      else if (file.type === "9to10")
        total9to10 += count;

      else if (file.type === "11to12")
        total11to12 += count;

      else if (file.type === "others")
        totalOthers += count;
    });

    console.log(`✅ Completed State: ${state}`);
  }

  const grandTotal =
    total9to10 +
    total11to12 +
    totalDuplicates +
    totalOthers;

  console.log("\n======================================");
  console.log("CATEGORY-WISE GRAND TOTAL REPORT");
  console.log("======================================");
  console.log("9to10 Total        :", total9to10);
  console.log("11to12 Total       :", total11to12);
  console.log("Duplicates Total   :", totalDuplicates);
  console.log("Others Total       :", totalOthers);
  console.log("--------------------------------------");
  console.log("GRAND TOTAL        :", grandTotal);
  console.log("======================================");
}

generateReport();
