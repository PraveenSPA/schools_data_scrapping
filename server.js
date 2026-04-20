"use strict";

/* ===================== IMPORTS ===================== */
const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");
const puppeteer = require("puppeteer");
const axios = require("axios");
const pLimit = require("p-limit").default;
const https = require("https");
const { states } = require("./util");

/* ===================== CONSTANTS ===================== */
const YEAR_ID = 11;
const BASE_URL = "https://kys.udiseplus.gov.in/webapp/api";
const ROOT_DIR = path.join(__dirname, "files");

/* ===================== GLOBAL LIMITER ===================== */
const GLOBAL_LIMIT = pLimit(22);

/* ===================== GLOBAL AXIOS ===================== */
let api = null;

/* ===================== 🔒 MASTER COLUMN SCHEMA ===================== */
const MASTER_COLUMNS = new Set();

/* ===================== HELPERS ===================== */
function sleep(ms) {
  return new Promise((r) => setTimeout(r, ms));
}

function safeName(name) {
  return name.replace(/[<>:"/\\|?*]+/g, "_");
}

function isDistrictAlreadySaved(stateName, districtName) {
  return fs.existsSync(
    path.join(ROOT_DIR, stateName, `${safeName(districtName)}.xlsx`)
  );
}

function normalizeEmail(email) {
  if (!email) return "";
  return email.replace(/\[at\]/gi, "@").replace(/\[dot\]/gi, ".");
}

function chunkArray(arr, size) {
  const out = [];
  for (let i = 0; i < arr.length; i += size) {
    out.push(arr.slice(i, i + size));
  }
  return out;
}

/* ===================== LOGIN ===================== */
async function loginAndGetAxios() {
  console.log("🔐 Creating / refreshing session...");

  const browser = await puppeteer.launch({
    headless: "new",
    args: ["--no-sandbox", "--disable-setuid-sandbox"],
  });

  const page = await browser.newPage();
  await page.goto("https://kys.udiseplus.gov.in", {
    waitUntil: "networkidle2",
    timeout: 0,
  });

  const cookies = await page.cookies();
  await browser.close();

  api = axios.create({
    baseURL: BASE_URL,
    timeout: 25000,
    headers: {
      Cookie: cookies.map((c) => `${c.name}=${c.value}`).join("; "),
      Accept: "application/json",
      "X-Requested-With": "XMLHttpRequest",
    },
    httpsAgent: new https.Agent({ keepAlive: true, maxSockets: 30 }),
  });
}

/* ===================== RETRY ===================== */
async function withRetry(fn, retries = 4) {
  let lastErr;
  for (let i = 0; i < retries; i++) {
    try {
      return await fn();
    } catch (err) {
      lastErr = err;
      const status = err?.response?.status;

      if (status === 401 || status === 403) {
        await loginAndGetAxios();
        continue;
      }

      if (status === 503) {
        await sleep(60000 + i * 30000);
        continue;
      }

      await sleep(3000 + i * 2000);
    }
  }
  throw lastErr;
}

/* ===================== API CALLS ===================== */
const getDistricts = (stateId) =>
  withRetry(async () => {
    const res = await api.get("/districts", {
      params: { stateId, yearId: 0 },
    });
    return res.data?.data || [];
  });

const getSchools = (stateId, districtId) =>
  withRetry(async () => {
    const res = await api.get("/search-school/by-region", {
      params: { stateId, districtId },
    });
    return res.data?.data?.content || [];
  });

/* ===================== FETCH SCHOOL ===================== */
async function fetchOneSchool(schoolId) {
  return GLOBAL_LIMIT(() =>
    withRetry(async () => {
      const [
        byYear,
        report,
        facility,
        profile,
        s1,
        s2,
        s3,
        s4,
        s5,
      ] = await Promise.all([
        api.get("/school/by-year", { params: { schoolId, action: 2 } }),
        api.get("/school/report-card", { params: { schoolId, yearId: YEAR_ID } }),
        api.get("/school/facility", { params: { schoolId, yearId: YEAR_ID } }),
        api.get("/school/profile", { params: { schoolId, yearId: YEAR_ID } }),
        api.get("/getSocialData", { params: { flag: 1, schoolId, yearId: YEAR_ID } }),
        api.get("/getSocialData", { params: { flag: 2, schoolId, yearId: YEAR_ID } }),
        api.get("/getSocialData", { params: { flag: 3, schoolId, yearId: YEAR_ID } }),
        api.get("/getSocialData", { params: { flag: 4, schoolId, yearId: YEAR_ID } }),
        api.get("/getSocialData", { params: { flag: 5, schoolId, yearId: YEAR_ID } }),
      ]);

      return {
        byYear: byYear.data?.data || {},
        report: report.data?.data || {},
        facility: facility.data?.data || {},
        profile: profile.data?.data || {},
        social: [s1, s2, s3, s4, s5].map((x) => x.data?.data),
      };
    })
  );
}

/* ===================== APPENDERS ===================== */
function appendData(row, data, prefix) {
  if (!data) return;
  const skip = [
    "schoolName",
    "address",
    "email",
    "pincode",
    "stateName",
    "districtName",
    "blockName",
    "highClass",
    "lowClass",
  ];
  for (const k of Object.keys(data)) {
    if (!skip.includes(k)) row[`${prefix}_${k}`] = data[k];
  }
}

function appendSocialData(row, social, prefix) {
  if (!social) return;
  if (social.finalTotal !== undefined) {
    row[`${prefix}_finalTotal`] = social.finalTotal;
    row[`${prefix}_boys`] = social.rowBoyTotal;
    row[`${prefix}_girls`] = social.rowGirlTotal;
  }
  for (const r of social.schEnrollmentYearDataDTOS || []) {
    if (!r.enrollmentName) continue;
    row[`${prefix}_${r.enrollmentName}_boys`] = r.rowBoyTotal;
    row[`${prefix}_${r.enrollmentName}_girls`] = r.rowGirlTotal;
    row[`${prefix}_${r.enrollmentName}_total`] = r.rowTotal;
  }
}

function getTargetFolder(lowClass, highClass) {
  if (!lowClass || !highClass) return null;

  // If school contains 9 or 10
  if (lowClass <= 10 && highClass >= 9) {
    return "9to10th";
  }

  // If school contains 11 or 12
  if (lowClass <= 12 && highClass >= 11) {
    return "11to12th";
  }

  return null;
}


/* ===================== MAIN ===================== */
async function scrape() {
  await loginAndGetAxios();
  if (!fs.existsSync(ROOT_DIR)) fs.mkdirSync(ROOT_DIR, { recursive: true });

  for (const state of states) {
    console.log(`📍 STATE: ${state.stateName}`);
    const stateFolder = path.join(ROOT_DIR, state.stateName);
    fs.mkdirSync(stateFolder, { recursive: true });

    const districts = await getDistricts(state.stateId);
    console.log(`📊 ${districts.length} districts`);

    for (const district of districts) {
      if (isDistrictAlreadySaved(state.stateName, district.districtName)) continue;

      const schools = await getSchools(state.stateId, district.districtId);
      if (!schools.length) continue;

      const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({
        filename: path.join(stateFolder, `${safeName(district.districtName)}.xlsx`),
      });

      const workbooks = {};

for (const chunk of chunkArray(schools, 250)) {
  for (const s of chunk) {

    const data = await fetchOneSchool(s.schoolId);

    const row = {
      "School ID": s.schoolId,
      "School Name": data.report.schoolName || "",
      Email: normalizeEmail(data.profile.email || ""),
      Address: data.profile.address || "",
      "Low Class": data.report.lowClass || "",
      "High Class": data.report.highClass || "",
      State: data.byYear.stateName || "",
      District: data.byYear.districtName || "",
      Block: data.byYear.blockName || "",
      Pincode: data.byYear.pincode || "",
    };

    appendData(row, data.report, "report");
    appendData(row, data.facility, "facility");
    appendData(row, data.profile, "profile");
    data.social.forEach((soc, i) =>
      appendSocialData(row, soc, `social${i + 1}`)
    );

    const low = data.report.lowClass;
    const high = data.report.highClass;

    const targets = [];

    // If school has 9 or 10
    if (low <= 10 && high >= 9) {
      targets.push("9to10th");
    }

    // If school has 11 or 12
    if (low <= 12 && high >= 11) {
      targets.push("11to12th");
    }

    for (const category of targets) {

      if (!workbooks[category]) {

        const folderPath = path.join(ROOT_DIR, category, state.stateName);
        fs.mkdirSync(folderPath, { recursive: true });

        const filePath = path.join(
          folderPath,
          `${safeName(district.districtName)}.xlsx`
        );

        const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({
          filename: filePath,
        });

        const sheet = workbook.addWorksheet("Schools");

        workbooks[category] = { workbook, sheet, headerSet: false };
      }

      const { sheet, headerSet } = workbooks[category];

      if (!headerSet) {
        sheet.columns = Object.keys(row).map((k) => ({
          header: k,
          key: k,
          width: 25,
        }));
        workbooks[category].headerSet = true;
      }

      sheet.addRow(row).commit();
    }
  }
}

// Commit all workbooks
for (const key in workbooks) {
  await workbooks[key].sheet.commit();
  await workbooks[key].workbook.commit();
}

  await validateExistingExcels();

}

// async function validateAndCleanupExcel(filePath, minColumns = 200) {
//   try {
//     const wb = new ExcelJS.Workbook();
//     await wb.xlsx.readFile(filePath);

//     const sheet = wb.worksheets[0];
//     const columnCount = sheet.columnCount;

//     if (columnCount <= minColumns) {
//       await fs.promises.unlink(filePath);
//       console.log(
//         `🗑️ Deleted (only ${columnCount} columns): ${path.basename(filePath)}`
//       );
//       return false;
//     }

//     console.log(
//       `✅ Kept (${columnCount} columns): ${path.basename(filePath)}`
//     );
//     return true;
//   } catch (err) {
//     console.error(`❌ Validation failed for ${filePath}`, err.message);
//     return false;
//   }
// }

async function validateAndMoveExcel(
  filePath,
  stateName,
  minColumns = 200
) {
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);

    const sheet = wb.worksheets[0];
    const columnCount = sheet.columnCount;

    if (columnCount <= minColumns) {
      const rejectedRoot = path.join(ROOT_DIR, "rejected", stateName);
      await fs.promises.mkdir(rejectedRoot, { recursive: true });

      const destPath = path.join(
        rejectedRoot,
        path.basename(filePath)
      );

      await fs.promises.rename(filePath, destPath);

      console.log(
        `🔄 Moved to rejected (${columnCount} columns): ${path.basename(filePath)}`
      );
      return false;
    }

    console.log(
      `✅ Kept (${columnCount} columns): ${path.basename(filePath)}`
    );
    return true;
  } catch (err) {
    console.error(`❌ Validation failed for ${filePath}`, err.message);
    return false;
  }
}





  }
/* ===================== RUN ===================== */
}


async function validateExistingExcels() {
  console.log("🔍 Validating existing Excel files...");

  for (const state of states) {
    const stateFolder = path.join(ROOT_DIR, state.stateName);
    if (!fs.existsSync(stateFolder)) continue;

    const files = fs
      .readdirSync(stateFolder)
      .filter((f) => f.endsWith(".xlsx"));

    for (const file of files) {
      const filePath = path.join(stateFolder, file);
      await validateAndMoveExcel(filePath, state.stateName, 200);
    }
  }

  console.log("✅ Existing Excel validation completed");
}
async function addLowHighClassToExistingExcels() {
  await loginAndGetAxios();

  for (const state of states) {

    const stateFolder = path.join(ROOT_DIR, state.stateName);
    if (!fs.existsSync(stateFolder)) continue;

    const files = fs.readdirSync(stateFolder).filter(f => f.endsWith(".xlsx"));

    for (const file of files) {

      const filePath = path.join(stateFolder, file);
      console.log(`\n📄 Processing: ${filePath}`);

      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.readFile(filePath);
      const sheet = workbook.worksheets[0];
      const headerRow = sheet.getRow(1);

      let classUptoIndex = null;
      let lowColIndex = null;
      let highColIndex = null;

      // 🔍 Detect columns
      for (let i = 1; i <= sheet.columnCount; i++) {
        const val = headerRow.getCell(i).value;

        if (val === "Class upto") classUptoIndex = i;
        if (val === "Low Class") lowColIndex = i;
        if (val === "High Class") highColIndex = i;
      }

      // ✅ If already updated → skip file
      if (lowColIndex && highColIndex) {
        console.log("✔ Already updated. Skipping.");
        continue;
      }

      if (!classUptoIndex) {
        console.log("⚠ Class upto column not found. Skipping.");
        continue;
      }

      // ❌ Remove old column
      sheet.spliceColumns(classUptoIndex, 1);

      // ➕ Insert new columns
      sheet.spliceColumns(classUptoIndex, 0, [], []);
      headerRow.getCell(classUptoIndex).value = "Low Class";
      headerRow.getCell(classUptoIndex + 1).value = "High Class";

      lowColIndex = classUptoIndex;
      highColIndex = classUptoIndex + 1;

      let totalRows = sheet.rowCount - 1;
      let updatedCount = 0;

      // ⚡ Parallel fetch
      const tasks = [];

      for (let r = 2; r <= sheet.rowCount; r++) {

        const row = sheet.getRow(r);
        const schoolId = row.getCell(1).value;

        if (!schoolId) continue;

        tasks.push(
          GLOBAL_LIMIT(async () => {

            try {
              const res = await api.get("/school/report-card", {
                params: { schoolId, yearId: YEAR_ID }
              });

              const data = res.data?.data || {};

              row.getCell(lowColIndex).value = data.lowClass || "";
              row.getCell(highColIndex).value = data.highClass || "";

              row.commit();
              updatedCount++;

            } catch (err) {
              // silent fail
            }
          })
        );
      }

      await Promise.all(tasks);

      // 💾 Save safely
      try {
        await workbook.xlsx.writeFile(filePath);
        console.log(`✅ Completed: ${updatedCount}/${totalRows} schools`);
      } catch (err) {
        console.log(`❌ Save failed. File may be open.`);
      }
    }
  }

  console.log("\n🎉 ALL FILES PROCESSED");
}

// scrape();
// addLowHighClassToExistingExcels();

async function extractSelectedColumns() {

  const EXTRACT_DIR = path.join(ROOT_DIR, "extracted");
  await fs.promises.mkdir(EXTRACT_DIR, { recursive: true });

  const columnsToKeep = [
    "School ID", // ✅ Added
    "report_udiseschCode",
    "School Name",
    "State",
    "District",
    "Block",
    "Pincode",
    "Low Class",
    "High Class",
    "Email",
    "Address",
    "report_villWardName",
    "report_clusterName",
    "report_assemblyCdDesc",
    "report_schLocDesc",
    "report_schCategoryDesc",
    "report_schTypeDesc",
    "report_schMgmtStateDesc",
    "report_schMgmtNationalDesc",
    "profile_mediumOfInstrName1",
    "profile_mediumOfInstrName2",
    "profile_estdYear",
    "profile_recogYearHsec",
    "profile_boardHighSecName",
    "profile_resiSchDesc",
    "facility_bldStatus",
    "facility_bndrywallType",
    "facility_clsrmsInst",
    "facility_clsrmsGd",
    "facility_ictLabYnDesc",
    "facility_accessDthYnDesc",
    "profile_headMasterName",
    "profile_respName",
    "profile_website",
    "profile_anganwadiTchTrained",
    "profile_cceYnDesc",
    "profile_instructionalDays",
    "social5_RTE_total",
    "facility_playgroundYn",
    "facility_medchkYnDesc",
    "facility_clsrmsGd",
    "facility_othrooms",
    "facility_drinkWaterYnDesc",
    "social1_OBC_total",
    "social1_ST_total",
    "social1_SC_total",
    "social1_General_total",
    "Grand Total" // ✅ Added
  ];

  for (const state of states) {

    console.log(`\n📍 STARTING STATE: ${state.stateName}`);

    const stateFolder = path.join(ROOT_DIR, state.stateName);
    if (!fs.existsSync(stateFolder)) {
      console.log(`⚠ No folder for ${state.stateName}`);
      continue;
    }

    const extractedStateFolder = path.join(EXTRACT_DIR, state.stateName);
    await fs.promises.mkdir(extractedStateFolder, { recursive: true });

    const files = fs.readdirSync(stateFolder).filter(f => f.endsWith(".xlsx"));

    console.log(`📂 Found ${files.length} district files`);

    for (const file of files) {

      console.log(`   📄 Processing District File: ${file}`);

      const inputPath = path.join(stateFolder, file);
      const outputPath = path.join(extractedStateFolder, file);

      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.readFile(inputPath);

      const sheet = workbook.worksheets[0];

      const newWorkbook = new ExcelJS.Workbook();
      const newSheet = newWorkbook.addWorksheet("Filtered Data");

      // Create header
      newSheet.columns = columnsToKeep.map(col => ({
        header: col,
        key: col,
        width: 25
      }));

      const headerRow = sheet.getRow(1);
      const headerMap = {};

      for (let i = 1; i <= sheet.columnCount; i++) {
        const header = headerRow.getCell(i).value;
        if (columnsToKeep.includes(header)) {
          headerMap[header] = i;
        }
      }

      let rowCount = 0;

      for (let r = 2; r <= sheet.rowCount; r++) {

        const row = sheet.getRow(r);
        const newRow = {};

        for (const col of columnsToKeep) {

          if (col === "Grand Total") continue;

          if (headerMap[col]) {
            newRow[col] = row.getCell(headerMap[col]).value || "";
          } else {
            newRow[col] = "";
          }
        }

        // ✅ Calculate Grand Total
        const obc = Number(newRow["social1_OBC_total"] || 0);
        const st = Number(newRow["social1_ST_total"] || 0);
        const sc = Number(newRow["social1_SC_total"] || 0);
        const general = Number(newRow["social1_General_total"] || 0);

        newRow["Grand Total"] = obc + st + sc + general;

        newSheet.addRow(newRow);
        rowCount++;
      }

      await newWorkbook.xlsx.writeFile(outputPath);

      console.log(`   ✅ Completed ${file} | Rows: ${rowCount}`);
    }

    console.log(`✅ FINISHED STATE: ${state.stateName}`);
  }

  console.log("\n🎉 ALL STATES COMPLETED SUCCESSFULLY");
}

extractSelectedColumns();
