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