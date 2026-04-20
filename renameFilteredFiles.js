"use strict";

const fs = require("fs");
const path = require("path");

const FILTER_ROOT = path.join(__dirname, "filtered");

// Only rename inside this state (edit if needed)
const states = [];

async function renameFiles() {

  for (const stateName of states) {

    const stateFolder = path.join(FILTER_ROOT, stateName);

    if (!fs.existsSync(stateFolder)) {
      console.log(`⚠ State folder not found: ${stateName}`);
      continue;
    }

    const districts = fs.readdirSync(stateFolder);

    for (const district of districts) {

      const districtFolder = path.join(stateFolder, district);
      if (!fs.statSync(districtFolder).isDirectory()) continue;

      console.log(`📁 Processing: ${district}`);

      const renameMap = {
        "9to10.xlsx": `${district}_9to10.xlsx`,
        "11to12.xlsx": `${district}_11to12.xlsx`,
        "others.xlsx": `${district}_others.xlsx`
      };

      for (const oldName in renameMap) {

        const oldPath = path.join(districtFolder, oldName);
        const newPath = path.join(districtFolder, renameMap[oldName]);

        if (fs.existsSync(oldPath)) {
          fs.renameSync(oldPath, newPath);
          console.log(`   ✔ Renamed ${oldName} → ${renameMap[oldName]}`);
        }
      }
    }
  }

  console.log("\n🎉 All files renamed successfully");
}

renameFiles();
