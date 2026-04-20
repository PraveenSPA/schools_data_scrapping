const fs = require("fs");
const path = require("path");

/* ================= CONFIG ================= */

// ✅ UPDATED SOURCE PATH
const SOURCE_DIR = path.join(__dirname, "filtered");

// ✅ OUTPUT PATH
const DEST_DIR = path.join(__dirname, "data");

// Match patterns
const TARGET_PATTERNS = [
  "11to12",
  "9to10_and_11to12"
];

/* ================= HELPERS ================= */

function ensureDir(dir) {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
}

function isTargetFile(fileName) {
  return TARGET_PATTERNS.some(pattern =>
    fileName.toLowerCase().includes(pattern.toLowerCase())
  );
}

/* ================= MAIN ================= */

function extractAndCopy() {

  console.log("📁 SOURCE:", SOURCE_DIR);

  if (!fs.existsSync(SOURCE_DIR)) {
    console.error("❌ SOURCE FOLDER NOT FOUND:", SOURCE_DIR);
    return;
  }

  const states = fs.readdirSync(SOURCE_DIR);

  states.forEach((state) => {
    const statePath = path.join(SOURCE_DIR, state);
    if (!fs.statSync(statePath).isDirectory()) return;

    console.log(`📍 State: ${state}`);

    const districts = fs.readdirSync(statePath);

    districts.forEach((district) => {
      const districtPath = path.join(statePath, district);
      if (!fs.statSync(districtPath).isDirectory()) return;

      console.log(`   📂 District: ${district}`);

      const files = fs.readdirSync(districtPath);

      files.forEach((file) => {

        if (!file.endsWith(".xlsx")) return;

        if (isTargetFile(file)) {

          const sourceFilePath = path.join(districtPath, file);

          const destFolder = path.join(DEST_DIR, state, district);
          ensureDir(destFolder);

          const destFilePath = path.join(destFolder, file);

          fs.copyFileSync(sourceFilePath, destFilePath);

          console.log(`      ✅ Copied: ${file}`);
        }
      });
    });
  });

  console.log("\n🎉 DONE: Files extracted successfully!");
}

/* ================= RUN ================= */

extractAndCopy();