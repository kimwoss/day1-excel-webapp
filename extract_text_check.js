const fs = require("fs");
const path = require("path");
const { execSync } = require("child_process");

// Use built-in unzip approach — PPTX is a ZIP
// Extract slide1.xml from the PPTX
const AdmZip = (() => {
  try { return require("C:\\Users\\kimwoss\\Desktop\\day1\\node_modules\\adm-zip"); }
  catch(e) { return null; }
})();

if (!AdmZip) {
  // Fallback: use PowerShell's Expand-Archive via child_process
  console.log("adm-zip not found, using PowerShell extract");
  process.exit(1);
}

const zip = new AdmZip("C:\\Users\\kimwoss\\Desktop\\day1\\eval_no_wow.pptx");
const entry = zip.getEntry("ppt/slides/slide1.xml");
const xml = entry.getData().toString("utf8");

// Strip XML tags and get text content
const text = xml.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
fs.writeFileSync("text_raw.txt", text, "utf8");
console.log("Done");
