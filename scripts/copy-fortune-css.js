// Copies @fortune-sheet/react/dist/index.css into the manifest CSS resource so
// it ships as a separate file instead of being inlined into bundle.js. Inlining
// it would push the stylesheet against the 5 MB single-file PCF ceiling on
// bundle.js for no good reason — CSS resources have no such limit.
//
// Run automatically via the prebuild / prerebuild / prestart npm scripts.

const fs = require("fs");
const path = require("path");

const ROOT = path.resolve(__dirname, "..");
const SRC = path.join(ROOT, "node_modules", "@fortune-sheet", "react", "dist", "index.css");
const OUT = path.join(ROOT, "FortuneSpreadsheet", "css", "fortune.css");

if (!fs.existsSync(SRC)) {
    console.error(`[copy-fortune-css] missing source: ${SRC}`);
    console.error("Did you run npm install?");
    process.exit(1);
}

fs.mkdirSync(path.dirname(OUT), { recursive: true });
fs.copyFileSync(SRC, OUT);
console.log(`[copy-fortune-css] wrote ${OUT} (${(fs.statSync(OUT).size / 1024).toFixed(1)} KB)`);
