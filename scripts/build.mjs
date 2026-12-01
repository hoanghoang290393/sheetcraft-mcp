import fs from "node:fs";
import path from "node:path";
import { execSync } from "node:child_process";

const ROOT = path.resolve(import.meta.dirname, "..");
const BIN_DIR = path.join(ROOT, "bin");
const OUT = path.join(BIN_DIR, "sheetcraft-mcp.mjs");
const ESBUILD = "/Users/hoangtrinh/Desktop/APP/CHROME/Rowpilot/node_modules/.bin/esbuild";
const NODE_PATH = "/Users/hoangtrinh/Desktop/APP/CHROME/Rowpilot/node_modules";

fs.mkdirSync(BIN_DIR, { recursive: true });

execSync(
  `NODE_PATH="${NODE_PATH}" "${ESBUILD}" "${ROOT}/src/cli.js" ` +
    `--bundle --platform=node --format=esm --target=node18 --minify ` +
    `--banner:js="#!/usr/bin/env node\nimport { createRequire as __scCreateRequire } from 'node:module'; const require = __scCreateRequire(import.meta.url);" ` +
    `--outfile="${OUT}"`,
  { stdio: "inherit" }
);

fs.chmodSync(OUT, 0o755);
const stat = fs.statSync(OUT);
console.log(`Built ${OUT} (${(stat.size / 1024).toFixed(1)} KB, executable, zero runtime dependencies)`);
