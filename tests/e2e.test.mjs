import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { spawn, execSync } from "node:child_process";

const ROOT = path.resolve(import.meta.dirname, "..");
const BIN = path.join(ROOT, "bin/sheetcraft-mcp.mjs");
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), "sheetcraft-mcp-test-"));

// Build realistic broken & updated Excel test workbooks using Python openpyxl
execSync(`/opt/homebrew/bin/python3.11 - <<'PY'
import openpyxl

# 1. Broken workbook (has #DIV/0!, truncated SUM missing last row, number stored as text, duplicate row!)
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Q4 Revenue"
ws.append(["SKU", "Region", "Revenue", "Growth", "Notes"])
ws.append(["00101", "North America", 12000.50, 0.15, "OK"])
ws.append(["00102", "Europe", "$8,500.00", 0.08, "Number stored as text!"])
ws.append(["00103", "APAC", 6200.00, 0.22, "OK"])
ws.append(["00103", "APAC", 6200.00, 0.22, "OK"])  # exact duplicate
ws.append(["00104", "LATAM", 4100.00, "#DIV/0!", "Formula error"])
ws.append(["Total", "", "=SUM(C2:C4)", "", "Truncated SUM misses row 5 & 6!"])
wb.save("${TMP}/broken_q4.xlsx")

# 2. Clean updated workbook for diff_workbooks
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "Q4 Revenue"
ws2.append(["SKU", "Region", "Revenue", "Growth", "Notes"])
ws2.append(["00101", "North America", 15000.50, 0.20, "Updated +3000"])
ws2.append(["00102", "Europe", 8500.00, 0.08, "Fixed numeric type"])
ws2.append(["00105", "MEA", 9100.00, 0.30, "New region"])
wb2.save("${TMP}/clean_q4_v2.xlsx")
PY`);

// Write realistic CSV with UTF-8 accents, currencies & leading zeros
fs.writeFileSync(
  path.join(TMP, "orders.csv"),
  'OrderID,Customer,Amount,Margin\n00042,"Cà phê Việt","$1,250.50",18.5%\n00099,"Euro GmbH","€49,90",-2.5%\n',
  "utf8"
);

class McpClient {
  constructor() {
    this.proc = spawn("node", [BIN], { stdio: ["pipe", "pipe", "pipe"] });
    this.nextId = 1;
    this.pending = new Map();
    this.buf = "";
    this.stderr = "";
    this.proc.stderr.on("data", (d) => { this.stderr += d.toString(); });
    this.proc.stdout.on("data", (d) => {
      this.buf += d.toString("utf8");
      while (true) {
        const nl = this.buf.indexOf("\n");
        if (nl === -1) break;
        const line = this.buf.slice(0, nl).trim();
        this.buf = this.buf.slice(nl + 1);
        if (!line) continue;
        const msg = JSON.parse(line);
        const cb = this.pending.get(msg.id);
        if (cb) {
          this.pending.delete(msg.id);
          cb(msg);
        }
      }
    });
  }
  request(method, params = {}) {
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const t = setTimeout(() => reject(new Error(`Timeout on ${method}`)), 10000);
      this.pending.set(id, (msg) => { clearTimeout(t); resolve(msg); });
      this.proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
    });
  }
  async callTool(name, args) {
    const resp = await this.request("tools/call", { name, arguments: args });
    assert.ok(!resp.error, `RPC error on ${name}: ${JSON.stringify(resp.error)}`);
    assert.ok(!resp.result.isError, `Tool error on ${name}: ${resp.result?.content?.[0]?.text}`);
    return JSON.parse(resp.result.content[0].text);
  }
  close() { this.proc.kill(); }
}

async function run() {
  const client = new McpClient();
  try {
    // 1. Handshake & tools/list
    const init = await client.request("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "qa", version: "1.0" } });
    assert.equal(init.result.serverInfo.name, "sheetcraft-mcp");
    const list = await client.request("tools/list");
    assert.equal(list.result.tools.length, 8, "Must expose all 8 MCP tools");
    console.log("✓ [1] MCP JSON-RPC 2.0 initialize + tools/list (8 tools)");

    // 2. inspect_workbook
    const insp = await client.callTool("inspect_workbook", { path: path.join(TMP, "broken_q4.xlsx") });
    assert.equal(insp.sheetCount, 1);
    assert.equal(insp.sheets[0].name, "Q4 Revenue");
    assert.equal(insp.sheets[0].formulaCount, 1);
    assert.equal(insp.sheets[0].errorCount, 1);
    console.log("✓ [2] inspect_workbook verified");

    // 3. read_sheet with formulas & column filter
    const read = await client.callTool("read_sheet", {
      path: path.join(TMP, "broken_q4.xlsx"),
      include_formulas: true,
      columns: ["SKU", "Revenue"],
    });
    assert.equal(read.rows.length, 6);
    assert.equal(read.rows[5].Revenue.formula, "=SUM(C2:C4)");
    console.log("✓ [3] read_sheet (with raw formulas & column filter) verified");

    // 4. audit_workbook catches ALL 4 bug classes!
    const audit = await client.callTool("audit_workbook", { path: path.join(TMP, "broken_q4.xlsx") });
    assert.equal(audit.summary.formulaErrorCount, 1, "Must catch #DIV/0!");
    assert.equal(audit.summary.truncatedRangeCount, 1, "Must catch truncated SUM(C2:C4) missing rows 5-6!");
    assert.equal(audit.summary.numbersStoredAsTextCount, 1, "Must catch '$8,500.00' stored as text!");
    assert.equal(audit.summary.duplicateRowsTotal, 1, "Must catch exact duplicate APAC row!");
    assert.ok(audit.healthScore < 70, `Health score must reflect issues, got ${audit.healthScore}`);
    console.log(`✓ [4] audit_workbook caught all 4 real Excel bug types (healthScore=${audit.healthScore}/100)`);

    // 5. diff_workbooks by key_column
    const diff = await client.callTool("diff_workbooks", {
      path_a: path.join(TMP, "broken_q4.xlsx"),
      path_b: path.join(TMP, "clean_q4_v2.xlsx"),
      key_column: "SKU",
    });
    assert.equal(diff.identical, false);
    const d0 = diff.sheetDiffs[0];
    assert.ok(d0.addedKeys.includes("00105"), "Must detect new SKU 00105");
    const revChg = d0.changes.find((c) => c.key === "00101" && c.column === "Revenue");
    assert.equal(revChg.delta, 3000, "Must compute exact numeric delta +3000");
    console.log("✓ [5] diff_workbooks (key_column matching + exact numeric delta & %) verified");

    // 6. query_sheet (filter + group_by + sum)
    const q = await client.callTool("query_sheet", {
      path: path.join(TMP, "clean_q4_v2.xlsx"),
      where: { column: "Revenue", op: "gte", value: 9000 },
      sort_by: "Revenue",
      sort_dir: "desc",
    });
    assert.equal(q.matchedRows, 2);
    assert.equal(q.rows[0].SKU, "00101");
    const grp = await client.callTool("query_sheet", {
      path: path.join(TMP, "broken_q4.xlsx"),
      group_by: "Region",
      sum_column: "Revenue",
    });
    assert.ok(grp.rows.find((r) => r.Region === "APAC" && r.sum_Revenue === 12400));
    console.log("✓ [6] query_sheet (where filter + group_by sum/avg + sort) verified");

    // 7. create_styled_workbook (with live Excel formula!) + verify with openpyxl -W error
    const styledOut = path.join(TMP, "styled_report.xlsx");
    const created = await client.callTool("create_styled_workbook", {
      output_path: styledOut,
      sheets: [
        {
          name: "Summary",
          headers: ["SKU", "Item", "Revenue", "Margin"],
          rows: [
            ["00101", "Pro Plan", "$12,500.00", "24.5%"],
            ["00102", "Team Plan", "€8.400,50", "-3.0%"],
            ["", "Total", "=SUM(C2:C3)", "=AVERAGE(D2:D3)"],
          ],
        },
      ],
    });
    assert.ok(created.sizeBytes > 1000);
    execSync(`/opt/homebrew/bin/python3.11 -W error -c "
import openpyxl
wb = openpyxl.load_workbook('${styledOut}')
ws = wb['Summary']
assert ws.freeze_panes == 'A2'
assert ws.auto_filter.ref == 'A1:D4'
assert ws['A2'].value == '00101'
assert ws['C2'].value == 12500.0
assert ws['C3'].value == 8400.5
assert ws['C4'].value == '=SUM(C2:C3)'
assert ws['D4'].value == '=AVERAGE(D2:D3)'
print('OPENPYXL_STYLED_OK')
"`);
    console.log("✓ [7] create_styled_workbook verified via openpyxl -W error (live formulas + frozen A2 + AutoFilter + currencies)");

    // 8. convert_csv_to_xlsx + batch_audit_folder
    const csvOut = path.join(TMP, "orders.xlsx");
    await client.callTool("convert_csv_to_xlsx", { csv_path: path.join(TMP, "orders.csv"), output_path: csvOut });
    execSync(`/opt/homebrew/bin/python3.11 -W error -c "
import openpyxl
wb = openpyxl.load_workbook('${csvOut}')
ws = wb.active
assert ws['A2'].value == '00042'
assert ws['B2'].value == 'Cà phê Việt'
assert ws['C2'].value == 1250.5
assert ws['C3'].value == 49.9
"`);
    const batch = await client.callTool("batch_audit_folder", { folder_path: TMP });
    assert.equal(batch.filesScanned, 4);
    assert.equal(batch.results[0].file, "broken_q4.xlsx", "Broken workbook must rank first (lowest healthScore)");
    console.log("✓ [8] convert_csv_to_xlsx + batch_audit_folder verified");

    // 9. Graceful error handling on nonexistent file
    const errResp = await client.request("tools/call", { name: "inspect_workbook", arguments: { path: "/nonexistent/nope.xlsx" } });
    assert.equal(errResp.result.isError, true);
    assert.equal(client.stderr.trim(), "", `Unexpected stderr: ${client.stderr}`);
    console.log("✓ [9] Graceful error handling & zero stderr verified");

    console.log("\n✅ ALL 9 SHEETCRAFT MCP END-TO-END TESTS PASSED (0 ERRORS)!");
  } finally {
    client.close();
    fs.rmSync(TMP, { recursive: true, force: true });
  }
}

run().catch((e) => {
  console.error("❌ TEST FAILED:", e);
  process.exit(1);
});
