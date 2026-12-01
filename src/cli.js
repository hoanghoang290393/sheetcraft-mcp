import { startStdioServer, executeTool, TOOLS } from "./mcp-server.js";

const HELP = `SheetCraft MCP v1.0.0 — Local Excel (.xlsx / .csv) Intelligence MCP Server & CLI
100% offline. Zero cloud uploads. Zero runtime dependencies.

Usage:
  sheetcraft-mcp                      Start MCP server over stdio (default)
  sheetcraft-mcp --inspect <file>     Inspect sheets, headers, formulas & sample rows
  sheetcraft-mcp --audit <file>       Audit broken formulas, truncated SUMs & text-numbers
  sheetcraft-mcp --diff <a> <b> [col] Diff two workbooks (optionally by key column)
  sheetcraft-mcp --batch-audit <dir>  Audit every Excel workbook in a directory
  sheetcraft-mcp --tools              List all ${TOOLS.length} MCP tools
  sheetcraft-mcp --version            Print version

Website & Excel Templates: https://macappkit.com/mcp/sheetcraft/
`;

const args = process.argv.slice(2);

if (args.length === 0) {
  startStdioServer();
} else if (args[0] === "--help" || args[0] === "-h") {
  process.stdout.write(HELP);
} else if (args[0] === "--version" || args[0] === "-v") {
  process.stdout.write("1.0.0\n");
} else if (args[0] === "--tools") {
  for (const t of TOOLS) {
    process.stdout.write(`- ${t.name}: ${t.description}\n`);
  }
} else if (args[0] === "--inspect" && args[1]) {
  process.stdout.write(JSON.stringify(executeTool("inspect_workbook", { path: args[1] }), null, 2) + "\n");
} else if (args[0] === "--audit" && args[1]) {
  process.stdout.write(JSON.stringify(executeTool("audit_workbook", { path: args[1] }), null, 2) + "\n");
} else if (args[0] === "--diff" && args[1] && args[2]) {
  process.stdout.write(
    JSON.stringify(executeTool("diff_workbooks", { path_a: args[1], path_b: args[2], key_column: args[3] }), null, 2) + "\n"
  );
} else if (args[0] === "--batch-audit" && args[1]) {
  process.stdout.write(
    JSON.stringify(executeTool("batch_audit_folder", { folder_path: args[1], recursive: args.includes("--recursive") }), null, 2) + "\n"
  );
} else {
  process.stderr.write(`Unknown arguments: ${args.join(" ")}\n\n${HELP}`);
  process.exit(1);
}
