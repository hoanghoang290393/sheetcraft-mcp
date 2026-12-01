// Standards-compliant Model Context Protocol (MCP) JSON-RPC 2.0 server over stdio.
// Zero external MCP SDK dependencies — handles newline-delimited JSON cleanly.
import {
  inspectWorkbook,
  readSheet,
  auditWorkbook,
  diffWorkbooks,
  querySheet,
  createStyledWorkbook,
  convertCsvToXlsx,
  batchAuditFolder,
} from "./xlsx-engine.js";

const SERVER_INFO = {
  name: "sheetcraft-mcp",
  version: "1.0.0",
};

const PROTOCOL_VERSION = "2024-11-05";

export const TOOLS = [
  {
    name: "inspect_workbook",
    description:
      "Inspect a local Excel (.xlsx/.xls) or CSV file: returns all sheet names, dimensions, column headers, formula count, error count, merged region count, and sample rows.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string", description: "Absolute or relative path to the .xlsx, .xls, or .csv file." },
      },
      required: ["path"],
    },
  },
  {
    name: "read_sheet",
    description:
      "Read paginated rows from a sheet in an Excel or CSV file, optionally including raw Excel formulas (=SUM(...)) and filtering to specific columns.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string", description: "Path to the workbook." },
        sheet: { type: "string", description: "Sheet name (defaults to first sheet)." },
        start_row: { type: "integer", description: "1-based data row offset (excluding header). Default: 1." },
        max_rows: { type: "integer", description: "Maximum rows to return (1–500). Default: 50." },
        include_formulas: { type: "boolean", description: "If true, formula cells return { value, formula }." },
        columns: { type: "array", items: { type: "string" }, description: "Optional list of column header names to include." },
      },
      required: ["path"],
    },
  },
  {
    name: "audit_workbook",
    description:
      "Run a deep integrity audit on an Excel workbook: finds formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A), truncated SUM/AVERAGE ranges missing bottom rows, numbers/currencies accidentally stored as text, duplicate rows, and computes a 0–100 Health Score.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string", description: "Path to the .xlsx or .xls workbook." },
      },
      required: ["path"],
    },
  },
  {
    name: "diff_workbooks",
    description:
      "Compare two Excel workbooks sheet-by-sheet (either by cell coordinate or matched by a unique key_column such as SKU, ID, or Account), reporting added/removed sheets, added/removed rows, value changes, numeric deltas, and percentage changes.",
    inputSchema: {
      type: "object",
      properties: {
        path_a: { type: "string", description: "Path to the baseline/older workbook." },
        path_b: { type: "string", description: "Path to the updated/newer workbook." },
        key_column: { type: "string", description: "Optional unique key column header name for row-level matching (e.g. 'SKU', 'Account ID')." },
        max_changes: { type: "integer", description: "Max change entries per sheet (10–200). Default: 100." },
      },
      required: ["path_a", "path_b"],
    },
  },
  {
    name: "query_sheet",
    description:
      "Filter, group, aggregate (count, sum, average), and sort rows in an Excel sheet locally without writing code.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string", description: "Path to the workbook." },
        sheet: { type: "string", description: "Sheet name (defaults to first sheet)." },
        where: {
          type: "object",
          description: "Optional filter condition.",
          properties: {
            column: { type: "string" },
            op: { type: "string", enum: ["eq", "neq", "contains", "gt", "gte", "lt", "lte"] },
            value: { type: ["string", "number"] },
          },
          required: ["column", "value"],
        },
        group_by: { type: "string", description: "Optional column name to group by." },
        sum_column: { type: "string", description: "Optional numeric column to sum & average when group_by is set." },
        sort_by: { type: "string", description: "Column name to sort by." },
        sort_dir: { type: "string", enum: ["asc", "desc"] },
        limit: { type: "integer", description: "Max rows to return (1–200). Default: 50." },
      },
      required: ["path"],
    },
  },
  {
    name: "create_styled_workbook",
    description:
      "Generate a clean, standards-compliant styled Excel (.xlsx) workbook with bold frozen navy headers, AutoFilter, auto-fitted column widths, native currency/percent/number formatting, leading-zero preservation, and live Excel formulas (strings starting with '=').",
    inputSchema: {
      type: "object",
      properties: {
        output_path: { type: "string", description: "Destination path for the new .xlsx file." },
        sheets: {
          type: "array",
          description: "One or more sheets to create.",
          items: {
            type: "object",
            properties: {
              name: { type: "string" },
              headers: { type: "array", items: { type: "string" } },
              rows: { type: "array", description: "Array of row arrays (matching headers) or row objects." },
            },
            required: ["headers", "rows"],
          },
        },
      },
      required: ["output_path", "sheets"],
    },
  },
  {
    name: "convert_csv_to_xlsx",
    description:
      "Convert a CSV or TSV file into a formatted Excel (.xlsx) workbook with auto-typed currencies, percentages, preserved leading-zero IDs, frozen header row, and AutoFilter.",
    inputSchema: {
      type: "object",
      properties: {
        csv_path: { type: "string", description: "Path to the input .csv or .tsv file." },
        output_path: { type: "string", description: "Optional destination .xlsx path (defaults to same path with .xlsx extension)." },
        sheet_name: { type: "string", description: "Worksheet tab name (default: 'Data')." },
      },
      required: ["csv_path"],
    },
  },
  {
    name: "batch_audit_folder",
    description:
      "Audit every Excel (.xlsx/.xlsm/.xls) workbook in a directory and return a ranked health report sorted from lowest to highest Health Score.",
    inputSchema: {
      type: "object",
      properties: {
        folder_path: { type: "string", description: "Directory path containing Excel files." },
        recursive: { type: "boolean", description: "Scan subdirectories recursively. Default: false." },
      },
      required: ["folder_path"],
    },
  },
];

export function executeTool(name, args = {}) {
  switch (name) {
    case "inspect_workbook":
      return inspectWorkbook(args.path);
    case "read_sheet":
      return readSheet(args.path, args);
    case "audit_workbook":
      return auditWorkbook(args.path);
    case "diff_workbooks":
      return diffWorkbooks(args.path_a, args.path_b, args);
    case "query_sheet":
      return querySheet(args.path, args);
    case "create_styled_workbook":
      return createStyledWorkbook(args.output_path, args.sheets);
    case "convert_csv_to_xlsx":
      return convertCsvToXlsx(args.csv_path, args.output_path, args.sheet_name);
    case "batch_audit_folder":
      return batchAuditFolder(args.folder_path, Boolean(args.recursive));
    default:
      throw new Error(`Unknown tool: ${name}`);
  }
}

export function handleJsonRpcMessage(msg) {
  if (!msg || typeof msg !== "object" || msg.jsonrpc !== "2.0") {
    return {
      jsonrpc: "2.0",
      id: msg?.id ?? null,
      error: { code: -32600, message: "Invalid JSON-RPC 2.0 request" },
    };
  }

  // Notifications have no id and expect no response
  if (msg.id === undefined || msg.id === null) {
    return null;
  }

  const { id, method, params = {} } = msg;

  try {
    if (method === "initialize") {
      return {
        jsonrpc: "2.0",
        id,
        result: {
          protocolVersion: params?.protocolVersion || PROTOCOL_VERSION,
          capabilities: { tools: {} },
          serverInfo: SERVER_INFO,
        },
      };
    }

    if (method === "ping") {
      return { jsonrpc: "2.0", id, result: {} };
    }

    if (method === "tools/list") {
      return { jsonrpc: "2.0", id, result: { tools: TOOLS } };
    }

    if (method === "tools/call") {
      const toolName = params?.name;
      const toolArgs = params?.arguments || {};
      try {
        const result = executeTool(toolName, toolArgs);
        return {
          jsonrpc: "2.0",
          id,
          result: {
            content: [{ type: "text", text: JSON.stringify(result, null, 2) }],
          },
        };
      } catch (toolErr) {
        return {
          jsonrpc: "2.0",
          id,
          result: {
            isError: true,
            content: [{ type: "text", text: `Error: ${toolErr?.message || String(toolErr)}` }],
          },
        };
      }
    }

    return {
      jsonrpc: "2.0",
      id,
      error: { code: -32601, message: `Method not found: ${method}` },
    };
  } catch (err) {
    return {
      jsonrpc: "2.0",
      id,
      error: { code: -32603, message: err?.message || "Internal server error" },
    };
  }
}

export function startStdioServer() {
  let buf = "";

  const writeResponse = (resp) => {
    if (!resp) return;
    process.stdout.write(JSON.stringify(resp) + "\n");
  };

  process.stdin.setEncoding("utf8");
  process.stdin.on("data", (chunk) => {
    buf += chunk;
    // Support both newline-delimited JSON (MCP standard) and Content-Length framed messages
    while (buf.length > 0) {
      if (buf.startsWith("Content-Length:")) {
        const sep = buf.indexOf("\r\n\r\n");
        if (sep === -1) break;
        const header = buf.slice(0, sep);
        const m = header.match(/Content-Length:\s*(\d+)/i);
        const len = m ? Number(m[1]) : 0;
        const bodyStart = sep + 4;
        if (Buffer.byteLength(buf.slice(bodyStart), "utf8") < len) break;
        const body = buf.slice(bodyStart, bodyStart + len);
        buf = buf.slice(bodyStart + len);
        try {
          writeResponse(handleJsonRpcMessage(JSON.parse(body)));
        } catch (e) {
          writeResponse({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
        }
      } else {
        const nl = buf.indexOf("\n");
        if (nl === -1) break;
        const line = buf.slice(0, nl).trim();
        buf = buf.slice(nl + 1);
        if (!line) continue;
        try {
          writeResponse(handleJsonRpcMessage(JSON.parse(line)));
        } catch {
          writeResponse({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
        }
      }
    }
  });

  process.stdin.on("end", () => process.exit(0));
}
