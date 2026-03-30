#!/usr/bin/env node
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema, } from "@modelcontextprotocol/sdk/types.js";
import { ok, fail, esc, escArray2D, getErrorMessage, runAppleScript, excelScript, excelWorkbookScript, excelAppScript, validateString, validateBoolean, validateArray, validateEnum, validatePath, } from "./applescript.js";
// ─── Progressive Disclosure State ───────────────────────────────────
const enabledModules = new Set();
const moduleLoaders = {
    advanced: async () => (await import("./advanced.js")).advancedModule,
    power: async () => (await import("./power.js")).powerModule,
};
const loadedModules = {};
// ─── Core Tool Definitions ──────────────────────────────────────────
const coreDefinitions = [
    // ── Workbook Management ──
    {
        name: "create_workbook",
        description: "Create a new Excel workbook",
        annotations: { destructiveHint: true },
        inputSchema: { type: "object", properties: {} },
    },
    {
        name: "open_workbook",
        description: "Open an existing Excel workbook by file path",
        annotations: { readOnlyHint: true },
        inputSchema: {
            type: "object",
            properties: {
                path: { type: "string", description: "Full path to the workbook" },
            },
            required: ["path"],
        },
    },
    {
        name: "save_workbook",
        description: "Save the active workbook. Optionally save to a new path (Save As).",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                path: { type: "string", description: "Optional path for Save As" },
            },
        },
    },
    {
        name: "close_workbook",
        description: "Close the active workbook",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                save: { type: "boolean", description: "Save before closing (default: true)", default: true },
            },
        },
    },
    {
        name: "list_workbooks",
        description: "List all currently open workbooks with their names and paths",
        annotations: { readOnlyHint: true },
        inputSchema: { type: "object", properties: {} },
    },
    // ── Sheet Management ──
    {
        name: "list_sheets",
        description: "List all sheet names in the active workbook",
        annotations: { readOnlyHint: true },
        inputSchema: { type: "object", properties: {} },
    },
    {
        name: "add_sheet",
        description: "Add a new sheet to the active workbook",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                name: { type: "string", description: "Name for the new sheet" },
                after: { type: "string", description: "Insert after this sheet name (optional)" },
            },
            required: ["name"],
        },
    },
    {
        name: "delete_sheet",
        description: "Delete a sheet from the active workbook",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                name: { type: "string", description: "Name of the sheet to delete" },
            },
            required: ["name"],
        },
    },
    {
        name: "rename_sheet",
        description: "Rename a sheet in the active workbook",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                old_name: { type: "string", description: "Current sheet name" },
                new_name: { type: "string", description: "New sheet name" },
            },
            required: ["old_name", "new_name"],
        },
    },
    // ── Cell & Range Operations ──
    {
        name: "get_cell_value",
        description: "Get the value of a specific cell",
        annotations: { readOnlyHint: true },
        inputSchema: {
            type: "object",
            properties: {
                cell: { type: "string", description: "Cell reference (e.g., 'A1', 'B5')" },
                sheet: { type: "string", description: "Optional sheet name (defaults to active sheet)" },
            },
            required: ["cell"],
        },
    },
    {
        name: "set_cell_value",
        description: "Set the value of a specific cell",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                cell: { type: "string", description: "Cell reference (e.g., 'A1', 'B5')" },
                value: { description: "Value to set (string or number)" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["cell", "value"],
        },
    },
    {
        name: "get_range_values",
        description: "Get values from a range of cells, returned as a 2D array string",
        annotations: { readOnlyHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: "Range reference (e.g., 'A1:C5')" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range"],
        },
    },
    {
        name: "set_range_values",
        description: "Set values for a range of cells from a 2D array",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: "Range reference (e.g., 'A1:C3')" },
                values: { type: "array", description: "2D array of values [[row1], [row2], ...]" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range", "values"],
        },
    },
    {
        name: "insert_formula",
        description: "Insert a formula into a cell",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                cell: { type: "string", description: "Cell reference (e.g., 'A1')" },
                formula: { type: "string", description: "Formula (e.g., '=SUM(A1:A10)')" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["cell", "formula"],
        },
    },
    // ── Chart & Export ──
    {
        name: "create_chart",
        description: "Create a chart from a data range",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                data_range: { type: "string", description: "Data range (e.g., 'A1:C10')" },
                chart_type: {
                    type: "string",
                    description: "Chart type",
                    enum: ["column", "line", "pie", "bar", "area", "scatter"],
                },
                title: { type: "string", description: "Optional chart title" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["data_range", "chart_type"],
        },
    },
    {
        name: "export_pdf",
        description: "Export the active worksheet as PDF",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                path: { type: "string", description: "Full path for the PDF file" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["path"],
        },
    },
];
// ─── Meta Tool Definitions ──────────────────────────────────────────
const metaDefinitions = [
    {
        name: "list_modules",
        description: "List available tool modules and their status. Use this to discover advanced and power tools that can be enabled on demand.",
        annotations: { readOnlyHint: true },
        inputSchema: { type: "object", properties: {} },
    },
    {
        name: "enable_module",
        description: "Enable an additional tool module to unlock more tools. Available modules: 'advanced' (formatting, sorting, filtering, conditional formats), 'power' (pivot tables, VBA macros, templates, cross-workbook sync).",
        annotations: { readOnlyHint: true },
        inputSchema: {
            type: "object",
            properties: {
                module: {
                    type: "string",
                    description: "Module name to enable: 'advanced' or 'power'",
                    enum: ["advanced", "power"],
                },
            },
            required: ["module"],
        },
    },
];
// ─── Core Tool Handlers ─────────────────────────────────────────────
const chartTypeMap = {
    column: "column clustered",
    line: "line",
    pie: "pie",
    bar: "bar clustered",
    area: "area",
    scatter: "xy scatter",
};
const coreHandlers = {
    // ── Workbook Management ──
    async create_workbook() {
        const script = `
      tell application "Microsoft Excel"
        activate
        make new workbook
        return "New workbook created: " & name of active workbook
      end tell
    `;
        try {
            return ok(await runAppleScript(script));
        }
        catch (e) {
            return fail(`Failed to create workbook: ${getErrorMessage(e)}`);
        }
    },
    async open_workbook(args) {
        const path = validatePath(args.path, "path");
        try {
            return ok(await excelAppScript(`activate\nopen ${esc(path)}\nreturn "Workbook opened: " & name of active workbook`));
        }
        catch (e) {
            return fail(`Failed to open workbook: ${getErrorMessage(e)}`);
        }
    },
    async save_workbook(args) {
        const path = args.path ? validatePath(args.path, "path") : undefined;
        try {
            if (path) {
                return ok(await excelWorkbookScript(`save workbook as activeWb filename ${esc(path)}\nreturn "Workbook saved as: " & ${esc(path)}`));
            }
            else {
                return ok(await excelWorkbookScript(`save activeWb\nreturn "Workbook saved: " & name of activeWb`));
            }
        }
        catch (e) {
            return fail(`Failed to save workbook: ${getErrorMessage(e)}`);
        }
    },
    async close_workbook(args) {
        const save = validateBoolean(args.save, "save", true);
        try {
            return ok(await excelWorkbookScript(`set wbName to name of activeWb\nclose activeWb ${save ? "saving yes" : "saving no"}\nreturn "Workbook closed: " & wbName`));
        }
        catch (e) {
            return fail(`Failed to close workbook: ${getErrorMessage(e)}`);
        }
    },
    async list_workbooks() {
        try {
            const result = await excelAppScript(`
        set wbCount to count of workbooks
        if wbCount = 0 then return "No workbooks open"
        set output to ""
        repeat with i from 1 to wbCount
          set wb to workbook i
          if i > 1 then set output to output & ", "
          set output to output & name of wb & " | " & full name of wb
        end repeat
        return output
      `);
            return ok(result);
        }
        catch (e) {
            return fail(`Failed to list workbooks: ${getErrorMessage(e)}`);
        }
    },
    // ── Sheet Management ──
    async list_sheets() {
        try {
            const result = await excelWorkbookScript(`
        set n to count of worksheets of activeWb
        set output to ""
        repeat with i from 1 to n
          if i > 1 then set output to output & ", "
          set output to output & name of worksheet i of activeWb
        end repeat
        return output
      `);
            return ok(result);
        }
        catch (e) {
            return fail(`Failed to list sheets: ${getErrorMessage(e)}`);
        }
    },
    async add_sheet(args) {
        const name = validateString(args.name, "name");
        const after = args.after ? validateString(args.after, "after", false) : undefined;
        try {
            const afterClause = after
                ? `make new worksheet at activeWb with properties {name:${esc(name)}} at after worksheet ${esc(after)} of activeWb`
                : `make new worksheet at activeWb with properties {name:${esc(name)}}`;
            return ok(await excelWorkbookScript(`${afterClause}\nreturn "Sheet added: " & ${esc(name)}`));
        }
        catch (e) {
            return fail(`Failed to add sheet: ${getErrorMessage(e)}`);
        }
    },
    async delete_sheet(args) {
        const name = validateString(args.name, "name");
        try {
            return ok(await excelWorkbookScript(`delete worksheet ${esc(name)} of activeWb\nreturn "Sheet deleted: " & ${esc(name)}`));
        }
        catch (e) {
            return fail(`Failed to delete sheet: ${getErrorMessage(e)}`);
        }
    },
    async rename_sheet(args) {
        const oldName = validateString(args.old_name, "old_name");
        const newName = validateString(args.new_name, "new_name");
        try {
            return ok(await excelWorkbookScript(`set name of worksheet ${esc(oldName)} of activeWb to ${esc(newName)}\nreturn "Sheet renamed: " & ${esc(oldName)} & " -> " & ${esc(newName)}`));
        }
        catch (e) {
            return fail(`Failed to rename sheet: ${getErrorMessage(e)}`);
        }
    },
    // ── Cell & Range Operations ──
    async get_cell_value(args) {
        const cell = validateString(args.cell, "cell");
        const sheet = args.sheet ? validateString(args.sheet, "sheet", false) : undefined;
        try {
            return ok(await excelScript(`return value of range ${esc(cell)} of targetSheet as string`, sheet));
        }
        catch (e) {
            return fail(`Failed to get cell value: ${getErrorMessage(e)}`);
        }
    },
    async set_cell_value(args) {
        const cell = validateString(args.cell, "cell");
        if (args.value === undefined)
            throw new Error("value is required");
        const sheet = args.sheet ? validateString(args.sheet, "sheet", false) : undefined;
        try {
            return ok(await excelScript(`set value of range ${esc(cell)} of targetSheet to ${esc(args.value)}\nreturn "Cell " & ${esc(cell)} & " set successfully"`, sheet));
        }
        catch (e) {
            return fail(`Failed to set cell value: ${getErrorMessage(e)}`);
        }
    },
    async get_range_values(args) {
        const range = validateString(args.range, "range");
        const sheet = args.sheet ? validateString(args.sheet, "sheet", false) : undefined;
        try {
            return ok(await excelScript(`return value of range ${esc(range)} of targetSheet as string`, sheet));
        }
        catch (e) {
            return fail(`Failed to get range values: ${getErrorMessage(e)}`);
        }
    },
    async set_range_values(args) {
        const range = validateString(args.range, "range");
        const values = validateArray(args.values, "values");
        const sheet = args.sheet ? validateString(args.sheet, "sheet", false) : undefined;
        const valuesStr = escArray2D(values);
        try {
            return ok(await excelScript(`set value of range ${esc(range)} of targetSheet to ${valuesStr}\nreturn "Range " & ${esc(range)} & " set successfully"`, sheet));
        }
        catch (e) {
            return fail(`Failed to set range values: ${getErrorMessage(e)}`);
        }
    },
    async insert_formula(args) {
        const cell = validateString(args.cell, "cell");
        const formula = validateString(args.formula, "formula");
        const sheet = args.sheet ? validateString(args.sheet, "sheet", false) : undefined;
        try {
            return ok(await excelScript(`set formula of range ${esc(cell)} of targetSheet to ${esc(formula)}\nreturn "Formula inserted in " & ${esc(cell)}`, sheet));
        }
        catch (e) {
            return fail(`Failed to insert formula: ${getErrorMessage(e)}`);
        }
    },
    // ── Chart & Export ──
    async create_chart(args) {
        const dataRange = validateString(args.data_range, "data_range");
        const chartType = validateEnum(args.chart_type, "chart_type", ["column", "line", "pie", "bar", "area", "scatter"]);
        const title = args.title ? validateString(args.title, "title", false) : undefined;
        const sheet = args.sheet ? validateString(args.sheet, "sheet", false) : undefined;
        const excelType = chartTypeMap[chartType] || "column clustered";
        try {
            const titleLine = title ? `\nset chart title of newChart to ${esc(title)}` : "";
            return ok(await excelScript(`
        set sourceRange to range ${esc(dataRange)} of targetSheet
        set newChart to make new chart object at targetSheet with properties {chart type:${excelType}}
        set source data of newChart to sourceRange${titleLine}
        return "Chart created: ${chartType}"
      `, sheet));
        }
        catch (e) {
            return fail(`Failed to create chart: ${getErrorMessage(e)}`);
        }
    },
    async export_pdf(args) {
        const path = validatePath(args.path, "path");
        const sheet = args.sheet ? validateString(args.sheet, "sheet", false) : undefined;
        try {
            return ok(await excelScript(`save targetSheet in ${esc(path)} as PDF file format\nreturn "Exported PDF to: " & ${esc(path)}`, sheet));
        }
        catch (e) {
            return fail(`Failed to export PDF: ${getErrorMessage(e)}`);
        }
    },
};
// ─── Meta Tool Handlers ─────────────────────────────────────────────
const metaHandlers = {
    async list_modules() {
        const lines = [];
        for (const name of Object.keys(moduleLoaders)) {
            const status = enabledModules.has(name) ? "enabled" : "disabled";
            const toolCount = enabledModules.has(name) ? loadedModules[name].definitions.length : "?";
            let desc = "";
            if (name === "advanced")
                desc = "Formatting, sorting, filtering, conditional formats, data validation";
            if (name === "power")
                desc = "Pivot tables, VBA macros, templates, cross-workbook sync, batch ops";
            lines.push(`[${status}] ${name} (${toolCount} tools) — ${desc}`);
        }
        return ok(lines.join("\n"));
    },
    async enable_module(args) {
        const moduleName = validateEnum(args.module, "module", ["advanced", "power"]);
        if (enabledModules.has(moduleName)) {
            return ok(`Module '${moduleName}' is already enabled.`);
        }
        try {
            const loader = moduleLoaders[moduleName];
            if (!loader)
                return fail(`Unknown module: ${moduleName}`);
            loadedModules[moduleName] = await loader();
            enabledModules.add(moduleName);
            // Notify client to re-fetch tools list
            await server.notification({ method: "notifications/tools/list_changed" });
            const count = loadedModules[moduleName].definitions.length;
            return ok(`Module '${moduleName}' enabled. ${count} new tools are now available.`);
        }
        catch (e) {
            return fail(`Failed to enable module '${moduleName}': ${getErrorMessage(e)}`);
        }
    },
};
// ─── MCP Server Setup ───────────────────────────────────────────────
const server = new Server({ name: "Excel-Pro", version: "1.0.0" }, { capabilities: { tools: {} } });
server.setRequestHandler(ListToolsRequestSchema, async () => {
    const tools = [...metaDefinitions, ...coreDefinitions];
    for (const name of enabledModules) {
        if (loadedModules[name]) {
            tools.push(...loadedModules[name].definitions);
        }
    }
    return { tools };
});
server.setRequestHandler(CallToolRequestSchema, async (request) => {
    const toolName = request.params.name;
    const args = (request.params.arguments ?? {});
    // Check meta handlers
    if (metaHandlers[toolName])
        return metaHandlers[toolName](args);
    // Check core handlers
    if (coreHandlers[toolName])
        return coreHandlers[toolName](args);
    // Check loaded module handlers
    for (const name of enabledModules) {
        const mod = loadedModules[name];
        if (mod?.handlers[toolName])
            return mod.handlers[toolName](args);
    }
    throw new Error(`Unknown tool: ${toolName}. Use list_modules to see available modules, or enable_module to unlock more tools.`);
});
// ─── Start ──────────────────────────────────────────────────────────
async function main() {
    try {
        const transport = new StdioServerTransport();
        await server.connect(transport);
    }
    catch (error) {
        console.error("Server error:", error);
        process.exit(1);
    }
}
main();
