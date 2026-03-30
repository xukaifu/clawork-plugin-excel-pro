import { ok, fail, esc, excelScript, excelWorkbookScript, excelAppScript, runAppleScript, validateString, validateArray, validatePath, validateEnum, getErrorMessage, } from "./applescript.js";
// ─── Definitions ───────────────────────────────────────────────────
const definitions = [
    // 1. create_pivot_table
    {
        name: "create_pivot_table",
        description: "Create a pivot table from a source data range. A new sheet is created for the pivot table output.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                source_range: {
                    type: "string",
                    description: 'Source data range, e.g. "A1:F100"',
                },
                dest_sheet: {
                    type: "string",
                    description: "Name for the new pivot table sheet",
                },
                row_fields: {
                    type: "array",
                    items: { type: "string" },
                    description: "Column names to use as row fields",
                },
                column_fields: {
                    type: "array",
                    items: { type: "string" },
                    description: "Column names to use as column fields",
                },
                value_fields: {
                    type: "array",
                    items: {
                        type: "object",
                        properties: {
                            name: { type: "string", description: "Column name" },
                            function: {
                                type: "string",
                                enum: ["sum", "count", "average", "max", "min"],
                                description: "Aggregation function",
                            },
                        },
                        required: ["name", "function"],
                    },
                    description: "Value fields with aggregation functions",
                },
                data_sheet: {
                    type: "string",
                    description: "Source data sheet name (defaults to active sheet)",
                },
            },
            required: [
                "source_range",
                "dest_sheet",
                "row_fields",
                "column_fields",
                "value_fields",
            ],
        },
    },
    // 2. create_named_range
    {
        name: "create_named_range",
        description: "Define a named range in the active workbook.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                name: { type: "string", description: "Name for the range" },
                range: {
                    type: "string",
                    description: 'Cell range reference, e.g. "A1:B10"',
                },
                sheet: {
                    type: "string",
                    description: "Target sheet name (defaults to active sheet)",
                },
            },
            required: ["name", "range"],
        },
    },
    // 3. get_sheet_summary
    {
        name: "get_sheet_summary",
        description: "Get a summary of a sheet: used range address, row count, column count, and formula count.",
        annotations: { readOnlyHint: true },
        inputSchema: {
            type: "object",
            properties: {
                sheet: {
                    type: "string",
                    description: "Sheet name (defaults to active sheet)",
                },
            },
            required: [],
        },
    },
    // 4. run_vba_macro
    {
        name: "run_vba_macro",
        description: "Execute a VBA macro by name in the active workbook. Use with caution as macros can modify data and system state.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                macro_name: {
                    type: "string",
                    description: "Name of the VBA macro to run (alphanumeric, underscore, and dot characters only)",
                },
                args: {
                    type: "array",
                    items: {},
                    description: "Optional arguments to pass to the macro",
                },
            },
            required: ["macro_name"],
        },
    },
    // 5. batch_operations
    {
        name: "batch_operations",
        description: "Execute multiple simple cell operations in a single batch to reduce round-trips. Supports set_cell, set_formula, and set_value. Maximum 100 operations per call.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                operations: {
                    type: "array",
                    items: {
                        type: "object",
                        properties: {
                            type: {
                                type: "string",
                                enum: ["set_cell", "set_formula", "set_value"],
                                description: "Operation type",
                            },
                            cell: {
                                type: "string",
                                description: 'Cell reference, e.g. "A1"',
                            },
                            value: { description: "Value or formula to set" },
                            sheet: {
                                type: "string",
                                description: "Optional sheet name for this operation (defaults to active sheet)",
                            },
                        },
                        required: ["type", "cell", "value"],
                    },
                    description: "Array of operations to execute (max 100)",
                },
            },
            required: ["operations"],
        },
    },
    // 6. copy_sheet_to_workbook
    {
        name: "copy_sheet_to_workbook",
        description: "Copy a sheet from the active workbook to another open workbook.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                sheet_name: { type: "string", description: "Name of the sheet to copy" },
                target_workbook: {
                    type: "string",
                    description: "Name of the target workbook (must be open in Excel)",
                },
            },
            required: ["sheet_name", "target_workbook"],
        },
    },
    // 7. import_csv
    {
        name: "import_csv",
        description: "Import CSV file data into a sheet. Opens the CSV in Excel and copies the data to the target sheet.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                file_path: {
                    type: "string",
                    description: "Absolute path to the CSV file",
                },
                sheet: {
                    type: "string",
                    description: "Target sheet name (creates new sheet if it does not exist; defaults to active sheet)",
                },
                delimiter: {
                    type: "string",
                    description: 'Column delimiter character (default ",")',
                },
            },
            required: ["file_path"],
        },
    },
    // 8. export_csv
    {
        name: "export_csv",
        description: "Export a sheet as a CSV file.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                file_path: {
                    type: "string",
                    description: "Absolute path for the output CSV file",
                },
                sheet: {
                    type: "string",
                    description: "Sheet to export (defaults to active sheet)",
                },
            },
            required: ["file_path"],
        },
    },
    // 9. apply_template
    {
        name: "apply_template",
        description: "Copy structure and formatting from a template workbook (.xlsx) into the active workbook.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                template_path: {
                    type: "string",
                    description: "Absolute path to the template .xlsx file",
                },
                target_sheet: {
                    type: "string",
                    description: "Target sheet name in the active workbook to apply the template to",
                },
            },
            required: ["template_path"],
        },
    },
    // 10. snapshot_range
    {
        name: "snapshot_range",
        description: "Copy a range as a picture. Optionally save it to a file; otherwise copies to clipboard.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: {
                    type: "string",
                    description: 'Cell range to snapshot, e.g. "A1:D10"',
                },
                file_path: {
                    type: "string",
                    description: "If provided, saves the picture to this file path. Otherwise copies to clipboard.",
                },
                sheet: {
                    type: "string",
                    description: "Sheet name (defaults to active sheet)",
                },
            },
            required: ["range"],
        },
    },
];
// ─── Handlers ──────────────────────────────────────────────────────
const ALLOWED_AGG_FUNCTIONS = [
    "sum",
    "count",
    "average",
    "max",
    "min",
];
/** Map user-friendly aggregation names to AppleScript pivot function constants. */
function pivotFnConstant(fn) {
    const map = {
        sum: "consolidation sum",
        count: "consolidation count",
        average: "consolidation average",
        max: "consolidation max",
        min: "consolidation min",
    };
    return map[fn];
}
// 1. create_pivot_table
async function handleCreatePivotTable(args) {
    const sourceRange = validateString(args.source_range, "source_range");
    const destSheet = validateString(args.dest_sheet, "dest_sheet");
    const rowFields = validateArray(args.row_fields, "row_fields");
    const columnFields = validateArray(args.column_fields, "column_fields");
    const valueFields = validateArray(args.value_fields, "value_fields");
    const dataSheet = validateString(args.data_sheet, "data_sheet", false) || undefined;
    // Validate value field entries
    for (const vf of valueFields) {
        validateString(vf.name, "value_fields[].name");
        validateEnum(vf.function, "value_fields[].function", ALLOWED_AGG_FUNCTIONS);
    }
    // Build row field lines
    const rowFieldLines = rowFields
        .map((f, i) => `set rowF${i} to make new pivot field at pt with properties {name:${esc(f)}, orientation:row field}`)
        .join("\n        ");
    // Build column field lines
    const colFieldLines = columnFields
        .map((f, i) => `set colF${i} to make new pivot field at pt with properties {name:${esc(f)}, orientation:column field}`)
        .join("\n        ");
    // Build value field lines
    const valFieldLines = valueFields
        .map((vf, i) => `set valF${i} to make new pivot field at pt with properties {name:${esc(vf.name)}, orientation:data field, pivot function:${pivotFnConstant(vf.function)}}`)
        .join("\n        ");
    const body = `
      set srcSheet to ${dataSheet ? `worksheet ${esc(dataSheet)} of activeWb` : "targetSheet"}
      set srcRange to range ${esc(sourceRange)} of srcSheet

      -- Create destination sheet
      set destSh to make new worksheet at activeWb with properties {name:${esc(destSheet)}}

      -- Create pivot cache from source data
      set pvtCache to make new pivot cache at activeWb with properties {source data:srcRange}

      -- Create pivot table on destination sheet
      set pt to make new pivot table at destSh with properties {name:${esc("PivotTable1")}, pivot cache:pvtCache, table range:range "A3" of destSh}

      ${rowFieldLines}
      ${colFieldLines}
      ${valFieldLines}

      return "Pivot table created on sheet " & ${esc(destSheet)}
  `;
    const result = await excelScript(body, dataSheet);
    return ok(result);
}
// 2. create_named_range
async function handleCreateNamedRange(args) {
    const name = validateString(args.name, "name");
    const range = validateString(args.range, "range");
    const sheet = validateString(args.sheet, "sheet", false) || undefined;
    const body = `
      make new name at activeWb with properties {name:${esc(name)}, refers to:range ${esc(range)} of targetSheet}
      return "Named range " & ${esc(name)} & " created for " & ${esc(range)}
  `;
    const result = await excelScript(body, sheet);
    return ok(result);
}
// 3. get_sheet_summary
async function handleGetSheetSummary(args) {
    const sheet = validateString(args.sheet, "sheet", false) || undefined;
    const body = `
      set ur to used range of targetSheet
      set urAddr to get address of ur
      set rCount to count of rows of ur
      set cCount to count of columns of ur

      -- Count formulas by iterating cells in the used range
      set fCount to 0
      try
        set formulaCells to special cells ur cell type cell type formulas
        set fCount to count of cells of formulaCells
      on error
        set fCount to 0
      end try

      set shName to name of targetSheet
      return "Sheet: " & shName & " | Used Range: " & urAddr & " | Rows: " & rCount & " | Columns: " & cCount & " | Formulas: " & fCount
  `;
    const result = await excelScript(body, sheet);
    return ok(result);
}
// 4. run_vba_macro
async function handleRunVbaMacro(args) {
    const macroName = validateString(args.macro_name, "macro_name");
    // SECURITY: only allow safe macro name characters
    if (!/^[\w.]+$/.test(macroName)) {
        return fail("macro_name must contain only alphanumeric, underscore, and dot characters");
    }
    const macroArgs = validateArray(args.args, "args", false);
    let argsSegment = "";
    if (macroArgs.length > 0) {
        const argList = macroArgs.map((a) => esc(a)).join(", ");
        argsSegment = ` args {${argList}}`;
    }
    const body = `
      set macroResult to run VB macro ${esc(macroName)}${argsSegment}
      return "Macro " & ${esc(macroName)} & " executed. Result: " & (macroResult as text)
  `;
    const result = await excelWorkbookScript(body);
    return ok(result);
}
// 5. batch_operations
async function handleBatchOperations(args) {
    const operations = validateArray(args.operations, "operations");
    if (operations.length === 0) {
        return fail("operations array must not be empty");
    }
    if (operations.length > 100) {
        return fail("Maximum 100 operations per call");
    }
    const allowedTypes = ["set_cell", "set_formula", "set_value"];
    const opLines = [];
    for (let i = 0; i < operations.length; i++) {
        const op = operations[i];
        validateEnum(op.type, `operations[${i}].type`, allowedTypes);
        validateString(op.cell, `operations[${i}].cell`);
        const sheetRef = op.sheet
            ? `worksheet ${esc(op.sheet)} of activeWb`
            : "active sheet of activeWb";
        const cellRef = `range ${esc(op.cell)} of ${sheetRef}`;
        if (op.type === "set_formula") {
            opLines.push(`set formula of ${cellRef} to ${esc(String(op.value))}`);
        }
        else {
            // set_cell and set_value both set the cell value
            opLines.push(`set value of ${cellRef} to ${esc(op.value)}`);
        }
    }
    const body = `
      ${opLines.join("\n      ")}
      return "Completed ${operations.length} operation(s)"
  `;
    const result = await excelWorkbookScript(body);
    return ok(result);
}
// 6. copy_sheet_to_workbook
async function handleCopySheetToWorkbook(args) {
    const sheetName = validateString(args.sheet_name, "sheet_name");
    const targetWorkbook = validateString(args.target_workbook, "target_workbook");
    const body = `
      copy worksheet ${esc(sheetName)} of activeWb to after last worksheet of workbook ${esc(targetWorkbook)}
      return "Sheet " & ${esc(sheetName)} & " copied to workbook " & ${esc(targetWorkbook)}
  `;
    const result = await excelWorkbookScript(body);
    return ok(result);
}
// 7. import_csv
async function handleImportCsv(args) {
    const filePath = validatePath(args.file_path, "file_path");
    const sheet = validateString(args.sheet, "sheet", false) || undefined;
    const delimiter = validateString(args.delimiter, "delimiter", false) || ",";
    const delimiterOrigin = delimiter === "\t" ? "tab delimited" : "delimited";
    // We open the CSV, copy all used data, paste into target sheet, then close the CSV
    const body = `
      -- Open CSV file
      set csvAlias to POSIX file ${esc(filePath)} as alias
      open csvAlias origin text ${delimiterOrigin}

      -- Get the newly opened CSV workbook
      set csvWb to active workbook
      set csvSheet to active sheet of csvWb
      set csvUsed to used range of csvSheet

      -- Determine target workbook and sheet
      -- We need to reference the original workbook; it was the active one before we opened CSV
      set targetWb to workbook 1
      if name of targetWb = name of csvWb then
        if (count of workbooks) > 1 then
          set targetWb to workbook 2
        end if
      end if

      ${sheet
        ? `
      -- Try to get the target sheet; create if not found
      set destSheet to missing value
      try
        set destSheet to worksheet ${esc(sheet)} of targetWb
      end try
      if destSheet is missing value then
        set destSheet to make new worksheet at targetWb with properties {name:${esc(sheet)}}
      end if
      `
        : `set destSheet to active sheet of targetWb`}

      -- Capture dimensions before closing
      set rCount to count of rows of csvUsed
      set cCount to count of columns of csvUsed

      -- Copy data from CSV to target
      copy range csvUsed
      paste special range "A1" of destSheet

      -- Close CSV without saving
      close csvWb saving no

      return "Imported " & rCount & " rows and " & cCount & " columns from CSV"
  `;
    const result = await excelAppScript(body, 60_000);
    return ok(result);
}
// 8. export_csv
async function handleExportCsv(args) {
    const filePath = validatePath(args.file_path, "file_path");
    const sheet = validateString(args.sheet, "sheet", false) || undefined;
    // Copy the target sheet to a temp workbook, save as CSV, then close temp.
    // This avoids mutating the original workbook's format.
    const sheetRef = sheet
        ? `worksheet ${esc(sheet)} of activeWb`
        : `active sheet of activeWb`;
    const body = `
    set srcSheet to ${sheetRef}
    set srcName to name of srcSheet

    -- Duplicate sheet to a new temp workbook
    copy worksheet srcSheet to after last sheet of (make new workbook)
    set tmpWb to active workbook

    -- Save temp workbook as CSV
    save tmpWb in POSIX file ${esc(filePath)} as CSV file format
    close tmpWb saving no

    return "Exported " & srcName & " as CSV to " & ${esc(filePath)}
  `;
    const result = await excelWorkbookScript(body);
    return ok(result);
}
// 9. apply_template
async function handleApplyTemplate(args) {
    const templatePath = validatePath(args.template_path, "template_path");
    const targetSheet = validateString(args.target_sheet, "target_sheet", false) || undefined;
    const body = `
      -- Remember the current (target) workbook
      set targetWb to active workbook

      -- Open template workbook
      set templateAlias to POSIX file ${esc(templatePath)} as alias
      open templateAlias
      set templateWb to active workbook

      -- Copy each sheet from template into the target workbook
      set sheetNames to {}
      repeat with sh in (worksheets of templateWb)
        set shName to name of sh
        set end of sheetNames to shName
        ${targetSheet
        ? `
        -- Copy to specific target sheet location
        try
          set existingSheet to worksheet ${esc(targetSheet)} of targetWb
          copy worksheet sh to before existingSheet
        on error
          copy worksheet sh to after last worksheet of targetWb
        end try
        `
        : `copy worksheet sh to after last worksheet of targetWb`}
      end repeat

      -- Close template without saving
      close templateWb saving no

      -- Activate target workbook
      activate object targetWb

      set nameList to ""
      repeat with n in sheetNames
        set nameList to nameList & n & ", "
      end repeat
      return "Template applied. Copied sheets: " & nameList
  `;
    const result = await excelWorkbookScript(body, 60_000);
    return ok(result);
}
// 10. snapshot_range
async function handleSnapshotRange(args) {
    const range = validateString(args.range, "range");
    const filePath = validatePath(args.file_path, "file_path", false) || undefined;
    const sheet = validateString(args.sheet, "sheet", false) || undefined;
    if (filePath) {
        // Copy range as picture within Excel, then save clipboard PNG to file
        const saveScript = `
        tell application "Microsoft Excel"
          if (count of workbooks) = 0 then
            return "ERROR:NO_WORKBOOK:No workbook is open"
          end if
          set activeWb to active workbook
          set targetRange to range ${esc(range)} of ${sheet ? `worksheet ${esc(sheet)} of activeWb` : "active sheet of activeWb"}
          copy range targetRange as picture
        end tell
        -- Save clipboard PNG data to file
        set savePath to POSIX file ${esc(filePath)}
        set pngData to the clipboard as «class PNGf»
        set fileRef to open for access savePath with write permission
        set eof fileRef to 0
        write pngData to fileRef
        close access fileRef
        return "Snapshot saved to " & ${esc(filePath)}
    `;
        const result = await runAppleScript(saveScript, 30_000);
        return ok(result);
    }
    else {
        const body = `
        set targetRange to range ${esc(range)} of targetSheet
        copy range targetRange as picture
        return "Range " & ${esc(range)} & " copied as picture to clipboard"
    `;
        const result = await excelScript(body, sheet);
        return ok(result);
    }
}
// ─── Handler Map ───────────────────────────────────────────────────
const handlers = {
    create_pivot_table: async (args) => {
        try {
            return await handleCreatePivotTable(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    create_named_range: async (args) => {
        try {
            return await handleCreateNamedRange(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    get_sheet_summary: async (args) => {
        try {
            return await handleGetSheetSummary(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    run_vba_macro: async (args) => {
        try {
            return await handleRunVbaMacro(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    batch_operations: async (args) => {
        try {
            return await handleBatchOperations(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    copy_sheet_to_workbook: async (args) => {
        try {
            return await handleCopySheetToWorkbook(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    import_csv: async (args) => {
        try {
            return await handleImportCsv(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    export_csv: async (args) => {
        try {
            return await handleExportCsv(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    apply_template: async (args) => {
        try {
            return await handleApplyTemplate(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
    snapshot_range: async (args) => {
        try {
            return await handleSnapshotRange(args);
        }
        catch (error) {
            return fail(getErrorMessage(error));
        }
    },
};
// ─── Module Export ─────────────────────────────────────────────────
export const powerModule = { definitions, handlers };
