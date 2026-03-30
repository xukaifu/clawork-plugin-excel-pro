import { ok, fail, esc, excelScript, validateString, validateNumber, validateInteger, validateBoolean, validateArray, validateEnum, getErrorMessage, } from "./applescript.js";
// ─── Tool Definitions ──────────────────────────────────────────────
const definitions = [
    // 1. format_range
    {
        name: "format_range",
        description: "Format cells in a range: font name, size, color (RGB hex), bold, italic, background color, horizontal alignment, and number format. All formatting options are optional except the range.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: 'Cell range, e.g. "A1:D10"' },
                sheet: { type: "string", description: "Optional sheet name" },
                font_name: { type: "string", description: 'Font name, e.g. "Calibri"' },
                font_size: { type: "number", description: "Font size in points" },
                font_color: {
                    type: "string",
                    description: 'Font color as RGB hex, e.g. "FF0000" for red',
                },
                bold: { type: "boolean", description: "Bold text" },
                italic: { type: "boolean", description: "Italic text" },
                background_color: {
                    type: "string",
                    description: 'Background fill color as RGB hex, e.g. "FFFF00" for yellow',
                },
                horizontal_alignment: {
                    type: "string",
                    enum: ["left", "center", "right"],
                    description: "Horizontal alignment",
                },
                number_format: {
                    type: "string",
                    description: 'Number format string, e.g. "#,##0.00" or "yyyy-mm-dd"',
                },
            },
            required: ["range"],
        },
    },
    // 2. set_column_width
    {
        name: "set_column_width",
        description: "Set the width of one or more columns.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                column: {
                    type: "string",
                    description: 'Column letter or range, e.g. "A" or "A:C"',
                },
                width: { type: "number", description: "Column width in points" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["column", "width"],
        },
    },
    // 3. set_row_height
    {
        name: "set_row_height",
        description: "Set the height of one or more rows.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                row: {
                    type: "string",
                    description: 'Row number or range, e.g. "1" or "1:5"',
                },
                height: { type: "number", description: "Row height in points" },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["row", "height"],
        },
    },
    // 4. merge_cells
    {
        name: "merge_cells",
        description: "Merge or unmerge a range of cells.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: 'Cell range to merge, e.g. "A1:C1"' },
                unmerge: {
                    type: "boolean",
                    description: "If true, unmerge the range instead of merging (default false)",
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range"],
        },
    },
    // 5. add_borders
    {
        name: "add_borders",
        description: "Add borders to all edges of a range.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: 'Cell range, e.g. "A1:D10"' },
                style: {
                    type: "string",
                    enum: ["thin", "medium", "thick"],
                    description: "Border line style",
                },
                color: {
                    type: "string",
                    description: 'Border color as RGB hex, e.g. "000000" for black (optional)',
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range", "style"],
        },
    },
    // 6. sort_range
    {
        name: "sort_range",
        description: "Sort a data range by a specified column.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: 'Data range to sort, e.g. "A1:D100"' },
                sort_by: {
                    type: "string",
                    description: 'Column letter to sort by, e.g. "B"',
                },
                order: {
                    type: "string",
                    enum: ["ascending", "descending"],
                    description: "Sort order (default ascending)",
                },
                has_header: {
                    type: "boolean",
                    description: "Whether the range has a header row (default true)",
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range", "sort_by"],
        },
    },
    // 7. auto_filter
    {
        name: "auto_filter",
        description: "Toggle auto filter on a range, or clear an existing filter.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: {
                    type: "string",
                    description: 'Range to apply auto filter to, e.g. "A1:D100"',
                },
                clear: {
                    type: "boolean",
                    description: "If true, remove existing auto filter (default false)",
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range"],
        },
    },
    // 8. find_replace
    {
        name: "find_replace",
        description: "Find and optionally replace text in a range. If replace is omitted, only finds and counts matches.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                find: { type: "string", description: "Text to search for" },
                replace: {
                    type: "string",
                    description: "Replacement text (omit to just find)",
                },
                range: {
                    type: "string",
                    description: "Range to search in (defaults to used range if omitted)",
                },
                match_case: {
                    type: "boolean",
                    description: "Case-sensitive matching (default false)",
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["find"],
        },
    },
    // 9. auto_fill
    {
        name: "auto_fill",
        description: "Auto-fill from a source range to a destination range, extending patterns or series.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                source_range: {
                    type: "string",
                    description: 'Source range containing the pattern, e.g. "A1:A2"',
                },
                dest_range: {
                    type: "string",
                    description: 'Destination range to fill into, e.g. "A1:A10"',
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["source_range", "dest_range"],
        },
    },
    // 10. remove_duplicates
    {
        name: "remove_duplicates",
        description: "Remove duplicate rows from a range based on specified columns.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: {
                    type: "string",
                    description: 'Data range, e.g. "A1:D100"',
                },
                columns: {
                    type: "array",
                    items: { type: "integer" },
                    description: "Array of 1-based column numbers to check for duplicates, e.g. [1, 2]",
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range", "columns"],
        },
    },
    // 11. add_conditional_format
    {
        name: "add_conditional_format",
        description: "Add conditional formatting to a range based on cell values, color scales, or data bars.",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: 'Cell range, e.g. "A1:A100"' },
                type: {
                    type: "string",
                    enum: ["cell_value", "color_scale", "data_bar"],
                    description: "Type of conditional format",
                },
                operator: {
                    type: "string",
                    enum: ["greater_than", "less_than", "between", "equal"],
                    description: "Comparison operator (required for cell_value type)",
                },
                value: {
                    description: "Threshold value or first value for between operator",
                },
                value2: {
                    description: "Second value for between operator",
                },
                format_color: {
                    type: "string",
                    description: 'Format color as RGB hex, e.g. "FF0000"',
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range", "type"],
        },
    },
    // 12. add_data_validation
    {
        name: "add_data_validation",
        description: "Add data validation to a range (list, whole number, decimal, or date constraints).",
        annotations: { destructiveHint: true },
        inputSchema: {
            type: "object",
            properties: {
                range: { type: "string", description: 'Cell range, e.g. "B2:B100"' },
                type: {
                    type: "string",
                    enum: ["list", "whole_number", "decimal", "date"],
                    description: "Validation type",
                },
                values: {
                    type: "string",
                    description: 'For list: comma-separated values (e.g. "Yes,No,Maybe"). For numbers/dates: min value.',
                },
                max: {
                    type: "string",
                    description: "Maximum value for whole_number, decimal, or date validation",
                },
                allow_blank: {
                    type: "boolean",
                    description: "Allow blank cells (default true)",
                },
                sheet: { type: "string", description: "Optional sheet name" },
            },
            required: ["range", "type"],
        },
    },
];
// ─── Helper: parse hex color to {r, g, b} ─────────────────────────
function parseHex(hex) {
    const clean = hex.replace(/^#/, "");
    if (!/^[0-9a-fA-F]{6}$/.test(clean)) {
        throw new Error(`Invalid hex color: "${hex}". Use 6-digit hex like "FF0000".`);
    }
    return {
        r: parseInt(clean.substring(0, 2), 16),
        g: parseInt(clean.substring(2, 4), 16),
        b: parseInt(clean.substring(4, 6), 16),
    };
}
// Excel for Mac uses a single long integer for RGB: r*65536 + g*256 + b
function hexToExcelColor(hex) {
    const { r, g, b } = parseHex(hex);
    return r * 65536 + g * 256 + b;
}
// ─── Helper: map border style to AppleScript weight constant ──────
function borderWeight(style) {
    switch (style) {
        case "thin":
            return "border weight thin";
        case "medium":
            return "border weight medium";
        case "thick":
            return "border weight thick";
        default:
            return "border weight thin";
    }
}
// ─── Helper: map alignment to AppleScript constant ─────────────────
function hAlignConst(align) {
    switch (align) {
        case "left":
            return "horizontal align left";
        case "center":
            return "horizontal align center";
        case "right":
            return "horizontal align right";
        default:
            return "horizontal align left";
    }
}
// ─── Handler Implementations ───────────────────────────────────────
const handlers = {};
// 1. format_range
handlers.format_range = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const fontName = validateString(args.font_name, "font_name", false) || undefined;
        const fontSize = validateNumber(args.font_size, "font_size", 1, 409);
        const fontColor = validateString(args.font_color, "font_color", false) || undefined;
        const bold = args.bold !== undefined ? validateBoolean(args.bold, "bold") : undefined;
        const italic = args.italic !== undefined ? validateBoolean(args.italic, "italic") : undefined;
        const bgColor = validateString(args.background_color, "background_color", false) || undefined;
        const hAlign = args.horizontal_alignment
            ? validateEnum(args.horizontal_alignment, "horizontal_alignment", [
                "left",
                "center",
                "right",
            ])
            : undefined;
        const numberFormat = validateString(args.number_format, "number_format", false) || undefined;
        const lines = [];
        lines.push(`set targetRange to range ${esc(range)} of targetSheet`);
        // Font properties
        if (fontName) {
            lines.push(`set name of font object of targetRange to ${esc(fontName)}`);
        }
        if (fontSize !== undefined) {
            lines.push(`set font size of font object of targetRange to ${fontSize}`);
        }
        if (fontColor) {
            const colorVal = hexToExcelColor(fontColor);
            lines.push(`set color of font object of targetRange to ${colorVal}`);
        }
        if (bold !== undefined) {
            lines.push(`set bold of font object of targetRange to ${bold}`);
        }
        if (italic !== undefined) {
            lines.push(`set italic of font object of targetRange to ${italic}`);
        }
        // Interior / background
        if (bgColor) {
            const colorVal = hexToExcelColor(bgColor);
            lines.push(`set color of interior object of targetRange to ${colorVal}`);
        }
        // Alignment
        if (hAlign) {
            lines.push(`set ${hAlignConst(hAlign)} of targetRange to true`);
        }
        // Number format
        if (numberFormat) {
            lines.push(`set number format of targetRange to ${esc(numberFormat)}`);
        }
        if (lines.length === 1) {
            return ok("No formatting options specified. Range selected but nothing changed.");
        }
        lines.push(`return "Formatted range ${esc(range).slice(1, -1)} successfully"`);
        const result = await excelScript(lines.join("\n"), sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 2. set_column_width
handlers.set_column_width = async (args) => {
    try {
        const column = validateString(args.column, "column");
        const width = validateNumber(args.width, "width", 0, 1000);
        if (width === undefined)
            throw new Error("width is required");
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const body = `
      set column width of column ${esc(column)} of targetSheet to ${width}
      return "Set column ${esc(column).slice(1, -1)} width to ${width}"
    `;
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 3. set_row_height
handlers.set_row_height = async (args) => {
    try {
        const row = validateString(args.row, "row");
        const height = validateNumber(args.height, "height", 0, 1000);
        if (height === undefined)
            throw new Error("height is required");
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        // Support both single row "3" and range "1:5"
        const body = row.includes(":")
            ? `
        set row height of range ${esc(row)} of targetSheet to ${height}
        return "Set rows ${esc(row).slice(1, -1)} height to ${height}"
      `
            : `
        set row height of row ${parseInt(row, 10)} of targetSheet to ${height}
        return "Set row ${row} height to ${height}"
      `;
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 4. merge_cells
handlers.merge_cells = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const unmerge = validateBoolean(args.unmerge, "unmerge", false);
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const action = unmerge ? "unmerge" : "merge";
        const body = `
      ${action} range ${esc(range)} of targetSheet
      return "${unmerge ? "Unmerged" : "Merged"} range ${esc(range).slice(1, -1)}"
    `;
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 5. add_borders
handlers.add_borders = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const style = validateEnum(args.style, "style", ["thin", "medium", "thick"]);
        const color = validateString(args.color, "color", false) || undefined;
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const weight = borderWeight(style);
        // Edge indices in Excel AppleScript:
        // border top, border bottom, border left, border right,
        // border inside horizontal, border inside vertical
        const edges = [
            "border top",
            "border bottom",
            "border left",
            "border right",
            "border inside horizontal",
            "border inside vertical",
        ];
        const lines = [];
        lines.push(`set targetRange to range ${esc(range)} of targetSheet`);
        for (const edge of edges) {
            lines.push(`set borderObj to get border of targetRange which edge ${edge}`);
            lines.push(`set line style of borderObj to continuous`);
            lines.push(`set ${weight} of borderObj to true`);
            if (color) {
                const colorVal = hexToExcelColor(color);
                lines.push(`set color of borderObj to ${colorVal}`);
            }
        }
        lines.push(`return "Added ${style} borders to range ${esc(range).slice(1, -1)}"`);
        const result = await excelScript(lines.join("\n"), sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 6. sort_range
handlers.sort_range = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const sortBy = validateString(args.sort_by, "sort_by");
        const order = args.order
            ? validateEnum(args.order, "order", ["ascending", "descending"])
            : "ascending";
        const hasHeader = validateBoolean(args.has_header, "has_header", true);
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const sortOrder = order === "ascending" ? "sort ascending" : "sort descending";
        const headerOption = hasHeader ? "header yes" : "header no";
        // The key1 needs a cell reference in the sort column; use row 1 of that column
        const keyRef = `${sortBy}1`;
        const body = `
      sort range ${esc(range)} of targetSheet key1 range ${esc(keyRef)} of targetSheet order1 ${sortOrder} header ${headerOption}
      return "Sorted range ${esc(range).slice(1, -1)} by column ${esc(sortBy).slice(1, -1)} ${order}"
    `;
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 7. auto_filter
handlers.auto_filter = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const clear = validateBoolean(args.clear, "clear", false);
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        let body;
        if (clear) {
            body = `
        if autofilter mode of targetSheet then
          set autofilter mode of targetSheet to false
        end if
        return "Cleared auto filter on sheet"
      `;
        }
        else {
            body = `
        auto filter range ${esc(range)} of targetSheet
        return "Applied auto filter to range ${esc(range).slice(1, -1)}"
      `;
        }
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 8. find_replace
handlers.find_replace = async (args) => {
    try {
        const findText = validateString(args.find, "find");
        const replaceText = validateString(args.replace, "replace", false) || undefined;
        const range = validateString(args.range, "range", false) || undefined;
        const matchCase = validateBoolean(args.match_case, "match_case", false);
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const matchCaseStr = matchCase ? "true" : "false";
        let body;
        if (replaceText !== undefined) {
            // Find and replace
            const rangeExpr = range
                ? `range ${esc(range)} of targetSheet`
                : `used range of targetSheet`;
            body = `
        set targetRange to ${rangeExpr}
        replace of targetRange what ${esc(findText)} replacement ${esc(replaceText)} match case ${matchCaseStr}
        return "Replaced occurrences of ${esc(findText).slice(1, -1)} with ${esc(replaceText).slice(1, -1)}"
      `;
        }
        else {
            // Find only - count matches
            const rangeExpr = range
                ? `range ${esc(range)} of targetSheet`
                : `used range of targetSheet`;
            body = `
        set targetRange to ${rangeExpr}
        set matchCount to 0
        set firstFound to missing value
        set foundCell to find targetRange what ${esc(findText)} match case ${matchCaseStr}
        if foundCell is not missing value then
          set firstAddr to get address of foundCell
          set firstFound to firstAddr
          set matchCount to 1
          repeat
            set foundCell to find targetRange what ${esc(findText)} after foundCell match case ${matchCaseStr}
            if foundCell is missing value then exit repeat
            set currentAddr to get address of foundCell
            if currentAddr = firstFound then exit repeat
            set matchCount to matchCount + 1
          end repeat
        end if
        return "Found " & matchCount & " match(es) of ${esc(findText).slice(1, -1)}"
      `;
        }
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 9. auto_fill
handlers.auto_fill = async (args) => {
    try {
        const sourceRange = validateString(args.source_range, "source_range");
        const destRange = validateString(args.dest_range, "dest_range");
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const body = `
      autofill range ${esc(sourceRange)} of targetSheet destination range ${esc(destRange)} of targetSheet
      return "Auto-filled from ${esc(sourceRange).slice(1, -1)} to ${esc(destRange).slice(1, -1)}"
    `;
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 10. remove_duplicates
handlers.remove_duplicates = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const columns = validateArray(args.columns, "columns");
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        // Validate each column is an integer
        const colNums = [];
        for (const col of columns) {
            const num = validateInteger(col, "columns element", 1);
            if (num === undefined)
                throw new Error("Each column must be a positive integer");
            colNums.push(num);
        }
        if (colNums.length === 0) {
            throw new Error("columns must contain at least one column number");
        }
        const colList = `{${colNums.join(", ")}}`;
        const body = `
      remove duplicates range ${esc(range)} of targetSheet columns ${colList}
      return "Removed duplicates from range ${esc(range).slice(1, -1)} based on columns ${colNums.join(", ")}"
    `;
        const result = await excelScript(body, sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 11. add_conditional_format
handlers.add_conditional_format = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const type = validateEnum(args.type, "type", [
            "cell_value",
            "color_scale",
            "data_bar",
        ]);
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const formatColor = validateString(args.format_color, "format_color", false) || undefined;
        const lines = [];
        lines.push(`set targetRange to range ${esc(range)} of targetSheet`);
        if (type === "cell_value") {
            const operator = args.operator
                ? validateEnum(args.operator, "operator", [
                    "greater_than",
                    "less_than",
                    "between",
                    "equal",
                ])
                : undefined;
            if (!operator) {
                throw new Error("operator is required for cell_value conditional format");
            }
            const value = args.value;
            if (value === undefined || value === null) {
                throw new Error("value is required for cell_value conditional format");
            }
            // Map operator to Excel AppleScript constant
            const operatorMap = {
                greater_than: "operator greater",
                less_than: "operator less",
                between: "operator between",
                equal: "operator equal",
            };
            const opStr = operatorMap[operator];
            if (operator === "between") {
                const value2 = args.value2;
                if (value2 === undefined || value2 === null) {
                    throw new Error("value2 is required when operator is 'between'");
                }
                lines.push(`add format condition targetRange type cell value ${opStr} formula1 ${esc(String(value))} formula2 ${esc(String(value2))}`);
            }
            else {
                lines.push(`add format condition targetRange type cell value ${opStr} formula1 ${esc(String(value))}`);
            }
            // Apply formatting color to the condition
            if (formatColor) {
                const colorVal = hexToExcelColor(formatColor);
                lines.push(`set color of interior object of (format condition 1 of targetRange) to ${colorVal}`);
            }
        }
        else if (type === "color_scale") {
            lines.push(`add color scale format condition targetRange`);
        }
        else if (type === "data_bar") {
            lines.push(`add databar format condition targetRange`);
        }
        lines.push(`return "Added ${type} conditional format to range ${esc(range).slice(1, -1)}"`);
        const result = await excelScript(lines.join("\n"), sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// 12. add_data_validation
handlers.add_data_validation = async (args) => {
    try {
        const range = validateString(args.range, "range");
        const type = validateEnum(args.type, "type", [
            "list",
            "whole_number",
            "decimal",
            "date",
        ]);
        const values = validateString(args.values, "values", false) || undefined;
        const max = validateString(args.max, "max", false) || undefined;
        const allowBlank = validateBoolean(args.allow_blank, "allow_blank", true);
        const sheet = validateString(args.sheet, "sheet", false) || undefined;
        const lines = [];
        lines.push(`set targetRange to range ${esc(range)} of targetSheet`);
        // Map type to Excel AppleScript validation type constant
        if (type === "list") {
            if (!values) {
                throw new Error("values is required for list validation (comma-separated string)");
            }
            lines.push(`add data validation targetRange alert style stop operator between type validate list formula1 ${esc(values)}`);
        }
        else if (type === "whole_number") {
            const formula1 = values ? esc(values) : esc("0");
            const formula2 = max ? esc(max) : esc("999999999");
            lines.push(`add data validation targetRange alert style stop operator between type validate whole number formula1 ${formula1} formula2 ${formula2}`);
        }
        else if (type === "decimal") {
            const formula1 = values ? esc(values) : esc("0");
            const formula2 = max ? esc(max) : esc("999999999");
            lines.push(`add data validation targetRange alert style stop operator between type validate decimal formula1 ${formula1} formula2 ${formula2}`);
        }
        else if (type === "date") {
            const formula1 = values ? esc(values) : esc("1900-01-01");
            const formula2 = max ? esc(max) : esc("9999-12-31");
            lines.push(`add data validation targetRange alert style stop operator between type validate date formula1 ${formula1} formula2 ${formula2}`);
        }
        // Set allow blank
        if (!allowBlank) {
            lines.push(`set ignore blank of (validation object of targetRange) to false`);
        }
        lines.push(`return "Added ${type} data validation to range ${esc(range).slice(1, -1)}"`);
        const result = await excelScript(lines.join("\n"), sheet);
        return ok(result);
    }
    catch (error) {
        return fail(getErrorMessage(error));
    }
};
// ─── Module Export ─────────────────────────────────────────────────
export const advancedModule = { definitions, handlers };
