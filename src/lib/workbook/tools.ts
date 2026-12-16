// Tool definitions sent to Claude. Each maps 1:1 to a handler in operations.ts.
// Kept in a fixed order so the tools prefix stays byte-stable for prompt caching.

import type Anthropic from "@anthropic-ai/sdk";

type Tool = Anthropic.Beta.BetaTool;

const sheet = { type: "string", description: "Sheet name. Omit for the active sheet." } as const;
const range = { type: "string", description: 'A1 range, e.g. "A1:D20", whole columns "B:D", whole rows "2:5", or "all" for the used area.' } as const;
const headerRow = { type: "integer", description: "1-based header row. Omit to auto-detect." } as const;

const style = {
  type: "object",
  description: "Style properties to set. Use null to remove a property. Colors are #RRGGBB.",
  properties: {
    bold: { type: ["boolean", "null"] },
    italic: { type: ["boolean", "null"] },
    underline: { type: ["boolean", "null"] },
    strike: { type: ["boolean", "null"] },
    fontFamily: { type: ["string", "null"], description: 'e.g. "Calibri", "Arial", "Georgia"' },
    fontSize: { type: ["number", "null"], description: "Points (6-72)." },
    color: { type: ["string", "null"], description: "Text color #RRGGBB." },
    fill: { type: ["string", "null"], description: "Background color #RRGGBB." },
    hAlign: { type: ["string", "null"], enum: ["left", "center", "right", null] },
    vAlign: { type: ["string", "null"], enum: ["top", "middle", "bottom", null] },
    wrap: { type: ["boolean", "null"] },
    numFmt: {
      type: ["string", "null"],
      description:
        'Excel number format code ("$#,##0.00", "0.0%", "dd-mmm-yyyy", "#,##0", "[$₹-4009]#,##,##0.00") or a preset: general, text, number, integer, currency, currency_inr, currency_eur, currency_gbp, accounting, percent, percent_1dp, date, date_us, date_uk, date_short, date_long, datetime, time.',
    },
  },
  additionalProperties: false,
} as const;

const condition = {
  type: "object",
  properties: {
    kind: {
      type: "string",
      enum: ["equals", "notEquals", "contains", "notContains", "startsWith", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual", "between", "blank", "notBlank", "duplicate", "unique", "top", "bottom", "aboveAverage", "belowAverage", "formula"],
    },
    value: { type: ["string", "number"], description: "Comparison value (text comparisons ignore case)." },
    value2: { type: ["string", "number"], description: "Upper bound for between." },
    count: { type: "integer", description: "For top/bottom." },
    formula: { type: "string", description: 'For kind "formula": Excel formula relative to the first cell of the range, e.g. "=$E2<TODAY()".' },
  },
  required: ["kind"],
  additionalProperties: false,
} as const;

export const SHEET_TOOLS: Tool[] = [
  {
    name: "get_workbook_overview",
    description: "List every sheet with its used range, detected header row, column names, rules, filters and saved templates. Use after changes or when unsure what exists.",
    input_schema: { type: "object", properties: {}, additionalProperties: false },
  },
  {
    name: "read_range",
    description: "Read displayed values (and formulas) from a range, up to 2,000 cells. Set include_formatting to also get styles, merges, rules and widths.",
    input_schema: {
      type: "object",
      properties: { sheet, range, include_formatting: { type: "boolean" } },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "find_rows",
    description: "Search a sheet for rows containing text (case-insensitive), optionally within one column. Returns row numbers and values keyed by header. Use an empty query to list rows.",
    input_schema: {
      type: "object",
      properties: {
        sheet,
        query: { type: "string" },
        column: { type: "string", description: "Column letter or header name to search in." },
        header_row: headerRow,
        max_results: { type: "integer", description: "Default 30, max 100." },
      },
      required: ["query"],
      additionalProperties: false,
    },
  },
  {
    name: "set_cell_values",
    description: 'Write values into cells starting at start_cell, row by row. Strings starting with "=" become formulas. Use for adding or editing data. Existing cell formatting is kept.',
    input_schema: {
      type: "object",
      properties: {
        sheet,
        start_cell: { type: "string", description: 'Top-left cell, e.g. "A2".' },
        values: { type: "array", items: { type: "array", items: { type: ["string", "number", "boolean", "null"] } }, description: "2D array of rows." },
      },
      required: ["start_cell", "values"],
      additionalProperties: false,
    },
  },
  {
    name: "clear_range",
    description: "Clear values (default), formats, or everything in a range.",
    input_schema: {
      type: "object",
      properties: { sheet, range, what: { type: "string", enum: ["values", "formats", "all"] } },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "format_cells",
    description:
      'Set font, size, colors, bold/italic/underline, alignment, wrap, number format and borders on one or more ranges. Whole-column ranges ("C:C") set a column default that also formats future rows. Number/date formats convert matching text values (e.g. "2024-03-05", "$1,200") into real numbers/dates unless convert_text_values is false.',
    input_schema: {
      type: "object",
      properties: {
        sheet,
        range,
        ranges: { type: "array", items: { type: "string" }, description: "Several ranges with the same style." },
        style,
        border: {
          type: "object",
          properties: {
            sides: { type: "string", enum: ["all", "outline", "inside", "horizontal", "top", "bottom", "left", "right", "none"] },
            style: { type: "string", enum: ["thin", "medium", "thick", "dashed", "dotted", "double"] },
            color: { type: "string" },
          },
          additionalProperties: false,
        },
        convert_text_values: { type: "boolean" },
        date_order: { type: "string", enum: ["DMY", "MDY", "auto"], description: "How to read ambiguous dates like 03/04/2024." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "format_headers",
    description: "Style a header row (default: bold white text on dark blue, centered, wrapped, bottom border) and freeze it (freeze defaults to true). Pass style to override parts.",
    input_schema: {
      type: "object",
      properties: { sheet, header_row: headerRow, style, freeze: { type: "boolean" } },
      additionalProperties: false,
    },
  },
  {
    name: "apply_cell_style",
    description:
      'Apply a named style. Presets: header, title, subtitle, total, good (green), bad (red), neutral (amber), note, input, highlight, clear (remove formatting, keep number format), alternating_rows (banded rows below the first row of the range, also for future rows), professional_table (header + borders + alternating rows + frozen header; range must start at the header row), remove_alternating_rows.',
    input_schema: {
      type: "object",
      properties: {
        sheet,
        range,
        preset: { type: "string" },
        even_fill: { type: "string", description: "Alternating rows: fill for even data rows." },
        odd_fill: { type: "string", description: "Alternating rows: fill for odd data rows." },
      },
      required: ["preset"],
      additionalProperties: false,
    },
  },
  {
    name: "apply_conditional_formatting",
    description:
      'Add a live rule that styles cells when a condition holds (stays correct as data changes). To highlight whole rows based on one column (e.g. "pending clients in yellow"), give the full data range (e.g. "A2:H500") and test_column (e.g. "Status"). For number and date comparisons ("amount over 5000", "due before 1 March 2026") use greaterThan, lessThan or between with test_column and the value as a number or a yyyy-mm-dd date; use the formula kind only when no other kind fits.',
    input_schema: {
      type: "object",
      properties: {
        sheet,
        range,
        condition,
        test_column: { type: "string", description: "Column letter or header name tested for each row." },
        header_row: headerRow,
        style: {
          type: "object",
          properties: {
            fill: { type: "string" },
            color: { type: "string" },
            bold: { type: "boolean" },
            italic: { type: "boolean" },
            underline: { type: "boolean" },
            strike: { type: "boolean" },
          },
          additionalProperties: false,
        },
      },
      required: ["range", "condition", "style"],
      additionalProperties: false,
    },
  },
  {
    name: "remove_conditional_formatting",
    description: "Remove conditional rules by id, by overlapping range, or all on a sheet.",
    input_schema: {
      type: "object",
      properties: { sheet, rule_id: { type: "string" }, range },
      additionalProperties: false,
    },
  },
  {
    name: "resize_columns",
    description: 'Set column widths in pixels, or omit width to auto-fit columns to their content. columns: "A:D", "C", or "all".',
    input_schema: {
      type: "object",
      properties: { sheet, columns: { type: "string" }, width: { type: "number" }, max_width: { type: "number" } },
      additionalProperties: false,
    },
  },
  {
    name: "resize_rows",
    description: 'Set row heights in pixels, or omit height to fit content. rows: "1", "2:20", or "all".',
    input_schema: {
      type: "object",
      properties: { sheet, rows: { type: "string" }, height: { type: "number" } },
      required: ["rows"],
      additionalProperties: false,
    },
  },
  {
    name: "merge_cells",
    description: "Merge a range into one cell (top-left value kept, centered by default). Fails if other cells hold values unless discard_other_values is true; only set that after the user agrees.",
    input_schema: {
      type: "object",
      properties: { sheet, range, center: { type: "boolean" }, discard_other_values: { type: "boolean" } },
      required: ["range"],
      additionalProperties: false,
    },
  },
  {
    name: "unmerge_cells",
    description: "Unmerge merged ranges overlapping a range (or all).",
    input_schema: { type: "object", properties: { sheet, range }, additionalProperties: false },
  },
  {
    name: "freeze_panes",
    description: "Freeze the top N rows and/or left N columns. 0 and 0 unfreezes.",
    input_schema: {
      type: "object",
      properties: { sheet, rows: { type: "integer" }, cols: { type: "integer" } },
      additionalProperties: false,
    },
  },
  {
    name: "create_sheet",
    description: "Create a new sheet, optionally with headers, rows (strings starting with = are formulas), and a saved template's format.",
    input_schema: {
      type: "object",
      properties: {
        name: { type: "string" },
        headers: { type: "array", items: { type: "string" } },
        rows: { type: "array", items: { type: "array", items: { type: ["string", "number", "boolean", "null"] } } },
        template: { type: "string", description: "Saved template name to format the sheet with." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "duplicate_sheet",
    description: "Copy a sheet with its values, formulas and formatting.",
    input_schema: { type: "object", properties: { sheet, new_name: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "rename_sheet",
    description: "Rename a sheet; formulas referring to it are updated.",
    input_schema: { type: "object", properties: { sheet, new_name: { type: "string" } }, required: ["new_name"], additionalProperties: false },
  },
  {
    name: "delete_sheet",
    description: "Delete a sheet. Only when the user clearly asked to delete it.",
    input_schema: { type: "object", properties: { sheet }, required: ["sheet"], additionalProperties: false },
  },
  {
    name: "insert_rows",
    description: "Insert blank rows above a 1-based row. Formulas, merges and rules shift.",
    input_schema: { type: "object", properties: { sheet, before_row: { type: "integer" }, count: { type: "integer" } }, required: ["before_row"], additionalProperties: false },
  },
  {
    name: "delete_rows",
    description: 'Delete rows, e.g. "5", "5:7" or "3,8,10:12". Only when the user asked to remove data.',
    input_schema: { type: "object", properties: { sheet, rows: { type: "string" } }, required: ["rows"], additionalProperties: false },
  },
  {
    name: "insert_columns",
    description: "Insert blank columns before a column letter.",
    input_schema: { type: "object", properties: { sheet, before_column: { type: "string" }, count: { type: "integer" } }, required: ["before_column"], additionalProperties: false },
  },
  {
    name: "delete_columns",
    description: 'Delete columns, e.g. "C" or "C:D". Only when the user asked to remove data.',
    input_schema: { type: "object", properties: { sheet, columns: { type: "string" } }, required: ["columns"], additionalProperties: false },
  },
  {
    name: "sort_range",
    description:
      'Sort data rows below the detected header (or header_row) by one or more actual column headers. Order defaults to ascending; use "asc" for A→Z, smallest or oldest first and "desc" for Z→A, largest or newest first. Rows move with their formatting, links and merged cells. Text amounts like "12.5K", "1.2M", "2 Lakh", "₹5,000", "4.5%" and text dates are compared by value; blanks go last. Use custom_order for non-alphabetical order (e.g. tiers or statuses). Sorts one sheet per call: to sort several or all sheets, call it once per sheet name.',
    input_schema: {
      type: "object",
      properties: {
        sheet,
        range: { type: "string", description: "Rows to sort, excluding the header. Omit for all data rows." },
        header_row: headerRow,
        keys: {
          type: "array",
          items: {
            type: "object",
            properties: {
              column: { type: "string", description: "Letter or header name." },
              order: { type: "string", enum: ["asc", "desc"] },
              custom_order: {
                type: "array",
                items: { type: "string" },
                description: 'Values in the wanted order, e.g. ["Nano", "Micro", "Macro"] (case-insensitive). Unlisted values follow, sorted normally.',
              },
            },
            required: ["column"],
            additionalProperties: false,
          },
        },
      },
      required: ["keys"],
      additionalProperties: false,
    },
  },
  {
    name: "set_filter",
    description: "Show only rows matching all conditions (other rows are hidden, not deleted). Replaces any existing filter.",
    input_schema: {
      type: "object",
      properties: {
        sheet,
        header_row: headerRow,
        conditions: {
          type: "array",
          items: {
            type: "object",
            properties: {
              column: { type: "string" },
              kind: condition.properties.kind,
              value: { type: ["string", "number"] },
              value2: { type: ["string", "number"] },
              values: { type: "array", items: { type: "string" }, description: "Keep rows equal to any of these." },
            },
            required: ["column"],
            additionalProperties: false,
          },
        },
      },
      required: ["conditions"],
      additionalProperties: false,
    },
  },
  {
    name: "clear_filter",
    description: "Remove the filter and show all rows.",
    input_schema: { type: "object", properties: { sheet }, additionalProperties: false },
  },
  {
    name: "copy_range",
    description: "Copy or move a range within or between sheets. what: all (values, formulas, formats), values (computed values only), or formats.",
    input_schema: {
      type: "object",
      properties: {
        from_sheet: { type: "string" },
        from_range: { type: "string" },
        to_sheet: { type: "string" },
        to_cell: { type: "string" },
        mode: { type: "string", enum: ["copy", "move"] },
        what: { type: "string", enum: ["all", "values", "formats"] },
      },
      required: ["from_range", "to_cell"],
      additionalProperties: false,
    },
  },
  {
    name: "clean_data",
    description:
      'Clean data rows below the header, in order. Operation types: trim, collapse_spaces, upper, lower, title, phone (pattern like "+91 XXXXX XXXXX" or "(XXX) XXX-XXXX"; X = digit, filled from the right), to_number, to_date (date_order, num_fmt), replace (find, replace_with), fill_blanks (value), remove_duplicate_rows (columns = key columns, default all), remove_empty_rows. columns defaults to all columns.',
    input_schema: {
      type: "object",
      properties: {
        sheet,
        header_row: headerRow,
        operations: {
          type: "array",
          items: {
            type: "object",
            properties: {
              type: { type: "string" },
              columns: { type: "array", items: { type: "string" }, description: "Letters or header names." },
              pattern: { type: "string" },
              date_order: { type: "string", enum: ["DMY", "MDY", "auto"] },
              num_fmt: { type: "string" },
              find: { type: "string" },
              replace_with: { type: "string" },
              value: { type: ["string", "number"] },
            },
            required: ["type"],
            additionalProperties: false,
          },
        },
      },
      required: ["operations"],
      additionalProperties: false,
    },
  },
  {
    name: "generate_formula",
    description: "Check an Excel formula and compute its result at a cell without writing it. Use to verify a formula before applying it or to answer calculation questions.",
    input_schema: {
      type: "object",
      properties: { sheet, formula: { type: "string" }, cell: { type: "string", description: "Cell the formula is evaluated at (for relative refs)." } },
      required: ["formula"],
      additionalProperties: false,
    },
  },
  {
    name: "apply_formula",
    description: 'Write a formula into a range: it is written as given for the top-left cell and filled across the range with relative references adjusted (like Excel fill-down), e.g. range "F2:F120", formula "=D2*E2". Refuses to overwrite values unless overwrite is true.',
    input_schema: {
      type: "object",
      properties: { sheet, range, formula: { type: "string" }, overwrite: { type: "boolean" } },
      required: ["range", "formula"],
      additionalProperties: false,
    },
  },
  {
    name: "create_summary_table",
    description: "Create a new sheet summarizing data grouped by a column, with live SUMIF/COUNTIF/AVERAGEIF/MINIFS/MAXIFS formulas and a total row.",
    input_schema: {
      type: "object",
      properties: {
        source_sheet: { type: "string" },
        header_row: headerRow,
        group_by: { type: "string", description: "Letter or header name." },
        aggregates: {
          type: "array",
          items: {
            type: "object",
            properties: {
              column: { type: "string", description: "Letter or header name of the values, e.g. \"Amount\". Required for sum, average, min and max." },
              function: { type: "string", enum: ["sum", "count", "average", "min", "max"] },
              label: { type: "string" },
            },
            required: ["function"],
            additionalProperties: false,
          },
        },
        target_sheet: { type: "string", description: "Name for the new summary sheet." },
      },
      required: ["group_by"],
      additionalProperties: false,
    },
  },
  {
    name: "apply_data_validation",
    description: "Add a dropdown list or a number/date/text-length rule to a range. strict (default true) rejects invalid entries; false only warns.",
    input_schema: {
      type: "object",
      properties: {
        sheet,
        range,
        type: { type: "string", enum: ["list", "wholeNumber", "decimal", "date", "textLength"] },
        values: { type: "array", items: { type: "string" } },
        min: { type: "number", description: "For dates: Excel serial number." },
        max: { type: "number" },
        strict: { type: "boolean" },
        message: { type: "string" },
      },
      required: ["range", "type"],
      additionalProperties: false,
    },
  },
  {
    name: "remove_data_validation",
    description: "Remove validation rules overlapping a range, or all.",
    input_schema: { type: "object", properties: { sheet, range }, additionalProperties: false },
  },
  {
    name: "analyze_reference_format",
    description: 'Describe the structure and formatting of a reference: "reference" (the file the user attached), a saved template name, or a sheet name. Returns columns, header and cell styles, widths, number formats, alternating rows, rules, validations and title rows.',
    input_schema: { type: "object", properties: { source: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "save_template",
    description: 'Save the format of "reference" or a sheet as a named template for reuse. set_as_default makes newly imported sheets use it ("use this format for all future client records").',
    input_schema: {
      type: "object",
      properties: {
        name: { type: "string" },
        source: { type: "string", description: '"reference" or a sheet name.' },
        header_row: headerRow,
        description: { type: "string" },
        set_as_default: { type: "boolean" },
      },
      required: ["name", "source"],
      additionalProperties: false,
    },
  },
  {
    name: "apply_template",
    description:
      'Make a sheet look like a template: "reference", a saved template, or another sheet. Copies header and column styles, number formats, widths, alternating rows, conditional rules, dropdowns, frozen panes, column formulas, and title rows (when there is room). Matches columns by header name. rearrange_columns reorders columns to the template order and adds missing ones (existing data kept).',
    input_schema: {
      type: "object",
      properties: {
        target_sheet: { type: "string" },
        template: { type: "string" },
        rearrange_columns: { type: "boolean" },
        header_row: { type: "integer", description: "Header row of the target sheet; omit to detect." },
      },
      required: ["template"],
      additionalProperties: false,
    },
  },
  {
    name: "set_default_template",
    description: 'Set (or clear with "none") the template applied to newly imported sheets.',
    input_schema: { type: "object", properties: { template: { type: "string" } }, required: ["template"], additionalProperties: false },
  },
  {
    name: "export_formatted_excel",
    description: "Start a download: xlsx (whole workbook with formatting and formulas) or csv (one sheet, raw values only).",
    input_schema: { type: "object", properties: { format: { type: "string", enum: ["xlsx", "csv"] }, sheet }, additionalProperties: false },
  },
  {
    name: "undo_formatting",
    description: "Undo the last N changes (formatting or data) from the app's history. Use when the user asks to undo or revert. Make no further changes in the same turn.",
    input_schema: { type: "object", properties: { steps: { type: "integer" } }, additionalProperties: false },
  },
];
