const scalarCellSchema = { type: ["string", "number", "boolean", "null"] };
const matrixSchema = { type: "array", items: { type: "array", items: scalarCellSchema } };
const tableFormatSchema = { type: "object", additionalProperties: true };
const tableCellAddressSchema = { type: "object", properties: { row: { type: "number" }, col: { type: "number" }, column: { type: "number" } }, required: ["row"], additionalProperties: false };
const tableFieldsSchema = { type: "array", items: { type: "string" } };
const batchOperationSchema = { type: "object", properties: { operationId: { type: "string" }, tool: { type: "string" }, input: { type: "object", additionalProperties: true } }, required: ["tool"], additionalProperties: false };
const textFormatSchema = { type: "object", properties: { fontName: { type: "string" }, fontSize: { type: "number" }, bold: { type: "boolean" }, italic: { type: "boolean" }, underline: { type: "boolean" }, color: { type: "string" }, highlightColor: { type: "string" } }, additionalProperties: false };
const paragraphFormatSchema = { type: "object", properties: { alignment: { type: "string" }, lineSpacing: { type: "number" }, lineSpacingRule: { type: ["string", "number"] }, lineSpacingValue: { type: "number" }, spaceBefore: { type: "number" }, spaceAfter: { type: "number" }, firstLineIndent: { type: "number" }, leftIndent: { type: "number" }, rightIndent: { type: "number" }, keepWithNext: { type: "boolean" }, pageBreakBefore: { type: "boolean" } }, additionalProperties: false };
const fontFormatSchema = { type: "object", properties: { fontName: { type: "string" }, fontSize: { type: "number" }, bold: { type: "boolean" }, italic: { type: "boolean" }, underline: { type: "boolean" }, color: { type: "string" } }, additionalProperties: false };

export const tools = [
  {
    name: "wps.list_sessions",
    description: "List active WPS add-in sessions registered with the local bridge.",
    inputSchema: { type: "object", properties: { onlyOnline: { type: "boolean" }, includeOffline: { type: "boolean" }, onlyBound: { type: "boolean" }, host: { type: "string" }, sessionId: { type: "string" }, documentKey: { type: "string" }, projectId: { type: "string" }, threadId: { type: "string" }, binding: { type: "object", additionalProperties: true } }, additionalProperties: false },
  },
  {
    name: "wps.connection_status",
    description: "Diagnose WPS Connector bridge, add-in, sessions, binding, and recommended session routing for other models or agents before calling Writer/Spreadsheet tools.",
    inputSchema: {
      type: "object",
      properties: {
        onlyOnline: { type: "boolean" },
        onlyBound: { type: "boolean" },
        host: { type: "string" },
        sessionId: { type: "string" },
        projectId: { type: "string" },
        projectName: { type: "string" },
        projectPath: { type: "string" },
        threadId: { type: "string" },
        conversationId: { type: "string" },
        binding: { type: "object", additionalProperties: true }
      },
      additionalProperties: false
    },
  },
  {
    name: "wps.batch",
    description: "Run multiple WPS Connector tool operations sequentially in one bridge call, with per-step timing, dryRun, optional saveAfter, and optional verifyAfter operations.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        operations: { type: "array", items: batchOperationSchema },
        stopOnError: { type: "boolean" },
        dryRun: { type: "boolean" },
        saveAfter: { type: "boolean" },
        verifyAfter: { type: "array", items: batchOperationSchema }
      },
      required: ["operations"],
      additionalProperties: false
    },
  },
  {
    name: "wps.open_pane",
    description: "Open the WPS Connector task pane for the selected Writer or Spreadsheet session.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, host: { type: "string" }, view: { type: "string" }, documentKey: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wps.save_binding",
    description: "Save or take over the project/thread binding of a WPS session, equivalent to clicking 保存绑定 in the WPS Connector pane. Lets a new agent thread (for example ZCode with trusted threadId=\"zcode\") adopt a document bound by an older Codex thread without manual pane work. threadId defaults to the caller's trusted identity; the previous thread keeps access by supplying the binding's projectPath/projectId (project-level fallback, enabled by default; disable with WPS_CONNECTOR_ALLOW_PROJECT_FALLBACK=0). Pass clear:true to remove the binding.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, projectName: { type: "string" }, projectPath: { type: "string" }, projectId: { type: "string" }, threadTitle: { type: "string" }, threadCwd: { type: "string" }, documentRole: { type: "string" }, clear: { type: "boolean" } }, required: ["sessionId"], additionalProperties: false },
  },

  {
    name: "wps.create_et_wpp_data_source",
    description: "Create or refresh a local WPS Spreadsheet data source for WPS Writer table synchronization. This does not require Codex project binding.",
    inputSchema: { type: "object", properties: { etSessionId: { type: "string" }, sessionId: { type: "string" }, sourceId: { type: "string" }, name: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, refreshSelection: { type: "boolean" }, headerRowCount: { type: "number" }, preserveFormatting: { type: "boolean" }, formatReadMode: { type: "string", enum: ["full", "profile"] } }, additionalProperties: false },
  },
  {
    name: "wps.list_et_wpp_data_sources",
    description: "List pending and bound WPS Spreadsheet data sources for WPS Writer table synchronization.",
    inputSchema: { type: "object", properties: { status: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wps.delete_et_wpp_data_source",
    description: "Delete an unbound WPS Spreadsheet data source.",
    inputSchema: { type: "object", properties: { sourceId: { type: "string" } }, required: ["sourceId"], additionalProperties: false },
  },
  {
    name: "wps.unbind_et_wpp_data_source",
    description: "Unbind a WPS Spreadsheet data source from one or more WPS Writer tables while preserving the source definition.",
    inputSchema: { type: "object", properties: { sourceId: { type: "string" }, syncId: { type: "string" } }, required: ["sourceId"], additionalProperties: false },
  },
  {
    name: "wps.unbind_et_wpp_data_sources",
    description: "Unbind selected WPS Spreadsheet to WPS Writer binding relations across multiple sources in one persisted operation.",
    inputSchema: { type: "object", properties: { bindings: { type: "array", items: { type: "object", properties: { sourceId: { type: "string" }, syncId: { type: "string" } }, required: ["sourceId", "syncId"], additionalProperties: false } } }, required: ["bindings"], additionalProperties: false },
  },
  {
    name: "wps.create_et_wpp_table_sync",
    description: "Bind a WPS Spreadsheet range/source to an existing WPS Writer table for repeatable synchronization.",
    inputSchema: { type: "object", properties: { sourceId: { type: "string" }, syncId: { type: "string" }, name: { type: "string" }, etSessionId: { type: "string" }, wppSessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, wppTableIndex: { type: "number" }, tableIndex: { type: "number" }, allowStructuralChanges: { type: "boolean" }, allowCachedSource: { type: "boolean" }, headerRowCount: { type: "number" }, syncHeader: { type: "boolean" }, rowMatchEnabled: { type: "boolean" }, rowMatchKeyColumn: { type: "number" }, preserveUnmatchedWordRows: { type: "boolean" }, appendNewExcelRows: { type: "boolean" }, columnMapping: { type: "array", items: { type: "number" } }, refreshFormatting: { type: "boolean" } }, additionalProperties: false },
  },
  {
    name: "wps.insert_et_wpp_data_source",
    description: "Insert a WPS Spreadsheet data source into the active WPS Writer document as a table and create the sync binding.",
    inputSchema: { type: "object", properties: { sourceId: { type: "string" }, wppSessionId: { type: "string" }, operationId: { type: "string" }, headerRowCount: { type: "number" }, syncHeader: { type: "boolean" }, border: { type: "boolean" }, preserveFormatting: { type: "boolean" }, formatReadMode: { type: "string", enum: ["full", "profile"] }, refreshFormatting: { type: "boolean" }, allowCachedSource: { type: "boolean" } }, required: ["sourceId"], additionalProperties: false },
  },
  {
    name: "wps.list_et_wpp_table_syncs",
    description: "List saved WPS Spreadsheet to WPS Writer table sync bindings.",
    inputSchema: { type: "object", properties: { sourceId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wps.sync_et_wpp_table",
    description: "Synchronize one WPS Writer table from its bound WPS Spreadsheet source.",
    inputSchema: { type: "object", properties: { syncId: { type: "string" }, previewOnly: { type: "boolean" }, headerRowCount: { type: "number" }, syncHeader: { type: "boolean" }, rowMatchEnabled: { type: "boolean" }, rowMatchKeyColumn: { type: "number" }, preserveUnmatchedWordRows: { type: "boolean" }, appendNewExcelRows: { type: "boolean" }, allowStructuralChanges: { type: "boolean" }, preserveFormatting: { type: "boolean" }, refreshFormatting: { type: "boolean" }, config: { type: "object", additionalProperties: true } }, required: ["syncId"], additionalProperties: false },
  },
  {
    name: "et.read_selection",
    description: "Read the current WPS Spreadsheet selection.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" } },
      additionalProperties: false,
    },
  },
  {
    name: "et.select_range",
    description: "Select/reveal a WPS Spreadsheet range for explicit navigation. verifySelection:true requires sheetName and verifies actual active sheet and selection. Background writes do not activate sheets.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, verifySelection:{type:"boolean"} }, required: ["address"], additionalProperties: false },
  },
  {
    name: "et.inspect_sheet_overlays",
    description: "Inspect WPS Spreadsheet floating shapes, comments, and data validation input messages on a worksheet.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, maxItems: { type: "number" }, includeValidation: { type: "boolean" }, maxRows: { type: "number" }, maxColumns: { type: "number" } }, additionalProperties: false },
  },
  {
    name: "et.delete_sheet_overlays",
    description: "Delete WPS Spreadsheet floating shapes, comments, or validation input messages matching a text query. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, query: { type: "string" }, text: { type: "string" }, dryRun: { type: "boolean" }, deleteAll: { type: "boolean" }, maxRows: { type: "number" }, maxColumns: { type: "number" } }, additionalProperties: false },
  },
  {
    name: "et.list_worksheets",
    description: "List worksheets in the active WPS Spreadsheet workbook.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "et.add_worksheet",
    description: "Add a worksheet to the active WPS Spreadsheet workbook.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, name: { type: "string" }, sheetName: { type: "string" }, activate: { type: "boolean" } },
      additionalProperties: false,
    },
  },
  {
    name:"et.freeze_panes_verified",
    description:"Set exact currently active worksheet freeze rows/columns with real native before/after state. Explicit zeros both clear. Does not auto activate another sheet, no content changes.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},rows:{type:"integer",minimum:0,maximum:200},columns:{type:"integer",minimum:0,maximum:100}},required:["sheetName","rows","columns"],additionalProperties:false},
  },
  {
    name:"et.set_tab_color_verified",
    description:"Set exact named worksheet tab color #RRGGBB, or null clears. Real before/after tab inventory of all worksheets, no data/formula changes.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},color:{type:["string","null"]}},required:["sheetName","color"],additionalProperties:false},
  },
  {
    name: "et.set_gridlines",
    description: "Show or hide default worksheet gridlines (view only, never cell borders). Explicit sheetName and true/false; uses native worksheet view when identifiable, or current active sheet window only, fails closed if unavailable. No activation of other sheets, native readback required.",
    inputSchema: {type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},showGridlines:{type:"boolean"}},required:["sheetName","showGridlines"],additionalProperties:false},
  },
  {
    name: "et.set_worksheet_visibility",
    description: "Hide or restore one explicitly named ordinary worksheet without deleting or changing its data/formulas. Requires exact sheetName and boolean visible. Last visible sheet, system and VeryHidden are refused. Native inventory before and after verifies target and all other worksheet states. No implicit activation, no force.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},visible:{type:"boolean"}},required:["sheetName","visible"],additionalProperties:false},
  },
  {
    name:"et.create_chart_verified",
    description:"Create one native linked column/bar/line/pie chart from local sourceRange (header row, first column categories, 1–8 numeric data series; pie one). Exact sheetName, unique name, title, chartType, sourceRange and single-cell anchor outside source required. No external references, no deletion, no retry if unverified; actual native linked categories and values checked.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},name:{type:"string"},title:{type:"string"},chartType:{type:"string",enum:["column","bar","line","pie"]},sourceRange:{type:"string"},anchor:{type:"string"},width:{type:"number",minimum:100,maximum:1000},height:{type:"number",minimum:100,maximum:1000}},required:["sheetName","name","title","chartType","sourceRange","anchor"],additionalProperties:false},
  },
  {
    name:"et.list_charts_verified",
    description:"List all charts on exact named worksheet with actual native linked series references, chart type and title. Fails closed if inventory unavailable; no write.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"}},required:["sheetName"],additionalProperties:false},
  },
  {
    name:"et.rename_worksheet_verified",
    description:"Rename exact ordinary sheet to unique explicit name with confirmRename:true, bounded simple workbook and complete native values/cross-sheet formula references verified; complex objects/names/merges/dynamic refs refuse. No delete or activation, no replay if unverified.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},oldName:{type:"string"},newName:{type:"string"},confirmRename:{type:"boolean",const:true}},required:["oldName","newName","confirmRename"],additionalProperties:false},
  },
  {
    name: "et.rename_worksheet",
    description: "Rename a worksheet in the active WPS Spreadsheet workbook.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, oldName: { type: "string" }, newName: { type: "string" }, activate: { type: "boolean" } },
      required: ["oldName", "newName"],
      additionalProperties: false,
    },
  },
  {
    name: "et.delete_worksheet",
    description: "Delete a worksheet from the active WPS Spreadsheet workbook. For safe default empty Sheet1 deletion, explicitly use sheetName=Sheet1, confirmBlank=true and no force: native proof before mutation; any missing evidence refuses. Legacy force is not part of this restricted mode.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, force: { type: "boolean" }, confirmBlank: {type:"boolean",description:"True only for explicitly authorized default Sheet1; fail closed unless proved blank, never combine with force."} },
      required: ["sheetName"],
      additionalProperties: false,
    },
  },
  {
    name: "et.read_range",
    description: "Read a specific WPS Spreadsheet range.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, includeFormulas: { type: "boolean" }, includeFormats: { type: "boolean" }, includeCellFormats: { type: "boolean" }, includeDisplayText: { type: "boolean" }, formatMode: { type: "string", enum: ["full", "profile"] }, formatProfileHeaderRows: { type: "number" }, chunkRows: { type: "number", description: "Read values in row chunks of this size instead of one whole-range read; use for very large ranges." }, metadataOnly: { type: "boolean", description: "Return range dimensions without reading cells." }, maxCellCount: { type: "number", description: "Limit cell count (default and hard maximum 100000). Use metadataOnly or split ranges." } },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "et.read_used_range",
    description: "Read the used range (sheet.UsedRange) of a WPS Spreadsheet worksheet without knowing its address in advance.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, includeFormulas: { type: "boolean" }, includeFormats: { type: "boolean" }, includeCellFormats: { type: "boolean" }, includeDisplayText: { type: "boolean" }, formatMode: { type: "string", enum: ["full", "profile"] }, formatProfileHeaderRows: { type: "number" }, chunkRows: { type: "number", description: "Read values in row chunks of this size instead of one whole-range read; use for very large ranges." }, metadataOnly: { type: "boolean", description: "Return range dimensions without reading cells." }, maxCellCount: { type: "number", description: "Limit cell count (default and hard maximum 100000). Use metadataOnly or split ranges." } },
      additionalProperties: false,
    },
  },
  {
    name: "et.write_range",
    description: "One execution owner per document/range write: delegation is allowed, but disjoint scope only; parent accepts the complete verified receipt and never repeats writes or readback unless a specific failure or coverage gap exists. Write values to a WPS Spreadsheet range. The matrix must fit inside address: a matrix larger than the address region is rejected with ET_RANGE_SIZE_MISMATCH and nothing is written (WPS would silently drop the extra cells). A smaller matrix shrinks the region to the matrix size and the result reports the written address with addressResized true. numberFormats must match the written region exactly. Every matrix is checked before the first write. Writing into cells that already hold non-empty content is refused with TARGET_RANGE_NOT_EMPTY unless overwriteConfirmed is true. 字符串值默认按文本写入（不做宿主类型推断）：\"2025-12-31\"、\"1-5\" 保持文本，不会静默转成日期序列值/数字；数值保持数值；显式传 forceText: false 恢复旧的宿主推断行为；调用方提供的 numberFormats 优先于默认文本格式。以 = 开头的字符串值默认按字面文本写入，除非显式传 treatLeadingEqualsAsFormula: true；formulas / formulaRanges 不受影响，仍写真实公式。写入后回读校验是宽容的：回读结果与写入值仅在宿主归一化上不同（全角 ↔ 半角标点，如 （ ） ， 。 ： ； ＋ － ＝、去首尾 / 折叠空白），或对预期文本值发生文本→数字/日期强转时，只作为 warning（verificationOnly 风格）上报，block 仍为 ok，也不会中断 et.write_blocks 的后续 block；真实失败（工作表受保护、写入完全未生效）仍为致命错误（SHEET_PROTECTED / WRITE_NOT_APPLIED），回读无法执行时返回 verified false、verification.status unverified。sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string" },
        address: { type: "string" },
        values: matrixSchema, valuesJson: { type: "string", description: "Exact JSON-encoded 2D matrix; prefer this if DSH provider strips nested array items. Mutually exclusive with values." },
        formulas: matrixSchema, formulasJson: { type: "string", description: "Exact JSON-encoded 2D matrix; prefer this if DSH provider strips nested array items. Mutually exclusive with formulas." },
        formulaRanges: { type: "array", items: { type: "object", properties: { address: { type: "string" }, formulas: matrixSchema, formulasJson: { type: "string" } }, required: ["address"], anyOf: [{ required: ["formulas"] }, { required: ["formulasJson"] }], additionalProperties: false } },
        numberFormats: matrixSchema, numberFormatsJson: { type: "string", description: "Exact JSON-encoded 2D matrix; prefer this if DSH provider strips nested array items. Mutually exclusive with numberFormats." },
        forceText: { type: "boolean", description: "字符串值默认已按文本格式写入（默认隐式开启），通常无需传。显式传 false 恢复旧的宿主类型推断行为（\"2025-12-31\" 可能被转成日期序列值/数字）；显式传 true 与 numberFormats 互斥（同传会报 INVALID_ARGUMENT）；不影响 formulas / formulaRanges。" },
        treatLeadingEqualsAsFormula: { type: "boolean", description: "默认 false：以 = 开头的字符串值按字面文本写入；显式传 true 才把该字符串作为公式写入。formulas / formulaRanges 不受影响，仍写真实公式。" },
        overwriteConfirmed: { type: "boolean", description: "Set true to allow overwriting cells that already contain non-empty content." },
      },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "et.format_range",
    description: "WPS generic fontName requires readable native Font.Name; unsupported returns PLAN_FONT_NAME_UNSUPPORTED before mutation. If font face is incidental, omit explicitly and disclose; do not imply font changed. Format a WPS Spreadsheet range. horizontalAlignment accepts left / center / right / justify / distributed and verticalAlignment accepts top / center / bottom; any other value is rejected with INVALID_ARGUMENT instead of being skipped. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。columnWidth 作用于地址中包含的列（行号被忽略）；border 只支持 true（加边框），清除边框不支持（border: false 是 no-op），需要视觉抹平可传 borderColor: \"FFFFFF\"。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string" },
        address: { type: "string" },
        fontName: { type: "string" },
        fontSize: { type: "number" },
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        underline: { type: ["boolean", "number", "string"] },
        indentLevel: { type: "number" },
        leftIndent: { type: "number" },
        firstLineIndent: { type: "number" },
        rightIndent: { type: "number" },
        fontColor: { type: "string" },
        fillColor: { type: "string" },
        numberFormat: { type: "string" },
        verticalAlignment: { type: "string" },
        wrapText: { type: "boolean" },
        rowHeight: { type: "number" },
        columnWidth: { type: "number" },
        horizontalAlignment: { type: "string" },
        border: { type: "boolean" },
        borderColor: { type: "string" },
        autofit: { type: "boolean" },
      },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "et.format_range_batch",
    description: "WPS generic fontName requires readable native Font.Name; unsupported returns PLAN_FONT_NAME_UNSUPPORTED before mutation. If font face is incidental, omit explicitly and disclose; do not imply font changed. Format multiple WPS Spreadsheet ranges in one tool call (title / header / data area / column widths). Each item takes the same flat format fields as et.format_range (bold, fillColor, numberFormat, horizontalAlignment, border, columnWidth, ...). All items are preflighted first (unknown fields, invalid addresses, missing worksheets are rejected with zero items formatted). Returns per-item applied field names. sheetName 必填（顶层 sheetName 或每个 item 各自 sheetName 均可），不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。verifyFormats 为 true 时逐项回读比对格式，每个 item 结果会带 formatVerified、formatMismatch（[{field, expected, actual}]）、formatUnverifiedFields（本工具无法可靠回读的字段，如 underline/indent*/rowHeight/columnWidth/border/borderColor/autofit），以及回读失败时的 formatVerifyError；验证失败不等于应用失败，item 的 ok 仍按应用结果判定。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string" },
        verifyFormats: { type: "boolean", description: "开启后逐项回读比对格式，item 结果带 formatVerified / formatMismatch / formatUnverifiedFields / formatVerifyError；验证失败不等于应用失败，item 的 ok 仍按应用结果判定。" },
        items: {
          type: "array",
          minItems: 1,
          items: {
            type: "object",
            properties: {
              sheetName: { type: "string" },
              address: { type: "string" },
              fontName: { type: "string" },
              fontSize: { type: "number" },
              bold: { type: "boolean" },
              italic: { type: "boolean" },
              underline: { type: ["boolean", "number", "string"] },
              indentLevel: { type: "number" },
              leftIndent: { type: "number" },
              firstLineIndent: { type: "number" },
              rightIndent: { type: "number" },
              fontColor: { type: "string" },
              fillColor: { type: "string" },
              numberFormat: { type: "string" },
              verticalAlignment: { type: "string" },
              wrapText: { type: "boolean" },
              rowHeight: { type: "number" },
              columnWidth: { type: "number" },
              horizontalAlignment: { type: "string" },
              border: { type: "boolean" },
              borderColor: { type: "string" },
              autofit: { type: "boolean" },
            },
            required: ["address"],
            additionalProperties: false,
          },
        },
      },
      required: ["items"],
      additionalProperties: false,
    },
  },
  {
    name:"et.merge_cells_verified",
    description:"Exact ordinary worksheet and one local rectangle of 2–100 cells. All nonanchor values/formulas must be proven empty; partial existing merge, unknown native geometry/content or unsafe scope refuse. Verify exact merged/unmerged geometry, unchanged contents/formulas and adjacent controls. No force, data loss or automatic replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},address:{type:"string"}},required:["sheetName","address"],additionalProperties:false},
  },
  {
    name:"et.unmerge_cells_verified",
    description:"Exact ordinary worksheet and one local rectangle of 2–100 cells. All nonanchor values/formulas must be proven empty; partial existing merge, unknown native geometry/content or unsafe scope refuse. Verify exact merged/unmerged geometry, unchanged contents/formulas and adjacent controls. No force, data loss or automatic replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},address:{type:"string"}},required:["sheetName","address"],additionalProperties:false},
  },
  {
    name: "et.merge_cells",
    description: "Merge a WPS Spreadsheet range and verify the merged region by native readback (Range.MergeArea). Fails with MERGE_OVERLAP when the requested range partially overlaps an existing merged region; an exactly already-merged range returns alreadyMerged=true. Values/formulas outside the top-left cell are reported in droppedCells/warnings (center optionally centers the merged area). Row/column indexes and A1 output use indexBase 1. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, center: { type: "boolean" } },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "et.unmerge_cells",
    description: "Unmerge a WPS Spreadsheet range and verify by native readback that no merged region remains in the range. Returns unmergedCells and remainingMergedCells. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, maxCells: { type: "number" } },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "et.read_merged_cells",
    description: "Read merged-cell regions of a WPS Spreadsheet range (used before merge to detect conflicts). Returns mergedCells with A1 address, row/column bounds/rowSpan/columnSpan (indexBase 1), complete/truncated flags, partial/partialCount/partialMergedCells for regions extending outside the scanned range, and a scan summary; scanning is bounded by maxCells.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, maxCells: { type: "number" } },
      additionalProperties: false,
    },
  },
  {
    name: "et.read_format_sample",
    description: "Read selected WPS Spreadsheet cell formats for specific addresses and fields without scanning a whole range. Each cells[] entry must carry address (e.g. [{\"address\":\"A1\"}]); fields are flat top-level format names (e.g. bold, fontSize, fillColor, numberFormat, horizontalAlignment) — nested names like font.bold are not read and should not be passed.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, cells: { type: "array", items: { type: ["string", "object"], additionalProperties: true } }, fields: tableFieldsSchema },
      additionalProperties: false,
    },
  },
  {
    name: "et.verify_range",
    description: "A partial or skipped formulaErrorScan has formulaErrorCountIsLowerBound=true; never claim all cells error-free; explicitly report examined/remaining/unreadable. Verify a WPS Spreadsheet range for common daily-use acceptance checks: formula error cells, plus optional expected value / expected formula comparison. If formulaErrorScan.complete is false, ok and checks.formulaErrors are false even with zero detected errors; split into smaller ranges for a complete audit.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, checks: { type: "object", additionalProperties: true }, expectedValuesJson: { type: "string", description: "Exact JSON-encoded expected 2D values matrix; mutually exclusive with expectedValues." }, expectedValues: { type: "array", items: { type: "array" }, description: "Expected Value2 matrix; mismatches are reported and make ok false." }, expectedFormulasJson: { type: "string", description: "Exact JSON-encoded expected 2D formulas matrix; mutually exclusive with expectedFormulas." }, expectedFormulas: { type: "array", items: { type: "array" }, description: "Expected formula matrix; blank cells mean do-not-touch and are skipped." } },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name: "et.clear_range",
    description: "Clear contents, formats, or all from a WPS Spreadsheet range. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, applyTo: { type: "string" } },
      required: ["address"],
      additionalProperties: false,
    },
  },
  {
    name:"et.insert_columns_verified",
    description:"Explicit whole-column insertion in a bounded ordinary WPS workbook (1–3 columns before uppercase A1 column, confirmInsert:true). Entire native worksheet inventory, values and local A1 formulas preflight and verified after native insert. Defined names, merged cells, charts/objects, tables, conditional formatting or validation, unsupported formula syntax and uncertain structure refuse before mutation. No delete, arbitrary shift or formula rewriting. Unknown never replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},column:{type:"string"},count:{type:"integer",minimum:1,maximum:3},confirmInsert:{type:"boolean",const:true}},required:["sheetName","column","confirmInsert"],additionalProperties:false},
  },
  {
    name: "et.insert_range",
    description: "Insert cells at a WPS Spreadsheet range and shift existing cells. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, shift: { type: "string" } },
      required: ["address", "shift"],
      additionalProperties: false,
    },
  },
  {
    name: "et.delete_range",
    description: "Delete cells at a WPS Spreadsheet range and shift remaining cells. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, address: { type: "string" }, shift: { type: "string" } },
      required: ["address", "shift"],
      additionalProperties: false,
    },
  },
  {
    name:"et.row_outline_verified",
    description:"Native exact worksheet row grouping/ungrouping for one visible contiguous group (1–100 rows). Explicit expected outline level; ungroup requires isolated complete group. Verify native level/visibility and adjacent rows, used-range values/formulas unchanged; never collapse, replay or guess mixed state.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},startRow:{type:"integer",minimum:1,maximum:1048576},endRow:{type:"integer",minimum:1,maximum:1048576},expectedLevel:{type:"integer",minimum:1,maximum:8},action:{type:"string",enum:["group","ungroup"]}},required:["sheetName","startRow","endRow","expectedLevel","action"],additionalProperties:false},
  },
  {
    name: "et.group_rows",
    description: "Group one or more contiguous WPS Spreadsheet row ranges into an outline, optionally collapsed after grouping. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" }, sheetName: { type: "string" }, startRow: { type: "number" }, endRow: { type: "number" }, collapsed: { type: "boolean" },
        ranges: { type: "array", items: { type: "object", properties: { startRow: { type: "number" }, endRow: { type: "number" } }, required: ["startRow", "endRow"], additionalProperties: false } },
      },
      additionalProperties: false,
    },
  },
  {
    name: "et.ungroup_rows",
    description: "Remove outline grouping from one or more contiguous WPS Spreadsheet row ranges and expand them. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" }, sheetName: { type: "string" }, startRow: { type: "number" }, endRow: { type: "number" },
        ranges: { type: "array", items: { type: "object", properties: { startRow: { type: "number" }, endRow: { type: "number" } }, required: ["startRow", "endRow"], additionalProperties: false } },
      },
      additionalProperties: false,
    },
  },
  {
    name: "et.read_row_outline",
    description: "Read WPS Spreadsheet row outline levels and collapsed state without reading cell values.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" }, sheetName: { type: "string" }, startRow: { type: "number" }, endRow: { type: "number" }, includeRows: { type: "boolean" },
        ranges: { type: "array", items: { type: "object", properties: { startRow: { type: "number" }, endRow: { type: "number" } }, required: ["startRow", "endRow"], additionalProperties: false } },
      },
      additionalProperties: false,
    },
  },
  {
    name: "et.find_cells",
    description: "Find cells in a WPS Spreadsheet used range by displayed text or value. Pass address to limit the search to one range instead of the whole used range.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, query: { type: "string" }, matchCase: { type: "boolean" }, matchEntireCell: { type: "boolean" }, maxResults: { type: "number" }, maxCellCount: { type: "number" }, address: { type: "string", description: "Limit the search to this range instead of the used range." } },
      required: ["query"],
      additionalProperties: false,
    },
  },
  {
    name: "et.write_blocks",
    description: "WPS generic fontName requires readable native Font.Name; unsupported returns PLAN_FONT_NAME_UNSUPPORTED before mutation. If font face is incidental, omit explicitly and disclose; do not imply font changed. Incremental formula cells must be in formulas/formulasJson/formulaTemplate, never values with treatLeadingEqualsAsFormula=true (zero-write rejection). Explicit literal text is distinct. One execution owner per document/range write: delegation is allowed, but disjoint scope only; parent accepts the complete verified receipt and never repeats writes or readback unless a specific failure or coverage gap exists. Use executionMode=incremental for one complete rectangular spreadsheet plan: explicit sheetName, A1 address, values, formulas or formulaTemplate (e.g. =A{row}*B{row}), independent/contained formulaRanges, exact 2D numberFormats or scalar format.numberFormat, and verified formatting. For a complete table prefer tablePlanJson, one JSON object string with sheetName,start,headers,rows,columns (one {format,formulaTemplate?} object per column; null placeholders for formula columns), optional title,titleFormat,headerFormat,extraBlocks; mutually exclusive with blocks. Null numberFormats preserve cells. Prefer rectangular blocks, not one call per cell. ISO dates: @ or no date format for literal text, yyyy-mm-dd for a native date. Overwrite authorization is block-specific. The host preflights every chunk, applies and verifies, and stops on failure; blocksOk=true, verification.ok=true and status=completed mean stop (no repeat readback). Legacy mode is separate for unsupported structural/format tools; do not downgrade or replay partial/unknown writes.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, sheetName: { type: "string" }, forceText: { type: "boolean", description: "字符串值默认已按文本格式写入（默认隐式开启），通常无需传。显式传 false 恢复旧的宿主类型推断行为；显式传 true 与 numberFormats 互斥（同传会报 INVALID_ARGUMENT）；不影响 formulas / formulaRanges。block 自身值优先于顶层；顶层值会下发给未自带值的 block。" }, treatLeadingEqualsAsFormula: { type: "boolean", description: "默认 false：以 = 开头的字符串值按字面文本写入；仅 legacy 支持显式 true 推断公式；incremental 使用 formulas/formulasJson/formulaTemplate，values 与 true 同传且含 = 开头值则零写拒绝。顶层值会下发给未自带该字段的 block（block 自身值优先）；formulas / formulaRanges 不受影响。" }, continueOnError: { type: "boolean" }, executionMode: { type: "string", enum: ["incremental", "legacy"] }, chunkCells: { type: "integer", minimum: 20, maximum: 1000 }, verifyAfterBatch: { type: "boolean" }, overwriteConfirmed: { type: "boolean", description: "Set true to allow every block in this batch to overwrite non-empty cells." }, tablePlanJson: { type: "string", description: "Compact table JSON: defaults to strict incremental mode when mode is omitted; no implicit overwrite; sheetName, start, headers, rows, columns; optional title, titleFormat, headerFormat, extraBlocks. Mutually exclusive with blocks." }, blocks: { type: "array", items: { type: "object", properties: { sheetName: { type: "string" }, forceText: { type: "boolean", description: "显式设置时覆盖顶层；默认继承顶层（缺省时字符串一律按文本格式写入），显式 false 恢复宿主推断；与 numberFormats 互斥。" }, address: { type: "string" }, values: matrixSchema, valuesJson: { type: "string", description: "Exact JSON-encoded 2D matrix; prefer this if DSH provider strips nested array items. Mutually exclusive with values." }, formulas: matrixSchema, formulasJson: { type: "string", description: "Exact JSON-encoded 2D matrix; prefer this if DSH provider strips nested array items. Mutually exclusive with formulas." }, formulaTemplate: { type: "string", description: "Incremental only: formula with explicit {row} and {col} placeholders; expands exactly over address. Alternative to formulas." }, formulaRanges: { type: "array", items: { type: "object", properties: { address: { type: "string" }, formulas: matrixSchema, formulasJson: { type: "string" }, formulaTemplate: { type: "string", description: "Incremental only: explicit {row}/{col} A1 template." } }, required: ["address"], anyOf: [{ required: ["formulas"] }, { required: ["formulasJson"] }, { required: ["formulaTemplate"] }], additionalProperties: false } }, numberFormats: matrixSchema, numberFormatsJson: { type: "string", description: "Exact JSON-encoded 2D matrix; prefer this if DSH provider strips nested array items. Mutually exclusive with numberFormats." }, treatLeadingEqualsAsFormula: { type: "boolean", description: "默认 false：本 block 以 = 开头的字符串按字面文本写入；仅 legacy 支持 true 推断公式，incremental 必须使用 formulas/formulasJson/formulaTemplate。" }, overwriteConfirmed: { type: "boolean", description: "Set true to allow this block to overwrite non-empty cells." }, format: { type: "object", properties: { fontSize: { type: ["number","string"] }, columnWidth: { type: ["number","string"] }, rowHeight: { type: ["number","string"] }, bold: { type: "boolean" }, wrapText: { type: "boolean" }, fillColor: { type: "string" }, fontColor: { type: "string" }, borderColor: { type: "string" }, numberFormat: { type: "string" }, fontName: { type: "string" }, horizontalAlignment: { type: "string" }, verticalAlignment: { type: "string" } }, additionalProperties: true } }, required: ["address"], additionalProperties: false } } },
      anyOf: [{required:["blocks"]},{required:["tablePlanJson"]}],
      additionalProperties: false,
    },
  },
  {
    name: "et.save_workbook",
    description: "Save the active WPS Spreadsheet workbook.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, checksum: { type: "boolean" }, readback: { type: "boolean" } },
      additionalProperties: false,
    },
  },
  {
    name: "et.create_chart",
    description: "Create or insert a chart in a WPS Spreadsheet worksheet as a floating object anchored to a cell. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string" },
        bindingId: { type: "string" },
        projectId: { type: "string" },
        threadId: { type: "string" },
        address: { type: "string" },
        chartType: { type: "string", enum: ["column", "bar", "line", "pie", "combo", "area", "scatter"] },
        dataRange: { type: "string" },
        categoryRange: { type: "string" },
        seriesRanges: { type: "array", items: { type: "string" } },
        title: { type: "string" },
        legendPosition: { type: "string", enum: ["top", "bottom", "left", "right", "none"] },
        width: { type: "number" },
        height: { type: "number" }
      },
      required: ["sessionId", "sheetName", "address", "chartType", "dataRange"],
      additionalProperties: false,
    },
  },
  {
    name:"et.insert_picture_verified",
    description:"Insert a supplied canonical PNG/JPEG as one native embedded image at one explicit worksheet A1 anchor. Exact name and dimensions (points), bounded 10000-cell target-sheet and 100-shape proof, verify actual image type/geometry, unchanged data/formulas and all other shape identities/geometries. No arbitrary path/URL, no replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},name:{type:"string"},address:{type:"string"},imageBase64:{type:"string"},width:{type:"number"},height:{type:"number"}},required:["sheetName","name","address","imageBase64","width","height"],additionalProperties:false},
  },
  {
    name:"et.format_picture_verified",
    description:"Resize only one exact existing native image on the specified worksheet; supply current expected width/height and target width/height in points. Preserve anchor, aspect-lock state, other shapes and target-sheet data/formulas, bounded 10000 cells and 100 shapes. No replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},name:{type:"string"},expectedWidth:{type:"number"},expectedHeight:{type:"number"},width:{type:"number"},height:{type:"number"}},required:["sheetName","name","expectedWidth","expectedHeight","width","height"],additionalProperties:false},
  },
  {
    name:"et.read_pictures_verified",
    description:"Read complete native image shape inventory (up to 100 total shapes), exact explicit worksheet, actual names and point geometry. No file or linked content reads.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"}},required:["sheetName"],additionalProperties:false},
  },
  {
    name: "et.insert_picture",
    description: "Insert a local or remote picture into a WPS Spreadsheet worksheet as a floating object anchored to a cell. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string" },
        bindingId: { type: "string" },
        projectId: { type: "string" },
        threadId: { type: "string" },
        address: { type: "string" },
        imagePath: { type: "string" },
        imageUrl: { type: "string" },
        width: { type: "number" },
        height: { type: "number" },
        lockAspectRatio: { type: "boolean" }
      },
      required: ["sessionId", "sheetName", "address"],
      additionalProperties: false,
    },
  },
  {
    name:"et.insert_shape_verified",
    description:"Insert one native nonlinked rectangle/oval anchored at a single exact A1 cell and named explicitly. Width/height in points, optional #RRGGBB solid fill/line native readback. Prove one new geometric shape, unchanged other shape geometries and complete bounded target-sheet data/formulas; no path, URL, text, deletion or replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},sheetName:{type:"string"},name:{type:"string"},address:{type:"string"},shapeType:{type:"string",enum:["rectangle","oval"]},width:{type:"number"},height:{type:"number"},fillColor:{type:"string"},lineColor:{type:"string"}},required:["sheetName","name","address","shapeType","width","height"],additionalProperties:false},
  },
  {
    name: "et.insert_shape",
    description: "Insert a floating shape such as a text box, rectangle, arrow, line, or oval into a WPS Spreadsheet worksheet. sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string" },
        bindingId: { type: "string" },
        projectId: { type: "string" },
        threadId: { type: "string" },
        address: { type: "string" },
        shapeType: { type: "string", enum: ["textBox", "rectangle", "arrow", "line", "oval"] },
        text: { type: "string" },
        width: { type: "number" },
        height: { type: "number" },
        fillColor: { type: "string" },
        lineColor: { type: "string" }
      },
      required: ["sessionId", "sheetName", "address", "shapeType"],
      additionalProperties: false,
    },
  },
  {
    name: "et.freeze_panes",
    description: "冻结或取消冻结 WPS 表格窗格。冻结是窗口级属性，只对当前活动表生效：传入非活动表的 sheetName 会返回 ET_FREEZE_REQUIRES_ACTIVE_SHEET（不会静默切表）。clear: true 取消冻结。rows 默认 1、columns 默认 0；rows 与 columns 同时为 0 会返回 INVALID_ARGUMENT。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string", description: "目标工作表名；冻结只对当前活动表生效。" },
        rows: { type: "number", description: "冻结的行数；默认 1。" },
        columns: { type: "number", description: "冻结的列数；默认 0。" },
        clear: { type: "boolean", description: "设为 true 取消冻结。" }
      },
      additionalProperties: false,
    },
  },
  {
    name: "et.set_tab_color",
    description: "设置或清除工作表标签颜色。clear: true、color 为空或 \"none\" 表示清除；否则 color 必须是 #RRGGBB。sheetName 必填，不会静默回退到当前活动表；缺失会返回 ET_SHEET_NAME_REQUIRED。",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        sheetName: { type: "string" },
        color: { type: "string", description: "标签颜色，#RRGGBB 格式；留空或 \"none\" 表示清除。" },
        clear: { type: "boolean", description: "设为 true 清除标签颜色。" }
      },
      required: ["sheetName"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.read_selection",
    description: "Read the current WPS Writer selection.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.read_document_identity",
    description: "Read current WPS Writer document identity.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wpp.read_document_text",
    description: "Read text from the active WPS Writer document, with optional start/end offsets and revision view mode.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, maxLength: { type: "number" }, viewMode: { type: "string" } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.select_range",
    description: "Select a character range or rangeId in the active WPS Writer document.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, rangeId: { type: "string" }, expectedText: { type: "string" }, failOnInexact: { type: "boolean" } },
      additionalProperties: false,
    },
  },
  {
    name:"wpp.navigate_verified",
    description:"Select exact native paragraph/table or exact read text range in authorized document; old text or full table values must match, actual native selection and unchanged document verified. Navigation only, never implicit content edit.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},kind:{type:"string",enum:["paragraph","table","range"]},paragraphIndex:{type:"integer",minimum:1},tableIndex:{type:"integer",minimum:1},expectedText:{type:"string"},expectedValues:matrixSchema,expectedValuesJson:{type:"string"},nativeStart:{type:"integer",minimum:0},nativeEnd:{type:"integer",minimum:1}},required:["kind"],additionalProperties:false},
  },
  {
    name: "wpp.select_paragraph",
    description: "Select a one-based paragraph in the active WPS Writer document.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" } }, required: ["index"], additionalProperties: false },
  },
  {
    name: "wpp.select_current_paragraph",
    description: "Select the paragraph containing the current WPS Writer cursor or selection.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wpp.get_selection_range",
    description: "Return current WPS Writer selection native and normalized range information.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },

  {
    name: "wpp.list_paragraphs",
    description: "List WPS Writer paragraphs with stable pagination, text previews, ranges, style metadata, and optional paragraph format summaries. For text-only listings pass lightweight=true and fields [\"index\",\"text\"] to use the proven snapshot if available. maxMs is a soft native-call budget, coverage.complete/remaining/unreadable distinguish complete or partial result. Continue only the missing range if required; never replay a verified write.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, startIndex: { type: "number" }, endIndex: { type: "number" }, rangeMode: { type: "string" }, maxCount: { type: "number" }, maxMs: { type: "number" }, lightweight: { type: "boolean" }, includeFormatSummary: { type: "boolean" }, fields: { type: "array", items: { type: "string" } } }, additionalProperties: false },
  },
  {
    name: "wpp.get_paragraph_range",
    description: "Return native and normalized range metadata for a one-based WPS Writer paragraph.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" } }, required: ["index"], additionalProperties: false },
  },
  {
    name: "wpp.find_block",
    description: "Find a paragraph/section/table block by anchor text and return whole-block range metadata.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, anchorText: { type: "string" }, options: { type: "object", properties: { blockType: { type: "string" }, includeFollowingParagraphs: { type: "number" }, stopAtNextAnchor: { type: "boolean" }, matchWholeParagraph: { type: "boolean" } }, additionalProperties: false } }, required: ["anchorText"], additionalProperties: false },
  },
  {
    name: "wpp.find_text",
    description: "Find text in a WPS Writer document using native WPS Find by default and return reusable rangeIds.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, query: { type: "string" }, matchCase: { type: "boolean" }, matchWholeWord: { type: "boolean" }, maxResults: { type: "number" }, viewMode: { type: "string" }, preferNormalized: { type: "boolean" } },
      required: ["query"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.replace_between_anchors",
    description: "Atomically replace the current visible text between two native WPS Writer text anchors.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, startAnchorText: { type: "string" }, endAnchorText: { type: "string" }, includeStart: { type: "boolean" }, includeEnd: { type: "boolean" }, occurrence: { type: ["string", "number"] }, index: { type: "number" }, endOccurrence: { type: ["string", "number"] }, endIndex: { type: "number" }, replacementText: { type: "string" }, verifyVisibleText: { type: "boolean" }, verifyMaxLength: { type: "number" }, matchCase: { type: "boolean" }, matchWholeWord: { type: "boolean" }, viewMode: { type: "string" }, maxResults: { type: "number" } },
      required: ["startAnchorText", "endAnchorText", "replacementText"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.replace_text",
    description: "Replace text in WPS Writer while preserving surrounding paragraph and table formatting where the host permits.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, findText: { type: "string" }, replaceText: { type: "string" }, occurrence: { type: ["string", "number"] }, index: { type: "number" }, matchCase: { type: "boolean" }, matchWholeWord: { type: "boolean" } },
      required: ["findText", "replaceText"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.replace_text_batch",
    description: "One execution owner per document/range write: delegation is allowed, but disjoint scope only; parent accepts the complete verified receipt and never repeats writes or readback unless a specific failure or coverage gap exists. Set executionMode=incremental for independent exact replacements (1–20 matches per item), full preflight and bounded independent checkpoints with immediate native verification; stops at first failure. Paused receipts list verified and remaining counts; only submit remaining items after reconciliation, never replay unknown writes. A completed verified receipt is terminal; do not reread or replay. Legacy mode separately: Replace multiple text targets in one WPS Writer batch. Every target is resolved before the first write (any failure means zero writes), targets are written in descending document order, and the visible document text is read back once at the end unless verifyAfterBatch=false.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        executionMode: { type: "string", enum: ["incremental", "legacy"] }, verifyAfterBatch: { type: "boolean" },
        items: {
          type: "array",
          items: {
            type: "object",
            properties: {
              opId: { type: "string" },
              findText: { type: "string" },
              replaceText: { type: "string" },
              occurrence: { type: ["string", "number"] },
              index: { type: "number" },
              matchCase: { type: "boolean" },
              matchWholeWord: { type: "boolean" },
              maxResults: { type: "number" },
              expectedCount: { type: "integer", minimum: 1, maximum: 20 },
            },
            required: ["findText", "replaceText"],
            additionalProperties: false,
          },
        },
      },
      required: ["items"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.read_format",
    description: "Read font and paragraph formatting from the current WPS Writer selection.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },

  {
    name: "wpp.replace_paragraph",
    description: "Replace one whole WPS Writer paragraph by one-based paragraph index without silently crossing into the next paragraph. Pass expectedText (the paragraph text you read earlier) to make the write refuse when the native paragraph no longer matches.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" }, text: { type: "string" }, expectedText: { type: "string" } }, required: ["index", "text"], additionalProperties: false },
  },
  {
    name: "wpp.replace_current_paragraph",
    description: "Replace the current WPS Writer paragraph containing the cursor or selection.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, text: { type: "string" } }, required: ["text"], additionalProperties: false },
  },
  {
    name: "wpp.replace_block",
    description: "Replace a whole paragraph/section block found by anchor text.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, anchorText: { type: "string" }, text: { type: "string" }, options: { type: "object", additionalProperties: true } }, required: ["anchorText", "text"], additionalProperties: false },
  },
  {
    name: "wpp.insert_after_paragraph",
    description: "Insert text after a one-based WPS Writer paragraph index.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" }, text: { type: "string" } }, required: ["index", "text"], additionalProperties: false },
  },
  {
    name: "wpp.insert_before_paragraph",
    description: "Insert text before a one-based WPS Writer paragraph index.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" }, text: { type: "string" } }, required: ["index", "text"], additionalProperties: false },
  },
  {
    name: "wpp.insert_table_after_paragraph",
    description: "Insert a table after a one-based WPS Writer paragraph index without relying on character offsets.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" }, rowCount: { type: "number" }, columnCount: { type: "number" }, values: matrixSchema, headerRowBold: { type: "boolean" }, alignment: { type: "string" }, border: { type: "boolean" } }, required: ["index", "rowCount", "columnCount"], additionalProperties: false },
  },
  {
    name: "wpp.insert_table_before_paragraph",
    description: "Insert a table before a one-based WPS Writer paragraph index without relying on character offsets.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" }, rowCount: { type: "number" }, columnCount: { type: "number" }, values: matrixSchema, headerRowBold: { type: "boolean" }, alignment: { type: "string" }, border: { type: "boolean" } }, required: ["index", "rowCount", "columnCount"], additionalProperties: false },
  },
  {
    name: "wpp.read_text_format",
    description: "Read text formatting from the current selection or optional normalized start/end range.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" } }, additionalProperties: false },
  },
  {
    name: "wpp.apply_text_format",
    description: "Apply font formatting to the current selection or optional normalized start/end range.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, format: textFormatSchema }, required: ["format"], additionalProperties: false },
  },
  {
    name: "wpp.read_paragraph_format",
    description: "Read paragraph formatting from the current selection, explicit range, or paragraph indexes. Multi-paragraph reads return perParagraphFormats and mixedFields. Pass fields to read only the needed properties (for example [\"alignment\",\"firstLineIndent\"] or [\"font.size\",\"font.bold\"]), and includeText/includeStyle/includeRange/includeFont=false to skip unneeded reads; each paragraph then avoids scanning the whole document.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, paragraphIndexes: { type: "array", items: { type: "number" } }, startParagraphIndex: { type: "number" }, endParagraphIndex: { type: "number" }, fields: { type: "array", items: { type: "string" } }, includeText: { type: "boolean" }, includeStyle: { type: "boolean" }, includeRange: { type: "boolean" }, includeFont: { type: "boolean" } }, additionalProperties: false },
  },
  {
    name:"wpp.insert_image_verified",
    description:"Insert only explicit supplied PNG/JPEG base64 image bytes (bounded) at native DocumentEnd. No arbitrary URL/path/selection. Optional materialPresentation nativePath (default), fileUri (explicit diagnostic alternate), or hostTemp (native WPS FileSystem creates and byte-verifies a private temporary image from server-validated bytes, retained on unknown). diagnosticOnly:true (hostTemp only) tests temporary bytes and cleanup without inserting or writing the document; never auto retry; native inline count, position, dimensions and body text/other images verified. Do not replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},location:{type:"string",enum:["DocumentEnd"]},imageBase64:{type:"string"},materialPresentation:{type:"string",enum:["nativePath","fileUri","hostTemp"]},diagnosticOnly:{type:"boolean",const:true},width:{type:"number",minimum:8,maximum:720},height:{type:"number",minimum:8,maximum:720},lockAspectRatio:{type:"boolean"}},required:["location","imageBase64"],additionalProperties:false},
  },
  {
    name:"wpp.read_images_verified",
    description:"Read bounded actual native inline picture inventory, including stable target proof fields; no file paths or network retrieval.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"}},additionalProperties:false},
  },
  {
    name:"wpp.format_image_verified",
    description:"Resize one exact native inline picture with expected identity/dimensions from complete verified read; no selection, no deletion, native dimension and unrelated document proof.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},expected:{type:"object",properties:{index:{type:"integer",minimum:1},width:{type:"number"},height:{type:"number"},start:{type:"integer",minimum:0},end:{type:"integer",minimum:1}},required:["index","width","height","start","end"],additionalProperties:false},width:{type:"number",minimum:8,maximum:720},height:{type:"number",minimum:8,maximum:720},lockAspectRatio:{type:"boolean"}},required:["expected"],additionalProperties:false},
  },
  {
    name: "wpp.insert_table_verified",
    description: "Insert a bounded rectangular native table at explicit DocumentEnd, exact cells and original document body/other tables verified. No selection, no replacement, no automatic retry. Values or valuesJson exact matrix.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},location:{type:"string",enum:["DocumentEnd"]},values:matrixSchema,valuesJson:{type:"string"}},required:["location"],anyOf:[{required:["values"]},{required:["valuesJson"]}],additionalProperties:false},
  },
  {
    name:"wpp.insert_table_at_anchor_verified",
    description:"Insert exact bounded rectangular table before or after an exact native 1-based plain body paragraphIndex. Full expectedText and matrix required; no existing tables or revisions, no selection. Verify actual table dimensions and values, native location and unchanged document prefix/suffix. No replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},paragraphIndex:{type:"integer",minimum:1},expectedText:{type:"string",minLength:1,maxLength:4000},position:{type:"string",enum:["before","after"]},values:matrixSchema,valuesJson:{type:"string"}},required:["paragraphIndex","expectedText","position"],anyOf:[{required:["values"]},{required:["valuesJson"]}],additionalProperties:false},
  },
  {
    name:"wpp.insert_table_axes_verified",
    description:"Insert 1–3 blank rows or columns at exact native tableIndex and insertIndex; complete expectedValues matrix required. WPS 1-based insertIndex before existing row/column only, append unsupported. No selection, deletion, content changes or merged/complex target. Verifies native cell matrix, outside body and other table locations; never replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1},expectedValues:matrixSchema,expectedValuesJson:{type:"string"},axis:{type:"string",enum:["row","column"]},insertIndex:{type:"integer",minimum:1},count:{type:"integer",minimum:1,maximum:3}},required:["tableIndex","axis","insertIndex","count"],anyOf:[{required:["expectedValues"]},{required:["expectedValuesJson"]}],additionalProperties:false},
  },
  {
    name:"wpp.replace_table_values_verified",
    description:"Exact native tableIndex and complete expectedValues/new values same rectangular shape (<=200 cells). Change only differing cells and verify original body outside target, all values, other tables. No merge, insert/delete rows, selection, or automatic retry; full per-run style coverage not claimed.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1},expectedValues:matrixSchema,expectedValuesJson:{type:"string"},values:matrixSchema,valuesJson:{type:"string"}},required:["tableIndex"],additionalProperties:false},
  },
  {
    name:"wpp.format_table_cells_verified",
    description:"Exact native table index and complete expected cell matrix, plus 1–100 explicit native row/column targets. Supports fontSize, bold, italic and paragraph alignment only. Native readable single-paragraph unmerged cells; preserve full body text/table structure, untargeted cell OOXML/layout and non-requested targeted font/alignment fields. No selection, content changes, merge or automatic replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1},expectedValues:matrixSchema,expectedValuesJson:{type:"string"},targets:{type:"array",minItems:1,maxItems:100,items:{type:"object",properties:{row:{type:"integer",minimum:1},column:{type:"integer",minimum:1}},required:["row","column"],additionalProperties:false}},format:{type:"object",properties:{fontSize:{type:"number",minimum:6,maximum:72},bold:{type:"boolean"},italic:{type:"boolean"},alignment:{type:"string",enum:["left","center","right","justify"]}},additionalProperties:false}},required:["tableIndex","targets","format"],anyOf:[{required:["expectedValues"]},{required:["expectedValuesJson"]}],additionalProperties:false},
  },
  {
    name:"wpp.inspect_table_widths_verified",
    description:"Read one exact native WPS table's physical row and cell widths, row alignment, SetWidth capability and independent OOXML grid/width/spans. No writing; XML does not include text or full document. A mixed or irregular grid is not a successful repair.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1,maximum:50}},required:["tableIndex"],additionalProperties:false},
  },
  {
    name:"wpp.set_table_alignment_verified",
    description:"Change only the exact native WPS Writer table row alignment (left/center/right), with explicit full current table values plus measured native old widths and row alignment baseline from inspect_table_widths_verified. Explicit alignmentMethod aggregate (default) or individualRows (each native Row.Alignment once, immediately verify all rows/widths, original text, inline images and other tables, stop on mismatch). Never automatically fall back. Prove native alignment readback, unchanged widths/text/values and nonalignment OOXML. No selection or automatic replay. To prepare left-only width repair, separately authorize alignment change and then re-inspect.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1,maximum:50},expectedValues:matrixSchema,expectedValuesJson:{type:"string"},expectedNativeWidths:{type:"array",items:{type:"array",items:{type:"number",minimum:0.01,maximum:1000}}},expectedRowAlignments:{type:"array",items:{type:"integer",enum:[0,1,2]}},alignment:{type:"string",enum:["left","center","right"]},alignmentMethod:{type:"string",enum:["aggregate","individualRows"]},confirmAlignmentChange:{type:"boolean",enum:[true]}},required:["tableIndex","expectedNativeWidths","expectedRowAlignments","alignment","confirmAlignmentChange"],anyOf:[{required:["expectedValues"]},{required:["expectedValuesJson"]}],additionalProperties:false},
  },
  {
    name:"wpp.repair_table_widths_verified",
    description:"Explicit width-only repair of same physically rectangular WPS table. First inspect native widths, exact full expectedValues matrix, explicit old native widths matrix, column widths in points, and confirmWidthRepair=true. Only left-aligned, fixed-autofit-off, point units, physical nonoverlapping cells and native Cell.SetWidth supported. No repeat of unknown; no text/styles/merges/deletion. Check actual native cell widths and independent OOXML table grid before success.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1,maximum:50},expectedValues:matrixSchema,expectedValuesJson:{type:"string"},expectedNativeWidths:{type:"array",items:{type:"array",items:{type:"number",minimum:0.01,maximum:1000}}},columnWidths:{type:"array",items:{type:"number",minimum:24,maximum:500},minItems:1,maxItems:15},confirmWidthRepair:{type:"boolean",enum:[true]}},required:["tableIndex","expectedNativeWidths","columnWidths","confirmWidthRepair"],anyOf:[{required:["expectedValues"]},{required:["expectedValuesJson"]}],additionalProperties:false},
  },
  {
    name: "wpp.format_table_verified",
    description: "Strict table-only formatting by native 1-based table index and full expected cell matrix. Supports headerBold/fontSize, cellAlignment or exact columnAlignments and headerAlignment, explicit columnWidths in points (fixed total), single border/color, headerFillColor, cellPadding, explicit rowHeights (points; atLeast recommended) and repeat headerRowCount. Advanced layout requires native properties and independent table OOXML proof; text/table contents verified. No selection, cell content edits, merge or delete.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1},expectedValues:matrixSchema,expectedValuesJson:{type:"string"},format:{type:"object",properties:{headerBold:{type:"boolean"},fontSize:{type:"number",minimum:6,maximum:72},cellAlignment:{type:"string",enum:["left","center","right","justify"]},columnWidths:{type:"array",items:{type:"number",minimum:24,maximum:500},minItems:1,maxItems:15},columnAlignments:{type:"array",items:{type:"string",enum:["left","center","right","justify"]},minItems:1,maxItems:15},headerAlignment:{type:"string",enum:["left","center","right","justify"]},border:{type:"object",properties:{color:{type:"string"},width:{type:"number",enum:[0.25,0.5,0.75,1,1.5]}},required:["color","width"],additionalProperties:false},headerFillColor:{type:"string"},rowHeights:{type:"array",minItems:1,maxItems:30,items:{type:"object",properties:{height:{type:"number",minimum:12,maximum:180},rule:{type:"string",enum:["atLeast","exactly"]}},required:["height","rule"],additionalProperties:false}},headerRowCount:{type:"integer",minimum:0,maximum:29},cellPadding:{type:"object",properties:{top:{type:"number",minimum:0,maximum:18},bottom:{type:"number",minimum:0,maximum:18},left:{type:"number",minimum:0,maximum:18},right:{type:"number",minimum:0,maximum:18}},required:["top","bottom","left","right"],additionalProperties:false}},additionalProperties:false}},required:["tableIndex","format"],anyOf:[{required:["expectedValues"]},{required:["expectedValuesJson"]}],additionalProperties:false},
  },
  {
    name:"wpp.format_text_ranges_verified",
    description:"Format only 1–25 exact nonoverlapping native Start/End text spans, each within one paragraph confirmed by expectedText, no structural control characters. Explicit native font size/bold/italic/single underline/ASCII or Far East font; all targets and same-paragraph complementary requested fields preflight and readback (mixed/unreadable refuses). Original document text/table bounds unchanged, no selection or replay. Other paragraphs/unrequested font fields not covered.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},targets:{type:"array",minItems:1,maxItems:25,items:{type:"object",properties:{nativeStart:{type:"integer",minimum:0},nativeEnd:{type:"integer",minimum:1},expectedText:{type:"string",minLength:1,maxLength:4000}},required:["nativeStart","nativeEnd","expectedText"],additionalProperties:false}},format:{type:"object",properties:{fontSize:{type:"number",minimum:6,maximum:72},bold:{type:"boolean"},italic:{type:"boolean"},underline:{type:"boolean"},fontNameAscii:{type:"string",minLength:1,maxLength:100},fontNameFarEast:{type:"string",minLength:1,maxLength:100}},additionalProperties:false,minProperties:1}},required:["targets","format"],additionalProperties:false},
  },
  {
    name:"wpp.format_digit_font_verified",
    description:"Format ASCII digit runs only in exact authorized WPS Writer main body including all table cells, to Times New Roman via native Font.NameAscii. Complete expectedDocumentText from read_document_text required, strict native exact range/text and uniform readable relevant fonts, before/after all non-digit runs and whole body/table structure. No Selection, arbitrary ranges, replacement, headers/footers or auto retry.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},scope:{type:"string",enum:["bodyIncludingTables"]},expectedDocumentText:{type:"string",maxLength:12000},fontName:{type:"string",enum:["Times New Roman"]}},required:["scope","expectedDocumentText"],additionalProperties:false},
  },
  {
    name:"wpp.apply_style_verified",
    description:"Apply one exact existing localized native paragraph style to one one-based non-table body paragraph, with exact expectedText. Reject tracked revisions and unavailable native style inventory. Verify native target style, other paragraph styles and unchanged body/table contents; does not create or modify a global style definition.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},index:{type:"integer",minimum:1,maximum:2000},expectedText:{type:"string",minLength:1,maxLength:8000},styleName:{type:"string",minLength:1,maxLength:128}},required:["index","expectedText","styleName"],additionalProperties:false},
  },
  {
    name:"wpp.insert_paragraphs_at_anchor_verified",
    description:"Insert 1–50 independent nonempty paragraphs (or exactly one blank paragraph via ['']) before/after an exact one-based native body paragraph index and full expectedText; requires plain body, no tables/revisions, no selection. Complete before/after paragraph sequence proof. No retry on possibly applied.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},index:{type:"integer",minimum:1,maximum:2000},expectedText:{type:"string",minLength:1,maxLength:8000},position:{type:"string",enum:["before","after"]},paragraphs:{type:"array",items:{type:"string"},minItems:1,maxItems:50},paragraphsJson:{type:"string",maxLength:48000}},required:["index","expectedText","position"],anyOf:[{required:["paragraphs"]},{required:["paragraphsJson"]}],additionalProperties:false},
  },
  {
    name: "wpp.format_paragraphs_verified",
    description: "Strict verified formatting only on named one-based WPS Writer body paragraphs. Each target requires exact full expectedText. No selection or text changes. Preflight every target and real native readback of font size/bold/alignment/paragraph spacing, plus original document text and table bounds unchanged. Stop after complete verified receipt.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},targets:{type:"array",items:{type:"object",properties:{index:{type:"integer",minimum:1},expectedText:{type:"string"}},required:["index","expectedText"],additionalProperties:false},minItems:1,maxItems:50},format:{type:"object",properties:{fontSize:{type:"number",minimum:6,maximum:72},bold:{type:"boolean"},alignment:{type:"string",enum:["left","center","right","justify"]},spaceBefore:{type:"number",minimum:0,maximum:120},spaceAfter:{type:"number",minimum:0,maximum:120},firstLineIndent:{type:"number",minimum:0,maximum:120},firstLineIndentChars:{type:"number",minimum:0,maximum:4},italic:{type:"boolean"},leftIndent:{type:"number",minimum:0,maximum:120},rightIndent:{type:"number",minimum:0,maximum:120},keepWithNext:{type:"boolean"},pageBreakBefore:{type:"boolean",description:"Native paragraph visual page-break-before setting; not an inserted break character."}},additionalProperties:false}},required:["targets","format"],additionalProperties:false},
  },
  {
    name: "wpp.apply_paragraph_format_by_indexes",
    description: "Apply paragraph formatting to one or more one-based WPS Writer paragraph indexes without relying on the current selection. Pass expectedTexts (index -> text you read earlier) to make the batch refuse with zero writes when a native paragraph no longer matches.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, paragraphIndexes: { type: "array", items: { type: "number" } }, startParagraphIndex: { type: "number" }, endParagraphIndex: { type: "number" }, format: paragraphFormatSchema, font: fontFormatSchema, dryRun: { type: "boolean" }, fastPath: { type: "boolean" }, preview: { type: "boolean" }, summaryOnly: { type: "boolean" }, includeText: { type: "boolean" }, includeRanges: { type: "boolean" }, expectedTexts: { type: "object", additionalProperties: { type: "string" } } }, additionalProperties: false },
  },
  {
    name: "wpp.copy_paragraph_format",
    description: "Copy paragraph formatting from one source paragraph to target paragraph indexes or a paragraph range without changing document text.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, sourceParagraphIndex: { type: "number" }, targetParagraphIndexes: { type: "array", items: { type: "number" } }, startParagraphIndex: { type: "number" }, endParagraphIndex: { type: "number" }, includeFont: { type: "boolean" }, fields: { type: "array", items: { type: "string" } }, dryRun: { type: "boolean" }, preview: { type: "boolean" }, summaryOnly: { type: "boolean" }, includeText: { type: "boolean" }, includeRanges: { type: "boolean" } }, required: ["sourceParagraphIndex"], additionalProperties: false },
  },
  {
    name: "wpp.copy_selected_paragraph_format_to_indexes",
    description: "Copy paragraph formatting from the current selected paragraph to target paragraph indexes or a paragraph range without changing document text.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, targetParagraphIndexes: { type: "array", items: { type: "number" } }, startParagraphIndex: { type: "number" }, endParagraphIndex: { type: "number" }, includeFont: { type: "boolean" }, fields: { type: "array", items: { type: "string" } }, dryRun: { type: "boolean" }, preview: { type: "boolean" }, summaryOnly: { type: "boolean" }, includeText: { type: "boolean" }, includeRanges: { type: "boolean" } }, additionalProperties: false },
  },
  {
    name: "wpp.compare_paragraph_format",
    description: "Compare paragraph formatting between a source paragraph and target paragraphs, returning per-target differing fields.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, sourceParagraphIndex: { type: "number" }, targetParagraphIndexes: { type: "array", items: { type: "number" } }, startParagraphIndex: { type: "number" }, endParagraphIndex: { type: "number" }, includeFont: { type: "boolean" }, fields: { type: "array", items: { type: "string" } }, summaryOnly: { type: "boolean" }, includeText: { type: "boolean" }, includeRanges: { type: "boolean" } }, required: ["sourceParagraphIndex"], additionalProperties: false },
  },

  {
    name: "wpp.list_tables",
    description: "List WPS Writer tables with 0-based table indexes; use includeValues:false for fast metadata-only inventory. Use startTableIndex/maxTables to page.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, includeValues: { type: "boolean" }, startTableIndex: { type: "integer", minimum: 0 }, maxTables: { type: "number" }, maxRows: { type: "number" }, maxColumns: { type: "number" } }, additionalProperties: false },
  },
  {
    name: "wpp.apply_table_settings",
    description: "Apply the shared default batch table settings to selected WPS Writer tables and verify the changed table formats by reading them back.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        target: { type: "string", enum: ["All", "Selection", "tableIndexes", "ExceptSelection"] },
        tableIndexes: { type: "array", items: { type: "number" } },
        selectedTableIndex: { type: "number" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.select_table",
    description: "Select and reveal a WPS Writer table by 0-based tableIndex for table sync navigation.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.replace_table_values",
    description: "Replace WPS Writer table cell values while preserving existing table formatting where possible.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, values: matrixSchema, allowStructuralChanges: { type: "boolean" }, headerRowCount: { type: "number" }, syncHeader: { type: "boolean" } }, required: ["tableIndex", "values"], additionalProperties: false },
  },
  {
    name: "wpp.ensure_table_sync_anchor",
    description: "Return a stable sync anchor descriptor for a WPS Writer table. WPS currently uses table-index fallback anchors.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, anchorTag: { type: "string" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.resolve_table_sync_anchor",
    description: "Resolve a WPS Writer table sync anchor and optionally include table values.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, anchorTag: { type: "string" }, includeValues: { type: "boolean" } }, additionalProperties: false },
  },
  {
    name: "wpp.read_table",
    description: "Read a WPS Writer table by one-based index; use startRow/startColumn (one-based) and maxRows/maxColumns to page large tables.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, startRow: { type: "integer", minimum: 1 }, startColumn: { type: "integer", minimum: 1 }, maxRows: { type: "integer", minimum: 1 }, maxColumns: { type: "integer", minimum: 1 } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.capture_table_format",
    description: "Capture the structured formatting of a selected or indexed WPS Writer table for reuse as a template. New template APIs use 0-based tableIndex.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        target: { type: "string", enum: ["Selection", "First", "tableIndex"] },
        tableIndex: { type: "number" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.save_table_format_template",
    description: "Capture a WPS Writer table format and save it as a reusable named template.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        target: { type: "string", enum: ["Selection", "First", "tableIndex"] },
        tableIndex: { type: "number" },
        name: { type: "string" },
        templateId: { type: "string" },
      },
      required: ["name"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.list_table_format_templates",
    description: "List saved WPS Writer table format templates.",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
  },
  {
    name: "wpp.apply_table_format_template",
    description: "Apply a saved WPS Writer table format template to one or more document tables and verify the result by reading them back. Target indexes are 0-based.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        templateId: { type: "string" },
        target: { type: "string", enum: ["All", "Selection", "tableIndexes", "ExceptSelection"] },
        tableIndexes: { type: "array", items: { type: "number" } },
      },
      required: ["templateId"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.delete_table_format_template",
    description: "Delete a saved WPS Writer table format template.",
    inputSchema: {
      type: "object",
      properties: { templateId: { type: "string" } },
      required: ["templateId"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.read_table_cell",
    description: "Read one WPS Writer table cell by one-based table, row, and column, including merge and format metadata.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, row: { type: "number" }, column: { type: "number" }, col: { type: "number" } },
      required: ["tableIndex", "row"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.write_table_cell",
    description: "Write text to one WPS Writer table cell while preserving cell style by default.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, row: { type: "number" }, column: { type: "number" }, col: { type: "number" }, text: { type: "string" }, preserveStyle: { type: "boolean" } },
      required: ["tableIndex", "row", "text"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.insert_table_rows",
    description: "Insert rows into a WPS Writer table before or after a one-based row index.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, rowIndex: { type: "number" }, count: { type: "number" }, position: { type: "string" } },
      required: ["rowIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.delete_table_rows",
    description: "Delete rows from a WPS Writer table.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, rowIndex: { type: "number" }, count: { type: "number" } },
      required: ["rowIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.insert_table_columns",
    description: "Insert columns into a WPS Writer table before or after a one-based column index.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, columnIndex: { type: "number" }, count: { type: "number" }, position: { type: "string" } },
      required: ["columnIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.delete_table_columns",
    description: "Delete columns from a WPS Writer table.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, columnIndex: { type: "number" }, count: { type: "number" } },
      required: ["columnIndex"],
      additionalProperties: false,
    },
  },
  {
    name:"wpp.merge_table_cells_verified",
    description:"One exact horizontal row span of 2–5 columns in a simple WPS Writer table, 1-based native indices, complete expected logical cell matrix with all non-anchor cells empty. Requires independent exact native/OOXML geometry, unchanged other cells/layout/body, no vertical/other merges, no complex content, no retry.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1},row:{type:"integer",minimum:1},startColumn:{type:"integer",minimum:1},endColumn:{type:"integer",minimum:1},expectedValues:matrixSchema,expectedValuesJson:{type:"string"}},required:["tableIndex","row","startColumn","endColumn"],anyOf:[{required:["expectedValues"]},{required:["expectedValuesJson"]}],additionalProperties:false},
  },
  {
    name:"wpp.unmerge_table_cells_verified",
    description:"One exact horizontal row span of 2–5 columns in a simple WPS Writer table, 1-based native indices, complete expected logical cell matrix with all non-anchor cells empty. Requires independent exact native/OOXML geometry, unchanged other cells/layout/body, no vertical/other merges, no complex content, no retry.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},tableIndex:{type:"integer",minimum:1},row:{type:"integer",minimum:1},startColumn:{type:"integer",minimum:1},endColumn:{type:"integer",minimum:1},expectedValues:matrixSchema,expectedValuesJson:{type:"string"}},required:["tableIndex","row","startColumn","endColumn"],anyOf:[{required:["expectedValues"]},{required:["expectedValuesJson"]}],additionalProperties:false},
  },
  {
    name: "wpp.merge_table_cells",
    description: "Merge a rectangular cell range in a WPS Writer table (row/column indexes are 1-based; tableIndex follows the legacy tableIndex convention of this merge family). Preflights overlap (MERGE_OVERLAP) and verifies the merged region and preserved non-empty cell text through WordOpenXML when available; returns verified/complete/readMethod/warnings.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, startRow: { type: "number" }, startColumn: { type: "number" }, endRow: { type: "number" }, endColumn: { type: "number" } },
      required: ["startRow", "startColumn", "endRow", "endColumn"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.format_table",
    description: "Format a WPS Writer table, including borders, alignment, header row, and autofit.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, border: { type: "boolean" }, alignment: { type: "string" }, headerRowBold: { type: "boolean" }, autofit: { type: "boolean" }, fitToWindow: { type: "boolean" }, fitToPageWidth: { type: "boolean" }, preferredWidthPercent: { type: "number" }, rowHeightRule: { type: ["string", "boolean"] }, textDirection: { type: "string" }, horizontalText: { type: "boolean" }, fontName: { type: "string" }, fontSize: { type: "number" }, cellPadding: { type: "object", additionalProperties: true } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.format_table_range",
    description: "Apply formatting to a rectangular range of WPS Writer table cells without changing text or structure. format accepts nested groups (font, paragraph, shading, borders, padding, verticalAlignment, width, height) and the flat aliases of wpp.apply_cell_format (fontName, fontSize, bold, italic, fontColor, alignment, horizontalAlignment, shadingColor, border, ...); unknown keys are listed in unknownFields/unsupportedFields instead of being silently dropped.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, startRow: { type: "number" }, endRow: { type: "number" }, startCol: { type: "number" }, endCol: { type: "number" }, startColumn: { type: "number" }, endColumn: { type: "number" }, format: tableFormatSchema, dryRun: { type: "boolean" }, fastPath: { type: "boolean" }, includeResults: { type: "boolean" }, continueOnError: { type: "boolean" } }, required: ["tableIndex", "format"], additionalProperties: false },
  },
  {
    name: "wpp.format_table_rows",
    description: "Apply formatting to selected rows of a WPS Writer table, optionally limited to a column span. format accepts nested groups and the flat aliases of wpp.apply_cell_format (bold, fontColor, horizontalAlignment, shadingColor, ...); unknown keys come back in unknownFields/unsupportedFields.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, rows: { type: "array", items: { type: "number" } }, row: { type: "number" }, startCol: { type: "number" }, endCol: { type: "number" }, startColumn: { type: "number" }, endColumn: { type: "number" }, format: tableFormatSchema, dryRun: { type: "boolean" }, fastPath: { type: "boolean" }, includeResults: { type: "boolean" }, continueOnError: { type: "boolean" } }, required: ["tableIndex", "format"], additionalProperties: false },
  },
  {
    name: "wpp.format_table_columns",
    description: "Apply formatting to selected columns of a WPS Writer table, optionally limited to a row span. format accepts nested groups and the flat aliases of wpp.apply_cell_format (bold, fontColor, horizontalAlignment, shadingColor, ...); unknown keys come back in unknownFields/unsupportedFields.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, columns: { type: "array", items: { type: "number" } }, column: { type: "number" }, col: { type: "number" }, startRow: { type: "number" }, endRow: { type: "number" }, format: tableFormatSchema, dryRun: { type: "boolean" }, fastPath: { type: "boolean" }, includeResults: { type: "boolean" }, continueOnError: { type: "boolean" } }, required: ["tableIndex", "format"], additionalProperties: false },
  },
  {
    name: "wpp.read_table_format_sample",
    description: "Read only selected WPS Writer table cell style fields for fast format acceptance checks. fields takes dotted paths (font.size, paragraph.alignment, shading.backgroundColor, borders.top.lineStyle, padding.top, verticalAlignment) or group names (font, paragraph, shading, borders, padding, cell); the result carries resolvedFields and unknownFields, and a fields list that names nothing readable is rejected.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, cells: { type: "array", items: tableCellAddressSchema }, fields: tableFieldsSchema }, required: ["tableIndex", "cells"], additionalProperties: false },
  },
  {
    name: "wpp.read_table_format_range",
    description: "Read selected style fields from a rectangular WPS Writer table range without scanning heavy table metadata. fields takes dotted paths or group names (font, paragraph, shading, borders, padding, cell); the result carries resolvedFields and unknownFields, and a fields list that names nothing readable is rejected.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, startRow: { type: "number" }, endRow: { type: "number" }, startCol: { type: "number" }, endCol: { type: "number" }, startColumn: { type: "number" }, endColumn: { type: "number" }, fields: tableFieldsSchema }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.read_table_structure",
    description: "Read lightweight WPS Writer table structure, with optional merged cells, row heights, and column widths.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, includeMergedCells: { type: "boolean" }, includeRowHeights: { type: "boolean" }, includeColumnWidths: { type: "boolean" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.read_table_cell_styles",
    description: "Read selected WPS Writer table cell styles by explicit cells or by range; lightweight wrapper around sample/range readers.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, cells: { type: "array", items: tableCellAddressSchema }, startRow: { type: "number" }, endRow: { type: "number" }, startCol: { type: "number" }, endCol: { type: "number" }, fields: tableFieldsSchema }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.read_table_format",
    description: "Read complete WPS Writer table formatting, including table, cell, row height, column width, borders, padding, and merged-cell metadata.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, summaryOnly: { type: "boolean" }, cells: { type: "array", items: tableCellAddressSchema }, fields: tableFieldsSchema, startRow: { type: "number" }, endRow: { type: "number" }, startCol: { type: "number" }, endCol: { type: "number" }, startColumn: { type: "number" }, endColumn: { type: "number" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.apply_table_format",
    description: "Apply a structured table format object to a WPS Writer table without changing cell text. cells[].format accepts the same nested groups and flat aliases (bold, fontColor, horizontalAlignment, shadingColor, ...) as wpp.apply_cell_format; unknown keys are reported in unknownFields/unsupportedFields.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, format: tableFormatSchema }, required: ["tableIndex", "format"], additionalProperties: false },
  },
  {
    name: "wpp.copy_table_style",
    description: "Copy safe table style from one WPS Writer table to another. Default scope copies border/font/headerShading/alignment but not column widths, row heights, merged cells, or text direction. Scope also supports table_only, cell_style, row_height, col_width, merged_cells, style_safe, or all.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, sourceTableIndex: { type: "number" }, targetTableIndex: { type: "number" }, scope: { type: ["string", "array"], items: { type: "string" } } }, required: ["sourceTableIndex", "targetTableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.duplicate_table_appearance",
    description: "Make a target WPS Writer table look like a source table while keeping target content by default.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, sourceTableIndex: { type: "number" }, targetTableIndex: { type: "number" }, keepContent: { type: "boolean" } }, required: ["sourceTableIndex", "targetTableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.insert_table_with_layout",
    description: "Insert a real WPS Writer table and immediately normalize page-width layout, horizontal text, auto row height, borders, font, header, padding, and optional column widths.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, rowCount: { type: "number" }, columnCount: { type: "number" }, values: matrixSchema, headerRowBold: { type: "boolean" }, border: { type: "boolean" }, fitToPageWidth: { type: "boolean" }, preferredWidthPercent: { type: "number" }, firstColumnWidth: { type: "number" }, equalDataColumnWidths: { type: "number" }, columnWidths: { type: "array", items: { type: "object", additionalProperties: true } }, columns: { type: "array", items: { type: "object", additionalProperties: true } }, fontName: { type: "string" }, fontSize: { type: "number" }, horizontalText: { type: "boolean" }, rowHeightRule: { type: "string" }, cellPadding: { type: "object", additionalProperties: true }, alignment: { type: "string" }, disableAutoFitForWidths: { type: "boolean" }, widthTolerance: { type: "number" } }, required: ["rowCount", "columnCount"], additionalProperties: false },
  },
  {
    name: "wpp.reset_table_layout",
    description: "Reset a WPS Writer table layout after unsafe style copying: fit to page width, horizontal text, automatic row height, and optional cell padding.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, fitToPageWidth: { type: "boolean" }, preferredWidthPercent: { type: "number" }, horizontalText: { type: "boolean" }, rowHeightRule: { type: ["string", "boolean"] }, cellPadding: { type: "object", additionalProperties: true } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.read_cell_format",
    description: "Read formatting from one WPS Writer table cell.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, row: { type: "number" }, col: { type: "number" }, column: { type: "number" } }, required: ["tableIndex", "row"], additionalProperties: false },
  },
  {
    name: "wpp.apply_cell_format",
    description: "Apply formatting to one WPS Writer table cell without changing its text. Accepts nested groups (font, paragraph, shading, borders, padding, verticalAlignment, width, height) and the flat keys of wpp.apply_text_format / wpp.set_paragraph (fontName, fontSize, bold, italic, fontColor, alignment, leftIndent, shadingColor, paddingTop, border, borderStyle, borderWidth, borderColor ...); an explicit nested group wins over its flat alias. Keys that are not recognized come back in unknownFields and unsupportedFields instead of being dropped silently.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, row: { type: "number" }, col: { type: "number" }, column: { type: "number" }, format: tableFormatSchema }, required: ["tableIndex", "row", "format"], additionalProperties: false },
  },
  {
    name: "wpp.read_row_heights",
    description: "Read WPS Writer table row heights.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.set_row_heights",
    description: "Set WPS Writer table row heights.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, rowHeights: { type: "array", items: { type: "object", additionalProperties: true } }, rows: { type: "array", items: { type: "object", additionalProperties: true } } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.read_column_widths",
    description: "Read WPS Writer table column widths.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.set_column_widths",
    description: "Set WPS Writer table column widths and read back actual widths; returns warnings if WPS AutoFit or host behavior overrides requested widths.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, columnWidths: { type: "array", items: { type: "object", additionalProperties: true } }, columns: { type: "array", items: { type: "object", additionalProperties: true } }, disableAutoFit: { type: "boolean" }, tolerance: { type: "number" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.read_merged_cells",
    description: "Read merged-cell regions from a WPS Writer table (1-based row/column output, indexBase 1). Uses WordOpenXML when available (verified=true, complete=true); otherwise falls back to cell probing with verified=false and complete=false. Returns mergedCells, count and partial=false metadata.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" } }, required: ["tableIndex"], additionalProperties: false },
  },
  {
    name: "wpp.apply_merged_cells",
    description: "Apply multiple merged-cell regions to a WPS Writer table. Each region is verified individually and returned in results[] with ok/verified/error; one failure does not abort the others. Top-level verified is false unless every item was confirmed by native readback.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, tableIndex: { type: "number" }, mergedCells: { type: "array", items: { type: "object", additionalProperties: true } } }, required: ["tableIndex", "mergedCells"], additionalProperties: false },
  },
  {
    name: "wpp.unmerge_table_cells",
    description: "Unmerge WPS Writer table cells. Specify mergedCells (array of {startRow,startColumn,endRow,endColumn}, 1-based), a start/end rectangle, or all=true. Splits only fully matching merged regions; a rectangle cutting an existing merged region returns UNMERGE_PARTIAL_REGION. Returns per-item results and verifies with WordOpenXML.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" }, tableIndex: { type: "number" },
        startRow: { type: "number" }, startColumn: { type: "number" }, endRow: { type: "number" }, endColumn: { type: "number" },
        mergedCells: { type: "array", items: { type: "object", additionalProperties: true } },
        all: { type: "boolean" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.insert_image",
    description: "Insert an image into WPS Writer from a local path or URL, with optional width/height.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, path: { type: "string" }, url: { type: "string" }, width: { type: "number" }, height: { type: "number" }, lockAspectRatio: { type: "boolean" } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.read_images",
    description: "Read inline image metadata from the active WPS Writer document.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wpp.format_image",
    description: "Format an inline image by one-based index, including width, height, and lockAspectRatio.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, imageIndex: { type: "number" }, width: { type: "number" }, height: { type: "number" }, lockAspectRatio: { type: "boolean" } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.delete_image",
    description: "Delete an inline image by one-based index.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, imageIndex: { type: "number" } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.add_comment",
    description: "Add a real WPS Writer comment to the current selection or a specified character range.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, text: { type: "string" }, author: { type: "string" }, verify: { type: "boolean" }, allowInexact: { type: "boolean" } },
      required: ["text"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.add_comment_by_text",
    description: "Find one exact text occurrence and add a real WPS Writer comment atomically, with range verification.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, query: { type: "string" }, occurrence: { type: ["string", "number"] }, index: { type: "number" }, text: { type: "string" }, author: { type: "string" }, exact: { type: "boolean" }, matchCase: { type: "boolean" }, matchWholeWord: { type: "boolean" }, maxResults: { type: "number" }, verify: { type: "boolean" }, allowInexact: { type: "boolean" } },
      required: ["query", "text"],
      additionalProperties: false,
    },
  },
  {
    name:"wpp.add_comments_verified",
    description:"Add 1–20 plain-text comments at exact native ranges and expected anchor text. Complete native inventory before/after, verify actual anchor/content and original body/other comments. No arbitrary selection, overlapping ranges or duplicate/replay.",
    inputSchema:{type:"object",properties:{sessionId:{type:"string"},items:{type:"array",minItems:1,maxItems:20,items:{type:"object",properties:{nativeStart:{type:"integer",minimum:0},nativeEnd:{type:"integer",minimum:1},expectedText:{type:"string",maxLength:1000},text:{type:"string",maxLength:1000}},required:["nativeStart","nativeEnd","expectedText","text"],additionalProperties:false}}},required:["items"],additionalProperties:false},
  },
  {
    name: "wpp.add_comments_batch",
    description: "Add multiple real WPS Writer comments by text anchors, normally from document end to start to avoid anchor drift.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, mode: { type: "string" }, verify: { type: "boolean" }, continueOnError: { type: "boolean" }, items: { type: "array", items: { type: "object", properties: { query: { type: "string" }, occurrence: { type: ["string", "number"] }, index: { type: "number" }, text: { type: "string" }, author: { type: "string" }, matchCase: { type: "boolean" }, matchWholeWord: { type: "boolean" }, maxResults: { type: "number" } }, required: ["query", "text"], additionalProperties: false } } },
      required: ["items"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.read_comments",
    description: "Read comments from the active WPS Writer document.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, summaryOnly: { type: "boolean" }, sinceCommentId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wpp.delete_comment",
    description: "Delete a WPS Writer comment by one-based index. commentId is supported only when returned by this connector in the current document session.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, index: { type: "number" }, commentId: { type: "string" } },
      additionalProperties: false,
    },
  },

  {
    name: "wpp.set_track_changes",
    description: "Enable or disable WPS Writer track changes when supported by the host.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, enabled: { type: "boolean" } }, required: ["enabled"], additionalProperties: false },
  },
  {
    name: "wpp.read_revisions",
    description: "Read WPS Writer revisions / tracked changes when supported by the host.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wpp.accept_revision",
    description: "Accept one WPS Writer revision by one-based index.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" } }, required: ["index"], additionalProperties: false },
  },
  {
    name: "wpp.reject_revision",
    description: "Reject one WPS Writer revision by one-based index.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, index: { type: "number" } }, required: ["index"], additionalProperties: false },
  },
  {
    name: "wpp.accept_all_revisions",
    description: "Accept all WPS Writer revisions when supported by the host.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },
  {
    name: "wpp.reject_all_revisions",
    description: "Reject all WPS Writer revisions when supported by the host.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },

  {
    name: "wpp.list_styles",
    description: "List WPS Writer styles visible to the active document. Enumerating styles is slow on WPS Mac (one cross-process call per style), so the result is capped by maxItems and budgetMs; raise them to see more.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        maxItems: { type: "number", description: "最多返回多少个样式，默认 200，上限 5000。" },
        budgetMs: { type: "number", description: "最多花多少毫秒，默认 8000，上限 45000（超过会被外层超时掐断，已取到的结果也会丢掉）。" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.apply_style",
    description: "Apply a named WPS Writer style to the current selection or optional normalized start/end range.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, styleName: { type: "string" } }, required: ["styleName"], additionalProperties: false },
  },
  {
    name: "wpp.insert_page_break",
    description: "Insert a page break at the current selection or optional normalized start offset.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, start: { type: "number" } }, additionalProperties: false },
  },
  {
    name: "wpp.insert_paragraph_break",
    description: "Insert a paragraph break at the current selection or optional normalized start offset.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, start: { type: "number" } }, additionalProperties: false },
  },
  {
    name: "wpp.delete_extra_blank_paragraphs",
    description: "Delete repeated blank paragraphs while preserving normal paragraph formatting.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" } }, additionalProperties: false },
  },

  {
    name: "wpp.save_document",
    description: "Save the active WPS Writer document.",
    inputSchema: { type: "object", properties: { sessionId: { type: "string" }, readbackVisibleText: { type: "boolean" }, checksum: { type: "boolean" }, maxLength: { type: "number" } }, additionalProperties: false },
  },

  {
    name: "wpp.insert_news_article",
    description: "Insert a formatted news article into WPS Writer.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        title: { type: "string" },
        subtitle: { type: "string" },
        body: { type: "string" },
        sourceNote: { type: "string" },
      },
      required: ["title", "body"],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.insert_text",
    description: "One execution owner per document/range write: delegation is allowed, but disjoint scope only; parent accepts the complete verified receipt and never repeats writes or readback unless a specific failure or coverage gap exists. Incremental DocumentEnd/DocumentStart with paragraphsJson (JSON array of separate paragraph strings) inserts at the verified native absolute boundary; checks original paragraph sequence and exact native paragraph count, not just characters. Explicit paragraph format is only for plain untracked body with document scope; text-only insertion retains current selection behavior, nonempty replacement needs exact expectedSelection. Never replay unknown writes.",
    inputSchema: {
      type: "object",
      properties: {
        sessionId: { type: "string" },
        text: { type: "string" }, paragraphsJson: { type: "string", description: "Canonical JSON string array of separate paragraphs, mutually exclusive with text or paragraphs." }, paragraphs: { type: "array", items: {type:"string"} }, insertLocation: {type:"string",enum:["DocumentEnd","DocumentStart"]}, executionMode: { type: "string", enum: ["incremental", "legacy"] }, expectedSelection: { type: "string" },
      },
      anyOf: [{required:["text"]},{required:["paragraphsJson"]},{required:["paragraphs"]}],
      additionalProperties: false,
    },
  },
  {
    name: "wpp.format_selection",
    description: "Format the current WPS Writer selection.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, fontName: { type: "string" }, fontSize: { type: "number" }, bold: { type: "boolean" }, italic: { type: "boolean" }, fontColor: { type: "string" }, alignment: { type: "string" }, spaceBefore: { type: "number" }, spaceAfter: { type: "number" }, lineSpacing: { type: "number" } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.set_paragraph",
    description: "Set paragraph formatting for the current selection or optional normalized start/end range. Supports legacy top-level fields and format object.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, start: { type: "number" }, end: { type: "number" }, paragraphIndexes: { type: "array", items: { type: "number" } }, startParagraphIndex: { type: "number" }, endParagraphIndex: { type: "number" }, format: paragraphFormatSchema, alignment: { type: "string" }, spaceBefore: { type: "number" }, spaceAfter: { type: "number" }, lineSpacing: { type: "number" }, lineSpacingRule: { type: ["string", "number"] }, lineSpacingValue: { type: "number" }, firstLineIndent: { type: "number" }, leftIndent: { type: "number" }, rightIndent: { type: "number" }, keepWithNext: { type: "boolean" }, pageBreakBefore: { type: "boolean" }, summaryOnly: { type: "boolean" }, includeText: { type: "boolean" }, includeRanges: { type: "boolean" } },
      additionalProperties: false,
    },
  },
  {
    name: "wpp.insert_table",
    description: "Insert a WPS Writer table at the current selection, with optional header bold, alignment, and borders.",
    inputSchema: {
      type: "object",
      properties: { sessionId: { type: "string" }, rowCount: { type: "number" }, columnCount: { type: "number" }, values: matrixSchema, headerRowBold: { type: "boolean" }, alignment: { type: "string" }, border: { type: "boolean" } },
      required: ["rowCount", "columnCount"],
      additionalProperties: false,
    },
  },
];

const bindingSelectorSchema = {
  projectId: { type: "string" },
  projectName: { type: "string" },
  projectPath: { type: "string" },
  threadId: { type: "string" },
  conversationId: { type: "string" },
  documentRole: { type: "string" },
  bindingId: { type: "string" },
  documentKey: { type: "string" },
  binding: { type: "object", additionalProperties: true }
};
for (const tool of tools) {
  if (!tool.inputSchema || tool.inputSchema.type !== "object") continue;
  tool.inputSchema.properties = { ...(tool.inputSchema.properties || {}), ...bindingSelectorSchema };
}
