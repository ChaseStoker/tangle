export interface SheetReference {
  targetWorkbook: string | null; // null = same workbook
  targetSheet: string;
  cells: string[];
  formula: string;
  sourceCell: string;
  namedRangeName?: string; // set when this ref was detected via a named range
  tableName?: string;      // set when this ref was detected via an Excel table
  /** The name is defined in targetWorkbook ([1]!Name). An empty targetSheet means the link did not say where it points. */
  externalName?: boolean;
  /** The sheet a sheet-scoped name belongs to (Jan for Jan!MonthNum). */
  namedRangeScopeSheet?: string;
  /**
   * The name in targetWorkbook that this reference reaches through a local name
   * (`Base` defined as `[1]!BaseRate`), when the link did not say where it points.
   */
  remoteName?: string;
  /**
   * Set on Access query references. `reads`: the query reads the target.
   * `writes`: the query changes the target (append, update, delete, make-table, DDL),
   * so data flows from the query to the target.
   */
  flow?: 'reads' | 'writes';
}

/** What an object in an Access database is. */
export type AccessObjectKind = 'table' | 'linked-table' | 'query';

export type AccessQueryType =
  | 'select' | 'crosstab' | 'union' | 'append' | 'update' | 'delete'
  | 'make-table' | 'pass-through' | 'data-definition';

export interface AccessObject {
  kind: AccessObjectKind;
  queryType?: AccessQueryType;
  /** The query's SQL, rebuilt from MSysQueries. */
  sql?: string;
  /** Where a linked table's data lives: a file path, or an ODBC connection's label. */
  linkedTo?: string;
}

export interface NamedRange {
  name: string;
  ref: string;           // raw Ref string from workbook, e.g. "Sheet1!A1:B10"
  targetSheet: string;
  targetWorkbook: string | null;
  cells: string;         // cell/range portion, e.g. "A1:B10"
  scope: 'workbook' | 'sheet';
  scopeSheet?: string;   // sheet name when scope is 'sheet'
  /**
   * Every range the definition reads. A plain range has one; a name defined by
   * a formula (OFFSET(Data!$A$1,0,0,COUNTA(Data!$A:$A),1)) has one per sheet it
   * reads, and a constant (0.035) has none. targetSheet and cells repeat the first.
   * Absent means the one range in targetSheet and cells.
   */
  targets?: NamedRangeTarget[];
  /** The definition is a formula or a constant rather than a single range. */
  formula?: boolean;
}

export interface NamedRangeTarget {
  targetWorkbook: string | null;
  targetSheet: string;
  cells: string;
  /** A name defined in targetWorkbook whose sheet the link did not record; targetSheet is empty. */
  remoteName?: string;
}

export interface ExcelTable {
  name: string;         // displayName if available, else name
  ref: string;          // raw range, e.g. "A1:D10"
  targetSheet: string;  // sheet where table is defined
  cells: string;        // same as ref (the cell range)
  columns?: string[];   // column header names extracted from table metadata
  /** Rows of totals at the bottom of ref (totalsRowCount); not part of the table's data. */
  totalsRows?: number;
}

export interface ParsedSheet {
  workbookName: string;
  sheetName: string;
  references: SheetReference[];
  workload: SheetWorkload;
  /** Set when the "sheet" is a table or query of an Access database. */
  access?: AccessObject;
}

export interface WorkbookFile {
  id: string;
  /**
   * Unique among loaded workbooks: the filename, or `File (2).xlsx` for a
   * second copy. Used for graph node IDs, graph labels and hide/highlight state.
   */
  name: string;
  /** The filename as uploaded. Shown in the file list and matched against formula references. */
  originalName: string;
  sheets: ParsedSheet[];
  namedRanges: NamedRange[];
  tables: ExcelTable[];
  /** Set for an Access database (.accdb, .mdb). Its sheets are its tables and queries. */
  format?: 'access';
  /** Cell-level dependencies, for telling real circular references from sheets that read each other. Absent for Access. */
  cellCheck?: CellCheck;
}

/** A cell of a workbook: `{ sheet: 'Debt', cell: 'E12' }`. */
export interface CellRef {
  sheet: string;
  cell: string;
}

/** A formula cell that reads a range in another workbook. */
export interface ExternalRead extends CellRef {
  workbook: string;
  /** Empty when the range is a name or table (remoteName) whose sheet the link did not record. */
  targetSheet: string;
  range: string;
  remoteName?: string;
  /** The structured reference's selector when remoteName is a table: `[Amount]`, `[#All]`. */
  spec?: string;
  /** The last sheet of a 3D span (`[Data.xlsx]Jan:Mar!A1`): the read covers targetSheet through this sheet, in that workbook's order. */
  throughSheet?: string;
}

export interface CellCheck {
  /** Circular references inside the workbook: loops of cells, each reading the next and the last reading the first. */
  circular: CellRef[][];
  externalReads: ExternalRead[];
  /** `sheet\u0000cell` (lower-case sheet, cell without $) → the externalReads that cell depends on, its own included. */
  externalReach: Map<string, number[]>;
  /** False when the workbook was too big to check cell by cell. */
  complete: boolean;
}

export interface SheetWorkload {
  totalFormulas: number;
  withinSheetRefs: number;
  crossSheetRefs: number;
  crossFileRefs: number;
  /** `#REF!` errors in formulas: references Excel could no longer resolve. */
  brokenRefs: number;
  /** INDIRECT calls whose address is built when Excel calculates, so Tangle cannot follow them. */
  indirectRefs: number;
}

export interface EdgeReference {
  sourceCell: string;
  targetCells: string[];
  formula: string;
}
