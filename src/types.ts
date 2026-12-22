export type FieldType = "text" | "number" | "currency" | "date" | "email" | "phone";

export type AppView = "extract" | "batch" | "workbook" | "forms" | "sheet" | "rules" | "lookup" | "portable";

export type ApplicantRole =
  | "Primary Applicant"
  | "Joint Applicant 2"
  | "Joint Applicant 3"
  | "Authorized Signatory";

export type ValidationSeverity = "error" | "warning";

export interface FieldValidationIssue {
  fieldKey: string;
  fieldLabel: string;
  severity: ValidationSeverity;
  message: string;
}

export interface ProgressState {
  active: boolean;
  label: string;
  detail: string;
  percent: number;
  current?: number;
  total?: number;
}

export type ProgressCallback = (info: {
  percent: number;
  detail: string;
  current?: number;
  total?: number;
}) => void;

export interface FieldRule {
  id: string;
  key: string;
  label: string;
  type: FieldType;
  required: boolean;
  /** Comma/array of anchor keywords such as "Invoice No", "INV #", "انوائس نمبر" */
  anchors: string[];
  /** Optional custom JS regex pattern (capture group 1 preferred, else full match) */
  regex: string;
  /** Optional default fallback if missing */
  defaultValue?: string;
  /** Optional preferred section name hint for disambiguating repeated labels (e.g. "NEXT OF KIN") */
  sectionHint?: string;
  /** Optional 1-based occurrence index when a label repeats (e.g. 1 = Present City, 2 = Permanent City) */
  occurrenceHint?: number;
}

export interface SheetTemplate {
  id: string;
  name: string;
  sheetName: string;
  description: string;
  /** Words used to auto-detect this template when dropping only a PDF file */
  detectKeywords: string[];
  /** Field keys used to match extracted PDF records against existing Master Sheet rows */
  primaryKeys?: string[];
  fields: FieldRule[];
  isCustom?: boolean;
}

export interface PdfTextToken {
  text: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

export type ColumnSide = "full" | "left" | "right";
export type DocumentScript = "english" | "urdu" | "bilingual";

export interface PdfLine {
  id: string;
  page: number;
  y: number;
  x: number;
  text: string;
  tokens: PdfTextToken[];
  column: ColumnSide;
  script: DocumentScript;
}

export interface FormKeyValuePair {
  id: string;
  page: number;
  section: string;
  label: string;
  value: string;
  occurrence: number;
  labelX: number;
  valueX: number;
  y: number;
  /** Normalized 0..1 coordinates for layout-based learned matching */
  normX: number;
  normY: number;
}

export interface ParsedPdfDocument {
  fileName: string;
  fileSize: number;
  pageCount: number;
  lines: PdfLine[];
  /** Column-isolated lines created by splitting wide side-by-side bilingual rows */
  segments: PdfLine[];
  /** Structured key-value pairs discovered by the offline spatial table/form AI */
  pairs: FormKeyValuePair[];
  fullText: string;
  hasTextLayer: boolean;
  script: DocumentScript;
  hasSideBySideColumns: boolean;
  /** True when the PDF contains legacy non-Unicode glyph subtitles (e.g. bank Urdu fonts) */
  hasLegacyEncodedUrdu: boolean;
  extractedAt: string;
  /** Raw ArrayBuffer kept in memory for canvas rendering of pages */
  buffer: ArrayBuffer;
}

export type MatchSource =
  | "learned"
  | "mini-ai"
  | "smart-table"
  | "regex"
  | "anchor-inline"
  | "anchor-rtl"
  | "anchor-below"
  | "heuristic"
  | "manual"
  | "missing";

export interface ExtractedFieldValue {
  fieldId: string;
  key: string;
  label: string;
  type: FieldType;
  value: string;
  source: MatchSource;
  matchedLine?: string;
  sourceLabel?: string;
  section?: string;
  occurrence?: number;
  page?: number;
  column?: ColumnSide;
  normX?: number;
  normY?: number;
  confidence?: number;
  /** Tracks original extracted value so UI can offer "Remember this fix" when edited */
  originalValue?: string;
  learnedRuleId?: string;
}

export interface ExtractionResult {
  templateId: string;
  templateName: string;
  fileName: string;
  extractedAt: string;
  fields: ExtractedFieldValue[];
  rowValues: Record<string, string>;
  rawText: string;
  pageCount: number;
  hasTextLayer: boolean;
  script: DocumentScript;
  hasSideBySideColumns: boolean;
  hasLegacyEncodedUrdu: boolean;
}

export interface LearnedRule {
  id: string;
  templateId: string;
  fieldKey: string;
  fieldLabel: string;
  /** PDF table/form label mapped to this field */
  sourceLabel: string;
  /** Optional section header context to disambiguate repeated labels */
  section: string;
  /** 1-based occurrence index when sourceLabel repeats inside a document */
  occurrence?: number;
  /** Optional page/coordinate fallback for fixed-layout forms */
  page?: number;
  normX?: number;
  normY?: number;
  /** Optional static value replacement / alias text taught directly */
  sampleValue: string;
  /** Optional preferred regex extracted when teaching a custom value pattern */
  createdAt: string;
  useCount: number;
}

export interface MasterRow {
  id: string;
  templateId: string;
  sourceFile: string;
  addedAt: string;
  updatedAt?: string;
  pageCount: number;
  applicantRole?: ApplicantRole;
  approvedAt?: string;
  values: Record<string, string>;
}

export interface RowFieldDiff {
  key: string;
  label: string;
  existingValue: string;
  incomingValue: string;
  status: "same" | "new" | "changed" | "blank-incoming";
}

export interface RawTextLogEntry {
  id: string;
  sourceFile: string;
  templateName: string;
  pageCount: number;
  extractedAt: string;
  textPreview: string;
  charCount: number;
}

export interface SearchCitation {
  url: string;
  title?: string;
}

export interface SearchLookupResponse {
  answer: string;
  sources: SearchCitation[];
}

export interface PortableBackup {
  app: "SheetBridge";
  version: 2 | 3;
  exportedAt: string;
  checksum?: string;
  templates: SheetTemplate[];
  rows: MasterRow[];
  rawLogs: RawTextLogEntry[];
  learnedRules: LearnedRule[];
  activityLog?: ActivityLogEntry[];
  activeTemplateId: string;
}

export type SheetRole = "master" | "form" | "other";

export interface WorkbookColumnInfo {
  index: number;
  letter: string;
  header: string;
  sampleValues: string[];
  mappedFieldKey: string;
  isFormulaColumn: boolean;
  confidence: number;
}

export interface FormSheetSlot {
  cellAddress: string;
  row: number;
  col: number;
  labelText: string;
  currentValue: string;
  hasFormula: boolean;
  formula?: string;
  referencesMaster: boolean;
  suggestedFieldKey: string;
  confidence: number;
  enabled: boolean;
}

export interface AnalyzedSheetInfo {
  name: string;
  xmlPath: string;
  role: SheetRole;
  rowCount: number;
  colCount: number;
  headerRow: number;
  columns: WorkbookColumnInfo[];
  formulaLinkCount: number;
  linkedToMaster: boolean;
  formSlots: FormSheetSlot[];
  hasMergedCells: boolean;
  hasDrawings: boolean;
}

export interface WorkbookFillLogEntry {
  id: string;
  pdfName: string;
  mode: "append" | "update";
  sheetName: string;
  rowNumber: number;
  updatedCells: number;
  formCellsUpdated: number;
  filledAt: string;
}

export interface WorkbookProfile {
  id: string;
  fileName: string;
  fileSize: number;
  uploadedAt: string;
  lastUpdatedAt: string;
  masterSheetName: string;
  headerRow: number;
  matchKeyColumn: string;
  preserveOtherSheets: boolean;
  updateFormDirectSlots: boolean;
  formSheetsReadOnly?: boolean;
  originalSha256?: string;
  workingCopyPath?: string;
  workingCopyStorage?: "desktop-vault" | "browser-vault";
  sheets: AnalyzedSheetInfo[];
  fillHistory: WorkbookFillLogEntry[];
}

export type BatchItemStatus = "pending" | "approved" | "transferred" | "needs-ocr";

export interface BatchQueueItem {
  id: string;
  fileName: string;
  templateId: string;
  templateName: string;
  applicantRole: ApplicantRole;
  pageCount: number;
  hasTextLayer: boolean;
  filledCount: number;
  totalFields: number;
  avgConfidence: number;
  errorCount: number;
  warningCount: number;
  status: BatchItemStatus;
  addedAt: string;
  approvedAt?: string;
  transferredAt?: string;
  extractedValues: Record<string, string>;
  /** Kept in memory during the current session for instant visual review */
  pdfDoc?: ParsedPdfDocument;
  extraction?: ExtractionResult;
}

export type ActivityAction =
  | "pdf-imported"
  | "field-edited"
  | "rule-learned"
  | "record-approved"
  | "row-added"
  | "row-updated"
  | "workbook-studied"
  | "workbook-filled"
  | "batch-transferred"
  | "backup-exported"
  | "backup-restored"
  | "ai-read"
  | "ai-audit"
  | "ai-mapped"
  | "forms-pdf-exported";

export interface ActivityLogEntry {
  id: string;
  timestamp: string;
  action: ActivityAction;
  summary: string;
  target?: string;
}

export interface FormPrintConfig {
  paperSize: "A4" | "Letter" | "Legal";
  orientation: "portrait" | "landscape";
  margins: "narrow" | "normal" | "wide";
  fitToWidth: boolean;
  showGridlines: boolean;
  showHeaderFooter: boolean;
  headerTitle: string;
  autoFillFormSlots: boolean;
  includeEmptyRows: boolean;
  pageRange: string;
}

export interface AiAuditFinding {
  fieldKey: string;
  severity: "error" | "warning" | "info";
  title: string;
  detail: string;
  suggestedValue: string;
}

export interface AiAuditResult {
  verdict: string;
  findings: AiAuditFinding[];
}


