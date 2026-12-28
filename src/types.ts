export type FieldType = "text" | "number" | "currency" | "date" | "email" | "phone";

export type AppView = "extract" | "batch" | "workbook" | "forms" | "sheet" | "rules" | "portable" | "help";

export type ApplicantRole =
  | "Primary Applicant"
  | "Joint Applicant 2"
  | "Joint Applicant 3"
  | "Authorized Signatory";

export type JointAccountMode = "single" | "joint-dependent" | "joint-minor-eos";

export interface DependentClassification {
  isDependent: boolean;
  reason: string;
  statusLabel:
    | "Funds Provider"
    | "Income Earner"
    | "Housewife / Dependent"
    | "Unemployed / Household"
    | "Student / Dependent"
    | "Minor / Dependent"
    | "Dependent";
}

export interface SavedBoxLayoutRect {
  fieldKey: string;
  fieldLabel: string;
  page: number;
  normX: number;
  normY: number;
  normW: number;
  normH: number;
}

export interface SavedBoxLayoutProfile {
  id: string;
  name: string;
  pageCount: number;
  keywords: string[];
  boxes: SavedBoxLayoutRect[];
  createdAt: string;
  updatedAt: string;
  useCount: number;
}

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
  /** True when synthesized automatically from an active Excel workbook column */
  isExcelDynamic?: boolean;
  /** Linked Excel header name when synthesized or matched to active sheet */
  excelHeader?: string;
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
  normW?: number;
  normH?: number;
  ocrConfidence?: number;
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
  ocrUsed?: boolean;
  ocrConfidence?: number;
  pageDimensions?: Record<number, { width: number; height: number }>;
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

export interface AiFieldSuggestion {
  suggestedValue: string;
  reason: string;
  kind: "ocr-repair" | "format" | "context-rescue" | "consistency";
  sourceLabel?: string;
  page?: number;
  normX?: number;
  normY?: number;
  normW?: number;
  normH?: number;
}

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
  normW?: number;
  normH?: number;
  confidence?: number;
  ocrConfidence?: number;
  /** Human-readable offline AI explanation of why this PDF field was matched */
  aiReason?: string;
  /** Non-destructive inline preview suggestion awaiting 1-click apply */
  aiSuggestion?: AiFieldSuggestion;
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
  ocrUsed?: boolean;
  ocrConfidence?: number;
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
  customSynonyms?: CustomSynonymEntry[];
  aiToolsConfig?: AiMiniToolsConfig;
  boxLayoutProfiles?: SavedBoxLayoutProfile[];
  activeTemplateId: string;
}

export type SheetRole = "master" | "form" | "other";

export type FormEntityRole =
  | "customer"
  | "minor"
  | "major"
  | "dependent"
  | "unemployed"
  | "student"
  | "housewife"
  | "funds-provider"
  | "joint-holder"
  | "remitter"
  | "nok";

export type FormPurpose =
  | "account-opening"
  | "funds-provider"
  | "dependent-declaration"
  | "joint-minor"
  | "remittance"
  | "business-visit"
  | "asaan"
  | "salaried"
  | "kyc-cdd"
  | "fatca-crs"
  | "pep"
  | "kfs"
  | "terms"
  | "signature"
  | "general";

export interface FormSentenceContext {
  sheetName: string;
  /** Compact full-line sentence read from the form sheet with [VALUE] marking where the Excel cell lands */
  sentence: string;
  /** Immediate preceding words before the cell on the same line */
  precedingWords: string;
  /** Active sub-heading above this row on the form sheet (e.g. "FUNDS PROVIDER DETAILS") */
  sectionHeading?: string;
  /** Inferred entity role expected at this form position */
  expectedRole: FormEntityRole;
  /** Inferred field slot expected at this form position (e.g. "name", "cnic", "address") */
  expectedSlot?: string;
  /** True when sentence explicitly says minor/student/housewife/unemployed context */
  dependentCue?: boolean;
}

export interface FormSheetContextProfile {
  formPurpose: FormPurpose;
  targetRoles: FormEntityRole[];
  accountHints: Array<"asaan" | "business" | "salaried" | "joint-minor-eos" | "remittance">;
  /** Plain-English 1-line summary of what this form sheet is about */
  summary: string;
  /** Sample meaningful lines read word-to-word from this form sheet */
  keyLines: string[];
  /** Number of formula links analyzed with full sentence context */
  sentenceLinkCount: number;
}

export interface WorkbookColumnInfo {
  index: number;
  letter: string;
  header: string;
  sampleValues: string[];
  mappedFieldKey: string;
  isFormulaColumn: boolean;
  confidence: number;
  /** Human labels discovered on linked Form sheets via formulas pointing to this column */
  tracedFormLabels?: string[];
  /** Full sentence-level contexts read line-by-line from Form sheets referencing this cell/column */
  tracedFormContexts?: FormSentenceContext[];
  /** Consensus entity role expected by Form sheets referencing this cell/column */
  expectedEntityRole?: FormEntityRole;
  /** Form sheet names whose formulas point directly to this Master Data cell/column */
  referencedByForms?: string[];
  /** Present when master sheet is a vertical Label | Value sheet (e.g. Col D label, Col E value) */
  labelCellAddress?: string;
  valueCellAddress?: string;
  rowNumber?: number;
  valueColIndex?: number;
  /** Detected section grouping (e.g. Remitter, Next of Kin, Personal Information) */
  section?: string;
  /** True when offline Form-sheet tracing corrected or supplied this mapping */
  aiFormCorrected?: boolean;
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

export interface WorkbookBorderEdge {
  style: string;
  color?: string;
}

export interface WorkbookCellStyle {
  fontName?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  fillColor?: string;
  align?: "left" | "center" | "right";
  verticalAlign?: "top" | "middle" | "bottom";
  wrapText?: boolean;
  borderTop?: WorkbookBorderEdge;
  borderRight?: WorkbookBorderEdge;
  borderBottom?: WorkbookBorderEdge;
  borderLeft?: WorkbookBorderEdge;
}

export interface WorkbookEmbeddedImage {
  id: string;
  fromRow: number;
  fromCol: number;
  toRow?: number;
  toCol?: number;
  widthPx?: number;
  heightPx?: number;
  dataUrl: string;
}

export interface WorkbookSheetPrintSetup {
  paperSizeCode?: number;
  paperSize?: "A4" | "Letter" | "Legal";
  orientation?: "portrait" | "landscape";
  scale?: number;
  fitToPage?: boolean;
  fitToWidth?: number;
  fitToHeight?: number;
  marginsIn?: {
    left: number;
    right: number;
    top: number;
    bottom: number;
    header: number;
    footer: number;
  };
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
  showGridlines?: boolean;
  printArea?: string;
  /** All comma-separated Excel Print_Area segments when a sheet defines multiple areas */
  printAreas?: string[];
  /** 0-based Excel row indices AFTER which manual horizontal page breaks occur */
  rowBreaks?: number[];
}

export interface WorkbookSheetVisuals {
  colWidthsChars: Record<number, number>;
  rowHeightsPt: Record<number, number>;
  cellStyleByAddr: Record<string, WorkbookCellStyle>;
  images: WorkbookEmbeddedImage[];
  hiddenCols?: number[];
  hiddenRows?: number[];
  defaultRowHeightPt?: number;
  defaultColWidthChars?: number;
  printSetup?: WorkbookSheetPrintSetup;
}

export interface AnalyzedSheetInfo {
  name: string;
  xmlPath: string;
  role: SheetRole;
  /** Distinguishes classic horizontal table master sheets from vertical Label | Value sheets */
  layoutKind?: "horizontal-table" | "vertical-kv";
  rowCount: number;
  colCount: number;
  headerRow: number;
  columns: WorkbookColumnInfo[];
  formulaLinkCount: number;
  linkedToMaster: boolean;
  formSlots: FormSheetSlot[];
  /** Line-by-line prose understanding of this form sheet's purpose, roles, and account hints */
  formContext?: FormSheetContextProfile;
  hasMergedCells: boolean;
  hasDrawings: boolean;
  visuals?: WorkbookSheetVisuals;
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
  analyzerVersion?: number;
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
  ocrUsed?: boolean;
  ocrConfidence?: number;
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
  /** Optional joint/dependent packet metadata */
  incomeStatus?: DependentClassification;
  jointAccountMode?: JointAccountMode;
  accountTitle?: string;
  customerName?: string;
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
  useExcelPrintSetup?: boolean;
}

export interface AiAuditFinding {
  fieldKey: string;
  severity: "error" | "warning" | "info";
  title: string;
  detail: string;
  suggestedValue: string;
  /** "clear" explicitly clears a mistakenly filled field via a 1-click button */
  action?: "replace" | "clear";
}

export interface AiAuditResult {
  verdict: string;
  /** Plain-English banker's mental summary produced by the offline Human-AI Reasoning Mind */
  humanNarrative?: string;
  /** Account packet type recommended from combined life-stage & form logic */
  suggestedPacketType?: string;
  findings: AiAuditFinding[];
}

export interface BrainBlockedMapping {
  id: string;
  headerNorm: string;
  headerLabel: string;
  fieldKey: string;
  reason: string;
  createdAt: string;
}

export interface BrainValueRoleOverride {
  valueNorm: string;
  rawValue: string;
  role: "person" | "business" | "city";
  createdAt: string;
}

export interface BrainAuditMemory {
  blockedMappings: BrainBlockedMapping[];
  valueRoles: BrainValueRoleOverride[];
}

export interface WorkbookAuditFinding {
  id: string;
  severity: "error" | "warning" | "info";
  category: "mapping" | "value-role" | "form-study" | "address" | "duplicate" | "memory";
  title: string;
  detail: string;
  cellRef?: string;
  colHeader?: string;
  fieldKey?: string;
  writtenValue?: string;
  canSkipMapping?: boolean;
  canClearField?: boolean;
}

export interface WorkbookAuditResult {
  verdict: string;
  humanNarrative?: string;
  suggestedPacketType?: string;
  checkedCells: number;
  linkedFormSheets: number;
  detectedPacketLabel?: string;
  findings: WorkbookAuditFinding[];
  auditedAt: string;
}

export interface AutoLearnCandidate {
  key: string;
  templateId: string;
  fieldKey: string;
  fieldLabel: string;
  sourceLabel: string;
  section: string;
  count: number;
  lastValue: string;
  promoted: boolean;
}

export interface CustomSynonymEntry {
  id: string;
  phrase: string;
  targetKey: string;
  targetLabel: string;
  origin: "single-edit" | "reverse-value" | "excel-header" | "manual";
  createdAt: string;
  useCount: number;
}

export interface AiMiniToolsConfig {
  autoMatchOnDrop: boolean;
  autoLearnSingleEdit: boolean;
  ocrDigitRepair: boolean;
  valueContextRescue: boolean;
  matchingMode: "strict" | "balanced" | "broad";
}


