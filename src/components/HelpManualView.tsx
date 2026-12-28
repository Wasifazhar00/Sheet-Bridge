import React, { useMemo, useState } from "react";
import {
  AlertCircle,
  ArrowRight,
  BookOpen,
  Brain,
  CheckCircle2,
  FileSpreadsheet,
  FileText,
  HelpCircle,
  Keyboard,
  Layers,
  ListChecks,
  Monitor,
  Printer,
  Search,
  ShieldCheck,
  SlidersHorizontal,
} from "lucide-react";
import type { AppView } from "../types";

interface HelpManualViewProps {
  onNavigate: (view: AppView) => void;
}

type ManualSectionId =
  | "quickstart"
  | "screens"
  | "buttons"
  | "brain"
  | "dates"
  | "shortcuts";

interface ButtonGuideEntry {
  screen: string;
  button: string;
  use: string;
  when: string;
}

const SECTION_NAV: { id: ManualSectionId; label: string; icon: typeof BookOpen }[] = [
  { id: "quickstart", label: "Step-by-Step Start", icon: CheckCircle2 },
  { id: "screens", label: "Every Screen Guide", icon: Layers },
  { id: "buttons", label: "Every Button Explained", icon: HelpCircle },
  { id: "brain", label: "Mini Brain & Safeguards", icon: Brain },
  { id: "dates", label: "Dates, Addresses & Fixes", icon: ShieldCheck },
  { id: "shortcuts", label: "Shortcuts & FAQ", icon: Keyboard },
];

const QUICK_START_STEPS: {
  step: string;
  title: string;
  view?: AppView;
  actionLabel?: string;
  details: string[];
  tip: string;
}[] = [
  {
    step: "1",
    title: "Upload your fresh Excel Workbook (.xlsx)",
    view: "workbook",
    actionLabel: "Open Workbook",
    details: [
      "Open Workbook (.xlsx) from the left menu and click Upload Workbook (.xlsx).",
      "SheetBridge starts completely clean with no preloaded example data — upload your real branch workbook.",
      "It studies every sheet automatically: detects whether your Master/Data sheet is a vertical label-value form (Col A → Col B or scattered sections) or a horizontal multi-column table, and traces formulas linking to form sheets.",
      "Double-check the Master/Data Sheet selector if your workbook has several tabs, and click AI Auto-Map if you have Urdu or abbreviated column headers.",
    ],
    tip: "Formula cells, label cells, and bank-use footer rows are locked automatically so your workbook formulas never break.",
  },
  {
    step: "2",
    title: "Choose the Account Type & Packet Rules",
    view: "extract",
    actionLabel: "Open Extract PDF",
    details: [
      "In Extract PDF (or Forms PDF), pick whether the customer is Primary, Secondary/Joint, Minor, Entity, or Remittance.",
      "Selecting the Account Type automatically highlights the exact form sheets required for that packet while keeping standalone Master Data sheet fields (like CIF No, CNIC Issue/Expiry Date, D.O.B, Permanent & Business Address) included.",
    ],
    tip: "If your bank uses a custom sheet set for an account type, save your ticked sheets directly in Forms PDF with 'Save ticks to packet'.",
  },
  {
    step: "3",
    title: "Drop or Upload Customer PDF(s)",
    view: "extract",
    actionLabel: "Go to Extract PDF",
    details: [
      "Drag and drop one PDF or a whole batch of PDFs onto the upload zone in Extract PDF.",
      "SheetBridge reads everything 100% offline: digital text PDFs extract immediately, and bilingual/Urdu labels are understood alongside English.",
      "When you have an Excel workbook uploaded, Excel-aware sync automatically searches the PDF for every extra column present in your Data sheet — not just the starter 45 built-in fields.",
    ],
    tip: "Use 'Auto-detect template' for mixed forms, or pick a template explicitly if your branch uses one standard layout.",
  },
  {
    step: "4",
    title: "Review Side-by-Side & Correct Anything Uncertain",
    view: "extract",
    actionLabel: "Review in Extract PDF",
    details: [
      "The left panel shows your PDF in 3 modes: original Page view (with clickable box highlights), parsed Form Pairs, and raw Text Lines.",
      "The right panel shows every extracted field with its checkbox, value, source label, and confidence. Hover over any button to see what it does.",
      "If a value is missing or wrong, click the Pick button to click the correct box in the PDF, OR click Draw Box to drag a rectangle directly on the page — SheetBridge learns that layout for future PDFs!",
      "Click AI Check to run the offline Mini Brain audit (catches wrong date order, business name inside personal name, IBAN/account swaps, missing required values, etc.).",
    ],
    tip: "Gender is ONLY filled when explicitly written on the PDF scan — SheetBridge never guesses gender from a CNIC digit or name.",
  },
  {
    step: "5",
    title: "Confirm, Approve & Fill Sheet (Go to Preview)",
    view: "workbook",
    actionLabel: "Open Workbook (.xlsx)",
    details: [
      "Click Approve (or press Ctrl+Enter) when the record looks clean. For multiple PDFs, step through with Alt + ← / → or use Approve all clean in Batch & Log.",
      "Click Fill Sheet → Preview in Extract PDF (or Workbook) to write only checked fields into your saved Excel Data sheet copy — unchecked labels keep their existing Excel cell values untouched, and it goes straight to Forms Preview without auto-downloading.",
      "Run Audit Fill inside Workbook (.xlsx) to double-check every written cell before printing. If the AI flags a wrong column mapping, click Learn Skip so it never maps that header wrongly again.",
    ],
    tip: "Only checked fields are written. Uncheck any label to keep its existing Excel cell unchanged.",
  },
  {
    step: "6",
    title: "Preview, Edit & Export Printable Forms (PDF)",
    view: "forms",
    actionLabel: "Open Forms PDF",
    details: [
      "Open Forms PDF to preview every linked form sheet filled with your customer's details.",
      "Use the Quick Edit drawer to tweak any individual record without re-uploading the PDF.",
      "Export a filled Excel copy, print directly, or save a combined/individual PDF packet (including native Microsoft Excel PDF rendering in the Windows Desktop version).",
    ],
    tip: "You can tick All, Filled, or None per sheet if a form only needs certain fields updated.",
  },
  {
    step: "7",
    title: "Maintain Master Sheet, Rules & Offline Backups",
    view: "portable",
    actionLabel: "Windows & Offline",
    details: [
      "All approved customer rows live inside Master Sheet where you can search, sort, edit cells inline, copy TSV for Excel, or export/import .xlsx and .csv.",
      "Rules & Memory shows every learned PDF rule, custom synonym, and blocked mapping — you can edit or delete any rule anytime.",
      "Visit Windows & Offline regularly to download a SHA-256 verified .json backup of your templates, rules, learned memory, and rows.",
    ],
    tip: "Use 'Clear all' inside Workbook (.xlsx) only when you want to wipe all uploaded workbooks, rows, and history and start fresh.",
  },
];

const SCREEN_GUIDES: {
  id: AppView;
  name: string;
  icon: typeof FileText;
  summary: string;
  highlights: string[];
}[] = [
  {
    id: "extract",
    name: "Extract PDF",
    icon: FileText,
    summary:
      "Your main workspace for uploading PDFs, inspecting extracted values side-by-side against the PDF, teaching SheetBridge new layouts, running the offline Mini Brain check, and filling your active Excel workbook.",
    highlights: [
      "Left pane: Page view (zoom, clickable field overlays, Draw Box rectangle capture), Form Pairs (label/value cards), and Raw Lines (column-filterable text).",
      "Right pane: Account Type & Joint/Single packet selector, Excel Data Sheet priority filter tab (shows Excel header, cell ref, and current Excel value side-by-side), quick selection bar, live editable fields, Split Addr L1/L2 & Split Branch tools, and Fill Sheet → Preview.",
      "AI Mini Tools drawer: Toggle automation options, test any label phrase in the interactive sandbox, and manage custom English/Urdu synonyms.",
    ],
  },
  {
    id: "batch",
    name: "Batch & Log",
    icon: ListChecks,
    summary:
      "Manage a queue of multiple uploaded PDFs in one session and review a timestamped activity log of every extraction, approval, fill, and export.",
    highlights: [
      "Filter the queue by All, Needs Review, Clean, Approved, or Errors.",
      "Click Review to jump back to Extract PDF for a record, or Reprint to open it directly in Forms PDF.",
      "Approve all clean in one click, then transfer approved records straight to your Master Sheet or active Excel Workbook.",
      "Export either the batch queue or the activity log as CSV for branch reporting.",
    ],
  },
  {
    id: "workbook",
    name: "Workbook (.xlsx)",
    icon: Layers,
    summary:
      "Upload, inspect, re-study, audit, and surgically fill real bank Excel workbooks (.xlsx) while preserving all original formatting, borders, merged cells, formulas, and linked form sheets.",
    highlights: [
      "Automatically detects Vertical Key-Value Data sheets (Col A → Col B or scattered sections), Horizontal multi-column tables, and linked form sheets.",
      "Shows every detected header, mapped field key, confidence score, and which form sheets reference it via Excel formulas.",
      "Includes AI Auto-Map (understands abbreviations and Urdu headers), Audit Fill (checks filled cells for context errors), Learn Skip (teaches the AI to never make a wrong mapping again), and Clear all.",
    ],
  },
  {
    id: "forms",
    name: "Forms PDF",
    icon: Printer,
    summary:
      "Select exact form sheets for each account packet, review/edit customer records, preview forms live, and print or export filled Excel copies and PDF packets.",
    highlights: [
      "Built-in Account Type presets auto-tick the required forms and let you save custom tick overrides per account type.",
      "Supports single, joint, minor, business/entity, and remittance packets — including one-click Swap Joint Roles.",
      "Choose between built-in fast HTML/PDF rendering or native Microsoft Excel PDF export (in the Windows Desktop build).",
    ],
  },
  {
    id: "sheet",
    name: "Master Sheet",
    icon: FileSpreadsheet,
    summary:
      "Your structured local register of all extracted customer rows, with inline editing, sorting, search, duplicate/delete, Excel/CSV import-export, and the Raw PDF Text Log.",
    highlights: [
      "Click any cell to edit values directly; changes save locally right away.",
      "Copy visible rows as TSV to paste directly into Microsoft Excel, or export a full .xlsx/.csv file.",
      "Switch to the Raw Text Log sub-tab to inspect raw text captured from uploaded PDFs.",
    ],
  },
  {
    id: "rules",
    name: "Rules & Memory",
    icon: SlidersHorizontal,
    summary:
      "Create and customize extraction templates, manage field anchors and regex patterns, and inspect or delete everything SheetBridge has learned from your corrections.",
    highlights: [
      "Field Rules tab: Edit field label, type (text, date, number, currency, phone, email), required flag, comma-separated PDF anchors, and optional custom regex.",
      "Learned Memory tab: Review taught PDF label rules, auto-learned corrections, and blocked Excel mappings — forget individual items or clear all.",
      "Excel-synced dynamic columns appear automatically during extraction without cluttering your saved base templates.",
    ],
  },
  {
    id: "portable",
    name: "Windows & Offline",
    icon: Monitor,
    summary:
      "Check offline readiness, install SheetBridge as a standalone desktop/browser app, open the portable data folder next to the .exe, and create/restore SHA-256 verified .json backups.",
    highlights: [
      "100% offline: no cloud uploads, no external APIs, no internet needed after install/open.",
      "Export Backup bundles your templates, learned memory, custom synonyms, activity history, and rows into one portable file to move between PCs.",
      "Drag and drop a backup file directly onto the backup card to restore it with checksum verification.",
    ],
  },
];

const BUTTON_GUIDE: ButtonGuideEntry[] = [
  // Global / Header / Sidebar
  { screen: "Global Navigation", button: "Sidebar Menu (Extract PDF, Batch & Log, Workbook, Forms PDF, Master Sheet, Rules & Memory, Windows & Offline, Help & Manual)", use: "Switches between workspace screens (also Ctrl+1 to Ctrl+8).", when: "Anytime you want to move to another step." },
  { screen: "Global Header", button: "Help (?)", use: "Opens this User Manual & Help Center directly.", when: "When you need a step-by-step guide or want to check what a button does." },
  { screen: "Global Header", button: "Install App", use: "Installs SheetBridge as a standalone offline app window on your PC or phone.", when: "Using Chrome/Edge or iOS for faster desktop launch." },
  { screen: "Global Header", button: "Export Excel", use: "Immediately exports your Master Sheet register as an .xlsx file (Ctrl+S).", when: "Saving a clean register copy for reporting or backup." },

  // Extract PDF
  { screen: "Extract PDF", button: "Upload PDF(s)", use: "Opens file picker to load one or multiple PDF forms (also supports drag & drop).", when: "Starting a new customer or a batch." },
  { screen: "Extract PDF", button: "Packet Mode / Category / Account Type buttons", use: "Switches between Individual, Joint, Minor, Entity/Business, and Remittance packet presets.", when: "Matching the customer's actual account opening type." },
  { screen: "Extract PDF", button: "AI Tools", use: "Opens the Offline AI Mini Tools drawer (sensitivity, automation toggles, synonym sandbox & glossary).", when: "Testing wording or adding custom English/Urdu label synonyms." },
  { screen: "Extract PDF", button: "Open sheet / View Sheet", use: "Jumps straight to the Master Sheet register to view saved customer rows.", when: "Checking already-saved rows." },
  { screen: "Extract PDF", button: "Undo learn", use: "Reverts the last automatic or manual learning rule you just created.", when: "You clicked the wrong PDF label by accident." },
  { screen: "Extract PDF", button: "Page / Pairs / Lines tabs", use: "Switches left PDF viewer between original visual page, detected Label:Value pairs, and raw text lines.", when: "Inspecting where a field came from or hunting for a missing value." },
  { screen: "Extract PDF", button: "Zoom (Fit / 100 / 125 / 150, −, +)", use: "Adjusts PDF page zoom level for sharper reading of small print or Urdu text.", when: "Reading dense scanned forms or drawing a tight selection box." },
  { screen: "Extract PDF", button: "Draw Box / Done", use: "Enables drag-to-select rectangle capture on the PDF page to read and optionally save a field's location.", when: "Text wasn't auto-detected or sits inside an unusual box." },
  { screen: "Extract PDF", button: "Previous / Next Page", use: "Moves between pages of a multi-page PDF packet.", when: "Checking pages 2, 3, or CNIC/KYC attachments." },
  { screen: "Extract PDF", button: "Column Filter (All / Left / Right)", use: "Filters raw PDF text lines to the left or right column of multi-column bank forms.", when: "Finding a value inside a 2- or 4-column table." },
  { screen: "Extract PDF", button: "Previous / Next PDF (Alt+← / Alt+→)", use: "Steps backward or forward through your queued PDF batch without leaving Extract PDF.", when: "Reviewing multiple customers one after another." },
  { screen: "Extract PDF", button: "AI Read", use: "Re-runs the offline semantic Mini Brain reader across all detected pairs and lines to fill unresolved fields.", when: "A form uses unusual wording or after changing templates." },
  { screen: "Extract PDF", button: "Deep Rescue", use: "Scans unconsumed PDF pairs and lines for context clues and proposes clickable rescue hints without overwriting existing values.", when: "Fields are still blank after normal extraction." },
  { screen: "Extract PDF", button: "Teach Mode", use: "Starts guided step-by-step teaching: pick a field, then click its true PDF box so SheetBridge remembers it.", when: "A recurring bank form maps a field to the wrong spot." },
  { screen: "Extract PDF", button: "Format", use: "Cleans and standardizes CNIC dashes, uppercase Latin names/addresses, and DD-MM-YYYY date formatting.", when: "Tidying inconsistent capitalization or date styles before filling Excel." },
  { screen: "Extract PDF", button: "Field Filter (All / Filled / Needs Review / Blank)", use: "Filters the right-side field list so you can focus on blanks or warnings.", when: "Reviewing long 45+ column banking forms quickly." },
  { screen: "Extract PDF", button: "Excel Only / Core / Filled / All / None", use: "Quickly checks or unchecks groups of fields that will be written to Excel or copied.", when: "Deciding exactly which fields to transfer." },
  { screen: "Extract PDF", button: "Copy Summary", use: "Copies all checked fields as clean plain text to your clipboard.", when: "Pasting customer details into an email, memo, or core banking screen." },
  { screen: "Extract PDF", button: "Field Draw Box (per row)", use: "Opens box-selection mode specifically for that single field on the PDF page.", when: "Capturing one missed field directly from the image/page." },
  { screen: "Extract PDF", button: "Field Pick (per row)", use: "Arms pick mode so the next PDF pair or line you click fills and teaches that field.", when: "Fixing a field from Form Pairs or Raw Lines in one click." },
  { screen: "Extract PDF", button: "Apply / Dismiss Suggestion", use: "Accepts or hides a Mini Brain suggestion or OCR digit fix for that field.", when: "Reviewing amber/green suggestion chips under a field." },
  { screen: "Extract PDF", button: "AI Check", use: "Runs the full offline context audit (checks dates, CNIC, account number vs opening date, business vs personal names, explicit gender, etc.).", when: "Before approving or filling your Excel workbook." },
  { screen: "Extract PDF", button: "Apply All Fixes", use: "Applies every suggested correction from the AI Check panel in one click.", when: "You reviewed all flagged items and agree with the suggestions." },
  { screen: "Extract PDF", button: "Approve (Ctrl+Enter)", use: "Marks the current customer record as verified and ready for batch transfer or form printing.", when: "You finished checking the extracted values." },
  { screen: "Extract PDF", button: "Compare", use: "Opens side-by-side comparison against any matching existing row in your Master Sheet (by CNIC / Account#).", when: "Updating a returning customer without overwriting good data." },
  { screen: "Extract PDF", button: "Split Addr L1/L2 / Split Branch", use: "Splits single-line Current Address at Tehsil/District boundaries into Address Line 1 & Line 2, or separates Branch Code and Branch Name (e.g., 1894 & CHOWK AZAM).", when: "Separating combined address or branch text before filling Excel." },
  { screen: "Extract PDF", button: "Fill Sheet → Preview", use: "Saves checked fields into your active Excel Data sheet (keeping unchecked Excel cells untouched) and jumps directly to Step 4 Forms Preview without auto-downloading.", when: "Ready to review filled bank forms, print, or export." },
  { screen: "Extract PDF", button: "Workbook / Master Sheet", use: "Jumps to Workbook (.xlsx) or Master Sheet to inspect the destination.", when: "Verifying column mappings or viewing saved rows." },
  { screen: "Extract PDF", button: "Add to Sheet", use: "Saves the current extracted record as a row inside your local Master Sheet register.", when: "Keeping an ongoing customer list inside SheetBridge." },

  // AI Options Drawer
  { screen: "AI Options Drawer", button: "Strict / Balanced / Broad", use: "Controls how aggressive semantic label matching is (Strict avoids guesses; Broad catches looser wording).", when: "Tuning matching for clean standard forms vs messy forms." },
  { screen: "AI Options Drawer", button: "Add Synonym", use: "Saves a custom PDF phrase mapped permanently to a chosen template or Excel column.", when: "Your bank uses a unique label or Urdu phrase." },
  { screen: "AI Options Drawer", button: "Delete Synonym (trash)", use: "Removes a saved custom synonym immediately.", when: "A custom phrase is no longer wanted or mapped incorrectly." },
  { screen: "AI Options Drawer", button: "Done / Close (X)", use: "Closes the drawer; all toggle and glossary changes are already saved offline.", when: "Finished configuring AI options." },

  // Compare Update Panel
  { screen: "Compare Panel", button: "Select all changes / Fill blanks only / None", use: "Quickly chooses which differing fields to overwrite when updating an existing Master Sheet row.", when: "Deciding whether to update changed values or only fill empty cells." },
  { screen: "Compare Panel", button: "Save as new row", use: "Appends the PDF record as a brand-new row instead of modifying the existing row.", when: "Two records belong to different accounts/entries." },
  { screen: "Compare Panel", button: "Update selected fields", use: "Applies only the checked differences into the existing Master Sheet row.", when: "Confirming a safe partial update." },

  // Batch & Log
  { screen: "Batch & Log", button: "Batch Queue / Activity Log tabs", use: "Switches between queued PDFs waiting for review/transfer and the timestamped action log.", when: "Managing multi-PDF work or reviewing what was exported." },
  { screen: "Batch & Log", button: "Filter buttons (All / Review / Clean / Approved / Errors)", use: "Narrows the batch queue to specific statuses.", when: "Checking only PDFs that still need attention." },
  { screen: "Batch & Log", button: "Approve all clean", use: "Marks every warning-free queued PDF as Approved in one click.", when: "Speeding through clean batches." },
  { screen: "Batch & Log", button: "Transfer to Sheet / Transfer to Workbook", use: "Sends all approved batch items into Master Sheet or writes them into your active .xlsx workbook.", when: "Finishing a batch of customers together." },
  { screen: "Batch & Log", button: "Review (per item)", use: "Opens that customer's PDF in Extract PDF to check or edit fields.", when: "Investigating a warning or blank field." },
  { screen: "Batch & Log", button: "Reprint (per item)", use: "Opens that saved customer directly in Forms PDF to regenerate forms without re-uploading the PDF.", when: "You need another printed copy or forgot a sheet." },
  { screen: "Batch & Log", button: "Approve / Remove (per item)", use: "Approves a single queued item or removes it from the queue.", when: "Handling individual items one by one." },
  { screen: "Batch & Log", button: "Export CSV", use: "Downloads the batch queue table or activity log as a CSV spreadsheet.", when: "Archiving daily branch activity." },
  { screen: "Batch & Log", button: "Clear queue / Clear log", use: "Empties the batch queue or clears the activity history.", when: "Starting a fresh day's batch." },

  // Workbook (.xlsx)
  { screen: "Workbook (.xlsx)", button: "Upload Workbook (.xlsx)", use: "Loads your real bank Excel file, detects Master/Data sheet layout, headers, and linked form formulas.", when: "First setup or switching to a new branch workbook." },
  { screen: "Workbook (.xlsx)", button: "AI Auto-Map", use: "Runs the offline Mini AI across unmapped headers, abbreviations, Urdu labels, and sample values to improve column matching.", when: "Some columns stayed unmapped after initial upload." },
  { screen: "Workbook (.xlsx)", button: "Audit Fill", use: "Checks your mapped Excel columns, value types, and linked form sheets for potential swaps or mistakes.", when: "After filling or after editing column mappings." },
  { screen: "Workbook (.xlsx)", button: "Re-study", use: "Re-scans the Excel file against your current active template and learned synonyms.", when: "You added new template fields or synonyms and want fresh mapping." },
  { screen: "Workbook (.xlsx)", button: "Fill Sheet → Preview", use: "Surgically writes checked customer values into your working workbook copy (preserving styles, formulas, and unchecked cells) and opens Forms Preview.", when: "Filling forms to inspect and print first." },
  { screen: "Workbook (.xlsx)", button: "Export Filled .xlsx", use: "Explicitly downloads the filled .xlsx Excel file when you need a saved workbook copy on disk.", when: "Saving or sharing the filled Excel file itself." },
  { screen: "Workbook (.xlsx)", button: "Learn Skip (in Audit panel)", use: "Permanently teaches the Mini Brain never to fill that specific PDF field into that Excel column header again.", when: "The audit flags a wrong column pairing." },
  { screen: "Workbook (.xlsx)", button: "Clear Value (in Audit panel)", use: "Clears a mistaken extracted value from the current customer record right from the audit warning.", when: "A wrong value got extracted into a field." },
  { screen: "Workbook (.xlsx)", button: "Open Forms PDF", use: "Switches to Forms PDF using this active workbook.", when: "Ready to preview or print the linked form sheets." },
  { screen: "Workbook (.xlsx)", button: "Expand Fields / Remove Sheet", use: "Shows formula-traced fields on a form sheet or hides an unused sheet from SheetBridge's list (never modifies the original file).", when: "Inspecting or decluttering large multi-sheet workbooks." },
  { screen: "Workbook (.xlsx)", button: "Delete Workbook (trash)", use: "Deletes only the selected saved workbook profile and its stored buffer.", when: "Removing an outdated workbook." },
  { screen: "Workbook (.xlsx)", button: "Clear all → Confirm", use: "Removes ALL saved workbooks, Master Sheet rows, batch queue, and history so you can start completely fresh.", when: "Resetting the entire workspace before fresh uploads." },

  // Forms PDF
  { screen: "Forms PDF", button: "Export as Excel Filled Form", use: "Downloads a separate filled copy of the Excel workbook (.xlsx) with the Data sheet populated and 100% formulas, forms, and logos preserved.", when: "You need the filled Excel spreadsheet itself saved to disk." },
  { screen: "Forms PDF", button: "Print Direct", use: "Sends the checked preview pages straight to your printer using the exact Excel layout shown on screen.", when: "Sending filled forms straight to your branch printer." },
  { screen: "Forms PDF", button: "Print as PDF", use: "Exports or prints the checked preview pages as a crisp multi-page PDF document matching the on-screen preview.", when: "Saving soft copies for KYC/compliance archiving." },
  { screen: "Forms PDF", button: "Full Packet", use: "Exports an organized folder containing the filled workbook and PDFs together (downloads as .zip in browser).", when: "Delivering a complete account-opening folder." },
  { screen: "Forms PDF", button: "Open in Excel", use: "Opens a filled copy directly in Microsoft Excel (keeps your master template safe; desktop mode).", when: "Reviewing or printing straight from Excel." },
  { screen: "Forms PDF", button: "Forms / All / None", use: "Quickly checks only form sheets, every sheet, or clears all sheet checkboxes.", when: "Choosing which tabs to preview or print." },
  { screen: "Forms PDF", button: "Auto-detect packet", use: "Reads the customer's extracted data to select the best matching Account Type preset automatically.", when: "Unsure which packet preset matches the customer." },
  { screen: "Forms PDF", button: "Save ticks to packet / Reset override", use: "Saves your custom checked form sheets as the default for that Account Type, or resets back to built-in rules.", when: "Tailoring form checklists to your branch's exact policy." },
  { screen: "Forms PDF", button: "All / Filled / None (per sheet fields)", use: "Chooses whether a specific form sheet exports all its slots, only filled slots, or none.", when: "Fine-tuning a single form sheet." },
  { screen: "Forms PDF", button: "Swap Joint Roles", use: "Swaps Primary and Secondary applicant slots in a joint account packet.", when: "The two holders were extracted in reverse order." },
  { screen: "Forms PDF", button: "Quick Edit / Normalize", use: "Opens inline field editing for the selected record and formats dates, CNIC dashes, and casing.", when: "Fixing a typo right before printing." },
  { screen: "Forms PDF", button: "Built-in / Excel PDF Engine", use: "Switches PDF renderer between fast built-in HTML layout and exact native Microsoft Excel PDF output.", when: "Matching exact Excel print margins and borders on Windows." },
  { screen: "Forms PDF", button: "Preview HTML / Native Excel Preview / Refresh", use: "Switches preview between instant web view and native rendered Excel print preview.", when: "Checking page breaks before printing." },
  { screen: "Forms PDF", button: "Zoom (− / +)", use: "Zooms the form preview between 50% and 125%.", when: "Inspecting fine print or checking page fit." },
  { screen: "Forms PDF", button: "Clear all applicants / Remove record", use: "Removes one saved applicant record or clears the applicant list in Forms PDF.", when: "Cleaning up completed customers." },

  // Master Sheet
  { screen: "Master Sheet", button: "Data Table / Raw Text Log tabs", use: "Switches between your structured customer spreadsheet rows and raw extracted PDF text logs.", when: "Auditing original text behind a saved row." },
  { screen: "Master Sheet", button: "Import Excel", use: "Loads rows from an existing .xlsx or .csv file into your Master Sheet register.", when: "Continuing work from an earlier register." },
  { screen: "Master Sheet", button: "Add Row", use: "Inserts a blank customer row so you can type values manually.", when: "Adding a walk-in record without a PDF." },
  { screen: "Master Sheet", button: "Copy TSV", use: "Copies visible rows as tab-separated values ready to Ctrl+V directly into Excel.", when: "Pasting rows into an open Excel spreadsheet." },
  { screen: "Master Sheet", button: "Export CSV / Export Excel", use: "Downloads the Master Sheet register as .csv or formatted .xlsx.", when: "Sharing or backing up your register." },
  { screen: "Master Sheet", button: "Column Header Sort", use: "Sorts rows ascending or descending by that column.", when: "Finding customers alphabetically or by date." },
  { screen: "Master Sheet", button: "Duplicate / Delete (per row)", use: "Creates a copy of a row or deletes that single customer row.", when: "Cloning a joint holder's shared details or removing a test entry." },
  { screen: "Master Sheet", button: "Clear sheet rows → Confirm", use: "Wipes all rows in the current Master Sheet register after confirmation.", when: "Starting a new clean register." },

  // Rules & Memory
  { screen: "Rules & Memory", button: "Field Rules / Learned Memory tabs", use: "Switches between editing template fields/regex and inspecting learned rules & blocked mappings.", when: "Customizing extraction or removing a bad learned rule." },
  { screen: "Rules & Memory", button: "Reset Defaults", use: "Restores built-in starter templates back to their factory field definitions.", when: "Recovering after accidental rule edits." },
  { screen: "Rules & Memory", button: "New Template / Delete Template", use: "Creates a fresh custom template or deletes a non-default template.", when: "Handling a different form layout or document type." },
  { screen: "Rules & Memory", button: "Add Field / Remove Field", use: "Adds a new extraction column to the active template or removes an unused one.", when: "Customizing fields manually beyond auto-synced Excel columns." },
  { screen: "Rules & Memory", button: "Forget all / Forget rule (trash)", use: "Deletes one learned PDF rule, one blocked Excel mapping, or clears all learned rules for the template.", when: "Resetting teaching after a form redesign." },

  // Windows & Offline
  { screen: "Windows & Offline", button: "Open folder", use: "Opens the portable data folder next to SheetBridge.exe (contains master/, learning/, backups/, exports/).", when: "Copying or backing up your portable desktop folder." },
  { screen: "Windows & Offline", button: "Import backup", use: "Loads a saved .json backup bundle with SHA-256 verification (also supports drag & drop).", when: "Restoring work or moving SheetBridge to another PC." },
  { screen: "Windows & Offline", button: "Export backup", use: "Downloads one verified .json file with all templates, rules, learned memory, history, and rows.", when: "Making a safe weekly offline backup." },
  { screen: "Help & Manual", button: "Print Manual", use: "Prints or saves this complete User Manual as a PDF via your browser/desktop print dialog.", when: "Keeping a desk copy for branch staff." },
];

export const HelpManualView: React.FC<HelpManualViewProps> = ({ onNavigate }) => {
  const [activeSection, setActiveSection] = useState<ManualSectionId>("quickstart");
  const [searchQuery, setSearchQuery] = useState("");
  const [screenFilter, setScreenFilter] = useState<string>("all");

  const screenNames = useMemo(() => {
    const unique = Array.from(new Set(BUTTON_GUIDE.map((b) => b.screen)));
    return unique;
  }, []);

  const filteredButtons = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return BUTTON_GUIDE.filter((entry) => {
      if (screenFilter !== "all" && entry.screen !== screenFilter) return false;
      if (!q) return true;
      return (
        entry.screen.toLowerCase().includes(q) ||
        entry.button.toLowerCase().includes(q) ||
        entry.use.toLowerCase().includes(q) ||
        entry.when.toLowerCase().includes(q)
      );
    });
  }, [searchQuery, screenFilter]);

  const filteredScreens = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return SCREEN_GUIDES;
    return SCREEN_GUIDES.filter(
      (s) =>
        s.name.toLowerCase().includes(q) ||
        s.summary.toLowerCase().includes(q) ||
        s.highlights.some((h) => h.toLowerCase().includes(q))
    );
  }, [searchQuery]);

  const filteredSteps = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return QUICK_START_STEPS;
    return QUICK_START_STEPS.filter(
      (st) =>
        st.title.toLowerCase().includes(q) ||
        st.details.some((d) => d.toLowerCase().includes(q)) ||
        st.tip.toLowerCase().includes(q)
    );
  }, [searchQuery]);

  const jumpTo = (id: ManualSectionId) => {
    setActiveSection(id);
    const el = document.getElementById(`manual-${id}`);
    if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
  };

  return (
    <div className="space-y-5">
      {/* Header Banner */}
      <div className="bg-white border border-[#E2E8F0] rounded-lg p-5 flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="flex items-start gap-3.5 min-w-0">
          <div className="w-10 h-10 rounded-md bg-[#EDF7F2] text-[#0C6B41] flex items-center justify-center shrink-0">
            <BookOpen className="w-5 h-5" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h2 className="text-base font-semibold text-[#0F172A]">
              SheetBridge User Manual &amp; Complete Button Guide
            </h2>
            <p className="mt-1 text-xs text-[#475569] leading-relaxed max-w-2xl">
              Step-by-step instructions for every screen, every button explained in plain language, and how the offline Mini Brain protects your Excel workbooks. Hover over any button anywhere in the app to see an instant explanation.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0 print:hidden">
          <div className="relative">
            <Search
              className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2"
              aria-hidden="true"
            />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Search guide or button..."
              aria-label="Search user manual and button guide"
              className="pl-8 pr-3 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded-md w-56 focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
            />
          </div>
          <button
            type="button"
            onClick={() => window.print()}
            title="Print or save this complete User Manual as a PDF copy for desk staff"
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F1F5F9] transition-colors whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" aria-hidden="true" />
            Print Manual
          </button>
        </div>
      </div>

      {/* Main Layout: Sticky TOC + Full Manual Content */}
      <div className="grid grid-cols-1 lg:grid-cols-[230px_1fr] gap-5 items-start">
        {/* Section Index */}
        <nav
          aria-label="User manual sections"
          className="bg-white border border-[#E2E8F0] rounded-lg p-2 space-y-0.5 lg:sticky lg:top-4 print:hidden"
        >
          {SECTION_NAV.map((sec) => {
            const Icon = sec.icon;
            const active = activeSection === sec.id;
            return (
              <button
                key={sec.id}
                type="button"
                onClick={() => jumpTo(sec.id)}
                title={`Jump to ${sec.label} section of the User Manual`}
                className={`w-full flex items-center gap-2.5 px-3 py-2 text-xs rounded-md transition-colors text-left ${
                  active
                    ? "bg-[#EDF7F2] text-[#0C6B41] font-semibold"
                    : "text-[#475569] hover:bg-[#F1F5F9] hover:text-[#0F172A] font-medium"
                }`}
              >
                <Icon className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                <span className="truncate">{sec.label}</span>
              </button>
            );
          })}

          <div className="mt-2 pt-2 border-t border-[#ECEFF4] px-3 py-2 text-[11px] text-[#64748B] leading-snug">
            <strong className="text-[#0F172A] block mb-0.5">Live Hover Help</strong>
            Pause your mouse over any button in the app to see a popup explaining its exact use.
          </div>
        </nav>

        {/* Manual Body */}
        <div className="space-y-5 min-w-0">
          {/* 1. Quick Start Step-by-Step */}
          <section
            id="manual-quickstart"
            className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden scroll-mt-4"
          >
            <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex items-center gap-2.5 bg-[#FAFBFD]">
              <CheckCircle2 className="w-4 h-4 text-[#0C6B41]" aria-hidden="true" />
              <h3 className="text-sm font-semibold text-[#0F172A]">
                1. Step-by-Step Complete Workflow (Start to Finish)
              </h3>
            </div>
            <div className="divide-y divide-[#ECEFF4]">
              {filteredSteps.map((item) => (
                <div key={item.step} className="p-5 flex flex-col sm:flex-row gap-4">
                  <div className="w-8 h-8 rounded-full bg-[#0C6B41] text-white text-xs font-semibold flex items-center justify-center shrink-0">
                    {item.step}
                  </div>
                  <div className="flex-1 min-w-0 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <h4 className="text-sm font-semibold text-[#0F172A]">
                        {item.title}
                      </h4>
                      {item.view && item.actionLabel && (
                        <button
                          type="button"
                          onClick={() => onNavigate(item.view!)}
                          title={`Go directly to ${item.actionLabel} to perform step ${item.step}`}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#0C6B41] bg-[#EDF7F2] border border-[#CBEAD9] rounded hover:bg-[#DCFCE7] transition-colors whitespace-nowrap print:hidden"
                        >
                          {item.actionLabel}
                          <ArrowRight className="w-3 h-3" aria-hidden="true" />
                        </button>
                      )}
                    </div>
                    <ul className="space-y-1 text-xs text-[#334155] list-disc list-inside leading-relaxed">
                      {item.details.map((line, i) => (
                        <li key={i}>{line}</li>
                      ))}
                    </ul>
                    <p className="text-[11px] text-[#0F172A] bg-[#F8FAFC] border border-[#E2E8F0] rounded-md px-3 py-2">
                      <strong className="text-[#0C6B41]">Tip:</strong> {item.tip}
                    </p>
                  </div>
                </div>
              ))}
              {filteredSteps.length === 0 && (
                <p className="p-5 text-xs text-[#64748B]">
                  No quick-start steps match &ldquo;{searchQuery}&rdquo;.
                </p>
              )}
            </div>
          </section>

          {/* 2. Screen-by-Screen Guide */}
          <section
            id="manual-screens"
            className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden scroll-mt-4"
          >
            <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex items-center gap-2.5 bg-[#FAFBFD]">
              <Layers className="w-4 h-4 text-[#0C6B41]" aria-hidden="true" />
              <h3 className="text-sm font-semibold text-[#0F172A]">
                2. Every Screen Explained
              </h3>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 divide-y md:divide-y-0 md:gap-px bg-[#ECEFF4]">
              {filteredScreens.map((sc) => {
                const Icon = sc.icon;
                return (
                  <div key={sc.id} className="bg-white p-5 space-y-2.5">
                    <div className="flex items-center justify-between gap-2">
                      <div className="flex items-center gap-2 min-w-0">
                        <Icon className="w-4 h-4 text-[#0C6B41] shrink-0" aria-hidden="true" />
                        <h4 className="text-sm font-semibold text-[#0F172A] truncate">
                          {sc.name}
                        </h4>
                      </div>
                      <button
                        type="button"
                        onClick={() => onNavigate(sc.id)}
                        title={`Open the ${sc.name} screen now`}
                        className="text-[11px] font-medium text-[#0C6B41] hover:underline whitespace-nowrap print:hidden"
                      >
                        Open →
                      </button>
                    </div>
                    <p className="text-xs text-[#475569] leading-relaxed">{sc.summary}</p>
                    <ul className="space-y-1 text-[11px] text-[#334155] list-disc list-inside leading-relaxed">
                      {sc.highlights.map((h, i) => (
                        <li key={i}>{h}</li>
                      ))}
                    </ul>
                  </div>
                );
              })}
            </div>
            {filteredScreens.length === 0 && (
              <p className="p-5 text-xs text-[#64748B]">
                No screens match &ldquo;{searchQuery}&rdquo;.
              </p>
            )}
          </section>

          {/* 3. Every Button Reference Table */}
          <section
            id="manual-buttons"
            className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden scroll-mt-4"
          >
            <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-3 bg-[#FAFBFD]">
              <div className="flex items-center gap-2.5">
                <HelpCircle className="w-4 h-4 text-[#0C6B41]" aria-hidden="true" />
                <h3 className="text-sm font-semibold text-[#0F172A]">
                  3. Every Button Explained ({filteredButtons.length})
                </h3>
              </div>
              <select
                value={screenFilter}
                onChange={(e) => setScreenFilter(e.target.value)}
                aria-label="Filter button guide by screen"
                className="px-2.5 py-1 text-xs bg-white border border-[#CBD5E1] rounded-md print:hidden"
              >
                <option value="all">All screens</option>
                {screenNames.map((name) => (
                  <option key={name} value={name}>
                    {name}
                  </option>
                ))}
              </select>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-[#FAFBFD] border-b border-[#ECEFF4] text-[#64748B]">
                  <tr>
                    <th className="px-4 py-2.5 font-medium w-40">Screen</th>
                    <th className="px-4 py-2.5 font-medium w-52">Button</th>
                    <th className="px-4 py-2.5 font-medium">What it does</th>
                    <th className="px-4 py-2.5 font-medium w-56">When to use it</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F1F5F9]">
                  {filteredButtons.map((b, i) => (
                    <tr key={`${b.screen}-${b.button}-${i}`} className="hover:bg-[#FAFBFD] align-top">
                      <td className="px-4 py-2.5 text-[#475569] font-medium whitespace-nowrap">
                        {b.screen}
                      </td>
                      <td className="px-4 py-2.5 font-semibold text-[#0F172A]">
                        {b.button}
                      </td>
                      <td className="px-4 py-2.5 text-[#334155] leading-relaxed">
                        {b.use}
                      </td>
                      <td className="px-4 py-2.5 text-[#64748B] leading-relaxed">
                        {b.when}
                      </td>
                    </tr>
                  ))}
                  {filteredButtons.length === 0 && (
                    <tr>
                      <td colSpan={4} className="px-4 py-6 text-center text-[#64748B]">
                        No buttons match &ldquo;{searchQuery}&rdquo;.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </section>

          {/* 4. Offline Mini Brain & Safeguards */}
          <section
            id="manual-brain"
            className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden scroll-mt-4"
          >
            <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex items-center gap-2.5 bg-[#FAFBFD]">
              <Brain className="w-4 h-4 text-[#0C6B41]" aria-hidden="true" />
              <h3 className="text-sm font-semibold text-[#0F172A]">
                4. Offline Mini Brain &amp; Automatic Error Safeguards
              </h3>
            </div>
            <div className="p-5 grid grid-cols-1 md:grid-cols-2 gap-4 text-xs text-[#334155]">
              <div className="p-3.5 border border-[#E2E8F0] rounded-md space-y-1">
                <h4 className="font-semibold text-[#0F172A]">100% Offline Expert Engine</h4>
                <p className="leading-relaxed">
                  Every step — PDF reading, Urdu/English label matching, synonym memory, Excel analysis, auditing, and file export — runs completely locally on your PC. Zero data ever leaves your device.
                </p>
              </div>
              <div className="p-3.5 border border-[#E2E8F0] rounded-md space-y-1">
                <h4 className="font-semibold text-[#0F172A]">Name vs Account Title vs Business Name</h4>
                <p className="leading-relaxed">
                  Understands subtle banking differences: &ldquo;Name&rdquo; / &ldquo;Applicant Name&rdquo; maps to <strong>Name as per CNIC</strong>, while &ldquo;Title&rdquo; / &ldquo;Account Title&rdquo; maps to <strong>Title of Account</strong> — and blocks business/firm names from slipping into personal name cells.
                </p>
              </div>
              <div className="p-3.5 border border-[#E2E8F0] rounded-md space-y-1">
                <h4 className="font-semibold text-[#0F172A]">Formula, Label &amp; Footer Protection</h4>
                <p className="leading-relaxed">
                  Never overwrites Excel formula cells, label cells (like overwriting a &ldquo;CNIC&rdquo; label with a city), separator cells (&ldquo;:&rdquo;), or footer/disclaimer banners such as &ldquo;FOR BANK USE ONLY&rdquo; or &ldquo;DECLARATION&rdquo;.
                </p>
              </div>
              <div className="p-3.5 border border-[#E2E8F0] rounded-md space-y-1">
                <h4 className="font-semibold text-[#0F172A]">Strict Blank &amp; Gender Policy</h4>
                <p className="leading-relaxed">
                  Missing fields stay blank instead of being guessed. <strong>Gender</strong> is ONLY filled when explicitly present on the PDF scan — it is never guessed from CNIC digits or names.
                </p>
              </div>
              <div className="p-3.5 border border-[#E2E8F0] rounded-md space-y-1">
                <h4 className="font-semibold text-[#0F172A]">Dynamic Excel Columns (Not Limited to 45)</h4>
                <p className="leading-relaxed">
                  The starter template lists 45 common banking fields, but when you upload any Excel file with 60, 80, or 120 columns/labels, SheetBridge automatically adds those extra Excel headers to the extraction search.
                </p>
              </div>
              <div className="p-3.5 border border-[#E2E8F0] rounded-md space-y-1">
                <h4 className="font-semibold text-[#0F172A]">Account Opening vs Account Number</h4>
                <p className="leading-relaxed">
                  Blocks Account Opening Date, Status, Category, Mode, Mandate, Branch, IBAN, SWIFT, and NTN labels from ever being filled into Account Number (and vice versa).
                </p>
              </div>
            </div>
          </section>

          {/* 5. Addresses & Date Formats */}
          <section
            id="manual-dates"
            className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden scroll-mt-4"
          >
            <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex items-center gap-2.5 bg-[#FAFBFD]">
              <ShieldCheck className="w-4 h-4 text-[#0C6B41]" aria-hidden="true" />
              <h3 className="text-sm font-semibold text-[#0F172A]">
                5. Address Separation &amp; Supported Date Formats
              </h3>
            </div>
            <div className="p-5 grid grid-cols-1 md:grid-cols-2 gap-5 text-xs text-[#334155]">
              <div className="space-y-2">
                <h4 className="font-semibold text-[#0F172A]">Address &amp; Business Address Never Mix</h4>
                <ul className="space-y-1 list-disc list-inside leading-relaxed">
                  <li><strong>Present / Residential / Current / Mailing Address</strong> stays separate from <strong>Permanent / Home Address</strong>.</li>
                  <li><strong>Business Address, Bus. Address, Workplace Address, Office Address, Employer Address, Address of Employer, Shop/Company/Branch Address</strong> are blocked from filling Present or Permanent Address cells (and vice versa).</li>
                  <li><strong>Address Line 1 / Line 2</strong> splitting applies only to Present Address (or unqualified Address) and never hijacks Business or Permanent Address lines.</li>
                </ul>
              </div>
              <div className="space-y-2">
                <h4 className="font-semibold text-[#0F172A]">All Supported Date &amp; ID Labels</h4>
                <ul className="space-y-1 list-disc list-inside leading-relaxed">
                  <li><strong>CNIC Dates:</strong> CNIC Issue Date, CNIC Issue, DOI, CNIC Expiry Date, CNIC Exp, CNIC Valid Upto, CNIC Validity, DOE, and <code className="font-mono bg-[#F1F5F9] px-1 rounded">LIFETIME</code> expiry.</li>
                  <li><strong>DOB &amp; CIF:</strong> DOB, D.O.B, D.O.B., Date of Birth, CIF, CIF No, Customer ID — protected so DOI/DOE/POB never overwrite Date of Birth.</li>
                  <li><strong>Formats accepted:</strong> <code className="font-mono bg-[#F1F5F9] px-1 rounded">DD-MM-YYYY</code>, <code className="font-mono bg-[#F1F5F9] px-1 rounded">DD/MM/YYYY</code>, <code className="font-mono bg-[#F1F5F9] px-1 rounded">DD.MM.YYYY</code>, <code className="font-mono bg-[#F1F5F9] px-1 rounded">YYYY-MM-DD</code>, <code className="font-mono bg-[#F1F5F9] px-1 rounded">DD-MMM-YYYY</code>, <code className="font-mono bg-[#F1F5F9] px-1 rounded">DD-MMM-YY</code>, <code className="font-mono bg-[#F1F5F9] px-1 rounded">DDMMYYYY</code>, <code className="font-mono bg-[#F1F5F9] px-1 rounded">YYYYMMDD</code>, Urdu month dates, and Excel serial numbers.</li>
                </ul>
              </div>
            </div>
          </section>

          {/* 6. Keyboard Shortcuts & Troubleshooting */}
          <section
            id="manual-shortcuts"
            className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden scroll-mt-4"
          >
            <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex items-center gap-2.5 bg-[#FAFBFD]">
              <Keyboard className="w-4 h-4 text-[#0C6B41]" aria-hidden="true" />
              <h3 className="text-sm font-semibold text-[#0F172A]">
                6. Keyboard Shortcuts &amp; Troubleshooting FAQ
              </h3>
            </div>
            <div className="p-5 space-y-5">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-x-8 gap-y-2 text-xs">
                {[
                  { keys: "Ctrl + 1 – 8", desc: "Switch between workspace screens (8 opens Help & Manual)" },
                  { keys: "Ctrl + S", desc: "Export Master Sheet to Excel (.xlsx)" },
                  { keys: "Ctrl + Enter", desc: "Approve current customer in Extract PDF" },
                  { keys: "Alt + ← / →", desc: "Previous / next PDF in your batch queue" },
                  { keys: "Escape", desc: "Close open drawers, tooltips, or modals" },
                ].map((s) => (
                  <div
                    key={s.keys}
                    className="flex items-center justify-between gap-3 py-1.5 border-b border-[#F1F5F9]"
                  >
                    <span className="text-[#475569]">{s.desc}</span>
                    <kbd className="px-2 py-0.5 text-[11px] font-mono font-medium text-[#0F172A] bg-[#F1F5F9] border border-[#E2E8F0] rounded whitespace-nowrap">
                      {s.keys}
                    </kbd>
                  </div>
                ))}
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
                <div className="p-3.5 bg-[#FAFBFD] border border-[#E2E8F0] rounded-md space-y-1">
                  <p className="font-semibold text-[#0F172A] flex items-center gap-1.5">
                    <AlertCircle className="w-3.5 h-3.5 text-[#B45309]" aria-hidden="true" />
                    A field came out blank in Excel?
                  </p>
                  <p className="text-[#475569] leading-relaxed">
                    Check that the field&apos;s checkbox is ticked in Extract PDF, verify the column is mapped in Workbook (.xlsx), and make sure the PDF value passes type validation (e.g., 13 digits for CNIC, valid date for issue/expiry).
                  </p>
                </div>
                <div className="p-3.5 bg-[#FAFBFD] border border-[#E2E8F0] rounded-md space-y-1">
                  <p className="font-semibold text-[#0F172A] flex items-center gap-1.5">
                    <AlertCircle className="w-3.5 h-3.5 text-[#B45309]" aria-hidden="true" />
                    My PDF is a scanned photo with no selectable text
                  </p>
                  <p className="text-[#475569] leading-relaxed">
                    SheetBridge flags scanned image PDFs clearly. Always review each extracted value side-by-side in Page view, use Draw Box / Pick to capture exact fields, and check AI Check before approving.
                  </p>
                </div>
                <div className="p-3.5 bg-[#FAFBFD] border border-[#E2E8F0] rounded-md space-y-1">
                  <p className="font-semibold text-[#0F172A] flex items-center gap-1.5">
                    <AlertCircle className="w-3.5 h-3.5 text-[#B45309]" aria-hidden="true" />
                    Wrong column got mapped to a field?
                  </p>
                  <p className="text-[#475569] leading-relaxed">
                    Open Workbook (.xlsx), click Audit Fill, and press Learn Skip on that warning — or adjust the column mapping manually. The Mini Brain remembers your choice on all future uploads.
                  </p>
                </div>
                <div className="p-3.5 bg-[#FAFBFD] border border-[#E2E8F0] rounded-md space-y-1">
                  <p className="font-semibold text-[#0F172A] flex items-center gap-1.5">
                    <AlertCircle className="w-3.5 h-3.5 text-[#B45309]" aria-hidden="true" />
                    Want to wipe everything and start fresh?
                  </p>
                  <p className="text-[#475569] leading-relaxed">
                    First export a .json backup in Windows &amp; Offline if you want to keep anything. Then go to Workbook (.xlsx) and click Clear all → Confirm.
                  </p>
                </div>
              </div>
            </div>
          </section>
        </div>
      </div>
    </div>
  );
};
