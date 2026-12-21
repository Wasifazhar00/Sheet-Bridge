/**
 * Utilities for accurate offline Urdu, English, and side-by-side bilingual PDF text processing.
 * Handles Arabic Presentation Forms, Eastern Arabic-Indic/Persian digits, bidi marks,
 * Urdu character variant unification, and script detection.
 */

const URDU_RANGE_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;
const LATIN_RANGE_RE = /[A-Za-z]/;
const BIDI_CONTROL_RE = /[\u200E\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g;
const HARAKAT_RE = /[\u064B-\u065F\u0670\u06D6-\u06ED]/g;

const PERSIAN_ARABIC_DIGITS: Record<string, string> = {
  "۰": "0",
  "۱": "1",
  "۲": "2",
  "۳": "3",
  "۴": "4",
  "۵": "5",
  "۶": "6",
  "۷": "7",
  "۸": "8",
  "۹": "9",
  "٠": "0",
  "١": "1",
  "٢": "2",
  "٣": "3",
  "٤": "4",
  "٥": "5",
  "٦": "6",
  "٧": "7",
  "٨": "8",
  "٩": "9",
};

export type ScriptKind = "english" | "urdu" | "bilingual";

export function hasUrdu(text: string): boolean {
  return URDU_RANGE_RE.test(text);
}

export function hasLatin(text: string): boolean {
  return LATIN_RANGE_RE.test(text);
}

export function detectScript(text: string): ScriptKind {
  const urduMatches = text.match(/[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]/g);
  const latinMatches = text.match(/[A-Za-z]/g);
  const u = urduMatches?.length ?? 0;
  const l = latinMatches?.length ?? 0;
  if (u >= 3 && l >= 3) return "bilingual";
  if (u > 0 && l === 0) return "urdu";
  if (u >= 5 && l < 3) return "urdu";
  return "english";
}

export function convertUrduDigitsToAscii(text: string): string {
  return text.replace(/[۰-۹٠-٩]/g, (d) => PERSIAN_ARABIC_DIGITS[d] ?? d);
}

/**
 * Normalizes PDF-extracted Urdu/Arabic/English text while keeping it readable for users & Excel.
 * - NFKC collapses Arabic Presentation Forms (U+FB50–U+FEFF) back into canonical Urdu Unicode.
 * - Strips invisible bidi control characters.
 * - Converts Urdu/Arabic-Indic numerals to ASCII digits for reliable math & Excel SUM().
 * - Standardizes common Arabic/Urdu punctuation & letter variants.
 */
export function normalizeUrduText(raw: string): string {
  if (!raw) return "";
  let s = raw.normalize("NFKC").replace(BIDI_CONTROL_RE, "");

  // Normalize common Arabic keyboard variants into standard Urdu code points
  s = s
    .replace(/\u0643/g, "\u06A9") // Arabic Kaf -> Urdu Kaf (ک)
    .replace(/\u064A/g, "\u06CC") // Arabic Yeh -> Urdu Yeh (ی)
    .replace(/\u0649/g, "\u06CC") // Alef Maksura -> Urdu Yeh (ی)
    .replace(/\u0647/g, "\u06C1") // Arabic Heh -> Urdu Heh Goal (ہ)
    .replace(/\u0629/g, "\u06C3") // Teh Marbuta -> Urdu Teh Marbuta Goal (ۃ)
    .replace(/\u0640/g, ""); // Tatweel/kashida

  // Convert numerals & separators for consistent Excel export
  s = convertUrduDigitsToAscii(s)
    .replace(/\u066B/g, ".") // Arabic decimal separator
    .replace(/\u066C/g, ",") // Arabic thousands separator
    .replace(/\uFF1A/g, ":") // Full-width colon
    .replace(/\u060C/g, ","); // Arabic comma -> comma (preserve readability in CSV/Excel)

  return s.replace(/\s+/g, " ").trim();
}

/**
 * Aggressive canonical form strictly for matching Urdu/English anchor keywords.
 * Removes diacritics, collapses yeh/heh/alef variants, and unifies spacing.
 */
export function normalizeForMatching(raw: string): string {
  return normalizeUrduText(raw)
    .replace(HARAKAT_RE, "")
    .replace(/\u200C/g, " ") // ZWNJ treated as soft word break during matching
    .replace(/[\u0622\u0623\u0625\u0671]/g, "\u0627") // Alef variants -> ا
    .replace(/\u06D2/g, "\u06CC") // Bari Yeh (ے) -> ی for fuzzy matching
    .replace(/[\u06BE\u06C1\u06C2\u06C3]/g, "\u06C1") // Heh variants -> ہ
    .replace(/\u0624/g, "\u0648") // Waw with hamza -> و
    .replace(/\u0626/g, "\u06CC") // Yeh with hamza -> ی
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Returns true if a string contains a reversed Urdu pair like "12345 : انوائس نمبر"
 * (common when PDF generators output RTL glyphs left-to-right).
 */
export function looksLikeReversedUrduLine(text: string): boolean {
  if (!hasUrdu(text)) return false;
  // Matches: <value without urdu or short> : <urdu label>
  return /^[^\u0600-\u06FF]{1,40}\s*[:\-]\s*[\u0600-\u06FF]/.test(text.trim());
}

/**
 * Strips leading/trailing opposite-script labels that sometimes cling to values in tight forms.
 */
export function cleanBilingualEdge(value: string): string {
  return value
    .replace(/^[\s:|\-#=۔،,]+/, "")
    .replace(/[\s:|\-#=۔،,]+$/, "")
    .replace(/\s{2,}/g, " ")
    .trim();
}

/**
 * Detects mojibake / legacy non-Unicode glyph runs (common in bank/government PDFs
 * that embed custom Urdu subtitle fonts mapped to Greek/Armenian/Coptic code points
 * like "ϡέΎϓ Ύ̯ فϧϟϭϬ̯ Պϧ΅Ύ̯΍" instead of standard Unicode U+0600–U+06FF).
 */
const LEGACY_GLYPH_RE = /[\u0370-\u03FF\u0400-\u052F\u0530-\u058F\u02B0-\u02FF]/g;

export function isCorruptedGlyphNoise(text: string): boolean {
  const compact = text.replace(/[\s()[\]{},.\-:;/|]+/g, "");
  if (!compact) return false;
  const legacyMatches = compact.match(LEGACY_GLYPH_RE);
  const legacyCount = legacyMatches?.length ?? 0;
  if (legacyCount === 0) return false;
  // Pure or heavily legacy-encoded line (e.g. subtitle below an English label)
  return legacyCount >= 2 || legacyCount / compact.length >= 0.25;
}

/**
 * Removes inline corrupted legacy-Urdu parenthetical subtitles while leaving
 * clean English text and real canonical Urdu Unicode untouched.
 */
export function stripCorruptedGlyphs(text: string): string {
  if (!text) return "";
  if (!LEGACY_GLYPH_RE.test(text)) return text;
  LEGACY_GLYPH_RE.lastIndex = 0;
  return text
    .replace(/\([^()]*[\u0370-\u03FF\u0400-\u052F\u0530-\u058F][^()]*\)/g, " ")
    .replace(/[^\x20-\x7E\u0600-\u06FF\u0750-\u077F\u200C\u2013\u2014\u2019]+/g, " ")
    .replace(/\(\s*\)/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

