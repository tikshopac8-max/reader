// Repairs Thai text extracted from PDFs and scores how garbled it still is.

// Many Thai fonts emit shifted vowels/tone marks as Private Use Area codes U+F700–U+F71A.
const PUA = [0x0E10, 0x0E34, 0x0E35, 0x0E36, 0x0E37, 0x0E48, 0x0E49, 0x0E4A, 0x0E4B, 0x0E4C,
  0x0E48, 0x0E49, 0x0E4A, 0x0E4B, 0x0E4C, 0x0E0D, 0x0E31, 0x0E4D, 0x0E47, 0x0E48, 0x0E49,
  0x0E4A, 0x0E4B, 0x0E4C, 0x0E38, 0x0E39, 0x0E3A];

const BASE = '[\\u0E01-\\u0E30\\u0E32\\u0E33\\u0E40-\\u0E46]'; // letters, no digits: "๑ ๒ ๓" lists must stay apart
const MARK = '[\\u0E31\\u0E34-\\u0E3A\\u0E47-\\u0E4E]';
const TOKEN = `(?:${BASE}${MARK}*|${MARK}+)`;
// 3+ single-letter tokens separated by single spaces, e.g. "ก า ร" → "การ"
const SPACED = new RegExp(`(?<![\\u0E00-\\u0E7F])${TOKEN}(?: ${TOKEN}){2,}(?![\\u0E00-\\u0E7F])`, 'g');
const FLOATING = /(?<![ก-ฮัิ-ฺ็-๎])[ัิ-ฺ็-๎]/g;
// leftover PUA, replacement char, C1 controls, Latin-1 letters (Thai TIS-620 bytes read as Latin-1).
// Not counted: U+F000–F0FF (Symbol/Wingdings bullets and boxes from Word) and Latin-1 symbols such as ° © · × ½.
const ALIEN = /[\uFFFD\uE000-\uEFFF\uF100-\uF8FF\u0080-\u009F\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u00FF]/g;
// Word's Symbol/Wingdings bullets and boxes, as the characters they draw
const SYMBOL = { '\uF0B7': '•', '\uF0A7': '▪', '\uF0A8': '☐', '\uF06E': '■', '\uF076': '❖', '\uF0D8': '➢', '\uF0FC': '✓' };

export function fixThai(s) {
  return s
    .replace(/[\uF700-\uF71A]/g, c => String.fromCharCode(PUA[c.charCodeAt(0) - 0xF700]))
    .replace(/[\uF06E\uF076\uF0A7\uF0A8\uF0B7\uF0D8\uF0FC]/g, c => SYMBOL[c])
    .replace(/([่-๋]?)ํ([่-๋]?)า/g, '$1$2ำ')
    .replace(SPACED, m => m.replace(/ /g, ''))
    .replace(/(?<=[ก-ฮะ-ฺ็-๎]) (?=[ะ-ฺๅ็-๎])/g, ''); // "ประจ ำ" → "ประจำ"
}

export function brokenRatio(s) {
  const n = s.replace(/\s/g, '').length;
  if (!n) return 1;
  return ((s.match(FLOATING) || []).length + (s.match(ALIEN) || []).length) / n;
}

// True when the text layer cannot be trusted: empty, garbled, or holding unmapped glyphs.
// NUL / U+FFFD = a glyph the PDF could not map to a character (often a tone mark): one is enough to misread a word.
// A short clean page is trusted; whether a page is really a scan is decided from its images (convert.js).
export function needsOcr(s) {
  return /[\u0000\uFFFD]/.test(s) || brokenRatio(s) > 0.05;
}
