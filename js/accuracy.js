// How much of a page AI read right, measured the way OCR research does it (CER, character error rate): the fewest
// characters to change, add or remove to get from AI's text to the correct text, over the length of the correct text.
// Spaces and line breaks do not count, as Thai has no fixed place for them.
import { fixThai } from './thai.js';

const NOTE = /\[(?:คำเตือน|อ่านไม่ออก|รูปภาพ)[^\]]*\]/g; // the app's own notes inside AI's text (OCR_PROMPT)
// one spelling for what looks the same on paper: "เเ" typed as two letters, sara am in two parts
const letters = s => [...fixThai(s.normalize('NFC')).replace(/เเ/g, 'แ').replace(/\s/g, '')];

export function compare(truth, got) {
  const a = letters(truth), b = letters(got.replace(NOTE, ''));
  let row = b.map((_, j) => j + 1); // edit distance, one row at a time
  a.forEach((ch, i) => {
    let left = i + 1, diag = i;
    row = row.map((up, j) => {
      left = Math.min(up + 1, left + 1, diag + (ch !== b[j]));
      diag = up;
      return left;
    });
  });
  const errors = b.length ? row.at(-1) : a.length;
  return { errors, length: a.length, percent: a.length ? Math.max(0, 1 - errors / a.length) * 100 : 0 };
}
