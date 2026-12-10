// Tìm các tham chiếu ô/vùng trong công thức đang gõ để tô viền màu trên lưới (như Excel)
import { parseRef, type Range } from '../core/address';

/** màu viền theo thứ tự xuất hiện (giống thứ tự màu của Excel: xanh dương, đỏ, tím, xanh lá…) */
export const REF_COLORS = ['#1F6FD1', '#D9342B', '#8A3FC7', '#1E8E3E', '#C55A11', '#0F8C8C', '#B8860B', '#D6336C'];

export interface FormulaRef { start: number; end: number; sheet: string | null; range: Range; text: string; color: string }

const REF_RE = /"(?:[^"]|"")*"|(?:('(?:[^']|'')+'|[A-Za-z_À-ỹ][\w.À-ỹ]*)!)?(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})/g;

/** các tham chiếu trong công thức (bỏ qua chuỗi trong ngoặc kép, tên hàm, sổ ngoài [n]); cùng tham chiếu → cùng màu */
export function formulaRefs(f: string): FormulaRef[] {
  if (!f.startsWith('=')) return [];
  const out: FormulaRef[] = [];
  const colorOf = new Map<string, string>();
  let m: RegExpExecArray | null;
  REF_RE.lastIndex = 0;
  while ((m = REF_RE.exec(f))) {
    if (m[0][0] === '"') continue;
    const start = m.index, end = start + m[0].length;
    const prev = f[start - 1] ?? '', next = f[end] ?? '';
    // phải đứng riêng: không dính vào tên (TAX2023, LOG10(, Sheet1!…), không phải sổ ngoài
    if (/[A-Za-z0-9_.$À-ỹ\]!:]/.test(prev) || /[A-Za-z0-9_(.!À-ỹ]/.test(next) || (next === ':' && !m[2].includes(':'))) continue;
    let sheet: string | null = null;
    if (m[1]) {
      sheet = m[1][0] === "'" ? m[1].slice(1, -1).replace(/''/g, "'") : m[1];
      if (/^\[/.test(sheet)) continue;
    }
    const range = parseRef(m[2]);
    if (!range) continue;
    const key = (sheet ?? '').toLowerCase() + '!' + m[2].replace(/\$/g, '').toUpperCase();
    if (!colorOf.has(key)) colorOf.set(key, REF_COLORS[colorOf.size % REF_COLORS.length]);
    out.push({ start, end, sheet, range, text: m[0], color: colorOf.get(key)! });
  }
  return out;
}
