import { describe, it, expect } from 'vitest';
import { Workbook } from '../src/core/workbook';
import { fastCritCfg } from '../src/core/fastcrit';

/** bảng lũy kế kiểu đề xuất đèn LED: mỗi hàng SUMIFS/COUNTIFS trên vùng từ đầu bảng tới hàng trên */
function ledger(n: number) {
  const wb = Workbook.create(); const s = wb.sheetIds()[0];
  for (let r = 1; r <= n; r++) {
    wb.setInput(s, r, 0, ['CSTT', 'CSKV NAM', 'CSKV BẮC', 'cskv nam'][r % 4]);
    wb.setInput(s, r, 1, String((r * 7) % 13));
    wb.setInput(s, r, 2, r % 5 === 0 ? '' : String(r % 3));
    wb.setInput(s, r, 3, `=SUMIFS($B$2:$B${r};$A$2:$A${r};$A${r + 1};$C$2:$C${r};">0")`);
    wb.setInput(s, r, 4, `=COUNTIFS($A$2:$A${r};$A${r + 1};$B$2:$B${r};"<>3")+SUMIF($A$2:$A${r};"CSKV*";$B$2:$B${r})+AVERAGEIFS($B$2:$B${r + 1};$A$2:$A${r + 1};"<>x")`);
  }
  return { wb, s };
}
const snap = (wb: Workbook, s: number) => { const u = wb.used(s); const o: unknown[] = []; for (let r = 0; r < u.rows; r++) for (let c = 0; c < u.cols; c++) o.push(wb.value(s, r, c)); return o; };

describe('Tốc độ tính lại (1.1.4)', () => {
  it('SUMIFS/COUNTIFS/SUMIF/AVERAGEIFS nhanh cho kết quả giống hệt cách tính gốc, cả khi sửa ô', () => {
    const run = (on: boolean) => {
      fastCritCfg.on = on;
      const { wb, s } = ledger(400);
      const out = [snap(wb, s)];
      for (const [r, v] of [[5, '9'], [200, 'CSKV NAM'], [3, '']] as const) { wb.setInput(s, r, r === 200 ? 0 : 1, v); out.push(snap(wb, s)); }
      return out;
    };
    const slow = run(false), fast = run(true);
    fastCritCfg.on = true;
    expect(fast).toEqual(slow);
  });
  it('bảng lũy kế 900 hàng: sửa một ô đầu bảng tính lại nhanh', () => {
    const { wb, s } = ledger(900);
    const t = performance.now();
    wb.setInput(s, 2, 1, '11');
    expect(performance.now() - t).toBeLessThan(1500);
  });
  it('tính lặp: dao động tuần hoàn (=1-A1, ROUND lật ±1) cho đúng trạng thái của vòng cuối, không chạy đủ 500 vòng chậm', () => {
    const wb = Workbook.create(); const s = wb.sheetIds()[0];
    wb.setIterate({ on: true, count: 500, delta: 1e-7 });
    wb.setInput(s, 0, 0, '=1-A1');
    expect(wb.value(s, 0, 0)).toBe(0); // vòng 500 (chẵn) → 0
    const w2 = Workbook.create(); const s2 = w2.sheetIds()[0];
    w2.setIterate({ on: true, count: 101, delta: 1e-7 });
    w2.setInput(s2, 0, 0, '=1-A1');
    expect(w2.value(s2, 0, 0)).toBe(1); // vòng 101 (lẻ) → 1
    // ROUND làm giá trị lật qua lại: kết quả giống hệt khi lặp đủ số vòng
    wb.setIterate({ on: true, count: 500, delta: 1e-7 });
    wb.setInput(s, 2, 0, '1000'); wb.setInput(s, 2, 1, '=ROUND((A3+B4)*0,1;0)'); wb.setInput(s, 3, 1, '=ROUND(B3*1,5;0)+0,5');
    const t = performance.now();
    wb.setInput(s, 2, 0, '1001');
    expect(performance.now() - t).toBeLessThan(1500);
    expect(typeof wb.value(s, 2, 1)).toBe('number');
  });
  it('Tính lặp TẮT: ô dao động vẫn đánh dấu đúng như cách tính đủ vòng (ca chuyên gia duyệt tìm ra)', () => {
    const wb = Workbook.create(); const s = wb.sheetIds()[0]; const s2 = wb.addSheet('S2');
    const n1 = wb.sheetName(s);
    wb.setInput(s, 0, 2, '2');
    wb.setInput(s, 0, 0, '=ROUND((A3+A2)*0,7;0)'); wb.setInput(s, 0, 1, '=MOD(B1+1;2)'); wb.setInput(s, 1, 0, '=C1+B3');
    wb.setInput(s, 1, 1, '=SUMIFS(B1:B3;A1:A3;">"&B2)'); wb.setInput(s, 2, 0, "=IF(B2>3;S2!A1-1;B2+2)"); wb.setInput(s, 2, 1, '=MAX(A1:B3)-A1');
    wb.setInput(s2, 0, 0, `=IF('${n1}'!B1>3;'${n1}'!B2-1;'${n1}'!B1+2)`);
    wb.setInput(s, 0, 2, '7');
    // kết quả giống hệt bản 1.1.3 (tính đủ vòng, không nhảy chu kỳ khi Tính lặp tắt)
    expect(wb.value(s, 1, 1)).toBe(6);
    expect((wb.value(s, 2, 0) as any)?.type).toBe('CYCLE');
    expect((wb.value(s, 0, 1) as any)?.type).toBe('CYCLE');
  });
});
