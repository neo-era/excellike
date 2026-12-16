// 1.1.5: dán vào nhiều vùng chọn, xóa trang đang xem + Hoàn tác giữ vị trí, hàng tự giãn theo chữ khi mở tệp
import { readFileSync, existsSync } from 'node:fs';
import { describe, it, expect } from 'vitest';
import { Workbook } from '../src/core/workbook';
import { readXlsx } from '../src/core/xlsx';

const R = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ r1, c1, r2, c2 });
const v = (wb: Workbook, r: number, c: number) => wb.value(0, r, c);

describe('dán vào nhiều vùng', () => {
  it('sao chép 1 ô (công thức) → dán vào vùng + ô Ctrl-chọn: lặp đủ, tham chiếu tương đối, 1 bước Hoàn tác', () => {
    const wb = Workbook.create();
    for (let r = 0; r < 6; r++) wb.setInput(0, r, 0, String(r + 1));
    wb.setInput(0, 0, 1, '=A1*10');
    wb.copy(0, R(0, 1));
    const out = wb.pasteInto(0, [R(1, 1, 3, 1), R(5, 1)], null);
    expect(out.length).toBe(2);
    expect([1, 2, 3, 5].map((r) => v(wb, r, 1))).toEqual([20, 30, 40, 60]);
    expect(wb.rawText(0, 3, 1)).toBe('=A4*10');
    expect(v(wb, 4, 1) ?? null).toBe(null);
    wb.undo();
    expect([1, 2, 3, 5].map((r) => v(wb, r, 1) ?? null)).toEqual([null, null, null, null]);
  });
  it('khối 2 ô dán vào vùng 4 ô (bội số) → lặp 2 lần; vùng 3 ô (không bội số) → dán 1 lần', () => {
    const wb = Workbook.create();
    wb.setInput(0, 0, 0, 'a'); wb.setInput(0, 1, 0, 'b');
    wb.copy(0, R(0, 0, 1, 0));
    wb.pasteInto(0, [R(0, 2, 3, 2), R(0, 4, 2, 4)], null);
    expect([0, 1, 2, 3].map((r) => v(wb, r, 2))).toEqual(['a', 'b', 'a', 'b']);
    expect([0, 1, 2].map((r) => v(wb, r, 4) ?? null)).toEqual(['a', 'b', null]);
  });
  it('dán chữ từ ngoài vào nhiều vùng', () => {
    const wb = Workbook.create();
    wb.pasteInto(0, [R(0, 0, 1, 1), R(4, 4)], '7');
    expect([v(wb, 0, 0), v(wb, 1, 1), v(wb, 4, 4)]).toEqual([7, 7, 7]);
  });
  it('vùng đích chồng lên nguồn: lặp đúng khối gốc (như Excel)', () => {
    const wb = Workbook.create();
    wb.setInput(0, 0, 0, '1'); wb.setInput(0, 1, 0, '2');
    wb.copy(0, R(0, 0, 1, 0));
    wb.pasteInto(0, [R(1, 0, 4, 0)], null);
    expect([0, 1, 2, 3, 4].map((r) => v(wb, r, 0))).toEqual([1, 1, 2, 1, 2]);
  });
  it('một vùng bị chặn → hoàn lại toàn bộ, không dán dở', () => {
    const wb = Workbook.create();
    wb.setInput(0, 0, 0, 'x'); wb.setInput(0, 1, 0, 'y');
    wb.copy(0, R(0, 0, 1, 0));
    expect(() => wb.pasteInto(0, [R(2, 3), R(1048575, 0)], null)).toThrow();
    expect(v(wb, 2, 3) ?? null).toBe(null);
    expect(() => wb.pasteInto(0, [R(2, 3), R(1048575, 0)], 'a\tb\nc\td')).toThrow();
    expect(v(wb, 2, 3) ?? null).toBe(null);
    expect(wb.clip?.range).toEqual(R(0, 0, 1, 0));
  });
  it('phần đã cắt không dán vào nhiều vùng', () => {
    const wb = Workbook.create();
    wb.setInput(0, 0, 0, 'x');
    wb.copy(0, R(0, 0), true);
    expect(() => wb.pasteInto(0, [R(2, 2), R(4, 4)], null)).toThrow(/đã cắt/);
  });
});

describe('xóa trang tính', () => {
  it('xóa trang đầu rồi Hoàn tác: trang trở về đúng vị trí cũ', () => {
    const wb = Workbook.create();
    wb.addSheet('B'); wb.addSheet('C');
    const ids = wb.sheetIds();
    wb.removeSheet(ids[0]);
    expect(wb.sheetIds()).toEqual(ids.slice(1));
    wb.undo();
    expect(wb.sheetIds()).toEqual(ids);
  });
});

const TU = new URL('../e2e/fixtures/tu-dieu-khien.xlsx', import.meta.url).pathname;
describe.skipIf(!existsSync(TU))('tệp tủ điều khiển (anh gửi)', () => {
  it('đọc được dấu customHeight của hàng', async () => {
    const { wb } = await readXlsx(readFileSync(TU));
    expect(wb.sheetIds().length).toBe(3);
  });
  it('xóa trang giữa khi đang xem nó: Hoàn tác đúng chỗ', async () => {
    const { wb } = await readXlsx(readFileSync(TU));
    const ids = wb.sheetIds();
    wb.removeSheet(ids[1]); wb.undo();
    expect(wb.sheetIds()).toEqual(ids);
  });
});
