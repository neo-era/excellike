import { describe, it, expect } from 'vitest';
import { formulaRefs, REF_COLORS } from '../src/ui/refs';

describe('Tô màu tham chiếu khi gõ công thức', () => {
  it('nhận ô, vùng, cột, hàng, $; bỏ chuỗi, tên hàm, tên vùng có số', () => {
    const r = formulaRefs('=F5+SUM($A$1:B3;C:C;2:4)&"A1"+LOG10(2)+Thue_2023+F5');
    expect(r.map((x) => x.text)).toEqual(['F5', '$A$1:B3', 'C:C', '2:4', 'F5']);
    expect(r[0].range).toEqual({ r1: 4, c1: 5, r2: 4, c2: 5 });
    expect(r[1].range).toEqual({ r1: 0, c1: 0, r2: 2, c2: 1 });
    expect(r[0].color).toBe(REF_COLORS[0]);
    expect(r[1].color).toBe(REF_COLORS[1]);
    expect(r[4].color).toBe(REF_COLORS[0]); // cùng tham chiếu → cùng màu
  });
  it('tham chiếu sang trang khác (có/không nháy); bỏ qua sổ ngoài', () => {
    const r = formulaRefs("='Giá tổng hợp'!I18*Data!B2+'[1]TH-HEM'!R7");
    expect(r.map((x) => [x.sheet, x.text])).toEqual([['Giá tổng hợp', "'Giá tổng hợp'!I18"], ['Data', 'Data!B2']]);
  });
  it('không phải công thức → không tô', () => {
    expect(formulaRefs('A1+B2')).toEqual([]);
  });
});
