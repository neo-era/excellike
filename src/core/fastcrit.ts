// Tăng tốc SUMIFS/COUNTIFS/SUMIF/COUNTIF/AVERAGEIF(S)/MINIFS/MAXIFS khi tính lại.
// HyperFormula đọc lại từng ô của vùng điều kiện qua nhiều lớp (getCell, sinh dãy giá trị…) ở MỖI công thức.
// Bảng kiểu "lũy kế theo hàng" (SUMIFS($X$4:$X19;$Y$4:$Y19;$Y20…) ở mỗi hàng) nên đọc lại O(n²) ô.
// Ở đây: trong một lượt tính theo thứ tự phụ thuộc (Evaluator.run/partialRun), giá trị ô đã đọc là giá trị cuối
// của lượt đó → nhớ theo cột, công thức sau chỉ đọc thêm ô mới; điều kiện dùng đúng hàm so khớp của HyperFormula.
// Ngoài lượt tính (tính lặp vòng tham chiếu, Thủ công…) dùng nguyên cách của HyperFormula.

type Cache = Map<string, unknown[]>;
// giả định: mỗi lúc chỉ có một lượt tính, chạy đồng bộ (JS một luồng) → một bộ nhớ đệm dùng chung cho cả mô-đun
let cache: Cache | null = null; // chỉ khác null khi đang trong một lượt tính
let depth = 0;

export const fastCritStats: Record<string, number> = { fast: 0, slow: 0 };
const why = (k: string) => { fastCritStats[k] = (fastCritStats[k] ?? 0) + 1; };
/** tắt để so sánh với cách tính gốc (kiểm thử) */
export const fastCritCfg = { on: true };

/** gắn vào Evaluator (run/partialRun) và lớp ConditionalAggregationPlugin của HyperFormula */
export function patchFastCriteria(evaluatorProto: any, pluginProto: any, getRawValue: (v: unknown) => unknown) {
  if (!evaluatorProto || !pluginProto || pluginProto.__fastCrit) return;
  pluginProto.__fastCrit = true;
  for (const m of ['run', 'partialRun']) {
    const orig = evaluatorProto[m];
    if (typeof orig !== 'function') continue;
    evaluatorProto[m] = function (this: unknown, ...a: unknown[]) {
      if (depth++ === 0) cache = new Map();
      try { return orig.apply(this, a); } finally { if (--depth === 0) cache = null; }
    };
  }
  const orig = pluginProto.computeConditionalAggregationFunction;
  pluginProto.computeConditionalAggregationFunction = function (this: any, valuesRange: any, conditionArgs: any[], functionName: string, init: unknown, compose: (a: any, b: any) => any, map: (v: unknown) => unknown) {
    const c = cache;
    const vr = valuesRange?.range;
    if (!c || !fastCritCfg.on || !vr || !finite(vr)) { fastCritStats.slow++; why(!c ? 'nopass' : !vr ? 'norange' : 'inf'); return orig.apply(this, arguments as any); }
    const h = vr.end.row - vr.start.row + 1, w = vr.end.col - vr.start.col + 1;
    if (h <= 0 || w <= 0 || h * w > 2_000_000) { fastCritStats.slow++; why('size'); return orig.apply(this, arguments as any); }
    const conds: { r0: number; c0: number; sheet: number; lambda: (v: unknown) => boolean }[] = [];
    for (let i = 0; i < conditionArgs.length; i += 2) {
      const cr = conditionArgs[i]?.range;
      if (!cr || !finite(cr) || cr.end.row - cr.start.row + 1 !== h || cr.end.col - cr.start.col + 1 !== w) { fastCritStats.slow++; why('cond'); return orig.apply(this, arguments as any); }
      const pkg = this.interpreter.criterionBuilder.fromCellValue(conditionArgs[i + 1], this.arithmeticHelper);
      if (pkg === undefined) { fastCritStats.slow++; why('crit'); return orig.apply(this, arguments as any); } // để HyperFormula báo lỗi điều kiện
      conds.push({ r0: cr.start.row, c0: cr.start.col, sheet: cr.start.sheet, lambda: pkg.lambda });
    }
    fastCritStats.fast++;
    const dg = this.dependencyGraph;
    const col = (sheet: number, cc: number, r0: number, r1: number) => {
      const k = sheet + ':' + cc;
      let a = c.get(k);
      if (!a) c.set(k, (a = []));
      for (let r = r0; r <= r1; r++) if (a[r] === undefined) a[r] = dg.getScalarValue({ sheet, col: cc, row: r });
      return a;
    };
    // đọc trước các cột (nhớ theo lượt tính), rồi duyệt theo hàng như HyperFormula (giữ đúng thứ tự cộng)
    const ccols = conds.map((q) => Array.from({ length: w }, (_, j) => col(q.sheet, q.c0 + j, q.r0, q.r0 + h - 1)));
    const vcols: (unknown[] | null)[] = Array(w).fill(null);
    let acc: any = init;
    for (let i = 0; i < h; i++) {
      for (let j = 0; j < w; j++) {
        let ok = true;
        for (let k = 0; k < conds.length; k++) { if (!conds[k].lambda(getRawValue(ccols[k][j][conds[k].r0 + i]))) { ok = false; break; } }
        if (!ok) continue;
        const vc = vcols[j] ?? (vcols[j] = col(vr.start.sheet, vr.start.col + j, vr.start.row, vr.end.row));
        acc = compose(acc, map(vc[vr.start.row + i]));
      }
    }
    return acc;
  };
}
function finite(r: any) { return r?.start && r?.end && Number.isFinite(r.end.row) && Number.isFinite(r.end.col) && r.start.sheet === r.end.sheet; }
