/* 科展工具包（網頁版）核心：讀 Excel、辨識版型、算 Rx、取值範圍、整理成圖表用的點。
 * 從原 Python 的 modes/_kz/core.py 移植，規則盡量一樣。沒有任何畫面程式，瀏覽器和 Node 都能跑。 */
(function (root) {
  "use strict";

  const GRID_ROWS = 30; // 1~30 列
  const GRID_COLS = 16; // A~P 欄
  const COL_LETTERS = "ABCDEFGHIJKLMNOP".split("");

  const RE_RX_LEGACY = /^=\d+\*/;
  const RE_AVG_LEGACY = /^=AVERAGE\(/i;
  const RE_AVG_RANGE = /^=AVERAGE\(\s*\$?([A-Za-z]+)\$?(\d+)\s*:\s*\$?([A-Za-z]+)\$?(\d+)\s*\)$/i;
  const RE_RX_FORMULA2 = /^=(\d+(?:\.\d+)?)\*\(\s*1023\s*-\s*\$?([A-Za-z]+)\$?(\d+)\s*\)\s*\/\s*\$?([A-Za-z]+)\$?(\d+)$/;
  const RE_TEMP = /(\d+(?:\.\d+)?)\s*(?:C|℃)/i;
  const RE_HUM_TEXT = /(\d+(?:\.\d+)?)\s*[%％]?/;

  const isNum = (v) => typeof v === "number" && Number.isFinite(v);

  function coordToIndex(coord) {
    const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(String(coord).trim());
    if (!m) return null;
    let ci = 0;
    for (const ch of m[1].toUpperCase()) ci = ci * 26 + (ch.charCodeAt(0) - 64);
    return [ci - 1, parseInt(m[2], 10) - 1];
  }

  function gridValue(grid, coord) {
    const idx = coordToIndex(coord);
    if (!idx) return null;
    const [ci, ri] = idx;
    if (ri >= 0 && ri < GRID_ROWS && ci >= 0 && ci < GRID_COLS) return grid[ri][ci];
    return null;
  }

  function numberOrError(v) {
    if (isNum(v)) return [v, null];
    if (typeof v === "string") {
      const s = v.trim();
      if (s.startsWith("#")) return [null, s];
      if (s !== "" && Number.isFinite(Number(s))) return [Number(s), null];
    }
    return [null, null];
  }

  function fmtPlain(x) {
    x = Number(x);
    return Number.isInteger(x) ? String(x) : String(Math.round(x * 10) / 10);
  }

  function parseHumPercent(v) {
    let pct = null;
    if (isNum(v)) pct = v;
    else if (typeof v === "string") {
      const s = v.trim();
      if (s !== "" && Number.isFinite(Number(s))) pct = Number(s);
      else {
        const m = RE_HUM_TEXT.exec(s);
        if (m) pct = parseFloat(m[1]);
      }
    }
    if (pct === null) return null;
    if (pct >= 0 && pct <= 1) pct = pct * 100;
    if (!(pct >= 0 && pct <= 100)) return null;
    return pct;
  }

  function median(arr) {
    const a = arr.slice().sort((x, y) => x - y);
    const n = a.length;
    if (!n) return null;
    return n % 2 ? a[(n - 1) / 2] : (a[n / 2 - 1] + a[n / 2]) / 2;
  }

  function mean(a) {
    return a.reduce((s, x) => s + x, 0) / a.length;
  }
  function stdev(a) {
    // 樣本標準差（跟 Python statistics.stdev 一樣）
    if (a.length < 2) return 0;
    const m = mean(a);
    return Math.sqrt(a.reduce((s, x) => s + (x - m) * (x - m), 0) / (a.length - 1));
  }

  function medianReading(info) {
    const ts = [], hs = [];
    for (const sh of info.sheets) for (const [t, h] of sh.th) { ts.push(t); hs.push(h); }
    if (!ts.length) return ["", ""];
    return [fmtPlain(median(ts)), fmtPlain(median(hs))];
  }

  // ---------- 版型辨識 ----------
  function detectLayout(gridF, hdr) {
    let avg = null;
    outer: for (let ci = 0; ci < GRID_COLS; ci++) {
      for (let ri = 0; ri < GRID_ROWS; ri++) {
        const v = gridF[ri][ci];
        if (typeof v === "string") {
          const m = RE_AVG_RANGE.exec(v.trim());
          if (m && m[1].toUpperCase() === m[3].toUpperCase()) {
            let r1 = parseInt(m[2], 10), r2 = parseInt(m[4], 10);
            if (r1 > r2) [r1, r2] = [r2, r1];
            avg = { cell: COL_LETTERS[ci] + (ri + 1), col: m[1].toUpperCase(), r1, r2 };
            break outer;
          }
        }
      }
    }
    if (!avg) return null;

    // 版型一：有一格 =k*(1023-平均格)/平均格
    for (let ci = 0; ci < GRID_COLS; ci++) {
      for (let ri = 0; ri < GRID_ROWS; ri++) {
        const v = gridF[ri][ci];
        if (typeof v === "string") {
          const m = RE_RX_FORMULA2.exec(v.trim());
          if (m && (m[2] + m[3]).toUpperCase() === avg.cell && (m[4] + m[5]).toUpperCase() === avg.cell) {
            return { kind: "A0", avg_cell: avg.cell, r1: avg.r1, r2: avg.r2, a0_col: avg.col,
                     rx_cell: COL_LETTERS[ci] + (ri + 1), k: parseFloat(m[1]) };
          }
        }
      }
    }
    // 版型二：平均的那一欄每列都是 =k*(1023-D2)/D2
    const avgCi = coordToIndex(avg.col + "1")[0];
    if (avgCi < GRID_COLS) {
      for (let ri = 1; ri < GRID_ROWS; ri++) {
        const v = gridF[ri][avgCi];
        if (typeof v === "string") {
          const m = RE_RX_FORMULA2.exec(v.trim());
          if (m && m[2].toUpperCase() === m[4].toUpperCase() && m[3] === m[5]) {
            return { kind: "R", avg_cell: avg.cell, r1: avg.r1, r2: avg.r2, a0_col: m[2].toUpperCase(),
                     rx_cell: avg.cell, k: parseFloat(m[1]) };
          }
        }
      }
      // 版型三：只有 AVERAGE，欄位標題寫 A0
      if (String(hdr[avgCi] || "").toUpperCase() === "A0") {
        return { kind: "A0", avg_cell: avg.cell, r1: avg.r1, r2: avg.r2, a0_col: avg.col, rx_cell: null, k: null };
      }
    }
    return null;
  }

  function findLegacyCells(gridF) {
    let rx = null, av = null;
    for (let ci = 0; ci < GRID_COLS; ci++) {
      for (let ri = 0; ri < GRID_ROWS; ri++) {
        const v = gridF[ri][ci];
        if (typeof v === "string") {
          if (rx === null && RE_RX_LEGACY.test(v)) rx = COL_LETTERS[ci] + (ri + 1);
          if (av === null && RE_AVG_LEGACY.test(v)) av = COL_LETTERS[ci] + (ri + 1);
        }
      }
    }
    return [rx, av];
  }

  // ---------- 讀工作表 ----------
  function cellRaw(ws, r, c, XLSX) {
    const cell = ws[XLSX.utils.encode_cell({ r, c })];
    return cell || null;
  }
  function cellValue(cell) {
    if (!cell) return null;
    if (cell.t === "e") return cell.w || "#ERROR";
    if (cell.v === undefined || cell.v === null || cell.v === "") return null;
    if (cell.t === "n" || cell.t === "s") return cell.v;
    if (cell.t === "b") return cell.v;
    if (cell.t === "d") return cell.v instanceof Date ? cell.v.toISOString() : cell.v;
    return cell.v;
  }
  function cellFormula(cell) {
    if (!cell) return null;
    if (typeof cell.f === "string" && cell.f !== "") return "=" + cell.f;
    return cellValue(cell);
  }

  function buildSheetInfo(title, hidden, ws, XLSX) {
    const gridF = [], gridD = [];
    for (let r = 0; r < GRID_ROWS; r++) {
      const rf = [], rd = [];
      for (let c = 0; c < GRID_COLS; c++) {
        const cell = cellRaw(ws, r, c, XLSX);
        rf.push(cellFormula(cell));
        rd.push(cellValue(cell));
      }
      gridF.push(rf);
      gridD.push(rd);
    }
    const hdr = {};
    gridF[0].forEach((v, i) => {
      if (v !== null && String(v).trim() !== "") hdr[i] = String(v).trim();
    });
    const entries = Object.entries(hdr);
    const tFound = entries.find(([, v]) => v === "T");
    const hFound = entries.find(([, v]) => v === "H");
    const tIdx = tFound ? +tFound[0] : null;
    const hIdx = hFound ? +hFound[0] : null;
    const hasFormula = gridF.some((row) => row.some((v) => typeof v === "string" && v.startsWith("=")));

    let kind, layout = null, rxCell = null, avgCell = null;
    if (title.toLowerCase().includes("plxdaq")) kind = "plxdaq";
    else if (title === "氣溫" || title === "溫度" || (tIdx !== null && hIdx !== null && !hasFormula)) kind = "temp";
    else {
      layout = detectLayout(gridF, hdr);
      [rxCell, avgCell] = findLegacyCells(gridF);
      kind = layout || rxCell || avgCell ? "data" : "other";
    }
    let a0Idx = null;
    if (layout) {
      const idx = coordToIndex(layout.a0_col + "1");
      if (idx && idx[0] < GRID_COLS) a0Idx = idx[0];
    }

    const a0Rows = [], a0Vals = [], th = [];
    if (a0Idx !== null || (tIdx !== null && hIdx !== null)) {
      const ref = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : null;
      const lastRow = ref ? ref.e.r : 0;
      for (let r = 1; r <= lastRow; r++) {
        if (a0Idx !== null) {
          const cell = cellRaw(ws, r, a0Idx, XLSX);
          if (cell && cell.t === "n" && Number.isFinite(cell.v)) {
            a0Rows.push(r + 1);
            a0Vals.push(cell.v);
          }
        }
        if (tIdx !== null && hIdx !== null) {
          const tv = cellValue(cellRaw(ws, r, tIdx, XLSX));
          if (typeof tv === "string") {
            const m = RE_TEMP.exec(tv);
            if (m) {
              const hv = parseHumPercent(cellValue(cellRaw(ws, r, hIdx, XLSX)));
              if (hv !== null) th.push([parseFloat(m[1]), hv]);
            }
          }
        }
      }
    }
    return {
      name: title, hidden, kind, layout,
      legacy: {
        rx_cell: rxCell, rx_val: rxCell ? gridValue(gridD, rxCell) : null,
        a0_cell: avgCell, a0_val: avgCell ? gridValue(gridD, avgCell) : null,
      },
      grid_f: gridF, grid_d: gridD, a0_rows: a0Rows, a0_vals: a0Vals, th,
    };
  }

  /** 解析一個 Excel（ArrayBuffer）。失敗時 error 欄位有說明。 */
  function parseWorkbook(XLSX, buf, filename, path) {
    const info = { path: path || filename, filename, error: null, sheets: [] };
    try {
      const wb = XLSX.read(buf, { type: "array", cellFormula: true, cellDates: false, cellStyles: false, cellNF: false });
      const metas = (wb.Workbook && wb.Workbook.Sheets) || [];
      wb.SheetNames.forEach((name, i) => {
        const hidden = !!(metas[i] && metas[i].Hidden);
        info.sheets.push(buildSheetInfo(name, hidden, wb.Sheets[name], XLSX));
      });
    } catch (e) {
      info.error = (e && e.message) || String(e);
    }
    return info;
  }

  // ---------- 取值 ----------
  function windowStats(win, k) {
    const n = win.length;
    if (!n) return { n: 0, mean: null, std: null, drift: null, drift_pct: null };
    const m = mean(win);
    const sd = n > 1 ? stdev(win) : 0;
    let drift = null, driftPct = null;
    if (n >= 4) {
      const half = Math.floor(n / 2);
      const m1 = mean(win.slice(0, half));
      const m2 = mean(win.slice(n - half));
      drift = m2 - m1;
      if (k && m1 > 0 && m2 > 0) {
        const r1 = (k * (1023 - m1)) / m1;
        const r2 = (k * (1023 - m2)) / m2;
        if (r1 !== 0) driftPct = ((r2 - r1) / r1) * 100;
      }
    }
    return { n, mean: m, std: sd, drift, drift_pct: driftPct };
  }

  function bisectLeft(a, x) { let lo = 0, hi = a.length; while (lo < hi) { const m = (lo + hi) >> 1; if (a[m] < x) lo = m + 1; else hi = m; } return lo; }
  function bisectRight(a, x) { let lo = 0, hi = a.length; while (lo < hi) { const m = (lo + hi) >> 1; if (x < a[m]) hi = m; else lo = m + 1; } return lo; }

  /** setting=null：沿用 Excel 公式範圍；{mode:'custom',start,end}：用第 a~b 筆有效數據重算。 */
  function getValues(sheet, setting) {
    const res = { rx: null, a0: null, n: 0, mean: null, std: null, drift: null, drift_pct: null,
                  win: null, method: "", warn: [], note: "" };
    if (sheet.kind !== "data" && sheet.kind !== "other") { res.note = "不是數據工作表"; return res; }
    const layout = sheet.layout;
    const custom = !!setting && setting.mode === "custom";
    const gridD = sheet.grid_d;

    if (!layout) {
      const lg = sheet.legacy;
      let e1, e2;
      [res.rx, e1] = numberOrError(lg.rx_val);
      [res.a0, e2] = numberOrError(lg.a0_val);
      res.method = "原公式值（找不到可辨識的版型）";
      res.note = e1 || e2 || "";
      if (custom) res.warn.push("找不到可辨識的公式版型，無法套用自訂範圍，已改用原公式值");
      return res;
    }
    const rows = sheet.a0_rows, vals = sheet.a0_vals, k = layout.k;
    if (custom) {
      const a = Math.trunc(setting.start), b = Math.trunc(setting.end);
      res.method = `自訂 第${a}~${b}筆`;
      if (a < 1 || b < a) { res.warn.push(`範圍 ${a}~${b} 不合法（起點要 ≥ 1，且終點不能小於起點）`); return res; }
      if (b > vals.length) { res.warn.push(`範圍 ${a}~${b} 超出有效資料筆數（這張工作表只有 ${vals.length} 筆）`); return res; }
      const win = vals.slice(a - 1, b);
      res.win = [a, b];
      Object.assign(res, windowStats(win, k));
      res.a0 = res.mean;
      if (res.mean && res.mean > 0) {
        if (!k) res.warn.push("找不到電阻公式的係數 k，無法算 Rx");
        else if (layout.kind === "R") {
          const rs = win.filter((x) => x > 0).map((x) => (k * (1023 - x)) / x);
          res.rx = rs.length ? mean(rs) : null;
        } else res.rx = (k * (1023 - res.mean)) / res.mean;
      }
      return res;
    }
    const lo = bisectLeft(rows, layout.r1), hi = bisectRight(rows, layout.r2);
    const win = vals.slice(lo, hi);
    res.win = hi > lo ? [lo + 1, hi] : null;
    res.method = `沿用公式 Excel 第${layout.r1}~${layout.r2}列`;
    Object.assign(res, windowStats(win, k));
    const [avgVal, e1] = numberOrError(gridValue(gridD, layout.avg_cell));
    let rxVal = null, e2 = null;
    if (layout.rx_cell) [rxVal, e2] = numberOrError(gridValue(gridD, layout.rx_cell));
    res.note = e1 || e2 || "";
    if (layout.kind === "A0") { res.a0 = avgVal; res.rx = rxVal; }
    else { res.rx = avgVal; res.a0 = res.mean; }
    return res;
  }

  function sheetHasValues(sheet) {
    const v = getValues(sheet, null);
    return v.rx !== null || v.a0 !== null;
  }

  function rangeKey(path, sheetName) { return path + "|" + sheetName; }

  /** entries: [{info, date}]；source: rx|a0|regex|cell。回傳 {points, warns, conflicts} */
  function buildPoints(entries, rangeSettings, nameOf, wanted, source, param) {
    const points = [], warns = [], conflicts = [];
    let pat = null;
    if (source === "regex") pat = new RegExp(param);
    for (const { info, date } of entries) {
      if (info.error) continue;
      const byItem = new Map();
      for (const sh of info.sheets) {
        if (sh.kind !== "data") continue;
        const fin = nameOf(sh.name);
        if (!wanted.has(fin)) continue;
        let val = null;
        if (source === "rx" || source === "a0") {
          const v = getValues(sh, rangeSettings[rangeKey(info.path, sh.name)]);
          val = v[source];
          for (const w of v.warn) warns.push(`${info.filename}／${sh.name}：${w}`);
        } else if (source === "regex") {
          let done = false;
          for (let ci = 0; ci < GRID_COLS && !done; ci++) {
            for (let ri = 0; ri < GRID_ROWS; ri++) {
              const f = sh.grid_f[ri][ci];
              if (typeof f === "string" && pat.test(f)) { val = numberOrError(sh.grid_d[ri][ci])[0]; done = true; break; }
            }
          }
        } else val = numberOrError(gridValue(sh.grid_d, param))[0];
        if (!byItem.has(fin)) byItem.set(fin, []);
        byItem.get(fin).push([sh.name, val]);
      }
      for (const [fin, lst] of byItem) {
        const valid = lst.filter(([, v]) => v !== null);
        const chosen = valid.length ? valid[0] : [lst[0][0], null];
        if (valid.length > 1) conflicts.push(`${date}／${info.filename}／${fin}：多個工作表都有數值（${valid.map((x) => x[0]).join(", ")}），採用 ${chosen[0]}`);
        points.push({ date, file: info.filename, path: info.path, item: fin, sheet: chosen[0], value: chosen[1] });
      }
    }
    return { points, warns, conflicts };
  }

  // ---------- 日期、排序 ----------
  function parseDateFromString(text) {
    const m = /(\d{4})_(\d{1,2})_(\d{1,2})/.exec(text || "");
    if (!m) return null;
    const y = +m[1], mo = +m[2], d = +m[3];
    const dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
    return `${String(y).padStart(4, "0")}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
  }

  function naturalKey(s) {
    return String(s).split(/(\d+)/).filter((x) => x !== "").map((x) => (/^\d+$/.test(x) ? [0, parseInt(x, 10)] : [1, x.toLowerCase()]));
  }
  function naturalCompare(a, b) {
    const ka = naturalKey(a), kb = naturalKey(b);
    for (let i = 0; i < Math.min(ka.length, kb.length); i++) {
      const [ta, va] = ka[i], [tb, vb] = kb[i];
      if (ta !== tb) return ta - tb;
      if (va < vb) return -1;
      if (va > vb) return 1;
    }
    return ka.length - kb.length;
  }

  // ---------- 圖表資料整理（對應 charts._prepare_series）----------
  function itemNumberParts(name) {
    const m = /^(\D*?)(\d+(?:\.\d+)?)(\D*)$/.exec(String(name).trim());
    if (!m) return null;
    return [(m[1] + m[3]).trim() || "數值", parseFloat(m[2])];
  }

  function prepareSeries(points, layout, itemOrder) {
    let skipped = 0;
    const filesPerDate = {};
    for (const p of points) (filesPerDate[p.date] = filesPerDate[p.date] || new Set()).add(p.file);
    const dateLabel = (p) => (filesPerDate[p.date].size > 1 ? `${p.date} ${p.file.replace(/\.[^.]+$/, "")}` : p.date);
    const orderIdx = new Map((itemOrder || []).map((n, i) => [n, i]));
    const itemCmp = (a, b) => {
      const ia = orderIdx.has(a) ? orderIdx.get(a) : 1e6, ib = orderIdx.has(b) ? orderIdx.get(b) : 1e6;
      return ia - ib || naturalCompare(a, b);
    };
    const series = new Map();
    const add = (k, x, y) => { if (!series.has(k)) series.set(k, []); series.get(k).push([x, y]); };
    let cats;
    if (layout === "date_item") {
      [...points].sort((a, b) => itemCmp(a.item, b.item) || (a.date < b.date ? -1 : a.date > b.date ? 1 : 0)).forEach((p) => add(p.item, p.date, p.value));
      cats = [...new Set(points.map((p) => p.date))].sort();
    } else if (layout === "item_date") {
      [...points].sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.file < b.file ? -1 : a.file > b.file ? 1 : 0)).forEach((p) => add(dateLabel(p), p.item, p.value));
      cats = [...new Set(points.map((p) => p.item))].sort(itemCmp);
    } else {
      const nums = new Set();
      [...points].sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.file < b.file ? -1 : a.file > b.file ? 1 : 0)).forEach((p) => {
        const parts = itemNumberParts(p.item);
        if (!parts) { skipped++; return; }
        add(`${parts[0]} ${dateLabel(p)}`, parts[1], p.value);
        nums.add(parts[1]);
      });
      cats = [...nums].sort((a, b) => a - b);
    }
    return { series, cats, skipped };
  }

  const api = {
    GRID_ROWS, GRID_COLS, isNum, coordToIndex, gridValue, numberOrError, parseHumPercent,
    parseWorkbook, getValues, sheetHasValues, rangeKey, buildPoints, parseDateFromString,
    naturalCompare, medianReading, prepareSeries, itemNumberParts, mean, stdev, median,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.KZ = api;
})(typeof window !== "undefined" ? window : globalThis);
