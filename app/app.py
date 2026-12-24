"""科展工具包網頁版：Vercel Python 後端（Flask）。
讀取 repo 根目錄「電阻」資料夾裡的 Excel，整理成跟瀏覽器版 core.js 相同的資訊格式（JSON）。
算 Rx／取值範圍仍由瀏覽器的 core.js 負責。
  /api/kz?op=list              → 檔案清單
  /api/kz?op=file&path=相對路徑  → 單一檔案的資訊
"""
import array, bisect, hashlib, json, math, os, re, statistics, string, sys
import openpyxl
from flask import Flask, jsonify, request, send_from_directory

GRID_ROWS = 30  # 跟原本程式掃描範圍一致：1~30 列
GRID_COLS = 16  # 跟原本程式掃描範圍一致：A~P 欄
COL_LETTERS = list(string.ascii_uppercase[:GRID_COLS])

_RE_RX_LEGACY = re.compile(r"^=\d+\*")
_RE_AVG_LEGACY = re.compile(r"^=AVERAGE\(", re.IGNORECASE)
_RE_AVG_RANGE = re.compile(
    r"^=AVERAGE\(\s*\$?([A-Za-z]+)\$?(\d+)\s*:\s*\$?([A-Za-z]+)\$?(\d+)\s*\)$",
    re.IGNORECASE,
)
_RE_RX_FORMULA = re.compile(
    r"^=(\d+(?:\.\d+)?)\*\(\s*1023\s*-\s*\$?([A-Za-z]+)\$?(\d+)\s*\)"
    r"\s*/\s*\$?([A-Za-z]+)\$?(\d+)$"
)
_RE_TEMP = re.compile(r"(\d+(?:\.\d+)?)\s*(?:C|℃)", re.IGNORECASE)
_RE_HUM_TEXT = re.compile(r"(\d+(?:\.\d+)?)\s*[%％]?")


def is_number(v):
  return (
      isinstance(v, (int, float))
      and not isinstance(v, bool)
      and not (isinstance(v, float) and math.isnan(v))
  )


def coord_to_index(coord):
  """'J2' -> (欄索引 9, 列索引 1)；格式不對回傳 None。索引都從 0 開始。"""
  m = re.match(r"^\$?([A-Za-z]+)\$?(\d+)$", str(coord).strip())
  if not m:
    return None
  ci = 0
  for ch in m.group(1).upper():
    ci = ci * 26 + (ord(ch) - 64)
  return ci - 1, int(m.group(2)) - 1


def grid_value(grid, coord):
  idx = coord_to_index(coord)
  if idx is None:
    return None
  ci, ri = idx
  if 0 <= ri < GRID_ROWS and 0 <= ci < GRID_COLS:
    return grid[ri][ci]
  return None


def number_or_error(v):
  """回傳 (數字或 None, 錯誤文字或 None)。Excel 錯誤值（#DIV/0! 等）會回傳錯誤文字。"""
  if is_number(v):
    return float(v), None
  if isinstance(v, str):
    s = v.strip()
    if s.startswith("#"):
      return None, s
    try:
      return float(s), None
    except ValueError:
      return None, None
  return None, None


def _fmt_plain(x):
  x = float(x)
  return str(int(x)) if x.is_integer() else str(round(x, 1))


def parse_hum_percent(v):
  """把濕度欄的值轉成百分比數字（0~1 視為比例）。無法判斷回傳 None。"""
  pct = None
  if is_number(v):
    pct = float(v)
  elif isinstance(v, str):
    s = v.strip()
    try:
      pct = float(s)
    except ValueError:
      m = _RE_HUM_TEXT.search(s)
      if m:
        pct = float(m.group(1))
  if pct is None:
    return None
  if 0 <= pct <= 1:
    pct = pct * 100
  if not (0 <= pct <= 100):
    return None
  return pct


def _legacy_hum_text(rv):
  """跟舊版一樣的濕度文字轉換（舊版行為原封不動保留）。"""
  if isinstance(rv, (int, float)):
    if 0 <= rv <= 1:
      return _fmt_plain(rv * 100)
    return str(rv)
  s = str(rv).strip()
  try:
    f_val = float(s)
    if 0 <= f_val <= 1:
      return _fmt_plain(f_val * 100)
    return str(f_val)
  except ValueError:
    m = _RE_HUM_TEXT.search(s)
    if m:
      f_val = float(m.group(1))
      if 0 <= f_val <= 1:
        return _fmt_plain(f_val * 100)
      return str(f_val)
  return ""


def legacy_first_reading(grid_d):
  """舊版做法：欄優先掃描，取第一個「xx C」當溫度，它右邊那格當濕度。"""
  auto_temp = ""
  auto_hum = ""
  for ci in range(GRID_COLS):
    for ri in range(GRID_ROWS):
      val = grid_d[ri][ci]
      if val is not None and not auto_temp:
        m = _RE_TEMP.search(str(val).strip())
        if m:
          try:
            auto_temp = str(int(float(m.group(1))))
          except ValueError:
            auto_temp = m.group(1)
          if ci + 1 < GRID_COLS:
            right = grid_d[ri][ci + 1]
            if right is not None:
              auto_hum = _legacy_hum_text(right)
      if auto_temp and auto_hum:
        break
    if auto_temp and auto_hum:
      break
  return auto_temp, auto_hum


TH_MODE_FIRST = "開頭第一筆（原本做法）"
TH_MODE_MEDIAN = "整個檔案所有紀錄的中位數"


def first_reading(info):
  """開頭第一筆：優先用溫度工作表；沒有的話用第一個有溫濕度紀錄的工作表。"""
  for sh in info["sheets"]:
    if sh["kind"] == "temp":
      return legacy_first_reading(sh["grid_d"])
  for sh in info["sheets"]:
    if sh["th"]:
      return legacy_first_reading(sh["grid_d"])
  return "", ""


def median_reading(info):
  """整個檔案所有有效溫濕度紀錄的中位數（會擋掉偶爾出現的怪值）。"""
  ts = []
  hs = []
  for sh in info["sheets"]:
    for t, h in sh["th"]:
      ts.append(t)
      hs.append(h)
  if not ts:
    return "", ""
  return _fmt_plain(statistics.median(ts)), _fmt_plain(statistics.median(hs))


def detect_layout(grid_f, hdr):
  """依公式意思辨識版型，回傳 dict；認不出來回傳 None。"""
  avg = None
  for ci in range(GRID_COLS):
    for ri in range(GRID_ROWS):
      v = grid_f[ri][ci]
      if isinstance(v, str):
        m = _RE_AVG_RANGE.match(v.strip())
        if m and m.group(1).upper() == m.group(3).upper():
          r1, r2 = int(m.group(2)), int(m.group(4))
          if r1 > r2:
            r1, r2 = r2, r1
          avg = {
              "cell": f"{COL_LETTERS[ci]}{ri + 1}",
              "col": m.group(1).upper(),
              "r1": r1,
              "r2": r2,
          }
          break
    if avg:
      break
  if not avg:
    return None

  # 版型一：有一格 =k*(1023-平均格)/平均格  → 平均的是 A0，Rx 就是那格
  for ci in range(GRID_COLS):
    for ri in range(GRID_ROWS):
      v = grid_f[ri][ci]
      if isinstance(v, str):
        m = _RE_RX_FORMULA.match(v.strip())
        if (
            m
            and (m.group(2) + m.group(3)).upper() == avg["cell"]
            and (m.group(4) + m.group(5)).upper() == avg["cell"]
        ):
          return {
              "kind": "A0",
              "avg_cell": avg["cell"],
              "r1": avg["r1"],
              "r2": avg["r2"],
              "a0_col": avg["col"],
              "rx_cell": f"{COL_LETTERS[ci]}{ri + 1}",
              "k": float(m.group(1)),
          }

  # 版型二：平均的那一欄每列都是 =k*(1023-D2)/D2 → 平均的是 R(電阻)，這格就是 Rx
  avg_ci = coord_to_index(avg["col"] + "1")[0]
  if avg_ci < GRID_COLS:
    for ri in range(1, GRID_ROWS):
      v = grid_f[ri][avg_ci]
      if isinstance(v, str):
        m = _RE_RX_FORMULA.match(v.strip())
        if (
            m
            and m.group(2).upper() == m.group(4).upper()
            and m.group(3) == m.group(5)
        ):
          return {
              "kind": "R",
              "avg_cell": avg["cell"],
              "r1": avg["r1"],
              "r2": avg["r2"],
              "a0_col": m.group(2).upper(),
              "rx_cell": avg["cell"],
              "k": float(m.group(1)),
          }
    # 版型三：只有 AVERAGE，欄位標題寫 A0（沒有 Rx 公式）
    if str(hdr.get(avg_ci, "")).upper() == "A0":
      return {
          "kind": "A0",
          "avg_cell": avg["cell"],
          "r1": avg["r1"],
          "r2": avg["r2"],
          "a0_col": avg["col"],
          "rx_cell": None,
          "k": None,
      }
  return None


def find_legacy_cells(grid_f):
  """舊版做法：欄優先掃描，各取第一個 =數字* 與 =AVERAGE( 的格子座標。"""
  rx_cell = None
  avg_cell = None
  for ci in range(GRID_COLS):
    for ri in range(GRID_ROWS):
      v = grid_f[ri][ci]
      if isinstance(v, str):
        if rx_cell is None and _RE_RX_LEGACY.match(v):
          rx_cell = f"{COL_LETTERS[ci]}{ri + 1}"
        if avg_cell is None and _RE_AVG_LEGACY.match(v):
          avg_cell = f"{COL_LETTERS[ci]}{ri + 1}"
  return rx_cell, avg_cell


def _pad_row(row, n=GRID_COLS):
  row = list(row)[:n]
  if len(row) < n:
    row.extend([None] * (n - len(row)))
  return row


def _read_grid(ws):
  grid = []
  for row in ws.iter_rows(
      min_row=1, max_row=GRID_ROWS, max_col=GRID_COLS, values_only=True
  ):
    grid.append(_pad_row(row))
  while len(grid) < GRID_ROWS:
    grid.append([None] * GRID_COLS)
  return grid


def build_sheet_info(title, state, grid_f, ws_d):
  """整理一張工作表的資訊（只讀一遍原始數據，之後所有計算都用這份資料）。"""
  hdr = {}
  for i, v in enumerate(grid_f[0]):
    if v is not None and str(v).strip() != "":
      hdr[i] = str(v).strip()
  t_idx = next((i for i, v in hdr.items() if v == "T"), None)
  h_idx = next((i for i, v in hdr.items() if v == "H"), None)
  has_formula = any(
      isinstance(v, str) and v.startswith("=") for row in grid_f for v in row
  )
  layout = None
  rx_cell = None
  avg_cell = None
  if "plxdaq" in title.lower():
    kind = "plxdaq"
  elif title in ("氣溫", "溫度") or (
      t_idx is not None and h_idx is not None and not has_formula
  ):
    kind = "temp"
  else:
    layout = detect_layout(grid_f, hdr)
    rx_cell, avg_cell = find_legacy_cells(grid_f)
    kind = "data" if (layout or rx_cell or avg_cell) else "other"

  a0_idx = None
  if layout:
    idx = coord_to_index(layout["a0_col"] + "1")
    if idx and idx[0] < GRID_COLS:
      a0_idx = idx[0]

  a0_rows = array.array("l")
  a0_vals = array.array("d")
  th = []
  grid_d = []
  for ridx, row in enumerate(
      ws_d.iter_rows(min_row=1, max_col=GRID_COLS, values_only=True), start=1
  ):
    row = _pad_row(row)
    if ridx <= GRID_ROWS:
      grid_d.append(row)
    if ridx >= 2:
      if a0_idx is not None:
        v = row[a0_idx]
        if is_number(v):
          a0_rows.append(ridx)
          a0_vals.append(float(v))
      if t_idx is not None and h_idx is not None:
        tv = row[t_idx]
        if isinstance(tv, str):
          m = _RE_TEMP.search(tv)
          if m:
            hv = parse_hum_percent(row[h_idx])
            if hv is not None:
              th.append((float(m.group(1)), hv))
  while len(grid_d) < GRID_ROWS:
    grid_d.append([None] * GRID_COLS)

  legacy = {
      "rx_cell": rx_cell,
      "rx_val": grid_value(grid_d, rx_cell) if rx_cell else None,
      "a0_cell": avg_cell,
      "a0_val": grid_value(grid_d, avg_cell) if avg_cell else None,
  }
  return {
      "name": title,
      "hidden": str(state).lower() != "visible",
      "kind": kind,
      "layout": layout,
      "legacy": legacy,
      "grid_f": grid_f,
      "grid_d": grid_d,
      "a0_rows": a0_rows,
      "a0_vals": a0_vals,
      "th": th,
  }


def load_file_info(path):
  """讀一個 Excel 檔，整理成資訊 dict（唯讀模式，比較快）。失敗時 error 欄位有說明。"""
  info = {
      "path": path,
      "filename": os.path.basename(path),
      "mtime": None,
      "size": None,
      "error": None,
      "sheets": [],
  }
  try:
    stt = os.stat(path)
    info["mtime"] = stt.st_mtime
    info["size"] = stt.st_size
    raw = []
    wb_f = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
      for ws in wb_f.worksheets:
        raw.append(
            (ws.title, getattr(ws, "sheet_state", "visible"), _read_grid(ws))
        )
    finally:
      wb_f.close()
    wb_d = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
      for title, state, grid_f in raw:
        info["sheets"].append(
            build_sheet_info(title, state, grid_f, wb_d[title])
        )
    finally:
      wb_d.close()
  except Exception as e:
    info["error"] = f"{type(e).__name__}: {e}"
  return info




HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)  # repo 根目錄（app/ 的上一層）
DATA_DIR = os.path.realpath(os.path.join(ROOT, "電阻"))  # ← 要換資料夾就改這裡（vercel.json 的 includeFiles 也要一起改）
EXTS = (".xlsx", ".xlsm")  # openpyxl 不支援舊的 .xls


def _safe(rel):
  """只允許 _data 底下的檔案（擋掉 ../ 之類的路徑）。"""
  p = os.path.realpath(os.path.join(DATA_DIR, rel))
  if p != DATA_DIR and not p.startswith(DATA_DIR + os.sep):
    return None
  return p


def list_files():
  out = []
  for root, _d, names in os.walk(DATA_DIR):
    for n in names:
      if n.lower().endswith(EXTS) and not n.startswith(("~$", "X")):
        full = os.path.join(root, n)
        with open(full, "rb") as fh:
          digest = hashlib.md5(fh.read()).hexdigest()[:16]  # 檔案指紋：內容變了前端快取就作廢
        out.append({"path": os.path.relpath(full, DATA_DIR).replace(os.sep, "/"), "size": os.path.getsize(full), "hash": digest})
  out.sort(key=lambda x: x["path"].lower())
  return out


def file_info(rel):
  full = _safe(rel)
  if not full or not os.path.isfile(full) or not full.lower().endswith(EXTS):
    return None
  info = load_file_info(full)
  info["path"] = rel
  info.pop("mtime", None)
  info.pop("size", None)
  for sh in info["sheets"]:
    sh["a0_rows"] = list(sh["a0_rows"])
    sh["a0_vals"] = list(sh["a0_vals"])
  return info


app = Flask(__name__)


@app.get("/api/kz")
def api_kz():
  op = request.args.get("op", "list")
  try:
    if op == "list":
      res = jsonify({"files": list_files()})
    elif op == "file":
      info = file_info(request.args.get("path", ""))
      if info is None:
        return jsonify({"error": "找不到檔案"}), 404
      res = app.response_class(json.dumps(info, ensure_ascii=False, default=str), mimetype="application/json")
    else:
      return jsonify({"error": "未知的 op"}), 400
  except Exception as e:
    return jsonify({"error": f"{type(e).__name__}: {e}"}), 500
  res.headers["Cache-Control"] = "no-store"
  return res


# ---- 網頁本身也由 Python 回傳（網頁檔放在 repo 根目錄的 web/）----
# 只開放 web/ 底下的檔案；電阻/ 不在這裡面，所以不會被人直接下載。
WEB = os.path.join(ROOT, "web")


def _page(p):
  res = send_from_directory(WEB, p)
  # vendor 的大檔（SheetJS、Plotly）可以讓瀏覽器快取，少打擾函式；其他檔案每次重抓
  res.headers["Cache-Control"] = "public, max-age=86400" if p.startswith("vendor/") else "no-cache"
  res.headers["X-Content-Type-Options"] = "nosniff"
  return res


@app.get("/")
def web_index():
  return _page("index.html")


@app.get("/<path:p>")
def web_file(p):
  return _page(p)


if __name__ == "__main__":
  app.run(port=8000, debug=False)
