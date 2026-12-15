"""預設的啟動畫面：無邊框小視窗＋動畫＋目前進行的項目＋進度條。

兩種動畫（由 main.py 的 SPLASH_ANIMATION 決定）：
  "spin"  轉圈（預設）。
  "slide" 指定的圖檔：滑入 → 停住 → 滑出 → 重複（時間、方向可調，見 SPLASH_SLIDE）。
          圖檔支援 .png、.gif，以及 .ico（tkinter 讀不了 .ico，所以這裡自己讀，不用 Pillow）。

全部用 tk.Canvas 畫（不用 ttk 元件），因為它要在 sv-ttk 主題套用「之前」就顯示出來，
這樣才能做到點下去馬上有畫面；顏色直接取自 PAL，所以會跟目前主題（淺色／科技深色）一致。

想做自己的啟動動畫：在 main.py 的 App 裡覆寫 make_splash()，回傳任何有下面三個方法的物件即可：
    set_status(text, done, total)   # 目前做到哪（文字、已完成幾步、總共幾步）
    tick()                          # 大約每 16 毫秒被呼叫一次，用來更新動畫
    destroy()                       # 關閉
注意：它可能在主題、字體都還沒準備好時就被建立，請不要依賴 ttk 樣式（例如 "H2.TLabel"）。
"""

import base64
import struct
import time
import tkinter as tk
import zlib

from .theme import PAL

# 滑動動畫的預設設定（SPLASH_SLIDE 只需要寫想改的項目）
DEFAULT_SLIDE = {"from": "left", "to": "right", "in": 0.3, "hold": 0.8, "out": 0.3, "gap": 0.0}
_PNG_SIG = b"\x89PNG\r\n\x1a\n"


# ---------------------------------------------------------------- 滑動時間軸（純計算）
def slide_x(t, canvas_w, img_w, cfg):
  """經過 t 秒時，圖「中心點」的 x 座標。

  一輪 = 滑入(in) → 停住(hold) → 滑出(out) → 空檔(gap)，然後從頭重複。
  滑入越接近定位越慢，滑出越滑越快。圖在畫布外面時（起點、終點、空檔）看不到。
  gap = 0 時，下一輪的滑入會緊接在滑出之後，中間沒有停頓。
  """
  c = dict(DEFAULT_SLIDE)
  c.update(cfg or {})
  cx = canvas_w / 2
  left, right = -img_w / 2, canvas_w + img_w / 2
  start = left if c["from"] == "left" else right
  end = right if c["to"] == "right" else left
  t_in, hold, t_out, gap = (max(float(c[k]), 0.0) for k in ("in", "hold", "out", "gap"))
  cycle = t_in + hold + t_out + gap
  if cycle <= 0:
    return cx
  t %= cycle
  if t < t_in:
    p = t / t_in
    return start + (cx - start) * (1 - (1 - p) ** 3)  # 先快後慢
  t -= t_in
  if t < hold:
    return cx
  t -= hold
  if t < t_out:
    p = t / t_out
    return cx + (end - cx) * (p ** 3)  # 先慢後快
  return end  # 空檔：圖在畫面外


# ---------------------------------------------------------------- 讀 .ico（不用 Pillow）
def _png_bytes(w, h, rows_rgba):
  """把 RGBA 像素（由上到下的每一列，各 w*4 位元組）編成 PNG 位元組。"""
  raw = b"".join(b"\x00" + bytes(r) for r in rows_rgba)

  def chunk(tag, body):
    return struct.pack(">I", len(body)) + tag + body + struct.pack(">I", zlib.crc32(tag + body))

  return (
      _PNG_SIG
      + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
      + chunk(b"IDAT", zlib.compress(raw, 6))
      + chunk(b"IEND", b"")
  )


def _dib_to_png(data):
  """把 .ico 裡的 DIB（舊式點陣圖）畫面轉成 PNG；只支援 24、32 位元。"""
  hdr, dw, dh, _planes, bpp, comp = struct.unpack_from("<IiiHHI", data, 0)
  clr_used = struct.unpack_from("<I", data, 32)[0]
  if comp != 0 or bpp not in (24, 32):
    raise ValueError(f"不支援的 .ico 畫面格式（{bpp} 位元）")
  w, h = dw, abs(dh) // 2  # 高度是「圖＋遮罩」兩份加起來
  stride = ((w * bpp + 31) // 32) * 4
  px_off = hdr + clr_used * 4
  mask_off = px_off + stride * h
  mask_stride = ((w + 31) // 32) * 4
  if mask_off > len(data) or w <= 0 or h <= 0:
    raise ValueError(".ico 畫面資料不完整")
  has_mask = mask_off + mask_stride * h <= len(data)

  rows = []
  for t in range(h):  # t＝由上數下來第幾列；檔案裡是由下往上存
    r = h - 1 - t
    src = data[px_off + r * stride: px_off + r * stride + w * (bpp // 8)]
    out = bytearray(w * 4)
    if bpp == 32:
      out[0::4], out[1::4], out[2::4], out[3::4] = src[2::4], src[1::4], src[0::4], src[3::4]
    else:
      out[0::4], out[1::4], out[2::4], out[3::4] = src[2::3], src[1::3], src[0::3], b"\xff" * w
    # 24 位元、或 32 位元但完全沒有透明度資訊時，用遮罩決定哪裡透明（遮罩 1＝透明）
    if has_mask and (bpp == 24 or not any(out[3::4])):
      m = data[mask_off + r * mask_stride: mask_off + r * mask_stride + mask_stride]
      for x in range(w):
        out[x * 4 + 3] = 0 if (m[x >> 3] >> (7 - (x & 7))) & 1 else 255
    rows.append(out)
  return _png_bytes(w, h, rows)


def ico_to_png(path, want_px=128):
  """讀 .ico，挑出尺寸最接近 want_px 的畫面，回傳 PNG 位元組（不縮放，所以邊緣最清楚）。"""
  with open(path, "rb") as f:
    raw = f.read()
  _res, kind, count = struct.unpack_from("<HHH", raw, 0)
  if kind != 1 or count < 1:
    raise ValueError("不是有效的 .ico 檔")
  entries = []
  for i in range(count):
    w, h, _c, _r, _pl, _bpp, size, offset = struct.unpack_from("<BBBBHHII", raw, 6 + 16 * i)
    entries.append((w or 256, h or 256, size, offset))
  # 尺寸最接近的排前面（一樣近就選大的）；排前面的讀不了就換下一個
  entries.sort(key=lambda e: (abs(e[1] - want_px), -e[1]))
  last_err = None
  for _w, _h, size, offset in entries:
    data = raw[offset:offset + size]
    try:
      return data if data[:8] == _PNG_SIG else _dib_to_png(data)
    except Exception as e:  # noqa: BLE001 - 換下一個畫面試試
      last_err = e
  raise ValueError(f"讀不了這個 .ico：{last_err}")


def load_photo(master, path, want_px=128):
  """載入 .png／.gif／.ico 成 tk.PhotoImage（.ico 由上面的讀取器轉成 PNG）。"""
  if path.lower().endswith(".ico"):
    data = base64.b64encode(ico_to_png(path, want_px)).decode("ascii")
    return tk.PhotoImage(master=master, data=data)
  return tk.PhotoImage(master=master, file=path)


# ---------------------------------------------------------------- 啟動畫面
class Splash(tk.Toplevel):
  def __init__(self, app, title, w=420, h=230, photo=None, slide=None):
    """photo：tk.PhotoImage；有給就用「滑動圖片」動畫，沒給就用轉圈動畫。"""
    super().__init__(app)
    self.overrideredirect(True)  # 無邊框
    px = app.px
    w = px(w)
    fam = app._pick_base_family() if hasattr(app, "_pick_base_family") else "TkDefaultFont"

    # 版面（由上到下）：標題、動畫區、狀態文字、進度條
    self._photo = photo
    if photo is None:
      h = px(h)
      anim_cy, status_y, bar_y0 = px(100), px(160), px(190)  # 轉圈版：維持原本的位置
    else:
      iw, ih = photo.width(), photo.height()
      anim_cy = px(38) + px(26) + ih // 2
      status_y = anim_cy + ih // 2 + px(26)
      bar_y0 = status_y + px(28)
      h = bar_y0 + px(6) + px(28)
    bar_y1 = bar_y0 + px(6)

    x = (self.winfo_screenwidth() - w) // 2
    y = (self.winfo_screenheight() - h) // 3
    self.geometry(f"{w}x{h}+{x}+{y}")
    self.configure(bg=PAL["card_border"])  # 外框 1 像素
    try:
      self.attributes("-topmost", True)
    except tk.TclError:
      pass

    cv = tk.Canvas(self, bg=PAL["card"], highlightthickness=0, bd=0)
    cv.pack(fill="both", expand=True, padx=1, pady=1)
    self._cv = cv
    cx = w // 2

    cv.create_text(cx, px(38), text=title, fill=PAL["fg"], font=(fam, 16, "bold"))

    if photo is None:
      # 轉圈動畫：淡色底圈＋一段會轉的亮弧
      r, lw = px(24), px(5)
      box = (cx - r, anim_cy - r, cx + r, anim_cy + r)
      cv.create_oval(*box, outline=PAL["card_border"], width=lw)
      self._arc = cv.create_arc(
          *box, start=0, extent=100, style="arc", outline=PAL["accent"], width=lw
      )
      self._angle = 0
    else:
      # 滑動圖片：位置每次 tick 由「經過的時間」算出來（時間停頓後不會變快或變慢）
      self._slide = slide
      self._cw = w - 2  # 畫布實際寬度（扣掉左右各 1 像素外框）
      self._iw = iw
      self._anim_cy = anim_cy
      self._t0 = time.monotonic()
      self._img = cv.create_image(
          slide_x(0.0, self._cw, iw, slide), anim_cy, image=photo, anchor="center"
      )

    self._txt = cv.create_text(
        cx, status_y, text="準備中…", fill=PAL["muted"], font=(fam, 10)
    )

    # 進度條：底色＋會變長的色塊
    self._bx0, self._bw = cx - px(150), px(300)
    self._by0, self._by1 = bar_y0, bar_y1
    cv.create_rectangle(
        self._bx0, self._by0, self._bx0 + self._bw, self._by1,
        fill=PAL["card_border"], outline="",
    )
    self._fill = cv.create_rectangle(
        self._bx0, self._by0, self._bx0, self._by1, fill=PAL["accent"], outline=""
    )

  def set_status(self, text, done, total):
    shown = text if len(text) <= 40 else text[:37] + "…"
    self._cv.itemconfigure(self._txt, text=shown or "準備中…")
    frac = min(max(done / total, 0.0), 1.0) if total else 0.0
    self._cv.coords(
        self._fill, self._bx0, self._by0, self._bx0 + self._bw * frac, self._by1
    )

  def tick(self):
    if self._photo is None:
      self._angle = (self._angle - 9) % 360
      self._cv.itemconfigure(self._arc, start=self._angle)
    else:
      x = slide_x(time.monotonic() - self._t0, self._cw, self._iw, self._slide)
      self._cv.coords(self._img, x, self._anim_cy)
