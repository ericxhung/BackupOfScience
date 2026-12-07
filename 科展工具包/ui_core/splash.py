"""預設的啟動畫面：無邊框小視窗＋轉圈動畫＋目前進行的項目＋進度條。

全部用 tk.Canvas 畫（不用 ttk 元件），因為它要在 sv-ttk 主題套用「之前」就顯示出來，
這樣才能做到點下去馬上有畫面；顏色直接取自 PAL，所以會跟目前主題（淺色／科技深色）一致。

想做自己的啟動動畫：在 main.py 的 App 裡覆寫 make_splash()，回傳任何有下面三個方法的物件即可：
    set_status(text, done, total)   # 目前做到哪（文字、已完成幾步、總共幾步）
    tick()                          # 大約每 16 毫秒被呼叫一次，用來更新動畫
    destroy()                       # 關閉
注意：它可能在主題、字體都還沒準備好時就被建立，請不要依賴 ttk 樣式（例如 "H2.TLabel"）。
"""

import tkinter as tk

from .theme import PAL


class Splash(tk.Toplevel):
  def __init__(self, app, title, w=420, h=230):
    super().__init__(app)
    self.overrideredirect(True)  # 無邊框
    px = app.px
    w, h = px(w), px(h)
    x = (self.winfo_screenwidth() - w) // 2
    y = (self.winfo_screenheight() - h) // 3
    self.geometry(f"{w}x{h}+{x}+{y}")
    self.configure(bg=PAL["card_border"])  # 外框 1 像素
    try:
      self.attributes("-topmost", True)
    except tk.TclError:
      pass

    fam = app._pick_base_family() if hasattr(app, "_pick_base_family") else "TkDefaultFont"
    cv = tk.Canvas(self, bg=PAL["card"], highlightthickness=0, bd=0)
    cv.pack(fill="both", expand=True, padx=1, pady=1)
    self._cv = cv
    cx = w // 2

    cv.create_text(cx, px(38), text=title, fill=PAL["fg"], font=(fam, 16, "bold"))

    # 轉圈動畫：淡色底圈＋一段會轉的亮弧
    r, cy, lw = px(24), px(100), px(5)
    box = (cx - r, cy - r, cx + r, cy + r)
    cv.create_oval(*box, outline=PAL["card_border"], width=lw)
    self._arc = cv.create_arc(
        *box, start=0, extent=100, style="arc", outline=PAL["accent"], width=lw
    )
    self._angle = 0

    self._txt = cv.create_text(
        cx, px(160), text="準備中…", fill=PAL["muted"], font=(fam, 10)
    )

    # 進度條：底色＋會變長的色塊
    self._bx0, self._bw = cx - px(150), px(300)
    self._by0, self._by1 = px(190), px(196)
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
    self._angle = (self._angle - 9) % 360
    self._cv.itemconfigure(self._arc, start=self._angle)
