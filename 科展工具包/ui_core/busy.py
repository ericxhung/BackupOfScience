"""BusySpinner：小小的忙碌轉圈元件（跟啟動畫面同風格），放在模式裡表示「正在做事」。

用法：
    sp = BusySpinner(parent, app, size=28)
    sp.pack(side="left")
    sp.start()      # 開始轉
    sp.stop()       # 停下來並清空
缺點：轉圈靠 after() 轉，工作如果佔住主執行緒（沒有 update() 的迴圈），轉圈也會跟著停。
長工作請放背景執行緒，或在迴圈裡定期 update()。
"""

import time
import tkinter as tk

from .anim import FRAME_MS
from .theme import PAL


class BusySpinner(tk.Canvas):
  def __init__(self, parent, app, size=28):
    s = app.px(size)
    super().__init__(parent, width=s, height=s, highlightthickness=0, bd=0,
                     bg=getattr(app, "theme_bg", PAL["card"]))
    self.app = app
    self._s = s
    self._job = None
    self._t0 = 0.0
    self.bind("<Destroy>", lambda e: self.stop(clear=False), add="+")

  def start(self):
    if self._job is None:
      self._t0 = time.monotonic()
      self._tick()

  def stop(self, clear=True):
    if self._job is not None:
      try:
        self.after_cancel(self._job)
      except tk.TclError:
        pass
      self._job = None
    if clear:
      try:
        self.delete("all")
      except tk.TclError:
        pass

  def _tick(self):
    try:
      self.configure(bg=getattr(self.app, "theme_bg", PAL["card"]))  # 主題切換後顏色跟著變
      self.delete("all")
      pad = max(2, self._s // 8)
      w = max(2, self._s // 9)
      box = (pad, pad, self._s - pad, self._s - pad)
      self.create_oval(*box, outline=PAL["card_border"], width=w)
      angle = -((time.monotonic() - self._t0) * 270) % 360
      self.create_arc(*box, start=angle, extent=100, style="arc", outline=PAL["accent"], width=w)
      self._job = self.after(FRAME_MS * 2, self._tick)
    except tk.TclError:
      self._job = None
