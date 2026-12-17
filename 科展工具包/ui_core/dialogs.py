"""共用小視窗：進度視窗、用系統程式開檔。（原本在 dialogs.py，不含 RangeDialog）"""

import os
import subprocess
import sys
import time
import tkinter as tk
from tkinter import messagebox, ttk

from . import anim


def open_file(path):
  """用系統預設程式開啟檔案。"""
  try:
    if sys.platform == "win32":
      os.startfile(path)
    elif sys.platform == "darwin":
      subprocess.Popen(["open", path])
    else:
      subprocess.Popen(["xdg-open", path])
    return True
  except Exception as e:
    messagebox.showerror("開啟失敗", f"無法開啟檔案：\n{path}\n\n{e}")
    return False


class ProgressWindow(tk.Toplevel):
  """讀取檔案時的進度視窗（可按取消）。

  用法：
    prog = ProgressWindow(app, parent, "標題", 總數)
    for ...:
      if prog.cancelled: break
      prog.set_text("正在處理 xxx")
      ...做事...
      prog.step()
    prog.close()
  """

  def __init__(self, app, parent, title, total):
    super().__init__(parent)
    self.title(title)
    self.cancelled = False
    self._last_step = time.monotonic()
    self.resizable(False, False)
    bg = getattr(app, "theme_bg", None)
    if bg:
      self.configure(bg=bg)
    body = ttk.Frame(self, padding=16)
    body.pack(fill="both", expand=True)
    self.lbl = ttk.Label(body, text="準備中…", width=56)
    self.lbl.pack(anchor="w")
    self.bar = ttk.Progressbar(body, maximum=max(total, 1), length=440)
    self.bar.pack(pady=10)
    ttk.Button(body, text="取消", command=self._cancel).pack()
    self.protocol("WM_DELETE_WINDOW", self._cancel)
    self.update_idletasks()
    top = parent.winfo_toplevel()
    w, h = self.winfo_reqwidth(), self.winfo_reqheight()
    x = top.winfo_rootx() + (top.winfo_width() - w) // 2
    y = top.winfo_rooty() + (top.winfo_height() - h) // 2
    self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    self.transient(top)
    self.grab_set()
    self.update()

  def set_text(self, text):
    if len(text) > 56:
      text = text[:53] + "…"
    self.lbl.config(text=text)
    self.update()

  def step(self):
    now = time.monotonic()
    interval, self._last_step = now - self._last_step, now
    start = float(self.bar["value"])
    end = start + 1
    # 這一步花得越久，進度條滑動越久（最多 0.2 秒、最多佔這一步時間的 15%）；
    # 步驟很快（< 0.2 秒）時不滑動，所以不會拖慢大量小步驟。
    dur = min(0.2, 0.15 * interval) if anim.is_enabled() else 0
    if dur >= 0.03:
      t0 = time.monotonic()
      while True:
        t = min(1.0, (time.monotonic() - t0) / dur)
        self.bar["value"] = start + (end - start) * anim.ease_out(t)
        self.update()
        if t >= 1.0 or self.cancelled:
          break
        time.sleep(anim.FRAME_MS / 1000)
    self.bar["value"] = end
    self.update()

  def _cancel(self):
    self.cancelled = True

  def close(self):
    try:
      self.grab_release()
      self.destroy()
    except tk.TclError:
      pass
