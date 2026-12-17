"""Toast：右下角滑進來、停幾秒、淡出的小提示訊息（不用按確定、不擋操作）。

用法（在模式裡）：
    self.app.toast("已儲存")
    self.app.toast("找不到檔案", kind="warn", seconds=4)
kind：info（預設，藍）、ok（綠）、warn（紅）。點一下訊息可以提早關掉。

Toast 是「功能」不是裝飾：ANIMATIONS = False 時仍會顯示，只是沒有滑入淡出。
"""

import tkinter as tk

from . import anim
from .theme import PAL

_KIND_COLOR = {"info": "accent", "ok": None, "warn": "warn"}
_OK_GREEN = {"light": "#2e8b57", "dark": "#4cd18a"}


class Toast(tk.Toplevel):
  def __init__(self, app, text, kind="info", seconds=2.5):
    super().__init__(app)
    self.app = app
    self.overrideredirect(True)
    self.withdraw()
    self._closing = False
    self._seconds = max(0.5, float(seconds))
    self._anim = None
    self._after_id = None

    if kind == "ok":
      bar_color = _OK_GREEN["dark" if PAL["dark"] else "light"]
    else:
      bar_color = PAL[_KIND_COLOR.get(kind) or "accent"]

    border = tk.Frame(self, bg=PAL["card_border"])
    border.pack(fill="both", expand=True)
    body = tk.Frame(border, bg=PAL["card"])
    body.pack(fill="both", expand=True, padx=1, pady=1)
    tk.Frame(body, bg=bar_color, width=app.px(5)).pack(side="left", fill="y")
    self.lbl = tk.Label(
        body, text=text, bg=PAL["card"], fg=PAL["fg"], justify="left",
        font=(getattr(app, "base_family", "TkDefaultFont"), 11),
        wraplength=app.px(320), padx=app.px(14), pady=app.px(10),
    )
    self.lbl.pack(side="left")
    for w in (self, border, body, self.lbl):
      w.bind("<Button-1>", lambda e: self.close())

    self.update_idletasks()
    self.w, self.h = self.winfo_reqwidth(), self.winfo_reqheight()
    stack = app.__dict__.setdefault("_toasts", [])
    stack.append(self)
    self._place(0)
    self.deiconify()
    self.lift()

    # 滑進來（從右邊多 40px 的位置）＋淡入，然後等一下再淡出
    dx = app.px(40)
    anim.set_alpha(self, 0.0 if anim.is_enabled() else 0.97)
    self._anim = anim.animate(
        self, 0.25,
        lambda t: (self._place(int(dx * (1 - t))), anim.set_alpha(self, 0.97 * t)),
        done=self._schedule_close,
    )

  # 目前這則在堆疊中的位置（最新的在最下面，較舊的往上推）
  def _target_xy(self):
    app = self.app
    stack = [t for t in app.__dict__.get("_toasts", []) if t.winfo_exists()]
    gap = app.px(8)
    y_off = 0
    for t in reversed(stack):
      if t is self:
        break
      y_off += t.h + gap
    margin = app.px(16)
    x = app.winfo_rootx() + app.winfo_width() - self.w - margin
    y = app.winfo_rooty() + app.winfo_height() - self.h - margin - y_off
    return x, y

  def _place(self, dx):
    try:
      x, y = self._target_xy()
      self.geometry(f"+{x + dx}+{y}")
    except tk.TclError:
      pass

  def _schedule_close(self):
    if not self._closing:
      self._after_id = self.after(int(self._seconds * 1000), self.close)

  def close(self):
    if self._closing:
      return
    self._closing = True
    if self._anim is not None:
      self._anim.cancel()
    if self._after_id is not None:
      try:
        self.after_cancel(self._after_id)
      except tk.TclError:
        pass
    anim.animate(
        self, 0.25, lambda t: anim.set_alpha(self, 0.97 * (1 - t)), done=self._destroy,
    )

  def _destroy(self):
    stack = self.app.__dict__.get("_toasts", [])
    if self in stack:
      stack.remove(self)
    try:
      self.destroy()
    except tk.TclError:
      pass
    # 其他訊息補位（直接跳過去，不做動畫）
    for t in list(stack):
      try:
        if t.winfo_exists() and not t._closing:
          t._place(0)
      except tk.TclError:
        pass


def show_toast(app, text, kind="info", seconds=2.5):
  try:
    return Toast(app, text, kind, seconds)
  except tk.TclError:
    return None
