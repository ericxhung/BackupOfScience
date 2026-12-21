"""小動畫工具：依時間計算；畫面卡住時動畫從卡住的地方接著走，不會直接跳到結束；每格畫得慢時會跳過幾格趕上時間。

  animate(widget, 秒數, step, done=None)   在 N 秒內把 t 從 0 變到 1，每格呼叫 step(t)
  fade_in(視窗, 秒數)                      視窗從透明淡入（需要作業系統支援 -alpha，Windows 沒問題）
  smooth_to(bar, 目標值)                   讓 ttk.Progressbar 平滑滑到目標值
  set_enabled(False)                       關掉所有「裝飾性」動畫（AppShell.ANIMATIONS 會呼叫它）

注意：動畫靠 after() 跑，所以主執行緒被長時間佔住（例如一個沒有 update() 的迴圈）時，
動畫不會動，只會在下次有空時跳到目前時間該在的位置。
"""

import time
import tkinter as tk

_STATE = {"enabled": True}
FRAME_MS = 15  # Windows 的計時器大約 15 毫秒才跳一次，設得更小也沒用


def set_enabled(value):
  _STATE["enabled"] = bool(value)


def is_enabled():
  return _STATE["enabled"]


def ease_out(t):
  """先快後慢（三次方）。"""
  return 1 - (1 - t) ** 3


def ease_in_out(t):
  return 4 * t * t * t if t < 0.5 else 1 - (-2 * t + 2) ** 3 / 2


class Animation:
  """animate() 回傳的控制把手，可以 cancel()。"""

  def __init__(self):
    self.running = True
    self._job = None
    self._widget = None

  def cancel(self):
    self.running = False
    if self._job is not None and self._widget is not None:
      try:
        self._widget.after_cancel(self._job)
      except Exception:
        pass
    self._job = None


def animate(widget, duration, step, done=None, ease=ease_out, force=False, delay=0.0, max_dt=0.05):
  """在 duration 秒內呼叫 step(進度 0→1)。

  動畫被關掉（ANIMATIONS = False）時，直接 step(1.0) 再 done()，不排程。
  force=True 表示這是「功能性」動畫（例如 Toast 要自己計時），不受總開關影響。
  max_dt：第一格最多只算這麼多秒（避開剛開啟時的排版卡頓），之後每格最多算 0.1 秒。
  畫面卡住時，動畫會從卡住的地方接著走，不會一下子跳到結束而看不到。
  """
  anim = Animation()
  anim._widget = widget
  if not (_STATE["enabled"] or force) or duration <= 0:
    anim.running = False
    try:
      step(1.0)
      if done:
        done()
    except tk.TclError:
      pass
    return anim

  clock = {"elapsed": -float(delay), "last": time.monotonic(), "first": True}

  def tick():
    anim._job = None
    if not anim.running:
      return
    try:
      if not widget.winfo_exists():
        anim.running = False
        return
      now = time.monotonic()
      # 第一格最多算 max_dt（避開剛開啟時的排版卡頓）；之後最多算 0.1 秒：
      # 每格畫得慢時，動畫會跳過幾格趕上時間，而不是變成慢動作。
      cap = max_dt if clock["first"] else max(max_dt, 0.1)
      clock["first"] = False
      clock["elapsed"] += min(now - clock["last"], cap)
      clock["last"] = now
      if clock["elapsed"] < 0:  # 還在等 delay
        anim._job = widget.after(FRAME_MS, tick)
        return
      t = min(1.0, clock["elapsed"] / duration)
      step(ease(t))
      if t >= 1.0:
        anim.running = False
        if done:
          done()
        return
      anim._job = widget.after(FRAME_MS, tick)
    except tk.TclError:
      anim.running = False

  # 第 0 格立刻畫（有 delay 時等時間到了才開始）
  if delay <= 0:
    try:
      step(ease(0.0))
    except tk.TclError:
      anim.running = False
      return anim
  anim._job = widget.after(FRAME_MS, tick)
  return anim


def set_alpha(win, value):
  try:
    win.attributes("-alpha", value)
    return True
  except tk.TclError:
    return False


def fade_in(win, duration=0.25, on_done=None):
  """視窗淡入。呼叫前請先確定視窗已經 deiconify（或馬上要 deiconify）。"""
  if not _STATE["enabled"]:
    set_alpha(win, 1.0)
    if on_done:
      on_done()
    return None

  def finish():
    set_alpha(win, 1.0)  # Windows 上 alpha=1.0 會解除分層視窗，之後畫面不會變慢
    if on_done:
      on_done()

  return animate(win, duration, lambda t: set_alpha(win, t), done=finish)


def smooth_to(bar, target, duration=0.25):
  """讓 ttk.Progressbar 的 value 平滑地滑到 target（上一個動畫沒跑完會接著上次位置）。"""
  old = getattr(bar, "_smooth_anim", None)
  if old is not None:
    old.cancel()
  try:
    start_value = float(bar["value"])
  except (tk.TclError, ValueError):
    return None

  def step(t):
    bar["value"] = start_value + (target - start_value) * t

  def done():
    bar._smooth_anim = None

  bar._smooth_anim = animate(bar, duration, step, done)
  return bar._smooth_anim
