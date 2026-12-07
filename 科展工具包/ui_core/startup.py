"""優先載入項：在主視窗出現之前先執行的工作（檢查相依、載入資料、檢查更新…）。

用法跟 modes 很像：在 startup 資料夾放一個 .py 檔，裡面寫一個繼承 StartupTask 的類別，
程式啟動時會自動掃描、依 order 排序、一項一項執行。（範本見 startup/_template_startup.py）

執行流程（由 AppShell 負責）：
  1. 程式一開，主視窗先藏起來、**立刻**顯示啟動畫面（讓人覺得「點下去馬上有反應」）。
  2. 啟動畫面在背景繼續轉的同時，依序做：套用主題與字體 → 掃描並執行優先項 → 準備共用資料
     → 載入各模式 → 建立畫面。全部好了，才顯示主視窗並關掉啟動畫面。
  3. 想晚一點才顯示啟動畫面（很快做完就不閃一下）：SPLASH_DELAY 設大於 0。
  4. 任何一項失敗（出錯、逾時）都「只記錄、繼續啟動」：寫進 error_log.txt，主頁用紅字提醒。
  5. 各項的回傳值會放進 app.startup_results["類別名稱"]，之後 init_shared_state() 和各模式都能取用。

【重要限制】
  - 預設每一項在「背景執行緒」跑，這樣啟動畫面的動畫才不會卡住。
    背景執行緒裡**不可以碰任何 tkinter 東西**（視窗、tk.StringVar…），會當機。
    需要用到 tkinter 的項目，請設 threaded = False（缺點：它執行時啟動畫面會停住）。
  - 逾時（timeout）只是「不再等它、繼續啟動」，背景那一項其實還在跑，沒辦法強制停止。
    所以連網之類的項目，請自己也設連線逾時（例如 urllib 的 timeout=3）。
  - 這個階段 sv-ttk 已經載入，所以「檢查 sv-ttk 有沒有安裝」不能放在這裡（沒裝的話程式根本到不了這一步）。
"""

import importlib
import os
import pkgutil
import sys
import threading
import time
import traceback

from .paths import app_dir


class StartupTask:
  """一個優先載入項。子類別要做的事：設定 title、order，並實作 run()。"""

  title = "準備中…"  # 顯示在啟動畫面上的文字
  order = 100  # 執行順序，數字小的先做
  timeout = 10  # 最多等幾秒；None＝一直等（不建議）
  threaded = True  # True＝在背景執行緒跑（不能碰 tkinter）；False＝在主執行緒跑

  def run(self, ctx):
    """做事的地方。回傳值（可以是 None）會放進 ctx.results / app.startup_results。

    ctx.results：前面已經做完的項目的回傳值（字典，key 是類別名稱）。
    ctx.set_text("…")：更新啟動畫面上的小字，例如「已讀取 3/10 個檔案」。
    """
    raise NotImplementedError("請在子類別實作 run()")


class StartupContext:
  """交給每個優先項的工具箱。"""

  def __init__(self, results):
    self.results = results
    self.text = ""

  def set_text(self, text):
    self.text = str(text)


def _log_error(name, text):
  """把失敗寫進 error_log.txt（跟程式其他錯誤記在同一個檔案）。"""
  try:
    with open(os.path.join(app_dir(), "error_log.txt"), "a", encoding="utf-8") as f:
      f.write(time.strftime("[%Y-%m-%d %H:%M:%S] ") + f"啟動項「{name}」失敗\n{text}\n\n")
  except OSError:
    pass


def discover_tasks(package_name="startup", fallback_names=()):
  """自動掃描 startup 資料夾。回傳 (優先項類別清單, 載入失敗清單 [(檔名, 錯誤訊息)])。

  規則跟 modes 一樣：檔名不是 _ 開頭、也不是 base.py，裡面繼承 StartupTask 的類別都會被收進來。
  沒有 startup 資料夾也沒關係，就當作沒有優先項。
  fallback_names：打包成 exe 後，保底再加進去找的檔名（不含 .py）。
  """
  classes, errors = [], []
  try:
    pkg = importlib.import_module(package_name)
  except ModuleNotFoundError as e:
    if e.name == package_name:  # 專案根本沒有這個資料夾
      return [], []
    return [], [(package_name, f"{type(e).__name__}: {e}")]
  except Exception as e:
    return [], [(package_name, f"{type(e).__name__}: {e}")]

  names = {m.name for m in pkgutil.iter_modules(pkg.__path__)}
  if getattr(sys, "frozen", False):
    names |= set(fallback_names)

  for name in sorted(names):
    if name.startswith("_") or name == "base":
      continue
    try:
      mod = importlib.import_module(f"{package_name}.{name}")
    except Exception as e:
      errors.append((name, f"載入失敗 {type(e).__name__}: {e}"))
      continue
    for obj in vars(mod).values():
      if (
          isinstance(obj, type)
          and issubclass(obj, StartupTask)
          and obj is not StartupTask
          and obj.__module__ == mod.__name__
      ):
        classes.append(obj)

  classes.sort(key=lambda c: (c.order, c.__name__))
  return classes, errors


class StartupRunner:
  """依序執行優先項與內部步驟，同時讓啟動畫面的動畫持續。由 AppShell 使用，專案一般不用直接碰它。

  make_splash：沒有參數的函式，回傳啟動畫面物件（要有 set_status(text, done, total)、
               tick()、destroy() 三個方法）；回傳 None 或出錯就不顯示畫面。
  delay：開始後超過幾秒才顯示啟動畫面（0＝馬上顯示）。
  min_seconds：啟動畫面一旦出現，至少停留幾秒（讓動畫看得完）。
  extra_steps：除了優先項之外，還有幾個內部步驟（只用來算進度條）。
  """

  def __init__(self, app, task_classes, make_splash, delay=0.0, min_seconds=0.0, extra_steps=0):
    self.app = app
    self.task_classes = task_classes
    self.make_splash = make_splash
    self.delay = delay
    self.min_seconds = min_seconds
    self.extra_steps = extra_steps
    self.results = {}
    self.errors = []  # [(名稱, 錯誤訊息)]
    self.splash = None
    self._splash_failed = False
    self._splash_since = None
    self._t0 = time.monotonic()
    self._title = ""
    self._done = 0
    self._ctx = StartupContext(self.results)

  # ----- 內部 -----
  def _total(self):
    return len(self.task_classes) + self.extra_steps

  def _fail(self, name, message, tb_text=None):
    self.errors.append((name, message))
    _log_error(name, tb_text or message)

  def _pump(self):
    """顯示／更新啟動畫面，並讓視窗處理事件（動畫才會動）。只能在主執行緒呼叫。"""
    if (
        self.splash is None
        and not self._splash_failed
        and self.make_splash is not None
        and time.monotonic() - self._t0 >= self.delay
    ):
      try:
        self.splash = self.make_splash()
        self._splash_since = time.monotonic()
      except Exception:
        self._splash_failed = True
        _log_error("啟動畫面", traceback.format_exc())
    if self.splash is not None:
      try:
        text = f"{self._title}  {self._ctx.text}".strip()
        self.splash.set_status(text, self._done, self._total())
        self.splash.tick()
      except Exception:
        pass
    self.app.update()

  # ----- 對外 -----
  def start(self):
    """一開始就呼叫：馬上把啟動畫面顯示出來。"""
    self._title = "啟動中…"
    self._pump()

  def set_text(self, text):
    """只更新啟動畫面上的小字（不碰畫面，所以可以在背景執行緒呼叫）。"""
    self._ctx.text = str(text)

  def note(self, text):
    """更新小字並讓畫面動一下（只能在主執行緒呼叫）。"""
    self._ctx.text = str(text)
    self._pump()

  def run_step(self, title, func, threaded=False):
    """執行一個內部步驟並回傳 func() 的結果，期間啟動畫面持續動。

    threaded=True：func 在背景執行緒跑，**裡面不可以碰 tkinter**（例如只做 import）。
    func 出錯時，錯誤會在主執行緒重新丟出來。
    """
    self._title = title
    self._ctx.text = ""
    self._pump()
    if not threaded:
      value = func()
    else:
      box = {}

      def target():
        try:
          box["value"] = func()
        except BaseException as e:  # noqa: BLE001 - 交回主執行緒處理
          box["error"] = e

      th = threading.Thread(target=target, daemon=True)
      th.start()
      while th.is_alive():
        self._pump()
        time.sleep(0.016)
      if "error" in box:
        raise box["error"]
      value = box.get("value")
    self._done += 1
    self._pump()
    return value

  def run(self):
    """依序執行所有優先項（失敗只記錄、不中斷）。"""
    ctx = self._ctx
    for cls in self.task_classes:
      name = cls.__name__
      try:
        task = cls()
      except Exception as e:
        self._fail(name, f"{type(e).__name__}: {e}", traceback.format_exc())
        self._done += 1
        continue

      self._title = getattr(task, "title", name)
      ctx.text = ""
      outcome = {}

      def target(task=task, outcome=outcome):
        try:
          outcome["value"] = task.run(ctx)
        except Exception as e:
          outcome["error"] = f"{type(e).__name__}: {e}"
          outcome["tb"] = traceback.format_exc()

      self._pump()  # 先更新一次畫面，顯示這一項的名稱
      if task.threaded:
        th = threading.Thread(target=target, daemon=True)
        th.start()
        started = time.monotonic()
        timed_out = False
        while th.is_alive():
          self._pump()
          time.sleep(0.016)
          if task.timeout and time.monotonic() - started > task.timeout:
            timed_out = True
            break
        if timed_out:
          self._fail(name, f"逾時（超過 {task.timeout} 秒），已略過")
          self._done += 1
          continue
      else:
        target()

      if "error" in outcome:
        self._fail(name, outcome["error"], outcome.get("tb"))
      else:
        self.results[name] = outcome.get("value")
      self._done += 1
      self._pump()

  def finish(self, on_ready):
    """收尾：啟動畫面至少停留 min_seconds → 呼叫 on_ready()（顯示主視窗）→ 關掉啟動畫面。"""
    if self.splash is not None:
      self._title, self._ctx.text = "準備完成", ""
      self._done = self._total()
      end = (self._splash_since or time.monotonic()) + self.min_seconds
      while True:
        self._pump()
        if time.monotonic() >= end:
          break
        time.sleep(0.016)
    on_ready()
    self.app.update()  # 讓主視窗先排好版，再關掉啟動畫面（避免閃一下）
    if self.splash is not None:
      try:
        self.splash.destroy()
      except Exception:
        pass
      self.splash = None
