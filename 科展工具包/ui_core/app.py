"""主視窗外殼 AppShell：主題、字體、介面大小、主頁、錯誤記錄。（原本 main.py 的 ExcelProcessorApp）

使用方式：繼承它，改幾個設定就好。
    class MyApp(AppShell):
      APP_TITLE = "我的程式"
      HOME_SUBTITLE = "請選擇要使用的功能"
      SIGNATURE = "By 某某某"

    if __name__ == "__main__":
      enable_high_dpi()
      MyApp().mainloop()

跟原本 main.py 相比，只有「跟科展 Excel 有關」的部分被拿掉，改成可以覆寫的位置：
  - 視窗標題、主頁標題／副標題、右下角署名 → 類別屬性（APP_TITLE 等）
  - InfoCache、range_settings → init_shared_state() 這個空函式，由子類別自己填
  - 打包保底模式名單 → FALLBACK_MODE_NAMES

【圖示】在 App 裡設定 ICON = "app.ico"（或 .png），主視窗和之後開的所有視窗都會用它；
Windows 工作列的圖示由 APP_ID（程式識別碼）負責，有設 ICON 時會自動處理。

【啟動流程】程式一開就先藏起主視窗、馬上顯示啟動畫面，其餘（主題字體、優先載入項、載入模式、建立畫面）
都在畫面後面做，全部好了才顯示主視窗。可用 make_splash() 換成自己的動畫。

【優先載入項】在 startup 資料夾放 StartupTask 子類別，主視窗出現之前會先依序執行（詳見 startup.py）：
  - 失敗一律「記錄、繼續啟動」：寫進 error_log.txt，主頁用紅字提醒。
  - 回傳值在 self.startup_results["類別名稱"]，init_shared_state() 之後的程式都能取用。

【不走首頁】設定 START_MODE = "某個模式的檔名（不含 .py）"，程式一開就直接進那個模式：
  - 不顯示主頁；模式裡用 add_home_button() 放的「返回主選單」按鈕會自動隱藏。
  - 視窗上方會出現選單列「檢視」：切換主題、介面大小（取代主頁上的那兩個控制項）。
  - 找不到那個模式，或它的 start() 出錯時，會退回顯示主頁，並在主頁用紅字說明原因。
"""

import ctypes
import hashlib
import os
import sys
import tkinter as tk
import tkinter.font as tkfont
from tkinter import messagebox, ttk

from . import anim
from .loader import discover_modes
from .paths import app_dir, resource_path
from .services import ShellServices
from .splash import Splash, load_photo
from .startup import StartupRunner, _log_error, discover_tasks
from .toast import show_toast
from .theme import (
    PAL, UI_SCALE_CHOICES, load_theme_setting, load_ui_scale, save_theme_setting,
    save_ui_scale, set_palette,
)

# 【UI 美化】嘗試載入 sv-ttk（Windows 11 風格主題）。
# 沒安裝也能執行，只是會退回原本的 tkinter 外觀。
try:
  import sv_ttk

  HAS_SV_TTK = True
except ImportError:
  HAS_SV_TTK = False


def pick_columns(n, avail_w, avail_h, col_w, row_h, fixed_h):
  """主頁按鈕要排幾欄：能一欄就一欄，高度放不下才分成多欄。

  n：按鈕數；avail_w／avail_h：可用的寬／高（像素）；col_w：一欄的寬；
  row_h：一排的高；fixed_h：按鈕以外（標題、副標題、切換主題列）佔的高。
  標題區置中在 42% 的位置，所以內容總高最多只能用到視窗高度的 84%。
  全部分欄後還是放不下，就用寬度允許的最多欄數。
  """
  if n <= 1 or col_w <= 0:
    return 1
  max_cols = max(1, min(n, int(avail_w // col_w)))
  limit = avail_h * 0.84
  for c in range(1, max_cols + 1):
    rows = -(-n // c)
    if fixed_h + rows * row_h <= limit:
      return c
  return max_cols


class AppShell(ShellServices, tk.Tk):
  """主視窗外殼：主題、字體、介面大小、主頁。各功能放在 modes 資料夾。"""

  # ---------- 子類別可以改的設定 ----------
  APP_TITLE = "應用程式"
  HOME_TITLE = None  # 主頁大標題；None＝跟 APP_TITLE 一樣
  HOME_SUBTITLE = "請選擇要使用的功能"
  SIGNATURE = ""  # 右下角淡淡的署名；空字串＝不顯示
  DEFAULT_SIZE = (900, 750)  # 開啟時的視窗大小（未縮放像素）
  MIN_SIZE = (820, 650)  # 最小視窗大小（未縮放像素）
  MODES_PACKAGE = "modes"  # 模式放在哪個資料夾（套件名稱）
  FALLBACK_MODE_NAMES = ()  # 打包成 exe 後，保底再列入的模式檔名（不含 .py）
  APP_ID = None  # Windows 工作列的「程式識別碼」；None＝有設 ICON 時自動用 APP_TITLE 產生，沒設 ICON 就不動
  ICON = None  # 視窗圖示檔（.ico 或 .png），路徑以 main.py 所在資料夾為基準；None＝用系統預設圖示
  STARTUP_PACKAGE = "startup"  # 優先載入項放在哪個資料夾（沒有這個資料夾就當作沒有優先項）
  FALLBACK_STARTUP_NAMES = ()  # 打包成 exe 後，保底再列入的優先項檔名（不含 .py）
  SPLASH_DELAY = 0  # 開始後超過幾秒才顯示啟動畫面（0＝馬上顯示；設 0.3 可讓「很快就開好」時不閃一下）
  SPLASH_ANIMATION = "spin"  # 啟動動畫："spin"＝轉圈（預設）；"slide"＝指定圖檔滑入→停住→滑出→重複
  SPLASH_IMAGE = None  # SPLASH_ANIMATION = "slide" 時用的圖檔（.ico／.png／.gif），路徑以 main.py 所在資料夾為基準
  SPLASH_SLIDE = None  # 想改滑動的時間或方向才寫，例如 {"in": 0.3, "hold": 0.8, "out": 0.3, "gap": 0, "from": "left", "to": "right"}
  SPLASH_MIN_SECONDS = 0.0  # 啟動畫面一旦出現，至少停留幾秒（想讓動畫看完整可設 1～2）
  THREADED_LOADING = True  # True＝載入模式檔（import）放背景執行緒，啟動動畫才轉得順；
  # 缺點：模式檔「載入的當下」不可以碰 tkinter（例如檔案最上面就建立 tk.StringVar）。
  # 如果有模式因此載入失敗，改成 False（動畫會在每個模式檔之間才動一下）。
  ANIMATIONS = True  # 裝飾性動畫總開關（視窗淡入、主頁按鈕滑入、進度條平滑）；False＝全部關掉，跟沒有動畫的版本一樣
  ANIM_FADE = True  # 主視窗淡入（只有 ANIMATIONS = True 時才有效；覺得開啟時卡可以單獨關掉）
  ANIM_HOME_SLIDE = True  # 主頁按鈕滑入（只有 ANIMATIONS = True 時才有效；覺得主頁卡可以單獨關掉）
  START_MODE = None  # 不走首頁：填模式的檔名（不含 .py）或類別名稱；None＝照常顯示主頁

  @classmethod
  def _set_app_id(cls):
    """【Windows 工作列圖示】必須在建立視窗「之前」設定，否則工作列會把這個程式歸在 Python 底下，
    顯示 Python 的圖示。有設 ICON 或 APP_ID 才會動作；其他系統不做事。"""
    if sys.platform != "win32":
      return
    app_id = cls.APP_ID
    if not app_id:
      if not cls.ICON:
        return
      app_id = "modular_ui." + hashlib.md5(cls.APP_TITLE.encode("utf-8")).hexdigest()[:12]
    try:
      ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(str(app_id))
    except Exception:
      pass

  def __init__(self):
    type(self)._set_app_id()  # 要在 super().__init__()（建立視窗）之前
    super().__init__()
    anim.set_enabled(self.ANIMATIONS)
    self._revealed = False  # 主視窗淡入完成了沒（主頁按鈕要等視窗看得到才開始滑入）
    self._pending_slide = None
    self.title(self.APP_TITLE)
    # 先把主視窗藏起來，只顯示啟動畫面；全部準備好才顯示主視窗
    # （這樣點下去馬上有畫面，慢的事情都在啟動畫面後面做）
    self.withdraw()
    self.startup_results = {}
    self.startup_errors = []
    self.load_errors = []
    self.start_mode_obj = None
    self.apply_icon()

    # 【UI 美化】依螢幕縮放比例調整（啟動畫面要用到 px()，所以先做）
    # base_tk_scaling＝Windows 顯示縮放換算出來的原始值；ui_scale＝程式內「介面大小」倍率
    self.base_tk_scaling = float(self.tk.call("tk", "scaling"))
    self.ui_scale = load_ui_scale()
    self.tk.call("tk", "scaling", self.base_tk_scaling * self.ui_scale)
    self.scale = max(0.6, self.winfo_fpixels("1i") / 96.0)

    # 主題色票（只是讀設定檔，很快）：啟動畫面的顏色要用
    self.theme_name = load_theme_setting()
    if self.theme_name == "tech" and not HAS_SV_TTK:
      self.theme_name = "light"  # 科技深色需要 sv-ttk
    set_palette(self.theme_name)

    # 馬上顯示啟動畫面。內部步驟：主題字體、找啟動項、共用資料、載入模式、建立畫面 ＝ 5 步
    runner = StartupRunner(
        self, [], self.make_splash, self.SPLASH_DELAY, self.SPLASH_MIN_SECONDS,
        extra_steps=5,
    )
    runner.start()

    # 步驟 1：套用主題、統一字型、設定樣式（碰 tkinter，只能在主執行緒做）
    runner.run_step("套用主題與字體", self._apply_look)

    # 步驟 2：找出並執行優先載入項（startup 資料夾）
    startup_classes, startup_load_errors = runner.run_step(
        "尋找啟動項目",
        lambda: discover_tasks(self.STARTUP_PACKAGE, self.FALLBACK_STARTUP_NAMES),
        threaded=self.THREADED_LOADING,
    )
    self.startup_errors.extend(startup_load_errors)
    runner.task_classes = startup_classes
    runner.run()
    self.startup_results = runner.results
    self.startup_errors.extend(runner.errors)

    # 步驟 3：專案自己的共用資料（例如快取、設定）放這裡建立，各模式用 self.app.xxx 取用
    runner.run_step("準備共用資料", self.init_shared_state)

    # 步驟 4：載入各模式檔（由 modes 資料夾自動載入，新增模式不用改這裡）
    if self.THREADED_LOADING:
      progress = lambda name: runner.set_text(f"載入 {name}")  # noqa: E731 (背景執行緒：只改文字)
    else:
      progress = lambda name: runner.note(f"載入 {name}")  # noqa: E731
    mode_classes, errors = runner.run_step(
        "載入功能模組",
        lambda: discover_modes(self.MODES_PACKAGE, self.FALLBACK_MODE_NAMES, progress),
        threaded=self.THREADED_LOADING,
    )
    self.load_errors.extend(errors)

    # 步驟 5：建立畫面
    runner.run_step("建立畫面", lambda: self._build_ui(mode_classes))

    # 全部好了：顯示主視窗、關掉啟動畫面
    runner.finish(self._reveal)

  def _reveal(self):
    """顯示主視窗：有開動畫就先設成全透明再淡入（動畫由 mainloop 跑）；淡入完才讓主頁按鈕滑入。"""
    def shown():
      self._revealed = True
      cb, self._pending_slide = self._pending_slide, None
      if cb:
        self.after(30, cb)

    if self.ANIMATIONS and self.ANIM_FADE and anim.set_alpha(self, 0.0):
      self.deiconify()
      anim.fade_in(self, 0.25, on_done=shown)
    else:
      self.deiconify()
      shown()

  def toast(self, text, kind="info", seconds=2.5):
    """右下角的小提示訊息。kind：info／ok／warn。模式裡用 self.app.toast("已儲存")。"""
    return show_toast(self, text, kind, seconds)

  def apply_icon(self):
    """套用 ICON 指定的視窗圖示（之後開的所有視窗都會用同一個）。失敗只記錄、不影響啟動。"""
    if not self.ICON:
      return
    path = resource_path(self.ICON)
    try:
      if not os.path.isfile(path):
        raise FileNotFoundError(f"找不到圖示檔：{self.ICON}")
      if path.lower().endswith(".ico"):
        if sys.platform != "win32":
          raise ValueError(".ico 只有 Windows 能用，請改用 .png")
        self.iconbitmap(default=path)  # default＝之後開的視窗也用這個圖示
      else:
        self._icon_image = tk.PhotoImage(file=path)  # 要留著參考，不然圖會被回收而消失
        self.iconphoto(True, self._icon_image)  # True＝之後開的視窗也用這個圖示
    except Exception as e:
      msg = f"{type(e).__name__}: {e}"
      self.startup_errors.append(("圖示", msg))
      _log_error("圖示", msg)

  def _apply_look(self):
    """視窗大小、主題、字體、樣式。"""
    self.geometry(f"{self.px(self.DEFAULT_SIZE[0])}x{self.px(self.DEFAULT_SIZE[1])}")
    self.minsize(self.px(self.MIN_SIZE[0]), self.px(self.MIN_SIZE[1]))
    self.setup_theme()
    self.setup_fonts()
    self.setup_styles()

  def _build_ui(self, mode_classes):
    """建立畫面容器、各模式物件、（不走首頁的）選單列，並顯示主頁。"""
    self.container = ttk.Frame(self, padding=10)
    self.container.pack(fill="both", expand=True)

    self.mode_objs = []
    for mode_cls in mode_classes:
      try:
        self.mode_objs.append(mode_cls(self))
      except Exception as e:
        self.load_errors.append((mode_cls.__name__, f"{type(e).__name__}: {e}"))

    # 不走首頁：找出要直接進入的模式
    self.start_mode_obj = None
    if self.START_MODE:
      for m in self.mode_objs:
        if self.START_MODE in (type(m).__module__.split(".")[-1], type(m).__name__):
          self.start_mode_obj = m
          break
      if self.start_mode_obj is None:
        self.load_errors.append((self.START_MODE, "START_MODE 找不到這個模式，改為顯示主頁"))
      else:
        self.build_menubar()

    # 進入點：顯示系統主頁（不走首頁時，直接進入指定的模式）
    self.show_main_home()

  def make_splash(self):
    """建立啟動畫面。想換成自己的動畫就覆寫它（需要的方法見 splash.py）。"""
    photo = None
    if self.SPLASH_ANIMATION == "slide":
      try:
        if not self.SPLASH_IMAGE:
          raise ValueError('SPLASH_ANIMATION = "slide" 需要同時設定 SPLASH_IMAGE')
        path = resource_path(self.SPLASH_IMAGE)
        if not os.path.isfile(path):
          raise FileNotFoundError(f"找不到啟動畫面圖檔：{self.SPLASH_IMAGE}")
        photo = load_photo(self, path, int(round(128 * self.scale)))
      except Exception as e:  # 圖讀不到：記錄，改用轉圈動畫，不影響啟動
        msg = f"{type(e).__name__}: {e}"
        self.startup_errors.append(("啟動畫面圖片", msg))
        _log_error("啟動畫面圖片", msg)
    return Splash(self, self.HOME_TITLE or self.APP_TITLE, photo=photo, slide=self.SPLASH_SLIDE)

  @property
  def has_home(self):
    """有沒有主頁可以回去（不走首頁時是 False）。"""
    return self.start_mode_obj is None

  def build_menubar(self):
    """不走首頁時，視窗上方的選單列：切換主題、介面大小。"""
    bar = tk.Menu(self)
    view = tk.Menu(bar, tearoff=0)
    view.add_command(label="🌓 切換主題（淺色／科技深色）", command=self.toggle_theme)
    scale_menu = tk.Menu(view, tearoff=0)
    cur = min(UI_SCALE_CHOICES, key=lambda c: abs(c - self.ui_scale))
    self._scale_var = tk.DoubleVar(master=self, value=cur)
    for c in UI_SCALE_CHOICES:
      scale_menu.add_radiobutton(
          label=f"{int(round(c * 100))}%", variable=self._scale_var, value=c,
          command=lambda c=c: self.apply_ui_scale(c),
      )
    view.add_cascade(label="介面大小", menu=scale_menu)
    bar.add_cascade(label="檢視", menu=view)
    self.configure(menu=bar)

  def init_shared_state(self):
    """給子類別覆寫：建立全部模式共用的資料。預設什麼都不做。"""

  def report_callback_exception(self, exc, val, tb):
    """視窗事件裡發生未處理的錯誤時：寫進 error_log.txt。
    打包成 exe 後沒有黑色命令列視窗，錯誤才不會「靜靜消失」。"""
    import time
    import traceback

    text = "".join(traceback.format_exception(exc, val, tb))
    try:
      with open(os.path.join(app_dir(), "error_log.txt"), "a", encoding="utf-8") as f:
        f.write(time.strftime("[%Y-%m-%d %H:%M:%S]\n") + text + "\n")
    except OSError:
      pass
    traceback.print_exception(exc, val, tb)  # 一般執行時，命令列照常顯示
    # 只有打包版才跳視窗；而且 5 秒內最多跳一次，避免重複錯誤洗版
    if getattr(sys, "frozen", False):
      now = time.time()
      if now - getattr(self, "_last_err_popup", 0) > 5:
        self._last_err_popup = now
        try:
          messagebox.showerror(
              "發生錯誤",
              f"{exc.__name__}: {val}\n\n詳細內容已記錄在 error_log.txt",
              parent=self,
          )
        except Exception:
          pass

  def setup_theme(self):
    if HAS_SV_TTK:
      sv_ttk.set_theme("dark" if self.theme_name == "tech" else "light")
    else:
      try:
        ttk.Style().theme_use("vista")
      except tk.TclError:
        pass

  def _pick_base_family(self):
    """挑出要用的字型名稱（只挑一次；啟動畫面和 setup_fonts 共用）。"""
    cached = getattr(self, "_family_cache", None)
    if cached:
      return cached
    families = set(tkfont.families())
    family = None
    for cand in (
        "Microsoft JhengHei UI",
        "Microsoft JhengHei",
        "PingFang TC",
        "Noto Sans CJK TC",
        "Arial",
    ):
      if cand in families:
        family = cand
        break
    if family is None:
      family = tkfont.nametofont("TkDefaultFont").actual("family")
    self._family_cache = family
    return family

  def setup_fonts(self):
    self.base_family = self._pick_base_family()

    for name in (
        "TkDefaultFont",
        "TkTextFont",
        "TkMenuFont",
        "TkHeadingFont",
        "TkCaptionFont",
        "SunValleyCaptionFont",
        "SunValleyBodyFont",
        "SunValleyBodyStrongFont",
        "SunValleyBodyLargeFont",
        "SunValleySubtitleFont",
        "SunValleyTitleFont",
        "SunValleyTitleLargeFont",
        "SunValleyDisplayFont",
    ):
      try:
        tkfont.nametofont(name).configure(family=self.base_family)
      except tk.TclError:
        pass

    self.font_title = (self.base_family, 20, "bold")
    self.font_h2 = (self.base_family, 14, "bold")
    self.font_list = (self.base_family, 11)

  FONT_NAMES = (
      "TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont",
      "TkCaptionFont", "TkSmallCaptionFont", "TkFixedFont", "TkTooltipFont",
      "SunValleyCaptionFont", "SunValleyBodyFont", "SunValleyBodyStrongFont",
      "SunValleyBodyLargeFont", "SunValleySubtitleFont", "SunValleyTitleFont",
      "SunValleyTitleLargeFont", "SunValleyDisplayFont",
  )

  def scale_pixel_fonts(self):
    """sv-ttk 的字體大小是「像素」（負數），不會跟著 Windows 縮放，所以這裡手動乘上縮放倍率。"""
    if not hasattr(self, "_font_base"):
      self._font_base = {}
    for name in self.FONT_NAMES:
      try:
        f = tkfont.nametofont(name)
        if name not in self._font_base:
          size = int(f.cget("size"))
          self._font_base[name] = size if size < 0 else None
        base = self._font_base[name]
        if base is not None:
          f.configure(size=-max(8, int(round(abs(base) * self.scale))))
      except (tk.TclError, ValueError):
        pass

  def setup_styles(self):
    self.scale_pixel_fonts()
    style = ttk.Style()
    style.configure("Treeview", rowheight=self.px(28))
    style.configure("Title.TLabel", font=self.font_title)
    style.configure("H2.TLabel", font=self.font_h2)
    style.configure("Hint.TLabel", foreground=PAL["muted"])
    style.configure("Big.TButton", font=(self.base_family, 12))

    # 【首頁放大】只給主選單頁使用，其他頁面不受影響
    style.configure(
        "HomeTitle.TLabel", font=(self.base_family, 34, "bold")
    )
    style.configure(
        "HomeSub.TLabel", font=(self.base_family, 16), foreground=PAL["muted"]
    )
    style.configure(
        "Home.Accent.TButton", font=(self.base_family, 18, "bold")
    )

    # 給舊式 tk 元件 (Listbox / Canvas / Toplevel) 用的顏色，讓它們跟主題一致
    try:
      bg = style.lookup(".", "background")
      self.theme_bg = bg if bg else ("#1c1c1c" if PAL["dark"] else "#fafafa")
    except tk.TclError:
      self.theme_bg = "#1c1c1c" if PAL["dark"] else "#fafafa"
    self.theme_fg = PAL["fg"]
    self.theme_select_bg = PAL["sel_bg"]
    try:
      self.configure(bg=self.theme_bg)
    except tk.TclError:
      pass

  def apply_ui_scale(self, value):
    """改變介面大小倍率：重設 tk 縮放（字體與元件一起變），並回到主頁重建畫面。"""
    old = self.scale
    self.ui_scale = value
    self.tk.call("tk", "scaling", self.base_tk_scaling * value)
    self.scale = max(0.6, self.winfo_fpixels("1i") / 96.0)
    r = self.scale / old if old else 1.0
    try:
      min_w, min_h = self.px(self.MIN_SIZE[0]), self.px(self.MIN_SIZE[1])
      w = max(min_w, int(self.winfo_width() * r))
      h = max(min_h, int(self.winfo_height() * r))
      self.minsize(min_w, min_h)
      self.geometry(f"{w}x{h}")
    except tk.TclError:
      pass
    self.setup_styles()
    save_ui_scale(value)
    self.show_main_home(animate=False)

  def toggle_theme(self):
    """切換 淺色／科技深色，並重新顯示主頁（其他頁面進入時會用新主題重建）。"""
    new = "light" if self.theme_name == "tech" else "tech"
    if new == "tech" and not HAS_SV_TTK:
      messagebox.showinfo(
          "提示",
          "科技深色主題需要 sv-ttk。\n請先在命令列執行：pip install sv-ttk\n安裝後重新開啟程式即可。",
      )
      return
    self.theme_name = new
    set_palette(new)
    if HAS_SV_TTK:
      sv_ttk.set_theme("dark" if new == "tech" else "light")
    self.setup_styles()
    save_theme_setting(new)
    self.show_main_home(animate=False)

  def show_main_home(self, animate=True):
    # 不走首頁：直接（重新）進入指定的模式。出錯就退回主頁並顯示原因。
    if self.start_mode_obj is not None:
      self.clear_container()
      try:
        self.start_mode_obj.start()
        return
      except Exception as e:
        self.load_errors.append(
            (type(self.start_mode_obj).__name__, f"start() 出錯：{type(e).__name__}: {e}")
        )
        self.start_mode_obj = None
        self.configure(menu="")
    self.clear_container()

    # host：主頁專用外框，視窗大小改變時用它來重新排按鈕（換頁時會跟著被清掉）
    host = ttk.Frame(self.container)
    host.pack(fill="both", expand=True)
    center = ttk.Frame(host)
    center.place(relx=0.5, rely=0.42, anchor="center")

    lbl_title = ttk.Label(
        center, text=self.HOME_TITLE or self.APP_TITLE, style="HomeTitle.TLabel"
    )
    lbl_title.pack(pady=(0, 10))

    lbl_sub = ttk.Label(
        center, text=self.HOME_SUBTITLE, style="HomeSub.TLabel"
    )
    lbl_sub.pack(pady=(0, 40))

    btn_frame = ttk.Frame(center)
    btn_frame.pack()
    grid_frame = ttk.Frame(btn_frame)
    grid_frame.pack()

    # 主頁按鈕由「已載入的模式」自動產生（依各模式的 order 排序）
    # 每顆按鈕放在一個「格子」裡；滑入動畫時按鈕在格子內移動（超出格子的部分會被切掉，
    # 看起來像從格子的左／右邊滑出來）。格子大小固定成按鈕原本的大小，所以排版不受影響。
    btns = []  # 其實是格子 Frame
    inner = []  # 按鈕本人
    ipad = self.px(18)
    for mode in self.mode_objs:
      cell = ttk.Frame(grid_frame)
      b = ttk.Button(
          cell,
          text=mode.title,
          width=22,
          style="Home.Accent.TButton",
          command=mode.start,
      )
      cell.configure(
          width=b.winfo_reqwidth(), height=b.winfo_reqheight() + 2 * ipad,
      )
      cell.grid_propagate(False)
      b.place(x=0, y=0, relwidth=1, relheight=1)
      btns.append(cell)
      inner.append(b)

    state = {"cols": 0, "animated": False}

    def place_buttons(cols):
      """把按鈕排成 cols 欄（最後一排不滿時靠左）。"""
      state["cols"] = cols
      for i, b in enumerate(btns):
        b.grid(
            row=i // cols, column=i % cols, sticky="ew",
            padx=self.px(10), pady=14,
        )

    def start_slide():
      """主頁按鈕依序滑入：單欄時左右交替；多欄時靠左的欄從左、靠右的欄從右、正中間從左。"""
      if state["animated"] or not host.winfo_exists():
        return
      state["animated"] = True
      cols = state["cols"] or 1
      for i, b in enumerate(inner):
        col = i % cols
        if cols == 1:
          from_left = i % 2 == 0  # 單欄：左右交替，所以兩邊都有
        else:
          from_left = col <= (cols - 1) / 2  # 多欄：靠左的欄從左、靠右的從右、正中間從左
        dist = btns[i].winfo_width() or b.winfo_reqwidth()
        sign = -1 if from_left else 1
        last = [None]

        def move(t, b=b, sign=sign, dist=dist, last=last):
          x = int(sign * dist * (1 - t))
          if x != last[0]:  # 位置沒變就不重畫（重畫按鈕是最花時間的部分）
            last[0] = x
            b.place_configure(x=x)

        anim.animate(b, 0.35, move, delay=0.05 * i)

    if animate and anim.is_enabled() and self.ANIM_HOME_SLIDE:
      for b in inner:  # 先藏在格子外面，避免閃一下
        b.place_configure(x=self.winfo_screenwidth())
      if self._revealed:  # 視窗已經看得到（例如從別的頁回來）：等 relayout 決定好欄數就開始
        host.after(60, start_slide)
      else:  # 第一次進主頁：等主視窗淡入完成才開始，不然視窗還看不到時動畫就播完了
        self._pending_slide = start_slide

    def relayout(event=None):
      """視窗大小改變時：依可用的寬高決定要排幾欄。"""
      if not btns or not grid_frame.winfo_exists():
        return
      w, h = host.winfo_width(), host.winfo_height()
      if w <= 1 or h <= 1:  # 還沒排好版
        return
      center.update_idletasks()
      cur = state["cols"] or 1
      cur_rows = -(-len(btns) // cur)
      col_w = grid_frame.winfo_reqwidth() / cur
      row_h = grid_frame.winfo_reqheight() / cur_rows
      fixed_h = center.winfo_reqheight() - grid_frame.winfo_reqheight()
      cols = pick_columns(len(btns), w - self.px(40), h, col_w, row_h, fixed_h)
      if cols != state["cols"]:
        place_buttons(cols)

    place_buttons(1)  # 先照原本的一欄擺好，視窗排版完成後再由 relayout 調整
    host.bind("<Configure>", relayout)
    for name, err in self.load_errors:
      ttk.Label(
          btn_frame,
          text=f"⚠ 模式「{name}」載入失敗：{err}",
          foreground=PAL["warn"],
          wraplength=self.px(420),
      ).pack(pady=(6, 0))

    for name, err in self.startup_errors:
      ttk.Label(
          btn_frame,
          text=f"⚠ 啟動項「{name}」失敗：{err}",
          foreground=PAL["warn"],
          wraplength=self.px(420),
      ).pack(pady=(6, 0))

    opt = ttk.Frame(center)
    opt.pack(pady=(20, 0))
    ttk.Button(
        opt,
        text="🌓 切換主題（目前：" + ("科技深色" if self.theme_name == "tech" else "淺色") + "）",
        command=self.toggle_theme,
    ).pack(side="left", padx=(0, 16))
    ttk.Label(opt, text="介面大小").pack(side="left", padx=(0, 6))
    cmb_scale = ttk.Combobox(
        opt, state="readonly", width=6,
        values=[f"{int(round(c * 100))}%" for c in UI_SCALE_CHOICES],
    )
    cur = min(UI_SCALE_CHOICES, key=lambda c: abs(c - self.ui_scale))
    cmb_scale.set(f"{int(round(cur * 100))}%")
    cmb_scale.pack(side="left")
    cmb_scale.bind(
        "<<ComboboxSelected>>",
        lambda e: self.apply_ui_scale(UI_SCALE_CHOICES[cmb_scale.current()]),
    )
    ttk.Label(
        center,
        text="介面大小是在 Windows 顯示縮放之外再加的倍率，會記住設定。",
        style="Hint.TLabel",
    ).pack(pady=(6, 0))

    # 右下角的淡淡署名
    if self.SIGNATURE:
      ttk.Label(
          self.container, text=self.SIGNATURE, foreground=PAL["faint"],
          font=(self.base_family, 11),
      ).place(relx=1.0, rely=1.0, x=-6, y=-4, anchor="se")
