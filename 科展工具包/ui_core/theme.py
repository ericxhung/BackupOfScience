"""色票（淺色／科技深色）、介面大小倍率、主題設定檔。（原本在 core.py 後半段）

PAL 是「全程式共用的一本字典」，切換主題時是原地更新，
所以任何地方寫 PAL["fg"] 都會拿到目前主題的顏色。
"""

from .store import load_json, save_json

THEME_FILE = "theme_setting.json"

PALETTES = {
    "light": {
        "dark": False, "fg": "#1c1c1c", "text2": "#444444", "muted": "#666666",
        "faint": "#999999", "card": "#ffffff", "card_border": "#d0d0d0",
        "accent": "#0067c0", "sel_bg": "#0067c0", "sel_fg": "#ffffff",
        "has": "#e8f1fb", "hover": "#eaf2fb", "code_bg": "#eceff1",
        "block_bg": "#f3f4f6", "link": "#0067c0", "warn": "#c0392b",
        "ai": "#26a269", "popup_border": "#b8b8b8", "plot_bg": "#ffffff",
        "grid": "#eceff3", "axis": "#c9ced6", "legend_bg": "rgba(255,255,255,0.8)",
    },
    "tech": {
        "dark": True, "fg": "#e6edf7", "text2": "#b6c4dc", "muted": "#8b9bb4",
        "faint": "#6c7a92", "card": "#10182a", "card_border": "#2b3f66",
        "accent": "#57c8ff", "sel_bg": "#1f4f8f", "sel_fg": "#ffffff",
        "has": "#14284a", "hover": "#1b2c4d", "code_bg": "#1b2740",
        "block_bg": "#0c1424", "link": "#57c8ff", "warn": "#ff6b6b",
        "ai": "#3ddc97", "popup_border": "#57c8ff", "plot_bg": "#0d1424",
        "grid": "#22304d", "axis": "#3a4d73", "legend_bg": "rgba(13,20,36,0.8)",
    },
}
PAL = dict(PALETTES["light"])


def set_palette(name):
  """切換色票（PAL 是共用的字典，原地更新，所有模組都會看到新顏色）。"""
  PAL.clear()
  PAL.update(PALETTES.get(name, PALETTES["light"]))


set_palette("light")


UI_SCALE_CHOICES = (0.8, 0.9, 1.0, 1.1, 1.25, 1.5, 1.75, 2.0)


def _load_prefs():
  d = load_json(THEME_FILE, {})
  return d if isinstance(d, dict) else {}


def _save_prefs(**kw):
  d = _load_prefs()
  d.update(kw)
  save_json(THEME_FILE, d)


def load_theme_setting():
  t = _load_prefs().get("theme")
  return t if t in PALETTES else "light"


def save_theme_setting(name):
  _save_prefs(theme=name)


def load_ui_scale():
  v = _load_prefs().get("ui_scale")
  return float(v) if isinstance(v, (int, float)) and 0.5 <= v <= 3 else 1.0


def save_ui_scale(v):
  _save_prefs(ui_scale=v)


def listbox_colors():
  """給舊式 tk.Listbox 用的顏色參數：tk.Listbox(parent, **listbox_colors())"""
  return dict(
      bg=PAL["card"], fg=PAL["fg"], selectbackground=PAL["sel_bg"],
      selectforeground=PAL["sel_fg"], relief="flat", borderwidth=0,
      highlightthickness=1, highlightbackground=PAL["card_border"],
      highlightcolor=PAL["accent"],
  )
