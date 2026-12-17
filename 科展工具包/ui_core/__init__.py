"""模組化 UI 架構的專案本體（Python + tkinter + sv-ttk）。

各專案只要：
    from ui_core import AppShell, Mode, PAL, enable_high_dpi
就能拿到統一的外殼、主題、共用元件。

注意：這個套件「不可以」import 任何專案自己的檔案（modes 之類），否則會循環 import。
"""

from . import anim
from .app import HAS_SV_TTK, AppShell
from .busy import BusySpinner
from .dialogs import ProgressWindow, open_file
from .loader import discover_modes
from .markdown import md_setup_tags, render_markdown
from .mode import Mode
from .paths import app_dir, enable_high_dpi, resource_path
from .services import ShellServices
from .splash import Splash
from .startup import StartupContext, StartupRunner, StartupTask, discover_tasks
from .store import load_json, save_json
from .toast import show_toast
from .textutil import disp_width, natural_key
from .theme import (
    PAL, PALETTES, UI_SCALE_CHOICES, listbox_colors, load_theme_setting,
    load_ui_scale, save_theme_setting, save_ui_scale, set_palette,
)
from .widgets import CheckList, ScrollListbox, ScrollText, ScrollTree, add_home_button
