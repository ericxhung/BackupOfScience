"""路徑與系統設定：設定檔放哪裡、Windows 高 DPI。（原本在 core.py）"""

import ctypes
import os
import sys


# 【UI 美化】Windows 高 DPI 設定：避免在高解析度螢幕上字體模糊
# 必須在建立視窗之前呼叫，才會生效。
def enable_high_dpi():
  if sys.platform == "win32":
    try:
      ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
      try:
        ctypes.windll.user32.SetProcessDPIAware()
      except Exception:
        pass


def app_dir():
  """設定檔、快取檔的存放資料夾。
  - 打包成 exe 時：exe 所在的資料夾（不管從哪裡開啟捷徑都一樣）。
  - 一般用 python 執行時：目前工作資料夾（和以前的行為相同）。
  """
  if getattr(sys, "frozen", False):
    return os.path.dirname(os.path.abspath(sys.executable))
  return os.getcwd()
