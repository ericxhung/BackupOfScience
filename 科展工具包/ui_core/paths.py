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


def resource_path(rel):
  """找「跟著程式一起發佈」的唯讀檔案（例如圖示）。絕對路徑原樣回傳。
  - 一般用 python 執行：以 main.py 所在的資料夾為基準（不管從哪個資料夾下指令都一樣）。
  - 打包成 exe：以 PyInstaller 解壓出來的資料夾為基準（單檔版是暫存資料夾，資料夾版是 _internal）。
  跟 app_dir() 不同：app_dir() 是放「會被改寫的設定檔」的地方。
  """
  if os.path.isabs(rel):
    return rel
  if getattr(sys, "frozen", False):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
  else:
    main_file = getattr(sys.modules.get("__main__"), "__file__", None)
    base = os.path.dirname(os.path.abspath(main_file)) if main_file else os.getcwd()
  return os.path.join(base, rel)
