"""科展資料處理：主程式（用 modular_ui 的 ui_core 外殼）。

視窗外殼、主題、字體、介面大小、首頁、錯誤記錄，都由 ui_core 的 AppShell 負責。
這個檔案只放「科展專用」的設定：標題、署名、共用的 Excel 快取與取值範圍。
各功能在 modes 資料夾（列印／整理／檢視），共用程式在 modes/_kz。
"""

from ui_core import AppShell, enable_high_dpi
from modes._kz.core import InfoCache, load_range_settings
from modes._kz.services import KzServices


class App(KzServices, AppShell):
  APP_TITLE = "科展資料處理"
  HOME_TITLE = "科展資料處理"
  HOME_SUBTITLE = "請選擇要使用的功能"
  SIGNATURE = "By 洪旭辰"
  # 打包成 exe 時，保底把這三個模式列入（新增模式請再補上檔名）
  FALLBACK_MODE_NAMES = ("print_mode", "organize_mode", "view_mode")

  def init_shared_state(self):
    """全部模式共用的資料：Excel 讀取快取、各檔案的取值範圍設定。"""
    self.info_cache = InfoCache()
    self.range_settings = load_range_settings()


if __name__ == "__main__":
  enable_high_dpi()
  App().mainloop()
