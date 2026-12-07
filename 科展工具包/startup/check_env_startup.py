"""範例優先項：檢查幾個常見套件有沒有安裝（只是示範；不需要就直接刪掉這個檔案）。

結果放在 app.startup_results["CheckEnvStartup"]，例如 {"sv_ttk": True, ...}。
"""

import importlib.util

from ui_core import StartupTask


class CheckEnvStartup(StartupTask):
  title = "檢查環境"
  order = 10
  timeout = 5

  def run(self, ctx):
    result = {}
    for name in ("sv_ttk",):
      ctx.set_text(name)
      result[name] = importlib.util.find_spec(name) is not None
    return result
