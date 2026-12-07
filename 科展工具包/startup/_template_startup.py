"""優先載入項範本：複製這個檔案，改成別的檔名（不要用 _ 開頭），主視窗出現前就會自動執行。

步驟：
  1. 複製本檔，改檔名，例如 load_data_startup.py（英文、數字、底線）。
  2. 改類別名稱、title（啟動畫面上顯示的文字）、order（數字小的先做）。
  3. 在 run() 裡做事；有回傳東西的話，之後用 self.app.startup_results["類別名稱"] 取得。
  4. 失敗（出錯或逾時）只會記錄並繼續啟動，不會讓程式打不開。

重要限制：
  - 預設在背景執行緒跑（threaded = True）：裡面**不可以碰 tkinter**（視窗、tk.StringVar 等）。
    一定要用 tkinter 的話，設 threaded = False（缺點：它執行時啟動畫面的動畫會停住）。
  - 逾時（timeout）只是不再等它，背景的工作其實還在跑。連網請自己也設連線逾時。

連網檢查範例（把 run 換成這樣）：
    import urllib.request
    def run(self, ctx):
      ctx.set_text("正在連線…")
      with urllib.request.urlopen("https://example.com", timeout=3) as r:
        return r.status == 200
"""

from ui_core import StartupTask


class LoadSettingsStartup(StartupTask):
  title = "讀取設定中"  # 啟動畫面上顯示的文字
  order = 50  # 數字小的先做
  timeout = 10  # 最多等幾秒，超過就略過並繼續啟動
  threaded = True  # True＝背景執行緒（不能碰 tkinter）

  def run(self, ctx):
    ctx.set_text("步驟 1/1")  # 啟動畫面上的小字（可省略）
    return {"hello": "world"}  # 回傳值會放進 app.startup_results["LoadSettingsStartup"]
