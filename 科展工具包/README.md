# 模組化 UI 專案本體（Python + tkinter + sv-ttk）

從「科展資料處理（整理_模組版）」抽出所有**跟科展無關、換專案也能用**的程式組成。
目的：新專案不用重寫視窗外殼、主題、字體、縮放、主頁、錯誤記錄，風格自動一致。

## 資料夾

```
modular_ui/
├─ main.py            ← 執行這個。只有幾行：設定標題、啟動
├─ requirements.txt
├─ build_exe.bat      ← 打包成 exe（通用版）
├─ ui_core/           ← 【專案本體】每個專案都共用，不要放專案自己的東西
│   ├─ app.py         AppShell：視窗外殼、主題、字體、介面大小、主頁、錯誤記錄
│   ├─ services.py    ShellServices：px()、center_dialog()、clear_container()
│   ├─ theme.py       色票 PAL（淺色／科技深色）、介面大小倍率、主題設定檔
│   ├─ mode.py        Mode 父類別
│   ├─ loader.py      自動掃描 modes 資料夾
│   ├─ startup.py     優先載入項：StartupTask、自動掃描 startup 資料夾、執行器
│   ├─ splash.py      預設啟動畫面（轉圈動畫＋進度條）
│   ├─ dialogs.py     ProgressWindow（進度視窗）、open_file()
│   ├─ widgets.py     CheckList、ScrollTree、ScrollListbox、ScrollText、add_home_button
│   ├─ markdown.py    render_markdown()：把 Markdown 畫進 tk.Text
│   ├─ store.py       load_json() / save_json()：設定檔讀寫
│   ├─ textutil.py    disp_width()、natural_key()
│   └─ paths.py       app_dir()、enable_high_dpi()
├─ startup/           ← 【優先載入項】主視窗出現前先執行，一個檔案一項（沒有這個資料夾也行）
│   ├─ check_env_startup.py  範例（不要就刪）
│   ├─ _template_startup.py  範本（底線開頭，不會載入）
│   └─ __init__.py    留空
└─ modes/             ← 【專案自己的功能】一個檔案一個模式
    ├─ hello_mode.py  範例（不要就刪）
    ├─ _template_mode.py  範本（底線開頭，不會載入）
    ├─ base.py        舊寫法相容：from modes.base import Mode 還能用
    └─ __init__.py    留空
```

一句話：**ui_core 放大家共用的，modes 放各功能自己的。** ui_core 不可以 import modes（會循環 import）。

## 新增一個模式

1. 複製 `modes/_template_mode.py`，改檔名（英文、數字、底線，不要 `_` 開頭）。
2. 改類別名稱、`title`（按鈕文字）、`order`（數字小的在前）。
3. 在 `start()` 畫畫面。
4. 重新執行 `main.py`，主頁自動多一個按鈕。

## AppShell 可以改的設定（寫在 main.py 的 App 類別）

| 設定 | 用途 | 預設 |
|---|---|---|
| `APP_TITLE` | 視窗標題 | "應用程式" |
| `HOME_TITLE` | 主頁大標題（None＝同 APP_TITLE） | None |
| `HOME_SUBTITLE` | 主頁副標題 | "請選擇要使用的功能" |
| `SIGNATURE` | 右下角署名（空＝不顯示） | "" |
| `DEFAULT_SIZE` / `MIN_SIZE` | 視窗大小／最小大小 | (900,750) / (820,650) |
| `MODES_PACKAGE` | 模式資料夾名稱 | "modes" |
| `ICON` | 視窗圖示檔（.ico／.png） | None |
| `APP_ID` | Windows 工作列程式識別碼（有 ICON 時自動產生） | None |
| `FALLBACK_MODE_NAMES` | 打包 exe 後保底列入的模式檔名 | () |
| `STARTUP_PACKAGE` | 優先載入項資料夾名稱 | "startup" |
| `FALLBACK_STARTUP_NAMES` | 打包 exe 後保底列入的優先項檔名 | () |
| `SPLASH_DELAY` | 開始後超過幾秒才顯示啟動畫面（0＝馬上顯示） | 0 |
| `SPLASH_ANIMATION` | 啟動動畫："spin" 轉圈／"slide" 圖檔滑動 | "spin" |
| `SPLASH_IMAGE` | 滑動用的圖檔（.ico／.png／.gif） | None |
| `SPLASH_SLIDE` | 滑動的時間與方向 | 進0.3／停0.8／出0.3／無空檔／左進右出 |
| `THREADED_LOADING` | 載入模式檔放背景執行緒（動畫較順；模式檔載入當下不能碰 tkinter） | True |
| `SPLASH_MIN_SECONDS` | 啟動畫面出現後至少停留幾秒 | 0 |
| `make_splash()` | 覆寫它可以換成自己的啟動動畫 | 轉圈動畫 |
| `ANIMATIONS` | 裝飾性動畫總開關（視窗淡入、主頁按鈕滑入、進度條平滑）；False＝全部關掉 | True |
| `ANIM_FADE` | 主視窗淡入（要 ANIMATIONS = True 才有效） | True |
| `ANIM_HOME_SLIDE` | 主頁按鈕滑入（要 ANIMATIONS = True 才有效） | True |
| `START_MODE` | 不走首頁：直接進這個模式（檔名或類別名） | None |
| `init_shared_state()` | 覆寫它，建立全部模式共用的資料 | 什麼都不做 |

## 模式裡可用的共用服務

`self.app.clear_container()`、`self.app.container`、`self.app.show_main_home()`、
`self.app.px(n)`、`self.app.center_dialog(top, w, h)`。
樣式：`H2.TLabel`、`Hint.TLabel`、`Title.TLabel`、`Accent.TButton`、`Big.TButton`。
顏色一律用 `from ui_core import PAL`（`PAL["fg"]`、`PAL["card"]`、`PAL["accent"]`、`PAL["warn"]`…），切換主題才會一起變。


## 圖示（icon）

在 `main.py` 的 App 裡設定（圖示檔放在 `main.py` 旁邊，或寫絕對路徑）：

```python
class App(AppShell):
  ICON = "app.ico"   # 或 "app.png"
```

- **主視窗和之後開的所有視窗**（`Toplevel`）都會用同一個圖示。
- **Windows 工作列：** 有設 `ICON` 時，程式會在建立視窗前自動設定「程式識別碼」（`APP_ID`，預設由 `APP_TITLE` 產生），工作列才不會把你的程式歸在 Python 底下、顯示 Python 的圖示。要自己指定就設 `APP_ID = "mycompany.myapp"`（英文數字和點，不要空格）。**副作用：改了 `APP_TITLE` 或 `APP_ID`，Windows 會當成另一個程式，釘選在工作列的捷徑要重新釘。**
- 如果工作列還是 Python 的圖示，依序檢查：① 是不是從 IDE（IDLE、PyCharm 等）按執行；② `.ico` 有沒有包含多種尺寸（16、32、48、256）；③ Windows 圖示快取沒更新（登出再登入，或換一個檔名試）。
- `.ico`：只有 Windows 能用，畫質最好（建議包含 16、32、48、256 等多種尺寸）。`.png`：各系統都能用，但在 Windows 上縮小後可能比較模糊。
- 找不到檔案或格式不對，只會記錄到 `error_log.txt`，主頁用紅字提醒，程式照常啟動。
- 啟動畫面是無邊框的小視窗，**沒有圖示**（本來就看不到）。
- **打包成 exe：** 把 `app.ico` 放在 `build_exe.bat` 旁邊，打包時會自動做兩件事：①當作 exe 檔案本身的圖示；②一起包進程式裡，視窗才找得到。檔名不是 `app.ico` 的話，改 `.bat` 裡的 `ICONFILE`。**PyInstaller 的 `--icon` 要用 `.ico`**，只有 `.png` 的話，exe 檔案圖示不會變（視窗圖示仍可用）。
- 自己的唯讀資源檔（圖片等）要用 `resource_path("檔名")` 找路徑，不要用 `app_dir()`（那是放會被改寫的設定檔）。

## 啟動流程與「秒開」

程式一開，**先藏起主視窗、馬上顯示啟動畫面**，其餘都在畫面後面做，全部好了才顯示主視窗：
1. 建立視窗、讀主題色票 → **顯示啟動畫面**（純 tk 畫的，不用等 sv-ttk 主題）
2. 套用主題與字體（約零點幾秒，動畫會停一下）
3. 掃描並執行優先載入項（背景）
4. `init_shared_state()`
5. 載入各模式檔（背景 import，動畫持續）
6. 建立各模式物件與主頁 → 顯示主視窗、關掉啟動畫面

要讓畫面「秒出現」，請注意：
- **`main.py` 最上面不要 `import` 大套件**（pandas、matplotlib、openpyxl 等），因為那會在啟動畫面出現「之前」執行。請放在 `modes/` 的檔案或 `startup/` 裡（甚至用到時才 import）。
- **「秒開」只是更快出現畫面，總載入時間不會變短。** 要真的變快，要靠延遲載入大套件。
- **Python 本身啟動、建立 Tk 視窗**（約零點幾秒）在畫面之前，沒辦法省。打包成 exe 的解壓時間也在畫面之前，要處理得用 PyInstaller 的 `--splash`（尚未加入）。
- `THREADED_LOADING = True` 時，模式檔「被載入的那一刻」不可以碰 tkinter（例如檔案最上面就建立 `tk.StringVar`），否則該模式會顯示「載入失敗」。遇到就改成 `False`（動畫會變成每個模式檔之間才動一下）。
- 背景載入時動畫會因為 Python 的 GIL 稍微不順，載入 numpy 這類大套件時尤其明顯，這是正常的。

### 啟動動畫：轉圈（預設）或圖檔滑動

```python
class App(AppShell):
  SPLASH_ANIMATION = "slide"          # 預設 "spin"（轉圈）
  SPLASH_IMAGE = "app.ico"            # .ico／.png／.gif，放在 main.py 旁邊
  SPLASH_SLIDE = {"in": 0.3, "hold": 0.8, "out": 0.3, "gap": 0}   # 可省略，這就是預設值
```

- **滑動方式：** 圖從左邊滑進來（先快後慢）→ 停住 → 往右滑出（先慢後快）→ 緊接著下一輪（`gap = 0` 就沒有空檔）。想改方向：`"from"`、`"to"` 可設 `"left"` 或 `"right"`。
- **圖檔：** `.ico` 由程式自己讀（tkinter 讀不了 `.ico`），不用裝 Pillow；會挑最接近 128 像素（依螢幕縮放調整）的畫面，**不縮放**，所以邊緣最清楚。`.ico` 裡最好有 128 或 256 的畫面，只有 16～48 的話圖會很小。`.png` 最好看（半透明邊緣正常）；`.gif` 的透明只有「有／沒有」，邊緣會有鋸齒，而且**不會播放 GIF 動畫**，只當一張圖。
- **圖只會在啟動視窗裡滑動**，會被視窗邊緣切掉；只提供左右方向（上下滑會經過標題文字）。
- **一輪約 1.4 秒。** 載入比這快的話，使用者只會看到一部分；載入完成的瞬間，動畫可能正做到一半，視窗會直接關閉（不等這一輪做完，才不會拖慢啟動）。
- 圖讀不到或格式不對：記錄到 `error_log.txt`、主頁用紅字提醒，並改用轉圈，程式照常啟動。
- 套用主題與字體那一步，動畫會停一下；因為是用「時間」算位置，停完圖會直接跳到該在的位置。

## 小動畫（ui_core/anim.py）

| 動畫 | 說明 | 受 `ANIMATIONS` 控制 |
|---|---|---|
| 主視窗淡入 | 啟動畫面結束後，主視窗從透明淡入 0.25 秒 | 是 |
| 主頁按鈕滑入 | 主視窗淡入完成後，按鈕依序（每顆間隔 0.05 秒）從左或右滑入：單欄時左右交替（第 1 顆從左、第 2 顆從右…）；多欄時靠左的欄從左、靠右的欄從右、正中間從左。切換主題、改介面大小時不重播 | 是 |
| 進度條平滑 | `ProgressWindow.step()` 這一步花越久，滑動越久（最多 0.2 秒，且不超過該步時間的 15%）；很快的步驟不滑動 | 是 |
| Toast 提示訊息 | `self.app.toast("已儲存", kind="ok", seconds=3)`；右下角滑入、停住、淡出，點一下可關；多則會往上疊 | 否（關動畫時仍顯示，只是沒有滑動淡出） |
| `BusySpinner` | 忙碌轉圈元件：`sp = BusySpinner(parent, app); sp.pack(); sp.start()` … `sp.stop()` | 否 |

自己要做動畫時用：`anim.animate(widget, 秒數, step)`（step 會收到 0→1 的進度）、`anim.fade_in(視窗)`。全部依時間計算；畫面卡住時動畫從卡住的地方接著走，不會直接跳到結束；每格畫得慢時會跳過幾格趕上時間，不會變慢動作。

### 限制與缺點
- tkinter 的元件沒有「透明度」，所以主頁按鈕只能「滑入」，做不到單顆按鈕淡入；整個視窗淡入靠 `-alpha`（Windows 沒問題，Linux 要看桌面環境）。
- 按鈕是在自己的「格子」裡滑動，超出格子的部分會被切掉，看起來是從格子邊緣滑出來，不是從視窗邊緣飛進來。
- 動畫靠 `after()`，主執行緒被佔住時（長迴圈、沒有 `update()`）不會動，轉圈也一樣。
- Windows 的計時器大約 15 毫秒一格，所以最高約 60 格／秒。
- 滑入要同時移動好幾顆 sv-ttk 按鈕，每格都要重畫，是最吃力的動畫；覺得卡就把 `ANIM_HOME_SLIDE = False`（或 `ANIM_FADE = False`）單獨關掉。
- 動畫時間（0.25～0.35 秒）寫在程式裡，要改請改 `app.py`、`toast.py`。

## 優先載入項（主視窗出現之前先執行）

在 `startup/` 放一個 .py 檔，裡面寫一個繼承 `StartupTask` 的類別（複製 `_template_startup.py` 最快）。
程式啟動時自動掃描，依 `order`（小的先）一項一項執行，全部做完主視窗才出現。

```python
from ui_core import StartupTask

class LoadDataStartup(StartupTask):
  title = "讀取資料中"   # 啟動畫面上顯示的文字
  order = 20             # 數字小的先做
  timeout = 10           # 最多等幾秒，超過就略過
  threaded = True        # True＝背景執行緒（不能碰 tkinter）

  def run(self, ctx):
    ctx.set_text("步驟 1/2")        # 更新啟動畫面小字（可省略）
    return {"rows": 100}            # 回傳值 → app.startup_results["LoadDataStartup"]
```

- **失敗一律繼續啟動：** 出錯或逾時只會寫進 `error_log.txt`，並在主頁用紅字提醒，不會讓程式打不開。
- **啟動畫面：** 預設一開程式就馬上顯示（`SPLASH_DELAY = 0`）。想讓「很快就開好」的時候不閃一下，可設 `SPLASH_DELAY = 0.3`；想讓動畫看完整，可設 `SPLASH_MIN_SECONDS = 2`（都設在 main.py 的 App 裡）。
- **換成自己的動畫：** 在 App 裡覆寫 `make_splash()`，回傳有 `set_status(text, done, total)`、`tick()`、`destroy()` 三個方法的物件（見 `ui_core/splash.py`）。
- **拿回傳值：** `init_shared_state()` 和各模式裡用 `self.app.startup_results["類別名稱"]`；失敗的項目不會出現在裡面，用 `.get()` 取比較安全。

### 限制與缺點（請務必看）
1. **背景執行緒裡不可以碰 tkinter**（視窗、`tk.StringVar` 等），會當機。一定要用就設 `threaded = False`，但它跑的時候啟動畫面會停住。
2. **逾時只是「不再等它」**，背景那一項其實還在跑，沒辦法強制停止。連網請自己也設連線逾時（例如 `urllib` 的 `timeout=3`）。
3. **主視窗在全部準備好之前是藏起來的。** 所以一定要有啟動畫面（預設有）；如果你覆寫 `make_splash()` 回傳 `None`，又做得很久，使用者會以為程式沒反應。
4. **碰 tkinter 的步驟會讓動畫停一下**：套用主題與字體、`init_shared_state()`、建立各模式物件、建立主頁，都只能在主執行緒做。只有「載入模式檔（import）」和背景的優先項會讓動畫持續轉。很花時間的事請放進優先項（背景），不要放那裡。
5. **「檢查 sv-ttk 有沒有安裝」不能放這裡**：sv-ttk 沒裝的話程式到不了這一步（程式會退回一般外觀繼續執行）。
6. **不走首頁（`START_MODE`）時看不到主頁，所以紅字提醒也看不到**，只能到 `error_log.txt` 查。
7. 打包成 exe 後新增優先項要重新打包（`build_exe.bat` 已加 `--collect-submodules startup`）。

## 主頁按鈕排版（依視窗大小自動調整）

規則：**能一欄就一欄**（跟以前一樣直排）；只有視窗太矮、一欄放不下時，才依視窗寬度分成多欄。
最後一排按鈕數不滿時靠左。寬度只夠一欄就維持一欄，拖動視窗大小時會即時重排。
- 排幾欄由 `ui_core/app.py` 的 `pick_columns()` 決定（純計算，可單獨測試）。
- 缺點：全部分欄後還是放不下（模式很多、視窗又很矮）時，下方內容仍會被切到，沒有捲動功能。

## 不走首頁（單一功能的程式）

在 `main.py` 的 App 類別加一行：`START_MODE = "hello_mode"`（模式檔名，不含 .py）。
- 程式一開就直接進那個模式，不顯示主頁。
- 視窗上方多一個選單列「檢視」：切換主題、介面大小。（缺點：Windows 的選單列不會跟著變深色。）
- 模式裡用 `add_home_button(...)` 放的「返回主選單」按鈕會自動隱藏。**舊模式如果直接寫 `ttk.Button(... command=app.show_main_home)`，按下去會變成「重新開始這個模式」**，要改用 `add_home_button`。
- 切換主題或介面大小時，畫面會回到模式的第一頁（跟有主頁時「回主頁」是同一個道理）。
- 找不到那個模式，或它的 `start()` 出錯，會退回主頁並用紅字說明。

## 共用元件（ui_core/widgets.py）

都是「元件＋捲軸」的組合，顏色自動跟主題一致。外框要自己 `pack`，真正的元件在屬性裡。

```python
from ui_core import ScrollTree, ScrollListbox, ScrollText, add_home_button

# 表格：欄位 = (id, 標題, 寬度[, 對齊])，寬度會自動依縮放換算
st = ScrollTree(parent, [("name", "檔名", 320), ("size", "大小", 90, "e")], app=self.app)
st.pack(fill="both", expand=True)
st.tree.insert("", "end", values=("a.txt", "1 KB"))   # st.tree 是 ttk.Treeview
st.clear()                                            # 清空所有列

# 清單框
sl = ScrollListbox(parent, font=self.app.font_list)
sl.pack(fill="both", expand=True)
sl.listbox.insert("end", "項目")                      # sl.listbox 是 tk.Listbox

# 文字區（預設唯讀；寫入前先 state="normal"，寫完改回 "disabled"）
tx = ScrollText(parent, font=(self.app.base_family, 10), height=8)
tx.pack(fill="both", expand=True)

# 返回主選單按鈕（不走首頁時自動隱藏）
add_home_button(bar, self.app, side="right", padx=4)
```

舊的五個模式**沒有被改動**，仍用自己原本的寫法；要換成新元件時再一個一個改。

### 新元件和舊寫法的小差異
- `ScrollListbox`：選取框顏色用 `listbox_colors()`（強調色 `accent`），organize 原本手動設的是 `sel_bg`，換過去後邊框顏色會略有不同。
- `ScrollText`：外觀取自 ai_chat 的對話區（有邊框、內距）；server 的 log 區原本沒有邊框和內距。

## 來源對照（原本在哪 → 現在在哪）

| 原本 | 現在 | 改了什麼 |
|---|---|---|
| main.py `ExcelProcessorApp` | ui_core/app.py `AppShell` | 拿掉 InfoCache／range_settings／「科展資料處理」／「By 洪旭辰」，改成可覆寫的設定與 `init_shared_state()`；其餘程式原樣 |
| main.py 的 sv-ttk 載入 | ui_core/app.py | 原樣 |
| services.py `px/center_dialog/clear_container` | ui_core/services.py | 原樣 |
| core.py `app_dir`、`enable_high_dpi` | ui_core/paths.py | 原樣 |
| core.py 色票、主題、介面大小、`listbox_colors` | ui_core/theme.py | 原樣；檔案讀寫改用 store.py |
| core.py `_disp_width`、`natural_key` | ui_core/textutil.py | 原樣（保留 `_disp_width` 別名） |
| dialogs.py `ProgressWindow`、`open_file` | ui_core/dialogs.py | 原樣 |
| dialogs.py `CheckList` | ui_core/widgets.py | 原樣 |
| ai_chat.py Markdown 渲染 | ui_core/markdown.py | 原樣 |
| modes/base.py | ui_core/mode.py | 說明文字改成通用的 |
| modes/__init__.py 的掃描 | ui_core/loader.py | 掃描規則原樣；寫死的三個保底模式名稱改成參數 |
| 三處重複的「讀／寫 json」 | ui_core/store.py | 新整理出來的共用函式（行為相同） |
| （新增）優先載入項 | ui_core/startup.py、splash.py、startup/ | 原專案沒有這項功能，全新寫的 |

## 這次沒有放進本體的（科展專屬）

- core.py：Excel 解析、Rx／A0 計算、取值範圍、InfoCache、`build_points`、`load_item_mapping`
- dialogs.py `RangeDialog`；services.py 的 `load_infos`、日期解析、`request_manual_date`、`open_range_dialog`
- charts.py（圖表，綁定科展資料格式）
- ai_chat.py 的 AI 分頁 `AIMixin`、Gemini／OpenAI 連線
- 全部 modes（列印、整理、檢視、伺服器、光譜）

## 打包成 exe

`build_exe.bat` 會加 `--collect-submodules modes --collect-data sv_ttk`。
新增模式後要重新打包。若打包後模式沒出現，把檔名（不含 .py）填進 `FALLBACK_MODE_NAMES`。
