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
│   ├─ dialogs.py     ProgressWindow（進度視窗）、open_file()
│   ├─ widgets.py     CheckList、ScrollTree、ScrollListbox、ScrollText、add_home_button
│   ├─ markdown.py    render_markdown()：把 Markdown 畫進 tk.Text
│   ├─ store.py       load_json() / save_json()：設定檔讀寫
│   ├─ textutil.py    disp_width()、natural_key()
│   └─ paths.py       app_dir()、enable_high_dpi()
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
| `FALLBACK_MODE_NAMES` | 打包 exe 後保底列入的模式檔名 | () |
| `START_MODE` | 不走首頁：直接進這個模式（檔名或類別名） | None |
| `init_shared_state()` | 覆寫它，建立全部模式共用的資料 | 什麼都不做 |

## 模式裡可用的共用服務

`self.app.clear_container()`、`self.app.container`、`self.app.show_main_home()`、
`self.app.px(n)`、`self.app.center_dialog(top, w, h)`。
樣式：`H2.TLabel`、`Hint.TLabel`、`Title.TLabel`、`Accent.TButton`、`Big.TButton`。
顏色一律用 `from ui_core import PAL`（`PAL["fg"]`、`PAL["card"]`、`PAL["accent"]`、`PAL["warn"]`…），切換主題才會一起變。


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

## 這次沒有放進本體的（科展專屬）

- core.py：Excel 解析、Rx／A0 計算、取值範圍、InfoCache、`build_points`、`load_item_mapping`
- dialogs.py `RangeDialog`；services.py 的 `load_infos`、日期解析、`request_manual_date`、`open_range_dialog`
- charts.py（圖表，綁定科展資料格式）
- ai_chat.py 的 AI 分頁 `AIMixin`、Gemini／OpenAI 連線
- 全部 modes（列印、整理、檢視、伺服器、光譜）

## 打包成 exe

`build_exe.bat` 會加 `--collect-submodules modes --collect-data sv_ttk`。
新增模式後要重新打包。若打包後模式沒出現，把檔名（不含 .py）填進 `FALLBACK_MODE_NAMES`。
