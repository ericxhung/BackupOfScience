"""共用元件：打勾清單、表格、清單框、文字區、返回主選單按鈕。

CheckList 原本在 dialogs.py；ScrollTree／ScrollListbox／ScrollText／add_home_button
是從各模式重複寫的「元件＋捲軸」組合整理出來的新元件（舊模式的程式沒有被改動）。
"""

import tkinter as tk
from tkinter import ttk

from .theme import PAL, listbox_colors


class CheckList(ttk.Frame):
  """打勾方塊清單（可捲動、全選／全不選）。"""

  def __init__(self, parent, title, height_px, fam, app=None):
    super().__init__(parent)
    self.vars = []
    self.fam = fam
    head = ttk.Frame(self)
    head.pack(fill="x")
    ttk.Label(head, text=title).pack(side="left")
    ttk.Button(head, text="全選", width=5, command=lambda: self.set_all(True)).pack(
        side="right"
    )
    ttk.Button(
        head, text="全不選", width=6, command=lambda: self.set_all(False)
    ).pack(side="right", padx=4)
    body = ttk.Frame(self)
    body.pack(fill="both", expand=True, pady=(2, 0))
    self.canvas = tk.Canvas(
        body, height=height_px, highlightthickness=1,
        highlightbackground=PAL["card_border"], bg=PAL["card"],
    )
    sb = ttk.Scrollbar(body, orient="vertical", command=self.canvas.yview)
    self.canvas.configure(yscrollcommand=sb.set)
    self.canvas.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    self.inner = tk.Frame(self.canvas, bg=PAL["card"])
    self.win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
    self.inner.bind(
        "<Configure>",
        lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
    )
    self.canvas.bind(
        "<Configure>", lambda e: self.canvas.itemconfigure(self.win, width=e.width)
    )

  def _on_wheel(self, event):
    self.canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")

  def set_items(self, labels, checked=True):
    for w in self.inner.winfo_children():
      w.destroy()
    self.vars = []
    for text in labels:
      v = tk.BooleanVar(value=checked)
      cb = tk.Checkbutton(
          self.inner, text=text, variable=v, anchor="w", bg=PAL["card"],
          fg=PAL["fg"], activebackground=PAL["hover"], activeforeground=PAL["fg"],
          selectcolor=PAL["card"], font=(self.fam, 10), bd=0,
          highlightthickness=0,
      )
      cb.pack(fill="x", anchor="w")
      self.vars.append(v)
    self.canvas.yview_moveto(0)

  def set_all(self, value):
    for v in self.vars:
      v.set(value)

  def checked(self):
    return [i for i, v in enumerate(self.vars) if v.get()]


class ScrollTree(ttk.Frame):
  """表格＋垂直捲軸。（整理自 organize／server／view／RangeDialog 重複的寫法）

  cols：欄位清單，每個欄位是 (欄位id, 標題, 寬度) 或 (欄位id, 標題, 寬度, 對齊)。
        寬度是未縮放像素，有給 app 會自動依縮放換算；對齊預設 "w"（靠左），數字欄可用 "e"。
  用法：
    st = ScrollTree(parent, [("name", "檔名", 320), ("size", "大小", 90, "e")], app=self.app)
    st.pack(fill="both", expand=True)       # 外框要自己 pack／grid
    st.tree.insert("", "end", values=("a.txt", "1 KB"))   # 真正的 Treeview 是 st.tree
  """

  def __init__(self, parent, cols, app=None, selectmode="extended", height=None):
    super().__init__(parent)
    px = app.px if app is not None else (lambda n: n)
    opts = {"height": height} if height else {}
    self.tree = ttk.Treeview(
        self, columns=[c[0] for c in cols], show="headings",
        selectmode=selectmode, **opts
    )
    for c in cols:
      cid, text, width = c[0], c[1], c[2]
      anchor = c[3] if len(c) > 3 else "w"
      self.tree.heading(cid, text=text)
      self.tree.column(cid, width=px(width), anchor=anchor)
    self.tree.pack(side="left", fill="both", expand=True)
    sb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
    sb.pack(side="right", fill="y")
    self.tree.configure(yscrollcommand=sb.set)

  def clear(self):
    """刪掉所有列。"""
    self.tree.delete(*self.tree.get_children())


class ScrollListbox(ttk.Frame):
  """清單框（顏色跟主題一致）＋垂直捲軸。真正的 Listbox 是 .listbox。

  用法：
    sl = ScrollListbox(parent, font=self.app.font_list)
    sl.pack(fill="both", expand=True)
    sl.listbox.insert(tk.END, "項目")
  """

  def __init__(self, parent, selectmode="extended", font=None, height=None):
    super().__init__(parent)
    opts = {"font": font} if font else {}
    if height:
      opts["height"] = height
    self.listbox = tk.Listbox(
        self, selectmode=selectmode, activestyle="none",
        **listbox_colors(), **opts
    )
    self.listbox.pack(side="left", fill="both", expand=True)
    sb = ttk.Scrollbar(self, orient="vertical", command=self.listbox.yview)
    sb.pack(side="right", fill="y")
    self.listbox.configure(yscrollcommand=sb.set)


class ScrollText(ttk.Frame):
  """文字區（顏色跟主題一致）＋垂直捲軸。真正的 Text 是 .text。

  預設唯讀（state="disabled"）：要寫入時先 text.configure(state="normal")，寫完改回 "disabled"。
  用法：
    st = ScrollText(parent, font=(self.app.base_family, 10), height=8)
    st.pack(fill="both", expand=True)
  """

  def __init__(self, parent, font=None, height=8, wrap="word", state="disabled"):
    super().__init__(parent)
    opts = {"font": font} if font else {}
    self.text = tk.Text(
        self, wrap=wrap, state=state, height=height, padx=8, pady=6,
        bg=PAL["card"], fg=PAL["fg"], insertbackground=PAL["fg"],
        relief="flat", highlightthickness=1,
        highlightbackground=PAL["card_border"], highlightcolor=PAL["accent"],
        **opts
    )
    self.text.pack(side="left", fill="both", expand=True)
    sb = ttk.Scrollbar(self, orient="vertical", command=self.text.yview)
    sb.pack(side="right", fill="y")
    self.text.configure(yscrollcommand=sb.set)


def add_home_button(parent, app, text="返回主選單", **pack_opts):
  """建立並 pack 一顆「返回主選單」按鈕；回傳按鈕。

  如果這個程式「不走首頁」（app.has_home 是 False），就什麼都不做、回傳 None，
  所以模式裡可以放心一律這樣寫：
    add_home_button(bar, self.app, side="right", padx=4)
  """
  if not getattr(app, "has_home", True):
    return None
  btn = ttk.Button(parent, text=text, command=app.show_main_home)
  btn.pack(**pack_opts)
  return btn
