"""Markdown 顯示：把常見 Markdown 畫到 tk.Text 元件裡。（原本在 ai_chat.py，跟 AI 本身無關）

用法：
  md_setup_tags(text_widget, 字型名稱)      # 先設定一次樣式
  render_markdown(text_widget, markdown文字) # 再把內容畫進去
"""

import re
import tkinter as tk

from .textutil import _disp_width
from .theme import PAL


MD_INLINE = re.compile(
    r"\*\*(.+?)\*\*|`([^`]+)`|(?<![\*A-Za-z0-9])\*(?!\s)(.+?)(?<!\s)\*(?![\*A-Za-z0-9])"
    r"|\[([^\]]+)\]\(([^)]+)\)"
)


def md_setup_tags(txt, fam):
  mono = "Consolas"
  txt.tag_configure("md_h1", font=(fam, 15, "bold"), spacing1=8, spacing3=4)
  txt.tag_configure("md_h2", font=(fam, 13, "bold"), spacing1=6, spacing3=3)
  txt.tag_configure("md_h3", font=(fam, 11, "bold"), spacing1=4, spacing3=2)
  txt.tag_configure("md_b", font=(fam, 10, "bold"))
  txt.tag_configure("md_i", font=(fam, 10, "italic"))
  txt.tag_configure("md_code", font=(mono, 10), background=PAL["code_bg"])
  txt.tag_configure(
      "md_block", font=(mono, 10), background=PAL["block_bg"], lmargin1=14, lmargin2=14
  )
  txt.tag_configure("md_table", font=(mono, 10), lmargin1=8, lmargin2=8)
  txt.tag_configure("md_quote", foreground=PAL["muted"], lmargin1=14, lmargin2=14)
  txt.tag_configure("md_link", foreground=PAL["link"], underline=True)
  txt.tag_configure("md_hr", foreground=PAL["faint"])


def _md_inline(txt, text, base=()):
  pos = 0
  for m in MD_INLINE.finditer(text):
    if m.start() > pos:
      txt.insert(tk.END, text[pos:m.start()], base)
    if m.group(1) is not None:
      txt.insert(tk.END, m.group(1), base + ("md_b",))
    elif m.group(2) is not None:
      txt.insert(tk.END, m.group(2), base + ("md_code",))
    elif m.group(3) is not None:
      txt.insert(tk.END, m.group(3), base + ("md_i",))
    else:
      txt.insert(tk.END, m.group(4), base + ("md_link",))
      txt.insert(tk.END, f" ({m.group(5)})", base)
    pos = m.end()
  if pos < len(text):
    txt.insert(tk.END, text[pos:], base)


def _md_table(txt, rows):
  cols = max(len(r) for r in rows)
  rows = [r + [""] * (cols - len(r)) for r in rows]
  widths = [max(_disp_width(r[c]) for r in rows) for c in range(cols)]
  for ri, r in enumerate(rows):
    cells = [r[c] + " " * (widths[c] - _disp_width(r[c])) for c in range(cols)]
    txt.insert(tk.END, " │ ".join(cells) + "\n", ("md_table", "md_b") if ri == 0 else ("md_table",))
    if ri == 0:
      txt.insert(tk.END, "─┼─".join("─" * w for w in widths) + "\n", ("md_table",))


def render_markdown(txt, text):
  """把常見 Markdown（標題、粗斜體、程式碼、清單、引用、表格、連結）畫到 Text 元件。"""
  lines = text.replace("\r\n", "\n").split("\n")
  i = 0
  while i < len(lines):
    line = lines[i]
    st = line.strip()
    if st.startswith("```"):
      i += 1
      code = []
      while i < len(lines) and not lines[i].strip().startswith("```"):
        code.append(lines[i])
        i += 1
      i += 1
      txt.insert(tk.END, "\n".join(code) + "\n", ("md_block",))
      continue
    if st.startswith("|") and st.count("|") >= 2:
      rows = []
      while i < len(lines) and lines[i].strip().startswith("|"):
        cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
        if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
          rows.append(cells)
        i += 1
      if rows:
        _md_table(txt, rows)
      continue
    m = re.match(r"^(#{1,6})\s+(.*)$", st)
    if m:
      lvl = min(len(m.group(1)), 3)
      _md_inline(txt, m.group(2), (f"md_h{lvl}",))
      txt.insert(tk.END, "\n")
    elif re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", st):
      txt.insert(tk.END, "─" * 40 + "\n", ("md_hr",))
    elif re.match(r"^\s*[-*+]\s+", line):
      ind = len(line) - len(line.lstrip())
      body = re.sub(r"^\s*[-*+]\s+", "", line)
      txt.insert(tk.END, "　" * (ind // 2) + "• ")
      _md_inline(txt, body)
      txt.insert(tk.END, "\n")
    elif re.match(r"^\s*\d+[.)]\s+", line):
      ind = len(line) - len(line.lstrip())
      mm = re.match(r"^\s*(\d+[.)])\s+(.*)$", line)
      txt.insert(tk.END, "　" * (ind // 2) + mm.group(1) + " ")
      _md_inline(txt, mm.group(2))
      txt.insert(tk.END, "\n")
    elif st.startswith(">"):
      _md_inline(txt, st.lstrip("> ").strip(), ("md_quote",))
      txt.insert(tk.END, "\n")
    else:
      _md_inline(txt, line)
      txt.insert(tk.END, "\n")
    i += 1

