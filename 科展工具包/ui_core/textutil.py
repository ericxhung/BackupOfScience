"""跟畫面無關的小文字工具。（原本散在 core.py / charts.py）"""

import re
import unicodedata


def disp_width(t):
  """文字的「顯示寬度」：中文字算 2、英文數字算 1（排表格對齊用）。"""
  return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in t)


# 舊程式用的名字是 _disp_width，保留別名，舊的模式檔不用改
_disp_width = disp_width


def natural_key(text):
  """自然排序用：'item2' 會排在 'item10' 前面。 sorted(list, key=natural_key)"""
  return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", str(text))]
