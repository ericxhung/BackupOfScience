"""設定檔（JSON）讀寫。

原本 core.py（range_setting.json、theme_setting.json）和 ai_chat.py（gemini_setting.json）
各自寫了一份幾乎一樣的「讀 json／寫 json」，這裡統一成兩個函式。
檔案一律放在 app_dir() 底下。
"""

import json
import os

from .paths import app_dir


def load_json(filename, default=None):
  """讀 app_dir()/filename；檔案不存在或壞掉就回傳 default。"""
  try:
    with open(os.path.join(app_dir(), filename), "r", encoding="utf-8") as f:
      return json.load(f)
  except Exception:
    return default


def save_json(filename, data, indent=None):
  """寫入 app_dir()/filename；成功回傳 True，失敗回傳 False（不會丟出錯誤）。"""
  try:
    with open(os.path.join(app_dir(), filename), "w", encoding="utf-8") as f:
      json.dump(data, f, ensure_ascii=False, indent=indent)
    return True
  except Exception:
    return False
