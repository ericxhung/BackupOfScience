"""自動找出 modes 資料夾裡的所有模式。（原本寫在 modes/__init__.py）

規則（跟原本完全一樣）：資料夾裡每個 .py 檔（檔名不是 _ 開頭、也不是 base.py），
只要裡面有繼承 Mode 的類別，就會自動出現在主頁。
某個模式載入失敗時，會記到錯誤清單，不會讓整個程式打不開。

跟原本不同的地方只有一個：原本「打包成 exe 後保底列出三個模式名稱」是寫死在
modes/__init__.py 裡的，現在改成參數 fallback_names，由各專案自己決定。
"""

import importlib
import pkgutil
import sys

from .mode import Mode


def discover_modes(package_name="modes", fallback_names=(), progress=None):
  """回傳 (模式類別清單, 載入失敗清單 [(檔名, 錯誤訊息)])。

  fallback_names：打包成 exe 之後，保底再加進去找的模式檔名（不含 .py）。
  progress：每載入一個模式檔之前會呼叫 progress(檔名)，給啟動畫面顯示進度用（可省略）。
  """
  classes = []
  errors = []

  pkg = importlib.import_module(package_name)
  names = {m.name for m in pkgutil.iter_modules(pkg.__path__)}
  if getattr(sys, "frozen", False):
    names |= set(fallback_names)

  for name in sorted(names):
    if name.startswith("_") or name == "base":
      continue
    if progress is not None:
      progress(name)
    try:
      mod = importlib.import_module(f"{package_name}.{name}")
    except Exception as e:
      errors.append((name, f"{type(e).__name__}: {e}"))
      continue
    for obj in vars(mod).values():
      if (
          isinstance(obj, type)
          and issubclass(obj, Mode)
          and obj is not Mode
          and obj.__module__ == mod.__name__
      ):
        classes.append(obj)

  classes.sort(key=lambda c: (c.order, c.__name__))
  return classes, errors
