"""舊的寫法相容：現有的模式檔寫 `from modes.base import Mode` 還是可以用。
Mode 本體已搬到 ui_core/mode.py；新的模式建議直接 `from ui_core import Mode`。
"""

from ui_core.mode import Mode  # noqa: F401
