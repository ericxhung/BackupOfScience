"""所有模式共用的「視窗服務」。（原本 services.py 裡跟 Excel 無關的三個函式）

主視窗會繼承它，所以模式裡可以用 self.app.px(...) 這種寫法呼叫。
需要 self.scale、self.theme_bg、self.container（由 AppShell 準備）。
"""


class ShellServices:
  def px(self, n):
    """把像素依目前縮放比例換算（寫死寬高時用，避免高解析度螢幕太小）。"""
    return int(n * self.scale)

  def center_dialog(self, top, w, h):
    """把一個 Toplevel 視窗（寬 w、高 h，單位是未縮放像素）置中在主視窗上。"""
    w, h = self.px(w), self.px(h)
    self.update_idletasks()
    x = self.winfo_rootx() + (self.winfo_width() - w) // 2
    y = self.winfo_rooty() + (self.winfo_height() - h) // 2
    top.geometry(f"{w}x{h}+{max(x, 0)}+{max(y, 0)}")
    top.configure(bg=self.theme_bg)
    top.transient(self)

  def clear_container(self):
    """清空目前畫面（換頁前先呼叫）。"""
    for widget in self.container.winfo_children():
      widget.destroy()
