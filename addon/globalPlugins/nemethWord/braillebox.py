# nemethWord：輸入框的寬度與游標
# 一行的方數照點字顯示器（NVDA 一次顯示輸入框的一行，方數對上，上下鍵一次就是完整的一行）；
# 螢幕上的游標畫成點 7、8，跟點字顯示器、NVDA 點字檢視器一樣。（2026-12-27 使用者定）
import ctypes
from ctypes import wintypes

import wx

_user32 = ctypes.WinDLL("user32")  # 自己一份：下面設 restype，不要動到 NVDA 共用的 windll.user32
_user32.GetFocus.restype = wintypes.HWND
_user32.SendMessageW.restype = ctypes.c_ssize_t
_gdi32 = ctypes.WinDLL("gdi32")
_gdi32.SelectObject.restype = wintypes.HGDIOBJ
_EM_GETRECT = 0x00B2
_WM_GETFONT = 0x0031
_FULL = "\u283f"
DEFAULT_COLS = 40
# 超過這個方數（例如 80 方的顯示器）在螢幕上放不下，折半
_MAX_COLS = 48
# (字型, 最大, 最小)。Cascadia Mono 的空方跟其他點字一樣寬，折行才會剛好；字比較窄，要大一點看起來才一樣大。
# 沒有的電腦用 Segoe UI Symbol：空方窄一點，空方多的行會多排一方左右
_FONTS = (("Cascadia Mono", 40, 25), ("Segoe UI Symbol", 32, 20))


def lineCells(displayCols, defaultCols=DEFAULT_COLS):
	"""輸入框一行排幾方：顯示器方數減 1，最後一方留給打在行尾的游標。沒有顯示器用預設方數。"""
	cols = displayCols if displayCols and displayCols > 0 else defaultCols
	while cols > _MAX_COLS:
		cols //= 2
	return max(8, cols - 1)


def currentLineCells():
	import braille
	import config

	cols, default = 0, DEFAULT_COLS
	h = braille.handler
	if h and h.displaySize > 0:
		dims = getattr(h, "displayDimensions", None)  # 多行的顯示器：一行的方數
		cols = getattr(dims, "numCols", 0) or h.displaySize
	try:
		default = int(config.conf["brailleViewer"]["defaultCellCount"])
	except Exception:
		pass
	return lineCells(cols, default)


def cursorDots():
	"""NVDA 設定的游標形狀裡的點 7、點 8（都沒有就用點 7、8）"""
	try:
		import config

		return int(config.conf["braille"]["cursorShapeFocus"]) & 0xC0 or 0xC0
	except Exception:
		return 0xC0


def _formatRect(edit):
	r = wintypes.RECT()
	_user32.SendMessageW(wintypes.HWND(edit.GetHandle()), _EM_GETRECT, 0, ctypes.byref(r))
	return r


def _cellWidth(edit):
	return edit.GetTextExtent(_FULL * 40).width / 40


def setup(edit, cells, workWidth=None):
	"""設定字型，傳回輸入框要多寬（像素）才會一行剛好排 cells 方。螢幕放不下時把字縮小。"""
	if workWidth is None:
		workWidth = min(wx.Display(i).GetClientArea().width for i in range(wx.Display.GetCount()))
	face, big, small = next((f for f in _FONTS if wx.FontEnumerator.IsValidFacename(f[0])), _FONTS[-1])
	for size in range(big, small - 1, -1):
		edit.SetFont(wx.Font(size, wx.FONTFAMILY_DEFAULT, wx.FONTSTYLE_NORMAL, wx.FONTWEIGHT_NORMAL, faceName=face))
		cell = _cellWidth(edit)
		# 右邊多留將近一方：行尾的游標（點 7、8）才畫得出來，又不夠再排一方
		want = int(cells * cell + cell - 1)
		# 高度要夠一行，不然系統不更新排版範圍，量不準
		edit.SetSize((want + 200, edit.GetCharHeight() * 3))
		rect = _formatRect(edit)
		width = want + edit.GetSize().width - (rect.right - rect.left)
		if width + edit.FromDIP(40) <= workWidth:
			break
	return width


class DotsCaret:
	"""把輸入框的系統游標換成點 7、8（同一個字型畫的，剛好落在那一方的下面）。
	只換游標的樣子，不寫進文字，NVDA 讀到的內容和游標位置都不變。"""

	def __init__(self, edit, dots=0xC0):
		self._edit = edit
		# 系統用 XOR 畫游標：黑的地方不變、白的地方反白。
		# 直接拿輸入框正在用的字型（WM_GETFONT）畫：wx 在點陣圖上照 96 DPI 算點數，
		# 螢幕縮放 125% 時點會太小、太高，疊到點 3、6（2026-12-27 使用者回報）
		self._bmp = wx.Bitmap(max(1, round(_cellWidth(edit))), max(1, edit.GetCharHeight()))
		dc = wx.MemoryDC(self._bmp)
		dc.SetBackground(wx.BLACK_BRUSH)
		dc.Clear()
		hdc = wintypes.HDC(int(dc.GetHandle()))
		old = _gdi32.SelectObject(hdc, wintypes.HGDIOBJ(
			_user32.SendMessageW(wintypes.HWND(edit.GetHandle()), _WM_GETFONT, 0, 0)))
		_gdi32.SetTextColor(hdc, 0xFFFFFF)
		_gdi32.SetBkMode(hdc, 1)  # TRANSPARENT
		_gdi32.TextOutW(hdc, 0, 0, chr(0x2800 | dots), 1)
		_gdi32.SelectObject(hdc, wintypes.HGDIOBJ(old))
		dc.SelectObject(wx.NullBitmap)
		# 輸入框每次得到焦點都會重新建立自己的游標，建好之後再換
		edit.Bind(wx.EVT_SET_FOCUS, self._onFocus)

	def _fixPos(self, x, y):
		"""剛得到焦點時系統給的游標位置可能是舊的：跟插入點對不上就改用算出來的"""
		edit = self._edit
		if edit.IsEmpty():
			r = _formatRect(edit)
			return r.left, r.top
		at = edit.GetInsertionPoint()
		want = edit.PositionToCoords(at)
		near = lambda px, py: abs(px - x) <= 2 and abs(py - y) <= 2
		if near(want.x, want.y):
			return x, y
		if at:
			# 折行的地方，同一個插入點可以在上一行的行尾：這樣也對
			prev = edit.PositionToCoords(at - 1)
			if near(prev.x + _cellWidth(edit), prev.y):
				return x, y
		return want.x, want.y

	def _onFocus(self, evt):
		evt.Skip()
		wx.CallAfter(self.apply)

	def apply(self):
		if not self._edit:
			return False
		hwnd = wintypes.HWND(self._edit.GetHandle())
		_user32.GetFocus.restype = wintypes.HWND
		if _user32.GetFocus() != hwnd.value:
			return False
		pos = wintypes.POINT()
		_user32.GetCaretPos(ctypes.byref(pos))
		if not _user32.CreateCaret(hwnd, wintypes.HBITMAP(int(self._bmp.GetHandle())), 0, 0):
			return False
		_user32.SetCaretPos(*self._fixPos(pos.x, pos.y))
		_user32.ShowCaret(hwnd)
		return True
