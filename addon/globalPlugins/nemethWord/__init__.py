# Nemeth 數學式：Word、LibreOffice Writer 的 Nemeth 輸入與數學式朗讀
# NVDA+Alt+W：在 Word 裡開輸入框，用點字顯示器的點字鍵或一般鍵盤的六點鍵（F D S J K L）
#   打 Nemeth，Enter 轉成 LaTeX 交給 Word 變成數學式，插入後用 MathCAT 念出來。
#   游標在數學式上（含緊接在右邊）時改成修改：填入原本打的 Nemeth（存在文件變數），
#   沒有就用 MathCAT 轉；Enter 整個換掉（一個復原步驟）。
# NVDA+Alt+Shift+W：念出游標所在的數學式；按兩下進入 MathCAT 瀏覽。
# MathType 算式：NVDA+Alt+W 讀出來改，改好換成 Word 數學式。
# 朗讀（2026-12-17 併進來，設定裡可以分開關）：Word 裡的 MathType 算式（mathtype/）、
#   LibreOffice Writer 的數學式（appModules/soffice.py＋lo_helper.py）。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
# See the file COPYING.txt for more details.
import ctypes
import os
import re
import sys

import wx

import addonHandler
import api
import braille
import globalCommands
import globalPluginHandler
import inputCore
import gui
import mathPres
import speech
import ui
from logHandler import log
from scriptHandler import getLastScriptRepeatCount, script

from . import braillebox, libreoffice, mathbraille, multiline, report, selftest, settings, updater, wordMath

addonHandler.initTranslation()

try:
	from braille.input.gesture import BrailleInputGesture
except ImportError:  # 2026.1 以前
	from brailleInput import BrailleInputGesture

_LIB = os.path.join(os.path.dirname(__file__), "lib")
if _LIB not in sys.path:
	sys.path.insert(0, _LIB)

# Translators: the add-on's name: the category of its commands in Input gestures.
CATEGORY = _("Nemeth Math")
_MATH_GESTURE = inputCore.normalizeGestureIdentifier("kb:NVDA+alt+m")
BLANK = "⠀"
_INVISIBLE_RE = re.compile("[\u2061-\u2064]")  # 函數套用、隱形乘號、隱形逗號、隱形加號
# 六點鍵：F D S J K L = 1 2 3 4 5 6
SIX_KEYS = {ord("F"): 0x01, ord("D"): 0x02, ord("S"): 0x04, ord("J"): 0x08, ord("K"): 0x10, ord("L"): 0x20,
	ord("A"): 0x40, ord(";"): 0x80}  # 點 7 刪前一方、點 8 送出、點 7＋8 換行，跟點字顯示器一樣


def _done(edit):
	# Translators: spoken before the new equation.
	return _("Changed") if edit else _("Inserted")


def _notSameDoc(edit):
	return (_("This is no longer the original document; the equation was not changed") if edit
		else _("This is no longer the original document; nothing was inserted"))


def dotsText(cell):
	bits = ord(cell) - 0x2800
	if bits == 0:
		# Translators: a braille cell with no dots.
		return _("blank")
	return " ".join(str(i + 1) for i in range(8) if bits & (1 << i))


def isBraille(ch):
	return 0x2800 <= ord(ch) <= 0x28FF


# ── 輸入框開著時暫停豪點輸入法 ──
# 豪點在最底層攔下 F D S J K L、自己打出注音或英文，輸入框收不到六點鍵。
# 點字輸入法助手（BrlIMEHelper）也一樣：它的鍵盤 hook 把六點鍵變成點字鍵，交給它自己組字，
# 輸入框收不到（2026-12-12 使用者回報）。它自己的設定視窗開著時用 config_r["kbbrl_deactivated"]
# 讓 hook 放行，我們照用。
_OWNER = "nemethWord"


def _brlImeHelperPlugin():
	for p in list(globalPluginHandler.runningPlugins):
		if type(p).__module__.split(".")[-1] == "BrlIMEHelper":
			return p
	return None


class BrlImeHelperPause:
	def __init__(self):
		self._plugin = None
		self._old = None

	def pause(self):
		if self._plugin:
			return
		p = _brlImeHelperPlugin()
		if not p:
			return
		try:
			cfg = p.config_r
			self._old = cfg["kbbrl_deactivated"]
			cfg["kbbrl_deactivated"] = True
			self._plugin = p
			# 組到一半的注音清掉（豪點暫停時也是），不然回到 Word 會接著組
			try:
				p.clear()
			except Exception:
				log.exception("nemethWord: clear BrlIMEHelper")
			log.info("nemethWord: pause BrlIMEHelper (old %r)" % (self._old,))
		except Exception:
			log.exception("nemethWord: pause BrlIMEHelper")
			wx.CallLater(1500, ui.message, _("If Braille IME Helper is on, turn it off before typing"))

	def resume(self):
		p, self._plugin = self._plugin, None
		if not p:
			return
		try:
			p.config_r["kbbrl_deactivated"] = self._old
		except Exception:
			log.exception("nemethWord: resume BrlIMEHelper")
		self._old = None
		log.info("nemethWord: resume BrlIMEHelper")


def _sixdPlugin():
	for p in list(globalPluginHandler.runningPlugins):
		if type(p).__module__.split(".")[-1] == "sixdIME":
			return p
	return None


class SixdPause:
	def __init__(self):
		self._plugin = None
		self._oldMode = None
		self._brlIme = BrlImeHelperPause()  # 一起暫停、一起恢復

	def pause(self):
		self._brlIme.pause()
		if self._plugin:
			return
		p = _sixdPlugin()
		if not p:
			log.info("nemethWord: 6d-IME not running")
			return
		try:
			if hasattr(p, "pause"):
				p.pause(_OWNER)
				self._plugin = p
			elif not hasattr(p, "_mode"):
				raise AttributeError("6d-IME has neither pause nor _mode")
			elif p._mode is not None:
				# 舊版豪點沒有 pause：暫時把模式設成關閉（不切輸入法），之後設回去
				self._oldMode = p._mode
				p._mode = None
				self._plugin = p
		except Exception:
			# 不認得的豪點版本：不亂改，請學生自己關（等輸入框的報讀念完再說）
			log.exception("nemethWord: pause 6d-IME")
			self._plugin = None
			wx.CallLater(1500, ui.message, _("If Haodian Six-Key Braille Input (6d-IME) is on, turn it off before typing"))
			return
		if self._plugin:
			log.info("nemethWord: pause 6d-IME (old mode %r)" % (self._oldMode,))

	def resume(self):
		self._brlIme.resume()
		p, self._plugin = self._plugin, None
		if not p:
			return
		try:
			if hasattr(p, "resume"):
				p.resume(_OWNER)
			elif p._mode is None:  # 使用者在輸入框裡自己開了豪點就不蓋掉
				p._mode = self._oldMode
		except Exception:
			log.exception("nemethWord: resume 6d-IME")
		self._oldMode = None
		log.info("nemethWord: resume 6d-IME")


def disableIme(hwnd):
	# 這個輸入框不接輸入法（微軟注音中文模式會把 F D S 拿去組字）；只影響這個輸入框
	try:
		imm32 = ctypes.windll.imm32
		imm32.ImmAssociateContextEx.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint]
		if not imm32.ImmAssociateContextEx(hwnd, None, 0):
			log.info("nemethWord: ImmAssociateContextEx failed")
	except Exception:
		log.exception("nemethWord: disable IME")


class NemethDialog(wx.Dialog):
	# Translators: action is what Enter does in the input box, e.g. "insert".
	def __init__(self, parent, title=_("Type a Nemeth equation"), initial="", action=_("insert"), check=None):
		super().__init__(parent, title=title, style=wx.DEFAULT_DIALOG_STYLE | wx.STAY_ON_TOP)
		self.result = None
		# check(brl) 回傳 None（讀得懂）或 (說明, 第幾方或 None)；讀不懂就不關輸入框
		self._check = check
		self._down = set()
		self._chord = 0
		sizer = wx.BoxSizer(wx.VERTICAL)
		label = wx.StaticText(self, 
			# Translators: label of the input box; %s is what Enter does, e.g. "insert".
			label=_("Nemeth braille (Enter to %s, Ctrl+Enter for a new line, Esc to cancel)") % action)
		sizer.Add(label, 0, wx.ALL, 8)
		# 預設一行；聯立方程式、矩陣每一列打一行，Ctrl+Enter 換行時輸入框跟著變高
		self.edit = wx.TextCtrl(self, style=wx.TE_MULTILINE)
		# 字放大（低視力學生也看得到）
		label.SetFont(wx.Font(16, wx.FONTFAMILY_DEFAULT, wx.FONTSTYLE_NORMAL, wx.FONTWEIGHT_NORMAL))
		# 一行的方數照點字顯示器，游標畫成點 7、8
		cells = braillebox.currentLineCells()
		self._editWidth = braillebox.setup(self.edit, cells)
		self._caret = None
		try:
			self._caret = braillebox.DotsCaret(self.edit, braillebox.cursorDots())
		except Exception:
			log.exception("nemethWord: dots caret")  # 用原本的直線游標
		log.info("nemethWord: input box %d cells per line, %s %d pt" % (
			cells, self.edit.GetFont().GetFaceName(), self.edit.GetFont().GetPointSize()))
		self._lineH = self.edit.GetCharHeight()
		self._shownLines = 0
		# 不跟著說明文字變寬（wx.EXPAND），不然一行的方數就不對了
		sizer.Add(self.edit, 0, wx.LEFT | wx.RIGHT | wx.BOTTOM, 8)
		self._fitLines(1)
		self.SetSizerAndFit(sizer)
		self.edit.Bind(wx.EVT_TEXT, lambda e: (e.Skip(), wx.CallAfter(self._fitLines)))
		self.edit.Bind(wx.EVT_KEY_DOWN, self.onKeyDown)
		self.edit.Bind(wx.EVT_KEY_UP, self.onKeyUp)
		self.edit.Bind(wx.EVT_CHAR, self.onChar)
		# 沒有取消按鈕時 wx 不會把 Esc 當取消，自己接
		self.Bind(wx.EVT_CHAR_HOOK, self.onCharHook)
		if initial:
			self.edit.SetValue(initial)
			self.edit.SetInsertionPointEnd()
		self.edit.SetFocus()
		self.Bind(wx.EVT_SHOW, self.onShow)
		disableIme(self.edit.GetHandle())
		# 輸入框開著時暫停豪點（開之前暫停，關掉時恢復）
		self._sixd = SixdPause()
		self.Bind(wx.EVT_WINDOW_DESTROY, lambda e: (self._sixd.resume(), e.Skip()))
		# 不用 ShowModal：輸入框有時會在 NVDA 處理 Word 游標事件的中途打開，
		# 模態迴圈會讓 NVDA 主迴圈停到輸入框關掉（2026-12-11 log：Core frozen 40 秒）。
		# 改成一般視窗，關掉時呼叫 onDone(wx.ID_OK／wx.ID_CANCEL)
		self.onDone = None
		self.returnHwnd = None  # 關掉後焦點交回的視窗（Word）
		self._finished = False
		self.edit.Bind(wx.EVT_SET_FOCUS, self.onSetFocus)
		self.edit.Bind(wx.EVT_KILL_FOCUS, self.onKillFocus)
		self.Bind(wx.EVT_CLOSE, lambda e: self.finish(wx.ID_CANCEL))

	def finish(self, code):
		if self._finished:
			return
		self._finished = True
		self.Hide()
		if self.returnHwnd:
			ctypes.windll.user32.SetForegroundWindow(self.returnHwnd)
		if self.onDone:
			wx.CallAfter(self.onDone, code)

	def onShow(self, evt):
		evt.Skip()
		if evt.IsShown():
			wx.CallAfter(self._bringToFront, 0)

	def _bringToFront(self, tries):
		# 有時候對話框跳出來不在最前景，螢幕報讀不會發現：確認一下，不在就再拉一次
		if not self:
			return
		hwnd = self.GetHandle()
		user32 = ctypes.windll.user32
		if user32.GetForegroundWindow() != hwnd:
			self.Raise()
			user32.SetForegroundWindow(hwnd)
		self.edit.SetFocus()
		if user32.GetForegroundWindow() == hwnd:
			if tries:
				log.info("nemethWord: dialog brought to front after %d tries" % tries)
			return
		if tries < 5:
			wx.CallLater(150, self._bringToFront, tries + 1)
		else:
			log.info("nemethWord: dialog not in foreground")
			self._sixd.resume()  # 焦點還在別的程式；切到輸入框時會再暫停
			ui.message(_("The input box did not come to the front; press Alt+Tab to switch to it"))

	def hasFocus(self):
		try:
			return api.getFocusObject().windowHandle == self.edit.GetHandle()
		except Exception:
			return False

	def insertCell(self, cell):
		# 不念點位：點字顯示器上就看得到（使用者 2026-12-09：一直念點位很吵）
		self.edit.WriteText(cell)

	# ── 一般鍵盤六點鍵：同時按下的鍵全部放開時算一方 ──
	def onKeyDown(self, evt):
		code = evt.GetKeyCode()
		if code in (wx.WXK_RETURN, wx.WXK_NUMPAD_ENTER):
			self.onEnterKey(evt)
			return
		if code in SIX_KEYS and not evt.HasAnyModifiers():
			if code not in self._down:
				self._down.add(code)
				self._chord |= SIX_KEYS[code]
			return
		evt.Skip()

	def onKeyUp(self, evt):
		code = evt.GetKeyCode()
		if code in SIX_KEYS:
			self._down.discard(code)
			if not self._down and self._chord:
				chord, self._chord = self._chord, 0
				self._doChord(chord)
			return
		evt.Skip()

	def _doChord(self, chord):
		if chord & 0x3F:
			# 打字時碰到 A、; 不算
			self.insertCell(chr(0x2800 | chord & 0x3F))
		elif chord == 0x40:
			# 照倒退鍵走 NVDA 的流程，會念出刪掉的那一方
			wx.CallAfter(self._backspace)
		elif chord == 0x80:
			wx.CallAfter(self.onEnter)
		else:
			wx.CallAfter(self.newLine)

	@staticmethod
	def _backspace():
		from keyboardHandler import KeyboardInputGesture

		inputCore.manager.emulateGesture(KeyboardInputGesture.fromName("backspace"))

	def onSetFocus(self, evt):
		# 切回輸入框：豪點再暫停（關掉的途中不用）
		if not self._finished:
			self._sixd.pause()
		evt.Skip()

	def onKillFocus(self, evt):
		# 六點鍵還按著就切走視窗，放開的事件收不到：清掉，不然回來後下一方會多出點位
		self._down.clear()
		self._chord = 0
		# 輸入框還開著就切到別的程式：豪點要能用（2026-12-29 使用者以為豪點卡住）
		self._sixd.resume()
		evt.Skip()

	def onChar(self, evt):
		code = evt.GetKeyCode()
		if code == wx.WXK_SPACE:
			self.insertCell(BLANK)
			return
		if code < 32 or code >= wx.WXK_START or code == wx.WXK_DELETE:
			evt.Skip()
			return
		ch = chr(evt.GetUnicodeKey() or code)
		if isBraille(ch):
			evt.Skip()
		# 其他字元不收：輸入框裡只有點字

	def onCharHook(self, evt):
		code = evt.GetKeyCode()
		if code == wx.WXK_ESCAPE and not evt.HasAnyModifiers():
			self.finish(wx.ID_CANCEL)
			return
		# Enter 在對話框這一層先接：Ctrl+Enter 不一定送得到輸入框（2026-12-12 使用者回報不能換行）
		if code in (wx.WXK_RETURN, wx.WXK_NUMPAD_ENTER):
			self.onEnterKey(evt)
			return
		evt.Skip()

	def _fitLines(self, n=None):
		# 輸入框高度跟著行數（含太長折行的），最多 8 行
		if not self:
			return
		if n is None:
			n = max(self.edit.GetNumberOfLines(), self.edit.GetValue().count("\n") + 1)
		n = max(1, min(n, 8))
		if n == self._shownLines:
			return
		self._shownLines = n
		self.edit.SetMinSize((self._editWidth, self._lineH * n + self.FromDIP(10)))
		if self.GetSizer():
			self.GetSizer().Layout()
			self.Fit()

	# wx 的 PositionToXY／XYToPosition 把太長折行的也算一行；我們要的是 Ctrl+Enter 分的行。
	# 位置裡換行算 2（\r\n），GetRange、GetValue 給的是 \n
	def _rowAt(self, pos):
		"""位置 → (第幾列, 那一列的第幾方)，都從 0 算"""
		rows = self.edit.GetRange(0, pos).replace("\r", "").split("\n")
		return len(rows) - 1, len(rows[-1])

	@staticmethod
	def _posOf(lines, row, col):
		return sum(len(l) + 2 for l in lines[:row]) + col

	def onEnterKey(self, evt):
		# Enter 送出；Ctrl+Enter 換行（聯立方程式、矩陣的下一列）
		if evt.ControlDown():
			self.newLine()
		else:
			self.onEnter()

	def newLine(self):
		pos = self.edit.GetInsertionPoint()
		before = self.edit.GetValue()
		self.edit.WriteText("\n")
		value = self.edit.GetValue()
		if value.count("\n") == before.count("\n"):
			# WriteText 沒插進去（2026-12-12 實測）：整個重設
			y, x = self._rowAt(pos)
			lines = before.split("\n")
			if y < len(lines):
				lines[y:y + 1] = [lines[y][:x], lines[y][x:]]
				self.edit.SetValue("\n".join(lines))
				self.edit.SetInsertionPoint(self._posOf(lines, y + 1, 0))
			else:
				self.edit.SetValue(before + "\n")
				self.edit.SetInsertionPointEnd()
			value = self.edit.GetValue()
		style = ctypes.windll.user32.GetWindowLongW(self.edit.GetHandle(), -16)
		log.info("nemethWord: new line, multiline %s style %#x, %d lines %r" % (
			self.edit.IsMultiLine(), style & 0xFFFFFFFF, self.edit.GetNumberOfLines(), value))
		self._fitLines()
		y, x = self._rowAt(self.edit.GetInsertionPoint())
		# Translators: spoken after Ctrl+Enter: the line the cursor is now on.
		ui.message(_("line %d") % (y + 1))

	def onEnter(self):
		lines = self.edit.GetValue().replace("\r", "").replace(" ", BLANK).split("\n")
		# 前後的空行、每行前後的空方不算
		brl = "\n".join(l.strip(BLANK) for l in lines).strip("\n")
		if not brl.strip(BLANK + "\n"):
			ui.message(_("Nothing typed yet"))
			return
		if self._check:
			err = self._check(brl)
			if err:
				msg, col, row = err
				# 打錯不關輸入框：點字留著，游標移到讀不懂的那一方（多行的移到那一列開頭）
				nonEmpty = [i for i, l in enumerate(lines) if l.strip(BLANK)]
				if row and row <= len(nonEmpty):
					y = nonEmpty[row - 1]
					raw = lines[y]
					lead = len(raw) - len(raw.lstrip(BLANK))
					x = lead + col - 1 if col else lead
					self.edit.SetInsertionPoint(self._posOf(lines, y, max(0, min(x, len(raw)))))
				else:
					self.edit.SetInsertionPointEnd()
				ui.message(msg)
				return
		self.result = brl
		self.finish(wx.ID_OK)


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
	scriptCategory = CATEGORY

	def __init__(self):
		super().__init__()
		log.info("nemethWord: loaded, math gesture %s" % _MATH_GESTURE)
		self._dlg = None
		self._translator = None
		# 開機後在背景查一次新版本，有新版才問；延遲幾秒，不搶 NVDA 啟動
		wx.CallLater(5000, updater.check, True)
		# NVDA 選單 → 工具：回報問題。「檢查 Word 支援的數學指令」12-18 從選單拿掉（一般人用不到、會開新文件），
		# 改成輸入手勢裡沒有預設快速鍵的指令；平常用到時記下的結果會寫進回報檔
		self._reportItem = None
		# 點字顯示器的點字鍵：點字輸入法助手（BrlIMEHelper）也把 bk:dots 綁在顯示器的手勢表上，
		# NVDA 問全域附加元件的順序（runningPlugins 是 set）每次開機都可能不同，
		# 它排前面時點字鍵會被它拿走、再經過點字輸入表變成怪字。
		# 在找指令之前就先收：輸入框有焦點時不管排序都由我們收點位
		self._decide = getattr(inputCore, "decide_executeGesture", None)
		if self._decide is not None:
			self._decide.register(self._decideGesture)
		try:
			tools = gui.mainFrame.sysTrayIcon.toolsMenu
			self._reportItem = tools.Append(wx.ID_ANY, report.TITLE)
			gui.mainFrame.sysTrayIcon.Bind(wx.EVT_MENU, self._onReport, self._reportItem)
		except Exception:
			log.exception("nemethWord: report menu")
		# 朗讀（原本的 MathType 數學式朗讀、LibreOffice 數學式朗讀）：各自包好，一個出錯不影響其他
		try:
			settings.register()
			settings.onChanged = self._applySettings
		except Exception:
			log.exception("nemethWord: settings")
		self._applySettings()
		try:
			# 要在 wordomml 之前掛上：它從這裡拿數學式前後的文字
			from . import symbolfont

			symbolfont.install()
		except Exception:
			log.exception("nemethWord: Word symbol reading")
		try:
			from . import wordomml

			wordomml.install()
		except Exception:
			log.exception("nemethWord: Word object model equation reading")
		try:
			from . import scriptspeech

			scriptspeech.install()
		except Exception:
			log.exception("nemethWord: superscript reading")
		wx.CallLater(4000, self._askRemoveOld)

	def _applySettings(self):
		"""讀 MathType 算式、EQ 欄位：照設定換上或拿掉（舊的 MathType 數學式朗讀還在時讓它做，不要兩個一起換）"""
		try:
			from . import mathtype

			old = any(a.name == "mathTypeReader" for a in settings.oldAddons())
			if settings.get("readMathType") and not old:
				mathtype.install()
			else:
				mathtype.uninstall()
			log.info("nemethWord: MathType reading %s, LibreOffice reading %s" % (
				mathtype.installed(), settings.get("readLibreOffice")))
		except Exception:
			log.exception("nemethWord: MathType reading")
		try:
			from .mathtype import uiaword

			uiaword.setEq(settings.get("readEqField"))
			log.info("nemethWord: EQ field reading %s" % settings.get("readEqField"))
		except Exception:
			log.exception("nemethWord: EQ field reading")

	def _askRemoveOld(self):
		try:
			settings.askRemoveOld()
		except Exception:
			log.exception("nemethWord: old add-ons")
		# 接在後面問，兩個對話框不會同時出現
		mathbraille.start()

	def terminate(self):
		try:
			mathbraille.stop()
		except Exception:
			log.exception("nemethWord: stop math braille check")
		if self._decide is not None:
			try:
				self._decide.unregister(self._decideGesture)
			except Exception:
				log.exception("nemethWord: unregister decide_executeGesture")
		try:
			from . import mathtype, scriptspeech, symbolfont, wordomml

			scriptspeech.uninstall()
			mathtype.uninstall()
			wordomml.uninstall()
			symbolfont.uninstall()
			settings.onChanged = None
			settings.unregister()
		except Exception:
			log.exception("nemethWord: terminate readers")
		# 輸入框還開著（NVDA 結束或重新載入附加元件）：照關閉的流程收，
		# prePopup 要配 postPopup；豪點的暫停在視窗銷毀時恢復
		dlg, self._dlg = self._dlg, None
		if dlg:
			try:
				dlg._finished = True
				gui.mainFrame.postPopup()
				dlg.Destroy()
			except Exception:
				log.exception("nemethWord: close dialog on terminate")
		for item in (self._reportItem,):
			if item:
				try:
					gui.mainFrame.sysTrayIcon.toolsMenu.Remove(item)
				except (AttributeError, RuntimeError):
					pass
		super().terminate()

	# ── 回報問題 ──
	def _onReport(self, evt):
		# 選單關掉、焦點回到原本的視窗（Word、LibreOffice）再看文件；1.5 秒還在 NVDA 自己就照現在的
		def wait(tries=0):
			app = getattr(api.getFocusObject(), "appModule", None)
			if app and app.appName == "nvda" and tries < 15:
				wx.CallLater(100, wait, tries + 1)
				return
			self._startReport()

		wx.CallLater(300, wait)

	@script(description=_("Reports a problem with Nemeth Math (saves a report file on the desktop)"))
	def script_report(self, gesture):
		self._startReport()

	def _startReport(self):
		focus = api.getFocusObject()
		app = getattr(focus, "appModule", None)
		info = {"where": app.appName if app else "?"}
		try:
			if self._inWord():
				from NVDAObjects.UIA import UIA

				# NVDA 這時實際用哪條路讀 Word（設定值看不出來：舊版 Word 會自動改走物件模型）
				info["where"] += " (UI Automation)" if isinstance(focus, UIA) else " (Word object model)"
				info["doc"], info["docLabel"] = report.wordDocument(wordMath.getWordApp(focus))
			elif self._inLibreOffice():
				name = libreoffice.documentName(focus)
				info["lo"] = (focus.processID, name)
				info["docLabel"] = name
		except Exception:
			log.exception("nemethWord: report document")
		wx.CallAfter(report.run, info)

	@script(description=_(
		"Checks which math commands this copy of Word understands "
		"(opens a new document and closes it after a few seconds; the result goes into the report file)"))
	def script_selfTest(self, gesture):
		self._selfTest()

	def _selfTest(self):
		focus = self._inWord()
		if not focus:
			ui.message(_("Only works in a Word document: switch to Word first, then use the command again"))
			return
		try:
			app = wordMath.getWordApp(focus)
		except Exception:
			log.exception("nemethWord: Word")
			ui.message(_("Word not found"))
			return
		if not wordMath.hasLatexInput(app):
			ui.message(_("This version of Word cannot use LaTeX equations; Microsoft 365 or Word 2021 or later is needed"))
			return
		ui.message(_(
			"Checking the math commands Word supports. "
			"A new document opens and closes by itself; this takes a few seconds"))

		def go():
			try:
				summary = selftest.run(app)[1]
			except Exception:
				log.exception("nemethWord: selftest")
				summary = _("The check failed; the reason is in the NVDA log")
			speech.cancelSpeech()
			wx.CallLater(500, ui.message, summary)

		wx.CallLater(2000, go)

	def _toLatex(self, brl):
		# 聯立方程式、矩陣（好幾列）：每一列、每個元素各自用單行的轉換，再組成 cases／bmatrix
		if multiline.isSystem(brl):
			return multiline.toLatex(brl, self._lineToLatex)
		return self._lineToLatex(brl.strip(BLANK + "\n"))

	def _lineToLatex(self, brl):
		if self._translator is None:
			from .nemeth.translator import Nemeth2LaTeXTranslator
			self._translator = Nemeth2LaTeXTranslator()
		# 結尾補一個空方：關係符號（⠀⠨⠅ 等號）打在最後、後面沒空方時，
		# A8M 會把 ⠨⠅ 當成希臘字母 κ。補了空方 vi-tools 209 筆結果都不變。
		return self._translator.translate(brl + BLANK).strip()

	# ── 點字顯示器的點字鍵：輸入框有焦點時直接收點位，不經過點字輸入表 ──
	def getScript(self, gesture):
		# NVDA+Alt+M（NVDA 內建「與數學內容互動」）：NVDA 認不得 Word 原生數學式，會說「非數學」；
		# 在 Word 裡就先由我們接手，游標不在數學式上再交回 NVDA
		ids = getattr(gesture, "normalizedIdentifiers", ()) or ()
		if _MATH_GESTURE in ids and self._inWord():
			log.info("nemethWord: take over %s" % (list(ids),))
			return self._interactOrCore
		act = self._brailleAction(gesture)
		if act:
			return lambda g: act()
		return super().getScript(gesture)

	# 點字顯示器上的點 7、點 8（不按空白）：照鍵盤的按法送，走跟鍵盤一樣的流程
	_BRL_KEYS = {
		0x40: "backspace",  # 點 7：刪前一方
		0x80: "enter",  # 點 8：送出（NVDA 的點 8＝Enter）
		0xC0: "control+enter",  # 點 7＋8：換行（聯立方程式、矩陣的下一列）
	}

	def _brailleAction(self, gesture):
		"""輸入框有焦點時，點字顯示器按鍵要做的事（沒有就 None）。"""
		cell = self._cellFor(gesture)
		if cell:
			dlg = self._dlg
			return lambda: dlg.insertCell(cell)
		if not self._dlgFocused(gesture) or getattr(gesture, "space", False):
			return None
		key = self._BRL_KEYS.get(getattr(gesture, "dots", 0) or 0)
		if not key:
			return None

		def send():
			from keyboardHandler import KeyboardInputGesture

			KeyboardInputGesture.fromName(key).send()
		return send

	def _dlgFocused(self, gesture):
		dlg = self._dlg
		if not dlg or not isinstance(gesture, BrailleInputGesture):
			return False
		try:
			return bool(dlg.hasFocus())
		except RuntimeError:  # 視窗已經銷毀
			return False

	def _cellFor(self, gesture):
		"""輸入框有焦點、按的是單純的點字鍵（或空白鍵）時，傳回要放進去的點字；否則 None。"""
		dlg = self._dlg
		if not dlg or not isinstance(gesture, BrailleInputGesture):
			return None
		try:
			if not dlg.hasFocus():
				return None
		except RuntimeError:  # 視窗已經銷毀
			return None
		dots = getattr(gesture, "dots", 0) or 0
		space = getattr(gesture, "space", False)
		if not space and dots and not dots & 0xC0:
			return chr(0x2800 | dots)
		if space and not dots:
			return BLANK
		return None

	def _decideGesture(self, gesture=None, **kwargs):
		try:
			act = self._brailleAction(gesture)
			if not act:
				return True
			act()
		except Exception:
			log.exception("nemethWord: braille key")
			return True
		return False  # 已經收了，NVDA 不再找別的指令

	def event_typedCharacter(self, obj, nextHandler, ch=None):
		# 輸入框裡我們自己念點位，不要 NVDA 再念 f、d、s
		if self._dlg and self._dlg.hasFocus():
			return
		nextHandler()

	def _inWord(self):
		focus = api.getFocusObject()
		app = getattr(focus, "appModule", None)
		return focus if app and app.appName == "winword" else None

	def _inLibreOffice(self):
		focus = api.getFocusObject()
		return focus if libreoffice.inWriter(focus) else None

	def getScript(self, gesture):
		"""點字顯示器的空白＋點 3456、空白＋點 146：只在 Word／Writer 接管，其他時候回 None，照原本的功能。
		使用者在「輸入手勢」自己指定的不經過這裡（NVDA 先比對使用者的手勢表）。"""
		found = super().getScript(gesture)
		if found and isinstance(gesture, BrailleInputGesture):
			try:
				if not self._ownsBrailleShortcut(gesture):
					return None
			except Exception:
				log.exception("nemethWord: braille shortcut")
				return None
		return found

	def _ownsBrailleShortcut(self, gesture):
		# 點字輸入法助手用鍵盤模擬的點字（來源是 noBraille）：這兩組在那裡是 Delete、向下鍵
		if getattr(gesture, "source", None) == "noBraille":
			return False
		# 豪點的縮點模式：空白＋點是打字（聲調）
		p = _sixdPlugin()
		if p and not getattr(p, "_paused_by", None):
			suodian = getattr(sys.modules.get(type(p).__module__), "MODE_SUODIAN", None)
			if suodian is not None and getattr(p, "_mode", None) == suodian:
				return False
		return bool(self._inWord() or self._inLibreOffice())

	@script(
		description=_("Types a Nemeth equation in Word or LibreOffice Writer"),
		gestures=("kb:NVDA+alt+w", "bk:space+dot3+dot4+dot5+dot6"),
	)
	def script_inputNemeth(self, gesture):
		log.info("nemethWord: NVDA+Alt+W %s" % (list(getattr(gesture, "normalizedIdentifiers", ())),))
		# 輸入框已經開著（焦點可能在輸入框裡，不在 Word）：叫回前面就好
		if self._dlg:
			log.info("nemethWord: dialog already open")
			self._dlg._bringToFront(0)
			return
		focus = self._inWord()
		if not focus:
			lo = self._inLibreOffice()
			if lo:
				if getattr(self, "_loReading", False):
					return
				self._inputLibreOffice(lo)
				return
			ui.message(_("Only works in a Word or LibreOffice Writer document"))
			return
		try:
			app = wordMath.getWordApp(focus)
		except Exception:
			log.exception("nemethWord: Word")
			ui.message(_("Word not found"))
			return
		if not wordMath.hasLatexInput(app):
			ui.message(_("This version of Word cannot use LaTeX equations; Microsoft 365 or Word 2021 or later is needed"))
			return
		# .doc 舊格式、相容模式：Word 數學式一放進去就當成圖片（讀不回來，存檔後也不是數學式）
		if wordMath.isOldFormat(app.ActiveDocument):
			ui.message(_(
				"This is a Word 97-2003 document (or in compatibility mode) and cannot hold Word equations; "
				"save it as .docx first"))
			return
		# 游標在數學式上（含緊接在右邊）：修改這個數學式；要在數學式後面再插一個，先打空格
		edit = None
		try:
			om = wordMath.mathAtCaret(app)
			if om:
				edit = self._prepareEdit(app, om)
			else:
				# MathType 算式：讀出來改，改好換成 Word 數學式（2026-12-17 使用者定）
				mt = wordMath.mathTypeAtCaret(app)
				if mt:
					edit = self._prepareEditMathType(mt)
		except Exception:
			log.exception("nemethWord: prepare edit")
			ui.message(_("Cannot read the equation at the cursor"))
			return
		log.info("nemethWord: open dialog (doc %s, caret %s, edit %s)" % (
			app.ActiveDocument.Name, app.Selection.Start, edit and (edit["source"], edit["brl"])))
		if edit:
			if edit["source"] == "mathtype":
				title = _("Edit MathType equation (braille converted from MathType; it will be replaced by a Word equation)")
			else:
				title = _("Edit Nemeth equation")
			if edit["source"] == "mathcat":
				title += _(" (braille converted back from the Word equation; it may be written differently from what was typed)")
			if not edit["ok"]:
				title += _(" (some parts could not be understood; please check)")
			self._dlg = NemethDialog(gui.mainFrame, title=title, initial=edit["brl"],
				action=_("replace the original equation"), check=self._checkNemeth)
		else:
			self._dlg = NemethDialog(gui.mainFrame, check=self._checkNemeth)

		try:
			docName = app.ActiveDocument.FullName
		except Exception:
			docName = None
		dlg = self._dlg

		def done(res):
			if self._dlg is not dlg:  # NVDA 結束時 terminate 已經收過
				return
			self._dlg = None
			gui.mainFrame.postPopup()
			brl = dlg.result if res == wx.ID_OK else None
			dlg._sixd.resume()
			dlg.Destroy()
			log.info("nemethWord: dialog closed res=%s brl=%r" % (res, brl))
			if not brl:
				return
			if edit and brl == "\n".join(l.strip(BLANK) for l in edit["brl"].replace(" ", BLANK).split("\n")).strip("\n"):
				self._afterWordFocus(lambda: ui.message(_("Not changed")))
				return
			self._afterWordFocus(lambda: self._insertIfSameDoc(app, docName, brl, edit),
				onTimeout=lambda: ui.message(
				_("Word did not regain focus; the equation was not changed") if edit
				else _("Word did not regain focus; nothing was inserted")))

		dlg.onDone = done
		self._dlg.returnHwnd = ctypes.windll.user32.GetAncestor(focus.windowHandle, 2)  # GA_ROOT
		self._dlg._sixd.pause()
		gui.mainFrame.prePopup()
		self._dlg.Show()

	def _afterWordFocus(self, func, tries=0, onTimeout=None, back=None):
		# 等焦點回到 Word（back：LibreOffice）再做，不然焦點報讀會蓋掉我們念的；
		# 3 秒還沒回去：有 onTimeout 就改做它（不要插到不知道哪裡去）
		back = back or self._inWord
		if back():
			wx.CallLater(250, func)
		elif tries >= 30:
			log.info("nemethWord: document not back in focus")
			wx.CallLater(250, onTimeout or func)
		else:
			wx.CallLater(100, self._afterWordFocus, func, tries + 1, onTimeout, back)

	# ── LibreOffice Writer：插入、修改（平常讀數學式交給 libreofficeMath 附加元件）──
	def _inputLibreOffice(self, focus):
		pid = focus.processID
		docName = libreoffice.documentName(focus)
		try:
			obj = libreoffice.formulaAtCaret(focus)
		except Exception:
			log.exception("nemethWord: LibreOffice caret")
			obj = None
		if not obj:
			self._openLibreOffice(focus, pid, docName, None)
			return
		# 游標在物件上（或緊接在右邊）：先在背景讀出來，是數學式就修改
		self._loReading = True

		def got(out, err):
			self._loReading = False
			if isinstance(err, libreoffice.NotFormula):
				self._openLibreOffice(focus, pid, docName, None)
				return
			if err:
				ui.message(_("Cannot read the equation at the cursor: %s") % err)
				return
			try:
				edit = self._prepareEditLibreOffice(out)
			except Exception:
				log.exception("nemethWord: LibreOffice prepare edit")
				ui.message(_("Cannot read the equation at the cursor"))
				return
			self._openLibreOffice(focus, pid, docName, edit)

		libreoffice.request(pid, {"cmd": "read", "doc": docName, "obj": obj}, got)

	def _prepareEditLibreOffice(self, out):
		"""同 _prepareEdit：學生自己打的（存在文件的自訂屬性）優先，沒有就用 MathCAT 轉"""
		brl = out.get("brl")
		source = "stored"
		if brl:
			brl = brl.replace("\r\n", "\n").replace("\r", "\n")
		else:
			brl = wordMath.mathcatNemeth(out["mathml"]).replace(" ", BLANK).strip(BLANK)
			brl = multiline.fromMathcat(brl)
			source = "mathcat"
		try:
			self._toLatex(brl)
			ok = True
		except Exception as e:
			log.info("nemethWord: edit text not parseable %r: %s" % (brl, e))
			ok = False
		return {"name": out["name"], "brl": brl, "source": source, "ok": ok}

	def _openLibreOffice(self, focus, pid, docName, edit):
		if self._dlg:
			self._dlg._bringToFront(0)
			return
		log.info("nemethWord: open dialog (LibreOffice %r, pid %s, edit %s)" % (
			docName, pid, edit and (edit["name"], edit["source"], edit["brl"])))
		if edit:
			title = _("Edit Nemeth equation")
			if edit["source"] == "mathcat":
				title += _(" (braille converted back from the equation; it may be written differently from what was typed)")
			if not edit["ok"]:
				title += _(" (some parts could not be understood; please check)")
			self._dlg = NemethDialog(gui.mainFrame, title=title, initial=edit["brl"],
				action=_("replace the original equation"), check=self._checkNemeth)
		else:
			self._dlg = NemethDialog(gui.mainFrame, check=self._checkNemeth)
		dlg = self._dlg

		def done(res):
			if self._dlg is not dlg:  # NVDA 結束時 terminate 已經收過
				return
			self._dlg = None
			gui.mainFrame.postPopup()
			brl = dlg.result if res == wx.ID_OK else None
			dlg._sixd.resume()
			dlg.Destroy()
			log.info("nemethWord: dialog closed res=%s brl=%r" % (res, brl))
			if not brl:
				return
			if edit and brl == "\n".join(l.strip(BLANK) for l in edit["brl"].replace(" ", BLANK).split("\n")).strip("\n"):
				self._afterWordFocus(lambda: ui.message(_("Not changed")), back=self._inLibreOffice)
				return
			self._afterWordFocus(lambda: self._insertLibreOffice(pid, docName, brl, edit),
				onTimeout=lambda: ui.message(
					_("LibreOffice did not regain focus; the equation was not changed") if edit
					else _("LibreOffice did not regain focus; nothing was inserted")),
				back=self._inLibreOffice)

		dlg.onDone = done
		self._dlg.returnHwnd = ctypes.windll.user32.GetAncestor(focus.windowHandle, 2)  # GA_ROOT
		self._dlg._sixd.pause()
		gui.mainFrame.prePopup()
		self._dlg.Show()

	def _insertLibreOffice(self, pid, docName, brl, edit=None):
		latex = self._parseOrSay(brl, edit)
		if latex is None:
			return
		if libreoffice.documentName(api.getFocusObject()) != docName:
			ui.message(_notSameDoc(edit))
			return

		def finished(out, err):
			if isinstance(err, libreoffice.NotFormula):
				ui.message(_("The original equation was not found; it was not changed"))
				return
			if err:
				ui.message((_("The equation was not changed: %s") if edit else _("Nothing was inserted: %s")) % err)
				return
			log.info("nemethWord: LibreOffice %s %s -> %s -> %s (%s)" % ("edit" if edit else "insert", brl, latex, out["formula"], out["name"]))
			self._presentMathMl(out["mathml"], prefix=_done(edit))

		req = {"cmd": "insert", "doc": docName, "brl": brl}
		if edit:
			req.update(cmd="replace", obj={"name": edit["name"]})
		libreoffice.request(pid, req, finished, latex=latex)

	def _insertIfSameDoc(self, app, docName, brl, edit):
		# 學生在輸入框開著時切到另一份文件：不要插到那份去
		try:
			now = app.ActiveDocument.FullName
		except Exception:
			log.exception("nemethWord: active document")
			now = None
		if docName and now != docName:
			log.info("nemethWord: document changed %r -> %r" % (docName, now))
			ui.message(_notSameDoc(edit))
			return
		self._convertAndInsert(app, brl, edit)

	def _prepareEdit(self, app, om):
		"""取出數學式要填進輸入框的 Nemeth：學生自己打的（存在文件變數）優先，沒有就用 MathCAT 轉。"""
		mml = wordMath.ommlToMathMl(app, om)
		key = wordMath.mathKey(mml)
		brl = wordMath.getStoredNemeth(app.ActiveDocument, key)
		source = "stored"
		if brl:
			brl = brl.replace("\r\n", "\n").replace("\r", "\n")  # 多行的（Word 可能把換行存成 \r）
		else:
			brl = wordMath.mathcatNemeth(mml).replace(" ", BLANK).strip(BLANK)
			# 聯立方程式、矩陣 MathCAT 寫在一行（列之間是 ⣍）：改成一列一行、放大的括號
			brl = multiline.fromMathcat(brl)
			source = "mathcat"
		# 改之前先確認轉得回去：讀不懂的地方要提醒，不然學生只改一個字也插不回去
		try:
			self._toLatex(brl)
			ok = True
		except Exception as e:
			log.info("nemethWord: edit text not parseable %r: %s" % (brl, e))
			ok = False
		return {"om": om, "key": key, "brl": brl, "source": source, "ok": ok}

	def _prepareEditMathType(self, mt):
		"""MathType 算式：MathML（MathType 數學式朗讀附加元件）→ MathCAT 的 Nemeth"""
		mml = wordMath.mathTypeMathMl(mt)
		brl = wordMath.mathcatNemeth(mml).replace(" ", BLANK).strip(BLANK)
		brl = multiline.fromMathcat(brl)
		try:
			self._toLatex(brl)
			ok = True
		except Exception as e:
			log.info("nemethWord: MathType edit text not parseable %r: %s" % (brl, e))
			ok = False
		return {"om": mt, "key": None, "brl": brl, "source": "mathtype", "ok": ok}

	def _checkNemeth(self, brl):
		"""None（讀得懂）或 (說明, 第幾方或 None, 第幾列或 None)"""
		try:
			self._toLatex(brl)
			return None
		except multiline.SystemError_ as e:
			log.info("nemethWord: system parse failed %r: %s" % (brl, e))
			return (str(e) + (_("; the cursor is at the start of that row") if e.row else ""), None, e.row)
		except Exception as e:
			log.info("nemethWord: parse failed %r: %s" % (brl, e))
			col = getattr(e, "column", None)
			if isinstance(col, int) and 0 < col <= len(brl):
				# Translators: %d is the number of the braille cell, counted from the start.
				return (_("Cannot understand cell %d; the cursor is before that cell") % col, col, 1)
			return (_("Cannot understand this expression; a termination indicator may be missing. The cursor is at the end"), None, None)

	def _parseOrSay(self, brl, edit):
		"""Nemeth → LaTeX；看不懂時念出原因、回傳 None"""
		try:
			return self._toLatex(brl)
		except multiline.SystemError_ as e:
			log.info("nemethWord: system parse failed %r: %s" % (brl, e))
			ui.message((_("%s; the equation was not changed") if edit else _("%s; nothing was inserted")) % e)
		except Exception as e:
			log.info("nemethWord: parse failed %r: %s" % (brl, e))
			col = getattr(e, "column", None)
			if isinstance(col, int) and col > 0:
				ui.message((_("Cannot understand cell %d; the equation was not changed") if edit
					else _("Cannot understand cell %d; nothing was inserted")) % col)
			else:
				ui.message(
					_("Cannot understand this expression (a termination indicator may be missing); the equation was not changed")
					if edit else
					_("Cannot understand this expression (a termination indicator may be missing); nothing was inserted"))
		return None

	def _convertAndInsert(self, app, brl, edit=None):
		latex = self._parseOrSay(brl, edit)
		if latex is None:
			return
		try:
			om, built = wordMath.insertLatex(app, latex, replace=edit["om"] if edit else None)
		except Exception:
			log.exception("nemethWord: %s %r" % ("edit" if edit else "insert", latex))
			ui.message(_("Changing the equation in Word failed") if edit else _("Inserting into Word failed"))
			return
		from . import wordomml

		wordomml.clearCache()
		log.info("nemethWord: %s -> %s ; built %r at %s-%s" % (brl, latex, built, om.Range.Start, om.Range.End))
		if "\\" in built:
			# 留下的指令名稱說出來：整串都沒轉多半是輸入格式不對，只剩一個指令是這版 Word 不認得
			cmd = wordMath.leftoverCommand(built)
			# Translators: %s is a LaTeX command Word left as text, e.g. \overrightarrow.
			ui.message(_("Word did not turn it into an equation") + (_(" (%s left over)") % cmd if cmd else "")
				+ _("; make sure the input format of Word equations is LaTeX")
				+ (_("; press Ctrl+Z to get the original equation back") if edit else ""))
			return
		mml = self._present(app, om, prefix=_done(edit))
		if mml:
			try:
				doc = app.ActiveDocument
				if edit and edit["key"]:
					wordMath.dropNemeth(doc, edit["key"])
				wordMath.storeNemeth(doc, wordMath.mathKey(mml), brl)
			except Exception:
				log.exception("nemethWord: store nemeth")

	def _present(self, app, om, prefix=None):
		try:
			mml = wordMath.ommlToMathMl(app, om)
		except Exception:
			log.exception("nemethWord: omml->mathml")
			# Translators: %s is "Inserted" or "Changed".
			ui.message(_("%s, but it cannot be spoken") % prefix if prefix else _("It cannot be spoken"))
			return None
		return self._presentMathMl(mml, prefix)

	def _presentMathMl(self, mml, prefix=None):
		log.debug("nemethWord mathml: %s" % mml)
		seq = []
		if prefix:
			seq.append(prefix)
		if mathPres.speechProvider:
			try:
				# MathCAT 有些設定會把函數套用（U+2061）這類看不見的運算符號留在字串裡（12-18 另一台：
				# 「對數 3 為底 ⁡ x」），語音合成可能念出來：拿掉
				seq.extend(
					_INVISIBLE_RE.sub("", x) if isinstance(x, str) else x
					for x in mathPres.speechProvider.getSpeechForMathMl(mml))
			except Exception:
				log.exception("nemethWord: speech")
		speech.speak(seq)
		if mathPres.brailleProvider:
			try:
				braille.handler.message(mathPres.brailleProvider.getBrailleForMathMl(mml))
			except Exception:
				log.exception("nemethWord: braille")
		return mml

	def _interactOrCore(self, gesture):
		om = None
		try:
			app = wordMath.getWordApp(api.getFocusObject())
			om = wordMath.mathAtCaret(app)
		except Exception:
			log.exception("nemethWord: interact lookup")
		if not om:
			globalCommands.commands.script_interactWithMath(gesture)
			return
		try:
			mathPres.interactionProvider.interactWithMathMl(wordMath.ommlToMathMl(app, om))
		except Exception:
			log.exception("nemethWord: interact")
			ui.message(_("Cannot navigate this equation"))

	@script(
		description=_("Speaks the equation at the cursor; press twice to navigate it"),
		gestures=("kb:NVDA+alt+shift+w", "bk:space+dot1+dot4+dot6"),
	)
	def script_readMath(self, gesture):
		focus = self._inWord()
		if not focus:
			lo = self._inLibreOffice()
			if lo:
				self._readLibreOffice(lo)
				return
			ui.message(_("Only works in a Word or LibreOffice Writer document"))
			return
		try:
			app = wordMath.getWordApp(focus)
			om = wordMath.mathAtCaret(app)
		except Exception:
			log.exception("nemethWord: read")
			ui.message(_("Cannot read Word"))
			return
		if not om:
			self._readMathType(app)
			return
		if getLastScriptRepeatCount() >= 1 and mathPres.interactionProvider:
			try:
				mathPres.interactionProvider.interactWithMathMl(wordMath.ommlToMathMl(app, om))
			except Exception:
				log.exception("nemethWord: interact")
				ui.message(_("Cannot navigate this equation"))
			return
		self._present(app, om)

	def _readLibreOffice(self, focus):
		"""NVDA+Alt+Shift+W 在 LibreOffice Writer：念出游標所在（或緊接在左邊）的數學式，按兩下瀏覽"""
		interact = getLastScriptRepeatCount() >= 1
		if getattr(self, "_loReading", False):
			# 第一下還在背景讀（約 1 秒）就按了第二下：讀完直接進瀏覽
			if interact:
				self._loInteract = True
			return
		self._loInteract = interact
		try:
			obj = libreoffice.formulaAtCaret(focus)
		except Exception:
			log.exception("nemethWord: LibreOffice caret")
			obj = None
		if not obj:
			ui.message(_("The cursor is not on an equation"))
			return
		self._loReading = True

		def got(out, err):
			self._loReading = False
			if isinstance(err, libreoffice.NotFormula):
				ui.message(_("The cursor is not on an equation"))
				return
			if err:
				ui.message(_("Cannot read the equation at the cursor: %s") % err)
				return
			mml = out["mathml"]
			if self._loInteract and mathPres.interactionProvider:
				try:
					mathPres.interactionProvider.interactWithMathMl(mml)
				except Exception:
					log.exception("nemethWord: interact")
					ui.message(_("Cannot navigate this equation"))
				return
			self._presentMathMl(mml)

		libreoffice.request(focus.processID, {
			"cmd": "read", "doc": libreoffice.documentName(focus), "obj": obj}, got)

	def _readMathType(self, app):
		"""NVDA+Alt+Shift+W 在 MathType 算式上：念出來，按兩下瀏覽"""
		try:
			mt = wordMath.mathTypeAtCaret(app)
			mml = wordMath.mathTypeMathMl(mt) if mt else None
		except Exception:
			log.exception("nemethWord: read MathType")
			ui.message(_("Cannot read this MathType equation"))
			return
		if not mml:
			ui.message(_("The cursor is not on an equation"))
			return
		if getLastScriptRepeatCount() >= 1 and mathPres.interactionProvider:
			try:
				mathPres.interactionProvider.interactWithMathMl(mml)
			except Exception:
				log.exception("nemethWord: interact")
				ui.message(_("Cannot navigate this equation"))
			return
		self._presentMathMl(mml)
