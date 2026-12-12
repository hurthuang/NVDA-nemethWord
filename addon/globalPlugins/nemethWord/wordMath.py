# Word 數學式：插入 LaTeX 轉成 OMML、取出 OMML 轉成 MathML
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
# See the file COPYING.txt for more details.
import hashlib
import os
import re

import comtypes.client
from logHandler import log

OMML_NS = (
	'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
)


def getWordApp(focus):
	"""從 NVDA 的焦點物件取 Word.Application；拿不到就找執行中的 Word。"""
	try:
		app = focus.WinwordApplicationObject
		if app:
			return app
	except Exception:
		pass
	log.info("nemethWord: focus has no Word object (%s, %s)" % (
		type(focus).__name__, getattr(focus, "windowClassName", "?")))
	# 輸入法正在組字時焦點不在文件區上（2026-12-12 log），Word 也常沒登記在 ROT：
	# 從焦點所在的 Word 視窗找文件區（_WwG），用它的原生物件模型拿 Application
	try:
		app = _appFromDocWindow(getattr(focus, "windowHandle", 0))
		if app:
			return app
	except Exception:
		log.info("nemethWord: Word from document window failed", exc_info=True)
	return comtypes.client.GetActiveObject("Word.Application", dynamic=True)


def _findDocWindow(hwnd):
	import ctypes
	from ctypes import wintypes
	user32 = ctypes.windll.user32
	root = user32.GetAncestor(hwnd, 2) if hwnd else 0  # GA_ROOT
	if not root:
		root = user32.GetForegroundWindow()
	found = []
	buf = ctypes.create_unicode_buffer(64)

	@ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
	def cb(h, _):
		user32.GetClassNameW(h, buf, 64)
		if buf.value == "_WwG":
			found.append(h)
			return False
		return True

	user32.EnumChildWindows(root, cb, 0)
	return found[0] if found else None


def _appFromDocWindow(hwnd):
	import comtypes.automation
	import comtypes.client.dynamic
	import oleacc
	doc = _findDocWindow(hwnd)
	if not doc:
		return None
	disp = oleacc.AccessibleObjectFromWindow(doc, -16, interface=comtypes.automation.IDispatch)  # OBJID_NATIVEOM
	return comtypes.client.dynamic.Dispatch(disp).Application


def insertLatex(app, latex, replace=None):
	"""在游標處插入 LaTeX，交給 Word 轉成數學式；replace 是要換掉的數學式（OMath）。
	整個動作是一個復原步驟。回傳 (OMath 物件, 轉好後的文字)。"""
	sel = app.Selection
	undo = app.UndoRecord
	undo.StartCustomRecord("修改數學式" if replace is not None else "插入數學式")
	try:
		if replace is not None:
			r = replace.Range
			start = r.Start
			app.ActiveDocument.Range(start, r.End).Delete()
			sel.SetRange(start, start)
		rng = sel.Range
		rng.Text = latex
		mathRange = rng.OMaths.Add(rng)
		om = mathRange.OMaths.Item(1)
		_buildUpAsLatex(app, om)
		end = om.Range.End
		sel.SetRange(end, end)
		# 游標停在數學式尾端時還在數學區裡（接著打的字會變成數學式），
		# 往右一次離開數學區，位置不變（同在 Word 裡按一次右鍵）
		sel.MoveRight(1, 1)
		built = om.Range.Text or ""
	finally:
		undo.EndCustomRecord()
	return om, built


# Word 方程式的輸入格式（LaTeX／UnicodeMath）沒有 COM 屬性，只能用功能區按鈕切換；
# 按鈕要游標在數學區裡才能用
_LATEX_BTN = "EquationLaTexFormat"
_UNICODE_BTN = "EquationUnicodeFormat"


def hasLatexInput(app):
	"""這個 Word 的方程式能不能用 LaTeX 輸入（Microsoft 365、Word 2021 以後才有）。
	舊版 Word 沒有這個按鈕，GetLabelMso 會出錯；這個查法不用游標在數學區裡。
	只有出錯才算沒有：回傳空字串不擋（寧可讓新版 Word 能用）。"""
	try:
		app.CommandBars.GetLabelMso(_LATEX_BTN)
		return True
	except Exception:
		log.info("nemethWord: no %s (Word %s)" % (_LATEX_BTN, getattr(app, "Version", "?")), exc_info=True)
		return False


def _buildUpAsLatex(app, om):
	"""照 LaTeX 轉成數學式；使用者設成 UnicodeMath 時暫時切成 LaTeX，轉完切回去。"""
	bars = app.CommandBars
	switched = False
	try:
		r = om.Range
		app.Selection.SetRange(r.Start + 1, r.Start + 1)
		if not bars.GetPressedMso(_LATEX_BTN):
			bars.ExecuteMso(_LATEX_BTN)
			switched = True
	except Exception:
		pass
	try:
		om.BuildUp()
	finally:
		if switched:
			try:
				r = om.Range
				app.Selection.SetRange(r.Start + 1, r.Start + 1)
				bars.ExecuteMso(_UNICODE_BTN)
			except Exception:
				pass


def mathAtCaret(app):
	sel = app.Selection
	if sel.OMaths.Count:
		return sel.OMaths.Item(1)
	return None


def _fixMathMl(mml):
	mml = re.sub(r"^<\?xml[^>]*\?>", "", mml).strip()
	# OMML2MML.XSL 把沒有分數線（二項式係數）寫成 0pt，MathCAT 只認 0
	mml = mml.replace('linethickness="0pt"', 'linethickness="0"')
	return mml


def ommlToMathMl(app, om):
	xml = om.Range.WordOpenXML
	m = re.search(r"<m:oMathPara\b.*?</m:oMathPara>|<m:oMath\b.*?</m:oMath>", xml, re.S)
	if not m:
		raise ValueError("找不到數學式內容")
	frag = re.sub(r"^<m:(oMathPara|oMath)\b", lambda mm: "<m:%s %s" % (mm.group(1), OMML_NS), m.group(0), count=1)
	src = comtypes.client.CreateObject("MSXML2.DOMDocument.6.0", dynamic=True)
	setattr(src, "async", False)
	if not src.loadXML(frag):
		raise ValueError("數學式內容讀不懂")
	xsl = comtypes.client.CreateObject("MSXML2.DOMDocument.6.0", dynamic=True)
	setattr(xsl, "async", False)
	xsl.setProperty("AllowXsltScript", True)
	path = os.path.join(app.Path, "OMML2MML.XSL")
	if not xsl.load(path):
		raise ValueError("找不到 " + path)
	return _fixMathMl(src.transformNode(xsl))


# ── 學生打的 Nemeth 存在文件變數裡，修改時拿回原本打的 ──
# 變數名稱用數學式 MathML 的雜湊：數學式被別人在 Word 裡改過，雜湊就對不上，改用 MathCAT 轉
VAR_PREFIX = "nemethWord_"


def mathKey(mml):
	return VAR_PREFIX + hashlib.sha1(mml.encode("utf-8")).hexdigest()[:20]


def getStoredNemeth(doc, key):
	try:
		return doc.Variables.Item(key).Value
	except Exception:
		return None


def storeNemeth(doc, key, brl):
	try:
		doc.Variables.Item(key).Value = brl
	except Exception:
		doc.Variables.Add(key, brl)


def dropNemeth(doc, key):
	try:
		doc.Variables.Item(key).Delete()
	except Exception:
		pass


def mathcatNemeth(mml):
	"""用 NVDA 內建的 MathCAT 把 MathML 轉成 Nemeth（不動使用者的點字設定）。"""
	import libmathcat_py as mc
	old = mc.GetPreference("BrailleCode")
	try:
		mc.SetPreference("BrailleCode", "Nemeth")
		mc.SetMathML(mml)
		return mc.GetBraille("")
	finally:
		mc.SetPreference("BrailleCode", old)
