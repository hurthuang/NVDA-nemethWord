# Word 數學式：插入 LaTeX 轉成 OMML、取出 OMML 轉成 MathML
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
# See the file COPYING.txt for more details.
import hashlib
import os
import re
import unicodedata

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
	global _geoLatex
	geo = _hasGeo(latex)
	if not (geo and _geoLatex is False):
		om, built, start = _record(app, replace, lambda start: _build(app, latex))
		if not geo or _geoLatex is True:
			return om, built
		ok = not leftoverCommand(built)
		log.info("nemethWord: Word %s geometry LaTeX %s" % (getattr(app, "Build", "?"), ok))
		_geoLatex = ok
		if ok:
			return om, built
		# Word 不認得直線、射線、弧的指令（Office 2024，2026-12-14 使用者回報）：撤掉重做
		app.ActiveDocument.Undo(1)
		if replace is not None:
			replace = _mathAt(app.ActiveDocument, start)
		app.Selection.SetRange(start, start)
	return _insertGeo(app, latex, replace)


def _record(app, replace, build):
	"""一個復原步驟：（換掉 replace）在游標處用 build(start) 建數學式。回傳 (OMath, 文字, 起點)"""
	sel = app.Selection
	undo = app.UndoRecord
	undo.StartCustomRecord("修改數學式" if replace is not None else "插入數學式")
	try:
		if replace is not None:
			r = replace.Range
			start = r.Start
			app.ActiveDocument.Range(start, r.End).Delete()
			sel.SetRange(start, start)
		start = sel.Range.Start
		om = build(start)
		end = om.Range.End
		sel.SetRange(end, end)
		# 游標停在數學式尾端時還在數學區裡（接著打的字會變成數學式），
		# 往右一次離開數學區，位置不變（同在 Word 裡按一次右鍵）
		sel.MoveRight(1, 1)
		built = om.Range.Text or ""
	finally:
		undo.EndCustomRecord()
	return om, built, start


def _build(app, latex):
	"""在游標處放 LaTeX 文字，轉成數學式，回傳 OMath。"""
	rng = app.Selection.Range
	rng.Text = latex
	mathRange = rng.OMaths.Add(rng)
	om = mathRange.OMaths.Item(1)
	_buildUpAsLatex(app, om)
	return om


# ── 直線、射線（向量）、弧：Office 2024 的 LaTeX 不認得 \overrightarrow、\overleftrightarrow、
# \overset{\frown}，整串留成文字（2026-12-14 使用者回報）。
# 改用每個版本都有的重音指令當暫代記號讓 Word 建好，再把 XML 換成 Microsoft 365 做出來的結構
# （上方群組字元 →、↔；上方極限 ⌢），兩個版本的數學式一模一樣，MathCAT 念法也一樣。
# 暫代記號是這個附加元件不會產生的重音（\check ̌、\breve ̆、\acute ́）。
_GEO = (
	(re.compile(r"\\overrightarrow(?![A-Za-z])\s*"), r"\check", "\u030c", "\u2192"),
	(re.compile(r"\\overleftrightarrow(?![A-Za-z])\s*"), r"\breve", "\u0306", "\u2194"),
	(re.compile(r"\\overset\s*\{\s*\\frown\s*\}\s*"), r"\acute", "\u0301", "\u2322"),
)
_UNBUILT_RE = re.compile(r"\\[A-Za-z]+")


def leftoverCommand(built):
	"""Word 沒轉成數學式時留下的 LaTeX 指令（例：\\overrightarrow），沒有就回 None。
	Word 把留下的字母排成數學斜體（𝑜𝑣𝑒𝑟…），先用 NFKC 換回一般字母再找。"""
	m = _UNBUILT_RE.search(unicodedata.normalize("NFKC", built or ""))
	return m.group(0) if m else None
# 這個 Word 認不認得這幾個指令：None 還不知道（第一次用到的時候試），True 認得，False 不認得。
# 同一次 NVDA 執行期間記住
_geoLatex = None


def _hasGeo(latex):
	return any(rx.search(latex) for rx, _, _, _ in _GEO)


def _insertGeo(app, latex, replace):
	"""Office 2024：用暫代記號建好、取出 XML 換成正確的結構，撤掉；
	在暫存文件裡用 InsertXML 做出數學式，再複製進文件。
	InsertXML 會結束正在記錄的復原步驟（不管用在哪份文件），所以都在復原步驟外面做，
	文件的復原清單只留最後放進去的那一步，Ctrl+Z 一次就拿掉（換掉的數學式也回來）"""
	for rx, ph, _, _ in _GEO:
		latex = rx.sub(lambda m: ph, latex)
	om, built, start = _record(app, replace, lambda start: _build(app, latex))
	fixed = geoXml(om.Range.WordOpenXML)
	doc = app.ActiveDocument
	doc.Undo(1)
	if replace is not None:
		replace = _mathAt(doc, start)
	app.Selection.SetRange(start, start)
	tmp = doc.Application.Documents.Add("", False, 0, False)  # Template, NewTemplate, DocumentType, Visible
	try:
		tmp.Content.InsertXML(fixed)
		src = tmp.OMaths.Item(1).Range.FormattedText

		def put(start):
			doc.Range(start, start).FormattedText = src
			return _mathAt(doc, start)

		om, built, start = _record(app, replace, put)
	finally:
		try:
			tmp.Close(0)
		except Exception:
			log.exception("nemethWord: close temp document")
	return om, built


def _mathAt(doc, start):
	"""從 start 開始的數學式（Range(start, start+1).OMaths 換過內容後只拿到一小段）"""
	maths = doc.Range(start, start).Paragraphs.Item(1).Range.OMaths
	for i in range(1, maths.Count + 1):
		om = maths.Item(i)
		if om.Range.Start <= start < om.Range.End:
			return om
	return doc.Range(start, start + 1).OMaths.Item(1)


def _closing(xml, pos, tag):
	"""xml[pos] 是 <tag> 的開頭，回傳對應的 </tag> 結尾位置（同名標籤可以巢狀）"""
	rx = re.compile(r"<(/?)%s(?=[\s>/])[^>]*?(/?)>" % re.escape(tag))
	depth = 0
	for m in rx.finditer(xml, pos):
		if m.group(2):
			continue
		depth += -1 if m.group(1) else 1
		if depth == 0:
			return m.end()
	raise ValueError("unbalanced " + tag)


def geoXml(xml):
	"""把暫代的重音（m:acc）換成群組字元或上方極限"""
	marks = {ch: new for _, _, ch, new in _GEO}
	while True:
		for m in re.finditer(r"<m:acc>", xml):
			pr = re.match(r"<m:acc><m:accPr><m:chr m:val=\"(.)\"/>(.*?)</m:accPr>", xml[m.start():], re.S)
			if pr and pr.group(1) in marks:
				break
		else:
			return xml
		s = m.start()
		e = _closing(xml, s, "m:acc")
		new = marks[pr.group(1)]
		ctrl = pr.group(2)  # <m:ctrlPr>…</m:ctrlPr>
		body = xml[s + pr.end():e - len("</m:acc>")]  # <m:e>…</m:e>
		if new == "\u2322":
			rpr = re.search(r"<w:rPr>.*?</w:rPr>", ctrl, re.S)
			out = ("<m:limUpp><m:limUppPr>%s</m:limUppPr>%s<m:lim><m:r>%s<m:t>%s</m:t></m:r></m:lim></m:limUpp>"
				% (ctrl, body, rpr.group(0) if rpr else "", new))
		else:
			out = ("<m:groupChr><m:groupChrPr><m:chr m:val=\"%s\"/><m:pos m:val=\"top\"/>"
				"<m:vertJc m:val=\"bot\"/>%s</m:groupChrPr>%s</m:groupChr>" % (new, ctrl, body))
		xml = xml[:s] + out + xml[e:]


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
