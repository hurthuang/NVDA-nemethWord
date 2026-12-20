# Word 數學式：插入 LaTeX 轉成 OMML、取出 OMML 轉成 MathML
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
# See the file COPYING.txt for more details.
import hashlib
import os
import re
import sys
import unicodedata

import comtypes.client
from logHandler import log

try:
	import addonHandler

	addonHandler.initTranslation()
except ImportError:  # 不在 NVDA 裡（tools 的測試）
	def _(s):
		return s

	def pgettext(context, s):
		return s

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
	need = {c for c, rx in _SPECIAL.items() if rx.search(latex)}
	bad = {c for c in need if _support.get(c) is False}
	if not bad:
		om, built, start = _record(app, replace, lambda start: _build(app, latex))
		unknown = [c for c in need if c not in _support]
		if not unknown:
			return om, built
		left = leftoverCommands(built)
		for c in unknown:
			_support[c] = not any(t.startswith("\\" + c) for t in left)
			log.info("nemethWord: Word %s LaTeX \\%s %s" % (getattr(app, "Build", "?"), c, _support[c]))
		bad = {c for c in need if _support[c] is False}
		if not bad:
			return om, built
		# Word 不認得（Office 2024，2026-12-14 使用者回報）：撤掉重做
		app.ActiveDocument.Undo(1)
		replace = _replaceAgain(app.ActiveDocument, start, replace)
		app.Selection.SetRange(start, start)
	return _insertGeo(app, latex, replace, bad)


def _record(app, replace, build):
	"""一個復原步驟：（換掉 replace）在游標處用 build(start) 建數學式。回傳 (OMath, 文字, 起點)"""
	sel = app.Selection
	undo = app.UndoRecord
	# Translators: names of the undo step in Word.
	undo.StartCustomRecord(_("Edit equation") if replace is not None else _("Insert equation"))
	try:
		if replace is not None:
			r = replace.Range
			start = r.Start
			app.ActiveDocument.Range(start, r.End).Delete()
			sel.SetRange(start, start)
		start = sel.Range.Start
		om = build(start)
		_alignLeft(om)
		end = om.Range.End
		sel.SetRange(end, end)
		# 游標停在數學式尾端時還在數學區裡（接著打的字會變成數學式），
		# 往右一次離開數學區，位置不變（同在 Word 裡按一次右鍵）
		sel.MoveRight(1, 1)
		built = om.Range.Text or ""
	finally:
		undo.EndCustomRecord()
	return om, built, start


def _alignLeft(om):
	"""單獨一段的數學式（獨立數學式）Word 預設置中，改成靠左，跟後面接了文字（行內）時一樣
	（2026-12-17 使用者要求）。只改這一個；OMML 多 <m:jc m:val="left"/>，MathML 不變（存的 Nemeth 對得上）"""
	try:
		if om.Type == 0:  # wdOMathDisplay
			om.Justification = 3  # wdOMathJcLeft
	except Exception:
		log.exception("nemethWord: align math left")


def _build(app, latex, raw=False):
	"""在游標處放 LaTeX 文字，轉成數學式，回傳 OMath。
	先換成每個版本的 Word 都認得的寫法（plainLatex）；raw 是照原樣（檢查 Word 認得哪些指令用）"""
	left = pad = []
	if not raw:
		latex, left = plainLatex(latex)
		latex, pad = _padColumns(latex)
	rng = app.Selection.Range
	rng.Text = latex
	mathRange = rng.OMaths.Add(rng)
	om = mathRange.OMaths.Item(1)
	_buildUpAsLatex(app, om)
	if any(left) or any(pad):
		_fixMatrices(om, left, pad)
	return om


# ── Office 2024 的 LaTeX 不認得的指令（2026-12-14 使用者回報，整串留成文字）

# 符號、\dfrac：Microsoft 365 轉出來跟直接寫字元（\frac）一模一樣（12-14 比對 OMML），
# 一律先換掉，哪個版本都不用判斷
_PLAIN = {
	"dfrac": r"\frac", "square": "\u25a1", "dagger": "\u2020", "blacksquare": "\u25a0",
	"ngtr": "\u226f", "implies": "\u27f9",
	# 向量的 harpoon ⇀（⠫⠒⠒⠈⠕）放在 \overset 上面：12-15 比對 Microsoft 365 的 OMML 相同
	"rightharpoonup": "\u21c0", "rightharpoondown": "\u21c1",
	"leftharpoonup": "\u21bc", "leftharpoondown": "\u21bd",
}
_PLAIN_RE = re.compile(r"\\(%s)(?![A-Za-z])" % "|".join(_PLAIN))


# 聯立方程式、矩陣：Office 2024 的 BuildUp 遇到 cases、bmatrix、pmatrix、array 直接出錯（12-14 檢查選單），
# matrix 和 \left 括號可以。換成 \left 括號＋matrix，Microsoft 365 轉出來一模一樣（12-14 比對 OMML）；
# array{l}（一列一個式子、靠左）換成 matrix 後只差在欄置中，建好再用物件模型改成靠左（也一模一樣）
_ENVS = {
	"bmatrix": (r"\left[\begin{matrix}", r"\end{matrix}\right]"),
	"pmatrix": (r"\left(\begin{matrix}", r"\end{matrix}\right)"),
	"cases": (r"\left\{\begin{matrix}", r"\end{matrix}\right."),
}
_ENV_RE = re.compile(r"\\(begin|end)\{(bmatrix|pmatrix|cases|array|matrix)\}(\{l\})?")


def plainLatex(latex):
	"""換成每個版本的 Word 都認得的寫法。回傳 (LaTeX, 每個 matrix 要不要靠左)"""
	latex = _PLAIN_RE.sub(lambda m: _PLAIN[m.group(1)], latex)
	left = []
	keep = []  # 每一層 begin 是不是照原樣（其他對齊方式的 array 這個附加元件不會產生）

	def env(m):
		kind, name, spec = m.group(1), m.group(2), m.group(3)
		if kind == "begin":
			keep.append(name == "array" and spec is None)
			if keep[-1]:
				return m.group(0)
			left.append(name == "array")
		elif (keep.pop() if keep else False):
			return m.group(0)
		if name in _ENVS:
			return _ENVS[name][0 if kind == "begin" else 1]
		return "\\%s{matrix}" % kind

	return _ENV_RE.sub(env, latex), left


# Office 2024 把只有一欄的 matrix 的各列併成一格（12-15 實測：聯立方程式變成「x+y=6x−y=2」；
# 兩欄的 bmatrix 正常）。只有一欄的先在每列後面多放一欄暫代字元，建好再用物件模型刪掉那一欄，
# Microsoft 365 這樣做出來的 OMML 跟直接寫一模一樣（12-15 比對）
_PAD = "\ue002"
_MAT_RE = re.compile(r"\\(begin|end)\{matrix\}|\\\\|&")


def _padColumns(latex):
	"""每個 matrix 照開頭的順序：只有一欄的每列後面加「&暫代」。回傳 (LaTeX, 每個 matrix 有沒有加)"""
	pad = []
	stack = []  # 每一層：(在 pad 的位置, 這一層的列結尾位置, 有沒有 &)
	ends = []
	for m in _MAT_RE.finditer(latex):
		tok = m.group(0)
		if m.group(1) == "begin":
			pad.append(False)
			stack.append([len(pad) - 1, [], False])
		elif not stack:
			continue
		elif m.group(1) == "end":
			i, rows, amp = stack.pop()
			if not amp:
				pad[i] = True
				ends.extend(rows + [m.start()])
		elif tok == "&":
			stack[-1][2] = True
		else:
			stack[-1][1].append(m.start())
	for pos in sorted(ends, reverse=True):
		latex = latex[:pos] + "&" + _PAD + latex[pos:]
	return latex, pad


def _matrices(om):
	"""om 裡的矩陣（OMathMat），照前後順序。
	Word 的參數裡的 Functions 有時候回到外層（一格裡的 Functions 是整個矩陣），走過的範圍不再走"""
	out = []
	seen = set()

	def walk(o, depth):
		r = o.Range
		fs = o.Functions
		for i in range(1, fs.Count + 1):
			f = fs.Item(i)
			fr = f.Range
			key = (f.Type, fr.Start, fr.End)
			if key in seen:
				continue
			seen.add(key)
			if f.Type == 12:  # wdOMathFunctionMat
				out.append(f.Mat)
			args = f.Args
			for j in range(1, args.Count + 1):
				a = args.Item(j)
				ar = a.Range
				k = (ar.Start, ar.End)
				if depth < 8 and k not in seen and k not in ((fr.Start, fr.End), (r.Start, r.End)):
					seen.add(k)
					walk(a, depth + 1)

	walk(om, 0)
	return out


def _fixMatrices(om, left, pad):
	"""第 i 個矩陣：pad[i] 刪掉暫代的最後一欄，left[i] 每一欄靠左（array{l}）。
	left 只算換過的矩陣，pad 算全部的 matrix；兩個都照開頭的順序，跟 Word 的前後順序一樣"""
	try:
		mats = _matrices(om)
		if len(mats) != len(pad):
			log.info("nemethWord: %d matrices, expected %d" % (len(mats), len(pad)))
			return
		for mat, p in zip(mats, pad):
			if p and mat.Cols.Count == 2:
				mat.Cols.Item(2).Delete()
		if any(left):
			if len(mats) != len(left):
				log.info("nemethWord: %d matrices, expected %d to align" % (len(mats), len(left)))
				return
			for mat, l in zip(mats, left):
				if l:
					cols = mat.Cols
					for i in range(1, cols.Count + 1):
						cols.Item(i).Align = 1  # wdOMathHorizAlignLeft
	except Exception:
		log.exception("nemethWord: fix matrix")


# 直線、射線（向量）\overrightarrow、\overleftrightarrow，上下加字 \overset、\underset（弧、循環小數、
# 極限、箭頭上下的字…）：先試，不認得就改用每個版本都有的寫法當暫代讓 Word 建好，再把 XML 換成
# Microsoft 365 做出來的結構，兩個版本的數學式一模一樣，MathCAT 念法也一樣：
# - 箭頭：這個附加元件不會產生的重音（\check ̌、\breve ̆）→ 上方群組字元 →、↔
# - 上下加字：分數 \frac{記號 X}{Y} → 上方／下方極限（記號是私用區字元，建好後拿掉）。
#   beta5 用 {{記號 Y}^{X}}，Office 2024 建出來的上標不包住記號（12-14 實測），分數的分子分母每個版本都分得清楚
_GEO = (
	(re.compile(r"\\overrightarrow(?![A-Za-z])\s*"), r"\check", "\u030c", "\u2192", "overrightarrow"),
	(re.compile(r"\\overleftrightarrow(?![A-Za-z])\s*"), r"\breve", "\u0306", "\u2194", "overleftrightarrow"),
)
_SPECIAL = {c: re.compile(r"\\%s(?![A-Za-z])" % c) for c in ("overrightarrow", "overleftrightarrow", "overset", "underset")}
_MARKS = {"overset": "\ue000", "underset": "\ue001"}
_UNBUILT_RE = re.compile(r"\\[A-Za-z]+")


def leftoverCommands(built):
	"""Word 沒轉成數學式時留下的 LaTeX 指令（例：\\overrightarrowa，後面可能黏著字母）。
	Word 把留下的字母排成數學斜體（𝑜𝑣𝑒𝑟…），先用 NFKC 換回一般字母再找。"""
	return _UNBUILT_RE.findall(unicodedata.normalize("NFKC", built or ""))


def leftoverCommand(built):
	"""留下的第一個指令，沒有就回 None"""
	left = leftoverCommands(built)
	return left[0] if left else None


# 這個 Word 認不認得 _SPECIAL 的指令：沒有記錄是還不知道（第一次用到的時候試），True 認得，False 不認得。
# 同一次 NVDA 執行期間記住
_support = {}


def _braced(s, i):
	"""s[i:] 開頭（可以先有空白）的 {…}：回傳 (內容, 結束位置)；不是大括號或沒配對回 None"""
	while i < len(s) and s[i] == " ":
		i += 1
	if i >= len(s) or s[i] != "{":
		return None
	depth = 0
	j = i
	while j < len(s):
		ch = s[j]
		if ch == "\\":
			j += 2
			continue
		if ch == "{":
			depth += 1
		elif ch == "}":
			depth -= 1
			if depth == 0:
				return s[i + 1:j], j + 1
		j += 1
	return None


_SETS_RE = re.compile(r"\\(overset|underset)(?![A-Za-z])")


def _scriptSets(latex, cmds):
	"""\\overset{X}{Y} → \\frac{記號 X}{Y}（\\underset 用另一個記號；只換 cmds 裡的，可以巢狀）"""
	out = []
	i = 0
	while True:
		m = _SETS_RE.search(latex, i)
		if not m:
			out.append(latex[i:])
			return "".join(out)
		a = m.group(1) in cmds and _braced(latex, m.end())
		b = a and _braced(latex, a[1])
		if not b:
			out.append(latex[i:m.end()])
			i = m.end()
			continue
		out.append(latex[i:m.start()])
		out.append("\\frac{%s%s}{%s}" % (_MARKS[m.group(1)], _scriptSets(a[0], cmds), _scriptSets(b[0], cmds)))
		i = b[1]


def _mathXml(xml):
	"""記 log 用：WordOpenXML 裡的數學式（沒有就整個 body），拿掉字型等屬性"""
	m = _OMML_RE.search(xml)
	s = m.group(0) if m else _bodyOf(xml)
	return re.sub(r"<w:rPr>.*?</w:rPr>|<m:ctrlPr>.*?</m:ctrlPr>", "", s, flags=re.S)


def _insertGeo(app, latex, replace, bad):
	"""Office 2024：用暫代寫法建好、取出 XML 換成正確的結構，撤掉；
	在暫存文件裡用 InsertXML 做出數學式，再複製進文件。
	InsertXML 會結束正在記錄的復原步驟（不管用在哪份文件），所以都在復原步驟外面做，
	文件的復原清單只留最後放進去的那一步，Ctrl+Z 一次就拿掉（換掉的數學式也回來）。
	換不成功：撤掉暫代的，照原本的 LaTeX 建（Word 留下指令，會提醒），不在文件裡留半成品"""
	orig = latex
	for rx, ph, _, _, c in _GEO:
		if c in bad:
			latex = rx.sub(lambda m: ph, latex)
	latex = _scriptSets(latex, bad)
	doc = app.ActiveDocument
	om, built, start = _record(app, replace, lambda start: _build(app, latex))
	xml = om.Range.WordOpenXML
	try:
		fixed = scriptXml(geoXml(xml))
	except Exception:
		log.info("nemethWord: placeholder %r -> %s" % (latex, _mathXml(xml)[:4000]), exc_info=True)
		fixed = None
	doc.Undo(1)
	replace = _replaceAgain(doc, start, replace)
	app.Selection.SetRange(start, start)
	if fixed is None:
		om, built, start = _record(app, replace, lambda start: _build(app, orig))
		return om, built
	tmp = doc.Application.Documents.Add("", False, 0, False)  # Template, NewTemplate, DocumentType, Visible
	try:
		tmp.Content.InsertXML(fixed)
		src = tmp.OMaths.Item(1).Range.FormattedText

		def put(start):
			doc.Range(start, start).FormattedText = src
			return _mathAt(doc, start)

		om, built, start = _record(app, replace, put)
		global _lastGeo
		m = _OMML_RE.search(fixed)
		_lastGeo = ((doc.FullName, om.Range.Start, om.Range.End), m.group(0)) if m else None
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


def _replaceAgain(doc, start, replace):
	"""撤掉重做之後，要換掉的東西（數學式或 MathType 物件）回到 start，重新找一次"""
	if replace is None:
		return None
	if isinstance(replace, MathTypeObject):
		shape = _mathTypeAt(doc, start)
		if shape is None:
			raise ValueError("original MathType equation not found")
		return MathTypeObject(shape)
	return _mathAt(doc, start)


# ── MathType 算式（OLE 物件）：讀成 MathML（mathtype/），改好換成 Word 數學式 ──
# MathType 物件在文件裡是一個 EMBED 欄位（InlineShape.Range 包含整個欄位，約 26 個字元位置），
# 游標只會停在欄位前面或後面（2026-12-17 實測 .doc、.docx）

class MathTypeObject:
	"""包一個 MathType 的 InlineShape，跟 OMath 一樣有 Range（_record 換掉時用）"""

	def __init__(self, shape):
		self.shape = shape

	@property
	def Range(self):
		return self.shape.Range


def _isMathType(shape):
	try:
		return str(shape.OLEFormat.ProgID).startswith(("Equation.DSMT", "Equation.3"))
	except Exception:
		return False


def _mathTypeAt(doc, pos, after=False):
	"""pos 所在的 MathType（或方程式 3.0）物件；after：也算緊接在左邊的（游標在物件右邊）"""
	shapes = doc.Range(pos, pos).Paragraphs.Item(1).Range.InlineShapes
	left = None
	for i in range(1, shapes.Count + 1):
		s = shapes.Item(i)
		r = s.Range
		if r.Start > pos:
			break
		if r.Start <= pos < r.End and _isMathType(s):
			return s
		if after and r.End == pos and _isMathType(s):
			left = s
	return left


def mathTypeAtCaret(app):
	"""游標所在（或緊接在右邊）的 MathType 物件，沒有就 None"""
	sel = app.Selection
	if sel.InlineShapes.Count:
		s = sel.InlineShapes.Item(1)
		return MathTypeObject(s) if _isMathType(s) else None
	s = _mathTypeAt(app.ActiveDocument, sel.Start, after=True)
	return MathTypeObject(s) if s is not None else None


def mathTypeMathMl(obj):
	"""MathType 物件的 MathML（mathtype/ 的轉換器；設定裡關掉「讀 MathType 算式」也能改）"""
	try:
		from .mathtype import getMathMl
	except ImportError:  # 離線測試直接載入 wordMath.py：用測試換上的 mathType 模組
		getMathMl = sys.modules["mathType"].getMathMl
	mml = getMathMl(obj.shape.OLEFormat)
	if not mml:
		raise ValueError("cannot read the MathType equation")
	return mml


def isOldFormat(doc):
	"""Word 97-2003（.doc）或相容模式：Word 數學式一放進去，WordOpenXML 裡就是圖片（equationxml 屬性），
	讀不回 OMML，存檔再開也不是數學式（2026-12-17 實測 .doc）"""
	try:
		return doc.CompatibilityMode < 12  # wdWord2007
	except Exception:
		return False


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
	"""把暫代的重音（m:acc）換成上方群組字元"""
	marks = {ch: new for _, _, ch, new, _ in _GEO}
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
		out = ("<m:groupChr><m:groupChrPr><m:chr m:val=\"%s\"/><m:pos m:val=\"top\"/>"
			"<m:vertJc m:val=\"bot\"/>%s</m:groupChrPr>%s</m:groupChr>" % (new, ctrl, body))
		xml = xml[:s] + out + xml[e:]


# 暫代的分數 → 上方／下方極限
_LIMS = {"": "m:limUpp", "": "m:limLow"}


def _dropMark(part, mark):
	"""拿掉 part 裡的第一個記號；記號自己一個 run（後面接的是結構，例：∑）就整個 run 拿掉"""
	k = part.index(mark)
	rs = part.rfind("<m:r>", 0, k)
	rend = part.find("</m:r>", k)
	if rs < 0 or rend < 0:
		return part.replace(mark, "", 1)
	rend += len("</m:r>")
	run = part[rs:rend].replace(mark, "", 1)
	if re.search(r"<m:t(?:\s[^>]*)?></m:t>|<m:t(?:\s[^>]*)?/>", run):
		run = ""
	return part[:rs] + run + part[rend:]


def _inner(xml, s, tag):
	"""xml[s] 是 <tag>：回傳 (裡面的內容, 結束位置)"""
	e = _closing(xml, s, tag)
	return xml[s + len("<%s>" % tag):e - len("</%s>" % tag)], e


def scriptXml(xml):
	"""把分子開頭有記號的分數（\\frac{記號 X}{Y}）換成上方／下方極限（Y 是本體，X 在上／下），拿掉記號"""
	while True:
		found = [(xml.find(k), k) for k in _LIMS if xml.find(k) >= 0]
		if not found:
			return xml
		i, mark = min(found)
		new = _LIMS[mark]
		# 記號在分子的第一個字，前面最近的 <m:f> 開頭就是包住它的那個分數
		s = xml.rfind("<m:f>", 0, i)
		if s < 0:
			raise ValueError("mark outside fraction")
		end = _closing(xml, s, "m:f")
		p = s + len("<m:f>")
		ctrl = ""
		if xml.startswith("<m:fPr>", p):
			fpr, q = _inner(xml, p, "m:fPr")
			c = re.search(r"<m:ctrlPr>.*?</m:ctrlPr>", fpr, re.S)
			ctrl = c.group(0) if c else ""
			p = q
		if not xml.startswith("<m:num>", p):
			raise ValueError("no numerator")
		num, q = _inner(xml, p, "m:num")
		if not (p < i < q):
			raise ValueError("mark not in numerator")
		if not xml.startswith("<m:den>", q):
			raise ValueError("no denominator")
		den, q = _inner(xml, q, "m:den")
		if q != end - len("</m:f>"):
			raise ValueError("unexpected fraction")
		num = _dropMark(num, mark)
		xml = xml[:s] + "<%s><%sPr>%s</%sPr><m:e>%s</m:e><m:lim>%s</m:lim></%s>" % (
			new, new, ctrl, new, den, num, new) + xml[end:]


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


_OMML_RE = re.compile(r"<m:oMathPara\b.*?</m:oMathPara>|<m:oMath\b.*?</m:oMath>", re.S)


def _bodyOf(xml):
	"""WordOpenXML 裡 document.xml 的 <w:body>，記 log 用"""
	m = re.search(r"<w:body>.*?</w:body>", xml, re.S)
	return m.group(0) if m else xml[-2000:]


def _ommlOf(om):
	"""這個數學式的 OMML（<m:oMath>／<m:oMathPara>）。
	Office 2024 從暫存文件複製進來的數學式，om.Range.WordOpenXML 有時找不到數學式
	（12-14 實測），改從整段的 XML 照順序找；再不行，剛插入的用我們自己做的那份"""
	r = om.Range
	xml = r.WordOpenXML
	m = _OMML_RE.search(xml)
	if m:
		return m.group(0)
	start, end = r.Start, r.End
	log.info("nemethWord: no OMML in range %s-%s (%d chars, %d m:oMath): %s"
		% (start, end, len(xml), xml.count("<m:oMath"), _bodyOf(xml)[:3000]))
	try:
		para = r.Paragraphs.Item(1).Range
		maths = para.OMaths
		found = _OMML_RE.findall(para.WordOpenXML)
		if len(found) == maths.Count:
			for i in range(1, maths.Count + 1):
				if maths.Item(i).Range.Start == start:
					log.info("nemethWord: OMML from paragraph (%d of %d)" % (i, maths.Count))
					# 只取一個數學式時 Word 一定包 oMathPara；包起來，MathML（文件變數的雜湊）才一樣
					f = found[i - 1]
					return f if f.startswith("<m:oMathPara") else "<m:oMathPara>" + f + "</m:oMathPara>"
		log.info("nemethWord: paragraph has %d OMaths, %d OMML" % (maths.Count, len(found)))
	except Exception:
		log.exception("nemethWord: OMML from paragraph")
	last = _lastGeo
	if last and last[0] == (r.Document.FullName, start, end):
		log.info("nemethWord: OMML from inserted XML")
		return last[1]
	raise ValueError("equation content not found")


# 最近一次用 _insertGeo 放進去的數學式：((文件, 開始, 結束), OMML)
_lastGeo = None


def ommlToMathMl(app, om):
	frag = re.sub(r"^<m:(oMathPara|oMath)\b", lambda mm: "<m:%s %s" % (mm.group(1), OMML_NS), _ommlOf(om), count=1)
	src = comtypes.client.CreateObject("MSXML2.DOMDocument.6.0", dynamic=True)
	setattr(src, "async", False)
	if not src.loadXML(frag):
		raise ValueError("equation content cannot be parsed")
	xsl = comtypes.client.CreateObject("MSXML2.DOMDocument.6.0", dynamic=True)
	setattr(xsl, "async", False)
	xsl.setProperty("AllowXsltScript", True)
	path = os.path.join(app.Path, "OMML2MML.XSL")
	if not xsl.load(path):
		raise ValueError("not found: " + path)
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
