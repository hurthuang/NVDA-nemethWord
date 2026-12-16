# nemethWord：LibreOffice Writer 插入數學式的輔助程序
#
# 用 LibreOffice 內附的 Python 執行，sys.path 加上 NVDA 的 library.zip 借用 comtypes（兩邊都是 Python 3.13）。
# NVDA 本身連不上 LibreOffice 的 COM（NVDA 有 UIAccess 權限，Windows 不讓它接到使用者開的 LibreOffice，
# 2026-12-15 libreofficeMath 實測「伺服器執行失敗」），改由這個一般權限的子程序做。
#
# 用法：python.exe -I lo_helper.py <NVDA 的 library.zip>
# stdin（JSON），doc 是 NVDA 看到的文件名稱（例：「試驗 - LibreOffice 文件」）：
#   {"cmd": "insert", "doc": …, "mathml": "<math>…</math>", "brl": 學生打的 Nemeth}  插在游標處
#   {"cmd": "read", "doc": …, "obj": {"name": 無障礙名稱, "desc": 無障礙說明}}       讀游標所在的數學式
#   {"cmd": "replace", "doc": …, "obj": {…}, "mathml": …, "brl": …}                  換掉那個數學式的內容
# 物件有標題時，LibreOffice 給 NVDA 的名稱是標題、說明是 Description：名稱找不到就用（標題, 說明）找
# stdout（一行 JSON，非 ASCII 用 \u 跳脫）：
#   {"ok": true, "name": 物件名稱, "formula": StarMath, "mathml": LibreOffice 匯出的 MathML, "brl": 存著的 Nemeth 或 null}
#   {"ok": false, "error": 原因代碼, "detail": 說明}
# 學生打的 Nemeth 存在文件的自訂屬性（檔案 → 內容 → 自訂屬性）「nemethWord_<公式的雜湊>」，跟著 .odt 存檔；
# 修改時先用它，沒有才用 MathCAT 轉回（同 Word 版存在文件變數）
# 結束代碼：0 有輸出 JSON；3 載入 comtypes 失敗（Python 版本跟 NVDA 不同，stderr 最後一行是這邊的版本）
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import hashlib
import html
import json
import os
import re
import sys
import tempfile
import xml.etree.ElementTree as ET

sys.path.insert(0, sys.argv[1])
try:
	import comtypes
	import comtypes.client
except Exception:
	import traceback

	traceback.print_exc()
	sys.stderr.write("\n%d.%d\n" % sys.version_info[:2])
	sys.exit(3)

MATH_CLSID = "078B7ABA-54FC-457F-8551-6147E776A997"
MATHML_FILTER = "MathML XML (Math)"


# ---- 讀數學式：binom（nemethWord lo_helper.py 與 libreofficeMath helper/lo_helper.py 同一段，改時一起改）----
_ANNOT_RE = re.compile(r"<annotation\b[^>]*>(.*?)</annotation>", re.S)
_TABLE_WORD_RE = re.compile(r"\b(binom|matrix|stack)\b")
_XML_DECL_RE = re.compile(r"<\?xml[^>]*\?>\s*")
_NS = "http://www.w3.org/1998/Math/MathML"


def binomForRead(mml):
	"""LibreOffice 的 binom 匯出成兩列一欄的 mtable（跟 matrix 一模一樣），MathCAT 念成矩陣、點字 ⠠⠷…⠠⠾：
	照 MathML 裡附的 StarMath 原文，binom 的表格換回 <mfrac linethickness="0">（Nemeth ⠷⠝⠩⠅⠾）"""
	m = _ANNOT_RE.search(mml)
	if not m or "binom" not in m.group(1):
		return mml
	words = _TABLE_WORD_RE.findall(html.unescape(m.group(1)))
	try:
		ET.register_namespace("", _NS)
		root = ET.fromstring(_XML_DECL_RE.sub("", mml))
	except ET.ParseError:
		return mml
	tables = list(root.iter("{%s}mtable" % _NS))
	if len(tables) != len(words):
		return mml
	parent = {c: p for p in root.iter() for c in p}
	for word, t in zip(words, tables):
		rows = list(t)
		if word != "binom" or len(rows) != 2 or any(len(r) != 1 for r in rows) or t not in parent:
			continue
		f = ET.Element("{%s}mfrac" % _NS, {"linethickness": "0"})
		for r in rows:
			g = ET.SubElement(f, "{%s}mrow" % _NS)
			g.extend(list(r[0]))
		p = parent[t]
		i = list(p).index(t)
		p.remove(t)
		p.insert(i, f)
	return ET.tostring(root, encoding="unicode")


class Fail(Exception):
	pass


def prop(sm, name, value):
	co = sm._comobj
	p = co.Invoke(co.GetIDsOfNames("Bridge_GetStruct")[0], "com.sun.star.beans.PropertyValue", _invkind=1)
	p.Name = name
	p.Value = value
	return p


def url(path):
	return "file:///" + path.replace("\\", "/")


def findDoc(desktop, docName):
	"""NVDA 看到的文件名稱是「標題（去掉副檔名） - LibreOffice 文件」：先看目前的文件，不對再找開著的文件"""
	def matches(doc):
		try:
			title = doc.Title
			doc.getText()
		except Exception:
			return False
		stem = os.path.splitext(title)[0]
		return not docName or (stem and docName.startswith(stem))

	doc = desktop.getCurrentComponent()
	if doc is not None and matches(doc):
		return doc
	comps = desktop.getComponents().createEnumeration()
	found = []
	while comps.hasMoreElements():
		d = comps.nextElement()
		if matches(d):
			found.append(d)
	if len(found) == 1:
		return found[0]
	raise Fail("doc", "找不到文件 %r（符合 %d 份）" % (docName, len(found)))


# LibreOffice 的 MathML 匯入會換錯的符號（2026-12-16 掃過 112 個常用符號，op_scan.py）：
# ≅ 變成 simeq（≃，StarMath 沒有全等的關鍵字）；~（latex2mathml 的 \\sim 寫成 <mi>~</mi>）在 StarMath 是空白
_TILDE_RE = re.compile(r"<mi>\s*(?:~|&#x0*7[eE];|&#126;)\s*</mi>")
_SIM_RE = re.compile(r"\u2245|\u2243|&#x0*224[35];", re.I)
_SIMEQ_RE = re.compile(r"\bsimeq\b")
_ODOT_RE = re.compile(r"\bodot\b")
# 匯入後的「{ A B } csup ‾」換成 StarMath 原本的 overline（畫面上橫線蓋住整段；點字一樣）
_CSUP_BAR_RE = re.compile(r"(\{[^{}]*\}|[^\s{}]+) csup \u203e")
# △ABC、∠ABC 在關係符號右邊時（= △DEF），StarMath 把關係符號跟 △ 綁在一起（C = △）、△ 跟 DEF 分開，
# MathCAT 點字 △ 後面少空方：△ 連同後面的字母包成一組
_SHAPE = r"(?:\u25b3|\u2220|\u2221|\u2222|\u2299|\u25a1|\u25fb|\u25b1|&#x0*(?:25b3|2220|2221|2222|2299|25a1|25fb|25b1);)"
_LETTER = r"(?:<mi>[A-Za-z]</mi>|<mn>\d+</mn>|<msup><mi>[A-Za-z]</mi><mi>(?:\u2032|&#x0*2032;)</mi></msup>)"
_SHAPE_RE = re.compile(r"(<m[io]>\s*%s\s*</m[io]>(?:\s*%s)+)" % (_SHAPE, _LETTER), re.I)


MML_NS = "http://www.w3.org/1998/Math/MathML"
_OVERBARS = ("\u2015", "\u00af", "\u203e", "\u2212", "-")


def _tag(e):
	return e.tag.rsplit("}", 1)[-1]


def _isBar(e):
	return _tag(e) == "mo" and (e.text or "").strip() == "|"


def _barOpens(kids, i, depth):
	"""這條直線是絕對值的開頭嗎：前面沒東西、是運算符號（不是右括號），或還沒有開頭的直線"""
	if depth == 0:
		return True
	if i == 0:
		return True
	prev = kids[i - 1]
	if _isBar(prev):
		return False  # ||x||：前一條是開頭時這條也算開頭，由下面 stack 處理
	if _tag(prev) == "mo" and (prev.text or "").strip() not in (")", "]", "}", "!", "\u2032"):
		return True
	return False


def _pairBars(kids):
	"""同一層的 |…| 配對，回傳 [(開, 關)]；配不起來回傳 []"""
	bars = [i for i, k in enumerate(kids) if _isBar(k)]
	if len(bars) < 2 or len(bars) % 2:
		return []
	stack, pairs = [], []
	for i in bars:
		if _barOpens(kids, i, len(stack)) or (stack and i - 1 == stack[-1]):
			stack.append(i)
		elif stack:
			pairs.append((stack.pop(), i))
		else:
			return []
	return [] if stack else pairs


_FUNCS = {"sin", "cos", "tan", "cot", "sec", "csc", "log", "ln", "lg", "exp",
	"arcsin", "arccos", "arctan", "sinh", "cosh", "tanh"}


def _isFunc(e):
	"""sin、sin²、log₂ 這類函數名稱"""
	t = _tag(e)
	if t == "mi":
		return (e.text or "").strip() in _FUNCS
	return t in ("msup", "msub", "msubsup") and len(e) and _isFunc(e[0])


def _groupFuncs(e):
	"""sin²θ + cos²θ：函數連同後面的對象（到運算符號或下一個函數為止）包成一組。
	StarMath 把「θ + cos」綁在一起，MathCAT 點字 θ 前面少空方（⠉⠕⠎⠘⠆⠐⠨⠹）"""
	kids = list(e)
	if len(kids) < 3 or _tag(e) in ("mfrac", "msup", "msub", "msubsup", "mover", "munder", "munderover", "mroot"):
		return
	out, i, changed = [], 0, False
	while i < len(kids):
		k = kids[i]
		j = i + 1
		if _isFunc(k):
			if j < len(kids) and _tag(kids[j]) == "mo" and (kids[j].text or "").strip() == "\u2061":
				j += 1
			while j < len(kids) and _tag(kids[j]) in ("mi", "mn", "msup", "msub", "mrow") and not _isFunc(kids[j]):
				j += 1
		if j - i > 1 and _isFunc(k) and j - i < len(kids):
			g = ET.Element("{%s}mrow" % MML_NS)
			g.extend(kids[i:j])
			out.append(g)
			changed = True
		else:
			out.extend(kids[i:j])
		i = j
	if changed:
		for k in kids:
			e.remove(k)
		e.extend(out)


_NUM_UNIT_RE = re.compile(r"^(\d+(?:\.\d+)?)([A-Za-z]+)$")
_MINUS = ("-", "\u2212")


def _el(tag, text=None, **attrib):
	x = ET.Element("{%s}%s" % (MML_NS, tag), attrib)
	if text is not None:
		x.text = text
	return x


def _splitUnit(k):
	"""latex2mathml 把 10cm 寫成 <mn>10cm</mn>（StarMath 的 10cm，點字多 ⠨）：拆成數字＋單位，回傳 (數字, 單位) 或 None"""
	if _tag(k) != "mn":
		return None
	m = _NUM_UNIT_RE.match((k.text or "").strip())
	if not m:
		return None
	return _el("mn", m.group(1)), _el("mi", m.group(2))


def _binomTable(f):
	"""\binom 的 <mfrac linethickness="0"> → 兩列一欄的 mtable（LibreOffice 匯入成 matrix，_fixFormula 再改成 binom）"""
	tbl = _el("mtable", binom="1")
	for part in list(f):
		tr = ET.SubElement(tbl, "{%s}mtr" % MML_NS)
		td = ET.SubElement(tr, "{%s}mtd" % MML_NS)
		td.append(part)
	return tbl


def _preTree(e):
	"""換掉子元素：數字＋單位、mo 裡的英文字、二項式、逗號後的負數"""
	kids = list(e)
	t = _tag(e)
	# 聯立方程式 \begin{cases}：latex2mathml 只有左大括號、沒有右邊，LibreOffice 匯入時自己補成
	# 「left lbrace … right lbrace」，後面多一個大括號：補一個空的右邊（同 \right.，匯入成 right none）
	if (t == "mrow" and kids and _tag(kids[0]) == "mo" and kids[0].get("fence") == "true"
			and kids[0].get("form") == "prefix" and not any(k.get("form") == "postfix" for k in kids[1:])):
		e.append(_el("mo", fence="true", form="postfix", stretchy="true"))
		kids = list(e)
	new, changed, i = [], False, 0
	while i < len(kids):
		k = kids[i]
		kt = _tag(k)
		if kt in ("msup", "msub", "msubsup") and len(k) and _splitUnit(k[0]):
			# 10cm²：次方只在單位上
			num, unit = _splitUnit(k[0])
			k.remove(k[0])
			k.insert(0, unit)
			g = _el("mrow")
			g.extend([num, k])
			new.append(g)
			changed = True
		elif _splitUnit(k):
			g = _el("mrow")
			g.extend(_splitUnit(k))
			new.append(g)
			changed = True
		elif kt == "mo" and re.fullmatch(r"[A-Za-z]{2,}", (k.text or "").strip()):
			# \min 這類 latex2mathml 寫成 <mo>min</mo>，LibreOffice 匯入只剩 m
			new.append(_el("mi", k.text.strip()))
			changed = True
		elif kt == "mfrac" and k.get("linethickness") in ("0", "0pt", "0em") and len(k) == 2:
			new.append(_binomTable(k))
			changed = True
		elif (kt == "mo" and (k.text or "").strip() in _MINUS and i + 1 < len(kids) and i > 0
				and _tag(kids[i - 1]) == "mo" and (kids[i - 1].text or "").strip() == ","):
			# (2, -3)：負號連同數字包成一組（StarMath 把「, -」綁在一起，點字多 ⠼）
			g = _el("mrow")
			g.extend([k, kids[i + 1]])
			new.append(g)
			i += 2
			changed = True
			continue
		else:
			new.append(k)
		i += 1
	if changed:
		for k in kids:
			e.remove(k)
		e.extend(new)


def _fixTree(e):
	_preTree(e)
	for k in list(e):
		_fixTree(k)
	_groupFuncs(e)
	t = _tag(e)
	# 線段 \overline{AB}：latex2mathml 的橫線是 ―（U+2015），LibreOffice 匯入成「csup ―」，MathCAT 點字變長橫線；
	# 換成 ‾（U+203E）就是 Nemeth 的 ⠣⠱⠻
	if t == "mover" and len(e) == 2 and _tag(e[1]) == "mo" and (e[1].text or "").strip() in _OVERBARS:
		e[1].text = "\u203e"
		e[1].attrib.clear()
	kids = list(e)
	if not kids or t in ("mfrac", "msup", "msub", "msubsup", "mover", "munder", "munderover", "mroot"):
		return
	# 絕對值 |x|：同一層的直線配對，包成 mfenced（LibreOffice 匯入成 left lline … right rline）；
	# 原本兩條直線各自變成 mline，MathCAT 點字沒有絕對值
	pairs = _pairBars(kids)
	bars = [k for k in kids if _isBar(k)]
	if len(bars) == 1:  # 只有一條：整除 a|b（mline 在 MathCAT 不見），換成 ∣
		bars[0].text = "\u2223"
	# 帶分數 3½：整數跟分數包成一組（前後有別的東西時 StarMath 會把整數跟前面的綁在一起，⠸⠹ ⠸⠼ 不見）
	mixed = [i for i in range(len(kids) - 1)
		if _tag(kids[i]) == "mn" and (kids[i].text or "").strip().isdigit() and _tag(kids[i + 1]) == "mfrac"
		and (i == 0 or _tag(kids[i - 1]) != "mn")]
	if not pairs and not mixed:
		return
	groups = []  # (開始, 結束（含）, 新元素)
	for a, b in pairs:
		f = ET.Element("{%s}mfenced" % MML_NS, {"open": "|", "close": "|"})
		inner = ET.SubElement(f, "{%s}mrow" % MML_NS)
		inner.extend(kids[a + 1:b])
		groups.append((a, b, f))
	for i in mixed:
		if any(a <= i <= b for a, b, _ in groups):
			continue
		g = ET.Element("{%s}mrow" % MML_NS)
		g.extend(kids[i:i + 2])
		groups.append((i, i + 1, g))
	# 外層的組先排（巢狀的絕對值：裡面的已經在 inner 裡）
	groups.sort(key=lambda x: (x[0], -x[1]))
	out, i = [], 0
	for a, b, g in groups:
		if a < i:
			continue  # 被外層的組包住了，裡面的配對要在 inner 裡重新處理
		out.extend(kids[i:a])
		out.append(g)
		i = b + 1
	out.extend(kids[i:])
	for k in kids:
		e.remove(k)
	e.extend(out)
	# 包進 mfenced 的內容可能還有一層絕對值
	for a, b, g in groups:
		if _tag(g) == "mfenced":
			_fixTree(g[0])


def _fixImport(mathml):
	mathml = _TILDE_RE.sub("<mo>\u223c</mo>", mathml)
	mathml = _SHAPE_RE.sub(r"<mrow>\1</mrow>", mathml)
	try:
		ET.register_namespace("", MML_NS)
		root = ET.fromstring(mathml)
	except ET.ParseError:
		return mathml
	_fixTree(root)
	return ET.tostring(root, encoding="unicode")


def _tableKinds(mathml):
	"""整理過的 MathML 裡每個 mtable 是不是二項式（照文件順序）"""
	try:
		root = ET.fromstring(mathml)
	except ET.ParseError:
		return []
	return [x.get("binom") == "1" for x in root.iter("{%s}mtable" % MML_NS)]


def _closeBrace(text, i):
	"""text[i] 是 {，回傳對應 } 的位置"""
	depth = 0
	for j in range(i, len(text)):
		if text[j] == "{":
			depth += 1
		elif text[j] == "}":
			depth -= 1
			if depth == 0:
				return j
	return -1


_MATRIX_RE = re.compile(r"\b(matrix|binom|stack)\s*")


def _binomFormula(formula, kinds):
	"""LibreOffice 把二項式的表格匯入成 matrix{ n ## k }：照順序換成 binom {n} {k}"""
	if not any(kinds):
		return formula
	out, pos, idx = [], 0, 0
	for m in _MATRIX_RE.finditer(formula):
		if m.start() < pos:
			continue
		word = m.group(1)
		if word == "binom":
			idx += 1  # 本來就是 binom（不會發生，保險）
			continue
		b = m.end()
		if b >= len(formula) or formula[b] != "{":
			continue
		end = _closeBrace(formula, b)
		if end < 0:
			break
		isBinom = idx < len(kinds) and kinds[idx]
		idx += 1
		if word != "matrix" or not isBinom:
			continue
		inner = formula[b + 1:end]
		parts = [x.strip() for x in inner.split("##")]
		if len(parts) != 2 or "#" in inner.replace("##", ""):
			continue
		out.append(formula[pos:m.start()])
		out.append("binom {%s} {%s}" % tuple(parts))
		pos = end + 1
	out.append(formula[pos:])
	# latex2mathml 的 \binom 括號是一般的 ( )，LibreOffice 畫得很小：改成跟著變大的 left( right)
	return _BINOM_PAREN_RE.sub(r"left( \1 right)", "".join(out))


_SYSTEM_RE = re.compile(r"left lbrace matrix\s*\{")


def _alignSystems(formula):
	"""聯立方程式（left lbrace matrix{ … } right none）每一列靠左，跟 Word 一樣（LibreOffice 預設置中）"""
	out, pos = [], 0
	for m in _SYSTEM_RE.finditer(formula):
		if m.start() < pos:
			continue
		b = m.end() - 1
		end = _closeBrace(formula, b)
		if end < 0 or not formula[end + 1:].lstrip().startswith("right none"):
			continue
		rows = [r.strip() for r in formula[b + 1:end].split("##")]
		if any("#" in r for r in rows):
			continue  # 不只一欄，不是聯立方程式
		out.append(formula[pos:b + 1])
		out.append(" " + " ## ".join("alignl " + r for r in rows) + " ")
		pos = end
	out.append(formula[pos:])
	return "".join(out)


_BINOM_PAREN_RE = re.compile(r"\(\s*(binom \{[^{}]*\} \{[^{}]*\})\s*\)")


def _fixFormula(mathml, formula):
	"""MathML 裡的 ≅ 依順序對回 StarMath 的 simeq，換成字元 ≅（MathCAT 念、點字都對）"""
	kinds = ["\u2245" if m.group(0).lower() in ("\u2245", "&#x2245;") or m.group(0).lower().endswith("2245;") else "\u2243"
		for m in _SIM_RE.finditer(mathml)]
	it = iter(kinds)

	def repl(m):
		return "\u2245" if next(it, "\u2243") == "\u2245" else m.group(0)

	# ⊙O（圓 O）：LibreOffice 匯入成 odot（運算符號），MathCAT 點字少了圓；寫成字元就對
	formula = _ODOT_RE.sub("\u2299", _SIMEQ_RE.sub(repl, formula))
	return _CSUP_BAR_RE.sub(r"{overline \1}", formula)


def toStarMath(sm, desktop, mathml):
	"""MathML → StarMath：用 LibreOffice 自己的 MathML 匯入（開一份隱藏的數學文件）"""
	src = mathml
	mathml = _fixImport(mathml)
	kinds = _tableKinds(mathml)
	fd, path = tempfile.mkstemp(suffix=".mml", prefix="nemethWord")
	os.close(fd)
	try:
		with open(path, "w", encoding="utf-8") as f:
			f.write(mathml)
		m = desktop.loadComponentFromURL(url(path), "_blank", 0,
			[prop(sm, "Hidden", True), prop(sm, "FilterName", MATHML_FILTER)])
		if m is None:
			raise Fail("import", "LibreOffice 讀不進 MathML")
		try:
			return _alignSystems(_binomFormula(_fixFormula(src, m.Formula), kinds))
		finally:
			m.close(True)
	finally:
		try:
			os.remove(path)
		except OSError:
			pass


def exportMathMl(sm, model):
	fd, path = tempfile.mkstemp(suffix=".mml", prefix="nemethWord")
	os.close(fd)
	try:
		model.storeToURL(url(path), [prop(sm, "FilterName", MATHML_FILTER)])
		with open(path, encoding="utf-8") as f:
			return f.read()
	finally:
		try:
			os.remove(path)
		except OSError:
			pass


def nemethKey(formula):
	return "nemethWord_" + hashlib.sha1(formula.encode("utf-8")).hexdigest()[:16]


def storedNemeth(doc, formula):
	try:
		props = doc.getDocumentProperties().getUserDefinedProperties()
		key = nemethKey(formula)
		if props.getPropertySetInfo().hasPropertyByName(key):
			return props.getPropertyValue(key)
	except Exception:
		pass
	return None


def storeNemeth(doc, formula, brl, old=None):
	"""記下學生打的 Nemeth；old 是換掉的公式（拿掉它的記錄）。存不進去不影響插入"""
	try:
		cont = doc.getDocumentProperties().getUserDefinedProperties()
		info = cont.getPropertySetInfo()
		if old is not None and old != formula and info.hasPropertyByName(nemethKey(old)):
			cont.removeProperty(nemethKey(old))
		if not brl:
			return
		key = nemethKey(formula)
		if info.hasPropertyByName(key):
			cont.setPropertyValue(key, brl)
		else:
			cont.addProperty(key, 128, brl)  # PropertyAttribute.REMOVABLE
	except Exception as e:
		sys.stderr.write("store nemeth: %s\n" % e)


def findObject(doc, obj):
	"""NVDA 給的無障礙名稱、說明 → 內嵌物件"""
	objs = doc.getEmbeddedObjects()
	name = obj.get("name") or ""
	if objs.hasByName(name):
		return objs.getByName(name)
	found = []
	for n in objs.getElementNames():
		o = objs.getByName(n)
		if (o.Title or "") == name and (o.Description or "") == (obj.get("desc") or ""):
			found.append(o)
	if len(found) == 1:
		return found[0]
	raise Fail("obj", "找不到物件 %r（符合 %d 個）" % (name, len(found)))


def result(sm, doc, o, model):
	formula = model.Formula
	return {"ok": True, "name": o.getName(), "formula": formula, "mathml": binomForRead(exportMathMl(sm, model)),
		"brl": storedNemeth(doc, formula)}


def run(req):
	comtypes.CoInitialize()
	sm = comtypes.client.CreateObject("com.sun.star.ServiceManager", dynamic=True)
	desktop = sm.createInstance("com.sun.star.frame.Desktop")
	doc = findDoc(desktop, req.get("doc"))
	cmd = req.get("cmd", "insert")
	if cmd == "read":
		o = findObject(doc, req["obj"])
		if str(o.CLSID).upper() != MATH_CLSID:
			raise Fail("notmath", "不是數學式")
		return result(sm, doc, o, o.getEmbeddedObject())
	formula = toStarMath(sm, desktop, req["mathml"])
	if not formula.strip():
		raise Fail("import", "轉成 StarMath 是空的")
	undo = doc.getUndoManager()
	if cmd == "replace":
		o = findObject(doc, req["obj"])
		if str(o.CLSID).upper() != MATH_CLSID:
			raise Fail("notmath", "不是數學式")
		old = o.getEmbeddedObject().Formula
		# 改公式內容不會進 Writer 的復原清單（數學式有自己的復原）：同 Word 版，在原位置插一個新的、刪掉舊的，
		# 併成一個復原步驟，Ctrl+Z 一次就拿回原本的數學式
		anchor = o.getAnchor()
		text = anchor.getText()
		undo.enterUndoContext("修改數學式")
		try:
			new, model = newFormula(doc, text, text.createTextCursorByRange(anchor.getStart()), formula)
			text.removeTextContent(o)
		finally:
			undo.leaveUndoContext()
		storeNemeth(doc, formula, req.get("brl"), old)
		return result(sm, doc, new, model)
	vc = doc.getCurrentController().getViewCursor()
	text = vc.getText()
	# 插入和設定公式併成一個復原步驟，Ctrl+Z 一次就拿掉
	undo.enterUndoContext("插入數學式")
	try:
		vc.collapseToEnd()
		o, model = newFormula(doc, text, vc, formula)
	finally:
		undo.leaveUndoContext()
	storeNemeth(doc, formula, req.get("brl"))
	return result(sm, doc, o, model)


def newFormula(doc, text, where, formula):
	o = doc.createInstance("com.sun.star.text.TextEmbeddedObject")
	o.CLSID = MATH_CLSID
	o.AnchorType = 1  # AS_CHARACTER
	text.insertTextContent(where, o, False)
	model = o.getEmbeddedObject()
	model.Formula = formula
	return o, model


def main():
	req = json.loads(sys.stdin.read())
	try:
		out = run(req)
	except Fail as e:
		out = {"ok": False, "error": e.args[0], "detail": e.args[1]}
	except Exception as e:
		out = {"ok": False, "error": "exception", "detail": "%s: %s" % (type(e).__name__, e)}
	sys.stdout.write(json.dumps(out) + "\n")


main()
