# Word 走 UIA 時：MathType 物件只是一個名稱「embed」、沒有文字的欄位，NVDA 念不出東西。
# Word 的 UIA 文字範圍用 CompareEndpoints 比較時，回傳的差值就是 Word 內部的字元位置（含欄位碼），
# 所以「欄位開頭 − 文件開頭」＝ Word Range 的 Start、欄位長度＝ End − Start，
# 用 Word 物件模型 doc.Range(Start, End).InlineShapes 就拿到這個物件。
# 是 MathType 物件就轉成 MathML，把欄位改成數學（role MATH＋mathml），NVDA 就交給 MathCAT 念、出點字。
# EQ 欄位（名稱「eq」的圖片）同一招找到 Word 的欄位，欄位碼交給 eqfield.py 寫成 LaTeX 再轉 MathML。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import time

import controlTypes
import UIAHandler
from logHandler import log

_START, _END = UIAHandler.TextPatternRangeEndpoint_Start, UIAHandler.TextPatternRangeEndpoint_End
CACHE_SECONDS = 30  # 同一個物件多久內不重轉（改了算式最晚這麼久後念新的）
_cache = {}
# MathType、Microsoft 方程式 3.0（舊考卷很多；Word 2018 起不能編輯，但物件還在）
PROG_IDS = ("Equation.DSMT", "Equation.3")


def isEmbedField(obj):
	try:
		return obj.UIAElement.cachedControlType == UIAHandler.UIA_TextControlTypeId and obj.name == "embed"
	except Exception:
		return False


def wordRange(docObj, element):
	"""UIA 元素 → Word 物件模型的 (Document, Range)"""
	tp = docObj.UIATextPattern
	cr = tp.RangeFromChild(element)
	start = cr.CompareEndpoints(_START, tp.DocumentRange, _START)
	length = -cr.CompareEndpoints(_START, cr, _END)
	doc = docObj.WinwordWindowObject.Document
	return doc, doc.Range(start, start + max(length, 1))


def mathTypeShape(docObj, element):
	"""UIA 的 embed 欄位 → MathType 的 InlineShape；不是就回 None"""
	doc, rng = wordRange(docObj, element)
	shapes = rng.InlineShapes
	if shapes.Count != 1:
		return doc, None
	shape = shapes(1)
	try:
		if shape.OLEFormat.ProgID.startswith(PROG_IDS):
			return doc, shape
	except Exception:
		pass
	return doc, None


def mathMlForField(textInfo, obj, getMathMl):
	"""UIA 的 embed 欄位 → MathML；不是 MathType 物件就回 None"""
	doc, shape = mathTypeShape(textInfo.obj, obj.UIAElement)
	if shape is None:
		return None
	# 位置加上大小：前面的字改了、別的算式移到這個位置時，大小多半不同，不會念到舊的
	key = (doc.FullName, shape.Range.Start, shape.Width, shape.Height)
	now = time.monotonic()
	hit = _cache.get(key)
	if hit and now - hit[0] < CACHE_SECONDS:
		return hit[1]
	mathMl = getMathMl(shape.OLEFormat)
	if len(_cache) > 2000:
		_cache.clear()
	_cache[key] = (now, mathMl)
	return mathMl


def isEqField(obj):
	"""Word 的 EQ 欄位：UIA 是名稱「eq」的圖片"""
	try:
		return obj.UIAElement.cachedControlType == UIAHandler.UIA_ImageControlTypeId and obj.name == "eq"
	except Exception:
		return False


def codeWithScripts(code):
	"""EQ 欄位碼的文字；用 Word 上標／下標排的字包成 eqfield 的 SUP／SUB…SCRIPT_END（聯立方程式裡的 4x²）"""
	from .. import eqfield

	text = code.Text
	font = code.Font
	if not font.Superscript and not font.Subscript:
		return text
	out, kind = [], None
	for i in range(1, code.Characters.Count + 1):
		ch = code.Characters.Item(i)
		k = eqfield.SUP if ch.Font.Superscript else eqfield.SUB if ch.Font.Subscript else None
		t = ch.Text
		if k != kind:
			if kind:
				out.append(eqfield.SCRIPT_END)
			if k and t.strip():
				out.append(k)
			else:
				k = None
			kind = k
		out.append(t)
	if kind:
		out.append(eqfield.SCRIPT_END)
	return "".join(out)


def _isInner(rng, f):
	"""這個 EQ 欄位包在同一段另一個欄位的欄位碼裡（分子、分母各是一個欄位）"""
	start, end = f.Code.Start, f.Code.End
	fields = rng.Paragraphs(1).Range.Fields
	for i in range(1, fields.Count + 1):
		o = fields(i).Code
		if o.Start < start and o.End > end:
			return True
	return False


def eqMathMlForField(textInfo, obj):
	"""UIA 的 EQ 欄位 → MathML；不是算式（注音、圈號）就回 None；
	包在別的 EQ 欄位裡的回空字串：外層已經念出、顯示整個算式，這個不要再顯示（NVDA 的點字會往外層裡面找到它）"""
	from .. import eqfield, symbolfont

	docObj = textInfo.obj
	tp = docObj.UIATextPattern
	pos = tp.RangeFromChild(obj.UIAElement).CompareEndpoints(_START, tp.DocumentRange, _START)
	para = symbolfont.paragraphAt(docObj, pos)
	field = para and para.fieldAt(pos)
	if field:  # 課文的注音一段有上百個欄位：整段的欄位碼一次問完，不要每個欄位都去問 Word
		top = para.outer(field)
		if not symbolfont.isEq(top.code) or symbolfont.isZhuyin(top.code):
			return None
		if top is not field:
			return None if eqfield.toLatex(top.code) is None else ""
	doc, rng = wordRange(docObj, obj.UIAElement)
	if rng.Fields.Count < 1:
		return None
	f = rng.Fields(1)
	if f.Type != 49:  # wdFieldExpression
		return None
	code = f.Code
	key = (doc.FullName, code.Start, code.Text)
	now = time.monotonic()
	hit = _cache.get(key)
	if hit and now - hit[0] < CACHE_SECONDS:
		return hit[1]
	if not field and _isInner(rng, f):
		mathMl = ""
	else:
		latex = eqfield.toLatex(codeWithScripts(code))
		mathMl = eqfield.toMathMl(latex) if latex else None
	if len(_cache) > 2000:
		_cache.clear()
	_cache[key] = (now, mathMl)
	return mathMl


# 掛在 UIA Word 的 _getControlFieldForUIAObject 上的讀法：名稱 → (判斷欄位, 欄位 → MathML)。
# MathType 與 EQ 欄位的開關分開，但只掛一次，拿掉其中一個時不會把另一個蓋掉
_readers = {}
_orig = None


def _ensurePatched():
	global _orig
	if _orig is not None:
		return
	from NVDAObjects.UIA import wordDocument

	cls = wordDocument.WordDocumentTextInfo
	orig = cls._getControlFieldForUIAObject

	def _getControlFieldForUIAObject(self, obj, *args, **kwargs):
		field = orig(self, obj, *args, **kwargs)
		for name, (test, toMathMl) in list(_readers.items()):
			if not test(obj):
				continue
			try:
				mathMl = toMathMl(self, obj)
			except Exception:
				log.debugWarning("nemethWord: %s UIA field" % name, exc_info=True)
				mathMl = None
			if mathMl is not None:
				# 圖片類的欄位 NVDA 會把名稱（「eq」）放進 content；點字有 content 就只顯示它、不出數學點字
				field["role"] = controlTypes.Role.MATH
				field.pop("content", None)
				if mathMl:
					field["mathml"] = mathMl
			elif name == "eq":
				# 題號、圈號、注音：字由 symbolfont 補上，不要再念「圖片 eq」
				field["role"] = controlTypes.Role.STATICTEXT
				field.pop("content", None)
				field.pop("name", None)
			break
		return field

	cls._getControlFieldForUIAObject = _getControlFieldForUIAObject
	_orig = (cls, orig)


def _unpatch():
	global _orig
	if _orig is None:
		return
	cls, orig = _orig
	cls._getControlFieldForUIAObject = orig
	_orig = None


def addReader(name, test, toMathMl):
	_readers[name] = (test, toMathMl)
	_ensurePatched()


def removeReader(name):
	_readers.pop(name, None)
	if not _readers:
		_unpatch()


def patch(getMathMl):
	"""MathType：UIA 的 embed 欄位交給 getMathMl；回傳復原用的函式"""
	addReader("mathtype", isEmbedField, lambda textInfo, obj: mathMlForField(textInfo, obj, getMathMl))
	return lambda: removeReader("mathtype")


def setEq(on):
	"""EQ 欄位：照設定掛上或拿掉"""
	if on:
		addReader("eq", isEqField, eqMathMlForField)
	else:
		removeReader("eq")
