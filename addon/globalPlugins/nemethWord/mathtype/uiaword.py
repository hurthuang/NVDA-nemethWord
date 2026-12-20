# Word 走 UIA 時：MathType 物件只是一個名稱「embed」、沒有文字的欄位，NVDA 念不出東西。
# Word 的 UIA 文字範圍用 CompareEndpoints 比較時，回傳的差值就是 Word 內部的字元位置（含欄位碼），
# 所以「欄位開頭 − 文件開頭」＝ Word Range 的 Start、欄位長度＝ End − Start，
# 用 Word 物件模型 doc.Range(Start, End).InlineShapes 就拿到這個物件。
# 是 MathType 物件就轉成 MathML，把欄位改成數學（role MATH＋mathml），NVDA 就交給 MathCAT 念、出點字。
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


def patch(getMathMl):
	"""換掉 UIA Word 的 _getControlFieldForUIAObject；回傳復原用的函式"""
	from NVDAObjects.UIA import wordDocument

	cls = wordDocument.WordDocumentTextInfo
	orig = cls._getControlFieldForUIAObject

	def _getControlFieldForUIAObject(self, obj, *args, **kwargs):
		field = orig(self, obj, *args, **kwargs)
		if isEmbedField(obj):
			try:
				mathMl = mathMlForField(self, obj, getMathMl)
			except Exception:
				log.debugWarning("nemethWord: MathType UIA field", exc_info=True)
				mathMl = None
			if mathMl:
				field["role"] = controlTypes.Role.MATH
				field["mathml"] = mathMl
		return field

	cls._getControlFieldForUIAObject = _getControlFieldForUIAObject

	def unpatch():
		cls._getControlFieldForUIAObject = orig

	return unpatch
