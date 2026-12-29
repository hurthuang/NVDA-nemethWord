# 用物件模型讀 Word 時的 Word 數學式（OMML）
#
# Word 版本低於 16.0.15000（例：Office 2021 的 16.0.14334）、或 NVDA 的「使用 UI Automation 存取 Word」
# 設成「只在必要時」，NVDA 不走 UIA，改用 Word 物件模型。那條路只認得 MathType 物件，
# Word 數學式只給零散的純文字（½ 變成換行、1、換行、2）。這裡在取文字的地方把數學式換成
# 數學欄位（role MATH＋mathml），NVDA 就交給 MathCAT 念、出點字，跟走 UIA 時一樣。
# 說明見 docs/notes/wordomml.md
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import time

CACHE_SECONDS = 10  # 同一個數學式多久內不重轉（取 MathML 一個約 30 毫秒，點字每次更新都會讀）
_cache = {}
_orig = None
_logged = set()  # 每種訊息開 NVDA 後只記一次，點字每次更新都會讀，不要洗版


def plan(start, end, maths):
	"""把 Word 範圍 start～end 照數學式的位置（[(開始, 結束, 物件)]）分段。
	回傳 [("text", 開始, 結束)／("math", 開始, 結束, 物件)／("skip", …)]；None＝照 NVDA 原本的讀法。

	- 範圍裡有數學式的開頭：整個數學式。
	- 從數學式中間開始、超過它的結尾：略過剩下的部分。點字是把一行分成游標前、游標後兩段讀的，
	  游標在數學式裡時，前一段已經放了整個數學式，後一段不能再放一次。
	- 整個範圍都在數學式裡面：一個字元照原本的讀（在數學式裡左右移動），
	  不只一個字元（折行的長算式）給整個數學式。
	"""
	out, pos = [], start
	for ms, me, om in sorted(maths, key=lambda m: m[0]):
		if me <= pos or ms >= end:
			continue
		if ms < pos:
			if end <= me:
				if end - start <= 1:
					return None
				out.append(("math", pos, end, om))
			else:
				out.append(("skip", pos, me, om))
			pos = min(me, end)
			continue
		if ms > pos:
			out.append(("text", pos, ms))
		out.append(("math", ms, min(me, end), om))
		pos = min(me, end)
	if not any(s[0] != "text" for s in out):
		return None
	if pos < end:
		out.append(("text", pos, end))
	return out


def _maths(rng):
	maths = rng.OMaths
	out = []
	for i in range(1, maths.Count + 1):
		om = maths.Item(i)
		r = om.Range
		out.append((r.Start, r.End, om))
	return out


def _segments(info):
	"""這個 TextInfo 的分段；沒有數學式回 None"""
	rng = info._rangeObj
	found = _maths(rng)
	if not found:
		return None
	start, end = rng.Start, rng.End
	if any(ms <= start or me >= end for ms, me, om in found):
		# 範圍只蓋到數學式的一部分時，Word 給的是切過的（½＋⅓ 只給 ½）：從整段找完整的
		para = rng.Duplicate
		para.Expand(4)  # wdParagraph
		found = _maths(para)
	return plan(start, end, found)


def _part(info, start, end):
	out = info.copy()
	out._rangeObj.SetRange(start, end)
	return out


def _mathMl(info, om):
	from . import wordMath

	rng = om.Range
	doc = rng.Document
	key = (doc.FullName, rng.Start, rng.End, rng.Text)
	now = time.monotonic()
	hit = _cache.get(key)
	if hit and now - hit[0] < CACHE_SECONDS:
		return hit[1]
	mathMl = wordMath.ommlToMathMl(doc.Application, om)
	if len(_cache) > 500:
		_cache.clear()
	_cache[key] = (now, mathMl)
	return mathMl


def clearCache():
	"""用 nemethWord 改過數學式之後：不要念到舊的"""
	_cache.clear()


def _unwrap(commands, roles):
	"""拿掉 NVDA 包在每一段外面的欄位（文件本身、表格、儲存格、標題），回傳（外層欄位, 裡面的）"""
	head = []
	items = list(commands)
	while (
		len(items) >= 2
		and getattr(items[0], "command", None) == "controlStart"
		and getattr(items[-1], "command", None) == "controlEnd"
		and (not head or items[0].field.get("role") in roles)
	):
		head.append((items[0], items[-1]))
		items = items[1:-1]
	return head, items


def _build(info, segments, formatConfig):
	import controlTypes
	import textInfos

	Role = controlTypes.Role
	wrappers = (Role.TABLE, Role.TABLECELL, Role.HEADING)
	head, whole = _unwrap(_orig[1](info, formatConfig), wrappers)
	if not head:
		# Word 沒有回應，NVDA 給的是純文字
		return None
	out = []
	for seg in segments:
		if seg[0] == "skip":
			continue
		if seg[0] == "text":
			items = _unwrap(_orig[1](_part(info, seg[1], seg[2]), formatConfig), wrappers)[1]
			if out:
				# 項目編號只在最前面報一次
				for item in items:
					if getattr(item, "command", None) == "formatChange":
						item.field.pop("line-prefix", None)
						break
			out.extend(items)
			continue
		field = textInfos.ControlField()
		field["role"] = Role.MATH
		field["mathml"] = _mathMl(info, seg[3])
		# 位置不同就是不同的數學式：連續兩個一樣的算式都要念
		field["nemethWordStart"] = seg[3].Range.Start
		field["_startOfNode"] = field["_endOfNode"] = True
		first = not out
		out.append(textInfos.FieldCommand("controlStart", field))
		if first:
			fmt = next((i for i in whole if getattr(i, "command", None) == "formatChange"), None)
			if fmt is not None:
				out.append(fmt)
		out.append(" ")
		out.append(textInfos.FieldCommand("controlEnd", field))
	return [h[0] for h in head] + out + [h[1] for h in reversed(head)]


def moveTo(info, segments, offset):
	"""點字游標定位：第幾個字（數學式算一個字）→ 收合在那個位置的 TextInfo"""
	for seg in segments:
		if seg[0] == "skip":
			continue
		if seg[0] == "math":
			if offset < 1:
				return _part(info, seg[1], seg[1])
			offset -= 1
			continue
		part = _part(info, seg[1], seg[2])
		size = len(part.text)
		if offset < size:
			return _orig[3](part, offset)
		offset -= size
	end = info.copy()
	end.collapse(end=True)
	return end


def install():
	global _orig
	if _orig is not None:
		return
	from logHandler import log
	from NVDAObjects.window import winword

	cls = winword.WordDocumentTextInfo
	ownMove = "moveToCodepointOffset" in cls.__dict__
	origFields, origMathMl = cls.getTextWithFields, cls.getMathMl
	origMove = getattr(cls, "moveToCodepointOffset", None)

	def logOnce(level, msg, **kwargs):
		if msg not in _logged:
			_logged.add(msg)
			level(msg, **kwargs)

	def segmentsOf(info):
		try:
			if info.isCollapsed or getattr(info.obj, "ignoreFormatting", False):
				return None
			return _segments(info)
		except Exception:
			# 沒有 OMaths 的範圍（例：頁首裡的某些物件）：照原本的讀
			logOnce(log.warning, "nemethWord: object model: cannot look for equations", exc_info=True)
			return None

	def getTextWithFields(self, formatConfig=None):
		segments = segmentsOf(self)
		if segments:
			try:
				out = _build(self, segments, formatConfig)
				if out is not None:
					logOnce(log.info, "nemethWord: reading Word equations through the object model")
					return out
			except Exception:
				logOnce(log.warning, "nemethWord: object model: cannot read equation", exc_info=True)
		return origFields(self, formatConfig)

	def getMathMl(self, field):
		if field.get("mathml"):
			return field["mathml"]
		return origMathMl(self, field)

	def moveToCodepointOffset(self, codepointOffset):
		segments = segmentsOf(self)
		if segments:
			return moveTo(self, segments, codepointOffset)
		return origMove(self, codepointOffset)

	cls.getTextWithFields = getTextWithFields
	cls.getMathMl = getMathMl
	if origMove:
		cls.moveToCodepointOffset = moveToCodepointOffset
	_orig = (cls, origFields, origMathMl, origMove, ownMove)


def uninstall():
	global _orig
	if _orig is None:
		return
	cls, origFields, origMathMl, origMove, ownMove = _orig
	cls.getTextWithFields = origFields
	cls.getMathMl = origMathMl
	if ownMove:
		cls.moveToCodepointOffset = origMove
	elif origMove:
		del cls.moveToCodepointOffset
	_orig = None
	_cache.clear()
