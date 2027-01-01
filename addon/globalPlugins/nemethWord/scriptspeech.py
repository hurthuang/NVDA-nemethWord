# 用「上標」「下標」格式打的次方、單位、化學式（x²、cm²、CO₂）：NVDA 念的時候換成念法（規則在 superscript.py）。
# 只改語音：getTextWithFields 只在 speech.getTextInfoSpeech 用的時候才換，點字還是原本的字。
# 大字顯示附加元件從念的字串（ScriptText.spans）、TextInfo.withScripts 知道原本的樣子，照排版畫。

import config
from logHandler import log

from . import superscript


class ScriptText(str):
	"""念法；spans：[(從第幾個字, 到第幾個字, 原本的樣子)]。NVDA 會把連續的字加在一起，位置要跟著加"""

	def __new__(cls, text, spans):
		self = super().__new__(cls, text)
		self.spans = list(spans)
		return self

	def __add__(self, other):
		n = len(self)
		return ScriptText(str.__add__(self, other), self.spans + [(a + n, b + n, p) for a, b, p in getattr(other, "spans", ())])

	def __radd__(self, other):
		n = len(other)
		return ScriptText(str.__add__(str(other), str(self)), list(getattr(other, "spans", ())) + [(a + n, b + n, p) for a, b, p in self.spans])


def _wordRange(info):
	"""TextInfo → Word 的同一個範圍；不是 Word 文件是 None"""
	word = getattr(info.obj, "WinwordWindowObject", None)
	rng = getattr(info, "_rangeObj", None)
	if word is None or rng is None:
		return None
	if getattr(info.obj, "UIATextPattern", None) is None:
		return rng  # 物件模型：就是 Word 的 Range
	import UIAHandler

	start, end = UIAHandler.TextPatternRangeEndpoint_Start, UIAHandler.TextPatternRangeEndpoint_End
	begin = rng.CompareEndpoints(start, info.obj.UIATextPattern.DocumentRange, start)
	length = -rng.CompareEndpoints(start, rng, end)
	return word.Document.Range(begin, begin + length) if length > 0 else None


def withScripts(info, text, spans=()):
	"""給大字顯示用：這個範圍的字是 text（數學式已經換成念法，位置在 spans）→ (字, spans, where)；沒有上下標是 None"""
	rng = _wordRange(info) if text else None
	return superscript.forRange(rng, text, spans) if rng is not None else None


def spoken(info, items):
	"""getTextWithFields 的結果：上標、下標換成念法"""
	import controlTypes

	text, parts, maths, depth = "", [], [], 0  # parts：(第幾項, 從第幾個字, 到第幾個字)
	for k, i in enumerate(items):
		command = getattr(i, "command", "")
		if depth:
			depth += {"controlStart": 1, "controlEnd": -1}.get(command, 0)
		elif isinstance(i, str):
			parts.append((k, len(text), len(text) + len(i)))
			text += i
		elif command == "controlStart" and i.field.get("role") == controlTypes.Role.MATH:
			maths.append((len(text), len(text) + 1, ""))
			text += "\ufffc"
			depth = 1
	if not text.strip("\ufffc\r\n\t "):
		return items
	got = withScripts(info, text, maths)
	if not got:
		return items
	said, spans, where = got
	out = list(items)
	for k, a, b in parts:
		p = [n for n, w in enumerate(where) if a <= w < b]
		if not p:
			out[k] = ""
			continue
		p, q = p[0], p[-1] + 1
		mine = [(x - p, y - p, s) for x, y, s in spans if isinstance(s, tuple) and p <= x < q]
		out[k] = ScriptText(said[p:q], mine) if mine else said[p:q]
	return [i for i in out if not (isinstance(i, str) and i == "")]


_state = {}


def install():
	if _state:
		return
	import speech
	from speech import speech as inner
	from NVDAObjects.UIA import wordDocument
	from NVDAObjects.window import winword

	modules = [m for m in (inner, speech) if hasattr(m, "getTextInfoSpeech")]
	orig = inner.getTextInfoSpeech
	classes = (wordDocument.WordDocumentTextInfo, winword.WordDocumentTextInfo)
	state = {"modules": modules, "orig": orig, "classes": classes, "failed": False}

	def getTextInfoSpeech(info, *args, **kwargs):
		mine = _state.get("wrapper") is getTextInfoSpeech and isinstance(info, classes)
		if mine and not config.conf["documentFormatting"].get("reportSuperscriptsAndSubscripts"):
			get = info.getTextWithFields

			def changed(*a, **k):
				items = get(*a, **k)
				try:
					return spoken(info, items)
				except Exception:
					if not state["failed"]:
						state["failed"] = True
						log.warning("nemethWord: cannot read superscripts", exc_info=True)
					return items

			info.getTextWithFields = changed
		try:
			yield from orig(info, *args, **kwargs)
		finally:
			info.__dict__.pop("getTextWithFields", None)

	state["wrapper"] = getTextInfoSpeech
	for m in modules:
		m.getTextInfoSpeech = getTextInfoSpeech
	for cls in classes:
		cls.withScripts = withScripts
	_state.update(state)


def uninstall():
	"""別的附加元件後來又包了一層時拿不掉，wrapper 看到 _state 空了就直接轉交"""
	if not _state:
		return
	for m in _state["modules"]:
		if m.getTextInfoSpeech is _state["wrapper"]:
			m.getTextInfoSpeech = _state["orig"]
	for cls in _state["classes"]:
		if "withScripts" in cls.__dict__:
			del cls.withScripts
	_state.clear()
	superscript._cache.clear()
