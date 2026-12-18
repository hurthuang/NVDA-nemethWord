# 讀 Word 文件裡的 MathType 算式（原本是 MathType 數學式朗讀附加元件，2026-12-17 併進來）
#
# NVDA 是 64 位元，內建的 mathType 模組要載入 32 位元的 MT6.dll，載不進來，
# 所以 MathType 物件只念「數學」念不出內容。這裡換掉 mathType 模組：
# 從 Word 拿到物件的 OLE 資料（WordOpenXML 裡的 oleObject.bin），
# 自己讀「Equation Native」裡的 MTEF，轉成 MathML，交給 NVDA 的 MathCAT 念、出點字。
# 不需要 MathType 程式。Word 走 UIA 時另外處理（uiaword.py）。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import base64
import re
import sys
import time
import types

from logHandler import log

from .mtconv import cfb, tomathml

_PART = re.compile(
	r'<pkg:part pkg:name="/word/embeddings/[^"]+"[^>]*>\s*<pkg:binaryData>(.*?)</pkg:binaryData>',
	re.S,
)


def equationNative(oleFormat):
	"""Word 的 OLEFormat → MathType 物件的 Equation Native 資料"""
	xml = oleFormat.Parent.Range.WordOpenXML
	for m in _PART.finditer(xml):
		data = base64.b64decode(re.sub(r"\s", "", m.group(1)))
		native = cfb.read_streams(data).get("Equation Native")
		if native:
			return native
	raise LookupError("no Equation Native")


def getMathMl(oleFormat, runForConversion=True):
	"""跟 NVDA 內建 mathType.getMathMl 一樣的介面（winword.py 會呼叫）"""
	t = time.perf_counter()
	native = equationNative(oleFormat)
	mathMl = tomathml.fromEquationNative(native)
	log.debug("nemethWord MathType: %d bytes, %.0f ms" % (len(native), (time.perf_counter() - t) * 1000))
	return mathMl


def _module():
	mod = types.ModuleType("mathType")
	mod.__doc__ = "MathType reader (nemethWord add-on): no MT6.dll needed."
	mod.getMathMl = getMathMl
	mod.mathTypeReader = True
	return mod


_state = None  # (原本的 mathType 模組, UIA 復原函式)


def install():
	"""換掉 mathType 模組（Word 物件模型路線）、patch UIA Word（UIA 路線）"""
	global _state
	if _state is not None:
		return
	old = sys.modules.get("mathType")
	sys.modules["mathType"] = _module()
	unpatch = None
	try:
		from . import uiaword

		unpatch = uiaword.patch(getMathMl)
	except Exception:
		log.exception("nemethWord: MathType UIA Word support")
	_state = (old, unpatch)


def uninstall():
	global _state
	if _state is None:
		return
	old, unpatch = _state
	_state = None
	if unpatch:
		try:
			unpatch()
		except Exception:
			log.exception("nemethWord: MathType UIA unpatch")
	cur = sys.modules.get("mathType")
	if getattr(cur, "mathTypeReader", False):
		if old is not None:
			sys.modules["mathType"] = old
		else:
			del sys.modules["mathType"]


def installed():
	return _state is not None
