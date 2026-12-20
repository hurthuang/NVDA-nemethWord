# nemethWord：soffice 的 app module（繼承 NVDA 內建的，只換 Writer 文件的 TextInfo）
# 讓 NVDA 用內建的數學支援（MathCAT）讀 LibreOffice Writer 裡的數學式：語音、點字、數學互動模式。
# 原本是 LibreOffice 數學式朗讀（libreofficeMath）附加元件，2026-12-17 併進 nemethWord；
# 設定「讀 LibreOffice 數學式」關掉時跟 NVDA 內建的一樣。
#
# 做法：Writer 文件在 NVDA 是 SymphonyDocument（CompoundDocument，tree interceptor，由內建 app module 的
# event_NVDAObject_init 指定），內嵌物件在文字裡變成 control field（角色是物件，NVDA 只念「物件」）。
# 這裡換成子類別：數學式的 field 角色改成 MATH，getMathMl 回 MathML。NVDA 的語音、點字、NVDA+Alt+M
# 碰到 MATH 的 field 都會來問 getMathMl。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.

from nvdaBuiltin.appModules.soffice import *  # noqa: F401,F403
from nvdaBuiltin.appModules import soffice as _builtin

import ctypes
import json
import os
import re
import subprocess
import sys
import threading
import time

import addonHandler
import api
import braille
import config
import controlTypes
import globalVars
import queueHandler
import textInfos
import ui
from logHandler import log

addonHandler.initTranslation()

MATH_CLSID = "078B7ABA-54FC-457F-8551-6147E776A997"
HELPER = os.path.join(
	os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "globalPlugins", "nemethWord", "lo_helper.py")


def _enabled():
	"""設定「讀 LibreOffice 數學式」（globalPlugins/nemethWord 登記，預設開）"""
	try:
		return bool(config.conf["nemethWord"]["readLibreOffice"])
	except Exception:
		return True

# LibreOffice 把 vec、harpoon 這些寫成組合字元，MathCAT 不認得；換成一般的箭頭
_ACCENTS = {
	"⃗": "→",  # vec →
	"⃑": "⇀",  # harpoon ⇀
	"⃖": "←",  # ←
	"⃡": "↔",  # ↔
	"⃐": "↼",  # ↼
}
_ACCENT_RE = re.compile(r"(<mo\b[^>]*>)\s*([%s])\s*(</mo>)" % "".join(_ACCENTS))
_XML_DECL_RE = re.compile(r"<\?xml[^>]*\?>\s*")

# 這些角色的物件才去查是不是數學式（其他的像段落、表格不用）
_CANDIDATE_ROLES = {
	controlTypes.Role.EMBEDDEDOBJECT,
	controlTypes.Role.GRAPHIC,
	controlTypes.Role.FRAME,
	controlTypes.Role.TEXTFRAME,
	controlTypes.Role.UNKNOWN,
}


def _fixMathMl(mml):
	mml = _XML_DECL_RE.sub("", mml)
	return _ACCENT_RE.sub(lambda m: m.group(1) + _ACCENTS[m.group(2)] + m.group(3), mml)


class _Uno(threading.Thread):
	"""跟 LibreOffice 要數學式，全部在這個背景執行緒做，主執行緒只讀 docs，要更新就 request()。
	- 不能在 NVDA 的主執行緒等 LibreOffice：LibreOffice 處理時也會等 NVDA（無障礙事件），兩邊互等（12-15 實測）
	- NVDA 自己連不上 LibreOffice 的 COM（UIAccess 權限，CreateObject 回「伺服器執行失敗」，12-15 實測），
	  改用 LibreOffice 內附的 Python 跑 helper/lo_helper.py（借 NVDA 的 comtypes），讀它輸出的 JSON"""

	def __init__(self):
		super().__init__(name="nemethWord LibreOffice", daemon=True)
		# 開著的文件：{文件標題去掉副檔名: (內嵌物件, 標題對照)}
		# - 內嵌物件 {名稱: 數學式的 MathML，不是數學式為 None}
		# - 物件有標題時，LibreOffice 給 NVDA 的名稱是標題、說明是 Description（12-15 實測）：
		#   {(標題, 說明): 名稱}，只收不重複的
		# NVDA 看到的文件名稱是「libreoffice-試驗 - LibreOffice 文件」，UNO 的文件標題是
		# 「libreoffice-試驗.odt」：去掉副檔名後當開頭比對
		self.docs = {}
		self._mml = {}  # (文件標題, 物件名稱, 公式) → MathML，helper 下次就不用再轉
		self._wake = threading.Event()
		self._stop = False
		self._last = 0
		self._reported = False  # 出錯只說一次
		self.pid = None  # NVDA 正在看的 LibreOffice（soffice.bin）的程序

	def request(self, pid=None):
		if pid:
			self.pid = pid
		self._wake.set()

	def stop(self):
		self._stop = True
		self._wake.set()

	def run(self):
		while True:
			self._wake.wait()
			if self._stop:
				return
			# 太密的要求併成一次
			wait = 0.3 - (time.time() - self._last)
			if wait > 0:
				time.sleep(wait)
			self._wake.clear()
			self._last = time.time()
			try:
				self._refresh()
			except Exception:
				log.warning("nemethWord LibreOffice: refresh", exc_info=True)

	def _programDir(self):
		"""LibreOffice 還在跑時回傳它的 program 資料夾；沒在跑回 None
		（沒在跑時連 com.sun.star.ServiceManager 會在背景開一個新的，不能連）"""
		if not self.pid:
			return None
		k32 = ctypes.windll.kernel32
		h = k32.OpenProcess(0x1000, False, self.pid)  # PROCESS_QUERY_LIMITED_INFORMATION
		if not h:
			return None
		try:
			code = ctypes.c_ulong()
			if not k32.GetExitCodeProcess(h, ctypes.byref(code)) or code.value != 259:  # STILL_ACTIVE
				return None
			buf = ctypes.create_unicode_buffer(32768)
			size = ctypes.c_ulong(len(buf))
			if not k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
				return None
			return os.path.dirname(buf.value)
		finally:
			k32.CloseHandle(h)

	def _report(self, msg, detail):
		log.warning("nemethWord LibreOffice: %s\n%s" % (msg, detail))
		if not self._reported:
			self._reported = True
			queueHandler.queueFunction(queueHandler.eventQueue, ui.message, msg)

	def _refresh(self):
		t = time.time()
		prog = self._programDir()
		if not prog:
			self.docs = {}
			return
		python = os.path.join(prog, "python.exe")
		if not os.path.isfile(python):
			self._report(_("Nemeth Math: the Python bundled with LibreOffice was not found; equations cannot be read."), python)
			return
		library = os.path.join(globalVars.appDir, "library.zip")
		known = [list(k) for k in self._mml]
		r = subprocess.run(
			[python, "-I", HELPER, library],
			input=json.dumps({"cmd": "list", "known": known}).encode("ascii"),
			capture_output=True,
			timeout=30,
			creationflags=subprocess.CREATE_NO_WINDOW,
		)
		if r.returncode != 0:
			err = r.stderr.decode("utf-8", "replace")[-3000:]
			lo = err.strip().splitlines()[-1] if err.strip() else ""
			nvda = "%d.%d" % sys.version_info[:2]
			if r.returncode == 3 and lo != nvda:
				# helper 載入 NVDA 的 comtypes 失敗，而且兩邊的 Python 版本不一樣
				self._report(
					_("Nemeth Math: LibreOffice's Python ({lo}) does not match NVDA's ({nvda}); equations cannot be read. "
					"Please check for a new version of this add-on.").format(lo=lo or "?", nvda=nvda),
					err,
				)
			else:
				self._report(_("Nemeth Math: could not read equations from LibreOffice; see the NVDA log for details."), err)
			return
		data = json.loads(r.stdout.decode("ascii"))
		if "docs" not in data:  # helper 出錯：{"ok": false, "error", "detail"}
			self._report(_("Nemeth Math: could not read equations from LibreOffice; see the NVDA log for details."), repr(data))
			return
		docs = {}
		cache = {}
		for title, objs in data["docs"].items():
			out = {}
			titles = {}
			for name, o in objs.items():
				if o["math"]:
					k = (title, name, o["formula"])
					mml = self._mml.get(k) if o.get("known") else _fixMathMl(o["mathml"])
					cache[k] = mml
					out[name] = mml
				else:
					out[name] = None
				if o["title"]:
					tk = (o["title"], o["desc"])
					titles[tk] = None if tk in titles else name
			docs[os.path.splitext(title)[0]] = (out, {k: v for k, v in titles.items() if v})
		self._mml = cache  # 只留還在的，關掉的文件、改掉的公式不留
		old = {(stem, name) for stem, entry in self.docs.items() for name, mml in entry[0].items() if mml}
		self.docs = docs
		if {(stem, name) for stem, entry in docs.items() for name, mml in entry[0].items() if mml} - old:
			# 剛插入的數學式：點字還是「embedded 物件1」，讀到了就叫點字重畫（12-16 實機測試）
			queueHandler.queueFunction(queueHandler.eventQueue, _updateBraille)
		log.debug("nemethWord LibreOffice: refresh %.3fs: %r" % (time.time() - t, {k: len(v[0]) for k, v in docs.items()}))

	def lookup(self, docName):
		"""NVDA 的文件名稱 → (文件, 內嵌物件, 標題對照)；只開一份時就是那份"""
		best = None
		for stem, entry in self.docs.items():
			if stem and docName.startswith(stem) and (best is None or len(stem) > len(best[0])):
				best = (stem,) + entry
		if best is None and len(self.docs) == 1:
			stem, entry = next(iter(self.docs.items()))
			best = (stem,) + entry
		return best


_uno = None  # AppModule 開始時建立


def _updateBraille():
	try:
		focus = api.getFocusObject()
		ti = getattr(focus, "treeInterceptor", None)
		if isinstance(ti, LibreOfficeMathDocument):
			braille.handler.handleUpdate(ti)
	except Exception:
		log.debugWarning("nemethWord LibreOffice: braille update", exc_info=True)


class LibreOfficeMathTextInfo(_builtin.SymphonyDocumentTextInfo):
	def _getControlFieldForObject(self, obj, ignoreEditableText=True):
		field = super()._getControlFieldForObject(obj, ignoreEditableText=ignoreEditableText)
		if not field or obj.role not in _CANDIDATE_ROLES or not _enabled():
			return field
		_startUno()
		root = self.obj.rootNVDAObject
		name = obj.name
		found = _uno.lookup(root.name or "")
		if found:
			stem, objs, titles = found
			if name not in objs:
				name = titles.get((name, obj.description or ""), name)
		if not found or name not in found[1]:
			# 還不知道（剛插入、還沒抓過）：這次照舊，叫背景抓，下次就有
			_uno.request(root.processID)
			return field
		if found[1][name] is not None:
			field["role"] = controlTypes.Role.MATH
			field["roleText"] = None
			field["libreofficeMath"] = (found[0], name)
		return field

	def getTextWithFields(self, formatConfig=None):
		# - CompoundDocument 把內嵌物件的名稱放進 content（「物件1」），點字有 content 就只顯示 content、
		#   不會去要數學式的點字（braille/regions/properties.py）：數學式拿掉 content
		# - 點字把一行分三段（游標前、游標、游標後）來要，後兩段只顯示有 _startOfNode 的 field
		#   （braille/regions/textInfo.py），CompoundDocument 沒設：數學式在游標後就不顯示（12-15 實測）。
		#   數學式只佔一個字元，哪一段有它就有它的開頭，一律設
		# - 物件本身的字元 U+FFFC 點字表轉不了，會顯示成一串跳脫碼：換成空格（長度不變，游標位置照算）
		# 下面照 compoundDocuments.TreeCompoundTextInfo.getTextWithFields（NVDA 2026.1）改寫，另外修：
		# - 內嵌物件的序號 embedIndex 跨段落沒有重算（_getFirstEmbedIndex 只算這一段），讀出全部跨段落時
		#   第二段會要錯物件、拿到 None 而出錯（12-15 實測 sayAll）：每一段重算
		# - 拿不到物件時略過（照一般文字，空格佔位，長度不變）
		# 設定關掉「讀 LibreOffice 數學式」時完全照內建
		if not _enabled():
			return super().getTextWithFields(formatConfig)
		fields = []
		rootObj = self.obj.rootNVDAObject
		obj = self._startObj
		while obj and obj != rootObj:
			field = self._getControlFieldForObject(obj)
			if field:
				fields.insert(0, textInfos.FieldCommand("controlStart", field))
			obj = obj.parent
		for ti in self._getTextInfos():
			embedIndex = None
			for item in ti._iterTextWithEmbeddedObjects(True, formatConfig=formatConfig):
				if not isinstance(item, int):  # str 或 FieldCommand
					fields.append(item)
					continue
				embedIndex = self._getFirstEmbedIndex(ti) if embedIndex is None else embedIndex + 1
				child = ti.obj.getChild(embedIndex)
				field = self._getControlFieldForObject(child, ignoreEditableText=False) if child else None
				if field is None:
					fields.append(" ")
					continue
				if field.get("libreofficeMath"):
					field["_startOfNode"] = True
					field["_endOfNode"] = True
					text = " "
				else:
					# 不是數學式（或剛插入、還沒讀到）：點字顯示名稱；物件字元 U+FFFC 點字表轉不了、
					# 會變成一串跳脫碼，同數學式換成空格
					field["content"] = child.name
					text = " "
				fields.extend((
					textInfos.FieldCommand("controlStart", field),
					text,
					textInfos.FieldCommand("controlEnd", None),
				))
		return fields

	def getMathMl(self, field):
		key = field.get("libreofficeMath")
		entry = _uno.docs.get(key[0]) if (key and _uno) else None
		mml = entry[0].get(key[1]) if entry else None
		if not mml:
			raise LookupError
		return mml


def _caretOffset(obj):
	try:
		return obj.IAccessibleTextObject.caretOffset
	except Exception:
		return None


class LibreOfficeMathDocument(_builtin.SymphonyDocument):
	TextInfo = LibreOfficeMathTextInfo

	def _get_caretObject(self):
		# CompoundDocument 用最後一次的焦點物件當游標所在的段落。游標移到聯立方程式這類比較高的數學式那一行時，
		# LibreOffice 會送出指向別段的焦點，點字就一直顯示那一段（12-16 實測：顯示第一段的三角形全等，
		# 念的那次是對的）。那一段沒有游標時，在同一層的段落裡找有游標的
		obj = super()._get_caretObject()
		offset = _caretOffset(obj) if obj else None
		if offset is None or offset >= 0:
			return obj
		parent = obj.parent
		try:
			for sib in (parent.children if parent else []):
				o = _caretOffset(sib)
				if o is not None and o >= 0:
					log.debug("nemethWord LibreOffice: caret object %r -> %r" % (obj, sib))
					return sib
		except Exception:
			log.debugWarning("nemethWord LibreOffice: caret object search failed", exc_info=True)
		return obj

	def makeTextInfo(self, position):
		# 點字（braille TextInfoRegion._getSelection）要選取範圍失敗時退回文件開頭（POSITION_FIRST），
		# 點字就一直顯示第一段（12-16 實測：游標在聯立方程式那幾行時點字是第一段的三角形全等）：
		# 選取範圍拿不到時改用游標
		try:
			return super().makeTextInfo(position)
		except Exception:
			if position != textInfos.POSITION_SELECTION:
				raise
			log.debugWarning("nemethWord LibreOffice: selection failed, using caret", exc_info=True)
			return super().makeTextInfo(textInfos.POSITION_CARET)

	def event_treeInterceptor_gainFocus(self):
		# 進到文件時更新（換了文件、改過數學式）
		if _enabled():
			_startUno()
			_uno.request(self.rootNVDAObject.processID)
		super().event_treeInterceptor_gainFocus()


def _startUno():
	"""背景執行緒還沒開（或設定剛打開）就開"""
	global _uno
	if _uno is None or not _uno.is_alive():
		_uno = _Uno()
		_uno.start()


class AppModule(_builtin.AppModule):
	def __init__(self, *args, **kwargs):
		super().__init__(*args, **kwargs)
		if _enabled():
			_startUno()

	def terminate(self):
		global _uno
		if _uno is not None:
			_uno.stop()
			_uno = None
		super().terminate()

	def event_NVDAObject_init(self, obj):
		# 內建的判斷：Writer 文件（有說明的 DOCUMENT／TEXTFRAME），會把說明清掉、指定 SymphonyDocument
		isDoc = (
			obj.windowClassName in ("SALTMPSUBFRAME", "SALFRAME")
			and obj.role in (controlTypes.Role.DOCUMENT, controlTypes.Role.TEXTFRAME)
			and obj.description
		)
		super().event_NVDAObject_init(obj)
		if isDoc:
			# 設定關著也換上（每次讀都看設定，已經開著的文件切換設定馬上生效；關著時照內建）
			obj.treeInterceptorClass = LibreOfficeMathDocument
			if _enabled():
				_startUno()
				_uno.request(self.processID)
