# nemethWord：LibreOffice Writer 插入、修改數學式
#
# LaTeX → MathML（NVDA 內附的 latex2mathml）→ lo_helper.py（用 LibreOffice 內附的 Python 執行）
# 用 LibreOffice 自己的 MathML 匯入轉成 StarMath、插在游標處或換掉游標所在的數學式（一個復原步驟）。
# 平常讀 LibreOffice 的數學式交給另一個附加元件 libreofficeMath（LibreOffice Math Reader）。
#
# 不能在 NVDA 的主執行緒等 LibreOffice（LibreOffice 處理時也會等 NVDA，兩邊互等），helper 在背景執行緒跑。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.

import ctypes
import json
import os
import re
import subprocess
import sys
import threading

import controlTypes
import globalVars
import textInfos
import wx
from logHandler import log

try:
	import addonHandler

	addonHandler.initTranslation()
except ImportError:  # 不在 NVDA 裡（tools 的測試）
	def _(s):
		return s

	def pgettext(context, s):
		return s

HELPER = os.path.join(os.path.dirname(os.path.abspath(__file__)), "lo_helper.py")
_XML_DECL_RE = re.compile(r"<\?xml[^>]*\?>\s*")
# LibreOffice 把 vec、harpoon 這些寫成組合字元，MathCAT 不認得；換成一般的箭頭（同 libreofficeMath）
_ACCENTS = {
	"\u20d7": "\u2192",
	"\u20d1": "\u21c0",
	"\u20d6": "\u2190",
	"\u20e1": "\u2194",
	"\u20d0": "\u21bc",
}
_ACCENT_RE = re.compile(r"(<mo\b[^>]*>)\s*([%s])\s*(</mo>)" % "".join(_ACCENTS))


def inWriter(focus):
	"""焦點在 LibreOffice 的文字文件裡（Writer 文件是 SymphonyDocument 這個 tree interceptor）"""
	app = getattr(focus, "appModule", None)
	if not app or app.appName != "soffice":
		return False
	ti = getattr(focus, "treeInterceptor", None)
	return ti is not None and type(ti).__name__ in ("SymphonyDocument", "LibreOfficeMathDocument")


def documentName(focus):
	ti = getattr(focus, "treeInterceptor", None)
	try:
		return ti.rootNVDAObject.name if ti else None
	except Exception:
		return None


def _sameLine(caret, prev):
	"""左邊那個字跟游標在同一行：游標在行首時往左會跑到上一行行尾（上一行最後是數學式時，
	在下一行按快速鍵變成修改它，2026-12-16 使用者回報）"""
	for unit in (textInfos.UNIT_LINE, textInfos.UNIT_PARAGRAPH):
		try:
			line = caret.copy()
			line.expand(unit)
			return prev.compareEndPoints(line, "startToStart") >= 0
		except Exception:
			continue
	return True


def formulaAtCaret(focus):
	"""游標所在（或緊接在左邊）的內嵌物件：{"name": 無障礙名稱, "desc": 無障礙說明}；沒有回 None。
	裝了 libreofficeMath 時數學式的欄位帶著 UNO 的物件名稱；沒裝時是物件欄位，名稱在 content
	（物件有標題時是標題，lo_helper 會用（標題, 說明）找）"""
	ti = getattr(focus, "treeInterceptor", None)
	if ti is None:
		return None
	caret = ti.makeTextInfo(textInfos.POSITION_CARET)
	cands = []
	here = caret.copy()
	here.expand(textInfos.UNIT_CHARACTER)
	cands.append(here)
	prev = caret.copy()
	if prev.move(textInfos.UNIT_CHARACTER, -1) and _sameLine(caret, prev):
		prev.expand(textInfos.UNIT_CHARACTER)
		cands.append(prev)
	for info in cands:
		for item in info.getTextWithFields():
			if not (isinstance(item, textInfos.FieldCommand) and item.command == "controlStart" and item.field):
				continue
			f = item.field
			key = f.get("libreofficeMath")
			if key:
				return {"name": key[1]}
			if f.get("role") == controlTypes.Role.EMBEDDEDOBJECT and f.get("content"):
				return {"name": f.get("content"), "desc": f.get("description") or ""}
	return None


def programDir(pid):
	"""LibreOffice（soffice.bin）還在跑時回傳它的 program 資料夾"""
	k32 = ctypes.windll.kernel32
	h = k32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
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


def latexToMathMl(latex):
	from latex2mathml.converter import convert

	return convert(latex)


def fixMathMl(mml):
	mml = _XML_DECL_RE.sub("", mml)
	return _ACCENT_RE.sub(lambda m: m.group(1) + _ACCENTS[m.group(2)] + m.group(3), mml)


class Failed(Exception):
	"""給學生聽的原因"""


def _run(pid, request):
	prog = programDir(pid)
	if not prog:
		raise Failed(_("LibreOffice not found"))
	python = os.path.join(prog, "python.exe")
	if not os.path.isfile(python):
		raise Failed(_("The Python bundled with LibreOffice was not found"))
	r = subprocess.run(
		[python, "-I", HELPER, os.path.join(globalVars.appDir, "library.zip")],
		input=json.dumps(request).encode("ascii"),
		capture_output=True,
		timeout=30,
		creationflags=subprocess.CREATE_NO_WINDOW,
	)
	if r.returncode != 0:
		err = r.stderr.decode("utf-8", "replace")[-3000:]
		log.warning("nemethWord: LibreOffice helper exit %s:\n%s" % (r.returncode, err))
		lo = err.strip().splitlines()[-1] if err.strip() else ""
		nvda = "%d.%d" % sys.version_info[:2]
		if r.returncode == 3 and lo != nvda:
			raise Failed(_("LibreOffice's Python (%s) does not match NVDA's (%s)") % (lo or "?", nvda))
		raise Failed(_("The LibreOffice helper failed"))
	out = json.loads(r.stdout.decode("ascii"))
	if not out.get("ok"):
		log.info("nemethWord: LibreOffice helper failed: %r" % out)
		err = out.get("error")
		if err in ("notmath", "obj"):
			raise NotFormula(err)
		if err == "doc":
			raise Failed(_("The original document was not found"))
		raise Failed(_("LibreOffice did not turn it into an equation"))
	return out


def documentFile(pid, docName):
	"""文件的檔案路徑（回報問題附上文件用）：{"path": 路徑或 None（還沒存檔）, "title", "modified"}"""
	out = _run(pid, {"cmd": "url", "doc": docName})
	url = out.get("url") or ""
	path = None
	if url.startswith("file:"):
		from urllib.parse import urlparse
		from urllib.request import url2pathname

		path = url2pathname(urlparse(url).path)
	return {"path": path, "title": out.get("title") or docName, "modified": out.get("modified")}


class NotFormula(Exception):
	"""游標旁的物件不是數學式（圖片、圖表），或找不到"""


def request(pid, req, callback, latex=None):
	"""在背景跑 lo_helper（cmd：insert、read、replace，見 lo_helper.py）；latex 有給就先轉成 MathML。
	做完在主執行緒呼叫 callback(結果或 None, 失敗原因或 None)；物件不是數學式時原因是 NotFormula"""

	def work():
		try:
			if latex is not None:
				req["mathml"] = latexToMathMl(latex)
			if req.get("cmd") in ("insert", "replace"):
				# 復原清單裡的名稱（lo_helper 在 NVDA 外面跑，沒有翻譯）
				req["undo"] = _("Edit equation") if req["cmd"] == "replace" else _("Insert equation")
			out = _run(pid, req)
			out["mathml"] = fixMathMl(out["mathml"])
			wx.CallAfter(callback, out, None)
		except NotFormula as e:
			wx.CallAfter(callback, None, e)
		except Failed as e:
			wx.CallAfter(callback, None, str(e))
		except Exception as e:
			log.exception("nemethWord: LibreOffice %s %r" % (req.get("cmd"), latex))
			wx.CallAfter(callback, None, _("LibreOffice error (%s)") % type(e).__name__)

	threading.Thread(target=work, name="nemethWord-libreoffice", daemon=True).start()
