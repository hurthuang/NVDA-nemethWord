# Nemeth 數學式：回報問題
# NVDA 選單 → 工具 →「Nemeth 數學式：回報問題」（或自己在輸入手勢設快速鍵）：
# 寫一兩句發生什麼事，在桌面產生一個 zip（版本資訊、nvda.log 裡跟 nemethWord 有關的部分和錯誤，
# 勾選時附上目前的文件），並複製到剪貼簿，可以直接在 LINE 或 Email 貼上傳給老師。
# 只取 log 裡相關的幾類，不放整份（念過的其他文件內容不要一起送出去）；文件預設不附（可能有個資、考卷）。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import ctypes
import datetime
import glob
import os
import re
import shutil
import sys
import tempfile
import threading
import winreg
import zipfile

import wx

import addonHandler
import config
import globalVars
import gui
import mathPres
import ui
import versionInfo
from logHandler import log

TITLE = "Nemeth 數學式：回報問題"

# nvda.log 一筆的開頭：「INFO - external:globalPlugins.nemethWord… (07:15:00.374) - MainThread (24936):」
_ENTRY_RE = re.compile(r"^(DEBUG|IO|INFO|DEBUGWARNING|WARNING|ERROR|CRITICAL) - (\S+) \(")
_KEYWORDS = ("nemethWord", "soffice", "mathtype", "mathType", "MathType", "mathPres", "MathCAT", "mathcat")
_MAX_ENTRIES = 600  # 每份 log 最多留最後幾筆


def _logEntries(path):
	"""把 nvda.log 切成一筆一筆（開頭那行＋後面的內容）"""
	entries = []
	try:
		with open(path, encoding="utf-8", errors="replace") as f:
			cur = None
			for line in f:
				m = _ENTRY_RE.match(line)
				if m:
					if cur:
						entries.append(cur)
					cur = [m.group(1), m.group(2), [line]]
				elif cur:
					cur[2].append(line)
			if cur:
				entries.append(cur)
	except OSError:
		return None
	return entries


def _keep(level, module, text):
	"""留哪些：nemethWord 與數學相關的、警告和錯誤、NVDA 啟動時的版本資訊。
	不留 DEBUG／IO（IO 會記念出來的話，可能有其他文件的內容）"""
	if level in ("DEBUG", "IO", "DEBUGWARNING"):
		return False
	if level in ("WARNING", "ERROR", "CRITICAL"):
		return True
	if module in ("__main__", "core") or module.startswith("core."):
		return True
	return any(k in module or k in text for k in _KEYWORDS)


def filteredLog(path):
	entries = _logEntries(path)
	if entries is None:
		return "（讀不到 %s）\n" % path
	kept = ["".join(lines) for level, module, lines in entries if _keep(level, module, "".join(lines))]
	skipped = len(kept) - _MAX_ENTRIES
	kept = kept[-_MAX_ENTRIES:]
	head = "# %s：共 %d 筆，留下 %d 筆%s\n\n" % (
		os.path.basename(path), len(entries), len(kept), "（前面還有 %d 筆略過）" % skipped if skipped > 0 else "")
	return head + "".join(kept)


def _logPaths():
	cur = getattr(globalVars.appArgs, "logFileName", None) or os.path.join(tempfile.gettempdir(), "nvda.log")
	old = os.path.join(os.path.dirname(cur), "nvda-old.log")
	return [p for p in (cur, old) if os.path.isfile(p)]


# ── 版本資訊 ──
def _regValue(root, key, name=""):
	for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
		try:
			with winreg.OpenKey(root, key, 0, winreg.KEY_READ | view) as k:
				return winreg.QueryValueEx(k, name)[0]
		except OSError:
			continue
	return None


def _appPath(exe):
	for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
		p = _regValue(root, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\%s" % exe)
		if p:
			return p.strip('"')
	return None


def fileVersion(path):
	"""exe 的檔案版本（例 16.0.17932.21216）"""
	try:
		ver = ctypes.windll.version
		size = ver.GetFileVersionInfoSizeW(path, None)
		if not size:
			return None
		buf = ctypes.create_string_buffer(size)
		if not ver.GetFileVersionInfoW(path, 0, size, buf):
			return None
		p = ctypes.c_void_p()
		n = ctypes.c_uint()
		if not ver.VerQueryValueW(buf, "\\", ctypes.byref(p), ctypes.byref(n)) or not p.value:
			return None
		# VS_FIXEDFILEINFO：dwSignature, dwStrucVersion, dwFileVersionMS, dwFileVersionLS, …
		ms, ls = ctypes.cast(p, ctypes.POINTER(ctypes.c_uint32 * 4)).contents[2:4]
		return "%d.%d.%d.%d" % (ms >> 16, ms & 0xFFFF, ls >> 16, ls & 0xFFFF)
	except Exception:
		return None


def wordInfo():
	path = _appPath("Winword.exe")
	if not path:
		return "沒有找到"
	parts = [fileVersion(path) or "?"]
	c2r = r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
	product = _regValue(winreg.HKEY_LOCAL_MACHINE, c2r, "ProductReleaseIds")
	if product:
		parts.append("產品 %s" % product)
	platform = _regValue(winreg.HKEY_LOCAL_MACHINE, c2r, "Platform")
	if platform:
		parts.append(platform)
	return "，".join(parts)


def libreOfficeInfo():
	path = _appPath("soffice.exe")
	if not path:
		return "沒有找到"
	prog = os.path.dirname(path)
	version = None
	try:
		with open(os.path.join(prog, "version.ini"), encoding="utf-8", errors="replace") as f:
			for line in f:
				if line.startswith("MsiProductVersion="):
					version = line.split("=", 1)[1].strip()
	except OSError:
		pass
	pythons = [os.path.basename(p) for p in glob.glob(os.path.join(prog, "python-core-*"))]
	return "%s，內附 Python：%s（NVDA 是 %d.%d）" % (
		version or fileVersion(path) or "?", "、".join(pythons) or "沒有找到", *sys.version_info[:2])


def _section(sec, depth=0):
	"""config 的一節（含子節）寫成文字"""
	lines = []
	try:
		for k in sec:
			v = sec[k]
			if hasattr(v, "keys"):
				lines.append("%s[%s]" % ("  " * depth, k))
				lines.extend(_section(v, depth + 1))
			else:
				lines.append("%s%s = %r" % ("  " * depth, k, v))
	except Exception as e:
		lines.append("%s（讀不到：%s）" % ("  " * depth, e))
	return lines


def _name(obj):
	return "%s.%s" % (type(obj).__module__, type(obj).__name__) if obj is not None else "沒有"


def wordCommandsText():
	"""這台 Word 認不認得附加元件用到的特殊 LaTeX 指令：平常插入時記下的；做過完整檢查的話附上結果"""
	from . import selftest, wordMath

	lines = ["[Word 數學指令]"]
	support = dict(getattr(wordMath, "_support", {}) or {})
	if support:
		ok = sorted(c for c, v in support.items() if v)
		bad = sorted(c for c, v in support.items() if v is False)
		lines.append("  這次開 NVDA 後用到時記下的：認得 %s；不認得（改用備用做法）%s" % (
			" ".join("\\" + c for c in ok) or "沒有", " ".join("\\" + c for c in bad) or "沒有"))
	else:
		lines.append("  這次開 NVDA 後還沒用到需要試的指令")
	result = getattr(selftest, "lastResult", None)
	if result:
		lines.append("  完整檢查（輸入手勢裡的「檢查這台 Word 認得哪些數學指令」）：")
		lines.extend("    " + l for l in result.splitlines())
	return lines


def versionText():
	from . import settings

	lines = []
	addon = addonHandler.getCodeAddon()
	lines.append("附加元件：%s %s" % (addon.name, addon.version))
	lines.append("NVDA：%s（Python %s，%d 位元）" % (
		versionInfo.version, sys.version.split()[0], 64 if sys.maxsize > 2**32 else 32))
	try:
		import winVersion

		lines.append("Windows：%s" % winVersion.getWinVer())
	except Exception:
		pass
	lines.append("Word：%s" % wordInfo())
	lines.append("LibreOffice：%s" % libreOfficeInfo())
	try:
		import braille

		lines.append("點字顯示器：%s，點字表：%s" % (
			braille.handler.display.name, config.conf["braille"]["translationTable"]))
	except Exception:
		pass
	lines.append("數學：語音 %s，點字 %s，互動 %s" % (
		_name(mathPres.speechProvider), _name(mathPres.brailleProvider), _name(mathPres.interactionProvider)))
	try:
		lines.append("Word 使用 UI Automation：%s" % config.conf["UIA"]["allowInMSWord"])
	except Exception:
		pass
	try:
		from . import mathtype

		lines.append("設定：讀 MathType %s（使用中 %s），讀 LibreOffice %s" % (
			settings.get("readMathType"), mathtype.installed(), settings.get("readLibreOffice")))
	except Exception:
		pass
	try:
		running = sorted("%s %s" % (a.name, a.version) for a in addonHandler.getRunningAddons())
		lines.append("執行中的附加元件：%s" % "、".join(running))
	except Exception:
		pass
	lines.append("")
	try:
		lines.extend(wordCommandsText())
	except Exception as e:
		lines.append("[Word 數學指令]（讀不到：%s）" % e)
	try:
		lines.append("")
		lines.append("[math]（MathCAT 設定）")
		lines.extend(_section(config.conf["math"], 1))
	except Exception:
		pass
	return "\n".join(lines)


# ── 目前的文件 ──
def wordDocument(app):
	"""Word 目前的文件：(路徑或 None, 說明)"""
	try:
		doc = app.ActiveDocument
		name = doc.Name
		if not doc.Path:
			return None, "%s（還沒存檔，不能附上）" % name
		note = "" if doc.Saved else "，有還沒存檔的修改，附上的是上次存檔的內容"
		return doc.FullName, "%s%s" % (name, note)
	except Exception:
		log.debugWarning("nemethWord report: Word document", exc_info=True)
		return None, None


def _desktop():
	buf = ctypes.create_unicode_buffer(260)
	if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0 and buf.value:  # CSIDL_DESKTOPDIRECTORY
		return buf.value
	return os.path.join(os.path.expanduser("~"), "Desktop")


def build(description, docPath, docNote, where):
	"""產生 zip，回傳路徑。where 是按下回報時焦點在哪裡"""
	now = datetime.datetime.now()
	out = os.path.join(_desktop(), "Nemeth數學式回報-%s.zip" % now.strftime("%m%d-%H%M"))
	n = 2
	while os.path.exists(out):
		out = os.path.join(_desktop(), "Nemeth數學式回報-%s-%d.zip" % (now.strftime("%m%d-%H%M"), n))
		n += 1
	text = [
		"Nemeth 數學式 問題回報",
		"時間：%s" % now.strftime("%Y-%m-%d %H:%M"),
		"按下回報時在：%s" % (where or "?"),
		"",
		"發生什麼事：",
		description.strip() or "（沒寫）",
		"",
		"== 版本與設定 ==",
		versionText(),
		"",
		"== 目前的文件 ==",
		docNote or "（沒有偵測到 Word 或 LibreOffice 文件）",
	]
	attach = None
	if docPath:
		attach = docPath
		text.append("已附上" if os.path.isfile(docPath) else "要附上但找不到檔案：%s" % docPath)
	else:
		text.append("沒有附上")
	with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
		z.writestr("回報.txt", "\n".join(text).replace("\n", "\r\n").encode("utf-8-sig"))
		for p in _logPaths():
			z.writestr(os.path.basename(p).replace(".log", "-相關.txt"), filteredLog(p).encode("utf-8-sig"))
		if attach and os.path.isfile(attach):
			# Word 開著的檔案通常還能讀；讀不到就先複製一份再放
			try:
				z.write(attach, "文件/" + os.path.basename(attach))
			except OSError:
				tmp = os.path.join(tempfile.gettempdir(), "nemethWord-report-" + os.path.basename(attach))
				shutil.copyfile(attach, tmp)
				z.write(tmp, "文件/" + os.path.basename(attach))
				os.remove(tmp)
	return out


def copyFileToClipboard(path):
	"""把檔案放進剪貼簿（像在檔案總管按複製），LINE、Email 可以直接貼上"""
	data = wx.FileDataObject()
	data.AddFile(path)
	if not wx.TheClipboard.Open():
		return False
	try:
		return wx.TheClipboard.SetData(data)
	finally:
		wx.TheClipboard.Close()


class ReportDialog(wx.Dialog):
	def __init__(self, parent, docLabel, canAttach):
		super().__init__(parent, title=TITLE)
		box = wx.BoxSizer(wx.VERTICAL)
		box.Add(wx.StaticText(self, label="發生什麼事？剛剛做了什麼、哪裡不對（可以不寫）"), 0, wx.ALL, 8)
		self.text = wx.TextCtrl(self, style=wx.TE_MULTILINE, size=(480, 120))
		box.Add(self.text, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)
		self.attach = wx.CheckBox(self, label="附上目前的文件：%s" % docLabel if docLabel else "附上目前的文件（沒有偵測到文件）")
		self.attach.Enable(bool(canAttach))
		box.Add(self.attach, 0, wx.ALL, 8)
		box.Add(wx.StaticText(self, label="會在桌面產生一個回報檔並複製起來，可以直接在 LINE 或 Email 貼上傳給老師。"),
			0, wx.LEFT | wx.RIGHT, 8)
		box.Add(self.CreateButtonSizer(wx.OK | wx.CANCEL), 0, wx.ALL | wx.ALIGN_RIGHT, 8)
		self.SetSizerAndFit(box)
		self.text.SetFocus()
		self.CentreOnScreen()


def run(focusInfo):
	"""focusInfo：{"where": 說明, "doc": 路徑或 None, "docLabel": 顯示的名稱, "lo": (pid, 文件名稱) 或 None}"""
	docPath = focusInfo.get("doc")
	docLabel = focusInfo.get("docLabel")
	lo = focusInfo.get("lo")
	canAttach = bool(docPath) or bool(lo)
	gui.mainFrame.prePopup()
	try:
		dlg = ReportDialog(gui.mainFrame, docLabel, canAttach)
		res = dlg.ShowModal()
		description = dlg.text.GetValue()
		attach = dlg.attach.IsChecked()
		dlg.Destroy()
	finally:
		gui.mainFrame.postPopup()
	if res != wx.ID_OK:
		return
	ui.message("正在產生回報檔")

	def work():
		path, note = docPath, docLabel
		try:
			if attach and lo and not path:
				path, note = libreOfficeDocument(*lo)
			out = build(description, path if attach else None, note, focusInfo.get("where"))
		except Exception:
			log.exception("nemethWord: report")
			wx.CallAfter(ui.message, "回報檔產生失敗，原因記在 NVDA 記錄檔")
			return
		log.info("nemethWord: report saved %s" % out)

		def done():
			copied = False
			try:
				copied = copyFileToClipboard(out)
			except Exception:
				log.exception("nemethWord: report clipboard")
			ui.message("回報檔已存到桌面：%s。%s" % (
				os.path.basename(out), "也已經複製，可以直接在 LINE 或 Email 貼上" if copied else ""))

		wx.CallAfter(done)

	threading.Thread(target=work, name="nemethWord-report", daemon=True).start()


def libreOfficeDocument(pid, docName):
	"""LibreOffice 目前的文件路徑（問 lo_helper）：(路徑或 None, 說明)"""
	from . import libreoffice

	try:
		out = libreoffice.documentFile(pid, docName)
	except Exception as e:
		log.info("nemethWord: report LibreOffice document: %s" % e)
		return None, "%s（找不到檔案：%s）" % (docName, e)
	if not out.get("path"):
		return None, "%s（還沒存檔，不能附上）" % out.get("title", docName)
	note = "，有還沒存檔的修改，附上的是上次存檔的內容" if out.get("modified") else ""
	return out["path"], "%s%s" % (out.get("title", docName), note)
