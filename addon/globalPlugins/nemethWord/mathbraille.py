# 檢查點字顯示器上的數學是不是 Nemeth：不是的話問一次要不要改
#
# 兩種情況（2026-12-25）：
# 1. Access8Math 啟用時把語音、點字、互動全部接過去。它的點字表寫死 NVDA 內建的資料夾，點字表是附加元件帶來的
#    （點字表切換）時找不到，點字整個是空的；點字來源改成 MathCAT 時，它自己的互動模式又會出錯
#    （RoutingProvider 沒有 mathcat 屬性），所以兩個來源一起改。來源每次用到才讀設定，改了立刻有效。
# 2. NVDA 的數學點字預設「自動」，照 NVDA 語言選，沒有中文 → ASCIIMath，不是 Nemeth。
# 只問不擅自改；選「維持現狀」的那一項記在設定裡，以後開機不再問，設定頁的按鈕隨時可以再檢查。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import wx

import addonHandler
import api
import braille
import config
import core
import gui
import mathPres
import ui
from gui.message import Button, MessageDialog, ReturnCode
from logHandler import log

addonHandler.initTranslation()

SECTION = "nemethWord"
KEEP = "keepMathBraille"  # 使用者選過維持現狀的項目，逗號分開
A8M = "Access8Math"
NEMETH = "Nemeth"


def _module(provider):
	return type(provider).__module__ if provider is not None else ""


def _fromA8m(provider):
	return _module(provider).startswith("globalPlugins.Access8Math")


def _a8mSettings():
	"""Access8Math 可以切換來源、也有 MathCAT 可以用時回它的設定，不行（舊版）回 None"""
	try:
		conf = config.conf[A8M]["settings"]
		conf["braille_source"], conf["interact_source"]
		if "MathCAT" in mathPres.brailleProvider.providers:
			return conf
	except Exception:
		pass
	return None


def a8mProblem():
	"""None、"source"（可以改來源）、"disable"（只能停用）"""
	if not _fromA8m(mathPres.brailleProvider):
		return None
	conf = _a8mSettings()
	if conf is None:
		return "disable"
	if conf["braille_source"] == "MathCAT" and conf["interact_source"] != A8M:
		return None
	return "source"


def effectiveCode():
	"""NVDA 內建數學現在實際用的點字碼（「自動」換成選到的那一種）"""
	from mathPres.MathCAT import preferences

	code = config.conf["math"]["braille"]["brailleCode"]
	return preferences.getAutoBrailleCode() if code == "Auto" else code


def codeProblem():
	"""不是 Nemeth 時回現在的點字碼。另外裝的 MathCAT 附加元件有自己的設定，不管它"""
	provider = mathPres.brailleProvider
	if not (_fromA8m(provider) or _module(provider).startswith("mathPres.")):
		return None
	try:
		code = effectiveCode()
	except Exception:
		log.exception("nemethWord: math braille code")
		return None
	return None if code == NEMETH else code


def _kept():
	try:
		return {x for x in config.conf[SECTION][KEEP].split(",") if x}
	except Exception:
		return set()


def _setKept(items):
	config.conf[SECTION][KEEP] = ",".join(sorted(items))


def useNemeth():
	from mathPres.MathCAT import preferences

	config.conf["math"]["braille"]["brailleCode"] = NEMETH
	preferences.setEffectiveBrailleCode()


def useMathCat():
	conf = _a8mSettings()
	conf["braille_source"] = "MathCAT"
	conf["interact_source"] = "MathCAT"


def disableA8m():
	for a in addonHandler.getAvailableAddons():
		if a.name == A8M:
			a.enable(False)


def _refresh():
	try:
		braille.handler.handleUpdate(api.getFocusObject())
	except Exception:
		log.debugWarning("nemethWord: refresh braille", exc_info=True)


def hasBraille():
	"""接著點字顯示器，或開著點字檢視器"""
	try:
		return bool(braille.handler.enabled)
	except Exception:
		return False


def _ask(a8m, code, parent):
	parts = []
	if a8m:
		parts.append(_("Access8Math is handling math braille or math interaction. Braille for equations may be blank or incorrect."))
	if code:
		# Translators: %s is the name of a braille code, such as UEB or ASCIIMath.
		parts.append(_("NVDA is set to show math in %s braille, not Nemeth.") % code)
	buttons = []
	if a8m != "disable":
		if a8m:
			parts.append(_(
				"\u201cSwitch to Nemeth\u201d makes Access8Math use NVDA's built-in MathCAT for braille and interaction, in Nemeth. "
				"Its speech and other features stay as they are. This takes effect immediately."))
		else:
			parts.append(_("\u201cSwitch to Nemeth\u201d changes the NVDA math braille setting. This takes effect immediately."))
		# Translators: button: show math in Nemeth braille.
		buttons.append(Button(ReturnCode.CUSTOM_1, _("&Switch to Nemeth")))
	if a8m:
		parts.append(_("Disabling Access8Math requires restarting NVDA."))
		buttons.append(Button(ReturnCode.CUSTOM_2, _("&Disable Access8Math and restart NVDA")))
	parts.append(_(
		"If you keep the current settings, you will not be asked again. "
		"You can check again at any time under NVDA settings, Nemeth Math."))
	buttons.append(Button(ReturnCode.CANCEL, _("&Keep current settings"), fallbackAction=True))
	return MessageDialog(parent, "\n\n".join(parts), _("Nemeth Math"), buttons=buttons).ShowModal()


def check(manual=False, parent=None):
	"""manual：從設定頁按的，不管之前選過什麼，沒有問題也要說"""
	a8m, code = a8mProblem(), codeProblem()
	log.info("nemethWord: math braille check: Access8Math %s, code %s, kept %s" % (a8m, code, sorted(_kept())))
	if not manual:
		kept = _kept()
		a8m = None if "a8m" in kept else a8m
		code = None if "code" in kept else code
	if not a8m and not code:
		if manual:
			MessageDialog.alert(_("Math braille is already set to Nemeth. Nothing needs to be changed."), _("Nemeth Math"), parent)
		return
	found = {name for name, value in (("a8m", a8m), ("code", code)) if value}
	answer = _ask(a8m, code, parent)
	if answer not in (ReturnCode.CUSTOM_1, ReturnCode.CUSTOM_2):
		_setKept(_kept() | found)
		return
	_setKept(_kept() - found)
	try:
		if code:
			useNemeth()
		if answer == ReturnCode.CUSTOM_2:
			disableA8m()
		elif a8m:
			useMathCat()
	except Exception:
		log.exception("nemethWord: change math braille")
		MessageDialog.alert(_("The math braille settings could not be changed."), _("Nemeth Math"), parent)
		return
	if answer == ReturnCode.CUSTOM_2:
		core.restart()
		return
	_refresh()
	wx.CallLater(500, ui.message, _("Math braille is now Nemeth"))


# ── 開機時的檢查 ──
_waiting = None


def _displayChanged():
	return getattr(getattr(braille, "extensions", braille), "displayChanged", None)


def _onDisplayChanged(**kwargs):
	if hasBraille():
		stop()
		wx.CallAfter(wx.CallLater, 2000, _checkSafely)


def _checkSafely():
	try:
		check()
	except Exception:
		log.exception("nemethWord: math braille check")


def start():
	"""有點字輸出才檢查；點字顯示器設「自動偵測」時開機後十幾秒才接上，接上時再檢查"""
	global _waiting
	if hasBraille():
		_checkSafely()
		return
	_waiting = _displayChanged()
	if _waiting is not None:
		_waiting.register(_onDisplayChanged)


def stop():
	global _waiting
	if _waiting is not None:
		_waiting.unregister(_onDisplayChanged)
		_waiting = None


def reportLine():
	"""回報檔用"""
	return _("Math braille check: Access8Math %s, braille code in use %s, kept as is: %s") % (
		a8mProblem() or "OK", effectiveCode(), ", ".join(sorted(_kept())) or "-")
