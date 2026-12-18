# nemethWord 的設定（NVDA 設定裡「Nemeth 數學式」一頁），以及偵測已經併進來的舊附加元件
#
# 2026-12-17 LibreOffice 數學式朗讀（libreofficeMath）、MathType 數學式朗讀（mathTypeReader）併進 nemethWord：
# 兩個朗讀可以分開關掉（出問題時只停那一部分）。舊的附加元件還裝著時問一次要不要移除。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import wx

import addonHandler
import config
import core
import gui
from gui import guiHelper
from gui.settingsDialogs import NVDASettingsDialog, SettingsPanel
from logHandler import log

SECTION = "nemethWord"
SPEC = {
	"readMathType": "boolean(default=True)",
	"readLibreOffice": "boolean(default=True)",
}

# 已經併進來的附加元件：ID → 名稱
OLD_ADDONS = {
	"libreofficeMath": "LibreOffice 數學式朗讀",
	"mathTypeReader": "MathType 數學式朗讀",
}

onChanged = None  # GlobalPlugin 設：設定存檔後呼叫（套用 MathType 開關）


def get(key):
	try:
		return bool(config.conf[SECTION][key])
	except Exception:
		return True


class NemethSettingsPanel(SettingsPanel):
	title = "Nemeth 數學式"

	def makeSettings(self, settingsSizer):
		h = guiHelper.BoxSizerHelper(self, sizer=settingsSizer)
		self.readMathType = h.addItem(wx.CheckBox(self, label="讀 Word 裡的 MathType 算式(&M)"))
		self.readMathType.SetValue(get("readMathType"))
		self.readLibreOffice = h.addItem(wx.CheckBox(self, label="讀 LibreOffice Writer 的數學式(&L)"))
		self.readLibreOffice.SetValue(get("readLibreOffice"))
		h.addItem(wx.StaticText(self, label=(
			"MathType 的設定立刻生效；LibreOffice 的設定在重新開啟文件後生效。"
			"關掉後仍然可以用 NVDA+Alt+W 修改 MathType 算式。")))

	def onSave(self):
		config.conf[SECTION]["readMathType"] = self.readMathType.IsChecked()
		config.conf[SECTION]["readLibreOffice"] = self.readLibreOffice.IsChecked()
		if onChanged:
			try:
				onChanged()
			except Exception:
				log.exception("nemethWord: apply settings")


def register():
	config.conf.spec[SECTION] = SPEC
	if NemethSettingsPanel not in NVDASettingsDialog.categoryClasses:
		NVDASettingsDialog.categoryClasses.append(NemethSettingsPanel)


def unregister():
	try:
		NVDASettingsDialog.categoryClasses.remove(NemethSettingsPanel)
	except ValueError:
		pass


def oldAddons():
	"""還裝著、有啟用的舊附加元件（已經要移除的不算）"""
	out = []
	try:
		for a in addonHandler.getAvailableAddons():
			if a.name in OLD_ADDONS and not a.isDisabled and not a.isPendingRemove:
				out.append(a)
	except Exception:
		log.exception("nemethWord: list add-ons")
	return out


def askRemoveOld():
	"""舊的附加元件還在：問要不要移除（兩個 soffice app module 只有一個生效、兩個都換 mathType 模組會打架）"""
	old = oldAddons()
	if not old:
		return
	names = "、".join("「%s」" % OLD_ADDONS[a.name] for a in old)
	log.info("nemethWord: old add-ons still installed: %s" % [a.name for a in old])
	if gui.messageBox(
		"%s已經併進「Nemeth 數學式」，不用再另外裝。兩個一起裝可能互相干擾，"
		"要移除舊的附加元件嗎？移除後要重新啟動 NVDA。" % names,
		"Nemeth 數學式",
		wx.YES_NO | wx.ICON_QUESTION,
	) != wx.YES:
		return
	for a in old:
		try:
			a.requestRemove()
		except Exception:
			log.exception("nemethWord: remove %s" % a.name)
	if gui.messageBox("舊的附加元件會在重新啟動 NVDA 後移除。要現在重新啟動 NVDA 嗎？",
		"Nemeth 數學式", wx.YES_NO | wx.ICON_QUESTION) == wx.YES:
		core.restart()
