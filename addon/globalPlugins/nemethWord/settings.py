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

addonHandler.initTranslation()

SECTION = "nemethWord"
SPEC = {
	"readMathType": "boolean(default=True)",
	"readLibreOffice": "boolean(default=True)",
	"readEqField": "boolean(default=True)",
	"keepMathBraille": "string(default=\"\")",
}

# 已經併進來的附加元件：ID → 名稱
OLD_ADDONS = {
	"libreofficeMath": _("LibreOffice Math Reader"),
	"mathTypeReader": _("MathType Reader"),
}

onChanged = None  # GlobalPlugin 設：設定存檔後呼叫（套用 MathType 開關）


def get(key):
	try:
		return bool(config.conf[SECTION][key])
	except Exception:
		return True


class NemethSettingsPanel(SettingsPanel):
	# Translators: the add-on's name: the title of its page in NVDA settings.
	title = _("Nemeth Math")

	def makeSettings(self, settingsSizer):
		h = guiHelper.BoxSizerHelper(self, sizer=settingsSizer)
		self.readMathType = h.addItem(wx.CheckBox(self, label=_("Read &MathType equations in Word")))
		self.readMathType.SetValue(get("readMathType"))
		# Translators: EQ fields are an old Word way of typing fractions, roots and so on (Insert > Field > Eq).
		self.readEqField = h.addItem(wx.CheckBox(self, label=_("Read &EQ field equations in Word")))
		self.readEqField.SetValue(get("readEqField"))
		self.readLibreOffice = h.addItem(wx.CheckBox(self, label=_("Read equations in &LibreOffice Writer")))
		self.readLibreOffice.SetValue(get("readLibreOffice"))
		h.addItem(wx.StaticText(self, label=(
			_("The MathType and EQ field settings take effect immediately; the LibreOffice setting takes effect the next time you open the document. "
			"With MathType reading off, NVDA+Alt+W can still edit MathType equations."))))
		# Translators: button: checks whether equations are shown in Nemeth on the braille display.
		self.checkBraille = h.addItem(wx.Button(self, label=_("Check math &braille settings...")))
		self.checkBraille.Bind(wx.EVT_BUTTON, self._onCheckBraille)

	def _onCheckBraille(self, evt):
		from . import mathbraille

		mathbraille.check(manual=True, parent=self)

	def onSave(self):
		config.conf[SECTION]["readMathType"] = self.readMathType.IsChecked()
		config.conf[SECTION]["readLibreOffice"] = self.readLibreOffice.IsChecked()
		config.conf[SECTION]["readEqField"] = self.readEqField.IsChecked()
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
	# Translators: an add-on name in quotes.
	names = pgettext("list", ", ").join(_("\u201c%s\u201d") % OLD_ADDONS[a.name] for a in old)
	log.info("nemethWord: old add-ons still installed: %s" % [a.name for a in old])
	if gui.messageBox(
		# Translators: %s is the names of the old add-ons.
		_("Already included in Nemeth Math: %s. The old add-ons no longer need to be installed, and having both may cause "
		"conflicts. Remove the old add-ons? NVDA must be restarted afterwards.") % names,
		_("Nemeth Math"),
		wx.YES_NO | wx.ICON_QUESTION,
	) != wx.YES:
		return
	for a in old:
		try:
			a.requestRemove()
		except Exception:
			log.exception("nemethWord: remove %s" % a.name)
	if gui.messageBox(_("The old add-ons will be removed when NVDA restarts. Restart NVDA now?"),
		_("Nemeth Math"), wx.YES_NO | wx.ICON_QUESTION) == wx.YES:
		core.restart()
