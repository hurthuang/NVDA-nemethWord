# nemethWord：檢查更新（同 brailleExport、zhDict 的做法）
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
# See the file COPYING.txt for more details.
#
# 測試版發在 GitHub 的「預先發行版」，releases/latest 看不到，所以查 Release 清單，
# 取最新的一個。裝的是正式版時只看正式版，裝的是測試版（版本號有「-」）才連測試版一起看。

import json
import os
import re
import tempfile
import threading
import urllib.request

import wx

import addonHandler
import gui
import ui
from logHandler import log

addonHandler.initTranslation()

REPO = "hurthuang/NVDA-nemethWord"
RELEASES_API = "https://api.github.com/repos/%s/releases?per_page=30" % REPO
RELEASES_PAGE = "https://github.com/%s/releases" % REPO
_UA = "nemethWord-update-check"


def parseVersion(v):
	"""0.1.0-beta < 0.1.0 < 0.1.1-beta：先比數字，正式版排在同號的測試版後面。"""
	v = (v or "").strip().lstrip("vV")
	main, _, pre = v.partition("-")
	nums = [int(p) for p in re.findall(r"\d+", main)][:3]
	nums += [0] * (3 - len(nums))
	preNums = [int(p) for p in re.findall(r"\d+", pre)]
	return tuple(nums) + ((1,) if not pre else (0, preNums[0] if preNums else 0))


def currentVersion():
	try:
		return addonHandler.getCodeAddon().manifest.get("version", "0")
	except Exception:
		return "0"


def _fromStore():
	"""從 NVDA 附加元件商店安裝的，NVDA 會在 addons 資料夾放「<名稱>.json」；更新交給商店。"""
	try:
		return os.path.isfile(addonHandler.getCodeAddon().path + ".json")
	except Exception:
		return False


def _isPrerelease(r):
	return bool(r.get("prerelease")) or "-" in (r.get("tag_name") or "")


def _latestRelease(current):
	beta = "-" in current
	req = urllib.request.Request(RELEASES_API, headers={"User-Agent": _UA, "Accept": "application/vnd.github+json"})
	with urllib.request.urlopen(req, timeout=10) as resp:
		releases = json.loads(resp.read().decode("utf-8"))
	best = None
	for r in releases:
		if r.get("draft") or (not beta and _isPrerelease(r)):
			continue
		if best is None or parseVersion(r.get("tag_name")) > parseVersion(best.get("tag_name")):
			best = r
	return best


def checkWorker(silent=False):
	"""silent=True 是開機自動檢查：沒有新版、查不到都不念。"""
	if _fromStore():
		if not silent:
			wx.CallAfter(ui.message, _("Nemeth Math was installed from the NVDA Add-on Store; please update it there"))
		return
	current = currentVersion()
	try:
		data = _latestRelease(current)
	except Exception as e:
		log.info("nemethWord: update check failed: %s" % e)
		if not silent:
			wx.CallAfter(ui.message, _("Nemeth Math: checking for updates failed: %s") % e)
		return
	if not data or parseVersion(data.get("tag_name")) <= parseVersion(current):
		if not silent:
			wx.CallAfter(ui.message, _("Nemeth Math is up to date (%s)") % current)
		return
	latest = data.get("tag_name", "").lstrip("vV")
	assetUrl = None
	for asset in data.get("assets", []):
		if asset.get("name", "").endswith(".nvda-addon"):
			assetUrl = asset.get("browser_download_url")
			break
	wx.CallAfter(_prompt, latest, current, assetUrl, data.get("html_url") or RELEASES_PAGE)


def _prompt(latest, current, assetUrl, releaseUrl):
	if not assetUrl:
		ui.browseableMessage(
			# Translators: new version, current version, download page.
			_("nemethWord has a new version: %s (you have %s)\n\nDownload page:\n%s") % (latest, current, releaseUrl),
			_("Nemeth Math has a new version"),
		)
		return
	if gui.messageBox(
		_("nemethWord has a new version %s (you have %s).\n\nDownload and install it now?") % (latest, current),
		_("Nemeth Math has a new version"),
		wx.YES_NO | wx.ICON_QUESTION,
	) == wx.YES:
		ui.message(_("Downloading the update…"))
		threading.Thread(target=_downloadWorker, args=(assetUrl,), daemon=True).start()


def _downloadWorker(assetUrl):
	try:
		req = urllib.request.Request(assetUrl, headers={"User-Agent": _UA})
		with urllib.request.urlopen(req, timeout=60) as resp:
			content = resp.read()
		path = os.path.join(tempfile.gettempdir(), "nemethWord-update.nvda-addon")
		with open(path, "wb") as f:
			f.write(content)
	except Exception as e:
		log.info("nemethWord: update download failed: %s" % e)
		wx.CallAfter(ui.message, _("Downloading the update failed: %s") % e)
		return
	# 交給系統開啟，走 NVDA 原本的安裝確認
	wx.CallAfter(_openInstaller, path)


def _openInstaller(path):
	try:
		os.startfile(path)
	except Exception as e:
		log.info("nemethWord: open update failed: %s" % e)
		ui.message(_("Cannot open the downloaded add-on package: %s") % path)


def check(silent=False):
	threading.Thread(target=checkWorker, kwargs={"silent": silent}, daemon=True).start()
