# Word 往返測試：LaTeX → Word 數學式 → OMML → MathML → MathCAT Nemeth
#               → 附加元件的 Nemeth 解析器 → LaTeX → Word 數學式，比對前後兩個數學式
#
# 每一步都呼叫附加元件自己的函式（wordMath.insertLatex、ommlToMathMl、Nemeth2LaTeXTranslator），
# 跟學生按 NVDA+Alt+W 修改數學式時走的路一樣。Word 在背景開，不會顯示。
#
# 用法（NVDA 不用開；Word 要是 Microsoft 365 或 2021 以後）：
#   python roundtrip_word.py <輸出資料夾> [附加元件 globalPlugins\nemethWord 資料夾] [pylib 資料夾]
#   預設附加元件資料夾是 %APPDATA%\nvda\addons\nemethWord\globalPlugins\nemethWord（已安裝的那份）
#   pylib：放 comtypes 的資料夾（免安裝 Python 沒有 comtypes 時才要）
# 需要：Python 3.13（跟 NVDA 同版，才載得進 NVDA 內附的 libmathcat_py.pyd）、comtypes
#
# 輸出：<輸出資料夾>\roundtrip.json（每一筆的細節）、roundtrip.txt（摘要與不一樣的那幾筆）
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import importlib.util
import json
import os
import re
import sys
import time
import types

HERE = os.path.dirname(os.path.abspath(__file__))
NVDA_DIR = r"C:\Program Files\NVDA"
RULES_DIR = os.path.join(NVDA_DIR, "include", "nvda-mathcat", "assets", "Rules")
BLANK = "\u2800"

outDir = sys.argv[1] if len(sys.argv) > 1 else HERE
addonDir = sys.argv[2] if len(sys.argv) > 2 else os.path.join(
	os.environ["APPDATA"], "nvda", "addons", "nemethWord", "globalPlugins", "nemethWord")
if len(sys.argv) > 3:
	sys.path.insert(0, sys.argv[3])

# wordMath 會 import NVDA 的 logHandler：給一個假的
_log = types.SimpleNamespace(
	info=lambda *a, **k: None, debug=lambda *a, **k: None,
	warning=lambda *a, **k: print("WARN", a[0] if a else ""),
	error=lambda *a, **k: print("ERROR", a[0] if a else ""),
	exception=lambda *a, **k: print("EXC", a[0] if a else ""))
sys.modules["logHandler"] = types.SimpleNamespace(log=_log)

import comtypes.client  # noqa: E402

spec = importlib.util.spec_from_file_location("wordMath", os.path.join(addonDir, "wordMath.py"))
wm = importlib.util.module_from_spec(spec)
spec.loader.exec_module(wm)

sys.path.insert(0, os.path.join(addonDir, "lib"))
sys.path.insert(0, addonDir)
from nemeth.translator import Nemeth2LaTeXTranslator  # noqa: E402

sys.path.insert(0, NVDA_DIR)
import libmathcat_py as mc  # noqa: E402
mc.SetRulesDir(RULES_DIR)
mc.SetPreference("BrailleCode", "Nemeth")


def mathcat(mml):
	mc.SetMathML(mml)
	return mc.GetBraille("")


def ommlOf(om):
	xml = om.Range.WordOpenXML
	m = re.search(r"<m:oMathPara\b.*?</m:oMathPara>|<m:oMath\b.*?</m:oMath>", xml, re.S)
	return m.group(0) if m else ""


def norm(s):
	# 字型、控制屬性這些不算數學內容的差別拿掉
	s = re.sub(r"<w:rPr>.*?</w:rPr>|<m:ctrlPr>.*?</m:ctrlPr>|<m:\w+Pr/>|<m:(\w+)Pr></m:\1Pr>", "", s or "", flags=re.S)
	return re.sub(r"\s+", "", s)


def insert(app, doc, latex):
	doc.Content.Delete()
	app.Selection.HomeKey(6)
	om, built = wm.insertLatex(app, latex)
	return om, built


def main():
	cases = json.load(open(os.path.join(HERE, "roundtrip-cases.json"), encoding="utf-8"))
	tr = Nemeth2LaTeXTranslator()
	app = comtypes.client.CreateObject("Word.Application", dynamic=True)
	app.Visible = False
	app.DisplayAlerts = 0
	print("Word", app.Version, "；附加元件", addonDir)
	results = []
	t0 = time.time()
	try:
		doc = app.Documents.Add()
		for i, latex in enumerate(cases):
			r = {"i": i, "latex": latex}
			results.append(r)
			try:
				om1, r["built1"] = insert(app, doc, latex)
				o1 = ommlOf(om1)
				mml1 = wm.ommlToMathMl(app, om1)
				# 跟修改數學式時一樣：MathCAT 的空格換成空方、頭尾空方拿掉
				brl = mathcat(mml1).replace(" ", BLANK).strip(BLANK)
				r["brl"] = brl
			except Exception as e:
				r["status"] = "word1"
				r["err"] = repr(e)
				continue
			try:
				latex2 = tr.translate(brl + BLANK).strip()
				r["latex2"] = latex2
			except Exception as e:
				r["status"] = "parse"
				r["err"] = str(e).splitlines()[0][:200]
				continue
			try:
				om2, r["built2"] = insert(app, doc, latex2)
				o2 = ommlOf(om2)
				mml2 = wm.ommlToMathMl(app, om2)
				brl2 = mathcat(mml2).replace(" ", BLANK).strip(BLANK)
			except Exception as e:
				r["status"] = "word2"
				r["err"] = repr(e)
				continue
			if norm(o1) == norm(o2):
				r["status"] = "same"
			elif mml1 == mml2:
				r["status"] = "sameMathML"
			else:
				r["status"] = "differ"
			# 再改一次會不會一直變：第二個數學式轉回來的點字跟第一次一樣嗎
			r["stable"] = brl2 == brl
			if brl2 != brl:
				r["brl2"] = brl2
			if (i + 1) % 20 == 0:
				print("  %d / %d（%d 秒）" % (i + 1, len(cases), time.time() - t0))
		doc.Close(0)
	finally:
		app.Quit(0)

	os.makedirs(outDir, exist_ok=True)
	with open(os.path.join(outDir, "roundtrip.json"), "w", encoding="utf-8") as f:
		json.dump(results, f, ensure_ascii=False, indent=1)
	count = {}
	for r in results:
		count[r.get("status")] = count.get(r.get("status"), 0) + 1
	lines = ["共 %d 筆（%d 秒）" % (len(results), time.time() - t0)]
	for k, label in (("same", "完全相同"), ("sameMathML", "OMML 不同但 MathML 相同"), ("differ", "不一樣"),
			("parse", "解析器讀不懂 MathCAT 的點字"), ("word1", "第一次插入失敗"), ("word2", "轉回後插入失敗")):
		lines.append("%s：%d" % (label, count.get(k, 0)))
	lines.append("再轉一次點字會變的：%d" % sum(1 for r in results if r.get("stable") is False))
	for k in ("differ", "parse", "word1", "word2", "sameMathML"):
		bad = [r for r in results if r.get("status") == k]
		if not bad:
			continue
		lines.append("")
		lines.append("== %s ==" % k)
		for r in bad:
			lines.append("%d. %s" % (r["i"], r["latex"]))
			for f in ("brl", "latex2", "built1", "built2", "err"):
				if r.get(f) is not None:
					lines.append("   %s: %s" % (f, r[f]))
	unstable = [r for r in results if r.get("stable") is False]
	if unstable:
		lines.append("")
		lines.append("== 再轉一次點字會變 ==")
		for r in unstable:
			lines.append("%d. %s\n   brl : %s\n   brl2: %s" % (r["i"], r["latex"], r["brl"], r["brl2"]))
	text = "\n".join(lines) + "\n"
	with open(os.path.join(outDir, "roundtrip.txt"), "w", encoding="utf-8") as f:
		f.write(text)
	print("\n".join(lines[:9]))
	print("細節：" + os.path.join(outDir, "roundtrip.txt"))


if __name__ == "__main__":
	main()
