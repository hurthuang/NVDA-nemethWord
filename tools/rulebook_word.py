# 規則書範例測試第 2 步：第 1 步讀得懂的點字，整圈跑過 Word 與 MathCAT，跟規則書的點字比
#   規則書點字 → LaTeX（第 1 步的結果）→ Word 數學式 → MathML → MathCAT 點字（多行的整理成一列一行）
#   → 跟規則書比；不一樣的再轉一次 LaTeX，看是不是同一個式子
#
# 先跑 rulebook_parse.py（同一個輸出資料夾），再跑這個：
#   python rulebook_word.py <輸出資料夾> [附加元件 globalPlugins\nemethWord 資料夾] [pylib 資料夾]
# 輸出：<輸出資料夾>\rulebook-word.json、rulebook-word.txt
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import collections
import importlib.util
import json
import os
import re
import sys
import time
import types

NVDA_DIR = r"C:\Program Files\NVDA"
RULES_DIR = os.path.join(NVDA_DIR, "include", "nvda-mathcat", "assets", "Rules")
BLANK = "\u2800"

outDir = sys.argv[1]
addonDir = sys.argv[2] if len(sys.argv) > 2 else os.path.join(
	os.environ["APPDATA"], "nvda", "addons", "nemethWord", "globalPlugins", "nemethWord")
if len(sys.argv) > 3:
	sys.path.insert(0, sys.argv[3])
_log = types.SimpleNamespace(**{k: (lambda *a, **kw: None) for k in ("info", "debug", "warning", "error", "exception")})
sys.modules["logHandler"] = types.SimpleNamespace(log=_log)

import comtypes.client  # noqa: E402


def _load(name):
	spec = importlib.util.spec_from_file_location(name, os.path.join(addonDir, name + ".py"))
	m = importlib.util.module_from_spec(spec)
	spec.loader.exec_module(m)
	return m


wm = _load("wordMath")
ml = _load("multiline")
sys.path.insert(0, os.path.join(addonDir, "lib"))
sys.path.insert(0, addonDir)
from nemeth.translator import Nemeth2LaTeXTranslator  # noqa: E402
_tr = Nemeth2LaTeXTranslator()
sys.path.insert(0, NVDA_DIR)
import libmathcat_py as mc  # noqa: E402
mc.SetRulesDir(RULES_DIR)
mc.SetPreference("BrailleCode", "Nemeth")


def lineToLatex(brl):
	return _tr.translate(brl + BLANK).strip()


def toLatex(brl):
	if ml.isSystem(brl):
		return ml.toLatex(brl, lineToLatex)
	return lineToLatex(brl)


def norm(latex):
	return re.sub(r"\s+", "", latex)


def main():
	with open(os.path.join(outDir, "rulebook-parse.json"), encoding="utf-8") as f:
		rows = [r for r in json.load(f) if r["status"] in ("ok", "okSystem", "suspect")]
	app = comtypes.client.CreateObject("Word.Application", dynamic=True)
	app.Visible = False
	app.DisplayAlerts = 0
	out = []
	t0 = time.time()
	try:
		doc = app.Documents.Add()
		for n, r in enumerate(rows):
			res = {"ex": r["ex"], "seg": r["seg"], "title": r["title"], "brl": r["brl"], "latex": r["latex"],
				"parseStatus": r["status"]}
			try:
				doc.Content.Delete()
				app.Selection.HomeKey(6)
				om, built = wm.insertLatex(app, r["latex"])
				res["built"] = built
				if "\\" in built:
					res["status"] = "word"  # Word 沒轉成數學式
					out.append(res)
					continue
				mml = wm.ommlToMathMl(app, om)
				mc.SetMathML(mml)
				back = mc.GetBraille("").replace(" ", BLANK).strip(BLANK)
				back = ml.fromMathcat(back)
				res["back"] = back
				if back == r["brl"]:
					res["status"] = "same"
				else:
					try:
						latex2 = toLatex(back)
						res["latex2"] = latex2
						res["status"] = "sameLatex" if norm(latex2) == norm(r["latex"]) else "differ"
					except Exception as e:
						res["status"] = "backParse"  # MathCAT 轉回的點字我們讀不懂
						res["error"] = str(e).split("\n")[0][:200]
			except Exception as e:
				res["status"] = "error"
				res["error"] = repr(e)[:200]
			out.append(res)
			if n % 100 == 0:
				print("%d/%d %.0f 秒" % (n, len(rows), time.time() - t0), flush=True)
		doc.Close(0)
	finally:
		app.Quit(0)
	with open(os.path.join(outDir, "rulebook-word.json"), "w", encoding="utf-8") as f:
		json.dump(out, f, ensure_ascii=False, indent=1)
	cnt = collections.Counter(r["status"] for r in out)
	lines = ["%d 段，%.0f 秒" % (len(out), time.time() - t0),
		"統計：" + "、".join("%s %d" % kv for kv in cnt.most_common()),
		"same＝點字一樣；sameLatex＝點字寫法不同、式子一樣；differ＝式子不一樣；backParse＝MathCAT 轉回的讀不懂；word＝Word 沒轉成數學式", ""]
	for st in ("word", "backParse", "differ", "error", "sameLatex"):
		group = [r for r in out if r["status"] == st]
		if not group:
			continue
		lines.append("== %s（%d）==" % (st, len(group)))
		for r in group:
			lines.append("%s-%s %s" % (r["ex"], r["seg"], r["title"]))
			lines.append("  規則書 " + r["brl"].replace("\n", " / "))
			lines.append("  LaTeX  " + r["latex"])
			if "back" in r:
				lines.append("  轉回   " + r["back"].replace("\n", " / "))
			if "latex2" in r:
				lines.append("  LaTeX2 " + r["latex2"])
			if "error" in r:
				lines.append("  錯誤   " + r["error"])
			if st == "word":
				lines.append("  Word   %r" % r.get("built"))
		lines.append("")
	with open(os.path.join(outDir, "rulebook-word.txt"), "w", encoding="utf-8") as f:
		f.write("\n".join(lines) + "\n")
	print(lines[0])
	print(lines[1])


if __name__ == "__main__":
	main()
