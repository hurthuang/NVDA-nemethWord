# 多行物件小實驗：Word 的 LaTeX 輸入認不認得聯立方程式、矩陣、行列式，MathCAT 轉出什麼 Nemeth
#
# 用法同 roundtrip_word.py：
#   python multiline_probe.py <輸出資料夾> [附加元件 globalPlugins\nemethWord 資料夾] [pylib 資料夾]
# 輸出：<輸出資料夾>\multiline.txt
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import importlib.util
import os
import re
import sys
import types

NVDA_DIR = r"C:\Program Files\NVDA"
RULES_DIR = os.path.join(NVDA_DIR, "include", "nvda-mathcat", "assets", "Rules")

outDir = sys.argv[1]
addonDir = sys.argv[2] if len(sys.argv) > 2 else os.path.join(
	os.environ["APPDATA"], "nvda", "addons", "nemethWord", "globalPlugins", "nemethWord")
if len(sys.argv) > 3:
	sys.path.insert(0, sys.argv[3])
_log = types.SimpleNamespace(**{k: (lambda *a, **kw: None) for k in ("info", "debug", "warning", "error", "exception")})
sys.modules["logHandler"] = types.SimpleNamespace(log=_log)

import comtypes.client  # noqa: E402

spec = importlib.util.spec_from_file_location("wordMath", os.path.join(addonDir, "wordMath.py"))
wm = importlib.util.module_from_spec(spec)
spec.loader.exec_module(wm)
sys.path.insert(0, NVDA_DIR)
import libmathcat_py as mc  # noqa: E402
mc.SetRulesDir(RULES_DIR)
mc.SetPreference("BrailleCode", "Nemeth")

# (說明, LaTeX, 教材的點字（一行一列，沒有就空字串）)
CASES = [
	("聯立 cases", r"\begin{cases}x+y=6\\x-y=1\end{cases}", "⠨⠠⠷⠭⠬⠽⠀⠨⠅⠀⠼⠖\n⠨⠠⠷⠭⠤⠽⠀⠨⠅⠀⠼⠂"),
	("聯立 cases 係數", r"\begin{cases}2x+3y=7\\x-y=1\end{cases}", "⠨⠠⠷⠆⠭⠬⠒⠽⠀⠨⠅⠀⠼⠶\n⠨⠠⠷⠭⠤⠽⠀⠨⠅⠀⠼⠂"),
	("聯立 三式", r"\begin{cases}x+y+z=6\\x-y=1\\2z=4\end{cases}", ""),
	("矩陣 bmatrix", r"\begin{bmatrix}1&0\\0&1\end{bmatrix}", "⠈⠠⠷⠼⠂⠀⠼⠴⠈⠠⠾\n⠈⠠⠷⠼⠴⠀⠼⠂⠈⠠⠾"),
	("矩陣 2x3", r"\begin{bmatrix}a&b&c\\d&e&f\end{bmatrix}", "⠈⠠⠷⠁⠀⠃⠀⠉⠈⠠⠾\n⠈⠠⠷⠙⠀⠑⠀⠋⠈⠠⠾"),
	("純量乘矩陣", r"3\begin{bmatrix}1&2\\3&4\end{bmatrix}", "⠼⠒⠈⠠⠷⠼⠂⠀⠼⠆⠈⠠⠾\n⠈⠠⠷⠼⠒⠀⠼⠲⠈⠠⠾"),
	("矩陣 pmatrix", r"\begin{pmatrix}1&2\\3&4\end{pmatrix}", ""),
	("矩陣 matrix（無括號）", r"\begin{matrix}1&2\\3&4\end{matrix}", ""),
	("行列式 vmatrix", r"\begin{vmatrix}a&b\\c&d\end{vmatrix}=ad-bc", ""),
	("矩陣 \\matrix{}", r"\left[\matrix{1&2\\3&4}\right]", ""),
	("aligned", r"\begin{aligned}x&=1\\y&=2\end{aligned}", ""),
	("array", r"\left\{\begin{array}{l}x+y=6\\x-y=1\end{array}\right.", ""),
]


def main():
	app = comtypes.client.CreateObject("Word.Application", dynamic=True)
	app.Visible = False
	app.DisplayAlerts = 0
	lines = ["Word " + str(app.Version)]
	try:
		doc = app.Documents.Add()
		for name, latex, expected in CASES:
			lines += ["", "== %s ==" % name, "LaTeX: " + latex]
			try:
				doc.Content.Delete()
				app.Selection.HomeKey(6)
				om, built = wm.insertLatex(app, latex)
				xml = om.Range.WordOpenXML
				tags = sorted(set(re.findall(r"<m:(m|eqArr|d|mr|e|begChr|endChr)\b", xml)))
				chars = re.findall(r'<m:(?:begChr|endChr) m:val="([^"]*)"', xml)
				lines.append("Word 顯示: %r" % built)
				lines.append("OMML 結構: %s；括號 %s" % (" ".join(tags), chars))
				mml = wm.ommlToMathMl(app, om)
				lines.append("MathML 有 mtable: %s" % ("<mml:mtable" in mml or "<mtable" in mml))
				mc.SetMathML(mml)
				brl = mc.GetBraille("")
				lines.append("MathCAT（repr，看有沒有換行）: %r" % brl)
				if expected:
					lines.append("教材: %r" % expected)
					lines.append("跟教材一樣: %s" % (brl.replace(" ", "\u2800").strip("\u2800") == expected))
			except Exception as e:
				lines.append("錯誤: %r" % (e,))
		doc.Close(0)
	finally:
		app.Quit(0)
	os.makedirs(outDir, exist_ok=True)
	path = os.path.join(outDir, "multiline.txt")
	with open(path, "w", encoding="utf-8") as f:
		f.write("\n".join(lines) + "\n")
	print("完成：" + path)


if __name__ == "__main__":
	main()
