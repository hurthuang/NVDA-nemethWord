# 多行 Nemeth（聯立方程式、矩陣、行列式）整條路測試：
#   點字 → multiline.toLatex → Word 數學式 → MathML → MathCAT → multiline.fromMathcat → 跟原本的點字比
# 另外試幾種行列式的 LaTeX 寫法，看 Word 收哪一種。
#
# 用法同 roundtrip_word.py：
#   python multiline_e2e.py <輸出資料夾> [附加元件 globalPlugins\nemethWord 資料夾] [pylib 資料夾]
# 輸出：<輸出資料夾>\multiline-e2e.txt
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


# 教材、Nemeth 規則書 Rule 19 的寫法
CASES = [
	("聯立", "⠨⠠⠷⠭⠬⠽⠀⠨⠅⠀⠼⠖\n⠨⠠⠷⠭⠤⠽⠀⠨⠅⠀⠼⠂"),
	("聯立係數", "⠨⠠⠷⠆⠭⠬⠒⠽⠀⠨⠅⠀⠼⠶\n⠨⠠⠷⠭⠤⠽⠀⠨⠅⠀⠼⠂"),
	("聯立三式", "⠨⠠⠷⠭⠬⠽⠬⠵⠀⠨⠅⠀⠼⠖\n⠨⠠⠷⠭⠤⠽⠀⠨⠅⠀⠼⠂\n⠨⠠⠷⠆⠵⠀⠨⠅⠀⠼⠲"),
	("分段函數", "⠽⠀⠨⠅⠀⠨⠠⠷⠭⠠⠀⠊⠋⠀⠭⠀⠨⠂⠀⠼⠴\n⠨⠠⠷⠴⠠⠀⠊⠋⠀⠭⠀⠐⠅⠀⠼⠴"),
	("單位矩陣", "⠈⠠⠷⠼⠂⠀⠼⠴⠈⠠⠾\n⠈⠠⠷⠼⠴⠀⠼⠂⠈⠠⠾"),
	("2x3", "⠈⠠⠷⠁⠀⠃⠀⠉⠈⠠⠾\n⠈⠠⠷⠙⠀⠑⠀⠋⠈⠠⠾"),
	("純量乘矩陣", "⠼⠒⠈⠠⠷⠼⠂⠀⠼⠆⠈⠠⠾\n⠈⠠⠷⠼⠒⠀⠼⠲⠈⠠⠾"),
	("小括號矩陣", "⠠⠷⠼⠂⠀⠼⠆⠠⠾\n⠠⠷⠼⠒⠀⠼⠲⠠⠾"),
	("行列式", "⠠⠳⠁⠀⠃⠠⠳⠀⠨⠅⠀⠁⠙⠤⠃⠉\n⠠⠳⠉⠀⠙⠠⠳"),
	("旋轉矩陣", "⠭⠀⠨⠅⠀⠈⠠⠷⠉⠕⠎⠀⠨⠁⠀⠎⠊⠝⠀⠨⠁⠀⠼⠴⠈⠠⠾\n⠈⠠⠷⠤⠎⠊⠝⠀⠨⠁⠀⠉⠕⠎⠀⠨⠁⠀⠼⠴⠈⠠⠾\n⠈⠠⠷⠼⠴⠀⠼⠴⠀⠼⠂⠈⠠⠾"),
	("分數元素", "⠈⠠⠷⠹⠂⠌⠆⠼⠀⠼⠴⠈⠠⠾\n⠈⠠⠷⠼⠴⠀⠭⠘⠆⠐⠈⠠⠾"),  # 上標碰到右邊放大的括號要回基線 ⠐（Rule 14 Example 14-118）
]

# 行列式的其他寫法（Word 收不收）
DET_TRY = [
	r"\left|\begin{matrix}a&b\\c&d\end{matrix}\right|",
	r"\begin{vmatrix}a&b\\c&d\end{vmatrix}",
	r"\left|\matrix{a&b\\c&d}\right|",
]


def main():
	app = comtypes.client.CreateObject("Word.Application", dynamic=True)
	app.Visible = False
	app.DisplayAlerts = 0
	lines = ["Word " + str(app.Version)]
	same = 0
	try:
		doc = app.Documents.Add()

		def put(latex):
			doc.Content.Delete()
			app.Selection.HomeKey(6)
			return wm.insertLatex(app, latex)

		for name, brl in CASES:
			lines += ["", "== %s ==" % name, "點字:", brl]
			try:
				latex = ml.toLatex(brl, lineToLatex)
				lines.append("LaTeX: " + latex)
				om, built = put(latex)
				lines.append("Word 顯示: %r" % built)
				if "\\" in built:
					lines.append("結果: Word 沒轉成數學式")
					continue
				mml = wm.ommlToMathMl(app, om)
				mc.SetMathML(mml)
				raw = mc.GetBraille("").replace(" ", BLANK).strip(BLANK)
				back = ml.fromMathcat(raw)
				lines.append("MathCAT: %r" % raw)
				lines.append("轉回:")
				lines.append(back)
				ok = back == brl
				if not ok:
					# 寫法不同時，再轉一次 LaTeX 看是不是同一個式子
					try:
						ok2 = ml.toLatex(back, lineToLatex) == latex
					except Exception as e:
						ok2 = "轉不回 LaTeX：%s" % e
					lines.append("結果: 點字不同；LaTeX 相同: %s" % ok2)
				else:
					same += 1
					lines.append("結果: 一樣")
			except Exception as e:
				lines.append("錯誤: %r" % (e,))
		lines += ["", "== 行列式寫法 =="]
		for latex in DET_TRY:
			try:
				om, built = put(latex)
				xml = om.Range.WordOpenXML
				chars = re.findall(r'<m:(?:begChr|endChr) m:val="([^"]*)"', xml)
				lines.append("%s → %r 括號 %s" % (latex, built, chars))
			except Exception as e:
				lines.append("%s → 錯誤 %r" % (latex, e))
		doc.Close(0)
	finally:
		app.Quit(0)
	lines.insert(1, "點字轉回一樣：%d／%d" % (same, len(CASES)))
	os.makedirs(outDir, exist_ok=True)
	path = os.path.join(outDir, "multiline-e2e.txt")
	with open(path, "w", encoding="utf-8") as f:
		f.write("\n".join(lines) + "\n")
	print("完成：" + path)


if __name__ == "__main__":
	main()
