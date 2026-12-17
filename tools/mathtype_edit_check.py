# 修改 MathType 算式整條路測試（不開 NVDA，用隱藏的 Word）：
#   找游標所在的 MathType 物件 → MathType 數學式朗讀附加元件讀成 MathML → MathCAT 的 Nemeth
#   → LaTeX → 換成 Word 數學式 → 再轉回 Nemeth 跟原本比 → Ctrl+Z（Undo 1）後 MathType 物件回來、文字不變
#
# 用法：
#   python mathtype_edit_check.py <輸出資料夾> <Word 檔> [<Word 檔> ...]
#     [--addon 附加元件 globalPlugins\nemethWord 資料夾] [--reader mathTypeReader 的 globalPlugins\mathTypeReader 資料夾]
#     [--pylib comtypes 所在資料夾] [--every N（每 N 個 MathType 算式試一個，預設 10）]
# Word 檔會先複製到輸出資料夾再開，原檔不動。輸出：<輸出資料夾>\mathtype-edit.txt
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import argparse
import importlib.util
import os
import shutil
import sys
import types

NVDA_DIR = r"C:\Program Files\NVDA"
RULES_DIR = os.path.join(NVDA_DIR, "include", "nvda-mathcat", "assets", "Rules")
BLANK = "\u2800"

ap = argparse.ArgumentParser()
ap.add_argument("outDir")
ap.add_argument("files", nargs="+")
ap.add_argument("--addon", default=os.path.join(
	os.environ["APPDATA"], "nvda", "addons", "nemethWord", "globalPlugins", "nemethWord"))
ap.add_argument("--reader", default=os.path.join(
	os.environ["APPDATA"], "nvda", "addons", "mathTypeReader", "globalPlugins", "mathTypeReader"))
ap.add_argument("--pylib")
ap.add_argument("--every", type=int, default=10)
args = ap.parse_args()
if args.pylib:
	sys.path.insert(0, args.pylib)

_log = types.SimpleNamespace(**{k: (lambda *a, **kw: None) for k in ("info", "debug", "warning", "error", "exception")})
sys.modules["logHandler"] = types.SimpleNamespace(log=_log)
sys.modules["globalPluginHandler"] = types.SimpleNamespace(GlobalPlugin=object)

import comtypes.client  # noqa: E402


def _load(name, path, package=False):
	if package:
		spec = importlib.util.spec_from_file_location(
			name, os.path.join(path, "__init__.py"), submodule_search_locations=[path])
	else:
		spec = importlib.util.spec_from_file_location(name, os.path.join(path, name + ".py"))
	m = importlib.util.module_from_spec(spec)
	sys.modules[name] = m
	spec.loader.exec_module(m)
	return m


wm = _load("wordMath", args.addon)
ml = _load("multiline", args.addon)
reader = _load("mathTypeReader", args.reader, package=True)
sys.modules["mathType"] = reader._module()
sys.path.insert(0, os.path.join(args.addon, "lib"))
sys.path.insert(0, args.addon)
from nemeth.translator import Nemeth2LaTeXTranslator  # noqa: E402
_tr = Nemeth2LaTeXTranslator()
sys.path.insert(0, NVDA_DIR)
import libmathcat_py as mc  # noqa: E402
mc.SetRulesDir(RULES_DIR)


def lineToLatex(brl):
	return _tr.translate(brl + BLANK).strip()


def toLatex(brl):
	if ml.isSystem(brl):
		return ml.toLatex(brl, lineToLatex)
	return lineToLatex(brl.strip(BLANK + "\n"))


def nemethOf(mml):
	return ml.fromMathcat(wm.mathcatNemeth(mml).replace(" ", BLANK).strip(BLANK))


def mathTypes(doc):
	out = []
	for s in doc.InlineShapes:
		if wm._isMathType(s):
			out.append(s)
	return out


def check(app, path, lines, total):
	doc = app.Documents.Open(path, False, False)
	try:
		lines += ["", "== %s ==" % os.path.basename(path)]
		if wm.isOldFormat(doc):
			# 舊格式不能放 Word 數學式：照提示另存成 .docx（不保留相容模式）再試
			n = len(mathTypes(doc))
			docx = os.path.splitext(path)[0] + "-saved.docx"
			doc.SaveAs2(docx, 16)  # wdFormatXMLDocument
			mode = doc.CompatibilityMode
			if wm.isOldFormat(doc):
				doc.Convert()  # 檔案 → 資訊 → 轉換
			lines.append("舊格式（MathType %d 個）另存成 .docx：相容模式 %s，轉換後 %s，MathType %d 個" % (
				n, mode, doc.CompatibilityMode, len(mathTypes(doc))))
		shapes = mathTypes(doc)
		n0 = len(shapes)
		lines.append("MathType %d 個，舊格式 %s（相容模式 %s）" % (n0, wm.isOldFormat(doc), doc.CompatibilityMode))
		picks = list(range(0, n0, args.every))
		# 連著兩個的（中間沒有字）也試
		for i in range(n0 - 1):
			if shapes[i].Range.End == shapes[i + 1].Range.Start:
				picks.append(i + 1)
				break
		for i in sorted(set(picks)):
			total["n"] += 1
			shape = mathTypes(doc)[i]
			r = shape.Range
			a, b = r.Start, r.End
			para = doc.Range(a, a).Paragraphs.Item(1).Range
			pa, before = para.Start, para.Text
			# 游標在物件前面、緊接在右邊都要找到同一個
			found = []
			for pos in (a, b):
				app.Selection.SetRange(pos, pos)
				mt = wm.mathTypeAtCaret(app)
				found.append(mt is not None and mt.Range.Start == a)
			if not all(found):
				# 緊接在右邊、右邊又是另一個 MathType：游標在那一個上，找到它是對的
				lines.append("#%d %d-%d 游標找物件 %s" % (i, a, b, found))
			app.Selection.SetRange(a, a)
			mt = wm.mathTypeAtCaret(app)
			brl = nemethOf(wm.mathTypeMathMl(mt))
			try:
				latex = toLatex(brl)
			except Exception as e:
				lines.append("#%d 點字轉不回 LaTeX：%s %s" % (i, brl, e))
				total["parse"] += 1
				continue
			om, built = wm.insertLatex(app, latex, replace=mt)
			n1 = len(mathTypes(doc))
			back = nemethOf(wm.ommlToMathMl(app, om))
			ok = n1 == n0 - 1 and "\\" not in built and back == brl
			doc.Undo(1)
			after = doc.Range(pa, pa).Paragraphs.Item(1).Range.Text
			n2 = len(mathTypes(doc))
			undoOk = n2 == n0 and after == before and mathTypes(doc)[i].Range.Start == a
			total["ok"] += ok
			total["undo"] += undoOk
			if not (ok and undoOk):
				lines.append("#%d %s → %s ; Word %r ; 轉回 %s ; MathType %d→%d→%d ; 復原文字相同 %s" % (
					i, brl, latex, built, back, n0, n1, n2, after == before))
			else:
				lines.append("#%d 一樣：%s" % (i, brl))
	finally:
		doc.Close(0)


def main():
	os.makedirs(args.outDir, exist_ok=True)
	app = comtypes.client.CreateObject("Word.Application", dynamic=True)
	app.Visible = False
	app.DisplayAlerts = 0
	lines = ["Word " + str(app.Version)]
	total = {"n": 0, "ok": 0, "undo": 0, "parse": 0}
	try:
		for f in args.files:
			dst = os.path.join(args.outDir, "check-" + os.path.basename(f))
			shutil.copy(f, dst)
			check(app, dst, lines, total)
	finally:
		app.Quit(0)
	lines.insert(1, "試 %(n)d 個：換掉後轉回點字一樣 %(ok)d、Ctrl+Z 復原 %(undo)d、點字轉不回 LaTeX %(parse)d" % total)
	path = os.path.join(args.outDir, "mathtype-edit.txt")
	with open(path, "w", encoding="utf-8") as f:
		f.write("\n".join(lines) + "\n")
	print(lines[1])
	print("完成：" + path)


main()
