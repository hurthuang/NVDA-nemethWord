# LibreOffice 整條路檢查：學生打的點字 → 附加元件的解析（含聯立方程式、矩陣）→ LaTeX → MathML
#   → lo_helper.toStarMath（LibreOffice 的 MathML 匯入＋附加元件的修正）→ 匯出 MathML（讀數學式時的樣子）
#   → MathCAT 點字、念法，跟原本的點字、Word 的結果比；另外檢查 StarMath 有沒有已知會出問題的寫法、符號有沒有掉
#
# 每一步都呼叫附加元件自己的函式（multiline、Nemeth2LaTeXTranslator、libreoffice.latexToMathMl／fixMathMl、
# lo_helper.toStarMath／forRead），跟學生在 Writer 按 NVDA+Alt+W 插入、libreofficeMath 讀出時走的路一樣。
#
# 用法（用 LibreOffice 內附的 Python 3.13 跑，才載得進 NVDA 內附的 comtypes、libmathcat_py、latex2mathml；
# LibreOffice 要開著或能自動開，數學文件都是隱藏的，不會動到開著的文件）：
#   "C:\Program Files\LibreOffice\program\python.exe" -I tools\libreoffice_check.py <輸出資料夾> [附加元件 globalPlugins\nemethWord 資料夾]
# 題目：
#   - 規則書：<輸出資料夾>\rulebook-parse.json（rulebook_parse.py 的結果）裡讀得懂的段落；
#     有 rulebook-word.json（rulebook_word.py）時一起比 Word 轉回的點字
#   - tools\multiline_e2e.py 的聯立方程式、矩陣
#   - tools\libreoffice-cases.txt：實際回報過、容易出錯的（一行一題，多列的用「 / 」隔開）
#   - tools\roundtrip-cases.json：LaTeX 題目，原本的點字用 MathCAT 從 LaTeX 轉
# 輸出：<輸出資料夾>\libreoffice-check.json、libreoffice-check.txt（統計、要看的那幾筆）
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import ast
import collections
import html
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

outDir = sys.argv[1]
addonDir = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(HERE), "addon", "globalPlugins", "nemethWord")
sys.stdout.reconfigure(encoding="utf-8")

# NVDA 的模組：給假的（libreoffice.py 只用到 latexToMathMl、fixMathMl）
_log = types.SimpleNamespace(**{k: (lambda *a, **kw: None) for k in ("info", "debug", "warning", "error", "exception", "debugWarning")})
for name, mod in (("logHandler", types.SimpleNamespace(log=_log)), ("controlTypes", types.SimpleNamespace()),
		("globalVars", types.SimpleNamespace(appDir=NVDA_DIR)), ("textInfos", types.SimpleNamespace()),
		("wx", types.SimpleNamespace())):
	sys.modules.setdefault(name, mod)

sys.path.insert(0, os.path.join(NVDA_DIR, "library.zip"))
sys.path.insert(0, NVDA_DIR)
# NVDA 內附的 latex2mathml 用執行檔所在的資料夾找資料檔：借 NVDA 的路徑載入（跟 NVDA 裡同一版）
_exe = sys.executable
sys.executable = os.path.join(NVDA_DIR, "nvda.exe")
from latex2mathml.converter import convert as _l2m  # noqa: E402,F401
sys.executable = _exe

import comtypes.client  # noqa: E402
import libmathcat_py as mc  # noqa: E402


def _load(name):
	spec = importlib.util.spec_from_file_location(name, os.path.join(addonDir, name + ".py"))
	m = importlib.util.module_from_spec(spec)
	spec.loader.exec_module(m)
	return m


ml = _load("multiline")
lo = _load("libreoffice")
# lo_helper 是獨立的程式（最後一行 main()）：載入函式，不執行 main
H = types.ModuleType("lo_helper")
with open(os.path.join(addonDir, "lo_helper.py"), encoding="utf-8") as f:
	_src = f.read()
_argv = sys.argv
sys.argv = [_argv[0], os.path.join(NVDA_DIR, "library.zip")]
exec(compile(_src.rsplit("\nmain()", 1)[0], "lo_helper.py", "exec"), H.__dict__)
sys.argv = _argv

sys.path.insert(0, os.path.join(addonDir, "lib"))
sys.path.insert(0, addonDir)
from nemeth.translator import Nemeth2LaTeXTranslator  # noqa: E402

_tr = Nemeth2LaTeXTranslator()
mc.SetRulesDir(RULES_DIR)
mc.SetPreference("BrailleCode", "Nemeth")
mc.SetPreference("Language", "zh-tw")


def lineToLatex(brl):
	return _tr.translate(brl + BLANK).strip()


def toLatex(brl):
	# 同 __init__.py _toLatex
	if ml.isSystem(brl):
		return ml.toLatex(brl, lineToLatex)
	return lineToLatex(brl.strip(BLANK + "\n"))


def mathcat(mml):
	mc.SetMathML(mml)
	brl = ml.fromMathcat(mc.GetBraille("").replace(" ", BLANK).strip(BLANK))
	return brl, mc.GetSpokenText()


# ---- StarMath 已知會出問題的寫法（出現就列出來）----
LINT = [
	(r"\bcsup\b|\bcsub\b", "csup/csub：上下加的字沒變成 overline、vec 這類，畫面上是一小個字擺中間"),
	(r"\bmline\b", "mline：單獨的直線（絕對值沒配對、整除沒換成 divides）"),
	(r'"', "引號：被當成文字"),
	(r"(?<![\w%])~(?!\w)", "~：StarMath 的空白（\\sim 不見）"),
	(r"\bnitalic [a-z]\b(?! \w)", "nitalic 單一字母：函數名稱被拆開（例：min → m）"),
	(r"%\w+", "%名稱：LibreOffice 不認得的符號"),
	(r"\bmatrix\s*\{[^#{}]*\}", "只有一格的 matrix"),
]
_FENCE = {"(": ")", "[": "]", "lbrace": "rbrace", "lline": "rline", "ldline": "rdline", "langle": "rangle",
	"lfloor": "rfloor", "lceil": "rceil", "none": None}


def lint(formula):
	out = [msg for pat, msg in LINT if re.search(pat, formula)]
	# left X … right Y 沒配對（例：left lbrace … right lbrace，聯立方程式後面多一個大括號）
	lefts = re.findall(r"\bleft\s*(\(|\[|\w+)", formula)
	rights = re.findall(r"\bright\s*(\)|\]|\w+)", formula)
	if len(lefts) != len(rights):
		out.append("left、right 數量不同")
	else:
		stack = []
		for m in re.finditer(r"\b(left|right)\s*(\(|\)|\[|\]|\w+)", formula):
			if m.group(1) == "left":
				stack.append(m.group(2))
			elif stack:
				open_ = stack.pop()
				close = m.group(2)
				if close != "none" and open_ != "none" and _FENCE.get(open_, "?") != close:
					out.append("left %s … right %s：括號不成對" % (open_, close))
	return out


# ---- 符號有沒有掉：原本的 MathML 裡的數學符號，LibreOffice 匯出的 MathML 裡都要有 ----
_IGNORE = set("()[]{}|,.;:!'\"+-=\u2212\u2061\u2062\u2063\u00a0 ")
_SAME = {"\u2212": "-", "\u2032": "'", "\u2223": "|", "\u203e": "\u00af", "\u2015": "\u00af"}


def symbols(mml):
	text = re.sub(r"<annotation\b.*?</annotation>", "", mml, flags=re.S)
	chars = html.unescape("".join(re.findall(r">([^<]+)<", text)))
	out = collections.Counter()
	for ch in chars:
		ch = _SAME.get(ch, ch)
		if ord(ch) > 0x7f and ch not in _IGNORE and not ch.isspace() and not ch.isalnum():
			out[ch] += 1
	return out


def speechKey(text):
	"""念法只比字：停頓（；，）、空白不算（MathCAT 照 MathML 的分組停頓，LibreOffice 的分組不同）"""
	return re.sub(r"[\s;,，；]+", "", text or "")


# ---- 題目 ----
def loadCases():
	cases = []
	parse = os.path.join(outDir, "rulebook-parse.json")
	word = {}
	wpath = os.path.join(outDir, "rulebook-word.json")
	if os.path.exists(wpath):
		with open(wpath, encoding="utf-8") as f:
			word = {(r["ex"], r["seg"]): r for r in json.load(f)}
	if os.path.exists(parse):
		with open(parse, encoding="utf-8") as f:
			for r in json.load(f):
				if r["status"] in ("ok", "okSystem", "suspect"):
					w = word.get((r["ex"], r.get("seg")))
					cases.append({"src": "規則書 %s-%s" % (r["ex"], r.get("seg")), "brl": r["brl"],
						"word": w.get("back") if w else None})
	with open(os.path.join(HERE, "multiline_e2e.py"), encoding="utf-8") as f:
		tree = ast.parse(f.read())
	for node in tree.body:
		if isinstance(node, ast.Assign) and any(getattr(t, "id", "") == "CASES" for t in node.targets):
			for name, brl in ast.literal_eval(node.value):
				cases.append({"src": "多列 " + name, "brl": brl})
	extra = os.path.join(HERE, "libreoffice-cases.txt")
	if os.path.exists(extra):
		with open(extra, encoding="utf-8") as f:
			for n, line in enumerate(f, 1):
				line = line.split("#", 1)[0].strip()
				if line:
					cases.append({"src": "回報 %d" % n, "brl": line.replace(" / ", "\n")})
	with open(os.path.join(HERE, "roundtrip-cases.json"), encoding="utf-8") as f:
		for n, latex in enumerate(json.load(f)):
			try:
				brl, _ = mathcat(lo.latexToMathMl(latex))
				cases.append({"src": "往返 %d %s" % (n, latex), "brl": brl})
			except Exception as e:
				cases.append({"src": "往返 %d %s" % (n, latex), "brl": None, "error": "MathCAT：%s" % e})
	return cases


def main():
	cases = loadCases()
	sm = comtypes.client.CreateObject("com.sun.star.ServiceManager", dynamic=True)
	desktop = sm.createInstance("com.sun.star.frame.Desktop")
	model = desktop.loadComponentFromURL("private:factory/smath", "_blank", 0, [H.prop(sm, "Hidden", True)])
	t0 = time.time()
	out = []
	try:
		for n, c in enumerate(cases):
			r = dict(c)
			out.append(r)
			if not c.get("brl"):
				r["status"] = "noBrl"
				continue
			try:
				r["latex"] = toLatex(c["brl"])
			except Exception as e:
				r["status"] = "parse"  # 附加元件讀不懂（Word 也一樣，不是 LibreOffice 的問題）
				r["error"] = str(e).split("\n")[0][:200]
				continue
			try:
				src = lo.latexToMathMl(r["latex"])
				r["formula"] = formula = H.toStarMath(sm, desktop, src)
				model.Formula = formula
				back = lo.fixMathMl(H.forRead(H.exportMathMl(sm, model)))
				r["back"], r["speech"] = mathcat(back)
				_, r["speechSrc"] = mathcat(src)
			except Exception as e:
				r["status"] = "error"
				r["error"] = repr(e)[:300]
				continue
			r["lint"] = lint(formula)
			lost = symbols(src) - symbols(back)
			if lost:
				r["lint"].append("符號不見：" + " ".join("%s(U+%04X)" % (ch, ord(ch)) for ch in lost))
			if r["back"] == c["brl"]:
				r["status"] = "same"
			elif c.get("word") and r["back"] == c["word"]:
				r["status"] = "sameAsWord"  # 跟 Word 轉回的一樣（寫法差異是 MathCAT 的，不是 LibreOffice）
			else:
				r["status"] = "differ"
			if speechKey(r["speech"]) != speechKey(r["speechSrc"]):
				r["speechDiffer"] = True
			if n % 100 == 0:
				print("%d/%d %.0f 秒" % (n, len(cases), time.time() - t0), flush=True)
	finally:
		model.close(True)
	write(out, time.time() - t0)


def write(out, secs):
	os.makedirs(outDir, exist_ok=True)
	with open(os.path.join(outDir, "libreoffice-check.json"), "w", encoding="utf-8") as f:
		json.dump(out, f, ensure_ascii=False, indent=1)
	cnt = collections.Counter(r["status"] for r in out)
	lintN = sum(1 for r in out if r.get("lint"))
	speechN = sum(1 for r in out if r.get("speechDiffer"))
	lines = [
		"%d 題，%.0f 秒" % (len(out), secs),
		"統計：" + "、".join("%s %d" % kv for kv in cnt.most_common()),
		"StarMath 有問題的寫法：%d 題；念法跟原本不同：%d 題" % (lintN, speechN),
		"same＝點字跟原本一樣；sameAsWord＝跟 Word 轉回的一樣；differ＝都不一樣；parse＝附加元件讀不懂（跟 LibreOffice 無關）",
		"",
	]

	def show(r):
		lines.append("%s" % r["src"])
		lines.append("  點字     " + (r.get("brl") or "").replace("\n", " / "))
		if r.get("latex"):
			lines.append("  LaTeX    " + r["latex"])
		if r.get("formula"):
			lines.append("  StarMath " + r["formula"])
		if r.get("back") is not None:
			lines.append("  讀回     " + r["back"].replace("\n", " / "))
		if r.get("word"):
			lines.append("  Word     " + r["word"].replace("\n", " / "))
		for x in r.get("lint", []):
			lines.append("  寫法     " + x)
		if r.get("speechDiffer"):
			lines.append("  念法     %s" % r["speech"])
			lines.append("  原本念法 %s" % r["speechSrc"])
		if r.get("error"):
			lines.append("  錯誤     " + r["error"])

	for title, pick in (
		("錯誤", lambda r: r["status"] == "error"),
		("點字不同（differ）", lambda r: r["status"] == "differ"),
		("點字一樣、StarMath 寫法有問題", lambda r: r["status"] != "differ" and r.get("lint")),
		("點字一樣、念法不同", lambda r: r["status"] != "differ" and not r.get("lint") and r.get("speechDiffer")),
	):
		group = [r for r in out if pick(r)]
		if group:
			lines.append("== %s（%d）==" % (title, len(group)))
			for r in group:
				show(r)
			lines.append("")
	with open(os.path.join(outDir, "libreoffice-check.txt"), "w", encoding="utf-8") as f:
		f.write("\n".join(lines) + "\n")
	print("\n".join(lines[:3]))


if __name__ == "__main__":
	main()
