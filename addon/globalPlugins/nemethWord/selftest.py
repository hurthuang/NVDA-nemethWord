# 檢查這台 Word 的 LaTeX 方程式認得哪些指令（給測試、回報問題用）
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
# See the file COPYING.txt for more details.
#
# 開一份新文件，把這個附加元件會產生的 LaTeX 指令一個一個交給 Word 轉，記下 Word 沒轉的；
# Word 不認得、但附加元件有備用做法的（wordMath._SPECIAL），再用插入的完整流程試一次。
# 結果寫進 NVDA 記錄檔，念出摘要。做完把新文件關掉（不存）。
import re
import time

import addonHandler
from logHandler import log

from . import wordMath

addonHandler.initTranslation()

lastResult = None  # 最近一次檢查的結果（回報問題寫進回報檔）
FALLBACK_OK = "fallback OK"  # 結果只寫進記錄檔和回報檔，不翻譯

# 結構（解析器會產生的寫法）
_STRUCT = [
	r"\frac{a}{b}", r"\dfrac{a}{b}", r"\sqrt{x}", r"\sqrt[3]{x}", r"x^{2}", r"x_{1}", r"x_{1}^{2}",
	r"\bar{x}", r"\overline{AB}", r"\vec{a}", r"\hat{x}", r"\tilde{x}", r"\dot{x}", r"\ddot{x}",
	r"\overrightarrow{AB}", r"\overleftrightarrow{AB}", r"\overset{\frown}{AB}", r"\overset{\cdot}{3}",
	r"\overset{\rightharpoonup}{AB}", r"\mathbf{v}", r"\mathbf{A}", r"\boldsymbol{v}",
	r"\overset{f\circ g}{\rightarrow}", r"\underset{n\rightarrow\infty}{lim} a", r"\underset{i<j}{\sum} a",
	r"\binom{n}{k}", r"\text{if }x", r"\left( x \right)", r"\left| x \right|", r"\left\| x \right\|",
	r"\left[ x \right]", r"\left\{ \begin{array}{l} x \\ y \end{array} \right.",
	r"\begin{cases} x \\ y \end{cases}", r"\begin{bmatrix} a & b \\ c & d \end{bmatrix}",
	r"\begin{pmatrix} a & b \\ c & d \end{pmatrix}", r"\left|\begin{matrix} a & b \\ c & d \end{matrix}\right|",
	r"\lim_{x \to 0} x", r"\sum_{i=1}^{n} i", r"\prod_{i=1}^{n} i", r"\int_{0}^{1} x", r"\iint f",
	r"\iiint f", r"\oint f", r"\log_{2} x", r"\log x", r"\ln x", r"\sin x", r"\cos x", r"\tan x",
	r"\cot x", r"\sec x", r"\csc x", r"\arcsin x", r"\min x", r"\max x",
]
# 符號（Nemeth 規則書範例轉出來用到的）
_SYMBOLS = (
	"times ldots cdots angle circ square triangle cdot emptyset theta pi alpha beta gamma Gamma mu "
	"kappa tau chi epsilon infty div ast ne to rightarrow leftarrow leftrightarrow Rightarrow Leftarrow "
	"Leftrightarrow longrightarrow longleftarrow Longrightarrow Longleftrightarrow uparrow downarrow "
	"updownarrow nearrow nwarrow searrow swarrow circlearrowleft circlearrowright rightleftarrows "
	"leftharpoonup leftharpoondown rightharpoonup rightharpoondown in notin ni sim approx cong equiv "
	"propto exists forall partial nabla cap cup subset supset pm mp dagger oplus diamond vee wedge neg "
	"geq leq ge le leqq parallel nparallel mid nmid perp bot smile frown blacksquare vdash dashv "
	"fallingdotseq circeq nless ngtr because therefore langle rangle lceil rceil lfloor rfloor implies "
	"iff prime"
).split()

CASES = _STRUCT + [r"a \%s b" % s for s in _SYMBOLS]


# 備用做法的暫代寫法、矩陣的幾種寫法：Word 建出來的結構記進 log（Word 版本不同，建法可能不同）
_PROBES = [
	"\\frac{\ue000\\cdot}{3}", "\\frac{\ue001i<j}{\\sum}", "{{\ue000 3}^{\\cdot}}", r"\check{AB}",
	r"\begin{matrix} a & b \end{matrix}",
	r"\begin{matrix} a & b \\ c & d \end{matrix}",
	r"\begin{matrix}a&b\\c&d\end{matrix}",
	r"\left(\begin{matrix} a & b \\ c & d \end{matrix}\right)",
	r"\begin{array}{cc} a & b \\ c & d \end{array}",
	r"\matrix{a&b\\c&d}",
	r"\begin{cases} x \\ y \end{cases}",
	r"\left\{ x \right.",
	# 只有一欄的 matrix：Office 2024 各列併成一格（12-15），多放一欄暫代再刪掉
	r"\begin{matrix}x+y=6\\x-y=2\end{matrix}",
	"\\begin{matrix}x+y=6&\ue002\\\\x-y=2&\ue002\\end{matrix}",
]


def _probe(app, doc):
	for latex in _PROBES:
		try:
			doc.Content.Delete()
			app.Selection.SetRange(0, 0)
			om = wordMath._build(app, latex, raw=True)
			r = om.Range
			try:
				omml = wordMath._ommlOf(om)
			except Exception:
				omml = wordMath._mathXml(r.WordOpenXML)
			log.info("nemethWord selftest probe %r -> text %r\n%s" % (latex, r.Text, wordMath._mathXml(omml)[:3000]))
		except Exception as e:
			log.info("nemethWord selftest probe %r -> error: %s" % (latex, e))


def run(app):
	"""回傳 (結果清單, 摘要)。結果每筆 (LaTeX, Word 留下的指令, 備用做法結果)"""
	t0 = time.time()
	orig = app.ActiveDocument
	doc = app.Documents.Add()
	results = []
	try:
		for latex in CASES:
			left = []
			fallback = None
			try:
				doc.Content.Delete()
				app.Selection.SetRange(0, 0)
				om = wordMath._build(app, latex, raw=True)
				left = wordMath.leftoverCommands(om.Range.Text or "")
			except Exception as e:
				left = ["error: %s" % e]
				log.info("nemethWord selftest: %r" % latex, exc_info=True)
			need = [c for c, rx in wordMath._SPECIAL.items() if rx.search(latex)]
			for c in need:
				wordMath._support[c] = not any(t.startswith("\\" + c) for t in left)
			if left:
				# 用插入的完整流程再試一次（附加元件有備用做法的會成功）
				try:
					doc.Content.Delete()
					app.Selection.SetRange(0, 0)
					om, built = wordMath.insertLatex(app, latex)
					rest = wordMath.leftoverCommands(built)
					wordMath.ommlToMathMl(app, om)
					fallback = "fallback failed (left %s)" % " ".join(rest) if rest else FALLBACK_OK
				except Exception as e:
					fallback = "fallback error: %s" % e
					log.info("nemethWord selftest fallback: %r" % latex, exc_info=True)
			results.append((latex, left, fallback))
		_probe(app, doc)
	finally:
		try:
			doc.Close(0)
		except Exception:
			log.exception("nemethWord selftest: close document")
		try:
			orig.Activate()
		except Exception:
			pass
	bad = [r for r in results if r[1]]
	fixed = [r for r in bad if r[2] == FALLBACK_OK]
	lines = ["nemethWord selftest: Word %s (%s), %d cases, Word left %d, fallback OK %d, %.1f s" % (
		getattr(app, "Build", "?"), getattr(app, "Version", "?"), len(results), len(bad), len(fixed), time.time() - t0)]
	for latex, left, fb in bad:
		lines.append("  %s -> left %s%s" % (latex, " ".join(left), "; " + fb if fb else ""))
	log.info("\n".join(lines))
	global lastResult
	lastResult = "\n".join([time.strftime("%H:%M")] + lines)
	names = []
	for latex, left, fb in bad:
		if fb == FALLBACK_OK:
			continue
		# 留下的字常黏著後面的字母（\binomnk）：用測試的 LaTeX 裡對得上的指令名稱
		for t in left:
			cmds = [c for c in re.findall(r"\\[A-Za-z]+", latex) if t.startswith(c)]
			name = max(cmds, key=len) if cmds else t
			if name not in names:
				names.append(name)
	summary = _("Check finished: %d math commands; Word supports all of them") % len(results) if not bad else (
		_("Check finished: %d math commands; Word does not support %d") % (len(results), len(bad))
		+ (_(", of which %d are already handled by the add-on") % len(fixed) if fixed else "")
		+ (_(". Not handled yet: %s") % pgettext("list", ", ").join(names[:12])
			+ (_(" and more") if len(names) > 12 else "") if names else "")
		+ _(". Details are in the NVDA log"))
	return results, summary
