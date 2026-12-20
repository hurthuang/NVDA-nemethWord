# 多行的 Nemeth：聯立方程式、矩陣、行列式（Nemeth 2022 Rule 19「Use of Enlarged Grouping Symbols」）
# 每一列各自寫放大的括號（括號前加點 6）：
#   聯立方程式  ⠨⠠⠷x+y ⠨⠅ ⠼6        （只有左大括號）
#   矩陣        ⠈⠠⠷⠼1 ⠼0⠈⠠⠾       （元素用空方隔開）
#   小括號矩陣  ⠠⠷…⠠⠾
#   行列式      ⠠⠳a b⠠⠳
# 第一列括號前後可以有別的東西（x ⠨⠅ 矩陣、3 矩陣、行列式 ⠨⠅ ad−bc），其他列只有括號裡的。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
# See the file COPYING.txt for more details.
import csv
import os
import re

try:
	import addonHandler

	addonHandler.initTranslation()
except ImportError:  # 不在 NVDA 裡（tools 的測試）
	def _(s):
		return s

	def pgettext(context, s):
		return s

BLANK = "⠀"

# (左, 右, 種類)；MathCAT 寫成點 6 在前（⠠⠈⠷），也收
_KINDS = [
	("⠨⠠⠷", "⠨⠠⠾", "brace"),
	("⠈⠠⠷", "⠈⠠⠾", "bracket"),
	("⠠⠈⠷", "⠠⠈⠾", "bracket"),
	("⠠⠷", "⠠⠾", "paren"),
	("⠠⠳⠠⠳", "⠠⠳⠠⠳", "dbar"),  # 放大的雙直線（Example 19-35）；比 ⠠⠳ 長，同位置先選它
	("⠠⠳", "⠠⠳", "bar"),
]

# 交給 Word 的 LaTeX；行列式的 vmatrix Word 不收（2026-12-12 實驗），改用 \left| \right|
_ENV = {
	"brace": (r"\begin{cases}", r"\end{cases}"),
	"bracket": (r"\begin{bmatrix}", r"\end{bmatrix}"),
	"paren": (r"\begin{pmatrix}", r"\end{pmatrix}"),
	"bar": (r"\left|\begin{matrix}", r"\end{matrix}\right|"),
	"dbar": (r"\left\|\begin{matrix}", r"\end{matrix}\right\|"),
}

_DELIM = {"brace": (r"\{", r"\}"), "bracket": ("[", "]"), "paren": ("(", ")"), "bar": ("|", "|"),
	"dbar": (r"\|", r"\|")}

# 整個系統先換成一個字母跟括號外面的一起翻，翻完再換回去：學校很少用的希臘大寫字母
# （翻譯器自己的刪節號、句點用了 Ο Ι Ζ，這裡不用）；使用者打了就換下一個
_HOLDERS = [("⠨⠠⠭", "Ξ"), ("⠨⠠⠍", "Μ"), ("⠨⠠⠝", "Ν"), ("⠨⠠⠞", "Τ"), ("⠨⠠⠯", "Χ")]

# 元素以函數名稱結尾（cos、2sin、sin²）：後面的空方不切，接下一個（cos α）
_FUNCS = re.compile(r"\\(sin|cos|tan|cot|sec|csc|log|ln|exp|lim)\s*(\^\{?[^{}]*\}?)?\s*$")


def _relations():
	# 前後要空方的符號（等號、大於小於……）：矩陣元素裡有空方時不能從這裡切開
	rel = {"⠫⠕"}
	path = os.path.join(os.path.dirname(__file__), "nemeth", "data", "symbol.csv")
	try:
		with open(path, encoding="utf-8", newline="") as f:
			for row in csv.reader(f):
				if len(row) > 3:
					n = row[3]
					if len(n) > 2 and n[0] == BLANK and n[-1] == BLANK:
						rel.add(n.strip(BLANK))
	except OSError:
		rel.update({"⠨⠅", "⠐⠅", "⠨⠂"})
	return rel


_REL = None


class SystemError_(Exception):
	"""row：第幾列（1 起算）或 None"""

	def __init__(self, msg, row=None):
		super().__init__(msg)
		self.row = row


def isSystem(text):
	lines = [l for l in text.replace("\r", "").split("\n") if l.strip(BLANK + " ")]
	if len(lines) > 1:
		return True
	# 只有一列的矩陣 A=⠈⠠⠷1 2⠈⠠⠾（單行的放大括號，文法會讀成 ⎡ ⎤ 這兩個字）、一列的聯立方程式
	found = lines and _findOpen(lines[0].replace(" ", BLANK))
	if not found:
		return False
	i, op, cl, kind = found
	return kind == "brace" or cl in lines[0][i + len(op):]


def opensSystem(line):
	"""這一列有放大的左括號（輸入框按 Enter 時用來判斷要換列還是送出）"""
	return any(op in line for op, _, _ in _KINDS)


def _findOpen(line):
	best = None
	for op, cl, kind in _KINDS:
		i = line.find(op)
		# 同一個位置比較長的先（⠨⠠⠷ 裡也有 ⠠⠷）
		if i >= 0 and (best is None or i < best[0] or (i == best[0] and len(op) > len(best[1]))):
			best = (i, op, cl, kind)
	return best


def _splitRow(line, kind, row):
	"""回傳 (括號前, 括號裡, 括號後, 有沒有右括號)"""
	found = _findOpen(line)
	if not found:
		raise SystemError_(_("Row %d has no enlarged grouping symbol (put dot 6 before the grouping symbol)") % row, row)
	i, op, cl, k = found
	if k != kind:
		raise SystemError_(_("The grouping symbol of row %d is different from row 1") % row, row)
	rest = line[i + len(op):]
	# 放大的括號不會一層包一層：取第一個右括號（一行兩個矩陣 [1 2] + [3 4] 才切得開）
	j = rest.find(cl)
	if j < 0:
		# 印刷上只有左邊的括號，點字也只寫左邊（Rule 19「If only the left … is present」）
		return line[:i], rest, "", False
	return line[:i], rest[:j], rest[j + len(cl):], True


def _cells(inner, toLatex, row):
	"""矩陣一列切成元素：用空方切，等號這類前後有空方的符號、cos 這類函數名稱後面的空方不切"""
	global _REL
	if _REL is None:
		_REL = _relations()
	toks = [t for t in inner.split(BLANK) if t]
	cells = []
	join = False  # 下一個接在前一個後面
	for t in toks:
		if t in _REL:
			if not cells:
				raise SystemError_(_("Row %d begins with a comparison sign") % row, row)
			cells[-1] += BLANK + t
			join = True
			continue
		if join:
			cells[-1] += BLANK + t
		else:
			cells.append(t)
		join = False
		try:
			if _FUNCS.search(toLatex(t)):
				join = True
		except Exception:
			pass
	return cells


# 分段函數的 if、otherwise 是文字：不包 \text{} 的話 Word 當成變數 i f，空格也不見了
_WORDS = re.compile(r"(?<![\\A-Za-z])(if|otherwise)(?![A-Za-z])\s*")


def _words(latex):
	return _WORDS.sub(lambda m: "\\text{%s }" % m.group(1), latex)


def _system(lines, toLatex):
	"""好幾列（或一列）的放大括號系統 → (LaTeX, 第一列括號前, 第一列括號後)"""
	first = _findOpen(lines[0])
	if not first:
		raise SystemError_(_("Row 1 has no enlarged grouping symbol (put dot 6 before the grouping symbol)"), 1)
	kind = first[3]
	rows = []
	before = after = ""
	closed = None
	for n, line in enumerate(lines, 1):
		pre, inner, post, cl = _splitRow(line, kind, n)
		if n == 1:
			before, after, closed = pre, post, cl
			# 兩邊都有括號的中括號、小括號、直線是矩陣、行列式（元素用空方隔開）；
			# 只有左邊的（分段函數）、大括號，每一列是一整個式子
			matrix = closed and kind != "brace"
		elif cl != closed:
			raise SystemError_((_("Row %d has an enlarged closing grouping symbol, unlike row 1") if cl
				else _("Row %d has no enlarged closing grouping symbol, unlike row 1")) % n, n)
		elif pre.strip(BLANK) or post.strip(BLANK):
			raise SystemError_(_("Row %d has content outside the grouping symbols; only row 1 may have content there") % n, n)
		inner = inner.strip(BLANK)
		if not inner:
			raise SystemError_(_("Row %d is empty inside the grouping symbols") % n, n)
		try:
			if not matrix:
				cells = [_words(toLatex(inner))]
			else:
				cells = [toLatex(c) for c in _cells(inner, toLatex, n)]
		except SystemError_:
			raise
		except Exception:
			raise SystemError_(_("Cannot understand row %d") % n, n)
		rows.append(cells)
	if matrix:
		widths = {len(r) for r in rows}
		if len(widths) > 1:
			# Translators: %s lists how many entries each row has, e.g. "2, 3".
			raise SystemError_(_("The rows have different numbers of entries (%s)") % pgettext("list", ", ").join(
				str(len(r)) for r in rows), None)
	if matrix or (kind == "brace" and not closed):
		begin, end = _ENV[kind]
	else:
		# 一列一個式子、靠左對齊；括號照印刷（只有左邊的用 \right.）
		left, right = _DELIM[kind]
		begin = r"\left" + left + r"\begin{array}{l}"
		end = r"\end{array}\right" + (right if closed else ".")
	body = r"\\".join("&".join(r) for r in rows)
	return begin + body + end, before, after


def toLatex(text, toLatex):
	"""多行的 Nemeth 轉成 LaTeX；toLatex(一行點字) 是原本的單行轉換"""
	lines = [l.strip(BLANK + " ") for l in text.replace("\r", "").split("\n")]
	lines = [l for l in lines if l]
	if not lines:
		raise SystemError_(_("Nothing typed yet"), None)
	holders = [h for h in _HOLDERS if h[0] not in text]
	systems = []
	if len(lines) > 1:
		system, before, after = _system(lines, toLatex)
		systems.append(system)
		outerBrl = before + holders[0][0] + after
	else:
		# 一行裡可以有好幾個一列的系統（[1 2] + [3 4]）：一個一個換成字母
		rest = lines[0]
		outerBrl = ""
		while True:
			found = _findOpen(rest)
			if not found:
				break
			i, op, cl, kind = found
			j = rest.find(cl, i + len(op))
			end = len(rest) if j < 0 else j + len(cl)
			if len(systems) >= len(holders):
				raise SystemError_(_("Too many matrices in one line"), 1)
			system = _system([rest[i:end]], toLatex)[0]
			outerBrl += rest[:i] + holders[len(systems)][0]
			systems.append(system)
			rest = rest[end:]
		outerBrl += rest
	if len(systems) == 1 and outerBrl == holders[0][0]:
		return systems[0]
	try:
		outer = toLatex(outerBrl)
	except Exception:
		raise SystemError_(_("Cannot understand the part of row 1 outside the grouping symbols"), 1)
	for (brl, tex), system in zip(holders, systems):
		if outer.count(tex) != 1:
			raise SystemError_(_("Cannot understand the part of row 1 outside the grouping symbols"), 1)
		outer = outer.replace(tex, " " + system + " ")
	return outer.strip()


# ── MathCAT 轉回來的點字（修改時填進輸入框）：MathCAT 把整個系統寫在一行，列和列之間是 ⣍ ──
_ROWSEP = "⣍"
_LETTERS = set("⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵⠠")


# MathCAT 的寫法：大括號、左邊沒有右括號的中括號不加點 6；中括號、直線是點 6 在前
_MC_OPEN = [("⠨⠠⠷", "brace"), ("⠠⠈⠷", "bracket"), ("⠈⠠⠷", "bracket"), ("⠠⠳⠠⠳", "dbar"), ("⠳⠳", "dbar"),
	("⠠⠳", "bar"), ("⠨⠷", "brace"), ("⠈⠷", "bracket"), ("⠠⠷", "paren")]
_MC_CLOSE = {"brace": ("⠨⠠⠾", "⠨⠾"), "bracket": ("⠠⠈⠾", "⠈⠠⠾", "⠈⠾"), "paren": ("⠠⠾",),
	"bar": ("⠠⠳",), "dbar": ("⠠⠳⠠⠳", "⠳⠳")}
_NEW = {"brace": ("⠨⠠⠷", "⠨⠠⠾"), "bracket": ("⠈⠠⠷", "⠈⠠⠾"), "paren": ("⠠⠷", "⠠⠾"),
	"bar": ("⠠⠳", "⠠⠳"), "dbar": ("⠠⠳⠠⠳", "⠠⠳⠠⠳")}


def _mcOpener(head):
	"""第一個 ⣍ 前面、還沒關掉的最後一個左括號：(位置, 長度, 種類)"""
	found = []
	for op, kind in _MC_OPEN:
		for m in re.finditer(re.escape(op), head):
			found.append((m.start(), len(op), kind))
	# 同一個位置取長的；從後面往前找還沒關掉的
	found.sort(key=lambda f: (f[0], -f[1]))
	used = set()
	cands = []
	for f in found:
		if any(f[0] < u[0] + u[1] and u[0] < f[0] + f[1] for u in used):
			continue
		used.add(f)
		cands.append(f)
	for pos, ln, kind in reversed(cands):
		op = head[pos:pos + ln]
		if kind in ("bar", "dbar"):
			# 直線左右一樣：前面同樣的直線是單數個，這一個是右邊的；後面還有，就是在第一列裡成對了
			if head[:pos].count(op) % 2 == 0 and op not in head[pos + ln:]:
				return pos, ln, kind
		elif _closeAt(head[pos + ln:], op, kind) is None:
			return pos, ln, kind
	return None


def _closeAt(text, op, kind):
	"""text 裡跟左括號 op 配對的右括號：(位置, 右括號) 或 None。
	放大的括號（有點 6）不會一層包一層，找第一個放大的右括號；一般的括號要算層數"""
	big = "⠠" in op
	closers = [c for c in _MC_CLOSE[kind] if ("⠠" in c) == big]
	if big or kind in ("bar", "dbar"):
		best = None
		for c in closers:
			j = text.find(c)
			if j >= 0 and (best is None or j < best[0]):
				best = (j, c)
		return best
	depth = 0
	k = 0
	while k < len(text):
		if text.startswith(op, k):
			depth += 1
			k += len(op)
			continue
		for c in closers:
			if text.startswith(c, k):
				if depth == 0:
					return k, c
				depth -= 1
				k += len(c)
				break
		else:
			k += 1
	return None


def fromMathcat(brl):
	"""MathCAT 的一行系統改成一列一行的標準寫法；不是系統就原樣回傳"""
	if _ROWSEP not in brl:
		return brl
	first = brl.index(_ROWSEP)
	found = _mcOpener(brl[:first])
	if not found:
		return brl
	pos, ln, kind = found
	op = brl[pos:pos + ln]
	before = brl[:pos]
	rest = brl[pos + ln:]
	after = ""
	closed = False
	# 右括號：在最後一列裡找；前面幾列的一般括號已經成對，從最後一個 ⣍ 後面開始算層數
	last = rest.rindex(_ROWSEP)
	best = _closeAt(rest[last:], op, kind)
	if best:
		j = last + best[0]
		rest, after = rest[:j], rest[j + len(best[1]):]
		closed = True
	newOp, newCl = _NEW[kind]
	if not closed:
		newCl = ""
	matrix = closed and kind != "brace"
	rows = [r.strip(BLANK) for r in rest.split(_ROWSEP)]
	out = []
	for n, r in enumerate(rows):
		if matrix:
			# 元素開頭的數字要數字記號、單獨字母不用英文字母記號（MathCAT 列首的數字沒加 ⠼）
			cells = []
			for c in r.split(BLANK):
				if c.startswith("⠰") and c[1:2] in _LETTERS:
					c = c[1:]
				if c and c[0] in "⠂⠆⠒⠲⠢⠖⠶⠦⠔⠴":
					c = "⠼" + c
				cells.append(c)
			r = BLANK.join(cells)
		# 聯立方程式、分段函數：放大的左括號後面的數字不加數字記號（Rule 25.10）
		line = newOp + r + newCl
		out.append((before + line + after) if n == 0 else line)
	return "\n".join(out)
