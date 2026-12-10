"""Nemeth 上下標層級整理（解析前的前處理）。

依據 BANA《Nemeth Braille Code for Mathematics and Science Notation》2022 版第 14 章：

	§14.3/14.4 層級指示符是「絕對」的：⠘ 第一層上標、⠰ 第一層下標、⠘⠘ 上標的上標、
	           ⠘⠰ 上標的下標、⠰⠘ 下標的上標、⠰⠰ 下標的下標……；⠐ 回到基線。
	§14.6      省略指示符的數字下標：基線上的字母（可帶撇號）或縮寫函式名，後面直接接數字，
	           例如 ⠭⠂ = x₁、⠇⠕⠛⠆ = log₂、⠭⠂⠨⠆ = x₁.₂、⠭⠄⠂ = x′₁。
	§14.7      上下標裡的縮寫逗號 ⠪ 保持原層級（x_{i,j} = ⠭⠰⠊⠪⠚）。
	§14.8.2    一般逗號（⠠ 後接空格）與標點指示符 ⠸⠲ 回到基線；數字裡的逗號保持原層級。
	§14.8.3    空格回到基線。
	§14.8.4    縮寫函式名後面的空格保持函式所在的層級；函式帶上下標時，空格回到函式所在的層級
	           （例如 a^{log_a b} = ⠁⠘⠇⠕⠛⠘⠰⠁⠀⠃，b 仍在上標）。
	§14.8.7    比較符號後面的空格保持原層級（∫_{u=a} = ⠮⠰⠥⠀⠰⠨⠅⠀⠁）。
	§14.10.1   數字下標省略指示符時，後面不需要 ⠐。
	§14.11     同時有上下標時先寫下標（x_a^n = ⠭⠰⠁⠘⠝、x₁² = ⠭⠂⠘⠆）。

這裡把上下標改寫成成對的私用字元，文法只需要認這些成對符號，不必再猜上標在哪裡結束。
含 ⠘⠰⠐ 的多格符號（箭頭、ℓ、⌈⌉ 等）整個保留不拆。

尚未處理（高中少見）：§14.8.5 分節長數字中的空格、§14.8.6 刪節號與長破折號前後的空格、
§14.8.4 形狀符號後的空格、§14.5 左上下標。
"""

SUP_O = ""
SUP_C = ""
SUB_O = ""
SUB_C = ""
SCRIPT_COMMA = ""  # §14.7 縮寫逗號

LEVEL_CHARS = {"⠘": "sup", "⠰": "sub"}
BASELINE = "⠐"
SPACE = "⠀"
COMMA = "⠠"
CONTRACTED_COMMA = "⠪"
PRIME = "⠄"
DECIMAL = "⠨"
PUNCT_INDICATOR = "⠸⠲"

LETTERS = set("⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵")
DIGITS = set("⠴⠂⠆⠒⠲⠢⠖⠶⠦⠔")

# 縮寫函式名（長的放前面）
FUNCTIONS = [
	"⠁⠗⠉⠎⠊⠝", "⠁⠗⠉⠉⠕⠎", "⠁⠗⠉⠞⠁⠝",  # arcsin arccos arctan
	"⠎⠊⠝⠓", "⠉⠕⠎⠓", "⠞⠁⠝⠓",  # sinh cosh tanh
	"⠎⠊⠝", "⠉⠕⠎", "⠞⠁⠝", "⠉⠕⠞", "⠎⠑⠉", "⠉⠎⠉",
	"⠇⠕⠛", "⠑⠭⠏", "⠇⠊⠍", "⠍⠁⠭", "⠍⠊⠝", "⠙⠑⠞",
	"⠇⠝",
]

# 成對的結構符號：開頭 -> 收尾（中間符號）。用來在作者漏寫 ⠐ 時，於結構收尾處自動關閉裡面開的上下標
# （§14.9.1 要求這時要寫層級指示符，這裡是容錯）。
OPENERS = {
	"⠷": ("⠾",), "⠹": ("⠌", "⠼"), "⠜": ("⠻",),
}


def _build_opaque(symbols):
	"""含層級字元的多格符號，解析時整個保留。"""
	result = []
	for s in symbols:
		core = s.strip(SPACE)
		if len(core) >= 2 and any(c in core for c in "⠘⠰⠐"):
			result.append(core)
	return sorted(set(result), key=len, reverse=True)


def _build_comparisons(symbols):
	"""A8M 符號表裡前後帶空格的符號就是比較符號（= < > ≠ ≤ ≥ ≈ → …）。"""
	return {s.strip(SPACE) for s in symbols if len(s) > 2 and s.startswith(SPACE) and s.endswith(SPACE)}


class LevelNormalizer:
	def __init__(self, symbols=()):
		self.opaque = _build_opaque(symbols)
		self.comparisons = _build_comparisons(symbols)

	def _match_opaque(self, s, i, at_script):
		for sym in self.opaque:
			if s.startswith(sym, i):
				first = sym[0]
				# ⠘、⠰ 開頭的符號（⋰、⋱、∷）只有前面是空格或開頭時才當符號，否則當層級指示符
				if first in LEVEL_CHARS and not (i == 0 or s[i - 1] == SPACE):
					continue
				# ⠐ 開頭的符號在上下標裡時，⠐ 是回基線
				if first == BASELINE and at_script:
					continue
				return sym
		return None

	@staticmethod
	def _function_at(s, i):
		after_letter = i > 0 and s[i - 1] in LETTERS
		for f in FUNCTIONS:
			if s.startswith(f, i):
				j = i + len(f)
				if j < len(s) and s[j] in LETTERS:
					continue
				# 緊接在字母後面（例如 icos x）時，要後面接空格、層級指示符或數字下標才當函式名，
				# 避免把一般的字母串誤認成函式
				if after_letter and not (j < len(s) and (s[j] == SPACE or s[j] in LEVEL_CHARS or s[j] in DIGITS)):
					continue
				return f
		return None

	def _after_comparison(self, s, i):
		"""位置 i 的空格前面，是不是剛好是一個比較符號（可帶層級指示符）。§14.8.7"""
		p = i - 1
		while p >= 0 and s[p] != SPACE:
			p -= 1
		token = s[p + 1:i].lstrip("⠘⠰⠐")
		return token in self.comparisons

	@staticmethod
	def _numeric_subscript_at(s, i):
		"""§14.6：基線上的字母（可帶撇號）後面直接接數字。傳回數字下標的結尾位置，不是則傳回 None。"""
		n = len(s)

		def decimal_at(k):
			# ⠨⠂ 也是「>」：學生省略比較符號前後的空格時很常見，所以不把它當小數點加 1
			return s[k] == DECIMAL and k + 1 < n and s[k + 1] in DIGITS and s[k + 1] != "⠂"

		starts_number = s[i] in DIGITS or decimal_at(i)
		if not starts_number or i == 0:
			return None
		p = i - 1
		while p >= 0 and s[p] == PRIME:
			p -= 1
		if p < 0 or s[p] not in LETTERS:
			return None
		# 字母前面是箭頭、形狀等符號的前綴時，字母其實是符號的一部分
		if p > 0 and s[p - 1] in "⠫⠈⠸":
			return None
		j = i
		while j < n:
			if s[j] in DIGITS:
				j += 1
			elif decimal_at(j) or (s[j] == COMMA and j + 1 < n and s[j + 1] in DIGITS):
				j += 2  # 小數點、數字裡的逗號
			else:
				break
		return j

	def normalize(self, s):
		out = []
		stack = []  # 目前開著的上下標，例如 ["sup", "sub"]
		groups = []  # 結構符號堆疊：(收尾符號們, 開頭時的 stack 深度)
		func_level = None  # 剛讀過函式名時，函式所在的層級（list）
		func_depth_base = None
		numeric_sub_end = -1  # 上一個省略指示符的數字下標結束位置
		i, n = 0, len(s)

		def set_level(path):
			# 先關到共同前綴，再開新的
			k = 0
			while k < len(stack) and k < len(path) and stack[k] == path[k]:
				k += 1
			while len(stack) > k:
				t = stack.pop()
				out.append(SUP_C if t == "sup" else SUB_C)
			for t in path[k:]:
				stack.append(t)
				out.append(SUP_O if t == "sup" else SUB_O)

		def close_to(depth):
			while len(stack) > depth:
				t = stack.pop()
				out.append(SUP_C if t == "sup" else SUB_C)

		while i < n:
			c = s[i]

			sym = self._match_opaque(s, i, bool(stack))
			if sym:
				out.append(sym)
				i += len(sym)
				func_level = None
				continue

			# 層級指示符：連續的 ⠘⠰ 組成一條絕對路徑（§14.4）
			if c in LEVEL_CHARS:
				j = i
				path = []
				while j < n and s[j] in LEVEL_CHARS:
					path.append(LEVEL_CHARS[s[j]])
					j += 1
				# 指示符後面緊接空格或結尾，不是真的上下標，原樣保留
				if j >= n or s[j] == SPACE:
					out.append(s[i:j])
					i = j
					continue
				set_level(path)
				i = j
				continue

			# ⠐：在上下標裡是回基線（§14.8.1）；緊接在省略指示符的數字下標後面時也是回基線
			# （§14.11.2 x1"~2），直接略過；其他在基線上的 ⠐ 交給文法（修飾符號等）
			if c == BASELINE and (stack or i == numeric_sub_end):
				set_level([])
				func_level = None
				i += 1
				continue

			# 空格（§14.8.3、14.8.4、14.8.7）
			if c == SPACE:
				# 空格後面重述同一層的層級指示符：空格兩邊仍在同一個上下標裡（§14.8.3 後段，
				# 例如 e~sin x ~.k a 的「=」仍在上標）。不先回基線，直接切到指示符的層級。
				j = i
				while j < n and s[j] == SPACE:
					j += 1
				path = []
				k = j
				while k < n and s[k] in LEVEL_CHARS:
					path.append(LEVEL_CHARS[s[k]])
					k += 1
				if stack and path and path[0] == stack[0] and k < n and s[k] != SPACE:
					set_level(path)
					out.append(s[i:j])
					i = k
					func_level = None
					continue
				if func_level is not None:
					set_level(func_level)
				elif stack and self._after_comparison(s, i):
					pass
				else:
					set_level([])
				func_level = None
				out.append(c)
				i += 1
				continue

			if stack:
				# 一般逗號後接空格、標點指示符：回到基線（§14.8.2）
				if c == COMMA and (i + 1 >= n or s[i + 1] == SPACE):
					set_level([])
					out.append(c)
					i += 1
					continue
				if s.startswith(PUNCT_INDICATOR, i):
					set_level([])
					out.append(PUNCT_INDICATOR)
					i += len(PUNCT_INDICATOR)
					continue
				# 縮寫逗號保持層級（§14.7）
				if c == CONTRACTED_COMMA:
					out.append(SCRIPT_COMMA)
					i += 1
					continue

			# 函式名
			f = self._function_at(s, i)
			if f:
				out.append(f)
				i += len(f)
				func_level = list(stack)
				func_depth_base = len(stack)
				continue

			# 省略指示符的數字下標（§14.6，只限基線上的字母）
			if not stack:
				j = self._numeric_subscript_at(s, i)
				if j is not None:
					out.append(SUB_O + s[i:j] + SUB_C)
					i = j
					numeric_sub_end = j
					continue

			# 結構符號：收尾時關掉結構裡面開的上下標
			if groups and c in groups[-1][0]:
				closers, depth = groups[-1]
				close_to(depth)
				if c == closers[-1]:
					groups.pop()
				out.append(c)
				i += 1
				if func_level is not None and len(stack) < len(func_level):
					func_level = None
				continue
			if c in OPENERS:
				groups.append((OPENERS[c], len(stack)))
				out.append(c)
				i += 1
				continue

			out.append(c)
			i += 1
			# 函式名後面接了上下標以外的內容，就不再是「函式後面的空格」
			if func_level is not None and len(stack) == func_depth_base:
				func_level = None

		set_level([])
		return "".join(out)
