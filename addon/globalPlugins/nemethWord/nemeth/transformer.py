import os

from lark import Transformer

from .utils import nemeth2symbol_with_priority


class Nemeth2TexTransformer(Transformer):
	def __init__(self, *args, **kwargs):
		super().__init__(*args, **kwargs)
		BASE_DIR = os.path.dirname(__file__)
		data_folder = os.path.join(BASE_DIR, "data")

		data_path = "number.csv"
		map = nemeth2symbol_with_priority(os.path.join(data_folder, data_path))
		self.number = sorted(list(map.items()), key=lambda i: -len(i[0]))

		data_path = "letter.csv"
		map = nemeth2symbol_with_priority(os.path.join(data_folder, data_path))
		self.letter = sorted(list(map.items()), key=lambda i: -len(i[0]))

		data_path = "symbol.csv"
		map = nemeth2symbol_with_priority(os.path.join(data_folder, data_path))
		self.symbol = sorted(list(map.items()), key=lambda i: -len(i[0]))

	def translate(self, string, map):
		for key, value in map:
			string = string.replace(key, value)
		return string

	def curly_brace(self, items):
		result = []
		for item in items:
			if not len(item) == 1:
				item = r"{" + item + r"}"
			result.append(item)
		return result

	def exp(self, items):
		return "".join(items)

	@staticmethod
	def _scriptBase(items):
		r"""上下標的底是 \overrightarrow{…}、\overleftrightarrow{…}（向量、射線、直線）時改寫成 \overset：
		Word 會把 groupChr 後面接的 ^、_ 做成放在正上方、正下方（跟 \overbrace 一樣），
		向量的平方 ⠐⠁⠣⠫⠕⠻⠘⠆ 變成 a 上面疊 → 和 2（12-15 這台 Microsoft 365 實測）"""
		base = items[0].strip()
		for cmd, ch in ((r"\overrightarrow{", r"\rightarrow"), (r"\overleftrightarrow{", r"\leftrightarrow")):
			if base.startswith(cmd) and base.endswith("}"):
				depth = 0
				for i, c in enumerate(base[len(cmd) - 1:], len(cmd) - 1):
					depth += {"{": 1, "}": -1}.get(c, 0)
					if depth == 0:
						break
				if i == len(base) - 1:
					return [r"\overset{" + ch + "}{" + base[len(cmd):-1] + "}"] + list(items[1:])
		return items

	def exp_sup(self, items):
		items = self.curly_brace(self._scriptBase(items))
		return items[0] + r"^" + items[1]

	def exp_sub(self, items):
		items = self.curly_brace(self._scriptBase(items))
		return items[0] + r"_" + items[1]

	def exp_sup_simple(self, items):
		items = self.curly_brace(items)
		return items[0] + r"^" + items[1]

	def exp_subsup(self, items):
		items = self.curly_brace(self._scriptBase(items))
		return items[0] + r"_" + items[1] + r"^" + items[2]

	def exp_supsub(self, items):
		# 不同時的上下標（§14.11.2）：上標比下標靠近底數
		items = self.curly_brace(self._scriptBase(items))
		return r"{" + items[0] + r"^" + items[1] + r"}_" + items[2]

	def script_comma(self, items):
		return ","

	def exp_sub_simple(self, items):
		items = self.curly_brace(items)
		return items[0] + r"_" + items[1]

	def exp_under(self, items):
		return r"\underset{" + items[1] + r"}{" + items[0] + r"}"

	def exp_over(self, items):
		# 上面是一槓（MathCAT 把 \bar 寫成 ⠐x⠣⠤⠻）：寫成 \bar，Word 才會做成上橫線，不是上面放減號
		if items[1].strip() == "-":
			return r"\bar{" + items[0] + r"}"
		# 上面是完整的箭頭 ⠫⠒⠒⠕、⠫⠪⠒⠒⠕（射線、直線的另一種寫法）：跟縮寫的一樣寫，
		# Office 2024 不認得的時候才能一起換成別的寫法（wordMath._GEO）
		arrow = {r"\rightarrow": r"\overrightarrow", r"\leftrightarrow": r"\overleftrightarrow"}.get(items[1].strip())
		if arrow:
			return arrow + r"{" + items[0] + r"}"
		return r"\overset{" + items[1] + r"}{" + items[0] + r"}"

	def exp_underover(self, items):
		return r"\overset{" + items[2] + r"}{\underset{" + items[1] + r"}{" + items[0] + r"}}"

	def exp_subsup_symbol(self, items):
		symbol = self.translate(items[0], self.symbol)
		return symbol.strip() + r"_{" + items[1] + r"}^{" + items[2] + r"}"

	def exp_underover_symbol(self, items):
		symbol = self.translate(items[0], self.symbol)
		return symbol.strip() + r"_{" + items[1] + r"}^{" + items[2] + r"}"

	def exp_frac(self, items):
		return r"\frac{" + items[0] + r"}{" + items[1] + r"}"

	def exp_mixed_number(self, items):
		return items[0] + r"\frac{" + items[1] + r"}{" + items[2] + r"}"

	def exp_sqrt(self, items):
		return r"\sqrt{" + items[0] + r"}"

	def exp_root(self, items):
		return r"\sqrt[" + items[0] + r"]{" + items[1] + r"}"

	def exp_line(self, items):
		return r"\overleftrightarrow{" + items[0] + r"}"

	def exp_line_segment(self, items):
		return r"\overline{" + items[0] + r"}"

	def exp_arc(self, items):
		return r"\overset{\frown}{" + items[0] + r"}"

	def exp_binom(self, items):
		return r"\binom{" + items[1] + r"}{" + items[0] + "}"

	def exp_binom_nemeth(self, items):
		# Nemeth 二項式係數 ⠷n⠩k⠾（MathCAT 也這樣寫），上面先
		return r"\binom{" + items[0] + r"}{" + items[1] + "}"

	def exp_limit(self, items):
		return r"\lim_{{" + items[0] + r"} \to {" + items[1] + r"}}"

	def exp_interm(self, items):
		return items[0]

	def exp_curly_brace(self, items):
		return r"\{" + "".join(items) + r"\}"

	def exp_square_bracket(self, items):
		return r"[" + "".join(items) + r"]"

	def exp_parenthesis(self, items):
		return r"(" + "".join(items) + r")"

	def const(self, items):
		return "".join(items)

	def EN_UPPERCASE(self, items):
		result = self.translate(items.replace("⠠", ""), self.letter).upper()
		return result

	def EN_BOLD(self, items):
		# 粗體字母（向量）⠸⠰⠧、粗斜體 ⠸⠨⠰⠧：translator 先換成 \ue0b0／\ue0b1（⠰ 才不會被當成下標）
		letter = self.translate(items[1:].replace("⠠", ""), self.letter)
		if "⠠" in items:
			letter = letter.upper()
		return (r"\mathbf{" if items[0] == "\ue0b0" else r"\boldsymbol{") + letter + "}"

	def EN_LOWERCASE(self, items):
		result = self.translate(items, self.letter)
		return result

	def EN_UPPERCASE_CONTINUE(self, items):
		try:
			uppercases, lowercases = items.split("⠠⠄")
		except ValueError:
			uppercases = items
			lowercases = ""
		uppercases = uppercases.strip("⠠")
		result = self.translate(uppercases, self.letter).upper() + self.translate(lowercases, self.letter)
		return result

	def NUMBER(self, items):
		result = self.translate(items.replace("⠼", ""), self.number)
		return result

	def operand(self, items):
		return "".join(items)

	def OPERAND(self, items):
		result = self.translate(items, self.symbol)
		return result

	def other(self, items):
		return "".join(items)

	def OTHER(self, items):
		result = self.translate(items, self.symbol)
		return result
