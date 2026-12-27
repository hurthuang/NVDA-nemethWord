import re

from lark import Lark

from .grammar import grammar, data
from .levels import LevelNormalizer
from .transformer import Nemeth2TexTransformer


# 縮寫函式名：解析出來是一串字母，轉成 LaTeX 的函式指令（\log、\sin…），
# MathJax 才會用正體排版，MathCAT／A8M 也才會當函式念，不會拼成 l o g。
_FUNCTIONS = sorted(
	["arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "sin", "cos", "tan", "cot", "sec", "csc",
	"log", "ln", "exp", "max", "min", "det"],
	key=len, reverse=True,
)
# 不是接在反斜線（LaTeX 指令）或其他字母後面的一整段字母
_LOWER_DIGITS = set("⠴⠂⠆⠒⠲⠢⠖⠶⠦⠔")
_LETTER_RUN_RE =re.compile(r"(?<![\\A-Za-z])[A-Za-z]+")


# Word 的 LaTeX 輸入不認得的指令 → 符號（從符號表查）
_WORD_UNKNOWN = {"cent": "¢", "pounds": "£", "S": "§", "Circle": "○", "backslash": "∖", "Proportion": "∷",
	"Angstroem": "Å", "rightangle": "∟", "corresponds": "≙", "sphat": "^", "multimapinv": "⟜"}
_WORD_UNKNOWN_RE = re.compile(r"\\(%s)(?![A-Za-z])\s*" % "|".join(sorted(_WORD_UNKNOWN, key=len, reverse=True)))


def _mark_functions(text):
	def repl(m):
		run = m.group(0)
		nxt = text[m.end():m.end() + 1]
		if run in _FUNCTIONS:
			return "\\" + run + " "
		# 函式名接在字母後面（例如 icos x），後面要接空格或上下標才算
		if nxt in (" ", "^", "_"):
			for f in _FUNCTIONS:
				if run.endswith(f) and len(run) > len(f):
					return run[:-len(f)] + "\\" + f + " "
		return run
	return _LETTER_RUN_RE.sub(repl, text)


class Nemeth2LaTeXTranslator:
	def __init__(self, lexer="contextual", parser="lalr", **kwargs):
		self.transformer = Nemeth2TexTransformer()
		self.parser = Lark(grammar, start='start', parser='earley', lexer='dynamic')
		# self.parser = Lark(grammar, parser=parser, lexer=lexer)
		self.normalizer = LevelNormalizer(data["symbol"])

	def translate(self, data):
		# 等號、小於、大於打在最前面（推導的下一行「= 3x+1」，2026-12-17 使用者回報）：
		# 前面沒空方，⠨⠅ 會讀成 κ、⠨⠂ 讀成 .1。前面補一個空方（結果會 strip 掉）。
		# 後面又接關係符號的不補（⠨⠅⠀⠨⠅⠀⠼⠆ 是 κ = 2）；後面沒東西的（單獨一個 κ）也不補
		if re.match(r"(?:⠨⠅|⠐⠅|⠨⠂)⠀(?!⠨⠅|⠐⠅|⠨⠂|⠌|⠈⠱|⠀|$)", data):
			data = "⠀" + data
		# 開頭的英文字母指示符 ⠰（MathCAT 單獨一個字母會加，例如 ⠰⠠⠁）拿掉；
		# 但後面接數字時是左下標（原子序 ⠰⠔⠆⠘⠆⠒⠦⠐⠠⠥ = ²³⁸₉₂U），要留著（2026-12-12 使用者回報）
		if data.startswith("⠰"):
			if data[1:2] in _LOWER_DIGITS:
				# 文法要下標前面有東西：前面補一個空方（結果會 strip 掉）
				data = "⠀" + data
			else:
				data = data[1:]
		# 粗體字母 ⠸⠰⠧（向量常用粗體，Rule 7）、粗斜體 ⠸⠨⠰⠧（MathCAT 對 \boldsymbol 的寫法）：
		# ⠰ 會被當成下標、⠸ 會被當成句點，先換成私用字元，文法的 EN_BOLD 再認
		data = re.sub(r"⠸(⠨?)⠰(?=⠠?[⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵])",
			lambda m: "\ue0b1" if m.group(1) else "\ue0b0", data)
		# 右指箭頭的縮寫 ⠫⠕（Nemeth Rule 21.2 Example 21-8，教材與 vi-tools 都用這個）：
		# 符號表只有完整的 ⠫⠒⠒⠕。前後要是空方或頭尾，才不會吃到 ⠣⠫⠕⠻（射線）這類
		data = re.sub(r"(?:(?<=⠀)|^)⠫⠕(?=⠀|$)", "⠫⠒⠒⠕", data)
		# 上面是縮寫箭頭的射線、向量 ⠣⠫⠕⠻ 也換成完整的：走一般的上方加字（transformer.exp_over 一樣寫成
		# \overrightarrow），後面才能接上下標（向量的平方 ⠐⠁⠣⠫⠕⠻⠘⠆，原本解析失敗）
		data = data.replace("⠣⠫⠕⠻", "⠣⠫⠒⠒⠕⠻")
		# 相鄰的兩個絕對值 |x||y| 寫成 ⠳⠭⠳⠐⠳⠽⠳（中間的 ⠐ 是分隔用，Rule 24 Example 24-19、MathCAT 也這樣寫），
		# 文法不認得；沒有 ⠐ 的 ⠳⠳ 是雙直線 ‖。換成空方（LaTeX 裡的空格 Word 不管）（2026-12-12 使用者回報）
		data = data.replace("⠳⠐⠳", "⠳⠀⠳")
		# MathCAT 把 Word 數學式裡的 ' 寫成 apostrophe ⠸⠄；數學式裡就是撇號 ⠄（符號表沒有 ⠸⠄）
		data = data.replace("⠸⠄", "⠄")
		# MathCAT 在撇號後面的等號前不空方（u′⠨⠅⠀）：⠨⠅ 前面沒空方會讀成 κ，補一個
		data = re.sub(r"⠄(?=(?:⠨⠅|⠐⠅|⠨⠂)⠀)", "⠄⠀", data)
		# 英文字母指示符 ⠰：MathCAT 在單獨的字母前面會加（⠬⠰⠧、⠈⠷⠰⠭⠈⠾）。
		# 前面是空方、運算符號、左括號時不可能是下標（沒有底），拿掉。
		# 但下標裡有空方時，空方後面要重寫 ⠰（x_{a b} 寫成 ⠭⠰⠁⠀⠰⠃，levels.py）：前一個字還在上下標裡就留著
		def letterInd(m):
			if data[m.start() - 1] == "⠀":
				prev = data[:m.start() - 1].rstrip("⠀").rsplit("⠀", 1)[-1]
				lv = max(prev.rfind("⠘"), prev.rfind("⠰"))
				# 前一個字停在下標（⠰ 前面有底，不是另一個英文字母指示符），而且沒有回基線
				if lv > 0 and prev[lv] == "⠰" and prev[lv - 1] not in "⠀⠬⠤⠷" and prev.rfind("⠐") < lv:
					return m.group(0)
			return ""

		data = re.sub(r"(?<=[⠀⠬⠤⠷])⠰(?=⠠?[⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵](?![⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵]))", letterInd, data)
		# 冒號後面單獨的字母，MathCAT 也會加（x^n: y 寫成 ⠭⠘⠝⠸⠒⠰⠽）；冒號不會有下標
		data = re.sub(r"(?<=⠸⠒)⠰(?=⠠?[⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵](?![⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵]))", "", data)
		# 小數點開頭的數 .35 寫成 ⠼⠨⠒⠢（Rule 3）：文法的數字要數字記號後面直接接數字，拿掉 ⠼ 照 . 35 讀
		data = re.sub(r"⠼(?=⠨[⠴⠂⠆⠒⠲⠢⠖⠶⠦⠔])", "", data)
		# 基線上的 ⠐ 當分隔（Rule 24）：+2 − +3 寫成 ⠬⠆⠤⠐⠬⠒、r⠐5 是 r 乘 5（不是下標 r₅）。
		# 在上下標裡的 ⠐ 是回基線，不動
		def sep(m):
			word = data[:m.start()].rsplit("⠀", 1)[-1]
			lv = max(word.rfind("⠘"), word.rfind("⠰"))
			return m.group(0) if lv >= 0 and word.rfind("⠐") < lv else "⠀"

		data = re.sub(r"(?<=[⠬⠤])⠐(?=[⠬⠤])", sep, data)
		data = re.sub(r"(?<=[⠁⠃⠉⠙⠑⠋⠛⠓⠊⠚⠅⠇⠍⠝⠕⠏⠟⠗⠎⠞⠥⠧⠺⠭⠽⠵])⠐(?=⠨?[⠴⠂⠆⠒⠲⠢⠖⠶⠦⠔])", sep, data)
		# 刪節號 ⠄⠄⠄（1, 2, …, 10）和句點 ⠸⠲：文法會讀成三撇 ''' 和底線 \_。
		# 先換成用不到的希臘大寫字母（Ο omicron、Ι iota）一起翻，翻完再換回去（規則書範例測試，2026-12-12）
		marks = {}
		if "⠨⠠⠕" not in data and "⠨⠠⠊" not in data and "⠨⠠⠵" not in data:
			data, n1 = re.subn(r"(?:(?<=[⠀⠷⠘⠰⠐⠬⠤⠪])|^)⠄⠄⠄(?=[⠀⠠⠾⠸⠻⠬⠤⠪]|$)", "⠨⠠⠕", data)
			# 除法的餘數 13÷5=2⋯3：教材寫六點 ⠄⠄⠄⠄⠄⠄（夾在數字中間）
			data, n3 = re.subn(r"(?<=[⠴⠂⠆⠒⠲⠢⠖⠶⠦⠔])⠄⠄⠄⠄⠄⠄⠼?(?=[⠴⠂⠆⠒⠲⠢⠖⠶⠦⠔])", "⠨⠠⠵⠀⠼", data)  # 後面的數字不要變成下標
			if n3:
				marks["Ζ"] = r"\cdots "

			def period(m):
				# 標點記號 ⠸ 會回到基線；換成字母後要自己補基線記號 ⠐，不然句點跑進上下標（x^{2.}）
				word = data[:m.start()].rsplit("⠀", 1)[-1]
				lv = max(word.rfind("⠘"), word.rfind("⠰"))
				return ("⠐" if lv >= 0 and word.rfind("⠐") < lv else "") + "⠨⠠⠊"

			data, n2 = re.subn(r"⠸⠲(?=⠀|$)", period, data)
			if n1:
				marks["Ο"] = r"\ldots "
			if n2:
				# 句點不放進數學式：放了 MathCAT 轉回來會寫成 ⠨⠐，讀不回來（規則書整圈測試）；
				# 文件裡的句點打在數學式外面
				marks["Ι"] = ""
		data = self.normalizer.normalize(data)
		result = self.transformer.transform(self.parser.parse(data)).strip()
		for k, v in marks.items():
			result = result.replace(k, v)
		# 一般省略記號 ⠿（填空題的「?」，Rule 11、教材「省略記號」）：符號表給的是全形等號 ﹦，寫成方框
		result = result.replace("﹦", r"\square ")
		# 字母上的橫線 ⠭⠱（x̄，Rule 15 縮寫形式）：符號表給的是橫線字元 ―，Word 當成另一個字，改成上橫線
		result = re.sub(r"(\\[A-Za-z]+|[A-Za-z0-9])\s*―", r"\\bar{\1}", result)
		# Word 不認得的 LaTeX 指令：換成符號本身（規則書整圈測試，Word 顯示成 \cent 這幾個字）
		result = _WORD_UNKNOWN_RE.sub(lambda m: _WORD_UNKNOWN[m.group(1)], result)
		# 斜線 ⠸⠌ 解析成 \slash，Word 不認得（會變成 \slash 這幾個字），寫成 /
		result = re.sub(r"\\slash\b\s*", "/", result)
		# 兩撇 ⠄⠄ 解析成 \second，Word 也不認得，寫成 ''
		result = re.sub(r"\\second\b\s*", "''", result)
		# 逗號 ⠠ 後面接 8（⠦）會被讀成開單引號 ⠠⠦（‘）：1,800 變 1‘00、(5,8) 變 (5‘)。
		# 數字後面不會直接開單引號，改回逗號＋8（2026-12-12 Word 往返測試找到）
		result = re.sub(r"(\d)‘", r"\1,8", result)
		return _mark_functions(result)
