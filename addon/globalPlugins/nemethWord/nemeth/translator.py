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
_LETTER_RUN_RE = re.compile(r"(?<![\\A-Za-z])[A-Za-z]+")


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
		# 開頭的英文字母指示符 ⠰（MathCAT 單獨一個字母會加，例如 ⠰⠠⠁）：開頭不會是下標，拿掉
		if data.startswith("⠰"):
			data = data[1:]
		# MathCAT 把 Word 數學式裡的 ' 寫成 apostrophe ⠸⠄；數學式裡就是撇號 ⠄（符號表沒有 ⠸⠄）
		data = data.replace("⠸⠄", "⠄")
		data = self.normalizer.normalize(data)
		result = self.transformer.transform(self.parser.parse(data)).strip()
		# 斜線 ⠸⠌ 解析成 \slash，Word 不認得（會變成 \slash 這幾個字），寫成 /
		result = re.sub(r"\\slash\b\s*", "/", result)
		# 兩撇 ⠄⠄ 解析成 \second，Word 也不認得，寫成 ''
		result = re.sub(r"\\second\b\s*", "''", result)
		# 逗號 ⠠ 後面接 8（⠦）會被讀成開單引號 ⠠⠦（‘）：1,800 變 1‘00、(5,8) 變 (5‘)。
		# 數字後面不會直接開單引號，改回逗號＋8（2026-12-12 Word 往返測試找到）
		result = re.sub(r"(\d)‘", r"\1,8", result)
		return _mark_functions(result)
