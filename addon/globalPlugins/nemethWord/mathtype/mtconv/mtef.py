# MTEF 5（MathType 6、7 的方程式格式）讀取：二進位 → 記錄樹
# 格式參考 Design Science 的 MTEF 5 說明，與 jure/mathtype（MIT）的讀法
import struct

END, LINE, CHAR, TMPL, PILE, MATRIX, EMBELL, RULER, FONT_STYLE_DEF, SIZE = range(10)
FULL, SUB, SUB2, SYM, SUBSYM, COLOR, COLOR_DEF, FONT_DEF, EQN_PREFS, ENCODING_DEF = range(10, 20)
FUTURE = 100

OPT_NUDGE = 0x08
OPT_CHAR_EMBELL = 0x01
OPT_CHAR_FUNC_START = 0x02
OPT_CHAR_ENC_CHAR_8 = 0x04
OPT_CHAR_ENC_CHAR_16 = 0x10
OPT_CHAR_ENC_NO_MTCODE = 0x20
OPT_LINE_NULL = 0x01
OPT_LINE_LSPACE = 0x04
OPT_LP_RULER = 0x02


class Node:
	__slots__ = ("kind", "options", "children", "attrs")

	def __init__(self, kind, options=0):
		self.kind = kind
		self.options = options
		self.children = []
		self.attrs = {}

	def __repr__(self):
		return "<%s %s %d>" % (self.kind, self.attrs, len(self.children))


class Reader:
	def __init__(self, data):
		self.d = data
		self.p = 0

	def u8(self):
		v = self.d[self.p]
		self.p += 1
		return v

	def u16(self):
		v = struct.unpack_from("<H", self.d, self.p)[0]
		self.p += 2
		return v

	def stringz(self):
		e = self.d.index(b"\0", self.p)
		s = self.d[self.p:e]
		self.p = e + 1
		return s.decode("latin-1")

	def mtuint(self):
		v = self.u8()
		if v == 0xFF:
			v = self.u16()
		return v

	def nudge(self):
		dx, dy = self.u8(), self.u8()
		if dx == 128 and dy == 128:
			dx, dy = self.u16(), self.u16()
		return dx, dy

	def ruler(self):
		n = self.u8()
		for _ in range(n):
			self.u8()
			self.u16()

	def records(self):
		"""讀一串記錄，直到 END；回傳 Node 清單（不含 END）"""
		out = []
		while self.p < len(self.d):
			r = self.record()
			if r is None:
				break
			if r is not False:
				out.append(r)
		return out

	def record(self):
		t = self.u8()
		if t == END:
			return None
		if t == LINE:
			o = self.u8()
			n = Node("line", o)
			if o & OPT_NUDGE:
				self.nudge()
			if o & OPT_LINE_LSPACE:
				self.u16()
			if o & OPT_LP_RULER:
				self.ruler()
			if not o & OPT_LINE_NULL:
				n.children = self.records()
			else:
				n.attrs["null"] = True
			return n
		if t == CHAR:
			o = self.u8()
			n = Node("char", o)
			if o & OPT_NUDGE:
				self.nudge()
			n.attrs["typeface"] = (self.u8() + 128) & 0xFF
			n.attrs["mtcode"] = None if o & OPT_CHAR_ENC_NO_MTCODE else self.u16()
			if o & OPT_CHAR_ENC_CHAR_8:
				n.attrs["fontpos"] = self.u8()
			elif o & OPT_CHAR_ENC_CHAR_16:
				n.attrs["fontpos"] = self.u16()
			if o & OPT_CHAR_EMBELL:
				n.attrs["embell"] = [e.attrs["embell"] for e in self.records() if e.kind == "embell"]
			return n
		if t == TMPL:
			o = self.u8()
			n = Node("tmpl", o)
			if o & OPT_NUDGE:
				self.nudge()
			n.attrs["selector"] = self.u8()
			v = self.u8()
			if v & 0x80:
				v = (v & 0x7F) | (self.u8() << 8)
			n.attrs["variation"] = v
			n.attrs["topt"] = self.u8()
			n.children = self.records()
			return n
		if t == PILE:
			o = self.u8()
			n = Node("pile", o)
			if o & OPT_NUDGE:
				self.nudge()
			n.attrs["halign"] = self.u8()
			n.attrs["valign"] = self.u8()
			if o & OPT_LP_RULER:
				self.ruler()
			n.children = self.records()
			return n
		if t == MATRIX:
			o = self.u8()
			n = Node("matrix", o)
			if o & OPT_NUDGE:
				self.nudge()
			n.attrs["valign"] = self.u8()
			n.attrs["h_just"] = self.u8()
			n.attrs["v_just"] = self.u8()
			rows, cols = self.u8(), self.u8()
			n.attrs["rows"], n.attrs["cols"] = rows, cols
			n.attrs["row_parts"] = [self.u8() for _ in range((rows + 4) // 4)]
			n.attrs["col_parts"] = [self.u8() for _ in range((cols + 4) // 4)]
			n.children = self.records()
			return n
		if t == EMBELL:
			o = self.u8()
			n = Node("embell", o)
			if o & OPT_NUDGE:
				self.nudge()
			n.attrs["embell"] = self.u8()
			return n
		if t == RULER:
			self.ruler()
			return False
		if t == FONT_STYLE_DEF:
			self.mtuint()
			self.u8()
			return False
		if t == SIZE:
			s = self.u8()
			if s == 101:
				self.u16()
			elif s == 100:
				self.u8()
				self.u16()
			else:
				self.u8()
			n = Node("size")
			n.attrs["lsize"] = s
			return n
		if t in (FULL, SUB, SUB2, SYM, SUBSYM):
			n = Node("size")
			n.attrs["lsize"] = t - FULL
			return n
		if t == COLOR:
			self.mtuint()
			return False
		if t == COLOR_DEF:
			o = self.u8()
			for _ in range(4 if o & 1 else 3):
				self.u16()
			if o & 4:
				self.stringz()
			return False
		if t == FONT_DEF:
			self.mtuint()
			self.stringz()
			return False
		if t == EQN_PREFS:
			self.eqnPrefs()
			return False
		if t == ENCODING_DEF:
			self.stringz()
			return False
		if t >= FUTURE:
			n = self.mtuint() if t == 102 else self.u8()
			if t == 102:
				self.stringz()
				self.stringz()
			else:
				self.p += n
			return False
		raise ValueError("unknown record %d at %d" % (t, self.p - 1))

	def eqnPrefs(self):
		self.u8()  # options

		def nibbles(count):
			# 每個值：單位 1 個 nibble，再一串 nibble 到 0xF 為止；高半位元組先讀，結束後對齊位元組
			half = None
			for _ in range(count):
				first = True
				while True:
					if half is None:
						b = self.u8()
						nib, half = b >> 4, b & 0xF
					else:
						nib, half = half, None
					if first:
						first = False
						continue
					if nib == 0xF:
						break
		nibbles(self.u8())
		nibbles(self.u8())
		for _ in range(self.u8()):
			if self.u8():
				self.u8()


def parse(mtef):
	"""MTEF 5 資料（不含 28 位元組 OLE 標頭）→ (是否行內, 最上層記錄清單)"""
	if mtef[0] != 5:
		raise ValueError("MTEF version %d" % mtef[0])
	r = Reader(mtef)
	r.p = 5
	r.stringz()  # application key
	inline = r.u8() == 1
	return inline, r.records()


def fromEquationNative(stream):
	hl = struct.unpack_from("<H", stream, 0)[0]
	return parse(stream[hl:])
