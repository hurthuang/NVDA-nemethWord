# 介面翻譯：從程式抽出 _()、pgettext() 的英文原文，更新各語言的 nvda.po，編成 nvda.mo
# 用法：
#   python tools\i18n.py          更新 .po（新的原文加進去、沒用到的拿掉）並編 .mo
#   python tools\i18n.py --check  只檢查：每條都有翻譯、%s {名稱} 這類格式符號兩邊一樣、.mo 是最新的
# .po 與 .mo 都進版控（git archive 打包不會跑這支）。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import ast
import os
import re
import struct
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ADDON = os.path.join(ROOT, "addon")
LOCALE = os.path.join(ADDON, "locale")
SKIP_DIRS = {"lib", "__pycache__", "locale"}
# 不在 NVDA 裡跑的（LibreOffice 內附的 Python），沒有翻譯
SKIP_FILES = {"lo_helper.py"}
FORMAT_RE = re.compile(r"%(?:\([^)]*\))?[-#0 +]*\d*(?:\.\d+)?[sdrfx%]|\{[^{}]*\}")


def sources():
	for d, dirs, files in os.walk(ADDON):
		dirs[:] = sorted(x for x in dirs if x not in SKIP_DIRS)
		for f in sorted(files):
			if f.endswith(".py") and f not in SKIP_FILES:
				yield os.path.join(d, f)


def extract():
	"""[(context 或 None, 原文, [出處], [給譯者的說明])]，照第一次出現的順序"""
	found = {}
	for path in sources():
		with open(path, encoding="utf-8") as f:
			src = f.read()
		lines = src.splitlines()
		rel = os.path.relpath(path, ADDON).replace(os.sep, "/")
		for node in ast.walk(ast.parse(src)):
			if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Name):
				continue
			name, args = node.func.id, node.args
			if name == "_" and len(args) == 1:
				ctx, msg = None, args[0]
			elif name == "pgettext" and len(args) == 2:
				if not isinstance(args[0], ast.Constant):
					continue
				ctx, msg = args[0].value, args[1]
			else:
				continue
			if not (isinstance(msg, ast.Constant) and isinstance(msg.value, str)):
				raise SystemExit("%s:%d: %s() 的引數要是字串常數" % (rel, node.lineno, name))
			key = (ctx, msg.value)
			entry = found.setdefault(key, [ctx, msg.value, [], []])
			entry[2].append("%s:%d" % (rel, node.lineno))
			# 上面連續的註解裡有「# Translators:」就當成給譯者的說明
			i = node.lineno - 2
			comment = []
			while i >= 0 and lines[i].strip().startswith("#"):
				comment.insert(0, lines[i].strip())
				i -= 1
			text = " ".join(c.lstrip("#").strip() for c in comment)
			if "Translators:" in text:
				note = text[text.index("Translators:"):]
				if note not in entry[3]:
					entry[3].append(note)
	return list(found.values())


def _unquote(line):
	return ast.literal_eval(line)


def parsePo(path):
	"""{(context, msgid): msgstr}（不含檔頭）"""
	entries = {}
	cur = {}
	field = None

	def flush():
		if "msgid" in cur and cur["msgid"]:
			entries[(cur.get("msgctxt"), cur["msgid"])] = cur.get("msgstr", "")

	with open(path, encoding="utf-8") as f:
		for line in f:
			line = line.strip()
			m = re.match(r"(msgctxt|msgid|msgstr) (\".*\")$", line)
			if m:
				kw = m.group(1)
				# 新的一條從 msgctxt 開始，沒有 context 的從 msgid 開始
				if kw == "msgctxt" or (kw == "msgid" and field != "msgctxt"):
					flush()
					cur = {}
				field = kw
				cur[kw] = _unquote(m.group(2))
			elif line.startswith('"') and field:
				cur[field] += _unquote(line)
	flush()
	return entries


def _quote(s):
	s = s.replace("\\", "\\\\").replace('"', '\\"').replace("\t", "\\t")
	parts = s.split("\n")
	if len(parts) == 1:
		return '"%s"' % s
	out = ['""']
	for i, p in enumerate(parts):
		if i < len(parts) - 1:
			out.append('"%s\\n"' % p)
		elif p:
			out.append('"%s"' % p)
	return "\n".join(out)


def writePo(path, lang, msgs, old):
	out = [
		'msgid ""',
		'msgstr ""',
		'"Project-Id-Version: nemethWord\\n"',
		'"Language: %s\\n"' % lang,
		'"MIME-Version: 1.0\\n"',
		'"Content-Type: text/plain; charset=UTF-8\\n"',
		'"Content-Transfer-Encoding: 8bit\\n"',
		"",
	]
	for ctx, msgid, refs, notes in msgs:
		for n in notes:
			out.append("#. " + n)
		out.append("#: " + " ".join(refs))
		if FORMAT_RE.search(msgid) and "%" in msgid:
			out.append("#, python-format")
		if ctx is not None:
			out.append("msgctxt " + _quote(ctx))
		out.append("msgid " + _quote(msgid))
		out.append("msgstr " + _quote(old.get((ctx, msgid), "")))
		out.append("")
	with open(path, "w", encoding="utf-8", newline="\n") as f:
		f.write("\n".join(out))


def moBytes(entries):
	"""GNU gettext .mo（little endian）；entries：{(context, msgid): msgstr}，空的翻譯不放"""
	items = {("" if c is None else c + "\x04") + k: v for (c, k), v in entries.items() if v}
	items[""] = "Content-Type: text/plain; charset=UTF-8\n"
	keys = sorted(items, key=lambda k: k.encode("utf-8"))
	ids = [k.encode("utf-8") for k in keys]
	strs = [items[k].encode("utf-8") for k in keys]
	n = len(keys)
	keyStart = 7 * 4 + 16 * n
	idData = b""
	offsets = []
	for s in ids:
		offsets.append((len(s), keyStart + len(idData)))
		idData += s + b"\0"
	valStart = keyStart + len(idData)
	strData = b""
	valOffsets = []
	for s in strs:
		valOffsets.append((len(s), valStart + len(strData)))
		strData += s + b"\0"
	out = struct.pack("<7I", 0x950412DE, 0, n, 7 * 4, 7 * 4 + 8 * n, 0, 0)
	for length, off in offsets + valOffsets:
		out += struct.pack("<2I", length, off)
	return out + idData + strData


def languages():
	if not os.path.isdir(LOCALE):
		return []
	return sorted(d for d in os.listdir(LOCALE) if os.path.isdir(os.path.join(LOCALE, d, "LC_MESSAGES"))
		or os.path.isfile(os.path.join(LOCALE, d, "LC_MESSAGES", "nvda.po")))


def formats(s):
	return sorted(FORMAT_RE.findall(s))


def check(msgs, lang, entries):
	problems = []
	for ctx, msgid, refs, notes in msgs:
		tr = entries.get((ctx, msgid), "")
		if not tr:
			problems.append("%s 沒有翻譯：%r（%s）" % (lang, msgid, refs[0]))
		elif formats(tr) != formats(msgid):
			problems.append("%s 格式符號不一樣：%r → %r" % (lang, msgid, tr))
	return problems


def main():
	only = "--check" in sys.argv
	msgs = extract()
	problems = []
	for lang in languages():
		d = os.path.join(LOCALE, lang, "LC_MESSAGES")
		po = os.path.join(d, "nvda.po")
		mo = os.path.join(d, "nvda.mo")
		old = parsePo(po) if os.path.isfile(po) else {}
		if not only:
			os.makedirs(d, exist_ok=True)
			writePo(po, lang, msgs, old)
			old = parsePo(po)
			with open(mo, "wb") as f:
				f.write(moBytes(old))
		entries = parsePo(po)
		problems += check(msgs, lang, entries)
		keys = {(c, m) for c, m, _r, _n in msgs}
		extra = [k for k in entries if k not in keys]
		if extra:
			problems.append("%s 的 .po 有程式裡沒有的原文 %d 條（先跑一次不帶 --check）" % (lang, len(extra)))
		if not os.path.isfile(mo) or open(mo, "rb").read() != moBytes(entries):
			problems.append("%s 的 nvda.mo 不是最新的（先跑一次不帶 --check）" % lang)
		print("%s：%d 條原文，翻好 %d 條" % (lang, len(msgs), sum(1 for c, m, _r, _n in msgs if entries.get((c, m)))))
	for p in problems:
		print(p)
	sys.exit(1 if problems else 0)


if __name__ == "__main__":
	main()
