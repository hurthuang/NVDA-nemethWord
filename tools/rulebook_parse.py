# 規則書範例測試第 1 步：Nemeth 2022 規則書每個範例的點字丟給解析器，看讀不讀得懂（不開 Word）
#
# 用法：python rulebook_parse.py <nemeth2022.txt> <輸出資料夾> [附加元件 globalPlugins\nemethWord 資料夾]
# 輸出：<輸出資料夾>\rulebook-parse.json（每一段）、rulebook-parse.txt（統計與讀不懂的）
#
# nemeth2022.txt 是規則書轉出的文字檔（latin-1；點字用電腦點字 ASCII，空方是 · 或空白），
# 範例的數學在 _% … _: 之間。
#
# Copyright (C) 2026 hurt
# This file is covered by the GNU General Public License version 2.
import collections
import importlib.util
import json
import os
import re
import sys
import time

BLANK = "⠀"
# 北美電腦點字 ASCII（NABCC），第 i 個字元是點位值 i
_NABCC = " A1B'K2L@CIF/MSP\"E3H9O6R^DJG>NTQ,*5<-U8V.%[$+X!&;:4\\0Z7(_?W]#Y)="
_ASCII2BRL = {ch: chr(0x2800 + i) for i, ch in enumerate(_NABCC)}
for a, b in (("~", "^"), ("`", "@"), ("{", "["), ("|", "\\"), ("}", "]"), ("·", " ")):
	_ASCII2BRL[a] = _ASCII2BRL[b]


def toUnicode(s):
	out = []
	for ch in s:
		u = _ASCII2BRL.get(ch.upper())
		if u is None:
			return None
		out.append(u)
	return "".join(out)


def examples(text):
	"""(範例編號, 標題, [段落])；段落是 _% 和 _: 之間的點字，一行一個字串"""
	heads = list(re.finditer(r"Example (\d+-\d+)[:.]?\s*([^\r\n]*)", text))
	for n, m in enumerate(heads):
		end = heads[n + 1].start() if n + 1 < len(heads) else len(text)
		block = text[m.end():end]
		segs = []
		for s in re.finditer(r"_%(.*?)_:", block, re.S):
			lines = [l.strip(" ·\t") for l in s.group(1).replace("\r", "").split("\n")]
			# 頁碼（「19-8」）、節號（「25.8.2」，PDF 轉文字時混進來的）、空行不算
			lines = [l for l in lines if l and not re.fullmatch(r"\d+-\d+", l)
				and not re.match(r"\d+(\.\d+)+(\s|$)", l)]
			if lines:
				segs.append(lines)
		yield m.group(1), m.group(2).strip(), segs


def main():
	src, outDir = sys.argv[1], sys.argv[2]
	addonDir = sys.argv[3] if len(sys.argv) > 3 else os.path.join(
		os.environ["APPDATA"], "nvda", "addons", "nemethWord", "globalPlugins", "nemethWord")
	sys.path.insert(0, os.path.join(addonDir, "lib"))
	sys.path.insert(0, addonDir)
	from nemeth.translator import Nemeth2LaTeXTranslator
	spec = importlib.util.spec_from_file_location("multiline", os.path.join(addonDir, "multiline.py"))
	ml = importlib.util.module_from_spec(spec)
	spec.loader.exec_module(ml)
	tr = Nemeth2LaTeXTranslator()

	def line(b):
		return tr.translate(b + BLANK).strip()

	with open(src, encoding="latin-1") as f:
		text = f.read()
	rows = []
	t0 = time.time()
	for num, title, segs in examples(text):
		if not segs:
			rows.append({"ex": num, "title": title, "status": "noMath"})
			continue
		for k, lines in enumerate(segs, 1):
			r = {"ex": num, "seg": k, "title": title, "ascii": "\n".join(lines)}
			brl = [toUnicode(l) for l in lines]
			if any(b is None for b in brl):
				r["status"] = "notAscii"
				rows.append(r)
				continue
			brl = [b.replace(" ", BLANK).strip(BLANK) for b in brl]
			r["brl"] = "\n".join(brl)
			if len(brl) > 1 and ml.opensSystem(brl[0]):
				# 系統底下接的文字（「Solution: …」）不算：只取開頭連續有放大括號的那幾列
				k2 = 1
				while k2 < len(brl) and ml.opensSystem(brl[k2]):
					k2 += 1
				if k2 < len(brl):
					r["dropped"] = brl[k2:]
					brl = brl[:k2]
					r["brl"] = "\n".join(brl)
			multi = len(brl) > 1
			r["lines"] = len(brl)
			t = time.time()
			try:
				if (multi and ml.opensSystem(brl[0])) or (not multi and ml.isSystem(brl[0])):
					r["latex"] = ml.toLatex(r["brl"], line)
					r["status"] = "okSystem"
				elif multi:
					r["status"] = "spatial"  # 好幾行、不是放大括號的系統：直式、表格、斷行，先不測
				else:
					r["latex"] = line(brl[0])
					r["status"] = "ok"
			except Exception as e:
				r["status"] = "fail"
				r["error"] = str(e).split("\n")[0][:200]
				col = getattr(e, "column", None)
				if isinstance(col, int):
					r["col"] = col
					b = brl[0]
					r["at"] = b[max(0, col - 4):col - 1] + "【" + b[col - 1:col] + "】" + b[col:col + 3]
			# 解析器沒出錯、但結果裡有不認得的點字留下的痕跡：\_（不認得的 ⠸）、三撇（⠄⠄⠄）、全形字
			if r["status"].startswith("ok") and re.search(r"\\_|'''|[\uff00-\uffff\ufe50-\ufe6f]", r["latex"]):
				r["status"] = "suspect"
			r["sec"] = round(time.time() - t, 2)
			rows.append(r)
	os.makedirs(outDir, exist_ok=True)
	with open(os.path.join(outDir, "rulebook-parse.json"), "w", encoding="utf-8") as f:
		json.dump(rows, f, ensure_ascii=False, indent=1)
	cnt = collections.Counter(r["status"] for r in rows)
	out = ["範例 %d 個、段落 %d 段，%.0f 秒" % (len({r["ex"] for r in rows}), len(rows), time.time() - t0),
		"統計：" + "、".join("%s %d" % kv for kv in cnt.most_common()), ""]
	# 讀不懂的：依讀不懂的那一方歸類
	fails = [r for r in rows if r["status"] == "fail"]
	byCell = collections.Counter(r.get("at", "?")[r.get("at", "?").find("【"):][:3] for r in fails)
	out.append("讀不懂的那一方（前 30）：" + "  ".join("%s×%d" % kv for kv in byCell.most_common(30)))
	out.append("")
	for r in fails:
		out.append("%s-%s %s" % (r["ex"], r["seg"], r["title"]))
		out.append("  " + r["ascii"].replace("\n", " / "))
		out.append("  " + r["brl"].replace("\n", " / "))
		out.append("  " + (r.get("at") or r["error"]))
	sus = [r for r in rows if r["status"] == "suspect"]
	if sus:
		out += ["", "讀得懂但結果可疑的："]
		for r in sus:
			out.append("  %s-%s %s：%s → %s" % (r["ex"], r["seg"], r["title"], r["brl"].replace("\n", " / "), r["latex"]))
	slow = sorted((r for r in rows if r.get("sec", 0) > 3), key=lambda r: -r["sec"])
	if slow:
		out += ["", "超過 3 秒的："] + ["  %s-%s %.1f 秒" % (r["ex"], r["seg"], r["sec"]) for r in slow]
	with open(os.path.join(outDir, "rulebook-parse.txt"), "w", encoding="utf-8") as f:
		f.write("\n".join(out) + "\n")
	print(out[0])
	print(out[1])


if __name__ == "__main__":
	main()
