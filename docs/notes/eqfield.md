# 讀 Word 的 EQ 欄位

2026-12-20 做。舊考卷（尤其 .doc）很多算式是 EQ 欄位（`\f` 分數、`\r` 根號、`\x\to` 線段、`\b\lc\{(\a\al(…))` 聯立方程式）。NVDA 走 UIA 時，EQ 欄位是名稱「eq」的圖片，只念「eq」。

## 做法

- `eqfield.py`：EQ 欄位碼 → LaTeX，改寫自 vi-tools `shared.js` 的 `evalWordEq`（版面整理的寫法，`wordEqMath` 開著）。**兩邊要一起改**。不是算式的（注音、圈號、只有字）回傳 None，照 NVDA 原本的樣子。`toMathMl` 用 NVDA 內附的 latex2mathml。
- **跟 vi-tools 不同的一處**：`\o` 裡用 `\s\up` 把 ︵、¯、－→ 往上移疊在字母上（`\o(\s\up 10(︵),\s\do 0(AB))`、`\o\ac(\s\up 8(－→),AB)`）當弧、線段、射線（`_lifted`、`_ARROW` → `\overrightarrow`）；vi-tools 把 `\o` 裡的 `\s\up` 一律當注音丟掉，弧變成「_{AB}」、射線不見。785 種欄位碼裡有 5 種，**vi-tools 之後照著改**。
- 欄位裡再包欄位（分子、分母各是一個 EQ 欄位）：Word 的 `Field.Code.Text` 連裡面的欄位碼一起給（`\x13 EQ … \x15`），`toLatex` 先把這些記號和裡面的「EQ」拿掉，裡面的分數、根號就接在外層裡（vi-tools 讀 docx 是先算好再放進去，結果一樣）。
- `mathtype/uiaword.py`：
  - `isEqField`：UIA 是圖片（50006）、名稱「eq」。
  - `eqMathMlForField`：UIA 位置換成 Word Range（跟 MathType 同一招），`Fields(1)` 是 wdFieldExpression（49）就讀欄位碼。
  - `codeWithScripts`：欄位碼裡用 Word 上標／下標排的字，包成 eqfield 的記號（同 vi-tools `instrScript`）。
- **點字要拿掉 `content`**：NVDA 把圖片類欄位的名稱（「eq」）搬進 `content`；點字的 `_getControlFieldForReportStart` 有 `content` 就只顯示它，不走數學點字（語音照 MathML 念，所以「念對、點字顯示 eq」）。改成數學時 `field.pop("content")`。
- **內層欄位**：NVDA 逐段讀文字時會往外層元素裡面找到內層的 EQ 欄位（語音不念、點字會顯示）。`_isInner`（同一段有別的欄位碼包住它）→ 標成數學但不給 MathML，點字什麼都不顯示，外層已經有整個算式。
- MathType 和 EQ 欄位都掛在 UIA Word 的 `_getControlFieldForUIAObject` 上，改成只掛一次、照開關分派（`addReader`／`removeReader`），拿掉一個不會蓋掉另一個。
- 設定：「讀 Word 的 EQ 欄位算式」`readEqField`，預設開，立刻生效。回報檔的設定那一行也記。
- 沒做：Word 物件模型路線（UIA 設成「只在必要時」）、用 NVDA+Alt+W 修改 EQ 欄位、注音欄位念成字。

## 驗證（2026-12-20）

- 跟 vi-tools：雲端硬碟 73 份有 EQ 算式的 .docx 取出 785 種欄位碼（含 Word 上下標），JS `evalWordEq` 和 `eqfield.toLatex` 的 LaTeX 只差上面那 5 種（算式 728 → 731 種）。
- 點字：731 種經 latex2mathml＋MathCAT 都轉得出來；8 種有中文字（「溶解度」「面積」），點字照留中文（跟 Word 數學式裡打中文一樣）。
- 用 Word 讀（隱藏 Word，跟 NVDA 裡同一段 `codeWithScripts`）：demo 四份（109 瑞豐、115 國三上 A 卷、100 基測 .doc、109 明華）最外層 EQ 欄位 352 個，點字都沒有非點字字元；巢狀的 12 個（√9/√12、√(54/12)、線段/線段）都對；明華 171 個跟讀 XML 一字不差。
- 測試文件：`H:\我的雲端硬碟\視覺障礙輔助科技筆記本\Nemeth\nemethWord\測試檔\EQ欄位測試.docx`，12 種寫法各一個（從考卷複製原本的欄位，含巢狀、弧兩種、射線、聯立、欄位碼裡的 Word 上標、圈號），下一行寫預期點字與念法；重新讀過 12/12 相同（make_eqdoc.py）。
- 程式：`E:\Project\agy-work\20261220-eqfield`（codes.py 取欄位碼、js_eq.mjs 跑 vi-tools、mc_eq.py 轉點字、word_eq.py 用 Word 讀）。
