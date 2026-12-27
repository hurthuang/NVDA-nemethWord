# nemeth：Nemeth 點字轉 LaTeX 的解析器

這個資料夾複製自 [Access8Math](https://github.com/tsengwoody/Access8Math) 的
`addon/globalPlugins/Access8Math/lib/nemeth`（master，最後一次修改 d9205ba，2024-08-16），
作者 Tseng Woody，依 GNU General Public License version 2 授權（見附加元件裡的 COPYING.txt）。
它用的 lark 在 `../lib/lark`（1.3.1，MIT 授權，見那裡的 LICENSE）。

## nemethWord 改了什麼

2026-12-07（上下標；也提供給 Access8Math 作者）：
- 新增 `levels.py`：解析前照 Nemeth 規則（BANA《Nemeth Code》2022 第 14 章）把上下標的層級指示符改寫成成對的記號
- `grammar.py`、`transformer.py`：上下標只認成對記號；上下標同時出現、上下標裡的逗號
- `translator.py`：解析前呼叫 levels；log、sin 等字母串轉成 `\log`、`\sin`；parser 改用 earley

2026-12-10：
- `grammar.py`、`transformer.py`：Nemeth 二項式 `⠷n⠩k⠾` → `\binom`；上面是一槓的寫成 `\bar`
- `translator.py`：開頭的英文字母指示符 ⠰ 拿掉；MathCAT 的撇號 `⠸⠄` 當 `⠄`；
  `\slash`、`\second` 換成 `/`、`''`（Word 不認得這兩個指令）

2026-12-12（用 Nemeth 2022 規則書的範例測試後修的）：
- `grammar.py`：斜分數線 ⠸⠌ 也可以當分數線（繁分數）；根號、加了記號的字（x̄）後面可以接上下標；
  `lim` 的箭頭也認 ⠫⠒⠒⠕
- `translator.py`：解析前改寫——縮寫箭頭 ⠫⠕、開頭的左下標（原子序）、相鄰絕對值 ⠳⠐⠳、
  小數點開頭 ⠼⠨、基線上的分隔 ⠐（+2 −⠐ +3、r⠐5）、MathCAT 的英文字母指示符 ⠰、撇號後的等號、
  刪節號 ⠄⠄⠄（`\ldots`）、除法餘數 ⠄⠄⠄⠄⠄⠄（`\cdots`）、句點 ⠸⠲（拿掉）；
  解析後：填空 ⠿ → `\square`、x̄ → `\bar{x}`、Word 不認得的指令（`\cent` 等）換成符號、逗號＋8

2026-12-14：
- `transformer.py`：上面是完整箭頭 ⠫⠒⠒⠕、⠫⠪⠒⠒⠕ 的也寫成 `\overrightarrow`、`\overleftrightarrow`
  （原本是 `\overset{\rightarrow}`），跟縮寫箭頭一樣，Office 2024 才能一起處理（見 `../wordMath.py` 的 `_GEO`）

2026-12-15（向量；大考點字的向量都寫成 harpoon ⠫⠒⠒⠈⠕）：
- `grammar.py`、`transformer.py`：上面是 harpoon ⠫⠒⠒⠈⠕ 的不再寫成 `\vec`（Word 顯示成普通箭頭），
  改走一般的上方加字 `\overset{\rightharpoonup}`；粗體字母 ⠸⠰ → `\mathbf`、粗斜體 ⠸⠨⠰ → `\boldsymbol`；
  `\overrightarrow`、`\overleftrightarrow` 後面接上下標時改寫成 `\overset{\rightarrow}`
  （Word 會把 groupChr 後面的 ^、_ 放到正上方、正下方）
- `translator.py`：粗體字母的 ⠸⠰ 先換成私用字元（⠰ 才不會被當成下標）；
  上面是縮寫箭頭的 ⠣⠫⠕⠻ 換成完整的 ⠣⠫⠒⠒⠕⠻，後面才能接上下標（向量的平方）

2026-12-25：
- 比號 ⠐⠂ 寫成 ∶（U+2236，MathCAT 念「比」、點字轉回 ⠐⠂），冒號 ⠸⠒ 寫成 :（時間、集合、f: A → B）；原本兩個都變成冒號。
  `data/symbol.csv` 冒號改成 ⠸⠒，不再先換成 ⠐⠂；`levels.py` ⠸⠒ 跟句點一樣回到基線（x^n: 原本讀錯）；
  `translator.py` 冒號後面的英文字母指示符 ⠰ 拿掉
