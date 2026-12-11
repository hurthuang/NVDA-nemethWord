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
