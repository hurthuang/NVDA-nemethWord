# 讀 Microsoft 方程式 3.0（MTEF 3）

2026-12-20 做。舊考卷（.doc 為主）很多算式是 Microsoft 方程式 3.0（ProgID `Equation.3`）。Word 2018 年起拿掉了方程式編輯器（安全性更新），物件還在、只能看預覽圖；NVDA 讀不到內容。物件裡的 `Equation Native` 是 MTEF 3，跟 MathType 的 MTEF 5 很像，所以接在 MathType 的轉換器上。

## 做法

- `mathtype/mtconv/mtef.py` 的 `Reader3` 讀 MTEF 3，`_fix3` 把記錄樹改成 MTEF 5 的寫法，`tomathml.py` 不用分版本。
- 讀 Word：UIA 路線 `uiaword.py` 的 `PROG_IDS` 加 `Equation.3`；物件模型路線 NVDA 只把 `Equation.DSMT` 交給 mathType 模組，`mathtype/__init__.py` 的 `_patchObjectModel` 把 `Equation.3` 的 progid 改報成 `Equation.DSMT4`。
- 修改（NVDA+Alt+W）：`wordMath._isMathType` 也認 `Equation.3`，跟 MathType 一樣換成 Word 數學式、Ctrl+Z 換回。

## MTEF 3 跟 MTEF 5 不同的地方

格式參考 LibreOffice `starmath/source/mathtype.cxx`（它會匯入方程式 3.0）；樣板與變化碼的意思用考卷裡的物件對過。

- 5 個位元組的開頭（版本 3、平台、產品、版本、子版本），沒有程式名稱、沒有行內旗標（當行內）。
- 每筆記錄第一個位元組：低 4 位元是類型、高 4 位元是選項（0x80 微調位置、0x10 字元：函數名稱候選／一行：空的、0x20 字元後面有裝飾）。字元固定 16 位元，字元碼跟 MTEF 5 一樣（Unicode＋MathType 私用區）；空白是 EB00～EB08（MTEF 5 是 EF00～EF08），可伸縮直線是 EC07、EC08。
- 樣板選擇碼多了 5 種區間括號，後面的編號都不一樣（括號 0～7 相同；根號 0x0D、分數 0x0E、上下標 0x0F、頂線 0x11、上面寫字的箭頭 0x12～0x14、積分 0x15～0x1A、Σ∏ 等 0x1D～0x26、lim 0x27、長除法 0x28、斜分數 0x29、左邊的上下標 0x2C、上方箭頭 0x2F）。
- 括號的變化碼：0 兩邊都有、1 只有左邊、2 只有右邊。上下標：0 上標、1 下標、2 上下標，子物件都是 下標、上標。
- 上方箭頭 0x2F：變化碼 1 →（射線）、2 ↔（直線）。2 是看 102 大樹那份 docx 的預覽圖（多邊形兩頭都有尖端）確定的；LibreOffice 兩種都匯入成同一個組合字元。
- 幾次方根但根指數空著（考卷裡標成幾次方根的 2 個都是）：當平方根。
- 考卷裡的寫法：全形＋－＝（）１２（中文輸入法打的）換成半形，－ 換成 −；左邊的上下標後面沒有東西時（√((−4)²) 有人這樣打）當一般上下標（`tomathml.prescripts`，MTEF 5 一樣受用）。

## 驗證（2026-12-20）

- 資料：雲端硬碟掃描清單（`版面整理demo\Word考卷\掃描結果.tsv`）裡有方程式 3.0 的 265 份考卷，不同的物件 3,200 個（出現 7,681 次）全部讀得出來、MathCAT 都轉得出點字。
- 跟 LibreOffice 匯入的比 MathCAT Nemeth 點字（45 份、2,969 個）：相同 2,724；不同的逐類看過，都是 LibreOffice 那邊的問題或寫法不同：全等 ≅ 換成別的符號、帶分數沒有帶分數記號、聯立方程式只剩第一列、`ax²` 當成 "ax" 整串的平方、f(x) 中間多空方、∠B=∠E 等號前後沒空方、全形符號照原樣、絕對值不見。
- MathType（MTEF 5）沒有變：考卷裡 3,623 個 MathType 物件改前改後 MathML 一字不差。
- 修改：三份 demo docx（112 福誠、109 瑞豐、113 國一混合）每 5 個試一個，共 22 個換成 Word 數學式後轉回點字一樣、Ctrl+Z 都換回（`tools/mathtype_edit_check.py`，用 LibreOffice 內附的 Python＋NVDA 的 comtypes 跑）。
- 測試文件：`H:\我的雲端硬碟\視覺障礙輔助科技筆記本\Nemeth\nemethWord\測試檔\方程式3.0測試.docx`，20 種寫法各一個（從考卷複製原本的物件），下一行寫預期點字與念法（pick.py 挑、make_doc.py 用 Word 組）。
- 程式與比對結果：`E:\Project\agy-work\20261220-equation3`（collect.py 收集物件、compare_lo.py 跟 LibreOffice 比、regress5.py 比 MTEF 5）。

## 還沒做

- vi-tools 版面整理的 `mathtype.js` 照這裡移植（同一套對照）。
- 方程式 3.0 在 .doc 裡的預覽圖不在物件裡（在 Data stream），沒拿來比對。
