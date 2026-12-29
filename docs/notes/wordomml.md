# 用物件模型讀 Word 時的 Word 數學式

2026-12-29 做。使用者在 Office 2021（Word 16.0.14334）回報：插入時點字正確，游標移回來就不正確。

## 原因

- NVDA 的 `UIAHandler.shouldUseUIAInMSWord` 遇到 Word 低於 16.0.15000 就不走 UIA，改用 Word 物件模型（NVDAObjects/window/winword.py）。那條路只把 `Equation.DSMT` 物件當數學式，Word 數學式（OMML）只給 `Range.Text`（½＋⅓ 是「\r1\r2\r+\r1\r3\r」）。
- 插入當下正確，是因為 nemethWord 自己把 MathML 交給 MathCAT。
- 較新的 Word 把 NVDA 設定 → 進階 → 使用 UI Automation 存取 Word 改成「只在必要時」，就會走同一條路，可以重現。

## 做法（wordomml.py）

- 掛在 `WordDocumentTextInfo` 的 `getTextWithFields`、`getMathMl`、`moveToCodepointOffset`。走 UIA 時不會用到這個類別，所以不必看版本或設定，一直掛著。
- 範圍裡有 `OMaths` 才處理：照數學式的位置分段（`plan`），文字段照 NVDA 原本的讀法讀，數學段放一個數學欄位＋一個空格。每一段外面的欄位（文件、表格、儲存格、標題）用整個範圍讀出來的那一份。
- **範圍只蓋到數學式的一部分時，`Range.OMaths` 給的是切過的**（½＋⅓ 只給 ½）：碰到邊界時改從整段找。
- 點字把一行分成游標前、游標後兩段讀：游標在數學式裡時，前一段放整個數學式，後一段略過剩下的。
- 在數學式裡左右移動（範圍只有一個字元）照原本的讀；移到數學式開頭時念整個算式。
- 點字游標定位：NVDA 照字數找位置，數學式在點字裡算一個字，`moveTo` 照分段換算；按在算式上，游標到算式開頭。
- 取 MathML 一個約 30 毫秒，同一個位置、同樣的字快取 10 秒；用 nemethWord 插入或修改後清掉。
- 任何一步失敗都退回 NVDA 原本的讀法。
- 回報檔的「按下回報時在」加印這時實際走 UI Automation 還是物件模型（設定值看不出來）。
- 沒做：EQ 欄位在物件模型路線還是讀不到；折行的長算式，游標在第二行中間時點字可能出現兩次。

## 驗證（2026-12-29）

- 隱藏 Word（Microsoft 365）＋假的 TextInfo：E:\Project\agy-work\20261229-wordomml（sim.py、doc.py，用 NVDA-largePrint\app\.venv 的 python 跑）。
- 回報檔附的練習題：7 個數學式都讀到，每個游標位置切成兩段再接起來都跟整段一樣，最慢一段 151 毫秒。
