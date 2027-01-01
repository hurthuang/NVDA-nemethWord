# 用「上標」「下標」格式打的次方、單位、化學式

Word 裡 2²×3² 常常是普通的字加上「上標」格式，NVDA 給語音、點字的都是 `22×32`，意思就錯了。

- `superscript.py`：從 `WordOpenXML` 找出哪幾個字是上標、下標（`levels`）、對到 NVDA 給的字（`align`）、換成念法（`rewrite`）。沒有 import NVDA，大字顯示桌面版的 `app/superscript.py` 是同一份，**先改這裡再複製**。
- `scriptspeech.py`：只有 NVDA 念的時候（`speech.getTextInfoSpeech`）才換；**點字還是原本的字**，Nemeth 的上標、下標記號還沒做。
- 先問 `Range.Font.Superscript`／`Subscript`（1～2 毫秒），有才讀 XML（約 30 毫秒，記住 30 秒）。
- 使用者在 NVDA 開了「報告上標和下標」時不換，照 NVDA 自己的方式念。

## 念法（使用者 2027-01-01 同意）

| 寫法 | 念法 |
|---|---|
| 2²、2³、10⁻³ | 2 的平方、2 的 3 次方、10 的負 3 次方 |
| cm²、cm³（mm、dm、km 一樣） | 平方公分、立方公分 |
| a₁、L甲 | a 下標 1、L 下標 甲 |
| CO₂、H₂SO₄ | C O 2、H 2 S O 4（要有兩種以上的元素，或 O₂、H₂ 這幾個；L₁、P₂V₂ 照下標念） |
| SO₄²⁻、Na⁺ | S O 4 上標 2 負、Na 上標 正 |
| 30º（上標的 o、○） | 30度 |
| 前面看不出底數（中文字、英文字後面的註號） | 上標 1 |
| 游標一個字一個字移動 | 上標 2 |

對不上的上下標不猜，當一般的字念。

## 給大字顯示附加元件

念出去的字串是 `ScriptText`，`spans` 是 `[(從第幾個字, 到第幾個字, ((字, 1／-1／0), …))]`；Word 的 TextInfo 多了 `withScripts(text, spans)`（游標那一行用）。大字畫縮小、抬高的字（core/frame.py `Script`）。

## 沒做

- 用「字元間距 → 位置」升降的字（`w:position`，41 份考卷有 29 處）。
- 樣式裡設的上標、下標。

測試：`E:\Project\word-read-test`（`run.py read|app` 後 `comparesup.py`；`run.py caret` 後 `comparecaret.py`）、大字顯示的 `app/tests/test_superscript.py`。
