# nemethWord：在 Word 用 Nemeth 點字寫數學式（測試版）

給視障學生在 Word 作答用的 NVDA 附加元件。學生用點字打 Nemeth 數學式，附加元件把它變成 Word 原生的數學式；老師直接看到一般的數學式，不用懂點字。LibreOffice Writer 也可以用（見「LibreOffice Writer」一節）。

> 這是測試版（beta）。只在少數電腦上試過，請先存檔再用；遇到問題歡迎回報。

## 需求

- NVDA：目前只在 NVDA 2026.3 測過。念出與點字用 NVDA 內建的 MathCAT。
- Word：Microsoft 365 的 Word，或 Word 2021 以後的版本（桌面版；方程式要能用 LaTeX 輸入）。Word 2019 以前不能用，按 NVDA+Alt+W 會提醒。目前在 Microsoft 365 與 Office 2024 試過。
- 或 LibreOffice Writer（用 LibreOffice 內附的 Python，要跟 NVDA 一樣是 Python 3.13；目前在 LibreOffice 26 試過）。

## 安裝

到 [Releases](https://github.com/hurthuang/NVDA-nemethWord/releases) 下載最新的 `nemethWord-<版本>.nvda-addon`，在檔案上按 Enter，照 NVDA 的提示安裝並重新啟動 NVDA。

NVDA 啟動後會在背景檢查一次有沒有新版本，有新版才會問要不要下載安裝。從 NVDA 附加元件商店安裝的話，更新交給商店。

## 快速鍵

| 按鍵 | 功能 |
|---|---|
| NVDA+Alt+W | 打開輸入框，輸入 Nemeth 數學式；游標在數學式上時是修改那個數學式（Word、LibreOffice Writer） |
| NVDA+Alt+Shift+W | 念出游標所在的數學式；按兩下進入數學式瀏覽 |
| NVDA+Alt+M | 在 Word 裡，游標在數學式上時進入數學式互動（不在數學式上時照 NVDA 原本的功能） |

快速鍵可以在 NVDA 的「輸入手勢」裡修改（類別「Nemeth 數學式輸入」）。

## 怎麼打

在 Word 文件裡按 NVDA+Alt+W，會跳出「輸入 Nemeth 數學式」的輸入框：

- 點字顯示器：直接用點字鍵打，空白鍵是空方。
- 一般鍵盤：F D S J K L 是點 1 2 3 4 5 6，幾個鍵同時按、全部放開時打出一方；空白鍵是空方。
- 倒退鍵刪除前一方，方向鍵移動。
- Enter 插入，Ctrl+Enter 換行（聯立方程式、矩陣用），Esc 取消。

按 Enter 時會先檢查讀不讀得懂：讀不懂就不插入，輸入框留著，游標移到讀不懂的那一方，可以改了再按 Enter。插入後會念出這個數學式。

### 聯立方程式、矩陣、行列式

一列打一行，按 Ctrl+Enter 換下一行，輸入框會跟著變高。每一列都要寫放大的括號（括號前加點 6，Nemeth 2022 第 19、25 章）：

| 種類 | 每一列的寫法 | 例子 |
|---|---|---|
| 聯立方程式、分段函數 | ⠨⠠⠷ 開頭 | ⠨⠠⠷⠭⠬⠽⠀⠨⠅⠀⠼⠖ |
| 中括號矩陣 | ⠈⠠⠷ … ⠈⠠⠾，元素之間空一方 | ⠈⠠⠷⠼⠂⠀⠼⠴⠈⠠⠾ |
| 小括號矩陣 | ⠠⠷ … ⠠⠾ | ⠠⠷⠼⠂⠀⠼⠆⠠⠾ |
| 行列式 | ⠠⠳ … ⠠⠳ | ⠠⠳⠁⠀⠃⠠⠳ |

- 放大的左大括號後面的數字不加數字記號（⠨⠠⠷⠆⠭…），矩陣元素開頭的數字要加（⠈⠠⠷⠼⠂…）。
- 括號前後的東西（x ⠨⠅ 矩陣、3 矩陣、行列式 ⠨⠅ ad−bc）寫在第一列。
- 只有一列的矩陣可以直接打在一行裡，一行裡也可以有好幾個（[1 2] + [3 4]）。
- 打錯時會說哪一列有問題，游標移到那一列開頭。

### 修改數學式

游標在數學式上（包括緊接在數學式右邊）時按 NVDA+Alt+W，輸入框會填好原本的點字：

- 用這個附加元件打的，填回原本打的點字。
- 別的方式做的數學式，用 MathCAT 轉成 Nemeth 填入；寫法可能跟手打的不同，標題會提醒。

按 Enter 整個換掉原本的數學式，Ctrl+Z 一次就能復原。要在數學式後面接著插新的，先打一個空格再按 NVDA+Alt+W。

## LibreOffice Writer

在 Writer 文件裡按 NVDA+Alt+W，跟 Word 一樣打 Nemeth、按 Enter，數學式插在游標處（LibreOffice 的數學物件，看得到的人直接看到一般的數學式），一個 Ctrl+Z 就能拿掉。

- 修改：游標在數學式上、或緊接在數學式右邊時按 NVDA+Alt+W。用這個附加元件打的會填回原本的點字（記在文件的自訂屬性裡，跟著 .odt 存檔）；別的方式做的用 MathCAT 轉回。
- 平常讀 Writer 裡的數學式（游標經過時念出、點字、NVDA+Alt+M）要另外裝 [LibreOffice 數學式朗讀（libreofficeMath）](https://github.com/hurthuang/NVDA-libreofficeMath)；沒裝的話 NVDA 只念「物件」。插入、修改後念出的數學式不需要它。
- 附加元件用 LibreOffice 內附的 Python 把數學式交給 LibreOffice（NVDA 本身連不上 LibreOffice）。LibreOffice 或 NVDA 改版後兩邊的 Python 版本不同時，插入會失敗並念出提示，請回報。
- 目前只支援 Writer。

## 跟其他附加元件一起用

- **Access8Math**：念出、點字、互動用 NVDA 設定裡選的數學提供者；裝了 Access8Math 就由它念。
- **豪點輸入法**：輸入框開著時會暫停豪點，關掉輸入框後豪點照原本的模式繼續。舊版豪點沒有暫停功能，會暫時把它關掉、關掉輸入框後再開回來；認不得的版本只會提醒先關掉豪點。
- **點字輸入法助手**：輸入框開著時會暫停它的鍵盤六點輸入（組到一半的注音會清掉），關掉輸入框後恢復。
- **PC Keyboard Braille Input**：可以直接在輸入框裡打。
- 輸入框不使用 Windows 輸入法（微軟注音在中文模式也不影響）。

## 回報問題

不同版本的 Word 認得的 LaTeX 指令不一樣（例：Office 2024 不認得射線、弧、循環小數用的指令，附加元件會自動改用別的做法）。數學式插入後留成一串「\\overset…」這類文字時：

1. 在 Word 文件裡打開 NVDA 選單 → 工具 →「Nemeth 數學式：檢查 Word 支援的數學指令」。會開一份新文件，把附加元件用到的指令一個一個試過，幾秒後自動關掉，念出 Word 不認得幾個。
2. 到 [Issues](https://github.com/hurthuang/NVDA-nemethWord/issues) 回報，附上 NVDA 記錄檔（NVDA 選單 → 工具 → 檢視記錄檔），詳細結果在裡面。

## 已知限制

- Word 方程式的輸入格式是 UnicodeMath 時，插入時會暫時切到 LaTeX、轉好再切回。
- 數學式裡逗號後面的空格，Word 會拿掉（例：1, 2, 3）。
- MathCAT 轉回點字時，少數符號不認得或寫法不同（例：≒、¬），修改這類數學式時要自己檢查。
- 式子結尾的句點（⠸⠲）不會放進數學式，文件裡的句點請打在數學式外面。
- 字型記號（粗體、手寫體）、單位縮寫、字母上下方的特殊記號、圖形、計算機按鍵等還不支援。

## 授權

nemethWord 依 GNU General Public License version 2 授權，全文見 `addon/COPYING.txt`。

使用的其他程式：

- Nemeth 轉 LaTeX 的解析器（`addon/globalPlugins/nemethWord/nemeth`）修改自 [Access8Math](https://github.com/tsengwoody/Access8Math)（Tseng Woody，GPL v2），改了什麼見該資料夾的 README.md。
- [lark](https://github.com/lark-parser/lark) 1.3.1（Erez Shinan，MIT），授權見 `addon/globalPlugins/nemethWord/lib/lark/LICENSE`。
