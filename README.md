# Nemeth 數學式（nemethWord）：在 Word、LibreOffice 用 Nemeth 點字寫數學式、讀數學式

給視障學生在 Word 作答用的 NVDA 附加元件。學生用點字打 Nemeth 數學式，附加元件把它變成 Word 原生的數學式；老師直接看到一般的數學式，不用懂點字。LibreOffice Writer 也可以用（見「LibreOffice Writer」一節）。

另外讓 NVDA 讀得到幾種原本讀不到的數學式（語音、點字、NVDA+Alt+M 瀏覽，用 NVDA 內建的 MathCAT）：

- **Word 裡的 MathType 算式**：NVDA 2026 改成 64 位元後，MathType 算式整個被跳過。這個附加元件自己讀算式的資料，不用裝 MathType。舊的 Microsoft 方程式 3.0 也讀得出來。見「MathType 算式」一節。
- **Word 的 EQ 欄位**：舊考卷常用欄位打分數、根號、線段、聯立方程式（`EQ \f(1,2)`、`EQ \r(,3)`、`EQ \x\to(AB)`），NVDA 本來只念「eq」。見「EQ 欄位」一節。
- **Word「插入符號」的負號、等號**：舊考卷常用 Symbol 字型打 ＝、−、＋、≤、α，NVDA 本來會漏掉（「(−12,10)」念成「(12,10)」）或念成別的字，現在語音和點字都會補回來。
- **用「上標」「下標」格式打的次方**：2²×3² 原本念成「22×32」，現在念「2 的平方×3 的平方」；cm² 念「平方公分」，CO₂ 念「C O 2」，a₁ 念「a 下標 1」。**目前只有語音，點字還是 22×32。**
- **LibreOffice Writer 的數學式**：NVDA 本來只念「物件」。

> 這兩個朗讀功能原本是另外兩個附加元件「LibreOffice 數學式朗讀」「MathType 數學式朗讀」，2026-12 併進來。裝了這一版之後請移除舊的，見「從 LibreOffice 數學式朗讀換過來」。

> 在 Microsoft 365、Office 2024 的 Word 與 LibreOffice Writer 26 試過。遇到問題歡迎回報（見「回報問題」）。

## 需求

- NVDA：目前只在 NVDA 2026.3 測過。念出與點字用 NVDA 內建的 MathCAT。
- Word：Microsoft 365 的 Word，或 Word 2021 以後的版本（桌面版；方程式要能用 LaTeX 輸入）。Word 2019 以前不能用，按 NVDA+Alt+W 會提醒。目前在 Microsoft 365 與 Office 2024 試過。
- 或 LibreOffice Writer（用 LibreOffice 內附的 Python，要跟 NVDA 一樣是 Python 3.13；目前在 LibreOffice 26 試過）。

## 安裝

到 [Releases](https://github.com/hurthuang/NVDA-nemethWord/releases) 下載最新的 `nemethWord-<版本>.nvda-addon`，在檔案上按 Enter，照 NVDA 的提示安裝並重新啟動 NVDA。

NVDA 啟動後會在背景檢查一次有沒有新版本，有新版才會問要不要下載安裝。裝的是正式版就只通知正式版，裝的是測試版才會連新的測試版一起通知。從 NVDA 附加元件商店安裝的話，更新交給商店。

## 快速鍵

| 按鍵 | 功能 |
|---|---|
| NVDA+Alt+W | 打開輸入框，輸入 Nemeth 數學式；游標在數學式上時是修改那個數學式（Word、LibreOffice Writer） |
| NVDA+Alt+Shift+W | 念出游標所在的數學式；按兩下進入數學式瀏覽 |
| NVDA+Alt+M | 在 Word 裡，游標在數學式上時進入數學式互動（不在數學式上時照 NVDA 原本的功能） |

手不想離開點字顯示器時，可以用點字顯示器的點字鍵盤：

| 點字顯示器 | 功能 |
|---|---|
| 空白＋點 3456 | 同 NVDA+Alt+W：打開輸入框（輸入或修改） |
| 空白＋點 146 | 同 NVDA+Alt+Shift+W：念出數學式；按兩下進入瀏覽 |

- 只在 Word 和 LibreOffice Writer 裡有作用，在其他程式照點字顯示器原本的功能。
- 用一般鍵盤模擬點字時（點字輸入法助手、豪點輸入法）不接管，照它們原本的功能；豪點在縮點模式時，點字顯示器的空白＋點也照樣是打字。豪點 1.8 起自己提供同樣的按法：在電腦鍵盤按住空白，再按點 3456 或點 146。
- 點字顯示器要有點字鍵盤（八個點字鍵和空白鍵）。

快速鍵可以在 NVDA 的「輸入手勢」裡修改（類別「Nemeth 數學式」）。

讀數學式不用按快速鍵：游標經過數學式時 NVDA 會念出、點字顯示器顯示 Nemeth（照 NVDA 的數學點字設定）。

## 怎麼打

在 Word 文件裡按 NVDA+Alt+W，會跳出「輸入 Nemeth 數學式」的輸入框：

- 點字顯示器：直接用點字鍵打，空白鍵是空方；點 7 刪除前一方，點 8 插入（同 Enter），點 7＋點 8 換行（同 Ctrl+Enter）。
- 一般鍵盤：F D S J K L 是點 1 2 3 4 5 6，幾個鍵同時按、全部放開時打出一方；空白鍵是空方。A 是點 7、分號是點 8，跟點字顯示器一樣：A 刪除前一方，分號插入，兩個一起按換行。
- 有裝豪點輸入法時，焦點在輸入框裡豪點會自動暫停，切到別的程式就恢復。
- 倒退鍵刪除前一方，方向鍵移動。
- 一行的方數照接著的點字顯示器（少一方，留給打在行尾的游標：40 方的顯示器一行 39 方），太長會自動折行，上下鍵一次移一行；沒有接點字顯示器時照 40 方。折行只是顯示，不影響數學式。螢幕上的游標是點 7、8，跟點字顯示器一樣。
- Enter 插入，Ctrl+Enter 換行（聯立方程式、矩陣用），Esc 取消。

按 Enter 時會先檢查讀不讀得懂：讀不懂就不插入，輸入框留著，游標移到讀不懂的那一方，可以改了再按 Enter。插入後會念出這個數學式。

### 聯立方程式、矩陣、行列式

一列打一行，按 Ctrl+Enter（點字顯示器按點 7＋點 8）換下一行，輸入框會跟著變高。每一列都要寫放大的括號（括號前加點 6，Nemeth 2022 第 19、25 章）：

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

## MathType 算式

Word 文件裡用 MathType 做的算式，NVDA 會照一般數學式念出、顯示點字，NVDA+Alt+M 可以瀏覽。不用裝 MathType；Word 的 UI Automation 設定（NVDA 設定 → 進階）是預設或「只在必要時」都可以。

舊考卷常見的 **Microsoft 方程式 3.0**（Word 2018 年起已經不能編輯，但物件還留在文件裡）也一樣可以讀、可以用 NVDA+Alt+W 改（換成 Word 數學式）。以下說的 MathType 算式都包括方程式 3.0。

- **修改**：游標在 MathType 算式上（或緊接在它右邊）按 NVDA+Alt+W，輸入框會填好用 MathCAT 轉回的點字，標題會提醒「改好會換成 Word 數學式」。按 Enter 後原本的 MathType 物件換成 Word 數學式（MathType 的格式寫不回去）；Ctrl+Z 一次就換回原本的 MathType 算式。
- **.doc 舊格式**：Word 數學式不能放進 Word 97-2003 格式（.doc）或「相容模式」的文件（Word 一放進去就當成圖片，存檔後也不是數學式），這時按 NVDA+Alt+W 會提醒先另存成 .docx。另存時如果標題列還顯示「相容模式」，到「檔案 → 資訊 → 轉換」轉換一次。
- 只讀不改的話，.doc 也可以讀。
- MathType 算式在 Word 裡被改過後，最晚 30 秒內念新的內容。
- 文字方塊、註腳、頁首頁尾裡的 MathType 算式還沒處理。

## EQ 欄位

Word 的 EQ 欄位（插入 → 功能變數 → Eq）是舊考卷打算式的老方法。游標經過時照一般數學式念出、點字顯示 Nemeth、NVDA+Alt+M 瀏覽。

- 認得的寫法：`\f` 分數、`\r` 根號（幾次方根）、`\x\to` 與 `\o(¯,AB)` 線段、`\o(︵,AB)` 弧、`\b\lc\{(\a\al(…))` 聯立方程式、其他括號＋`\a` 矩陣、`\s\up`／`\s\do` 上下標、欄位碼裡用 Word 上標／下標排的字（4x²），欄位裡再包欄位也可以。寫法跟 vi-tools 版面整理開 Word 時一樣。
- 注音（`\o(\s\up(ㄅㄚ),八)`）、圈號（`\o\ac(○,1)`）不是算式，照 NVDA 原本的樣子。
- 只讀，不能用 NVDA+Alt+W 修改。Word 的 UI Automation 設定（NVDA 設定 → 進階）是「只在必要時」時讀不到。

## LibreOffice Writer

在 Writer 文件裡按 NVDA+Alt+W，跟 Word 一樣打 Nemeth、按 Enter，數學式插在游標處（LibreOffice 的數學物件，看得到的人直接看到一般的數學式），一個 Ctrl+Z 就能拿掉。

- 修改：游標在數學式上、或緊接在數學式右邊時按 NVDA+Alt+W。用這個附加元件打的會填回原本的點字（記在文件的自訂屬性裡，跟著 .odt 存檔）；別的方式做的用 MathCAT 轉回。
- 平常讀 Writer 裡的數學式：游標經過時念出、點字顯示 Nemeth、NVDA+Alt+M 瀏覽（原本要另外裝 LibreOffice 數學式朗讀，現在內建）。
- 附加元件用 LibreOffice 內附的 Python 跟 LibreOffice 交換數學式（NVDA 本身連不上 LibreOffice）。LibreOffice 或 NVDA 改版後兩邊的 Python 版本不同時，插入、讀取會失敗並念出提示，請回報。
- 目前只支援 Writer。

## 設定

NVDA 選單 → 偏好 → 設定 →「Nemeth 數學式」：

- 讀 Word 裡的 MathType 算式（預設開）：關掉後 MathType 算式照 NVDA 原本的樣子（跳過）；仍然可以用 NVDA+Alt+W 修改。
- 讀 Word 的 EQ 欄位算式（預設開）：關掉後 EQ 欄位照 NVDA 原本的樣子（念「eq」）。
- 讀 LibreOffice Writer 的數學式（預設開）：關掉後照 NVDA 原本的樣子（念「物件」），重新開啟文件後生效。

其中一個出問題時可以只關掉那一個，其他功能照常。

「檢查數學點字設定」按鈕：檢查點字顯示器上的數學是不是 Nemeth，不是的話可以直接改。有接點字顯示器（或開著點字檢視器）時，NVDA 啟動後也會自動檢查，有問題才問；選「維持現狀」就不再問。會檢查兩件事：

- **NVDA 的數學點字設定**：預設是「自動」，中文介面會選到 ASCIIMath，不是 Nemeth。選「改成 Nemeth」立刻生效（跟在 NVDA 設定 → 數學裡改一樣）。
- **Access8Math**：啟用時會接管數學的語音、點字和互動瀏覽，點字可能是空的。可以只把點字和互動瀏覽改用 NVDA 內建的 MathCAT（立刻生效，語音和其他功能不變），或停用 Access8Math（要重新啟動 NVDA）。

介面語言跟著 NVDA 的語言：NVDA 是中文（台灣）時是中文，其他語言是英文。

## 從 LibreOffice 數學式朗讀換過來

「LibreOffice 數學式朗讀（libreofficeMath）」「MathType 數學式朗讀（mathTypeReader）」已經併進這個附加元件。裝了這一版後，NVDA 啟動時如果發現舊的還在，會問要不要移除（兩個一起裝，LibreOffice 的朗讀只有一個會生效）。選「是」後重新啟動 NVDA 就好；也可以自己到「附加元件管理員」移除。

## 跟其他附加元件一起用

- **Access8Math**：念出、點字、互動用 NVDA 設定裡選的數學提供者；裝了 Access8Math 就由它念（MathType、LibreOffice 的數學式也是）。點字不正常時見上面「設定」的「檢查數學點字設定」。
- **豪點輸入法**：輸入框開著時會暫停豪點，關掉輸入框後豪點照原本的模式繼續。舊版豪點沒有暫停功能，會暫時把它關掉、關掉輸入框後再開回來；認不得的版本只會提醒先關掉豪點。
- **點字輸入法助手**：輸入框開著時會暫停它的鍵盤六點輸入（組到一半的注音會清掉），關掉輸入框後恢復。
- **PC Keyboard Braille Input**：可以直接在輸入框裡打。
- 輸入框不使用 Windows 輸入法（微軟注音在中文模式也不影響）。

## 回報問題

遇到問題時，在 NVDA 選單 → 工具 →「Nemeth 數學式：回報問題」（也可以在 NVDA 的「輸入手勢」裡，「Nemeth 數學式」類別下自己設快速鍵）：

1. 寫一兩句剛剛做了什麼、哪裡不對（可以不寫）。
2. 要的話勾「附上目前的文件」。預設不附，文件裡可能有個資或考卷。文件要先存過檔才能附。
3. 按確定，桌面會出現「Nemeth數學式回報-月日-時分.zip」，也已經複製起來，直接在 LINE 或 Email 貼上傳給老師或作者就好。

回報檔裡有：附加元件、NVDA、Windows、Word、LibreOffice 的版本，數學相關設定，NVDA 記錄檔裡跟 Nemeth 數學式有關的部分和錯誤訊息（不是整份記錄檔，念過的其他內容不會放進去）。也可以到 [Issues](https://github.com/hurthuang/NVDA-nemethWord/issues) 回報，附上這個檔案。

數學式插入後留成一串「\\overset…」這類文字時（不同版本的 Word 認得的 LaTeX 指令不一樣），直接回報就好：附加元件用到時記下的「這台 Word 認不認得這些指令」會放進回報檔。需要完整檢查時，在 NVDA 的「輸入手勢」→「Nemeth 數學式」類別，替「檢查這台 Word 認得哪些數學指令」設一個快速鍵，在 Word 文件裡按一次（會開一份新文件，幾秒後自動關掉），再回報，結果也會一起放進回報檔。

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
- MathType 的資料格式（MTEF）照 Design Science 公開的 MTEF 規格自己讀，沒有用 MathType 的程式。方程式 3.0 的格式（MTEF 3）參考 LibreOffice 匯入方程式 3.0 的程式（starmath/source/mathtype.cxx，MPL-2.0）的讀法，程式是自己寫的。

## English

Nemeth Math (nemethWord) is an NVDA add-on for blind students writing math in Microsoft Word and LibreOffice Writer:

- **Write**: press NVDA+Alt+W, type Nemeth braille (with the braille keys of a braille display, or with F D S J K L on the keyboard, where A is dot 7: delete, and semicolon is dot 8: insert), press Enter; it becomes a native Word equation or a LibreOffice Math object, so sighted teachers see ordinary print math. With the cursor on an equation, NVDA+Alt+W edits it. Systems of equations and matrices are typed one row per line (Ctrl+Enter; on a braille display, dots 7+8). The input box wraps at the width of your braille display, and its on-screen cursor is dots 7-8. NVDA+Alt+Shift+W speaks the equation at the cursor; press it twice to navigate. On a braille display with a braille keyboard, space+dots 3-4-5-6 and space+dots 1-4-6 do the same two things, only in Word and LibreOffice Writer.
- **Read MathType equations in Word**: NVDA 2026 is 64-bit and can no longer load MathType's 32-bit library, so NVDA skips MathType equations. This add-on reads the equation data itself (no MathType needed) and hands MathML to NVDA's MathCAT for speech, braille and NVDA+Alt+M navigation. Old Microsoft Equation 3.0 objects, common in older documents (Word can no longer edit them), are read the same way. NVDA+Alt+W on a MathType or Equation 3.0 equation replaces it with a Word equation (Ctrl+Z restores it). Word equations cannot be inserted in .doc / compatibility-mode documents; save as .docx first.
- **Read Word EQ fields** (the old field way of typing fractions, roots, overlines and systems of equations, common in older exams), which NVDA otherwise announces only as "eq". Read only; needs Word through UI Automation (NVDA's default).
- **Read LibreOffice Writer formulas** (speech, braille, NVDA+Alt+M), which NVDA otherwise announces only as "object".

Requirements: NVDA 2026.1 or later (speech and braille use NVDA's built-in MathCAT); desktop Word 2021 or later, or Microsoft 365 (equations must accept LaTeX input), tested with Microsoft 365 and Office 2024; or LibreOffice Writer whose bundled Python matches NVDA's (3.13), tested with LibreOffice 26.

The interface follows NVDA's language: Traditional Chinese when NVDA is set to Chinese (Taiwan), English otherwise. Translations are welcome (`addon/locale/<language>/LC_MESSAGES/nvda.po`; run `python tools/i18n.py` to update and compile them).

Braille rules: the add-on was written for students in Taiwan, who use the Nemeth Code (BANA 2022) on its own. Nemeth embedded in UEB text (the opening and closing Nemeth indicators) is not handled, and other details may differ from US practice. Reports of such differences are very welcome, in English.

The two readers were the separate add-ons "LibreOffice Math Reader" (libreofficeMath) and "MathType Reader"; remove them after installing this one (the add-on offers to do it). Each reader can be turned off under NVDA menu → Preferences → Settings → "Nemeth Math".

If math on your braille display is not in Nemeth (NVDA picks the code from its language by default, and Access8Math takes over math braille when it is enabled), the add-on asks once whether to change it. You can check again with "Check math braille settings..." on the same settings page.

To report a problem: NVDA menu → Tools → "Nemeth Math: report a problem". It saves a zip on the desktop (versions, settings and the nemethWord-related part of the NVDA log; the current document only if you tick the box) and copies it to the clipboard. Attach it to an [issue](https://github.com/hurthuang/NVDA-nemethWord/issues).

Licensed under GPL v2. The Nemeth parser is adapted from [Access8Math](https://github.com/tsengwoody/Access8Math) by Tseng Woody.
