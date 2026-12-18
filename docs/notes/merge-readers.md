# 計畫：把 LibreOffice 數學式朗讀、MathType 數學式朗讀併進 nemethWord

2026-12-17 使用者定：三個附加元件合成一個。這份是計畫，每一步做之前照這裡；做完在後面記結果。

## 為什麼

- 學生要完整用 nemethWord 得裝三個附加元件：
  - 在 LibreOffice 讀數學式要 libreofficeMath。
  - 在 Word 改 MathType 算式要 mathTypeReader。
- 讀 LibreOffice 數學式的 MathML 整理（forRead、binomForRead）兩邊各一份，修一次要改兩邊。
- 更新檢查、商店上架、GitHub repo 都只要一套。

## 已經決定的

1. **以 nemethWord 為主**（E:\Project\NVDA-nemethWord，GitHub hurthuang/NVDA-nemethWord）。
2. **附加元件 ID 維持 `nemethWord`**。
   - 改 ID 等於另一個附加元件：已經裝 beta 的人收不到更新，還會變成兩個並存。
   - 只改顯示的名稱：中文「Nemeth 數學式」，英文「Nemeth Math for Word and LibreOffice」。
3. **libreofficeMath 公開 repo 的收尾：**
   - 發最後一版 0.2.0，NVDA 啟動時說明「已併入 Nemeth 數學式」，附下載連結。它自己的更新檢查會把這一版送到已經裝的人手上，這是唯一聯絡得到他們的方法。
   - 之後把 repo 封存（GitHub archive），README 開頭寫已併入。
4. **mathTypeReader 不公開。**
   - 本機 repo（E:\Project\NVDA-mathTypeReader，de96a15）留著當紀錄。
   - 這台已安裝的那份在合併版裝好後移除（先備份）。
5. **先合併，再發 0.2.0-beta1**（原訂 0.1.0-beta10）。
   - 不先單獨發 mathtype-edit：它要 mathTypeReader，而那個不公開，另一台沒辦法測。
   - main 上那 2 個沒推的 commit（95948c7 行首關係符號空方、078b0ea 數學式靠左）一起帶上。

## 步驟

### 1. 分支
- 從 `mathtype-edit`（e8d620b，已經含 main 的 2 個 commit）開新分支 `merge-readers`，同一個 worktree E:\Project\nw-mathtype。
- `mathtype-edit` 不另外合併。

### 2. 搬程式
- **MathType：**
  - mathTypeReader 的 `getMathMl`、`uiaword.py`、`mtconv/` 搬到 `globalPlugins/nemethWord/mathtype/`。
  - nemethWord 的 GlobalPlugin 啟動時做原本 mathTypeReader 做的事：換 `sys.modules["mathType"]`、patch UIA；結束時還原。
  - `wordMath.mathTypeMathMl` 改成直接呼叫，不再經過 `sys.modules`。「沒裝 MathType 數學式朗讀」的提示拿掉。
- **LibreOffice：**
  - `appModules/soffice.py` 搬過來。
  - 兩個 lo_helper.py 合成一個，放在 `globalPlugins/nemethWord/lo_helper.py`：
    - libreofficeMath 的「列出所有數學式的 MathML」加成一個 cmd。
    - forRead、binomForRead 只留一份（nemethWord 那份比較新，先比對兩份的差異）。
    - soffice.py 的 `HELPER` 路徑跟著改。
  - libreofficeMath 的 globalPlugin 只有更新檢查，用 nemethWord 自己的 updater 取代，不搬。
- **翻譯：**
  - libreofficeMath 的 `locale/zh_TW/LC_MESSAGES/nvda.po`（soffice.py 的提示）搬過來。
  - nemethWord 其他地方照舊直接寫中文。
- 搬的檔案保留原本的版權說明，三個都是 GPL v2。

### 3. 跟舊的附加元件共存
- 啟動時檢查 libreofficeMath、mathTypeReader 是不是還裝著、有啟用。
  - **兩個 soffice appModule 只會有一個生效**；兩個都換 `mathType` 模組也會打架。
- 偵測到時，問一次要不要移除舊的（移除／以後再說），選移除就交給 NVDA 的附加元件管理員，提示重新啟動。
- 還沒移除時，我們這邊的 LibreOffice、MathType 朗讀先不啟動，避免兩個一起跑。

### 4. 設定
- NVDA 設定裡加「Nemeth 數學式」一頁，兩個勾選（預設都勾）：
  - 讀 Word 裡的 MathType 算式
  - 讀 LibreOffice 數學式
- 出問題時可以只關掉那一部分。
- 每個部分啟動時各自包好錯誤處理，一個載入失敗不影響其他（記 log、念一次提示）。

### 5. 說明文件
- **README（中英）重寫成三個功能：**
  - 在 Word、LibreOffice 用 Nemeth 輸入和修改數學式。
  - 讀 LibreOffice 數學式。
  - 讀和修改 Word 裡的 MathType 算式（改好換成 Word 數學式；.doc 要先另存成 .docx）。
- 加「從 LibreOffice 數學式朗讀換過來」一段。
- manifest 的說明跟著改。

### 6. 測試（每一步都過了才往下）
- **離線：**
  - tools/roundtrip_word.py（210 筆）
  - multiline_e2e.py（11）
  - libreoffice_check.py（1,182 題，約 7 分鐘）
  - mathtype_edit_check.py（54）
  - 跟合併前比，不能變差。
- **這台實機**（NVDA 2026.3、Microsoft 365、LibreOffice），用暫時的記錄小程式：
  - Word：MathType 讀行、上下移動、NVDA+Alt+M、表格；修改 MathType 算式、Ctrl+Z。
  - LibreOffice：讀、插入、修改、上下移動語音點字。
  - 舊的附加元件還裝著時的提示。
  - 先備份已安裝的 nemethWord、libreofficeMath、mathTypeReader。
- **另一台**（claude-e6：NVDA 2026.2、Office 2024、LibreOffice）：同樣的步驟，加上從 beta9 自動更新到 0.2.0-beta1。

### 7. 發佈（每一項都要使用者同意）
1. commit `merge-readers` → 快轉合併 main → 推送。
2. 發 nemethWord **0.2.0-beta1** 預先發行版（先建草稿、核對 sha256 才發佈）。
3. 發 libreofficeMath **0.2.0**（說明已併入），然後封存 repo。
4. 移除這台的 mathTypeReader、libreofficeMath（先備份）。

### 8. 之後
- **store-prep**（E:\Project\store-nemethWord，0.2.0 manifest）：合併後照新名稱重做，從新的 main 開。
- **另一個選擇：** 把 MathType 讀法提給 NVDA 官方，修好內建的 mathType.py，所有 NVDA 使用者都受惠。要提的話另外討論。

## 風險
- **soffice.py 繼承 NVDA 內建的 soffice appModule。** NVDA 改版時可能要跟著改（原本 libreofficeMath 就有這個問題，不是合併才有）。
- **附加元件變大。** mtconv 約 100 KB，其他都是文字檔，影響不大。
- **libreofficeMath 0.2.0 的提示有人沒看到。** 他們會留著舊版，跟新版的 nemethWord 衝突。靠第 3 步的偵測補救。

## 結果

### 2026-12-17 第 1～5 步做好（`merge-readers`，沒 commit）
- MathType：`globalPlugins/nemethWord/mathtype/`（`install()`／`uninstall()`），`wordMath.mathTypeMathMl` 直接用；UIA 快取的鍵加上物件大小（前面的字改了、別的算式移到同一個位置時不會念到舊的）。
- LibreOffice：`appModules/soffice.py`；helper 併成 `globalPlugins/nemethWord/lo_helper.py`（加 cmd `list`），forRead／binomForRead 兩份本來就一樣，只留一份。
- 跟計畫不同的地方：
  - **翻譯**：soffice.py 的提示改成直接寫中文（nemethWord 其他地方也是），沒有搬 nvda.po；整個附加元件要翻譯時再一起做。
  - **共存**：LibreOffice 的部分不停用。兩個 soffice app module 只有一個會被 NVDA 載入，不管載到哪一個都能讀，停用我們的反而可能兩個都不讀。MathType 照計畫：舊的 mathTypeReader 還啟用時我們不換 mathType 模組。
- 設定：`settings.py`（NVDA 設定「Nemeth 數學式」：讀 MathType、讀 LibreOffice）；啟動 4 秒後偵測舊的附加元件，問要不要移除。
- manifest：顯示名稱「Nemeth 數學式（測試版）」、版本 0.1.0-beta10；輸入手勢類別改「Nemeth 數學式」。README 改寫、加英文一段。

### 離線測試（跟合併前比）
- mathtype_edit_check：54 個，49 一樣、Ctrl+Z 53、轉不回 1（同合併前）。
- multiline_e2e：11/11。
- roundtrip_word：210 筆，新舊逐筆完全相同（198 相同、11 不同、1 讀不懂，同合併前）。
- libreoffice_check：1,182 題統計相同；唯一不同的 1 題是規則書 26-39-1（行首 ⠐⠅ 現在讀成「<」，原本是全形「＜」），是 main 95948c7 的改進。

### 已安裝
- 備份 E:\Project\_archive\merge-readers-installed-20261217（nemethWord、libreofficeMath 0.1.1、mathTypeReader 0.1.0）。
- 合併版整個換進 %APPDATA%\nvda\addons\nemethWord（舊的兩個還留著，用來測移除提示）。

### 2026-12-18 第 6 步：這台實機（NVDA 2026.3、Microsoft 365 Word、LibreOffice）
用暫時的記錄小程式（記語音、點字，照步驟操作；測完已拿掉）：
- 舊的兩個還在時：啟動 4 秒後跳出移除提示，念出兩個舊附加元件的名稱；按「否」不會移除；MathType 朗讀讓舊的做（log「MathType reading False」）。
- 把舊的兩個暫時移開再重開 NVDA（測完已搬回）：
  - Word MathType（課本複本 .docx，相容模式 14）：讀行（log 底 2 x、(1, 0)，點字 Nemeth）、上下移動、NVDA+Alt+M 進出、NVDA+Alt+Shift+W 都對。
  - 修改 MathType：沒改就按 Enter 念「沒有改」不換；改成底 3 念「已修改 x 右箭頭 log 底 3 x」，Ctrl+Z 換回（MathType 276 個、Word 數學式 0 個）。
  - .doc（相容模式 11）按 NVDA+Alt+W 念「這份是 Word 97-2003 舊格式…」，沒有開輸入框。
  - 設定頁：兩個核取方塊念得對；關掉「讀 MathType」存檔馬上不讀（念「空白」），打開馬上又讀，不用重開 NVDA。
  - LibreOffice：讀行（分數、根號、聯立方程式）、插入（念「已插入 2 分之 1」）、修改（「已修改 3 分之 1」）、Ctrl+Z 換回都對。
- 修正：**關掉「讀 LibreOffice 數學式」對已經開著的文件沒作用**（只在文件打開時看設定）。soffice.py 改成文件一律換上自己的類別、每次讀都看設定（關著時照內建），`_startUno()`；修好後實測切換馬上生效。
- 已知（跟舊的 libreofficeMath 一樣，不是合併造成的）：文件第一次讀到、或 Ctrl+Z 剛換回的數學式，第一次念「嵌入式物件」，背景抓到後點字會更新，語音要再念一次才對。之後可做：抓到時游標那一行再念一次。

### 2026-12-18 第 6 步：另一台（Office Standard 2024 16.0.17932、NVDA 2026.2、LibreOffice 26.8.3.1）
zip（雲端硬碟 視覺障礙輔助科技筆記本\Nemeth\nemethWord）由那台的 Claude 換進去測，A～F 主要功能都通過：移除提示（那台只有 libreofficeMath）、MathType 讀行與上下移動、修改與 Ctrl+Z（Office 2024）、.doc 拒絕、新文件插入、設定頁兩個開關（LibreOffice 開關馬上生效）、LibreOffice 讀／插入／修改／Ctrl+Z。
- NVDA+Alt+M 在 MathType 上由 Access8Math 5.0 接手（交回 NVDA 內建指令，NVDA 給它登記的互動提供者），A8M 的 RoutingProvider 沒有 mathcat 而出錯：A8M 的問題，記著。
- LibreOffice 裡 NVDA+Alt+Shift+W 念「只能在 Word 文件裡使用」：補 `_readLibreOffice`（helper cmd read，按兩下瀏覽）。
- 念出的字串有 U+2061（那台 MathCAT 設定）：`_presentMathMl` 拿掉 U+2061～U+2064。
- `_applySettings` 的 log 加 LibreOffice 那一項。
- 不用改：念法「對數 2 為底」是那台 MathCAT 設定；射線轉回 ⠫⠕ 是規則書寫法；LibreOffice 開關關掉時念 U+FFFC 是 NVDA 內建行為。
- 這台實測（12-18）：LibreOffice 數學式前、緊接在後按 NVDA+Alt+Shift+W 都念對；快速按兩下原本第二下被背景讀取擋掉，改成讀完直接進瀏覽（`_loInteract`），實測進得去、Esc 回文件；Word 修改 MathType 念「已修改 x 右箭頭 log 底 3 x」；用假的念法結果確認 U+2061 拿掉。

### 2026-12-18 加「回報問題」（給試用的人，beta10 一起發）
- `report.py`：NVDA 選單 → 工具「Nemeth 數學式：回報問題」（也有不預設快速鍵的指令）。寫幾句說明、可勾附上目前的文件（預設不附；Word 用 ActiveDocument、LibreOffice 用 lo_helper 新 cmd `url`），在桌面產生「Nemeth數學式回報-月日-時分.zip」並把檔案放進剪貼簿（CF_HDROP，LINE／Email 直接貼）。
- 內容：回報.txt（版本：附加元件、NVDA、Windows、Word 檔案版本＋ClickToRun 產品別、LibreOffice 版本與內附 Python、點字顯示器與點字表、數學提供者、[math] 設定、執行中的附加元件）；nvda.log／nvda-old.log 只留 nemethWord 與數學相關、WARNING 以上、啟動資訊，不留 DEBUG／IO（IO 會記念出來的話）。
- 這台實測：Word（附上 1,005,056 bytes 跟原檔相同）、LibreOffice（附上 .odt）、沒有文件時核取方塊停用；剪貼簿有檔案格式。測試時用 AttachThreadInput 切視窗後 NVDA 焦點要過一下才跟上，要先確認焦點再按。

### 2026-12-18 版本改成 0.2.0-beta1
- 使用者定：改動大（MathType、LibreOffice 朗讀、設定頁、回報問題、改名），版本從 0.1.0-beta10 改成 0.2.0-beta1；試用沒問題後發 0.2.0 正式版並送商店（商店只收純數字）。updater.parseVersion：0.1.0-beta9 < 0.2.0-beta1 < 0.2.0，舊版會收到更新提示。上面結果裡寫 beta10 的地方指的就是這一版。
- 12-18 使用者定：工具選單拿掉「檢查 Word 支援的數學指令」，改成輸入手勢裡沒有預設快速鍵的指令（script_selfTest）；回報.txt 加「[Word 數學指令]」：wordMath._support（平常用到時記下的）＋selftest.lastResult（做過完整檢查的話）。這台實測：選單只剩回報問題、指令在「Nemeth 數學式」類別、完整檢查 159 個都認得（7.6 秒）、結果有進回報檔。
