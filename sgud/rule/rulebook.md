# 規則帳本(w-docx2html)

本檔以規則為單位記程式碼須長成什麼樣;**上游真理源為主控制式規格**,本檔只記本套件之實作須長成什麼樣並指回規格.

## 索引

各類規則在分冊(2026-12-31 依類型拆出,條號不變).

| 檔 | 內容 | 條號 |
|---|---|---|
| `rulebook_word.md` | Word 實例須自行建立、只結束自己者;時限、回收、結束方式、另存重試與開檔沒有開成者 | R-WORD-01~05、07~16 |
| `rulebook_convert.md` | 轉檔成敗之判定、不自行輸出、輸出資料夾之建立、既有輸出之保全、同一輸出之排隊 | R-CONVERT-RESULT-01、02,R-CONVERT-WRITE-01、02,R-CONVERT-QUEUE-01 |
| 本檔 | 外部執行檔之存放、取得、校驗與離線(B 類,釘選模式) | R-BIN-DOCX2HTML-01 |
| 本檔 | 入口檢測:全部先於副作用、訊息固定不回顯值、`fpOut` 路徑形式、輸出不得毀輸入、`opt` 之讀取、路徑於呼叫當下固定、引數長度 | R-INPUT-01~07 |
| 本檔 | 測試通則、改動範圍與須跑之測試檔 | R-TEST |

## R-BIN-DOCX2HTML-01 外部執行檔 docx2html.exe 一律經 `ensureBins()`(wsemi `fsEnsureBins`)取得

- 依據: 主控制式規格〈外部執行檔之存放下載校驗與離線〉(使用者 2026-10-28 裁示;以下「規格」皆指此檔,條號 S/M/D/O/E/T 為其條號);主控任務 20261028054319(bin-docx2html).本套件於主控帳本 G10 為 **B 類**(改造前自主幹 `src/docx2html.exe` 直連下載、不校驗),採**釘選模式**.
- 單一擁有者: `src/ensureBins.mjs`(轉呼叫 wsemi `fsEnsureBins`,`pkgRoot` 由本檔位置推得);清單 `bin/manifest.json`(`toolg/genBinManifest.mjs` 產生,不手寫).
- 規則:
  1. **存放**(S1、S2): 執行檔放 repo `bin/docx2html.exe`(納入 git,`.gitattributes` 設 `bin/** binary`);npm 包只含 `bin/manifest.json`(`.npmignore`: `/bin/*`、`!/bin/manifest.json`、`/bin-cache/`、`src/docx2html.exe`).
  2. **舊版相容**(S2): 舊版執行時自主幹 `src/docx2html.exe` 下載,故 `src/docx2html.exe` **保留於 repo,內容固定為 1.0.99 之執行檔**(sha256 `2a34ef38d2ad8e4d9df2c1b0117528198da7b1fe46eaca3101a3ee36a8df79bb`,9515276 位元組;`test/unit-binManifest.test.mjs` 以雜湊釘住),**不隨 `bin/docx2html.exe` 更新**,不入 npm 包;至舊版淘汰後另案移除.why: 1.0.99 以前之版本由此取得執行檔且只認離開碼 0 之輸出;現行執行檔失敗時離開碼為 1、輸出為 utf-8,更新此檔會使舊版之失敗訊息改變.
  3. **清單**(M1、M2、M4): `mode: "pinned"`,`commit` 為含 `bin/docx2html.exe` 之提交(40 碼),sha256 與大小由 `node toolg/genBinManifest.mjs --commit <提交>` 依實檔計算;`test/unit-binManifest.test.mjs` 比對清單與實檔.更新流程(U1): 以 `srcPython/build.bat` 重建 `bin/docx2html.exe`(不動 `src/docx2html.exe`,見規則 2)→ 提交並推 GitHub → `genBinManifest --commit <該提交>` → 跑測試 → 發布新版.
  4. **取得**(D1~D4、O1~O3): 只經 `ensureBins({ names: 'docx2html.exe' })`;首次使用時下載,**不在 `postinstall` 下載**(已移除 `postinstall` 與 `scripts/install.mjs`);快取 `<套件根>/bin-cache/<sha256>/docx2html.exe`(`W_BIN_CACHE` 時為 `<W_BIN_CACHE>/w-docx2html/<sha256>/docx2html.exe`);鏡像 `W_BIN_MIRROR`;離線 `W_BIN_OFFLINE=1`.**不得**另寫下載、快取、鏡像、校驗(`src/downloadFiles.mjs` 之 `fsDownloadFile` 直連已刪除).
  5. **匯出**(D1、E2③): `src/ensureBins.mjs` 之預設匯出;主檔 `WDocx2html.ensureBins`(靜態屬性,因 UMD 主檔為預設匯出單一函數,不加具名匯出以免改變 `require()` 之形狀).`autoDownloadFiles()`(`src/autoDownloadFiles.mjs`)保留為相容層,回傳 `{ fpExe }`,內部亦經 `ensureBins`.
  6. `ensureBins()` 不轉傳 `opt.floatingManifestUrl`(改變清單信任錨).
- 盤點指令: Grep `fsDownloadFile|downloadFiles|raw/refs/heads` 於 `src/`、`scripts/`、`toolg/`(應無下載站點);主控之 `scan-bins` 工具(`--only w-docx2html`,應為 OK).
- 站點全集與判準: 外部執行檔 1 個(`docx2html.exe`,自有檔);取得站點 1 個(`src/WDocx2html.mjs` 之 `ensureBins`,以及相容層 `src/autoDownloadFiles.mjs`);下載站點 0 個(下載只在 wsemi `fsEnsureBins` 內).
- 測試: `test/unit-binManifest.test.mjs`(M1/M2/M4、T1、T2、S2 舊版相容)、`test/unit-ensureBins.test.mjs`(T3~T7、環境變數、pkgRoot 與載入時之工作目錄無關〔子行程工具 `test/tools/ensureBinsChild.mjs`〕、不轉傳 `floatingManifestUrl`、`WDocx2html.ensureBins` 與相容層;本機 HTTP `127.0.0.1:8951`、本地資料夾鏡像、不連外網;T8 為主幹模式專屬,不適用)、`test/WDocx2html.test.mjs`(功能測試,以本機鏡像供檔並斷言執行檔取自校驗後之快取).夾具 `test/_tmp/ensureBins/`、`test/_tmp/binManifest/`、`test/_tmp/WDocx2html/`,測試自行刪除.
- 變更紀錄: 2026-10-28 改造(主控任務 20261028054319,bin-docx2html);2026-11-10 換版為 Word 實例隔離之轉檔器(R-WORD,主控排程第 408 項);2026-12-31 換版為具時限與回收之轉檔器,`src/docx2html.exe` 改為固定於 1.0.99(dh2037).

## R-INPUT `WDocx2html()` 之入口檢測

- 依據: 主控排程第 916 項(2026-12-06,wh916;每日 wsemi 下游盤查 wr1205 之 DH1~DH3、DH5、M3、K9);規格〈輸入參數之檢測機制〉(K2、K3、K9、V4、V16、V17、V19、V20、§11 寫入目標);範本為同族 w-docx2pdf(dp916、dp916b)與 w-docx-split(ds916)之 `src/chkInput.mjs`,本節條號與其一致.
- 單一擁有者: `src/chkInput.mjs`(`chkInput(fpIn, fpOut, opt)` 回 `{ err: 說明字串 }` 或 `{ err: '', fpOut, timeout, b64Input }`;具名匯出 `TIMEOUT_MAX`);`src/WDocx2html.mjs` 於平台判斷後第一件事呼叫,`err !== ''` 即 `return Promise.reject(err)`,其後只用回傳值.
- 規則:
  1. **R-INPUT-01 全部先於副作用,訊息固定**: 建資料夾、`ensureBins`(取得執行檔)、起 Word 之前完成全部檢測;失敗為字串 reject,訊息只含參數名與規則,**不回顯傳入之值**(`invalid fpIn: must be an existing file` 等;空值、純空白、NUL 之訊息取自 wsemi `chkPath`).順序: ①`fpIn`(`chkPath` nonBlank＋不含孤立代理碼元＋`fsIsFile`,連結不算) ②`fpOut` 形式 ③`fpOut` 不得為 `fpIn` ④`fpOut` 既存者須為一般檔案 ⑤`opt` ⑥引數長度.全部訊息列於 README〈失敗訊息〉,由測試逐一比對(每種訊息各對應一列,每列各有一案);增改訊息時兩處同改.
  2. **R-INPUT-02 輸出不得毀輸入**: `fpOut` 為 `fpIn` 或其別名者入口即拒,固定訊息 `invalid fpOut: must not be fpIn or a path under it`,不啟動 Word.兩層: 字串層(`isPathInside(path.toNamespacedPath(fpIn), path.toNamespacedPath(fpOut), { includeSelf: true, path })`;`toNamespacedPath` 不可省,否則 `\\?\C:\…` 與 `C:\…` 判為不同根;`fpOut` 不存在時只有此層可判,其下之路徑亦同)＋檔案身分層(`fpOut` 已存在時以 wsemi `fsIsSameFile` 比對 `dev` 與 `ino`,取不到或不提供 `ino` 者不判;擋 UNC 管理分享、8.3 短名、經 junction 之資料夾、硬連結、符號連結).原自寫之 `getFileId` 已於 2026-12-31 改用 `fsIsSameFile`,兩者對 24 組輸入(硬連結、junction、8.3 短名、UNC 管理分享、大小寫、`\\?\`、不存在、懸空連結、無權限、不提供 `ino`)之判定全部相同.**實測(2026-12-06,Word 16.0,現行 exe)**: 14 種別名(同字串、大小寫、`\\?\`、UNC 管理分享×4〔`fpOut`/`fpIn` 側,`localhost`/`127.0.0.1`〕、8.3 短名×3〔檔名兩側、資料夾名〕、junction×2、硬連結、隱含 `.htm`)Word 皆自行拒絕、`fpIn` 位元不變(因 exe 以唯讀開啟 `fpIn` 後對**同一文件**物件 `SaveAs2`,Word 以檔案身分判同檔);故入口檢測之價值為提前失敗(不啟動 Word)與不依賴 exe 版本(舊版 exe 可能被釘選)、Word 之判定,**非**修補一個已知毀檔路徑.替身 exe(直接寫出)證 JS 層原無防線.已知限制: 檔案系統不提供 `ino` 者身分層不判;磁碟區層級之複本可能被誤判為同一檔;`fpOut` 不存在時之別名(字串層看不出者)擋不到.
  3. **R-INPUT-03 `fpOut` 路徑形式**(2026-12-29 改寫,dx1784): 依序
     - `chkPath(fpOut, 'fpOut', { nonBlank: true, file: true })`: 不以分隔字元結尾、最末段為合法檔名、非具名管道與裝置命名空間寫法 → `invalid fpOut: must be a file path`;含孤立代理碼元 → `invalid fpOut: must not contain a lone surrogate`;上層資料夾名稱含 `<>:"|?*` 或控制字元 → `invalid fpOut: must not contain a parent folder name with control characters or <>:"|?*`.
     - `\\.\` 起首者(`chkPath` 對 `\\.\<磁碟>:\…` 依其內之磁碟路徑判定而放行,Word 無法另存至此寫法)與絕對路徑含孤立代理碼元者(來自工作目錄者 `chkPath` 看不到;`fpIn` 亦以 `isWellFormed()` 判整個絕對路徑,訊息為 `must be a well-formed string without lone surrogates`)→ `invalid fpOut: must be a file path`.
     - `chkPath(絕對路徑, 'fpOut', { winName: true })`: 每一段(含上層資料夾)皆不得以點、空白結尾,亦不得為**不帶副檔名**之保留裝置名(`nul`、`con` 等);上層資料夾為帶副檔名之保留裝置名(`nul.txt`、`CON.dir`)者放行,Windows 11 可正常建立而 Word 可寫入(⑫實測),最末段者仍由前項拒收(`nul.html`)→ `invalid fpOut: must not contain a name that is reserved on Windows or ends with a dot or space`.
     - 無副檔名(`path.extname(絕對路徑) === ''`,含 `.html` 這類名稱)→ `invalid fpOut: must have a file name extension`: Word 必另存為 `<fpOut>.htm`(實測),轉完必失敗且留下該檔.
     - 已存在者須為一般檔案(`fsExists && !fsIsFile`,資料夾、符號連結、junction 皆拒;硬連結為一般檔案而放行,與 `fpIn` 為同一檔者已於 R-INPUT-02 拒收,與他檔共用 inode 者不拒)→ `invalid fpOut: must be a file or not exist`.
     - 不用 `fsChkFileTarget`: 它另拒寫得出之名稱.刻意不拒: `\\?\` 起首之一般路徑(Word 無法另存,轉檔時以 `[E_CONVERT_FAILED]` 失敗;README 已載).
     - 已知限制: wsemi `fsIsFile`／`fsExists` 於 `lstat` 回非「不存在」之錯誤而 `stat` 成功之罕見組合(部分網路磁碟或 ACL)會重拋原生錯誤,`chkInput` 不攔,`WDocx2html` 因而 reject 帶路徑之原生 Error(回饋 #10,待 wsemi 之 `fsIsFile` 修正;同 w-docx-split 之外審紀錄,本機造不出).
  4. **R-INPUT-04 `opt` 之讀取**: `rd = getOptReader('w-docx2html WDocx2html', opt, { keys: ['execFontGrow', 'timeout'] })`(業務鍵先於 `debug`、`funLog` 讀取且只讀一次);`execFontGrow = rd.int('execFontGrow', 0, { use: 'count', max: 180 }, …)`: 值為 0~180 之整數或整數數字字串者以轉換後之數值交 exe(`'2'` 即 2;原 `get`＋`isp0int` 原樣交出,字串使 exe 之 `isinstance(int)` 為假而不放大,`1e20` 使 `range()` 迴圈實際上不結束),其餘視為未給(0,不放大).**上限 180 之依據**: `srcPython/docx2html.py` 以 `for i in range(execFontGrow): rng.Font.Grow()` 逐次放大,Word 16.0 實測自 1 pt 起 179 次即達字級上限 1638 pt(5 種起始字級 1、11、72、500、1600 pt),其後無效果.本套件之 `opt` 無決定寫入位置或執行檔之路徑鍵,故無 `rd.strict` 之鍵;`opt` 非一般物件者其鍵視為未給.
  5. **R-INPUT-05 路徑於呼叫當下固定**: `fpIn`、`fpOut` 一律於入口 `path.resolve` 為絕對路徑,其後之非同步步驟(排隊、取得執行檔、轉檔)期間工作目錄改變不影響落點.
  6. **R-INPUT-06 交轉檔器之引數長度**(2026-12-29,dx1784): 引數(`{ fpIn, fpOut, execFontGrow, timeLimit }` 之 JSON 轉 base64)於入口組出,逾 30,000 字元 → `invalid fpIn, fpOut: must be shorter (command line limit)`(Windows 一次啟動之命令列上限為 32,767 字元,預留執行檔路徑);通過者以 `b64Input` 回傳,`convert` 直接使用,不另組.
  7. **R-INPUT-07 `opt.timeout`**(2026-12-31,dh2037): 一次轉檔之時限毫秒,以 `rd.num` 讀,0 至 2147483647 之數字或數字字串,0 為不限時;其他值(含 `null`、超出範圍)視為未給,用預設 1800000.不影響寫入位置與執行檔,故屬寬鬆讀取,不拒收.讀法、預設與範圍同 w-html2docx、w-docx2pdf.原樣以 `timeLimit` 交轉檔器(R-WORD-08).
- 盤點指令: Grep `isp0int|getFileId|get\(opt|\$\{fpIn\}|\$\{fpOut\}|reDevicePath` 於 `src/`(應無);Grep `getOptReader\(` 於 `src/`(應只有 1 站且給 `keys`);Grep `chkInput\(` 於 `src/WDocx2html.mjs`(應只有 1 站,且在 `ensureBins` 與 `fsCreateFolder` 之前).
- 站點全集與判準: 公開入口 1 個(`WDocx2html`,已套);參數 4 個(`fpIn`、`fpOut`、`opt.execFontGrow`、`opt.timeout`,已套);`ensureBins(opt)` 之 opt 轉交 wsemi `fsEnsureBins`(自帶檢測,未動,R-BIN-DOCX2HTML-01);`WDocx2html.ensureBins`、`autoDownloadFiles` 不接收 `fpIn`/`fpOut`(不適用).
- 刻意不改: `ensureBins` 錯誤轉字串與 `isestr(message)?…:String(err)`(DH7、DH9)、`judgeConvertFile` 之 `statSync`(DH6;須以同一次讀取同時取得種類、大小與狀態戳,故不改用 `fsIsFile`).
- 測試: `test/unit-WDocx2htmlInput.test.mjs`(不需 Word;替身 exe `test/tools/fakeDocx2html.mjs`＋模擬安裝夾,走 `ensureBins` 取得之完整真實流程;斷言四項佐證: 固定訊息、工作夾不變(含 `fpIn` 位元)、替身 0 次執行、執行檔快取夾未建立;兩層互為備援〔`fpOut` 同路徑時必已存在而身分層必擋〕,故字串層單獨之鑑別以替換 `fs` 之取狀態函數使 `ino` 為 0〔身分層不判〕驗,並驗不存在之 `fpOut` 不被誤當 `fpIn`)、`test/WDocx2html.test.mjs`(真 Word:`execFontGrow: '1'` 之輸出等於放大 1 次;別名入口即拒、不啟動 Word、`fpIn` 不變)、`test/unit-WDocx2htmlRun.test.mjs`〈opt.timeout and the time limit〉(R-INPUT-07).
- 變更紀錄: 2026-12-06 新增(主控排程第 916 項,wh916);2026-12-29 R-INPUT-03 改寫、R-INPUT-04 給 `keys`、增 R-INPUT-06(dx1784;主控排程第 1272 項隨之結案);2026-12-31 改用 `fsIsSameFile`、增 R-INPUT-07(dh2037).

## R-TEST 測試

- 需實際 `docx2html.exe` 之功能測試(`test/WDocx2html.test.mjs`)以本機鏡像供檔(不連外網):`convert` 案內嵌鏡像設定;〈Word instance isolation〉以 `test/tools/binEnv.mjs` 之 `setBinEnv`.
- 〈Word instance isolation〉須在**無其他 WINWORD**時執行(有則整組略過並印出原因:修前之轉檔器會借用並結束之,且④無法確定連上本行程之實例);略過或初始化前失敗時 `after` 不結束任何 WINWORD.收尾以 `killNewAutomationWords` 只結束本組新出現之自動化 Word;有強制結束者(含可見視窗監看所結束者)再以 `clearDisabledItems` 清除指向 repo 內檔案之 Word 停用項目——強制結束開著文件之 Word 後,Word 將該文件列入 `HKCU\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems`,之後開該檔即跳出可見訊息框而停住(實測).測試是否可自動刪除使用者登錄中指向 repo 之停用項目,待主控裁示(範本 hd408 報告〈需裁示〉).
- 〈WDocx2html when docx2html.exe fails internally〉(6 案,R-CONVERT-RESULT-01)同樣須在**無其他 WINWORD** 時執行(有則整組略過並印出原因);開檔失敗案先起可見視窗看門狗,`after` 同〈Word instance isolation〉收尾(只結束本組新出現之自動化 Word,有強制結束者再清除指向 repo 內檔案之 Word 停用項目).
- 〈Word instance isolation〉、〈… fails internally〉與 `convert` 同檔:mocha `--parallel` 下不同檔會同時用 Word.
- 時限之測試(2026-12-31): 開檔期間以附加範本扣住、另存期間以 `test/tools/saveTimeoutProbe.py`(加長含圖之文件),作法與限制見 `rulebook_word.md`〈驗證法〉.以原始碼測 `docx2html.py`、`wordGuard.py` 者(`test/unit-docx2html.test.mjs`、`test/unit-wordGuard.test.mjs`)以本機之 python 載入模組並注入假物件,沒有 python 或 pywin32 者略過.
- `docx2html.exe` 之替身為 `test/tools/fakeDocx2html.mjs`(記錄收到之輸入、依模式印輸出、寫檔或不結束),供 JS 端之時限、判定、保全與排隊之案.
- 另存衝突(R-WORD-15)以 `test/tools/saveRaceProbe.py` 由兩個真實 Word 同刻另存:`npm test` 內之⑩跑 10 輪;要量衝突率者以較多輪數自行執行該程式(路徑須給絕對路徑,否則 Word 找不到檔).

改動範圍與須跑之測試(本套件無瀏覽器 e2e):

| 改動 | 須跑 |
|---|---|
| `srcPython/docx2html.py` | `test/unit-docx2html.test.mjs`、`test/unit-wordGuard.test.mjs`;重建 `bin/docx2html.exe` 並更新清單後跑 `test/unit-binManifest.test.mjs` 與 `test/WDocx2html.test.mjs` |
| `srcPython/wordGuard.py` | 四個轉檔器共用之檔,內容須位元相同,改動時一起換(`rulebook_word.md`〈時限、回收與結束〉);同時換 `test/unit-wordGuard.test.mjs`、`test/tools/wordGuardProbe.py`,其後同上列 |
| `src/chkInput.mjs`、`src/judgeConvertOutput.mjs`、`src/backupOutput.mjs`、`src/WDocx2html.mjs`、README〈失敗訊息〉 | `test/unit-WDocx2htmlInput.test.mjs`、`test/unit-WDocx2htmlRun.test.mjs`、`test/unit-judgeConvertOutput.test.mjs`、`test/WDocx2html.test.mjs` |
| `src/ensureBins.mjs`、`bin/manifest.json` | `test/unit-ensureBins.test.mjs`、`test/unit-ensureBinsOpt.test.mjs`、`test/unit-binManifest.test.mjs` |
