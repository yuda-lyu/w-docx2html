# 規則帳本(w-docx2html)

本檔以規則為單位記程式碼須長成什麼樣;**上游真理源為主控制式規格**,本檔只記本套件之實作須長成什麼樣並指回規格.

## 索引

| 規則 | 內容 |
|---|---|
| R-BIN-DOCX2HTML-01 | 外部執行檔 `docx2html.exe` 之存放、取得、校驗與離線(B 類,釘選模式) |
| R-CONVERT-RESULT-01 | `WDocx2html()` 依 `docx2html.exe` 之輸出判定成敗(exe 正常結束時離開碼恆為 0),離開碼非 0 歸為同一失敗碼,判成功後另驗輸出檔 |
| R-INPUT | `WDocx2html()` 之入口檢測(R-INPUT-01~06):全部先於副作用、訊息固定不回顯值、`fpOut` 路徑形式(每一段名稱、須有副檔名)、輸出不得毀輸入(字串層＋檔案身分層)、`opt.execFontGrow` 之數值轉換與上限、路徑於呼叫當下固定、交轉檔器之引數長度 |
| R-CONVERT-WRITE-01 | `fpOut` 所在資料夾之建立:取得執行檔之後才建,已是資料夾者(含 junction)不建,失敗以固定字串 reject |
| R-CONVERT-QUEUE-01 | 同一行程內輸出位置相同之呼叫依序執行 |
| R-WORD | 轉檔器須自行建立 Word 實例、只結束自己者、輸入檔唯讀開啟(R-WORD-01~05) |
| R-TEST | 測試:需實際 `docx2html.exe` 之功能測試、〈Word instance isolation〉 |

## R-BIN-DOCX2HTML-01 外部執行檔 docx2html.exe 一律經 `ensureBins()`(wsemi `fsEnsureBins`)取得

- 依據: 主控制式規格〈外部執行檔之存放下載校驗與離線〉(使用者 2026-10-28 裁示;以下「規格」皆指此檔,條號 S/M/D/O/E/T 為其條號);主控任務 20261028054319(bin-docx2html).本套件於主控帳本 G10 為 **B 類**(改造前自主幹 `src/docx2html.exe` 直連下載、不校驗),採**釘選模式**.
- 單一擁有者: `src/ensureBins.mjs`(轉呼叫 wsemi `fsEnsureBins`,`pkgRoot` 由本檔位置推得);清單 `bin/manifest.json`(`toolg/genBinManifest.mjs` 產生,不手寫).
- 規則:
  1. **存放**(S1、S2): 執行檔放 repo `bin/docx2html.exe`(納入 git,`.gitattributes` 設 `bin/** binary`);npm 包只含 `bin/manifest.json`(`.npmignore`: `/bin/*`、`!/bin/manifest.json`、`/bin-cache/`、`src/docx2html.exe`、`sgud`).
  2. **舊版相容**(S2): 舊版執行時自主幹 `src/docx2html.exe` 下載,故 `src/docx2html.exe` **保留於 repo、與 `bin/docx2html.exe` 位元相同**(`test/unit-binManifest.test.mjs` 比對),不入 npm 包;至舊版淘汰後另案移除.
  3. **清單**(M1、M2、M4): `mode: "pinned"`,`commit` 為含 `bin/docx2html.exe` 之提交(40 碼),sha256 與大小由 `node toolg/genBinManifest.mjs --commit <提交>` 依實檔計算;`test/unit-binManifest.test.mjs` 比對清單與實檔.更新流程(U1): 替換 `bin/` 檔(並同步 `src/docx2html.exe`,見規則 2)→ 提交並推 GitHub → `genBinManifest --commit <該提交>` → 跑測試 → 發布新版.
  4. **取得**(D1~D4、O1~O3): 只經 `ensureBins({ names: 'docx2html.exe' })`;首次使用時下載,**不在 `postinstall` 下載**(已移除 `postinstall` 與 `scripts/install.mjs`);快取 `<套件根>/bin-cache/<sha256>/docx2html.exe`(`W_BIN_CACHE` 時為 `<W_BIN_CACHE>/w-docx2html/<sha256>/docx2html.exe`);鏡像 `W_BIN_MIRROR`;離線 `W_BIN_OFFLINE=1`.**不得**另寫下載、快取、鏡像、校驗(`src/downloadFiles.mjs` 之 `fsDownloadFile` 直連已刪除).
  5. **匯出**(D1、E2③): `src/ensureBins.mjs` 之預設匯出;主檔 `WDocx2html.ensureBins`(靜態屬性,因 UMD 主檔為預設匯出單一函數,不加具名匯出以免改變 `require()` 之形狀).`autoDownloadFiles()`(`src/autoDownloadFiles.mjs`)保留為相容層,回傳 `{ fpExe }`,內部亦經 `ensureBins`.
  6. `ensureBins()` 不轉傳 `opt.floatingManifestUrl`(改變清單信任錨).
- 盤點指令: Grep `fsDownloadFile|downloadFiles|raw/refs/heads` 於 `src/`、`scripts/`、`toolg/`(應無下載站點);主控之 `scan-bins` 工具(`--only w-docx2html`,應為 OK).
- 站點全集與判準: 外部執行檔 1 個(`docx2html.exe`,自有檔);取得站點 1 個(`src/WDocx2html.mjs` 之 `ensureBins`,以及相容層 `src/autoDownloadFiles.mjs`);下載站點 0 個(下載只在 wsemi `fsEnsureBins` 內).
- 測試: `test/unit-binManifest.test.mjs`(M1/M2/M4、T1、T2、S2 舊版相容)、`test/unit-ensureBins.test.mjs`(T3~T7、環境變數、pkgRoot 與載入時之工作目錄無關〔子行程工具 `test/tools/ensureBinsChild.mjs`〕、不轉傳 `floatingManifestUrl`、`WDocx2html.ensureBins` 與相容層;本機 HTTP `127.0.0.1:8951`、本地資料夾鏡像、不連外網;T8 為主幹模式專屬,不適用)、`test/WDocx2html.test.mjs`(功能測試,以本機鏡像供檔並斷言執行檔取自校驗後之快取).夾具 `test/_tmp/ensureBins/`、`test/_tmp/binManifest/`、`test/_tmp/WDocx2html/`,測試自行刪除.
- 變更紀錄: 2026-10-28 改造(主控任務 20261028054319,bin-docx2html);2026-11-10 換版為 Word 實例隔離之轉檔器(R-WORD,主控排程第 408 項;`bin/` 與 `src/` 兩處同步,清單待重產).

## R-CONVERT-RESULT-01 `WDocx2html()` 依 `docx2html.exe` 之輸出判定成敗,判成功後另驗輸出檔

- 依據: 主控排程第 410 項(2026-11-11,任務 20261111025353,dx410;主控盤查同形:w-docx-split 已依輸出判定、w-html2docx 之 exe 失敗離開碼為 1 且另驗輸出檔、w-md2docx 驗輸出檔,本套件原為唯一「轉換失敗仍回成功」者);範本為 w-docx-split 之 `sgud/rule/rulebook.md`〈R-SPLIT-RESULT-01〉;輸入參數規格〈輸入參數之檢測機制〉§5.1(Promise 者 reject、不同步 throw)、§6 V20(不回顯輸入值).
- 成因與事實: `srcPython/docx2html.py` 之 `core()` 以 `except:` 吞掉所有例外,`run()` 只 `print(state)`(成功為 `success`,失敗為 `error: <訊息>`),不論成敗離開碼皆為 0,故 `execProcess` 不 reject;改前 JS 端不檢查輸出(原 output 檢查已註解掉),失敗時仍回 `'ok'`,`fpOut` 已有舊檔者呼叫端還會讀到舊內容.exe 以 ANSI 字碼頁(中文系統為 big5)輸出.實測(Word 16.0):非 docx、損毀 docx 皆為 `error: (-2147352567, …, '檔案似乎已毀損。', …, -2146822496)`;`fpOut` 無副檔名時 Word 另存為 `<fpOut>.htm`、exe 仍報 `success`.
- 單一擁有者: `src/judgeConvertOutput.mjs`(預設匯出 `judgeConvertOutput(out)`:純函數,回 `{ ok, msg }`;具名匯出 `judgeProcessError(err)`:轉換 `execProcess` 之 reject 字串;`judgeConvertFile(fp, stampBefore, fsx)`:驗輸出檔,回 `{ ok, msg }`;`getFileStamp(fp, fsx)`:轉檔前之狀態戳;失敗碼與訊息格式僅在此檔);`src/WDocx2html.mjs` 之 `convert` 呼叫之.
- 規則:
  1. **依輸出判定,fail-closed**: 任一行(trim 後)以 `error:` 開頭 → 失敗(即使同時有 `success` 行),取首個;無 `error:` 行時須有整行為 `success` 之行才成功;空輸出、未知輸出、非字串一律失敗.stderr 之 `Word instance is kept since …`(R-WORD-02,不以 `error:` 起首)與 stdout 合併後仍判成功.不得改回只看離開碼.
  2. **失敗通道**(規格 §5.1): reject 字串 `[E_CONVERT_FAILED] 原因`(本套件參數檢測與 exe 層之失敗本即為字串 reject,依 `[code] message` 之呈現);原因取自 exe 之 `error:` 行(無原因時為固定說明 `docx2html.exe reported an error`);無 `error:` 行而判失敗時為固定說明 `docx2html.exe returned no success result`,**不回顯其餘輸出**(規格 V20).Word 之診斷可能自行含檔名,不改寫.不同步 throw.
  3. **解碼**: `execProcess(prog, b64Input, { codeCmd: 'auto' })`,使 big5 之失敗訊息不亂碼.
  4. **判成功後另驗輸出檔**: `judgeConvertFile(fpOut, stampBefore)` 須為存在、為檔案且大小 > 0,否則同碼 reject 固定說明 `[E_CONVERT_FAILED] output file was not generated or is empty`(不回顯路徑).檔案狀態**只讀一次**(`statSync` bigint),種類、大小與狀態戳皆依同一次之結果;讀不到即視為失敗(2026-12-29,dx1784;原讀兩次,第二次讀不到時狀態戳為 `''` 而與轉檔前不同,會判為成功).
  5. **不動之範圍**: 轉換成功時之輸出內容與 resolve 值 `'ok'`、函式參數、`execProcess` 無法啟動之 reject 型態(`spawn[<錯誤碼>]:\n…`)皆不變;不刪除也不改寫 `fpOut` 既有之舊檔(reject 時其內容不可採用);輸出判定須保留(exe 正常結束時離開碼仍為 0,且舊版 exe 可能被釘選).
  6. **輸出檔須為本次所寫**(2026-12-06,wh916;起因為 `fpOut` 無副檔名而同名舊檔非空時以舊檔通過,該情形自 2026-12-29 起於入口即拒〔R-INPUT-03〕,本規則保留為轉檔器報成功而未寫出之防線): `WDocx2html` 於起 exe 前以 `getFileStamp(fpOut)` 取狀態戳(`<dev>:<ino>:<size>:<mtimeNs>`,跟隨連結,bigint;不存在或取不到為 `''`),判成功後 `judgeConvertFile(fpOut, stampBefore)` 於狀態戳非空且與轉檔後相同時視為未被本次寫過而同碼 reject.真 Word 實測屬實(`fpOut` 為 `noext` 且舊檔非空: exe 報 success、實際輸出在 `noext.htm`,改前回 `'ok'`).**擇此法之理由**: 不刪除或改寫舊檔(「暫存再取代」會使 Word 產生之相對引用與輸出位置改變);通用(不只無副檔名之情形).轉檔前取不到狀態戳者記 `''`(視同不存在),不因此拒絕轉檔.已知限制: 轉檔期間由他行程或其他程式改寫 `fpOut` 者無從分辨,屬使用端責任(README〈輸出位置與同時呼叫〉);轉檔前後狀態戳完全相同(同 ino、同大小、同修改時間)之重寫無從分辨(NTFS 修改時間為 100 ns 精度,起行程與 Word 轉檔至少數十毫秒,實務上不發生;時間戳精度粗之檔案系統如 FAT／exFAT 之 2 秒,於同一時間刻度內以同大小輸出覆寫既有檔可能被誤拒,已列 README〈輸入參數〉).
  7. **`sep` 取行**(DH5,等價改寫): `judgeConvertOutput` 以 wsemi `sep(out, '\n')` 取各行(去頭尾空白含 CR、略去空行、非字串回 `[]`),取代 `split(/\r?\n/)＋map(trim)`;新舊判定經 L3 對拍 200,012 筆輸入 0 處不同(語料含各種 Unicode 空白、孤立 CR、NUL、BOM),三種變異(不 trim、`error:` 改包含比對、`success` 改起首比對)各被判出 17,911~27,250 處.
  8. **未正常結束者歸為同一失敗碼**(2026-12-29,dx1784): `execProcess` 以 `code[<離開碼>]:` 起首之 reject 經 `judgeProcessError` 改為固定說明 `[E_CONVERT_FAILED] docx2html.exe ended abnormally (exit code <離開碼>)`,不含其輸出(為轉檔器之 traceback,含暫存解壓路徑與輸入內容;只留於 `console.log`);`spawn[…]` 屬執行環境之問題,原樣 reject.呼叫端以 `[E_CONVERT_FAILED]` 起首即可涵蓋全部轉檔失敗.
- 盤點指令: Grep `execProcess\(` 於 `src/`、`toolg/`、`g.mjs`(exe 呼叫點全集應只有 `src/WDocx2html.mjs` 一處,其 `.catch` 經 `judgeProcessError`,其後接 `judgeConvertOutput` 與 `judgeConvertFile`);Grep `\.statSync\(` 於 `src/`(應為 3 處: `getFileId`、`getFileStamp`、`judgeConvertFile`,各讀一次).
- 站點全集與判準: exe 呼叫點 1 個(`src/WDocx2html.mjs`,已套);`src/autoDownloadFiles.mjs`、`src/ensureBins.mjs` 只取得路徑、不執行(不適用);`toolg/genBinManifest.mjs` 不執行 exe(不適用).
- 測試: `test/unit-judgeConvertOutput.test.mjs`(`judgeProcessError` 2 案;`judgeConvertOutput` 13 案: 成功行、夾雜 stderr 提示、僅行首 `error:` 計入、`error:` 含診斷與空原因、invalid argv、error 優先、取首個、stderr 提示在 error 前、空輸出、未知輸出不回顯、整行比對、非字串不拋錯;`judgeConvertFile` 5 案: 非空檔、缺檔不回顯路徑、空檔、資料夾、非字串路徑;不需 Word)、`test/WDocx2html.test.mjs` 之 describe「WDocx2html when docx2html.exe fails internally」(真 Word 6 案: 非 docx、損毀 docx 各含/不含 `fpOut` 舊檔,須 reject `[E_CONVERT_FAILED]`、訊息無亂碼、不含輸入與輸出路徑、不殘留 WINWORD、無可見視窗;無副檔名之 `fpOut` 於入口即拒而不啟動 Word、同名舊檔不變;其後正常 docx 仍 resolve `ok` 且輸出等於 `test/docoutTrue.html`;需本機有 Word 且無其他 WINWORD,有則整組略過).
- 取不到執行檔: `ensureBins()` 帶 `code` 之 Error 轉為字串 `[code] message` 再 reject(同 w-docx-split、w-html2docx;本函數之 reject 一律為字串).測試 `test/unit-ensureBins.test.mjs`〈should make WDocx2html reject a string "[E_OFFLINE_MISSING] ..."〉.**離線缺檔之訊息不帶路徑與 sha256**(規格 O3、T6、輸入參數檢測 V20,2026-11-18): `ensureBins()`/`autoDownloadFiles()` 之 Error 訊息只含檔名與準備方法,sha256、大小、`cachePath`、`mirrorPath`、`url` 見 `err.missing[]`;`WDocx2html()` 之字串(無結構欄位)改為 `[E_OFFLINE_MISSING] offline: <檔名> is not in the cache or the mirror; …call ensureBins() … read the err.missing[]…` 之固定說明(`src/WDocx2html.mjs`);其他錯誤碼沿用 wsemi 之訊息.對應測試: `test/unit-ensureBins.test.mjs` 之 T6 兩案(無鏡像、有鏡像之 `mirrorPath`)、環境變數案與字串案(斷言 `err.missing[]` 欄位且訊息不含 sha256 與路徑).
- 變更紀錄: 2026-11-11 新增(主控排程第 410 項,dx410);同日主控裁示 dx410 需裁示 1 為統一字串(原為 Error 物件),需裁示 2 維持(無副檔名之 `fpOut` 改為 reject);2026-12-29 規則 4 只讀一次、增規則 8(dx1784).

## R-INPUT `WDocx2html()` 之入口檢測

- 依據: 主控排程第 916 項(2026-12-06,wh916;每日 wsemi 下游盤查 wr1205 之 DH1~DH3、DH5、M3、K9);規格〈輸入參數之檢測機制〉(K2、K3、K9、V4、V16、V17、V19、V20、§11 寫入目標);範本為同族 w-docx2pdf(dp916、dp916b)與 w-docx-split(ds916)之 `src/chkInput.mjs`,本節條號與其一致.
- 單一擁有者: `src/chkInput.mjs`(`chkInput(fpIn, fpOut, opt)` 回 `{ err: 說明字串 }` 或 `{ err: '', fpIn, fpOut, execFontGrow, b64Input }`;具名匯出 `getFileId(fp, fsx)`);`src/WDocx2html.mjs` 於平台判斷後第一件事呼叫,`err !== ''` 即 `return Promise.reject(err)`,其後只用回傳值.
- 規則:
  1. **R-INPUT-01 全部先於副作用,訊息固定**: 建資料夾、`ensureBins`(取得執行檔)、起 Word 之前完成全部檢測;失敗為字串 reject,訊息只含參數名與規則,**不回顯傳入之值**(`invalid fpIn: must be an existing file` 等;空值、純空白、NUL 之訊息取自 wsemi `chkPath`).順序: ①`fpIn`(`chkPath` nonBlank＋不含孤立代理碼元＋`fsIsFile`,連結不算) ②`fpOut` 形式 ③`fpOut` 不得為 `fpIn` ④`fpOut` 既存者須為一般檔案 ⑤`opt` ⑥引數長度.全部訊息列於 README〈失敗訊息〉,由測試逐一比對(每種訊息各對應一列,每列各有一案);增改訊息時兩處同改.
  2. **R-INPUT-02 輸出不得毀輸入**: `fpOut` 為 `fpIn` 或其別名者入口即拒,固定訊息 `invalid fpOut: must not be fpIn or a path under it`,不啟動 Word.兩層: 字串層(`isPathInside(path.toNamespacedPath(fpIn), path.toNamespacedPath(fpOut), { includeSelf: true, path })`;`toNamespacedPath` 不可省,否則 `\\?\C:\…` 與 `C:\…` 判為不同根;`fpOut` 不存在時只有此層可判,其下之路徑亦同)＋檔案身分層(`fpOut` 已存在時比 `fs.statSync(…, { bigint: true })` 之 `dev:ino`,取不到或 `ino` 為 0 不判;擋 UNC 管理分享、8.3 短名、經 junction 之資料夾、硬連結、符號連結).`getFileId` 自寫(與 w-docx2pdf 同),待 wsemi 公開 `fsIsSameFile`(主控排程第 917 項)後改用.**實測(2026-12-06,Word 16.0,現行 exe)**: 14 種別名(同字串、大小寫、`\\?\`、UNC 管理分享×4〔`fpOut`/`fpIn` 側,`localhost`/`127.0.0.1`〕、8.3 短名×3〔檔名兩側、資料夾名〕、junction×2、硬連結、隱含 `.htm`)Word 皆自行拒絕、`fpIn` 位元不變(因 exe 以唯讀開啟 `fpIn` 後對**同一文件**物件 `SaveAs2`,Word 以檔案身分判同檔);故入口檢測之價值為提前失敗(不啟動 Word)與不依賴 exe 版本(舊版 exe 可能被釘選)、Word 之判定,**非**修補一個已知毀檔路徑.替身 exe(直接寫出)證 JS 層原無防線.已知限制: 檔案系統不提供 `ino` 者身分層不判;磁碟區層級之複本可能被誤判為同一檔;`fpOut` 不存在時之別名(字串層看不出者)擋不到.
  3. **R-INPUT-03 `fpOut` 路徑形式**(2026-12-29 改寫,dx1784;原為自寫之形式檢查,漏擋主機之具名管道、分享根與上層資料夾名稱): 依序
     - `chkPath(fpOut, 'fpOut', { nonBlank: true, file: true })`: 不以分隔字元結尾、最末段為合法檔名、非具名管道與裝置命名空間寫法 → `invalid fpOut: must be a file path`.
     - `\\.\` 起首者(`chkPath` 對 `\\.\<磁碟>:\…` 依其內之磁碟路徑判定而放行,Word 無法另存至此寫法)與含孤立代理碼元者(`isWellFormed()` 判整個絕對路徑;`chkPath` 無此選項;`fpIn` 同,訊息為 `must be a well-formed string without lone surrogates`)→ 同上訊息.
     - `chkPath(絕對路徑, 'fpOut', { winName: true })`: 每一段(含上層資料夾)皆不得為保留裝置名或以點、空白結尾 → `invalid fpOut: must not contain a name that is reserved on Windows or ends with a dot or space`.
     - 無副檔名(`path.extname(絕對路徑) === ''`,含 `.html` 這類名稱)→ `invalid fpOut: must have a file name extension`: Word 必另存為 `<fpOut>.htm`(實測),轉完必失敗且留下該檔.
     - 已存在者須為一般檔案(`fsExists && !fsIsFile`,資料夾、符號連結、junction 皆拒;硬連結為一般檔案而放行,與 `fpIn` 為同一檔者已於 R-INPUT-02 拒收,與他檔共用 inode 者不拒)→ `invalid fpOut: must be a file or not exist`.
     - 不用 `fsChkFileTarget`: 它另拒寫得出之名稱.刻意不拒: `\\?\` 起首之一般路徑(Word 無法另存,轉檔時以 `[E_CONVERT_FAILED]` 失敗;README 已載)、上層資料夾之非法字元(建資料夾時以系統錯誤碼失敗).
     - 已知限制: wsemi `fsIsFile`／`fsExists` 於 `lstat` 回非「不存在」之錯誤而 `stat` 成功之罕見組合(部分網路磁碟或 ACL)會重拋原生錯誤,`chkInput` 不攔,`WDocx2html` 因而 reject 帶路徑之原生 Error(回饋 #10,待 wsemi 之 `fsIsFile` 修正;同 w-docx-split 之外審紀錄,本機造不出).
  4. **R-INPUT-04 `opt` 之讀取**: `rd = getOptReader('w-docx2html WDocx2html', opt, { keys: ['execFontGrow'] })`(業務鍵先於 `debug`、`funLog` 讀取且只讀一次);`execFontGrow = rd.int('execFontGrow', 0, { use: 'count', max: 180 }, …)`: 值為 0~180 之整數或整數數字字串者以轉換後之數值交 exe(`'2'` 即 2;原 `get`＋`isp0int` 原樣交出,字串使 exe 之 `isinstance(int)` 為假而不放大,`1e20` 使 `range()` 迴圈實際上不結束而 `execProcess` 未設逾時),其餘視為未給(0,不放大).**上限 180 之依據**: `srcPython/docx2html.py` 以 `for i in range(execFontGrow): rng.Font.Grow()` 逐次放大,Word 16.0 實測自 1 pt 起 179 次即達字級上限 1638 pt(5 種起始字級 1、11、72、500、1600 pt),其後無效果.本套件之 `opt` 無決定寫入位置或執行檔之路徑鍵,故無 `rd.strict` 之鍵;`opt` 非一般物件者其鍵視為未給.
  5. **R-INPUT-05 路徑於呼叫當下固定**: `fpIn`、`fpOut` 一律於入口 `path.resolve` 為絕對路徑,其後之非同步步驟(排隊、取得執行檔、轉檔)期間工作目錄改變不影響落點.
  6. **R-INPUT-06 交轉檔器之引數長度**(2026-12-29,dx1784): 引數(`{ fpIn, fpOut, execFontGrow }` 之 JSON 轉 base64)於入口組出,逾 30,000 字元 → `invalid fpIn, fpOut: must be shorter (command line limit)`(Windows 一次啟動之命令列上限為 32,767 字元,預留執行檔路徑);通過者以 `b64Input` 回傳,`convert` 直接使用,不另組.
- 盤點指令: Grep `isp0int|get\(opt|\$\{fpIn\}|\$\{fpOut\}|reDevicePath` 於 `src/`(應無);Grep `getOptReader\(` 於 `src/`(應只有 1 站且給 `keys`);Grep `chkInput\(` 於 `src/WDocx2html.mjs`(應只有 1 站,且在 `ensureBins` 與 `fsCreateFolder` 之前).
- 站點全集與判準: 公開入口 1 個(`WDocx2html`,已套);參數 3 個(`fpIn`、`fpOut`、`opt.execFontGrow`,已套);`ensureBins(opt)` 之 opt 轉交 wsemi `fsEnsureBins`(自帶檢測,未動,R-BIN-DOCX2HTML-01);`WDocx2html.ensureBins`、`autoDownloadFiles` 不接收 `fpIn`/`fpOut`(不適用).
- 刻意不改: `console.log('execProcess catch', err)`(DH4;轉檔器之 traceback 不入 reject 字串後,為唯一之診斷來源)、`ensureBins` 錯誤轉字串與 `isestr(message)?…:String(err)`(DH7、DH9)、`judgeConvertFile` 之 `statSync`(DH6;須以同一次讀取同時取得種類、大小與狀態戳,故不改用 `fsIsFile`).
- 測試: `test/unit-WDocx2htmlInput.test.mjs`(不需 Word;替身 exe `test/tools/fakeDocx2html.mjs`＋模擬安裝夾,走 `ensureBins` 取得之完整真實流程;斷言四項佐證: 固定訊息、工作夾不變(含 `fpIn` 位元)、替身 0 次執行、執行檔快取夾未建立;兩層互為備援〔`fpOut` 同路徑時必已存在而身分層必擋〕,故字串層單獨之鑑別以 `chkInput(fpIn, fpOut, opt, fsx)` 注入 `ino` 為 0 之替身〔身分層不判〕驗,並驗不存在之 `fpOut` 不被誤當 `fpIn`、身分比對確實使用注入之 fs)、`test/WDocx2html.test.mjs`(真 Word:`execFontGrow: '1'` 之輸出等於放大 1 次;別名入口即拒、不啟動 Word、`fpIn` 不變).
- 變更紀錄: 2026-12-06 新增(主控排程第 916 項,wh916);2026-12-29 R-INPUT-03 改寫、R-INPUT-04 給 `keys`、增 R-INPUT-06(dx1784;主控排程第 1272 項隨之結案).

## R-CONVERT-WRITE-01 `fpOut` 所在資料夾之建立

- 依據: 同 R-INPUT(DH3);2026-12-29 主控裁定(dx1784): reject 統一為字串、於取得執行檔之後才建.
- 規則:
  1. 於 `ensureBins` 成功之後、起轉檔器之前建立;取不到執行檔者不留下空資料夾.轉檔失敗時不刪除(可能為使用者所有).
  2. `fpOut` 所在資料夾(`getPathParent(fpOut)`)已是資料夾者(wsemi `fsIsFolder(fd, { followLink: true })`,**跟隨連結**;`fsCreateFolder` 對 junction 資料夾回 error,而 junction 指向資料夾者本可使用)不建;否則 `chkFsResult(fsCreateFolder(fd), …)`,失敗以字串 `failed to create the output folder (code <系統錯誤碼>)` reject,不帶路徑;無系統錯誤碼者為 `UNKNOWN`.
  3. `WDocx2html()` 之 reject 一律為字串(改前此處為 Error 物件).
- 盤點指令: Grep `fsCreateFolder\(` 於 `src/`(應只有 1 站,在 `ensureBins(` 之後、`execProcess(` 之前);Grep `isDirFollow|isDirectory\(` 於 `src/`(應無).
- 測試: `test/unit-WDocx2htmlInput.test.mjs`〈output folder creation〉(上層為檔案:`ENOTDIR`/`ENOENT`、替身 0 次;無系統錯誤碼;取不到執行檔者不建;轉檔失敗者保留)、〈accepts usable file paths〉(上層為 junction).
- 變更紀錄: 2026-12-06 新增(wh916);2026-12-29 改為字串與建立時機(dx1784).

## R-CONVERT-QUEUE-01 同一行程內輸出位置相同之呼叫依序執行

- 依據: 2026-12-29 主控裁定(dx1784): 同一輸出同時轉檔者互相覆寫,且狀態戳無從分辨出自哪一次呼叫;Word 之附屬資料夾依主檔名命名,同一資料夾之 `report.html` 與 `report.htm` 共用而互相覆寫圖片(真 Word 實測).
- 規則:
  1. `src/WDocx2html.mjs` 以 wsemi `pmKeyMutex` 排隊(模組層一個 `runByOut`),鍵為 `getOutKey(fpOut)`: `toNamespacedPath` 後去最後一段副檔名並轉小寫.不自寫佇列.
  2. 入口檢測不排隊(無效輸入立即 reject);取得執行檔、建資料夾、取轉檔前狀態戳、轉檔、驗輸出**全部**在輪到之後才做:狀態戳須於前一個呼叫寫完後才取.
  3. 各呼叫各自回報自己之成敗,前一個失敗不影響後一個;鍵不同者照常並行.
  4. 刻意不處理: 跨行程、經連結到達同一資料夾、轉檔期間由其他程式改寫 `fpOut`(README〈輸出位置與同時呼叫〉已載).
- 盤點指令: Grep `execProcess\(` 於 `src/`(應只有 1 站,在 `convert` 內);Grep `convert\(ci\)` 於 `src/`(應為定義 1 處與 `runByOut(…)` 內之呼叫 1 處).
- 測試: `test/unit-WDocx2htmlInput.test.mjs`〈calls that write the same output〉(替身寫出期間持有佔用標記,重疊者必有一方失敗;並驗第一個落定當下替身只執行過 1 次;同路徑、大小寫、`\\?\` 寫法、`.html` 與 `.htm`;成敗各自回報;不同輸出者並行〔第一個等第二個之輸出出現才寫〕).
- 變更紀錄: 2026-12-29 新增(dx1784).

## R-WORD Word 實例須自行建立、只結束自己者

來源:主控排程第 408 項(2026-11-10,源自使用端之調查:兩行程同時轉檔互相關掉對方文件).範本為 w-html2docx 之 `sgud/rule/rulebook.md`〈R-WORD〉(同形站點另有 w-docx-split、w-docx2pdf);本節條號與其一致,內容依本套件(docx 輸入、html 輸出)調整.

| 規則 | 內容 | 站點 | 測試 |
| --- | --- | --- | --- |
| R-WORD-01 | 取得 Word 一律 `win32com.client.DispatchEx('Word.Application')`(CoCreateInstanceEx,每次另起 WINWORD;實測已有其他 Word 時亦另起).**不得**用 `Dispatch`:pywin32 之 `Dispatch` 內部先 `pythoncom.connect`(GetActiveObject)連上已在執行之 Word(他行程之轉檔或使用者開啟者),轉完 `Quit(0)` 即以不儲存結束對方 | `srcPython/docx2html.py` 之 `docx2html` | 〈Word instance isolation〉①②③④ |
| R-WORD-02 | 只結束自己之實例:收尾一律經 `closeOwnWord`——關閉本行程之文件(關閉失敗者仍屬本行程,以 COM 物件身分比對,不以路徑:他人可能重開同一路徑),再以 `countOtherDocs` 盤點實例內非本行程之文件(含不在 `Documents` 內之受保護檢視視窗 `ProtectedViewWindows`);有他人文件**或無法判定**(讀取失敗,有界重試 10×0.5 秒後)時**不 Quit**(stderr 印 `Word instance is kept since …`),實例已不存在(RPC 斷線類錯誤)則不再動作,否則 `Quit(0)`.why:`DispatchEx` 所建之實例仍登錄於 ROT,他行程之 `Dispatch` 可連上並於其中開文件(實測);寧可留下實例,不關他人之文件.限制:盤點與 Quit 之間他人仍可連入;他人取用本行程已開之同一文件物件時,本行程之 Close 仍會關掉它(須對方改用 `DispatchEx`) | `closeOwnWord`,`countOtherDocs` | ④ |
| R-WORD-03 | 例外路徑不殘留:`Visible`/`DisplayAlerts` 之設定與轉檔同在 `try` 內,任何例外(含開檔失敗、`SaveAs2` 失敗)皆經 `finally` 之 `closeOwnWord` | `docx2html` | ③ |
| R-WORD-04 | 輸入檔以唯讀開啟 `Documents.Open(fpIn, False, not isSamePath(fpIn, fpOut))`(位置參數依序為 FileName,ConfirmConversions,ReadOnly);轉檔器只 `SaveAs2` 至 `fpOut`.why:各轉檔各一個實例,兩轉檔以可寫方式同開同一檔時,後開者跳出「檔案使用中」對話框(可見)而停住(實測;DisplayAlerts=False 擋不住).**例外**:`fpOut` 即輸入檔時可寫開啟(同範本之同檔例外);於 Word 16.0 此情境改前即回報 error(儲存與開啟中之檔同名,`-2146821994`),唯讀開啟亦同一 error,故例外在本機不可觀察(等價變異),保留以維持改前語意.限制:唯讀只解此鎖檔情境,編碼、密碼、修復、安全警告等互動仍可能出現(改前即有) | `docx2html`,`isSamePath` | ②(同一輸入檔同時,錯開 1.5 秒,交錯);⑤(保留測試) |
| R-WORD-05 | 不開可見視窗:`app.Visible = False`,`app.DisplayAlerts = False`;測試中扮演他行程之 Word 亦一律隱藏 | `docx2html`,`test/tools/wordInstance.mjs` | 全組 |
| R-WORD-07 | 〈不開可見視窗〉之測試判準(2026-12-22,自 w-docx2pdf 之 R-WORD-07 移植;屬測試規則,產品不變;編號與同族套件一致):**可見視窗看門狗不得在「首次見到」即結束自動化實例**.看門狗(`startVisibleWordWatch`)首次見到視窗只記 `VISIBLE`;同一視窗連續可見達 `killAfterMs`(預設 5 秒)才記 `STUCK`,屬自動化實例(命令列含 `/Automation`)者此時才結束並記 `KILLED`;`visibleSince` 只回報「Word 主視窗(類別 `OpusApp`)一出現即算」與「`STUCK`／`KILLED`」.why:Word 轉檔時偶發閃出約 13～223 毫秒即自行消失之訊息框(類別 `NUIDialog`),輪詢恰看見即結束正在轉檔之實例,使轉檔失敗或轉檔器停住;閃現是否被看見取決於輪詢相位與負載,不可作斷言依據 | `test/tools/wordInstance.mjs` 之 `startVisibleWordWatch` | 〈Word instance isolation〉全組(皆經看門狗) |

盤點指令:

```
git grep -n "Dispatch(\|DispatchEx(\|GetActiveObject\|\.Quit(" -- srcPython
git grep -n "Documents.Open(" -- srcPython
```

判準:`srcPython/` 取得 Word 只有 `wc.DispatchEx('Word.Application')` 一處,無 `Dispatch(`;`.Quit(` 只在 `closeOwnWord`;`Documents.Open(` 以第三個位置參數 `not isSamePath(fpIn, fpOut)` 開啟.

建置:改 python 後須重建 exe 並同步 `bin/docx2html.exe` 與 `src/docx2html.exe`(R-BIN-DOCX2HTML-01 規則 2、3).`srcPython/build.bat` 為舊式多步驟(含 `pause`、會重產 `docx2html.spec`),不直接執行;實際建置指令:`python -m PyInstaller srcPython/docx2html.spec --noconfirm --clean --distpath <暫存夾>/dist --workpath <暫存夾>/build`(與 `pyinstaller -F docx2html.py` 同選項),再複製 `docx2html.exe` 至上述兩處.

驗證法:`test/tools/wordInstance.mjs` 為範本之可移植輔助(複製自 w-html2docx,另加 `startBorrower` 之 `attachMs`、`waitDocs` 選項與 RPC 斷線時不重試);`test/tools/docxFixture.mjs` 組最小 docx(僅段落文字,不含外部連結:含外部連結之 docx 開啟時 Word 會跳可見之「安全性注意事項」對話框);`test/tools/binEnv.mjs` 自 `bin/` 建本機鏡像.輸入為 docx 而無 http 資源可扣住轉檔,故以「多段落 docx＋大的 `execFontGrow`」拉長轉檔,並以可觀察條件同步(轉檔器之 WINWORD 出現;借用者見實例內文件數達 1=輸入檔已開啟).

## R-TEST 測試

- 需實際 `docx2html.exe` 之功能測試(`test/WDocx2html.test.mjs`)以本機鏡像供檔(不連外網):`convert` 案內嵌鏡像設定;〈Word instance isolation〉以 `test/tools/binEnv.mjs` 之 `setBinEnv`.
- 〈Word instance isolation〉(6 案:①③②a②b④⑤)須在**無其他 WINWORD**時執行(有則整組略過並印出原因:修前之轉檔器會借用並結束之,且④無法確定連上本行程之實例);略過或初始化前失敗時 `after` 不結束任何 WINWORD.收尾以 `killNewAutomationWords` 只結束本組新出現之自動化 Word;有強制結束者(含可見視窗監看所結束者)再以 `clearDisabledItems` 清除指向 repo 內檔案之 Word 停用項目——強制結束開著文件之 Word 後,Word 將該文件列入 `HKCU\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems`,之後開該檔即跳出可見訊息框而停住(實測).測試是否可自動刪除使用者登錄中指向 repo 之停用項目,待主控裁示(範本 hd408 報告〈需裁示〉).
- 〈WDocx2html when docx2html.exe fails internally〉(6 案,R-CONVERT-RESULT-01)同樣須在**無其他 WINWORD** 時執行(有則整組略過並印出原因);開檔失敗案先起可見視窗看門狗,`after` 同〈Word instance isolation〉收尾(只結束本組新出現之自動化 Word,有強制結束者再清除指向 repo 內檔案之 Word 停用項目).
- 〈Word instance isolation〉、〈… fails internally〉與 `convert` 同檔:mocha `--parallel` 下不同檔會同時用 Word.
- 改動範圍 → 測試:改 `srcPython/docx2html.py` → 重建 exe 並同步兩處 → 清單同步後跑 `WDocx2html.test`(`convert`、〈Word instance isolation〉與〈fails internally〉)與 `unit-binManifest`;改 `src/chkInput.mjs`、`src/judgeConvertOutput.mjs`、`src/WDocx2html.mjs` 或 README〈失敗訊息〉→ 跑 `unit-WDocx2htmlInput`、`unit-judgeConvertOutput` 與 `WDocx2html.test` 之〈fails internally〉;本套件無瀏覽器 e2e.
