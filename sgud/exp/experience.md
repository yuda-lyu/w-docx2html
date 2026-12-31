# 累積經驗

本檔為執行工作時特有之累積經驗,留給後續之嘗試、執行與判斷.

## 外部執行檔改制式規格(2026-10-28,bin-docx2html)

- 範本來源: 主控任務 20261028054319 `agent-out/wsemi-run04-修正報告.md` §8;規則見 `sgud/rule/rulebook.md` R-BIN-DOCX2HTML-01.
- `.npmignore` 須同時列 `test/_tmp`: 有 `.npmignore` 時 `npm pack` 不讀 `.gitignore`,而測試夾具(`test/_tmp/*/…/docx2html.exe`)在 `mocha --parallel` 下與 T1(`npm pack --dry-run`)並行,夾具中之 `.exe` 會被列入清單使 T1 偶發失敗.
- 主檔 `dist/w-docx2html.umd.js` 為預設匯出單一函數之 UMD;`ensureBins` 以靜態屬性 `WDocx2html.ensureBins` 掛上,不加具名匯出(具名匯出會使 `require()` 回傳物件而非函數,破壞既有 CJS 呼叫).
- `pkgRoot` 以 `import.meta.url` 推得(`src/` 與打包後 `dist/` 皆在套件根下一層;rollup 3 於 UMD 會把 `import.meta.url` 轉為取 `__filename`,以現行 `toolg/gDistRollup.mjs` 設定建置後模擬安裝實測可用);舊版 `autoDownloadFiles` 以 `process.cwd()` 找 `src/` 或 `node_modules/w-docx2html/src/`,工作目錄不是專案根時會找不到.新版與工作目錄無關.
- 驗證 `pkgRoot` 與工作目錄無關,**不能在測試行程內 `process.chdir` 後再呼叫**: `pkgRoot` 於模組載入時就固定,載入後才 chdir 抓不到「改取 `process.cwd()`」之退化(變異存活).須以子行程於他處工作目錄載入模組(`test/tools/ensureBinsChild.mjs`).
- 驗證「套件端不轉傳 `floatingManifestUrl`」須傳**無效值**(如 `not-a-valid-url`): 該選項只在主幹模式生效,傳有效網址時轉傳與否行為相同(等價變異);傳無效值則轉傳時 wsemi 以 `E_ARG` 拒絕.
- 以 tmp 副本跑變異(`.npmignore` 與清單、`ensureBins` 各選項、主檔屬性、相容層)13 式: 初跑 11 殺 2 存(上兩項),補強後 13/13 殺.`.npmignore`、`.gitignore`、`WDocx2html.mjs`、`README.md` 為 CRLF,以字串比對式變異須用 `\r?\n`.
- 功能測試(`test/WDocx2html.test.mjs`)需要實際執行檔: 以 `W_BIN_MIRROR`(本地資料夾,結構 `<鏡像>/w-docx2html/<sha256>/docx2html.exe`)＋`W_BIN_CACHE`＋`W_BIN_OFFLINE=1` 供檔,測試結束還原環境變數(mocha `--parallel` 之 worker 會被後續測試檔重用,環境變數不還原會外溢).
- 舊版相容: `src/docx2html.exe` 留在 repo(舊版自主幹下載它),不入 npm 包;更新執行檔時須同步 `bin/` 與 `src/` 兩處(`test/unit-binManifest.test.mjs` 比對兩者相同).

## Word 實例隔離(2026-11-10,dh408)

- 範本為 w-html2docx 之 hd408(規則 R-WORD,機轉探測見其 `sgud/exp/experience.md`〈Word 實例隔離〉):`Dispatch` 先 GetActiveObject 連上已登錄於 ROT 之 Word,轉完 `Quit(0)` 關掉他人文件;`DispatchEx` 另起實例但仍可被他行程之 `Dispatch` 連上,故收尾須盤點他人文件;兩獨立實例可寫開同一檔會跳可見之「檔案使用中」對話框,故輸入檔唯讀開啟.本套件依其改寫,未另行發明.
- **docx 輸入無 http 資源可扣住轉檔**(範本以 html 內的 http 圖扣住 Word 匯入).試過含外部連結圖之 docx(`a:blip r:link`、`TargetMode="External"`):Word 開啟時確會向網址取圖(扣住可行),但其後跳出可見之「Microsoft Word 安全性注意事項」對話框(`NUIDialog`),轉檔失敗(看門狗結束後 RPC call failed)或停住至逾時;一次懸住的實例還使後續 `Dispatch` 連上它而一併停住.故棄用,改以「多段落 docx＋大的 `execFontGrow`」拉長轉檔.
- 拉長轉檔的量:3000 段落 `execFontGrow` 10/40/60 約 3/6/8 秒;100 次且借用者同時輪詢曾達 96 秒(字級放大使版面暴增,不可預期);最終 5000 段落、60 次(約 10 秒,整案 12~14 秒).同步點用可觀察條件,不用固定等待:轉檔器之 WINWORD 出現(輪詢 `tasklist`);借用者以 GetActiveObject 連上(有界重試)後等 `Documents.Count >= 1`(輸入檔已開啟),再 `Documents.Add()`;對方新增文件時 `conv.done === false` 為斷言前提.
- 借用者讀文件數:`$w.Documents.Count` 可;經 `GetType().InvokeMember('Count', GetProperty, …)` 讀集合物件的 `Count` 回 `DISP_E_UNKNOWNNAME`(0x80020006),`InvokeMember` 只適用 Word 忙碌時讀寫 `Content.Text`.實例已被 Quit 時寫入回 `0x800706BE`(RPC call failed),重試無益,借用者遇 RPC 斷線類(`0x800706BA`/`0x800706BE`/`0x80010108`)即不再重試,修前紅測因此在數秒內以 `SETFAIL` 乾淨失敗而非逾時.
- (dh408 當時,已於 dx410 修正,見下節)`WDocx2html` 對轉換失敗仍回 `ok`:exe 以標準輸出回報 `error: …`、離開碼 0,JS 端不檢查(程式內檢查已註解掉).故成功案以「輸出檔是否產生且含來源標記」判定,錯誤案(輸出路徑無效、輸入檔不存在)直接呼叫 exe 檢查標準輸出.Word 找不到輸入檔之訊息含該檔名(路徑中段被截成 `...`).
- 輸出為 html:Word 的 filtered HTML 會在文字中折行,斷言前先 `replace(/\s+/g, ' ')` 並以單詞標記(無空白)比對.
- ⑤ `fpOut` 即輸入檔:改前即回報 error(儲存與開啟中之檔同名,`-2146821994`)且輸入檔不變;唯讀開啟亦同一 error.`isSamePath` 例外於 Word 16.0 不可觀察(變異體「一律唯讀」存活),測試只能是改前行為之保留測試.
- 看門狗結束的可見視窗所屬 Word 亦屬「被強制結束」:開著文件者會被列入 `DisabledItems`(②b 修前紅跑出現一筆,指向 `test/_tmp/…/race.docx`),範本之 `after` 只在自己 `taskkill` 時清除,本套件改為「自己結束或看門狗結束皆清」.紅跑結束後仍須以 `clearDisabledItems` 回驗.
- 新 exe 為 9515276 位元組(前版 11183560):建置環境 Python 3.14.3、PyInstaller 6.22.3(前版為 2025-12 建置);輸出經 L3 比對與前版位元組相同(4 組輸入).
- `srcPython/build.bat` 於 1.0.99 以前不可直接執行:三個 `pyinstaller` 指令依序為 `-F docx2html.py`、不存在的 `build.spec`、`docx2html.py`(onedir),各接 `pause`,且會重產 `docx2html.spec`.2026-12-31 起改為以 `docx2html.spec` 建置之單一指令;末尾有 `pause`,無人值守時直接執行其內之 `python -m PyInstaller …`.
- 模擬夾做法(第二段前驗證全套):依 `git ls-files -co --exclude-standard` 複製 repo 至 `./tmp/<任務>/rc/`,換入新 exe(`bin/` 與 `src/`)並把清單的 sha256/大小改為其值;不需 node_modules 連結(Node 自上層目錄解析 repo 的 `node_modules`),以 `spawnSync(node, [mocha.js, …], { cwd: rc })` 執行,清理時無連結待拆.
- Git Bash 對以 `/` 起首的參數做路徑轉換:`--grep "/isolation (…)/"` 被轉成 `C:/Program Files/Git/isolation …`,mocha 得 0 案;排除單案改用 `--grep 關鍵字 --invert`,中文 grep 字串直接傳遞可用.
- 變異驗證:變異版 py 複製到 `./tmp/<任務>/mut/<名>/` 以 `PyInstaller -F --specpath` 建單獨 exe,模擬夾換入後跑相關案:收尾一律 Quit 被④殺,可寫開啟被②b 殺(跳可見對話框,看門狗結束),一律唯讀存活(等價).

## 轉換失敗判定(2026-11-11,dx410,規則 R-CONVERT-RESULT-01)

- 範本為 w-docx-split 之 `judgeSplitOutput`(fail-closed)＋w-html2docx 之「判成功後另驗輸出檔」;本套件兩者合併於 `src/judgeConvertOutput.mjs`(預設匯出判輸出、具名匯出 `judgeConvertFile` 驗輸出檔),**不重建 exe**(重建走 U1 釘選流程且須主控提交;即使日後 exe 改以非 0 離開碼回報,輸出判定仍須保留,舊版 exe 可能被釘選).
- exe 失敗訊息為 big5(中文系統),`execProcess` 預設 utf8 解碼會成 U+FFFD;給 `{ codeCmd: 'auto' }` 即可,測試以「訊息不含 U+FFFD」鎖住(變異 `no-codeCmd-auto` 被殺).實測訊息: `[E_CONVERT_FAILED] (-2147352567, '發生例外狀況。', (0, 'Microsoft Word', '檔案似乎已毀損。', 'wdmain11.chm', 25272, -2146822496), None)`,不含輸入路徑.
- 「exe 報 success 而 `fpOut` 未產生」可由真 Word 重現:`fpOut` 無副檔名(如 `out/noext`)時 Word `SaveAs2(..., wdFormatFilteredHTML)` 另存為 `out/noext.htm`,exe 仍印 `success`.這是判成功後另驗輸出檔唯一可用真 Word 觸發之路徑(`fpOut` 為資料夾、空檔等由純函數 `judgeConvertFile` 之單元測試覆蓋);因此無副檔名之 `fpOut` 呼叫端由「回 `ok` 並自行找 `.htm`」變為 reject,屬對外行為變化(README〈Breaking changes〉).
- `fpOut` 已有舊檔且轉換失敗時:Word 開檔失敗不寫輸出,舊檔內容不變(實測);本套件不刪除舊檔,測試斷言 reject 且舊檔內容未被改寫成轉換結果.舊檔不在判定範圍:`judgeConvertFile` 只驗存在且非空,**不比較修改時間**,故「exe 報 success 但實際沒寫、而 `fpOut` 恰有舊檔」無法分辨(exe 於 `SaveAs2` 成功後才印 `success`,此情境不預期發生).
- 開檔失敗之 Word(非 docx、損毀 docx)於本機 16.0 乾淨結束:可見視窗看門狗 0 筆 `VISIBLE`/`KILLED`、無停用項目、無殘留 WINWORD(ProtectedView 與修復對話框未出現);仍保留看門狗與 `clearDisabledItems` 收尾,因換機器或 Office 版本可能不同.
- 工具:`quiet-run` 在 Git Bash 下以 `cmd` 執行,`node_modules/.bin/mocha` 會報「`node_modules` 不是內部或外部命令」;改 `node node_modules/mocha/bin/mocha.js --no-parallel <檔> --grep <關鍵字>`(`--grep` 以 `|` 分隔多關鍵字可,避免以 `/` 起首).
- 變異驗證 14 式＋對照組於 `./tmp/dx410/mut/<名>/` 之副本執行(副本在 repo 之下,Node 自上層解析 `node_modules`,無須連結),14 式皆殺、對照組全綠:判輸出 8 式(success 優先、空/未知輸出視為成功、回顯其餘輸出、失敗碼、`error:` 改包含比對、`success` 改包含比對、取最後一個 `error:`、不 trim)與驗檔 3 式(`size >= 0`、訊息回顯路徑、讀不到視為有效)由單元測試殺;不給 `codeCmd`、略過判輸出、略過驗檔 3 式由真 Word 案殺.未做「拔除 `isFile()`」一式(資料夾之 `size` 在 NTFS 上為 0,可能為等價變異,未實測).
- 新檔以 Write 寫成 LF,須轉 CRLF(`.editorconfig`: `end_of_line = crlf`;既有檔經 Edit 會保留 CRLF);轉換用 `./tmp/` 內暫存腳本,只處理指名之檔.
- wsemi 1.9.64 起 `E_OFFLINE_MISSING` 之訊息只列檔名並指向「this error 之 `missing` 欄位」,但 `WDocx2html()` 以字串 reject、無此欄位,透傳會誤導,故該碼之字串由包裝自組(只含檔名與「呼叫 `ensureBins()` 讀 `err.missing[]`」);測試改驗 `err.missing[]` 欄位與「訊息不含 sha256、路徑」(原案之 `<W_BIN_MIRROR>/…` 提示改以有鏡像之案驗 `mirrorPath`),字串案另於同環境呼叫 `WDocx2html.ensureBins()` 驗其 `err.missing[0].cachePath`;包裝之 2 式變異(字串夾帶快取路徑、改回透傳)皆被字串案殺.

## 入口檢測與輸出保護(2026-12-06,wh916,規則 R-INPUT)

- 範本為同族 w-docx2pdf(dp916、dp916b)與 w-docx-split(ds916)之 `src/chkInput.mjs` 與替身測試;本套件之執行檔取自 `ensureBins` 清單(同 w-docx-split),替身作法為「模擬安裝夾(複製 `src/*.mjs`、清單改為替身 exe 之 sha256 與大小)＋本機鏡像＋`W_BIN_CACHE`/`W_BIN_OFFLINE`」,以 Windows 內建 `csc.exe` 編 C# 替身(`test/tools/fakeDocx2html.mjs`).替身模擬 Word 之 `SaveAs2` 於無副檔名時追加 `.htm`,使無副檔名之案不需 Word 即可測.
- **別名毀檔之實測結果與預期相反**: 任務書預期 `fpOut` 為 `fpIn` 之別名(UNC 管理分享等)會毀 `fpIn`(ds916 於 w-docx-split 實測 UNC 別名會被覆寫).本套件以真 Word 對現行 exe 實測 14 種別名(同字串、大小寫、`\\?\`、UNC 管理分享 4 種、8.3 短名 3 種、junction 2 種、硬連結、隱含 `.htm`),**全部由 Word 自行拒絕、`fpIn` 位元不變**.機轉推論: `docx2html.py` 以唯讀開啟 `fpIn` 後對**同一個 Document 物件** `SaveAs2`,Word 以檔案身分判為同檔(錯誤碼 `-2146821994`「不相容的檔案類型及副檔名」,8.3 短名輸出為 `24836`「檔案已在別處開啟」,`\\?\` 輸出為 `36966`「指令失敗」,隱含 `.htm` 為「唯讀檔案無法儲存」);w-docx-split 之分割器是**另開新文件**再 `SaveAs2` 到輸出夾,故不受此保護.結論: 別名風險取決於「`SaveAs2` 之物件是否為被開啟之輸入文件」.入口檢測仍採(提前失敗、不啟動 Word、不依賴 exe 版本),修前紅以替身 exe(直接寫出)示 JS 層原無防線.探測腳本不在 repo,作法: 於 `./tmp/` 夾具內逐案以 `WDocx2html` 轉檔,記 `fpIn` 之雜湊與檔頭、結果、殘留 WINWORD、可見視窗.
- Word 對 `fpOut` 副檔名: 無副檔名才追加 `.htm`;`out.txt` 等其他副檔名原樣保留,內容為 HTML(實測 `out.txt` 開頭為 `<html>`).
- **`Font.Grow()` 之階數(上限 180 之依據)**: 以隱藏之自有實例、空白文件實測,起始字級 1、11、72、500、1600 pt 各需 179、169、157、114、4 次達字級上限 1638 pt,其後再呼叫字級不變;階梯為 1~12 逐 1 pt、14~28 逐 2 pt、28→36→48→72、其後逐 10 pt 至 1630、末步 1638;180 次呼叫約 3 秒.混合字級之文件未另行實測(各段字級皆不小於 Word 之最小字級 1 pt,故 179 次為上界之推論).
- 「輸出檔須為本次所寫」之取捨(R-CONVERT-RESULT-01 規則 6): 曾考慮①暫存再取代(使 Word 產生之 `<fpOut>_files` 等相對引用與輸出位置改變,且「失敗時不動舊檔」之既有處置已滿足)②入口拒無副檔名(改變已定處置)③轉檔前記錄狀態戳(採用).狀態戳須含修改時間: 舊檔與新輸出同內容同大小、同 ino 就地覆寫時,只有修改時間分得出(單元案以 `utimes` 設舊檔為 2020 年驗證,拿掉修改時間之變異被殺).
- 工具: `quiet-run --lock-word` 跑真 Word;`mutcheck` 對本輪改動行機械變異(只取非 Word 之單元測試檔,見報告);`mutcheck` 執行期間於同一工作樹改其他檔(README、sgud)會使其結束時 `git status` 前後不同而離開碼 4(src 已以 sha256 還原),須等它跑完再改文件.
- 兩層互為備援者(字串層與身分層)之單獨鑑別: 於 `chkInput` 加可注入之 `fsx`(只供 `getFileId`),測試以 `ino` 為 0 之替身使身分層不判,字串層才單獨受驗(外審與自選變異 W11 皆指出「拿掉字串層 `includeSelf` 仍全綠」);同法驗「不存在之 `fpOut` 之身分 `''` 不得等於 `fpIn` 之身分 `''`」.
- 探測 8.3 **資料夾**名須用 `FileSystemObject.GetFolder(...).ShortPath`(`GetFile` 對資料夾失敗而回空字串,`path.join('', 'x')` 變成相對路徑,探測誤測了另一個檔); 真 Word 實測 8.3 資料夾名別名亦由 Word 自行拒絕.
- 外審(Console 免費 deepseek 額度用盡 → Go 方案 `deepseek-v4.1-flash`)提出之「`dist/` 為舊版」屬誤報(`dist/` 於發布時自動產製,以暫存建置之 UMD 驗證 `chkInput` 入口檢測可載入且生效).

## 可見視窗看門狗改為連續可見才結束(2026-12-22)

- 同族 w-html2docx 全套曾紅 1 次而單獨重跑全過,推斷(未重現)為看門狗於首次見到閃現之訊息框即結束正在轉檔之 Word.同族 w-docx2pdf 已於 2026-12-07 改為連續可見 5 秒才結束(R-WORD-07),本套件未同步;本日移植(函數逐字相同).
- 同族套件共用之測試工具(`test/tools/wordInstance.mjs`)其一修正判準時,其餘各套件須一併移植,否則同一缺陷在他套件再出現.

## 外審發現之修正輪(2026-12-29,dx1784)

- **Word 另存之落點(真 Word 16.0 實測)**: 附屬資料夾依去副檔名之主檔名命名,`report.html` 與 `report.htm` 共用同一個,後轉者覆寫前者之 `image001.jpg`;`a.b.html` 為 `a.b`、`x.txt` 為 `x`、`v1.2 report` 為 `v1`.尾碼依 Word 之語言而異(繁中版為 `.files`,英文版為 `_files`),文件與程式都不可寫死.`noext` 實寫為 `noext.htm`;`.html`、`.abc` 與 `\\?\`、`\\.\` 起首之 `fpOut` 皆「指令失敗」(36966).
- **`chkPath` 之 `winName` 擋不住具名管道與資料流寫法**,須並給 `file: true`;`file: true` 又放行 `\\.\<磁碟>:\…`(依其內之磁碟路徑判定),Word 則必失敗,故入口另拒.改用共用函數前後以同一批 125 個輸入逐列比對,不同 24 列全部為「改前放行、改後拒收」或訊息更明確,一般路徑 0 列不同.
- **孤立代理碼元**: Node 之檔案函數把它換成 U+FFFD 後存取,而 `JSON.stringify` 原樣跳脫,轉檔器收到原碼元:入口看到之檔與轉檔器所開之檔不同.
- **不啟動 Word 而驗轉檔器之輸出編碼**: 以真 `docx2html.py` 加一個同名之假 `win32com` 模組(令開檔拋出指定文字之例外),stdout 接管線即可重現;不必用 exe.
- **替身之共用紀錄檔**: 兩個替身同時執行時搶寫同一 `runs.log` 得 `IOException`,替身把它印成 `error:`,看起來像被測物失敗(偶發 1／3).替身自己之共用檔須遇占用重試;驗[不重疊]另用佔用標記檔,不可借紀錄檔之碰撞.
- **文件訊息表之比對**: 表內有概括之列(`[E_CONVERT_FAILED] <原因>`)時,只驗「每種訊息有某列相符」會漏掉缺少固定字樣之列;改為取字面最長之相符列並要求一一對應.

## 時限、回收與既有輸出之保全(2026-12-31,dh2037)

- **另存為 html 不能「先存到暫存夾再移入」**: 原擬於輸出位置之同夾建專屬暫存夾,以相同主檔名另存其內,成功後才就位.html 對附屬資料夾之引用確為相對路徑(`<主檔名>.files/image001.jpg`),看似可搬;但 Word 依存檔位置改寫文件內之相對超連結,另存至多一層之夾時 `../in/x.pdf` 成為 `../../../in/x.pdf`,移入後連結失效.以同夾不同主檔名另存再改名亦不行(附屬資料夾名與引用皆帶主檔名).故改為 Word 直接寫至 `fpOut`,轉檔前備份、失敗還原(R-CONVERT-WRITE-02).驗證搬移是否等價時,樣本須含相對超連結,只含圖片者看不出來.
- **Word 對既有輸出之處置(改前即如此)**: 只覆寫同名之圖;上次較多之圖、使用者自放之檔與子資料夾皆留著;新文件沒有圖時附屬資料夾完全不動.附屬資料夾內只見 `image<數字>.<副檔名>`,備份與清除因此只認此樣式.
- **以改名放回備份會改掉檔名之大小寫,並使 8.3 短名所指之長檔名遺失**: 使用端以 `O.HTML` 或短名指定既有之 `o.html` 時,放回之檔名成為所給之寫法.備份時須以 `fs.realpathSync.native` 取磁碟上所記之檔名.
- **路徑長度(真 Word 16.0)**: 開檔 259 可、260 拋「找不到您的檔案」(此點為 w-docx2pdf 之實測,本套件只測 259 與 261)、261 以上不拋錯而回傳空值;另存之 `fpOut` 無圖者 255 可、256 起「字串超過 255 個字元」,有圖者 240 可、247 起「支援檔案的路徑太長」(附屬資料夾內之檔較長).
- **連結圖會跳可見對話框**: 夾具改以 `r:link` 連到 127.0.0.1 之圖時,Word 開檔即顯示「安全性注意事項」,不能用來扣住轉檔(匯出 pdf 之 w-docx2pdf 可用).扣住開檔期間改用附加範本,另存期間改用加長之含圖文件並於見到圖之暫存檔時才到時(`test/tools/saveTimeoutProbe.py`).
- **Word 另存已篩選 html 之暫存名(真 Word 16.0,列舉輸出夾,時刻之解析度約 16 毫秒)**: 先寫 `o.htm_`(副檔名末字改為底線,約 35 至 60 毫秒出現)與 `~$o.html`,再於附屬資料夾寫 `image001.jp_`,完成時改名;就位之瞬間另有 `o.rcv` 與 `~WRL0000.tmp`.另存中被結束者會留下前述各檔,共通檔 `wordGuard.py` 只認 `~WR*.tmp` 與 `mso*.tmp`,其餘由 JS 端之還原清除.初版之還原只認完成後之檔名(`image001.jpg`),直到以真 Word 在另存中令其到時才發現.
- **以固定時間認定[另存進行中]不可靠**: 探測程式原以「另存已開始 1 秒而未返回」令其到時,而量測所得 120 萬字之另存全程僅約 0.5 秒,該案時綠時紅.改以可觀察之條件認定(附屬資料夾出現 `image001.jp_`),並把文件加長至約 800 萬字.
- **`chkPath` 之訊息隨 wsemi 改版而變**: 1.9.132 起 `file: true` 另拒孤立代理碼元與上層資料夾之非法字元,訊息表須跟著增列;原測試只比對自己列出之輸入時照樣全綠.
- 以 `fsIsSameFile` 取代自寫之 `getFileId`: 24 組輸入之判定全部相同.唯一不同者為兩側給同一個不存在之路徑(新者為 true),入口之 `fpIn` 必存在而到不了.

## 收尾未能正常完成之 Word(2026-12-31,dh2037 接續)

- **`Close`、`Quit` 之錯誤不可略過**: 前一輪之測試只有[開不成][存不成]之失敗,此時 Word 仍能正常結束,故全綠;放大字級過大使 Word 停在對話框時,文件關不掉、`Quit` 也拋錯,收尾把兩者略過即結束轉檔器,Word 與對話框永久留在桌面.失敗之案須含[Word 停在對話框]一種.
- **以真 Word 重現對話框**: `test/docin.docx`(全文 12 pt)放大字級 112 次起,`Font.Grow()` 拋[無效指令](scode `-2146819189`)並跳出[記憶體或磁碟空間不足。Word 無法顯示要求的字型。];其後 `Close` 拋 `-2147418111`,`Quit` 拋 scode `-2146822966` 並跳出第二個對話框.`Documents` 之列舉仍可用,不可據以認為實例正常.
- **量測收尾是否停住**: 對 Word 之行程呼叫 `NtSuspendProcess`(不影響他行程之 Word),`Close`、`Quit` 與釋放 COM 物件三者皆不返回,直到該行程被結束.釋放 COM 物件發生於 `finish()` 之後,原設計於此時已停止計時,有時限者亦停不下來;只量 `Close` 與 `Quit` 會漏掉這一處.正常時釋放亦非隨即返回,約 1.3 秒,至 Word 之行程結束為止;比較轉檔耗時須含這一段.
- **結束 Word 之同時,停在 COM 呼叫之主執行緒隨即返回**: 它會先走到 `os._exit`,而監看執行緒之登錄清理只做到一半.結束行程前須等回收做完(`exit` 取 `_lockRecover`);測試時把清理放慢半秒即可穩定重現.
- **注入等待秒數之測試須給整數**: `WaitForSingleObject` 之毫秒引數為整數,`0.3 * 1000` 為浮點數而拋 `ArgumentError`,看起來像被測物失敗.

## 開檔拋錯而文件其實已開啟(2027-01-01)

- **`Documents.Open` 拋錯不等於沒有開成**: 字級 1638 點之輸入,Word 拋[Word 無法開始事件](scode `-2146822286`)而該檔已在實例內並有視窗;改前把它當成他人之文件而保留 Word.對它 `Close` 與其後之 `Quit` 皆成功.
- **拋錯當下不可用 COM 找它**: 列舉 `Documents`、取 `ActiveWindow.Hwnd` 遇 Word 無回應時不返回,而結果未定之前沒有收尾上限.改以視窗清單(`EnumWindows` 與 `GetWindowTextW`,不送訊息)取開檔前後之差,COM 之盤點留到 `conclude` 之後.以替身令列舉不返回、不縮短上限量得 30.6～30.7 秒結束並回報原錯誤.
- **只憑檔名或路徑都會認錯**: 他人可能先前已開或其後才開同一檔;須[開檔期間新出現]且路徑與視窗代號皆符.
- **同一實例內已有同名文件時不可呼叫 `Open`**(真 Word 實測):同一檔者,`Open` 把該文件由可寫改為唯讀並回傳它,已改動他人之文件;同名之他檔者,Word 跳出可見視窗而不返回(看門狗 5 秒後結束).初稿為[開檔後才核對是否他人者],即因此改為開檔前以視窗清單拒絕.
- **以子行程代表 Word 之替身,須等它開始執行**: 行程剛起之數毫秒內,`NtQueryInformationProcess` 查其命令列會暫時失敗(100 個行程中 2 個,最晚於起始後 5.9 毫秒;其後 2 萬次皆成功),而替身不等待各次重試,當下即走到行程之認定,偶發得[命令列沒有 /Automation]而轉紅.子行程先印一行,讀到後才視為起動;真 Word 之 `DispatchEx` 返回時早已開始執行,不受影響.
