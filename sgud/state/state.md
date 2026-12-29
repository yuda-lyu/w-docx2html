# 狀態

本檔記 w-docx2html 各功能之**現況**(做到哪裡、對應之規則帳本條目與測試檔、已知缺口與待辦、最近一次驗證);只記現況、不寫過程(過程見 `sgud/exp/experience.md`).

本檔 2026-10-28 新建(此前無 sgud).最近更新: 2026-12-29(dx1784,晚於 1.0.98).

## docx 轉 html(`WDocx2html`)

- 現況: 僅 Windows;以 `docx2html.exe`(srcPython 以 win32com 驅動 Word,PyInstaller 打包)轉換,輸入 base64 JSON(`fpIn`、`fpOut`、`execFontGrow`).
- 測試: `test/WDocx2html.test.mjs`(需本機有 Word;執行檔以本機鏡像供檔,斷言取自校驗後之快取;含 describe〈when docx2html.exe fails internally〉)、`test/unit-judgeConvertOutput.test.mjs`(純函數,不需 Word).指令: `npm test`.
- **轉換失敗判定(R-CONVERT-RESULT-01)**: exe 正常結束時離開碼恆為 0,故 `WDocx2html()` 依輸出判定(`src/judgeConvertOutput.mjs`): 須有 `success` 行且無 `error:` 行,判成功後另驗 `fpOut` 存在、大小 > 0 且為本次所寫(狀態只讀一次,讀不到即失敗);離開碼非 0 者為固定說明加離開碼.以上失敗皆 reject `[E_CONVERT_FAILED] …`;無法啟動者為 `spawn[…]`.`WDocx2html()` 之 reject 一律為字串,全部字樣見 README〈失敗訊息〉(由測試逐一比對).輸出以 `codeCmd: 'auto'` 解碼.
- **同時呼叫(R-CONVERT-QUEUE-01)**: 同一行程內輸出位置相同(去副檔名、不分大小寫)者依序執行;跨行程不處理(README 已載).
- **待辦(轉檔器,主控排程第 1792 項,四套件一起改)**: 失敗訊息含系統字碼頁以外之字元(表情符號、cp950 系統上之簡體字等)時,`srcPython/docx2html.py` 之 `print(state)` 拋 `UnicodeEncodeError` 而以離開碼 1 結束,原診斷遺失(2026-12-29 以真 `docx2html.py` 加假 `win32com` 重現;未以真 exe 重現,因輸入檔不存在時亦先啟動 Word).JS 端已歸為 `[E_CONVERT_FAILED]`;診斷文字於西歐等字碼頁之系統可能亂碼,亦待該項根治.

## 入口檢測與輸出保護(R-INPUT-01~06、R-CONVERT-WRITE-01)

- 現況: `src/chkInput.mjs`(`chkInput(fpIn, fpOut, opt)`)於平台判斷後第一件事執行,全部先於副作用;訊息固定不回顯值;`fpOut` 之形式以 wsemi `chkPath`(`file`、`winName`)判定每一段,無副檔名者即拒;不得為 `fpIn` 或其別名(字串層＋檔案身分層);既存者須為一般檔案;`opt.execFontGrow` 以 `rd.int({ use: 'count', max: 180 })` 轉為數值交 exe;交轉檔器之引數逾 30,000 字元即拒.`fpOut` 所在資料夾於取得執行檔之後才建,失敗為字串 `failed to create the output folder (code …)`.
- 測試: `test/unit-WDocx2htmlInput.test.mjs`(不需 Word,替身 exe `test/tools/fakeDocx2html.mjs`;1 案〔檔案符號連結〕於無建立權限時 pending)、`test/unit-judgeConvertOutput.test.mjs`、`test/WDocx2html.test.mjs`(真 Word:`execFontGrow: '1'`、無副檔名即拒、別名入口即拒).
- 真 Word 實測(2026-12-06,現行 exe): `fpOut` 為 `fpIn` 之 14 種別名 Word 皆自行拒絕、`fpIn` 不變(見 R-INPUT-02);入口檢測屬提前失敗與不依賴 exe 版本,非修補毀檔.
- 已知限制與待辦: ①檔案身分層於不提供 `ino` 之檔案系統不判、磁碟區層級之複本可能誤判;②檔案符號連結別名本機無建立權限,未實測(測試案於有權限之機器會跑);③`getFileId` 為自寫,wsemi 已有 `fsIsSameFile`,可改用(未做);④`\\?\` 起首之 `fpOut` 入口放行而 Word 無法另存(README 已載);⑤Word 之附屬資料夾(依主檔名命名)未納入檢測,只寫文件;⑥wsemi `fsIsFile`／`fsExists` 於 `lstat` 非「不存在」之錯誤而 `stat` 成功之罕見組合會重拋帶路徑之原生錯誤,`chkInput` 不攔(回饋 #10);⑦狀態戳完全相同之覆寫無從分辨,時間戳精度粗之檔案系統(FAT/exFAT)可能誤拒(README〈輸入參數〉已列).
- 最近一次驗證(2026-12-29,dx1784): `npm test`(經測試鎖,含真 Word 案)109 passing/0 failing/1 pending(檔案符號連結案,本機無建立權限);機械變異 129 式殺 128、存活 1(等價:長度上限 30000 改 30001,base64 長度恆為 4 之倍數);逐項改回 17 項皆轉紅;有效輸入新舊對拍(替身)57 筆 0 不同.

## Word 實例(規則 R-WORD-01~05)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 取得 Word | `srcPython/docx2html.py` 之 `docx2html` 以 `wc.DispatchEx('Word.Application')` 另起實例(原 `Dispatch` 會連上已在執行之 Word) | R-WORD-01 | 〈Word instance isolation〉①②④ |
| 收尾 | `closeOwnWord`:只關本行程之文件;`countOtherDocs` 以物件身分盤點他人文件(含受保護檢視);有他人文件或無法判定時不 Quit;`Visible`/`DisplayAlerts` 已移入 `try` | R-WORD-02,03 | ③④ |
| 開檔 | 輸入檔唯讀開啟;`fpOut` 即輸入檔時可寫開啟(`isSamePath`,本機不可觀察,見規則帳本) | R-WORD-04 | ②(同一輸入檔同時,錯開 1.5 秒,交錯),⑤ |
| 執行檔 | `bin/docx2html.exe` 與 `src/docx2html.exe` 已為 dh408 重建者(sha256 `2a34ef38d2ad8e4d9df2c1b0117528198da7b1fe46eaca3101a3ee36a8df79bb`,9515276 位元組;前版 `cc9bb43b…`,11183560),主控已提交(`ada7381`);`bin/manifest.json` 已由主控於 `d223421` 重產(commit `ada7381…`,sha256 與大小相符,`unit-binManifest` 綠) | R-BIN-DOCX2HTML-01,R-WORD | 模擬夾(新 exe＋清單改為其值)全套 27 passing/0 failing |
| 驗證法 | `test/tools/wordInstance.mjs`(可移植輔助,含可見視窗監看)＋`docxFixture.mjs`＋`binEnv.mjs` ＋ `WDocx2html.test` 〈Word instance isolation〉6 案 | — | 修前 exe 紅(①③②a②b④),新 exe 綠 |

- 已知限制:他行程(舊寫法)先 Quit 本行程之實例,或取用本行程已開之同一文件物件時,本行程仍會失敗或關掉該文件,須對方改用 `DispatchEx`(w-html2docx 已修;w-docx-split、w-docx2pdf 由主控另派);盤點與 Quit 之間他人仍可連入;保留實例時之 stderr 提示 JS 端不轉出;`DispatchEx` 本身於取得控制代碼前失敗時無從收尾.
- 未實測:使用者開著可見之互動 Word 時(不得開可見視窗,依機轉推論不受影響);轉檔中使用者自檔案總管開 docx 是否經 DDE 進入本行程之隱藏實例;`countOtherDocs` 之「無法判定→保留實例」分支無法注入,只以讀碼驗證;輸出等價(L3)僅以不含圖片與表格之 4 組輸入比對(HTML 位元組全同).

## 外部執行檔 `docx2html.exe`(R-BIN-DOCX2HTML-01)

- 現況: 已改制式規格(2026-10-28,主控任務 20261028054319,B 類→釘選模式): `bin/docx2html.exe`(主控已提交推送,提交 `924a7a516ef2ac01b6566e866b13383a2e8bc2d3`)＋`bin/manifest.json`(由 `toolg/genBinManifest.mjs` 產生)＋`src/ensureBins.mjs`(轉呼叫 wsemi `fsEnsureBins`,wsemi 1.9.27).`WDocx2html()` 經 `ensureBins({ names: 'docx2html.exe' })` 取得路徑;`WDocx2html.ensureBins` 與 `src/ensureBins.mjs` 供部署前預先取得;`autoDownloadFiles()` 保留為相容層.已移除 `postinstall`、`scripts/install.mjs`、`src/downloadFiles.mjs`(自寫之 `fsDownloadFile` 直連).
- 舊版相容: `src/docx2html.exe` 保留於 repo(舊版自主幹下載),不入 npm 包.
- 2026-11-18 更新(跟跑 wsemi 1.9.64,V20): 離線缺檔(`E_OFFLINE_MISSING`)之訊息不再含 sha256 與路徑,測試改驗 `err.missing[]` 欄位(並新增有鏡像時之 `mirrorPath` 案),`WDocx2html()` 之字串改為只含檔名與「呼叫 `ensureBins()` 讀 `err.missing[]`」之固定說明,README〈外部執行檔〉已補放置位置之讀法;`npm test` 53 passing / 0 failing(修前 49 passing + 3 failing).
- 規則: `sgud/rule/rulebook.md` R-BIN-DOCX2HTML-01.
- 測試: `test/unit-binManifest.test.mjs`、`test/unit-ensureBins.test.mjs`(本機 HTTP `127.0.0.1:8951`、不連外網;子行程工具 `test/tools/ensureBinsChild.mjs`).
- 已知缺口與待辦: ①真實 GitHub 網址之下載未實測(測試不得連外網);②至舊版淘汰後移除 `src/docx2html.exe`(另案);③`dist/` 隨發布重新產製(`toolg/gDistRollup.mjs` 已增列 `url`、`crypto`、`stream`、`stream/promises` 為 external/globals;以該設定建置到暫存夾並模擬安裝實測: `import.meta.url` 於 UMD 可用、`ensureBins` 靜態屬性可用、經 UMD 實際轉換之輸出等於 `test/docoutTrue.html`;repo 內 `dist/` 仍為舊版,待發布時產製).
- 最近一次驗證(2026-10-28): `npm test` 21 passing(3 檔: `unit-binManifest`、`unit-ensureBins`、`WDocx2html`);變異 13 式皆殺;報告見主控任務 20261028054319 `agent-out/bin-docx2html-修正報告.md`.
- 最近一次驗證(2026-11-11,dx410): `npm test`(經測試鎖)51 passing/0 failing(4 檔: `unit-binManifest`、`unit-ensureBins`、`unit-judgeConvertOutput`〔18 案〕、`WDocx2html`〔`convert`、〈Word instance isolation〉6 案、〈fails internally〉6 案〕);新增 6 案真 Word 失敗案修前 5 紅(皆 `resolved [ok]`)修後全綠;變異 14 式皆殺(對照組全綠).`bin/manifest.json` 已由主控於提交 d223421 重產(commit `ada7381…`,與 `bin/docx2html.exe` 相符),下一條之「12 failing」已不適用.
- 現況(2026-12-15,wsemi 1.9.114;未發布): `src/ensureBins.mjs` 只把使用端之 `opt` 以 `callerOpt` 交給 wsemi `fsEnsureBins`,由 wsemi 一處檢測(非一般物件或不可讀即以 `E_ARG` 拒收,只取自有屬性、每鍵讀一次,不收 `pkgRoot`、`floatingManifestUrl`),本套件不自行解構.測試 `test/unit-ensureBinsOpt.test.mjs`(4 案).
- 最近一次驗證(2026-11-11,dh408 第一段): 模擬夾(新 exe＋清單改為其 sha256/大小)`npm test` 同指令 27 passing/0 failing(含〈Word instance isolation〉6 案);repo 內 `npm test`(清單未重產)10 passing/12 failing,12 條皆為清單與 `bin/` 不符;變異 M2(收尾一律 Quit)被④殺、M3(可寫開啟)被②b 殺、M4(一律唯讀)存活(等價).
