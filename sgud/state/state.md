# 狀態

本檔記 w-docx2html 各功能之**現況**(做到哪裡、對應之規則帳本條目與測試檔、已知缺口與待辦、最近一次驗證);只記現況、不寫過程(過程見 `sgud/exp/experience.md`).

## 最近一輪(2027-01-01;晚於 1.0.100)

- 開檔拋錯而文件其實已開啟者(實測字級 1638 點之輸入)由收尾關閉,不再留下 Word;他人先前已於同一實例開同名文件者不開檔(R-WORD-10、16).共通檔 `srcPython/wordGuard.py` 隨之改版(sha256 `61fdfbec0c27ab4994bffc9a72407f913a67bd98070c84a550a0d40fa0c56215`),四個以 COM 驅動 Word 之轉檔器皆已換成同一檔(回饋 #33).`bin/docx2html.exe` 已重建.
- 轉檔器改用共通檔 `wordGuard.py`(時限、到時回收 Word、結束方式),失敗離開碼 1、輸出 utf-8;另存衝突有界重試;`opt.timeout`;轉檔失敗還原既有之輸出;同檔判定改用 wsemi `fsIsSameFile`;套件不自行輸出至主控台.
- 轉檔之成敗已定而 Word 關不掉者(停在對話框、沒有回應)由轉檔器結束它,原來之成敗與原因不變(R-WORD-02〈收尾〉);`opt.execFontGrow` 過大即屬此種,限制已載於 README 與 JSDoc,不加上限檢查.
- 最近一次全套驗證: 2027-01-01 `npm test` 為 212 passing、1 pending、0 failing(略過者為檔案符號連結之案,本機無建立權限).
- 測試之已知缺口: 全套執行時桌面會短暫出現 Word 之訊息框兩次:⑦(時限於開檔期間到)約 3.6 秒,⑬(字級放大過大)約 0.03 秒.前者因伺服器扣住附加範本而起,尚無不顯示之造法.
- `bin/manifest.json` 已指向含現行 `bin/docx2html.exe`(sha256 `8946dbad…`)之提交,自 GitHub 取得之內容與清單相符(換版次序:先提交並推出執行檔,再以 `toolg/genBinManifest.mjs` 重產清單,重跑全套後發布).
- JS 端後備時限結束轉檔器時,系統暫存夾內留下一個 `_MEI*`(README〈已知限制〉);`execProcess` 之 `useTmpFolder` 不採用(2027-01-01 裁定),因 Word 繼承轉檔器之 `TEMP`,其自身之暫存檔會落入該專用夾並隨之被刪.
- 含連結圖之 docx 於開檔時跳出可見對話框:維持現狀(主控 2026-12-31;README〈已知限制〉,回饋 #24),另評估於入口提前拒絕.

## docx 轉 html(`WDocx2html`)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 轉檔 | 僅 Windows;以 `docx2html.exe`(srcPython 以 win32com 驅動 Word,PyInstaller 打包)轉換,輸入 base64 JSON(`fpIn`、`fpOut`、`execFontGrow`、`timeLimit`) | R-WORD | `test/WDocx2html.test.mjs`(需本機有 Word) |
| 成敗之判定 | 離開碼 1 取 `error:` 之原因,離開碼 0 仍須有 `success` 行,另驗 `fpOut` 為本次所寫;轉檔失敗一律 `[E_CONVERT_FAILED] …`,無法啟動為 `spawn[…]`,reject 一律為字串,全部字樣見 README〈失敗訊息〉(由測試逐一比對).1.0.99 以前之執行檔(離開碼恆 0、系統字碼頁)仍可判讀 | R-CONVERT-RESULT-01、02 | `test/unit-judgeConvertOutput.test.mjs`、`test/unit-WDocx2htmlRun.test.mjs`、`test/unit-docx2html.test.mjs` |
| 時限 | `opt.timeout` 預設 1800000,0 為不限時;由轉檔器到時結束自己所起之 Word,後備時限加 60 秒 | R-INPUT-07,R-WORD-08~11 | `test/unit-WDocx2htmlRun.test.mjs`、`test/unit-wordGuard.test.mjs`、`test/WDocx2html.test.mjs`⑥~⑨ |
| 既有之輸出 | 轉檔失敗(含逾時)還原 `fpOut` 與附屬資料夾內之圖,並清除 Word 另存用檔(`o.htm_`、`o.rcv`、`image001.jp_`);使用者自放之檔不動;成功時同改前只覆寫同名者 | R-CONVERT-WRITE-02 | `test/unit-WDocx2htmlRun.test.mjs`、`test/WDocx2html.test.mjs`⑥⑦⑧⑫ |
| 同時呼叫 | 同一行程內輸出位置相同(去副檔名、不分大小寫)者依序執行;跨行程不處理(README 已載) | R-CONVERT-QUEUE-01 | `test/unit-WDocx2htmlInput.test.mjs`、`test/unit-WDocx2htmlRun.test.mjs` |

- 已知限制: 含連結圖之 docx 會停在可見之對話框至到時;`fpIn` 至多 259 字元,`fpOut` 宜在 240 字元以內;附屬資料夾尾碼除繁體中文之 `.files` 外依 Word 之說明文件列出,未實測;本套件之行程於轉檔期間被強制結束者無從還原既有輸出,`fpOut` 同夾留下 `~<6 碼亂數>` 資料夾.

## 入口檢測(R-INPUT-01~07)與輸出資料夾(R-CONVERT-WRITE-01)

- 現況: `src/chkInput.mjs`(`chkInput(fpIn, fpOut, opt)`)於平台判斷後第一件事執行,全部先於副作用;訊息固定不回顯值;`fpOut` 之形式以 wsemi `chkPath`(`file`、`winName`)判定每一段,無副檔名者即拒;不得為 `fpIn` 或其別名(字串層＋檔案身分層 `fsIsSameFile`);既存者須為一般檔案;`opt.execFontGrow`、`opt.timeout` 以 `getOptReader` 讀,無效值取預設;交轉檔器之引數逾 30,000 字元即拒.`fpOut` 所在資料夾於取得執行檔之後才建,失敗為字串 `failed to create the output folder (code …)`.
- 測試: `test/unit-WDocx2htmlInput.test.mjs`(不需 Word,替身 exe `test/tools/fakeDocx2html.mjs`;1 案〔檔案符號連結〕於無建立權限時 pending)、`test/WDocx2html.test.mjs`(真 Word:`execFontGrow: '1'`、無副檔名即拒、別名入口即拒).
- 真 Word 實測(2026-12-06): `fpOut` 為 `fpIn` 之 14 種別名 Word 皆自行拒絕、`fpIn` 不變(見 R-INPUT-02);入口檢測屬提前失敗與不依賴 exe 版本,非修補毀檔.
- 已知限制與待辦: ①檔案身分層於不提供 `ino` 之檔案系統不判、磁碟區層級之複本可能誤判;②檔案符號連結別名本機無建立權限,未實測(測試案於有權限之機器會跑);③`\\?\` 起首之 `fpOut` 入口放行而 Word 無法另存(README 已載);④wsemi `fsIsFile`／`fsExists` 於 `lstat` 非「不存在」之錯誤而 `stat` 成功之罕見組合會重拋帶路徑之原生錯誤,`chkInput` 不攔(回饋 #10);⑤狀態戳完全相同之覆寫無從分辨,時間戳精度粗之檔案系統(FAT/exFAT)可能誤拒(README〈輸入參數〉已列).

## Word 實例(R-WORD-01~05、07~16)

| 項目 | 現況 | 規則 | 測試 |
| --- | --- | --- | --- |
| 取得 Word | `docxToHtml` 以 `wc.DispatchEx('Word.Application')` 另起實例 | R-WORD-01 | 〈Word instance isolation〉①②④ |
| 收尾 | `closeOwnWord` 只關本行程之文件(含開檔拋錯而其實已開啟者);`countOtherDocs` 盤點他人文件(含受保護檢視),有他人文件時不 Quit 亦不結束;文件關不掉、Quit 拋錯、讀不到文件或實例失聯者由 `WordGuard.recover` 確認其結束,逾 30 秒未收尾完者由監看回收;正常者不另等 Word 之行程消失 | R-WORD-02,03,16 | ③④⑬⑭;`test/unit-wordGuard.test.mjs`、`test/unit-docx2html.test.mjs` |
| 開檔 | 輸入檔唯讀開啟;`fpOut` 即輸入檔時可寫開啟(本機不可觀察,見規則帳本);不列入最近使用清單;沒有開成而未說明原因者給明確訊息;拋錯而其實已開啟者由收尾關閉 | R-WORD-04,12,16 | ②③(c)⑤⑪⑭ |
| 時限、回收、結束 | 共通檔 `srcPython/wordGuard.py`(四個以 COM 驅動 Word 之轉檔器共用,位元相同) | R-WORD-08~14 | ⑥~⑨;`test/unit-wordGuard.test.mjs` |
| 另存衝突 | 兩個錯誤碼至多重試 5 次,間隔 300 毫秒乘以 [1,2);真 Word 同刻另存 200 次未見衝突(0/200) | R-WORD-15 | ⑩;`test/unit-docx2html.test.mjs` |

- 已知限制: 他行程(舊寫法)先 Quit 本行程之實例,或取用本行程已開之同一文件物件時,本行程仍會失敗或關掉該文件,須對方改用 `DispatchEx`;盤點與 Quit 之間他人仍可連入;未逾時而保留實例時之 stderr 提示 JS 端不轉出;`DispatchEx` 本身於取得控制代碼前失敗時無從收尾;轉檔器自己被外部強制結束時,其所起之 Word 留在背景;轉檔失敗當下 Word 之對話框會短暫出現(隨即與 Word 一併結束).
- 未實測: 使用者開著可見之互動 Word 時(不得開可見視窗,依機轉推論不受影響);轉檔中使用者自檔案總管開 docx 是否經 DDE 進入本行程之隱藏實例;`countOtherDocs` 之「讀不到文件」與收尾停住者以替身驗(後者另以暫停 Word 行程量得確會停住),未以真 Word 走完整流程;停用巨集只驗屬性值,未以含巨集之範本實測.

## 外部執行檔 `docx2html.exe`(R-BIN-DOCX2HTML-01)

- 現況: 釘選模式: `bin/docx2html.exe`(sha256 `8946dbada1844097f20ab60524207a11bb4868d465d737fd8f8739b52f35fdd7`,9745523 位元組)＋`bin/manifest.json`(由 `toolg/genBinManifest.mjs` 產生)＋`src/ensureBins.mjs`(只把使用端之 `opt` 以 `callerOpt` 交給 wsemi `fsEnsureBins`,由其檢測).`WDocx2html()` 經 `ensureBins({ names: 'docx2html.exe' })` 取得路徑;`WDocx2html.ensureBins` 與 `src/ensureBins.mjs` 供部署前預先取得;`autoDownloadFiles()` 保留為相容層.重建以 `srcPython/build.bat`.
- 舊版相容: `src/docx2html.exe` 固定為 1.0.99 之執行檔(sha256 `2a34ef38…`),供舊版自主幹下載,不隨 `bin/` 更新,不入 npm 包;至舊版淘汰後移除(另案).
- 離線缺檔(`E_OFFLINE_MISSING`)之訊息不含 sha256 與路徑,`WDocx2html()` 之字串只含檔名與「呼叫 `ensureBins()` 讀 `err.missing[]`」之固定說明.
- 測試: `test/unit-binManifest.test.mjs`、`test/unit-ensureBins.test.mjs`(本機 HTTP `127.0.0.1:8951`、不連外網;子行程工具 `test/tools/ensureBinsChild.mjs`)、`test/unit-ensureBinsOpt.test.mjs`.
- 已知缺口: 真實 GitHub 網址之下載未實測(測試不得連外網);`dist/` 隨發布重新產製.
