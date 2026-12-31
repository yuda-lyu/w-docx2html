# w-docx2html 規則帳本:轉檔成敗、寫出、既有輸出之保全與排隊

本檔為 `rulebook.md` 之分冊(2026-12-31 依類型拆出,條號不變).

## R-CONVERT-RESULT-01 `WDocx2html()` 依 `docx2html.exe` 之離開碼與輸出判定成敗,判成功後另驗輸出檔

- 依據: 主控排程第 410 項(2026-11-11,dx410)與第 174 項之推展(2026-12-31,dh2037);範本為 w-docx-split 之 R-SPLIT-RESULT-01 與 w-docx2pdf 之 R-CONVERT-RESULT-01~06;輸入參數規格〈輸入參數之檢測機制〉§5.1(Promise 者 reject、不同步 throw)、§6 V20(不回顯輸入值).
- 事實: `docx2html.exe` 成功印 `success` 且離開碼 0;失敗印單行 `error: <原因>` 且離開碼 1(`srcPython/docx2html.py` 之 `getErrorState`、`run`,經 `WordGuard.exit`;原因為例外之文字,換行與 tab 折為空白,不加例外類別名);stdout 與 stderr 皆為 utf-8,不印輸入參數.1.0.99 以前之執行檔不論成敗離開碼皆為 0 且以系統字碼頁輸出,JS 端仍能判讀(規則 1、3).`fpOut` 無副檔名時 Word 另存為 `<fpOut>.htm` 而仍報成功(實測),該情形於入口即拒(R-INPUT-03).
- 單一擁有者: `src/judgeConvertOutput.mjs`(純函數;`judgeProcessError(err, timeout)`: 轉換 `execProcess` 之 reject 字串;預設匯出 `judgeConvertOutput(out)`: 判離開碼 0 之輸出,回 `{ ok, msg }`;`judgeConvertFile(fp, stampBefore, fsx)`: 驗輸出檔,回 `{ ok, msg }`;`getFileStamp(fp, fsx)`: 狀態戳;失敗碼與訊息格式僅在此檔);呼叫處為 `src/WDocx2html.mjs` 之 `execConvert`.
- 規則:
  1. **離開碼 0 仍依輸出判定,fail-closed**: 任一行(trim 後)以 `error:` 開頭 → 失敗(即使同時有 `success` 行),取首個;無 `error:` 行時須有整行為 `success` 之行才成功;空輸出、未知輸出、非字串一律失敗.stderr 之 `Word instance …`(R-WORD-02、10)與 `save retry …`(R-WORD-15)和 stdout 合併後不影響判定.
  2. **失敗通道**(規格 §5.1): reject 字串 `[E_CONVERT_FAILED] 原因`.離開碼非 0 者 `execProcess` 以 `code[<離開碼>]:\n<輸出>` reject,`judgeProcessError` 取第一個 `error:` 行之原因;`error:` 後無文字者為固定說明 `docx2html.exe reported an error`;無 `error:` 行者(未正常結束)為 `docx2html.exe ended abnormally (exit code <離開碼>)`.離開碼 0 而無 `success` 者為 `docx2html.exe returned no success result`.**皆不回顯其餘輸出**(可能為 traceback,含暫存解壓路徑與輸入內容;規格 V20).Word 之診斷可能自行含檔名,不改寫.`spawn[…]`(未能啟動)屬執行環境之問題,原樣 reject.不同步 throw.
  3. **解碼**: `execProcess(prog, b64Input, { codeCmd: 'auto', timeout })`.`'auto'` 先以 utf-8 嚴格解碼,不成才用系統字碼頁,故執行檔改以 utf-8 輸出後不需改為 `'ansi'`.
  4. **逾時**: 訊息以 `[E_CONVERT_FAILED] TimeoutError: conversion exceeded <opt.timeout 之毫秒> ms` 起首.由 `docx2html.exe` 自行到時者(R-WORD-08),其對 Word 之處置(`Word instance …` 各行)附於括號內;逾後備時限而由 `execProcess` 結束者(`timeout[…]`),括號內為 `docx2html.exe did not end by itself and is terminated, its Word instance may be left`.訊息之毫秒一律為 `opt.timeout` 之值,不是後備時限.
  5. **判成功後另驗輸出檔**: `judgeConvertFile(fpOut, stampBefore)` 須為存在、為檔案、大小 > 0 且狀態戳與轉檔前不同,否則同碼 reject 固定說明 `[E_CONVERT_FAILED] output file was not generated or is empty`(不回顯路徑).檔案狀態**只讀一次**(`statSync` bigint),種類、大小與狀態戳皆依同一次之結果;讀不到即失敗.
  6. **狀態戳**: `getFileStamp` 回 `<dev>:<ino>:<size>:<mtimeNs>`(跟隨連結,bigint);不存在(`ENOENT`、`ENOTDIR`)為 `''`;**其他原因讀不到為 `null`,不得當成不存在**——`fpOut` 讀不到狀態者不轉檔(R-CONVERT-WRITE-02),否則未被寫出而其後又讀得到之舊檔會被當成本次之輸出.已知限制: 轉檔期間由其他程式改寫 `fpOut` 者無從分辨(README〈輸出位置與同時呼叫〉);轉檔前後狀態戳完全相同之重寫無從分辨(NTFS 之修改時間精度為 100 ns,實務上不發生;FAT、exFAT 為 2 秒,已列 README〈輸入參數〉).
  7. **`sep` 取行**: 以 wsemi `sep(out, '\n')` 取各行(去頭尾空白含 CR、略去空行、非字串回 `[]`).
  8. **reject 型態**: 一律為字串.取不到執行檔者為 `[code] message`(`ensureBins()` 之 Error 轉成,同 w-docx-split、w-html2docx、w-docx2pdf);離線缺檔為 `[E_OFFLINE_MISSING] offline: <檔名> is not in the cache or the mirror; …call ensureBins() … read the err.missing[]…` 之固定說明,**不帶路徑與 sha256**(規格 O3、V20).
- 站點全集與判準: 執行轉檔器 1 處(`src/WDocx2html.mjs` 之 `execConvert`,給 `timeout`,其 reject 經 `judgeProcessError`,其輸出經 `judgeConvertOutput` 與 `judgeConvertFile`);`E_CONVERT_FAILED` 在程式碼中只在 `src/judgeConvertOutput.mjs`(`src/WDocx2html.mjs` 之 JSDoc 除外);讀檔案狀態 2 處(`getFileStamp`、`judgeConvertFile`,各讀一次).新增任何執行轉檔器之站點,須同步補時限、判定與既有輸出之保全.
- 測試: `test/unit-judgeConvertOutput.test.mjs`、`test/unit-WDocx2htmlRun.test.mjs`〈result of docx2html.exe〉〈opt.timeout and the time limit〉、`test/unit-docx2html.test.mjs`(輸出與離開碼)、`test/unit-ensureBins.test.mjs`(取不到執行檔之字串)、`test/WDocx2html.test.mjs`〈when docx2html.exe fails internally〉(真 Word: 非 docx、損毀 docx 各含與不含舊檔).
- 變更紀錄: 2026-11-11 新增(dx410);2026-12-29 只讀一次、未正常結束者歸同一失敗碼(dx1784);2026-12-31 失敗離開碼為 1、utf-8 輸出、逾時、狀態戳讀不到為 `null`(dh2037).

盤點指令:

```
git grep -n --untracked -e "execProcess(" -- src toolg g.mjs
git grep -n --untracked -e "\.statSync(" -- src
git grep -n --untracked -e "E_CONVERT_FAILED" -- src
```

## R-CONVERT-RESULT-02 套件不自行輸出至主控台

- 規則: `src/` 內沒有 `console` 之呼叫(JSDoc 範例與註解除外);失敗原因只在 reject 之字串.why: 套件之使用端可能以 stdout 交換資料,且轉檔器之輸出可能含使用者之檔名.
- 測試: `test/unit-WDocx2htmlRun.test.mjs`〈prints nothing by itself〉(成功、自報失敗、未正常結束三種).
- 變更紀錄: 2026-12-31 新增(dh2037;原於 `execProcess` 失敗時以 `console.log` 印出原始輸出).

盤點指令(命中者須皆為註解列):

```
git grep -n --untracked -e "console\." -- src
```

## R-CONVERT-WRITE-01 `fpOut` 所在資料夾之建立

- 依據: 同 R-INPUT;2026-12-29 主控裁定(dx1784): reject 統一為字串、於取得執行檔之後才建.
- 規則:
  1. 於 `ensureBins` 成功之後、起轉檔器之前建立;取不到執行檔者不留下空資料夾.轉檔失敗時不刪除(可能為使用者所有).
  2. `fpOut` 所在資料夾(`getPathParent(fpOut)`)已是資料夾者(wsemi `fsIsFolder(fd, { followLink: true })`,**跟隨連結**;`fsCreateFolder` 對 junction 資料夾回 error,而 junction 指向資料夾者本可使用)不建;否則 `chkFsResult(fsCreateFolder(fd), …)`,失敗以字串 `failed to create the output folder (code <系統錯誤碼>)` reject,不帶路徑;無系統錯誤碼者為 `UNKNOWN`.
- 測試: `test/unit-WDocx2htmlInput.test.mjs`〈output folder creation〉(上層為檔案;無系統錯誤碼;取不到執行檔者不建;轉檔失敗者保留)、〈accepts usable file paths〉(上層為 junction).
- 變更紀錄: 2026-12-06 新增(wh916);2026-12-29 改為字串與建立時機(dx1784).

盤點指令(應只有 1 站,在 `ensureBins(` 之後、`backupOutput(` 之前):

```
git grep -n --untracked -e "fsCreateFolder(" -- src
```

## R-CONVERT-WRITE-02 既有輸出之保全:轉檔失敗者還原,不留半成品

- 依據: 主控任務 dh2037(2026-12-31)A1、A2: 失敗、逾時者原有輸出不變,且不得刪除不是 Word 輸出之檔.
- 單一擁有者: `src/backupOutput.mjs`(`backupOutput(fpOut)` 於起轉檔器前呼叫,回 `{ msg, stamp, clear, restore }`).
- 規則:
  1. **Word 直接寫至 `fpOut`,不得改為另存至別的資料夾再移入**.why: Word 依存檔位置改寫文件內之相對超連結,另存至多一層之暫存夾時 `../in/x.pdf` 成為 `../../../in/x.pdf`(實測),移入後連結失效而輸出內容改變;圖片之引用雖為相對路徑(`<主檔名>.files/image001.jpg`),不足以證明可搬移.故以[轉檔前備份、失敗還原]達成舊檔不變.
  2. **備份之對象**: `fpOut`,與其附屬資料夾內之 `image<數字>.<副檔名>`(Word 於已篩選之 html 只寫出此種檔,實測);另有轉檔前即存在之 Word 另存用檔(規則 4)者,一併備份.附屬資料夾名稱為 `<主檔名><尾碼>`,尾碼依 Word 之語言而定:繁體中文之 `.files` 為實測,其餘列於 `folderSuffixes`,依 Word 物件模型之說明文件(未實測).`fpOut` 以大小寫不同之寫法或 8.3 短名給入者,另取磁碟上所記之檔名.暫存夾為 `fpOut` 同夾之 `~<6 碼亂數>`,已有同名者視為失敗(只使用與清除本次所建者);沒有既有輸出者不建.
  3. **無法備份者不轉檔**: 讀不到狀態(`getFileStamp` 為 `null`)、讀不到資料夾、建不了暫存夾(含同名者已存在: 只使用與清除本次所建者)、複製失敗(含舊圖為符號連結,wsemi 不經連結複製),皆以字串 `failed to back up the previous output files (code <系統錯誤碼>)` reject.
  4. **還原**(任何轉檔失敗,含逾時): 狀態戳已變之舊檔以備份放回(改名取代,內容、修改時間與檔名同轉檔前);本次才出現者刪除(`fpOut`、附屬資料夾內之 `image<數字>.*` 與 Word 之暫存檔、已空之附屬資料夾,以及 `fpOut` 同夾之另存用檔).Word 另存 html 時先寫至副檔名末字改為底線者(`o.html` 之 `o.htm_`、`image001.jpg` 之 `image001.jp_`),就位之瞬間另有 `o.rcv`,完成後皆消失;另存中被結束者會留下(實測),`fpOut` 同夾者只認這兩個由 `fpOut` 推得之檔名(`getWorkFiles`),不以樣式掃描該夾.
  5. **其餘既有之檔一律不讀不動**: 附屬資料夾內之其他檔與子資料夾(使用者自放者)、他人使用中之 Word 暫存檔.成功時同改前:Word 只覆寫同名之檔,上次輸出較多之圖、使用者自放之檔皆留著,不代為清理.
  6. 被占用者有上限重試(8 次,共 1.8 秒;備份、還原、刪檔、刪暫存夾皆同);仍還原或刪除不成者不改變失敗之原因,於訊息末附 `; <n> previous output file(s) can not be restored and are kept in the folder <暫存夾名> beside fpOut`(備份保留)或 `; <n> file(s) written by this conversion can not be removed`.
- 已知限制: 本套件之行程於轉檔期間被強制結束者無從還原,`fpOut` 同夾會留下 `~<6 碼亂數>` 資料夾;轉檔期間 `fpOut` 之內容可能為寫到一半者(改前即如此).
- 測試: `test/unit-WDocx2htmlRun.test.mjs`〈previous output (R-CONVERT-WRITE-02)〉(替身轉檔器);`test/WDocx2html.test.mjs`⑥⑦⑧(真 Word 逾時後還原,含圖)、⑫(附屬資料夾之名稱).
- 變更紀錄: 2026-12-31 新增(dh2037).

盤點指令(應為定義 1 處與 `convert` 內之呼叫 1 處,呼叫在 `execConvert(` 之前):

```
git grep -n --untracked -e "backupOutput(" -- src
```

## R-CONVERT-QUEUE-01 同一行程內輸出位置相同之呼叫依序執行

- 依據: 2026-12-29 主控裁定(dx1784): 同一輸出同時轉檔者互相覆寫,且狀態戳無從分辨出自哪一次呼叫;Word 之附屬資料夾依主檔名命名,同一資料夾之 `report.html` 與 `report.htm` 共用而互相覆寫圖片(真 Word 實測).
- 規則:
  1. `src/WDocx2html.mjs` 以 wsemi `pmKeyMutex` 排隊(模組層一個 `runByOut`),鍵為 `getOutKey(fpOut)`: `toNamespacedPath` 後去最後一段副檔名並轉小寫.不自寫佇列.
  2. 入口檢測不排隊(無效輸入立即 reject);取得執行檔、建資料夾、保全既有輸出、轉檔、驗輸出與還原**全部**在輪到之後才做:既有輸出須於前一個呼叫寫完後才保全.
  3. 各呼叫各自回報自己之成敗,前一個失敗不影響後一個;鍵不同者照常並行.
  4. 刻意不處理: 跨行程、經連結到達同一資料夾、轉檔期間由其他程式改寫 `fpOut`(README〈輸出位置與同時呼叫〉已載).
- 測試: `test/unit-WDocx2htmlInput.test.mjs`〈calls that write the same output〉(替身寫出期間持有佔用標記,重疊者必有一方失敗;同路徑、大小寫、`\\?\` 寫法、`.html` 與 `.htm`;成敗各自回報;不同輸出者並行);`test/unit-WDocx2htmlRun.test.mjs`〈two calls with the same output do not overlap〉(後者備份到前者寫出之內容).
- 變更紀錄: 2026-12-29 新增(dx1784);2026-12-31 既有輸出之保全納入排隊(dh2037).

盤點指令(應為定義 1 處與 `runByOut(…)` 內之呼叫 1 處):

```
git grep -n --untracked -e "convert(ci" -- src
```
