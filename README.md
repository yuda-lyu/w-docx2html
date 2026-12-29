# w-docx2html
A tool for docx2html.

![language](https://img.shields.io/badge/language-JavaScript-orange.svg) 
[![npm version](http://img.shields.io/npm/v/w-docx2html.svg?style=flat)](https://npmjs.org/package/w-docx2html) 
[![license](https://img.shields.io/npm/l/w-docx2html.svg?style=flat)](https://npmjs.org/package/w-docx2html) 
[![npm download](https://img.shields.io/npm/dt/w-docx2html.svg)](https://npmjs.org/package/w-docx2html) 
[![npm download](https://img.shields.io/npm/dm/w-docx2html.svg)](https://npmjs.org/package/w-docx2html) 
[![jsdelivr download](https://img.shields.io/jsdelivr/npm/hm/w-docx2html.svg)](https://www.jsdelivr.com/package/npm/w-docx2html)

## 定位
以Word把docx文件轉為html檔之Windows工具

## 何時用 / 不適用
- 適用:要把 docx 轉為 html 檔(Word 之「篩選過的網頁」格式)
- 適用:轉出時一併放大全文字級(`opt.execFontGrow`)
- 不適用:非 Windows,或未安裝 Microsoft Word 之機器
- 不適用:需單一自足 html 檔者(文件內之圖片由 Word 另存於附屬資料夾)
- 不適用:轉 pdf 請用 w-docx2pdf;Markdown 轉 html 請用 w-md2html;html 轉 docx 請用 w-html2docx

## API 一覽
<!-- wpt:api:start files=WDocx2html.mjs,ensureBins.mjs -->

| 名稱 | 參數 | 說明 |
| --- | --- | --- |
| WDocx2html | fpIn, fpOut, [opt], [opt.execFontGrow] | 以Microsoft Word將Docx檔轉為Html檔 |
| ensureBins | [opt] | 取得本套件之外部執行檔docx2html.exe: 首次使用時下載(或自鏡像取得)並以bin/manifest.json之SHA-256與大小校驗, 之後自快取取得(亦校驗) |

<!-- wpt:api:end -->

## Core
> `w-docx2html` is based on the `win32com` in `python`, and only run in `Windows`.

## Installation

### Using npm(ES6 module):
```alias
npm i w-docx2html
```

#### Example:
> **Link:** [[dev source code](https://github.com/yuda-lyu/w-docx2html/blob/master/g.mjs)]
```alias
import w from 'wsemi'
import WDocx2html from './src/WDocx2html.mjs'
//import WDocx2html from 'w-docx2html/src/WDocx2html.mjs'
//import WDocx2html from 'w-docx2html'

async function test() {

    let fpIn = `./test/docin.docx`
    let fpOut = `./test/docout.html`
    let opt = {
        execFontGrow: 1,
    }

    let r = await WDocx2html(fpIn, fpOut, opt)
    console.log(r)
    // => ok

    w.fsDeleteFile(fpOut)

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## 用法
前置條件:Windows 且已安裝 Microsoft Word;`docx2html.exe` 於首次轉檔時自動下載,離線部署見〈外部執行檔〉.`fpOut` 請給 `.html` 或 `.htm` 副檔名(無副檔名者於入口即拒).

```js
import WDocx2html from 'w-docx2html'

async function test() {

    let r = await WDocx2html('./in.docx', './out.html', { execFontGrow: 1 })
    console.log(r)
    // => ok

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## 輸入參數

`WDocx2html(fpIn, fpOut, opt)`：參數於入口一次檢測完畢，全部先於任何副作用（取得執行檔、建資料夾、啟動 Word）；失敗以固定說明字串 reject，**不回顯傳入之值**，全部字樣見〈失敗訊息〉。

| 參數 | 說明 |
|---|---|
| `fpIn` | 輸入之 docx 檔位置，須為既存之檔案（連結不算）；路徑不得含孤立之 Unicode 代理碼元（檢測時所看之檔與轉檔器所開之檔會不同）。 |
| `fpOut` | 輸出之 html 檔位置，須為可寫入之檔案路徑：非空白、不含 NUL、不以分隔字元結尾、最末段為合法之 Windows 檔名（拒 `.`、`..`、含冒號等字元如 `x.html::$DATA`）、每一段（含上層資料夾）皆非 Windows 保留裝置名且不以點或空白結尾、非具名管道與 `\\.\` 等裝置命名空間寫法、不含孤立之 Unicode 代理碼元；**須有副檔名，請給 `.html` 或 `.htm`**：無副檔名者（含 `.html` 這類以點起首而別無副檔名者）Word 會另存為 `<fpOut>.htm`，故於入口即拒；已存在者須為一般檔案（資料夾、符號連結、junction 不可；硬連結視為一般檔案，但與 `fpIn` 為同一檔者見下）；上層資料夾不存在時自動建立。路徑於呼叫當下依工作目錄固定為絕對路徑。`\\?\` 起首之寫法入口不拒，但 Word 無法另存至此寫法（實測得 `[E_CONVERT_FAILED] …`），請給一般寫法。 |
| `opt.execFontGrow` | 全文件放大字型次數，0 至 180 之整數或值為整數之數字字串（如 `'2'`），預設 0；非整數或超出範圍者視為未給（不放大）。交給轉換程式者一律為轉換後之數值。上限 180 之依據：Word 之 `Font.Grow()` 自最小字級 1 pt 起 179 次即達字級上限 1638 pt，其後再呼叫無效果。`opt` 須為一般物件，否則其中之鍵視為未給。 |

兩個路徑合計之長度另有上限：交給轉檔器之引數（路徑與選項之 JSON 轉 base64）逾 30,000 字元者於入口即拒，換算約為兩個路徑合計 22,000 個英數字元（反斜線以 2 計）或 7,400 個中文字。

`fpOut` **不得為 `fpIn` 或其別名**，否則入口即以 `invalid fpOut: must not be fpIn or a path under it` reject（不啟動 Word）。判定分兩層：

- 路徑字串層：同一路徑之各種寫法（大小寫、`/` 與 `\`、`.` 與 `..`、相對路徑、`\\?\` 寫法）與 `fpIn` 之下之路徑；`fpOut` 不存在時只有這一層可判。
- 檔案身分層：`fpOut` 已存在時，以跟隨連結之 `dev:ino` 比對是否與 `fpIn` 為同一檔，擋下字串層看不出之別名（UNC 管理分享 `\\localhost\C$\…`、8.3 短名、經 junction 之資料夾、硬連結、符號連結）。限制：檔案系統不提供 `ino` 者此層不判；磁碟區層級之複本（陰影複本、整顆複製之磁碟）可能識別碼相同而被誤判為同一檔。

實測（Word 16.0，現行 `docx2html.exe` 先以唯讀開啟 `fpIn` 再對同一文件 `SaveAs2`）：上列別名 Word 皆自行拒絕、`fpIn` 不變；入口檢測使失敗提前且不依賴 Word 之判定與執行檔之版本。

轉檔器報成功而 `fpOut` 非本次所寫者（既有之同名舊檔未被寫過），以轉檔前後之狀態戳（`dev`、`ino`、大小、修改時間）相同判出，reject `[E_CONVERT_FAILED] output file was not generated or is empty`；本套件不刪除也不改寫舊檔。限制：轉檔前後狀態戳完全相同（同 `ino`、同大小、同修改時間）之覆寫無從分辨而會被誤判為「非本次所寫」；NTFS 之修改時間為 100 奈秒精度，實務上不發生，但時間戳精度粗之檔案系統（如 FAT／exFAT 之 2 秒）上，於同一時間刻度內以同大小之輸出覆寫既有檔可能被誤拒（此時輸出實已寫出）。

### 輸出位置與同時呼叫

- **不同之文件請給不同之主檔名**：文件內之圖片等由 Word 寫入與 `fpOut` 同夾、依主檔名命名之附屬資料夾（尾碼依 Word 之語言而異，如 `report.files`、`report_files`）。同一資料夾之 `report.html` 與 `report.htm` 共用同一個附屬資料夾，後轉者會覆寫先轉者之圖片。
- **同一行程內**：輸出位置相同之呼叫依呼叫順序逐一執行，其餘照常並行。相同與否比對去副檔名之絕對路徑，不分大小寫，故 `report.html` 與 `report.htm` 亦依序執行。各次呼叫各自回報自己之成敗，前一個失敗不影響後一個；後一個開始後即覆寫前一個之輸出，要保留者請給不同之主檔名。經 junction 等連結到達同一資料夾者視為不同位置。
- **跨行程不處理**：多個行程輸出至同一位置，或轉檔期間由其他程式改寫 `fpOut` 時，回傳 `'ok'` 不保證內容出自本次轉檔，由使用端避免。
- 上層資料夾於取得執行檔之後才建立；轉檔失敗時不刪除已建立之資料夾。
- 同一行程內同時取得同一執行檔者只下載一次；`ensureBins()` 之 `opt.onProgress` 只通知最先之呼叫者，其餘呼叫者得到同一結果而不會收到進度。

### 失敗訊息

`WDocx2html()` 之 reject 一律為字串，只有下列各種；`<…>` 為會變之部分，`\n` 為換行。`ensureBins()` 之 reject 則為帶 `code` 之 Error，見〈外部執行檔〉。

| 情形 | 字串 |
|---|---|
| 非 Windows | `operating system is not windows` |
| `fpIn` 非字串或為空 | `invalid fpIn: must be a non-empty string` |
| `fpIn` 為純空白 | `invalid fpIn: must be a non-blank string` |
| `fpIn` 有一段為純空白 | `invalid fpIn: must not contain a blank path segment` |
| `fpIn` 含 NUL | `invalid fpIn: must not contain a NUL character` |
| `fpIn` 含孤立之代理碼元 | `invalid fpIn: must be a well-formed string without lone surrogates` |
| `fpIn` 不存在，或非一般檔案 | `invalid fpIn: must be an existing file` |
| `fpOut` 非字串或為空 | `invalid fpOut: must be a non-empty string` |
| `fpOut` 為純空白 | `invalid fpOut: must be a non-blank string` |
| `fpOut` 有一段為純空白 | `invalid fpOut: must not contain a blank path segment` |
| `fpOut` 含 NUL | `invalid fpOut: must not contain a NUL character` |
| `fpOut` 以分隔字元結尾、最末段非合法檔名、為具名管道或裝置命名空間寫法、含孤立之代理碼元 | `invalid fpOut: must be a file path` |
| `fpOut` 之上層資料夾為保留裝置名，或以點或空白結尾 | `invalid fpOut: must not contain a name that is reserved on Windows or ends with a dot or space` |
| `fpOut` 無副檔名 | `invalid fpOut: must have a file name extension` |
| `fpOut` 為 `fpIn`、其別名或其下之路徑 | `invalid fpOut: must not be fpIn or a path under it` |
| `fpOut` 已存在而非一般檔案 | `invalid fpOut: must be a file or not exist` |
| 兩個路徑合計過長 | `invalid fpIn, fpOut: must be shorter (command line limit)` |
| 取不到執行檔（錯誤碼同 `ensureBins()`，如 `E_OFFLINE_MISSING`） | `[<錯誤碼>] <訊息>` |
| 建立 `fpOut` 所在資料夾失敗（錯誤碼為系統錯誤碼，取不到時為 `UNKNOWN`） | `failed to create the output folder (code <錯誤碼>)` |
| 轉檔器無法啟動（錯誤碼為系統錯誤碼） | `spawn[<錯誤碼>]:\n<訊息>` |
| 轉檔器未正常結束（離開碼非 0） | `[E_CONVERT_FAILED] docx2html.exe ended abnormally (exit code <離開碼>)` |
| 轉檔器回報失敗（輸入非 docx、docx 損毀、Word 無法開啟或另存） | `[E_CONVERT_FAILED] <原因>` |
| 轉檔器報成功而 `fpOut` 不存在、讀不到、為空檔或非本次所寫 | `[E_CONVERT_FAILED] output file was not generated or is empty` |

- 轉檔失敗一律以 `[E_CONVERT_FAILED] ` 起首，以 `err.startsWith('[E_CONVERT_FAILED]')` 判斷；轉檔器無法啟動屬執行環境之問題，另為 `spawn[…]`。
- `<原因>` 為 Word 或轉檔器之診斷文字，依系統字碼頁解碼：繁體中文、簡體中文、日文、韓文、英文等系統可辨識，其他語系之系統可能顯示為亂碼，不影響成敗之判定與訊息之起首。不回顯輸入與輸出路徑，但 Word 之診斷可能自行含檔名。
- 診斷文字含系統字碼頁無法表示之字元（如表情符號）時，轉檔器無法印出而以離開碼 1 結束，得到「未正常結束」之訊息。
- 失敗時 `fpOut` 之內容不可採用；本套件不刪除 `fpOut` 既有之舊檔。

## Breaking changes

### 晚於 1.0.98

| 情形 | 1.0.98 以前 | 晚於 1.0.98 | 使用端怎麼改 |
|---|---|---|---|
| `fpOut` 無副檔名 | 啟動 Word，實寫為 `<fpOut>.htm`，之後 reject `[E_CONVERT_FAILED] output file was not generated or is empty` | 入口即 reject `invalid fpOut: must have a file name extension`，不啟動 Word、不寫出任何檔 | `fpOut` 給 `.html` 或 `.htm`；原本改讀 `<fpOut>.htm` 者直接以該名為 `fpOut` |
| 建立 `fpOut` 所在資料夾失敗 | reject Error 物件（系統錯誤碼在 `code`） | reject 字串 `failed to create the output folder (code <錯誤碼>)` | 不再需要分辨 Error 與字串；原本讀 `err.code` 者改由字串取得 |
| 轉檔器未正常結束 | reject `code[<離開碼>]:\n…`，其後為轉檔器之輸出 | reject `[E_CONVERT_FAILED] docx2html.exe ended abnormally (exit code <離開碼>)`，不含轉檔器之輸出 | 以 `[E_CONVERT_FAILED]` 起首判斷即可涵蓋全部轉檔失敗 |
| `fpOut` 之上層資料夾為保留裝置名，或以點或空白結尾；`fpOut` 為具名管道等位置 | 入口未檢測；資料夾名稱不可用者於建立資料夾時 reject Error 物件 | 入口即 reject（訊息見〈失敗訊息〉） | 改給一般之資料夾名稱 |
| 路徑含孤立之代理碼元 | 未檢測，照常啟動轉檔 | 入口即 reject | 修正該檔名 |
| 兩個路徑合計過長 | reject `spawn[ENAMETOOLONG]:…` | 入口即 reject `invalid fpIn, fpOut: must be shorter (command line limit)` | 縮短路徑 |
| 同一行程內同時輸出至同一位置（不計副檔名） | 同時執行，互相覆寫，可能回傳 `'ok'` 而內容為他次之輸出 | 依呼叫順序逐一執行 | 無須修改；要同時執行者請給不同之主檔名 |
| 取不到執行檔 | 已先建立 `fpOut` 所在資料夾 | 不建立資料夾 | 無須修改 |

有效輸入所得之 html 與回傳值 `'ok'` 不變。

### 入口檢測與輸出保護（1.0.82 起）

- **訊息字面**：參數檢測失敗之說明字串改為固定詞彙、不回顯傳入之值：`fpIn[…] does not exist` → `invalid fpIn: must be an existing file`（空值或非字串為 `invalid fpIn: must be a non-empty string`，純空白為 `must be a non-blank string`，含 NUL 為 `must not contain a NUL character`）；`fpOut[…] is not an effective string` → `invalid fpOut: must be a non-empty string`（`fpOut` 同上三種）。依字面比對訊息之呼叫端須改。
- **`fpOut` 改為入口檢測**：純空白為 `invalid fpOut: must be a non-blank string`，含 NUL 為 `must not contain a NUL character`；以分隔字元結尾、最末段非合法 Windows 檔名（`.`、`..`、尾端點或空白、保留裝置名、含冒號等字元）、裝置命名空間寫法（`\\.\`、`\\?\Volume{…}`）→ `invalid fpOut: must be a file path`；已存在之資料夾、符號連結或 junction → `invalid fpOut: must be a file or not exist`。原放行（純空白、NUL 等只驗 `isestr`），多半轉檔後才失敗或寫到非預期處。
- **`fpOut` 為 `fpIn` 或其別名** → 入口即拒（`invalid fpOut: must not be fpIn or a path under it`，不啟動 Word；原由 Word 自行拒絕而回 `[E_CONVERT_FAILED] …`，`fpIn` 不變）。
- **`opt.execFontGrow`**：`'2'` 等數字字串原不放大（原樣交 exe，exe 以 `isinstance(int)` 判斷），現放大 2 次；超出 0 至 180（含 `1e20`，原使 exe 之迴圈實際上不結束，`execProcess` 未設逾時）、非整數、`Infinity` 視為未給（不放大）；非一般物件之 `opt` 不讀其中之鍵。
- **建立 `fpOut` 所在資料夾失敗**：原被忽略（其後以 `[E_CONVERT_FAILED] …` 或其他訊息收場），改為 reject（至 1.0.98 為 Error 物件，其後為字串，見上節）。
- **`fpOut` 既有之同名舊檔未被本次寫過**：原回 `'ok'` 而呼叫端讀到舊檔，改為 reject `[E_CONVERT_FAILED] output file was not generated or is empty`；轉出至既有之 `.html` 檔（覆蓋）不受影響。

### 轉換失敗改為 reject（1.0.41 起）

- 舊版：`docx2html.exe` 內部失敗（如輸入非 docx、docx 損毀、Word 無法開啟或無法另存）時，只在 stdout 印 `error: …` 且離開碼為 0，`WDocx2html()` 仍 resolve `'ok'`，呼叫端無從得知失敗；`fpOut` 已有舊檔者還會讀到舊內容而不自知。
- 新版：`WDocx2html()` 依 exe 輸出判定成敗，須有 `success` 行且無 `error:` 行才 resolve `'ok'`；`error:` 行（即使同時有 `success`）、空輸出、未知輸出一律以字串 reject，格式為 `[E_CONVERT_FAILED] 原因`，原因為 exe 輸出之診斷（已依系統字碼頁解碼，不回顯輸入與輸出路徑；但 Word 之診斷可能自行含檔名）。
- exe 報成功後另驗輸出檔：`fpOut` 須存在且非空，否則以 `[E_CONVERT_FAILED] output file was not generated or is empty` reject。
- 取不到執行檔：舊版 reject `ensureBins()` 拋出之 Error 物件（帶 `code`）；新版改為字串 `[code] 訊息`（如 `[E_OFFLINE_MISSING] …`），與 w-docx-split、w-html2docx 同型。
- 其他 reject 型態不變：參數檢測失敗為說明字串；exe 無法啟動為 `spawn[…]:\n…`，離開碼非 0 至 1.0.98 為 `code[N]:\n…`（其後改為 `[E_CONVERT_FAILED] …`，見〈晚於 1.0.98〉）。轉換成功時之回傳值 `'ok'` 與輸出內容不變。
- 下游影響：原本以 `.then` 視為成功之呼叫端，遇上述失敗時改進 `.catch`；需區分失敗種類時以 `err.startsWith('[E_CONVERT_FAILED]')` 判斷。失敗時 `fpOut` 之內容不可採用（本套件不刪除 `fpOut` 既有之舊檔）。
- `docx2html.exe` 本身未重建（正常結束時離開碼仍恆為 0），此時之成敗只靠輸出判定。

## 外部執行檔

本套件執行時需要下列外部執行檔，不含於 npm 包：

| 檔名 | 用途 | 來源 |
|---|---|---|
| docx2html.exe | 以 Word 將 docx 轉為 html（僅 Windows） | 本套件 GitHub repo 之 `bin/`（釘選提交） |

- 首次使用到轉換功能時自動下載（或預先呼叫本套件匯出之 `ensureBins()`），以 `bin/manifest.json` 所載之 SHA-256 與大小校驗後存於 `<套件根>/bin-cache/`；之後自快取取得（亦校驗）。安裝時不下載。
- 環境變數：
  - `W_BIN_CACHE=<資料夾>`：快取改放 `<資料夾>/w-docx2html/`（套件所在之 `node_modules` 唯讀時使用，多套件可共用同一資料夾）。
  - `W_BIN_MIRROR=<資料夾或 http(s) 網址>`：內網鏡像，先找鏡像再連 GitHub；結構為 `<鏡像>/w-docx2html/<sha256>/docx2html.exe`。鏡像之檔同樣以清單校驗，不符即不用。
  - `W_BIN_OFFLINE=1`：不連網，只用快取與鏡像；缺檔時錯誤（`E_OFFLINE_MISSING`）之訊息只列缺哪些檔與準備方法（不含 sha256 與路徑）；sha256、大小與應放之完整路徑（`cachePath`、有設鏡像時之 `mirrorPath`）見該錯誤之 `err.missing[]`。
- 離線部署：
  1. 在可連網之電腦設 `W_BIN_CACHE=<空資料夾>`，呼叫本套件之 `ensureBins()` 一次（或使用到轉換功能一次）。
  2. 把該資料夾整個帶到內網電腦，設 `W_BIN_MIRROR=<該資料夾>`（全離線時另設 `W_BIN_OFFLINE=1`）。
- 離線缺檔時之放置位置：`ensureBins()` reject 帶 `code` 之 Error，`code` 為 `E_OFFLINE_MISSING` 時，`err.missing[]` 逐檔載明 `name`、`sha256`、`size`、`cachePath`（應放入快取之完整路徑）、`mirrorPath`（有設鏡像時應放入鏡像之完整路徑，否則為 `null`）、`url` 等，**請自 `cachePath`／`mirrorPath` 讀取**。`WDocx2html()` 之 reject 為字串，離線缺檔時之 `[E_OFFLINE_MISSING] …` 只含檔名與固定說明，**不含路徑與 sha256**；需要放置位置時，於同環境呼叫 `ensureBins()` 即得。

```alias
import ensureBins from 'w-docx2html/src/ensureBins.mjs'
//import WDocx2html from 'w-docx2html'
//亦可用 WDocx2html.ensureBins()

async function test() {

    //部署前預先取得外部執行檔
    let bins = await ensureBins()
    console.log(bins['docx2html.exe'])
    // => D:\xxx\node_modules\w-docx2html\bin-cache\<sha256>\docx2html.exe

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

離線缺檔時，自 `err.missing[]` 讀取應放之位置：

```alias
import ensureBins from 'w-docx2html/src/ensureBins.mjs'

async function test() {

    //W_BIN_OFFLINE=1 且快取與鏡像皆無 docx2html.exe 時
    try {
        await ensureBins()
    }
    catch (err) {
        if (err.code === 'E_OFFLINE_MISSING') {
            console.log(err.missing)
            // => [ { name: 'docx2html.exe', sha256: '…', size: …, cachePath: 'D:\\xxx\\…\\<sha256>\\docx2html.exe', mirrorPath: null, url: '…', … } ]
        }
    }

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## Documentation
To view documentation or get support, visit [docs](https://yuda-lyu.github.io/w-docx2html/global.html).
