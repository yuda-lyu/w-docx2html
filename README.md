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
前置條件:Windows 且已安裝 Microsoft Word;`docx2html.exe` 於首次轉檔時自動下載,離線部署見〈外部執行檔〉.`fpOut` 請給 `.html` 或 `.htm` 副檔名.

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

`WDocx2html(fpIn, fpOut, opt)`：參數於入口一次檢測完畢，全部先於任何副作用（建資料夾、取得執行檔、啟動 Word）；失敗以固定說明字串 reject，**不回顯傳入之值**。

| 參數 | 說明 |
|---|---|
| `fpIn` | 輸入之 docx 檔位置，須為既存之檔案（連結不算）。 |
| `fpOut` | 輸出之 html 檔位置，須為可寫入之檔案路徑：非空白、不含 NUL、不以分隔字元結尾、最末段為合法之 Windows 檔名（拒 `.`、`..`、尾端點或空白、保留裝置名、含冒號等字元如 `x.html::$DATA`）、非 `\\.\` 等裝置命名空間寫法；已存在者須為一般檔案（資料夾、符號連結、junction 不可；硬連結視為一般檔案，但與 `fpIn` 為同一檔者見下）；上層資料夾不存在時自動建立。**請給 `.html` 或 `.htm` 副檔名**：無副檔名時 Word 另存為 `<fpOut>.htm`，視為失敗。路徑於呼叫當下依工作目錄固定為絕對路徑。 |
| `opt.execFontGrow` | 全文件放大字型次數，0 至 180 之整數或值為整數之數字字串（如 `'2'`），預設 0；非整數或超出範圍者視為未給（不放大）。交給轉換程式者一律為轉換後之數值。上限 180 之依據：Word 之 `Font.Grow()` 自最小字級 1 pt 起 179 次即達字級上限 1638 pt，其後再呼叫無效果。`opt` 須為一般物件，否則其中之鍵視為未給。 |

`fpOut` **不得為 `fpIn` 或其別名**，否則入口即以 `invalid fpOut: must not be fpIn or a path under it` reject（不啟動 Word）。判定分兩層：

- 路徑字串層：同一路徑之各種寫法（大小寫、`/` 與 `\`、`.` 與 `..`、相對路徑、`\\?\` 寫法）與 `fpIn` 之下之路徑；`fpOut` 不存在時只有這一層可判。
- 檔案身分層：`fpOut` 已存在時，以跟隨連結之 `dev:ino` 比對是否與 `fpIn` 為同一檔，擋下字串層看不出之別名（UNC 管理分享 `\\localhost\C$\…`、8.3 短名、經 junction 之資料夾、硬連結、符號連結）。限制：檔案系統不提供 `ino` 者此層不判；`fpOut` 無副檔名而 Word 實寫之 `<fpOut>.htm` 即 `fpIn` 之別名不判（實測 Word 自行拒絕、`fpIn` 不變）；磁碟區層級之複本（陰影複本、整顆複製之磁碟）可能識別碼相同而被誤判為同一檔。

實測（Word 16.0，現行 `docx2html.exe` 先以唯讀開啟 `fpIn` 再對同一文件 `SaveAs2`）：上列別名 Word 皆自行拒絕、`fpIn` 不變；入口檢測使失敗提前且不依賴 Word 之判定與執行檔之版本。

`fpOut` 已存在且非本次所寫者（例：`fpOut` 無副檔名而同名舊檔非空，Word 實寫 `<fpOut>.htm`）以轉檔前後之狀態戳（`dev`、`ino`、大小、修改時間）相同判出，reject `[E_CONVERT_FAILED] output file was not generated or is empty`；本套件不刪除也不改寫舊檔。限制：轉檔前後狀態戳完全相同（同 `ino`、同大小、同修改時間）之覆寫無從分辨而會被誤判為「非本次所寫」；NTFS 之修改時間為 100 奈秒精度，實務上不發生，但時間戳精度粗之檔案系統（如 FAT／exFAT 之 2 秒）上，於同一時間刻度內以同大小之輸出覆寫既有檔可能被誤拒（此時輸出實已寫出）。

## Breaking changes

### 入口檢測與輸出保護（下一版）

- **訊息字面**：參數檢測失敗之說明字串改為固定詞彙、不回顯傳入之值：`fpIn[…] does not exist` → `invalid fpIn: must be an existing file`（空值或非字串為 `invalid fpIn: must be a non-empty string`，純空白為 `must be a non-blank string`，含 NUL 為 `must not contain a NUL character`）；`fpOut[…] is not an effective string` → `invalid fpOut: must be a non-empty string`（`fpOut` 同上三種）。依字面比對訊息之呼叫端須改。
- **`fpOut` 改為入口檢測**：純空白、含 NUL、以分隔字元結尾、最末段非合法 Windows 檔名（`.`、`..`、尾端點或空白、保留裝置名、含冒號等字元）、裝置命名空間寫法（`\\.\`、`\\?\Volume{…}`）→ `invalid fpOut: must be a file path`；已存在之資料夾、符號連結或 junction → `invalid fpOut: must be a file or not exist`。原放行（純空白、NUL 等只驗 `isestr`），多半轉檔後才失敗或寫到非預期處。
- **`fpOut` 為 `fpIn` 或其別名** → 入口即拒（`invalid fpOut: must not be fpIn or a path under it`，不啟動 Word；原由 Word 自行拒絕而回 `[E_CONVERT_FAILED] …`，`fpIn` 不變）。
- **`opt.execFontGrow`**：`'2'` 等數字字串原不放大（原樣交 exe，exe 以 `isinstance(int)` 判斷），現放大 2 次；超出 0 至 180（含 `1e20`，原使 exe 之迴圈實際上不結束，`execProcess` 未設逾時）、非整數、`Infinity` 視為未給（不放大）；非一般物件之 `opt` 不讀其中之鍵。
- **建立 `fpOut` 所在資料夾失敗**：原被忽略（其後以 `[E_CONVERT_FAILED] …` 或其他訊息收場），現 reject `Error`（`message` 固定為 `failed to create the output folder`，系統錯誤碼在 `code`）；這是本函數唯一 reject 之 Error 物件，其餘仍為字串。
- **`fpOut` 無副檔名而同名舊檔非空**：原回 `'ok'` 而呼叫端讀到舊檔，現 reject `[E_CONVERT_FAILED] output file was not generated or is empty`；轉出至既有之 `.html` 檔（覆蓋）不受影響。

### 轉換失敗改為 reject（下一版）

- 舊版：`docx2html.exe` 內部失敗（如輸入非 docx、docx 損毀、Word 無法開啟或無法另存）時，只在 stdout 印 `error: …` 且離開碼為 0，`WDocx2html()` 仍 resolve `'ok'`，呼叫端無從得知失敗；`fpOut` 已有舊檔者還會讀到舊內容而不自知。
- 新版：`WDocx2html()` 依 exe 輸出判定成敗，須有 `success` 行且無 `error:` 行才 resolve `'ok'`；`error:` 行（即使同時有 `success`）、空輸出、未知輸出一律以字串 reject，格式為 `[E_CONVERT_FAILED] 原因`，原因為 exe 輸出之診斷（已依系統字碼頁解碼，不回顯輸入與輸出路徑；但 Word 之診斷可能自行含檔名）。
- exe 報成功後另驗輸出檔：`fpOut` 須存在且非空，否則以 `[E_CONVERT_FAILED] output file was not generated or is empty` reject。例如 `fpOut` 無副檔名時 Word 會另存為 `<fpOut>.htm`，舊版回 `'ok'`、新版 reject；請給 `.html` 或 `.htm` 副檔名。
- 取不到執行檔：舊版 reject `ensureBins()` 拋出之 Error 物件（帶 `code`）；新版改為字串 `[code] 訊息`（如 `[E_OFFLINE_MISSING] …`），與 w-docx-split、w-html2docx 同型，本函數之 reject 一律為字串。
- 其他 reject 型態不變：參數檢測失敗為說明字串；exe 無法執行或離開碼非 0 為 `code[N]:\n…` 字串。轉換成功時之回傳值 `'ok'` 與輸出內容不變。
- 下游影響：原本以 `.then` 視為成功之呼叫端，遇上述失敗時改進 `.catch`；需區分失敗種類時以 `err.startsWith('[E_CONVERT_FAILED]')` 判斷。失敗時 `fpOut` 之內容不可採用（本套件不刪除 `fpOut` 既有之舊檔）。
- `docx2html.exe` 本身未重建（離開碼仍恆為 0），判定只靠輸出。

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
