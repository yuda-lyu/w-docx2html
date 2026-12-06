import fs from 'fs'
import process from 'process'
import get from 'lodash-es/get.js'
import isestr from 'wsemi/src/isestr.mjs'
import str2b64 from 'wsemi/src/str2b64.mjs'
import execProcess from 'wsemi/src/execProcess.mjs'
import getPathParent from 'wsemi/src/getPathParent.mjs'
import fsCreateFolder from 'wsemi/src/fsCreateFolder.mjs'
import chkFsResult from 'wsemi/src/chkFsResult.mjs'
import chkInput from './chkInput.mjs'
import ensureBins from './ensureBins.mjs'
import judgeConvertOutput, { judgeConvertFile, getFileStamp } from './judgeConvertOutput.mjs'


//fnExe, docx2html執行檔名稱(須與bin/manifest.json之name一致)
let fnExe = 'docx2html.exe'


function isWindows() {
    return process.platform === 'win32'
}


//isDirFollow, fd(跟隨連結)是否為資料夾: wsemi之fsCreateFolder對連結資料夾(junction等)回error, 而fpOut所在之資料夾以junction指向他處者本可使用, 故已是資料夾者不呼叫
function isDirFollow(fd) {
    try {
        return fs.statSync(fd).isDirectory()
    }
    catch (err) {
        return false
    }
}


/**
 * 以Microsoft Word將Docx檔轉為Html檔
 *
 * @param {String} fpIn 輸入來源Docx檔位置字串，須為既存之檔案(連結不算)
 * @param {String} fpOut 輸入轉出Html檔位置字串，須為可寫入之檔案路徑形式(非空白、不含NUL、不以分隔字元結尾、最末段為合法之Windows檔名、非裝置命名空間寫法)；不得為fpIn或其別名(路徑字串層：大小寫、相對路徑、`\\?\`寫法、fpIn之下之路徑；檔案身分層：fpOut已存在時，與fpIn為同一檔者，如UNC管理分享、8.3短名、經junction之資料夾、硬連結、符號連結)；已存在者須為一般檔案(資料夾、符號連結、junction不可；硬連結視為一般檔案，但與fpIn為同一檔者拒收)；上層資料夾不存在時自動建立。限制：路徑字串層與檔案身分層皆無從辨識之別名(檔案系統不提供ino者之別名、fpOut不存在時之別名)擋不到，檔案身分比對於磁碟區層級之複本(陰影複本、整顆複製之磁碟)可能識別碼相同而誤判為同一檔
 * @param {Object} [opt={}] 輸入設定物件，預設{}。須為一般物件，否則其中之鍵視為未給
 * @param {Integer} [opt.execFontGrow=0] 輸入全文件放大字型次數整數，須為0至180之整數或值為整數之數字字串(如'2')，預設0；非整數或超出範圍者視為未給(不放大)。交給轉換程式者一律為轉換後之數值。上限180之依據：Word之Font.Grow()自最小字級1pt起179次即達字級上限1638pt，其後呼叫無效果
 * @returns {Promise} 回傳Promise，resolve回傳成功訊息'ok'，reject回傳錯誤訊息。reject值有下列型態：參數檢測失敗為固定詞彙之說明字串(如`invalid fpIn: must be an existing file`、`invalid fpOut: must not be fpIn or a path under it`，不回顯傳入之值)；建立fpOut所在資料夾失敗為Error物件(message固定為`failed to create the output folder`，系統錯誤碼在`code`)；取不到執行檔為`[code] 訊息`字串(code取自ensureBins，如`[E_HASH_MISMATCH] ...`；離線缺檔為`[E_OFFLINE_MISSING] `加檔名與固定說明，字串不帶路徑與sha256，放置位置請呼叫`ensureBins()`自其錯誤之`err.missing[]`(`cachePath`、`mirrorPath`)取得)；docx2html.exe無法執行或離開碼非0為execProcess之訊息字串(如`code[N]:\n...`)；docx2html.exe執行後自報失敗(如輸入非docx、docx損毀、Word無法開啟或無法另存)為`[E_CONVERT_FAILED] 原因`，原因為exe輸出之診斷(已依系統字碼頁解碼，不回顯輸入與輸出路徑，但Word之診斷可能自行含檔名)；exe報成功而fpOut未產生、為空檔或非本次所寫(如fpOut無副檔名，Word另存為`<fpOut>.htm`；fpOut為同名舊檔時，以轉檔前後之狀態戳〔dev、ino、大小、修改時間〕相同判為本次未寫)亦為`[E_CONVERT_FAILED] output file was not generated or is empty`。docx2html.exe不論成敗離開碼皆為0，故以其輸出判定成敗：須有`success`行且無`error:`行才resolve，空輸出或未知輸出亦視為失敗；失敗(reject)時fpOut之內容不可採用，本套件不刪除fpOut既有之舊檔
 * @example
 *
 * import w from 'wsemi'
 * import WDocx2html from './src/WDocx2html.mjs'
 * //import WDocx2html from 'w-docx2html/src/WDocx2html.mjs'
 * //import WDocx2html from 'w-docx2html'
 *
 * async function test() {
 *
 *     let fpIn = `./test/docin.docx`
 *     let fpOut = `./test/docout.html`
 *     let opt = {
 *         execFontGrow: 1,
 *     }
 *
 *     let r = await WDocx2html(fpIn, fpOut, opt)
 *     console.log(r)
 *     // => ok
 *
 *     w.fsDeleteFile(fpOut)
 *
 * }
 * test()
 *     .catch((err) => {
 *         console.log('catch', err)
 *     })
 *
 */
async function WDocx2html(fpIn, fpOut, opt = {}) {
    let errTemp = null

    //isWindows
    if (!isWindows()) {
        return Promise.reject('operating system is not windows')
    }

    //chkInput, 入口檢測(R-INPUT): 全部檢查先於任何副作用, 訊息為固定詞彙不回顯傳入之值; 其後只用回傳值(路徑於呼叫當下固定為絕對路徑, execFontGrow為轉換後之數值)
    let ci = chkInput(fpIn, fpOut, opt)
    if (ci.err !== '') {
        return Promise.reject(ci.err)
    }
    fpIn = ci.fpIn
    fpOut = ci.fpOut
    let execFontGrow = ci.execFontGrow

    //fdOut, 已是資料夾者(含指向資料夾之junction)不建, 建立失敗以固定訊息之Error reject(系統碼在code)
    let fdOut = getPathParent(fpOut)
    if (!isDirFollow(fdOut)) {
        chkFsResult(fsCreateFolder(fdOut), 'failed to create the output folder')
    }

    //prog, 經ensureBins取得docx2html.exe: 依bin/manifest.json校驗, 首次使用時下載(或自鏡像取得), 之後自快取取得, 見README〈外部執行檔〉
    //本函數以字串reject(同w-docx-split、w-html2docx), 故將ensureBins帶code之Error轉為`[code] message`
    //  訊息不帶路徑與sha256(規格V20): E_OFFLINE_MISSING時wsemi之訊息指向錯誤物件之missing欄位, 但字串無此欄位, 故改為只含檔名與固定說明(放置位置請呼叫ensureBins()自其err.missing[]之cachePath、mirrorPath取得); 其他錯誤碼沿用wsemi之訊息(其已不帶值與路徑)
    let prog = ''
    let errBin = null
    await ensureBins({ names: fnExe })
        .then((r) => {
            prog = r[fnExe]
        })
        .catch((err) => {
            if (get(err, 'code') === 'E_OFFLINE_MISSING') {
                let names = (Array.isArray(get(err, 'missing')) ? err.missing : []).map((v) => get(v, 'name')).filter((v) => isestr(v))
                if (names.length === 0) {
                    names = [fnExe]
                }
                errBin = `[E_OFFLINE_MISSING] offline: ${names.join(', ')} is not in the cache or the mirror; to get where to place it, call ensureBins() of this package and read the err.missing[] (cachePath, mirrorPath) of its E_OFFLINE_MISSING error`
                return
            }
            errBin = `${isestr(get(err, 'code')) ? `[${err.code}] ` : ''}${isestr(get(err, 'message')) ? err.message : String(err)}`
        })
    if (errBin) {
        return Promise.reject(errBin)
    }
    // console.log('prog', prog)

    //inp
    let inp = {
        fpIn,
        fpOut,
        execFontGrow,
    }
    // console.log('inp', inp)

    //input to b64
    let cInput = JSON.stringify(inp)
    let b64Input = str2b64(cInput)
    // console.log('b64Input', b64Input)

    //stampOut, 轉檔前fpOut之狀態戳(不存在為''), 供轉檔後確認fpOut確為本次所寫(無副檔名時Word寫的是<fpOut>.htm, 同名舊檔不得當成本次輸出)
    let stampOut = getFileStamp(fpOut)

    //execProcess, docx2html.exe以ANSI字碼頁輸出(中文系統為big5), 故codeCmd給auto使失敗訊息不亂碼
    let output = ''
    await execProcess(prog, b64Input, { codeCmd: 'auto' })
        .then((r) => {
            output = r
        })
        .catch((err) => {
            console.log('execProcess catch', err)
            errTemp = err.toString()
        })

    //check
    if (errTemp) {
        return Promise.reject(errTemp)
    }

    //check, docx2html.exe內部失敗時只於stdout印出`error: ...`且離開碼為0, execProcess不會reject, 故須依輸出判定
    let j = judgeConvertOutput(output)
    if (!j.ok) {
        return Promise.reject(j.msg)
    }

    //check, exe報成功後另驗fpOut存在、非空且為本次所寫(例: fpOut無副檔名時Word另存為<fpOut>.htm, exe仍報success; 同名舊檔非空者以轉檔前後之狀態戳判出)
    let jf = judgeConvertFile(fpOut, stampOut)
    if (!jf.ok) {
        return Promise.reject(jf.msg)
    }

    return 'ok'
}


//ensureBins, 供部署前預先取得外部執行檔(以靜態屬性匯出, 不加具名匯出以免改變UMD主檔之形狀)
WDocx2html.ensureBins = ensureBins


export default WDocx2html
