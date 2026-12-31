import path from 'path'
import process from 'process'
import get from 'lodash-es/get.js'
import isestr from 'wsemi/src/isestr.mjs'
import pmKeyMutex from 'wsemi/src/pmKeyMutex.mjs'
import execProcess from 'wsemi/src/execProcess.mjs'
import getPathParent from 'wsemi/src/getPathParent.mjs'
import fsIsFolder from 'wsemi/src/fsIsFolder.mjs'
import fsCreateFolder from 'wsemi/src/fsCreateFolder.mjs'
import chkFsResult from 'wsemi/src/chkFsResult.mjs'
import chkInput, { TIMEOUT_MAX } from './chkInput.mjs'
import ensureBins from './ensureBins.mjs'
import judgeConvertOutput, { judgeProcessError, judgeConvertFile } from './judgeConvertOutput.mjs'
import backupOutput from './backupOutput.mjs'


//fnExe, docx2html執行檔名稱(須與bin/manifest.json之name一致)
let fnExe = 'docx2html.exe'


//TIMEOUT_BUFFER, 後備時限較轉檔器時限多出之毫秒, 供轉檔器啟動與回收Word之用
let TIMEOUT_BUFFER = 60000


function isWindows() {
    return process.platform === 'win32'
}


//runByOut, 同一行程內以輸出位置排隊(R-CONVERT-QUEUE-01): 鍵相同之轉檔依呼叫順序逐一執行, 各自回報自己之成敗; 不同者照常並行. 跨行程不處理
let runByOut = pmKeyMutex()


//getOutKey, 排隊之鍵: 去副檔名之輸出絕對路徑, 不分大小寫, \\?\寫法視為相同
//  去副檔名: Word將圖片等寫入依主檔名命名之附屬資料夾(同一夾之report.html與report.htm共用), 只以完整檔名排隊者仍會互相覆寫
function getOutKey(fpOut) {
    let { dir, name } = path.parse(path.toNamespacedPath(fpOut))
    return path.join(dir, name).toLowerCase()
}


//execConvert, 執行轉檔器並判定成敗, 不拋錯, 回傳'': 成功, 其餘為reject之字串; stampBefore為fpOut於轉檔前之狀態戳
async function execConvert(prog, b64Input, timeout, fpOut, stampBefore) {

    //timeoutExec, 轉檔器之時限加緩衝, 只作後備: 到時由轉檔器自己結束其所起之Word(Word不在轉檔器之程序樹內, 由此結束轉檔器時會留下); null為不限時
    let timeoutExec = timeout > 0 ? Math.min(timeout + TIMEOUT_BUFFER, TIMEOUT_MAX) : null

    //execProcess, docx2html.exe成功時印success且離開碼0, 失敗時印`error: 原因`且離開碼1, 離開碼非0即reject並帶其輸出
    //  docx2html.exe以utf-8輸出; codeCmd給auto為先以utf-8嚴格解碼, 不成才用系統字碼頁
    let output = ''
    try {
        output = await execProcess(prog, b64Input, { codeCmd: 'auto', timeout: timeoutExec })
    }
    catch (err) {
        return judgeProcessError(String(err), timeout) //exe未能啟動, 自報失敗, 未正常結束或逾時
    }

    //check, 離開碼0者仍須有success
    let j = judgeConvertOutput(output)
    if (!j.ok) {
        return j.msg
    }

    //check, exe報成功後另驗輸出檔存在, 非空, 且為本次所寫(狀態戳與轉檔前相同者為未被覆寫之舊檔)
    return judgeConvertFile(fpOut, stampBefore).msg
}


//convert, 取得執行檔並轉檔, ci為chkInput通過後之回傳; 入口檢測與排隊由WDocx2html負責. 失敗一律以字串reject
async function convert(ci) {
    let { fpOut, timeout, b64Input } = ci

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

    //fdOut, 於取得執行檔之後才建立, 取不到執行檔者不留下空資料夾
    //  已是資料夾者(跟隨連結, 含指向資料夾之junction)不建: fsCreateFolder對連結資料夾回error, 而以junction指向他處之資料夾本可使用
    let fdOut = getPathParent(fpOut)
    if (!fsIsFolder(fdOut, { followLink: true })) {
        try {
            chkFsResult(fsCreateFolder(fdOut), 'failed to create the output folder')
        }
        catch (err) {
            return Promise.reject(`${err.message} (code ${get(err, 'code', 'UNKNOWN')})`)
        }
    }

    //backupOutput, 保全既有之輸出, 供轉檔失敗時還原; 無法保全者不轉檔
    let bk = backupOutput(fpOut)
    if (bk.msg !== '') {
        return Promise.reject(bk.msg)
    }

    //execConvert, 失敗(含逾時)者還原既有之輸出並清除本次新產生之檔
    let msg = await execConvert(prog, b64Input, timeout, fpOut, bk.stamp)
    if (msg !== '') {
        return Promise.reject(`${msg}${bk.restore()}`)
    }
    bk.clear()

    return 'ok'
}


/**
 * 以Microsoft Word將Docx檔轉為Html檔
 *
 * @param {String} fpIn 輸入來源Docx檔位置字串，須為既存之檔案(連結不算)。完整路徑至多259字元，逾此者Word無法開啟而轉檔失敗(Word之限制，不於入口檢測)
 * @param {String} fpOut 輸入轉出Html檔位置字串，須為可寫入之檔案路徑形式：非空白、不含NUL與孤立之代理碼元、不以分隔字元結尾、最末段為合法之Windows檔名且非保留裝置名(如`nul.html`)、須有副檔名(請給`.html`或`.htm`；無副檔名者Word會另存為`<fpOut>.htm`，故於入口即拒)、每一段(含上層資料夾)皆不以點或空白結尾、上層資料夾非不帶副檔名之保留裝置名(拒`nul`、`con`；`nul.txt`、`CON.dir`等帶副檔名者可用)且不含`<>:"|?*`與控制字元、非具名管道與裝置命名空間寫法；不得為fpIn或其別名(路徑字串層：大小寫、相對路徑、`\\?\`寫法、fpIn之下之路徑；檔案身分層：fpOut已存在時，與fpIn為同一檔者，如UNC管理分享、8.3短名、經junction之資料夾、硬連結、符號連結)；已存在者須為一般檔案(資料夾、符號連結、junction不可；硬連結視為一般檔案，但與fpIn為同一檔者拒收)；上層資料夾不存在時自動建立(於取得執行檔之後；轉檔失敗時不刪除)。已存在者由本次轉檔取代，轉檔失敗或逾時則還原為轉檔前之內容(含附屬資料夾內之圖片)。Word將圖片寫入同夾依主檔名命名之附屬資料夾，故同一資料夾之各次輸出請用不同之主檔名(副檔名不同不算)；同一行程內輸出位置相同(比對去副檔名之絕對路徑，不分大小寫)之呼叫依序執行，後者覆寫前者；跨行程不處理，轉檔期間亦請勿以其他程式改寫fpOut。限制：路徑字串層與檔案身分層皆無從辨識之別名(檔案系統不提供ino者之別名、fpOut不存在時之別名)擋不到，檔案身分比對於磁碟區層級之複本(陰影複本、整顆複製之磁碟)可能識別碼相同而誤判為同一檔
 * @param {Object} [opt={}] 輸入設定物件，預設{}。須為一般物件，否則其中之鍵視為未給
 * @param {Integer} [opt.execFontGrow=0] 輸入全文件放大字型次數整數，須為0至180之整數或值為整數之數字字串(如'2')，預設0；非整數或超出範圍者視為未給(不放大)。交給轉換程式者一律為轉換後之數值。上限180之依據：Word之Font.Grow()自最小字級1pt起179次即達字級上限1638pt，其後呼叫無效果。放大至Word無法顯示之字級者轉檔失敗(以[E_CONVERT_FAILED]起首，原因為Word之診斷)，不於入口檢測；可放大之次數依文件之字級與字型而定，以全文12pt之文件實測，111次(1070pt)可，112次起失敗
 * @param {Integer} [opt.timeout=1800000] 輸入一次轉檔之時限毫秒數字，須為0至2147483647之數字或數字字串，0為不限時，預設1800000(30分鐘)；其他值(含null)視為未給。自轉檔程式啟動起算，不含下載執行檔與排隊等候之時間；到時結束本次所起之Word與轉檔程式並reject，使用者或其他程式所開之Word不受影響
 * @returns {Promise} 回傳Promise，resolve回傳成功訊息'ok'，reject一律回傳錯誤訊息字串，全部字樣見README〈失敗訊息〉。①參數檢測失敗為固定詞彙之說明(如`invalid fpIn: must be an existing file`)，不回顯傳入之值；②取不到執行檔為`[code] 訊息`(code取自ensureBins，如`[E_HASH_MISMATCH] ...`；離線缺檔為`[E_OFFLINE_MISSING] `加檔名與固定說明，不帶路徑與sha256，放置位置請呼叫`ensureBins()`自其錯誤之`err.missing[]`(`cachePath`、`mirrorPath`)取得)；③建立fpOut所在資料夾失敗為`failed to create the output folder (code <系統錯誤碼>)`，既有之輸出無法備份為`failed to back up the previous output files (code <系統錯誤碼>)`，兩者皆不轉檔；④docx2html.exe無法啟動為`spawn[<系統錯誤碼>]:\n<訊息>`；⑤轉檔失敗一律以`[E_CONVERT_FAILED] `起首：轉檔程式自報失敗(如輸入非docx、docx損毀、Word無法開啟或無法另存)者其後為其診斷(不回顯輸入與輸出路徑，但Word之診斷可能自行含檔名)，逾時者為`TimeoutError: conversion exceeded <毫秒> ms`加括號內對Word之處置，未正常結束者為固定說明加離開碼，報成功而fpOut未產生、讀不到、為空檔或非本次所寫(轉檔前後之狀態戳〔dev、ino、大小、修改時間〕相同)者為`output file was not generated or is empty`。失敗時fpOut還原為轉檔前之內容，原本不存在者不留下；有檔案還原或刪除不成者於訊息末寫明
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

    //isWindows
    if (!isWindows()) {
        return Promise.reject('operating system is not windows')
    }

    //chkInput, 入口檢測(R-INPUT): 全部檢查先於任何副作用, 訊息為固定詞彙不回顯傳入之值; 其後只用回傳值(路徑於呼叫當下固定為絕對路徑, execFontGrow為轉換後之數值)
    let ci = chkInput(fpIn, fpOut, opt)
    if (ci.err !== '') {
        return Promise.reject(ci.err)
    }

    //runByOut, 取得執行檔, 建資料夾, 保全既有輸出, 轉檔, 驗輸出與還原皆在輪到之後才做: 既有輸出須於前一個呼叫寫完後才保全
    return runByOut(getOutKey(ci.fpOut), () => convert(ci))
}


//ensureBins, 供部署前預先取得外部執行檔(以靜態屬性匯出, 不加具名匯出以免改變UMD主檔之形狀)
WDocx2html.ensureBins = ensureBins


export default WDocx2html
