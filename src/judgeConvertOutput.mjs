import fs from 'fs'
import isestr from 'wsemi/src/isestr.mjs'
import sep from 'wsemi/src/sep.mjs'


//docx2html.exe(srcPython/docx2html.py之run)正常結束時於stdout印出單行結果: 成功為`success`, 失敗為`error: <訊息>`, 兩者離開碼皆為0, 故離開碼0無法判定成敗, 須依輸出判定
//離開碼非0代表轉檔器未正常結束(未印出結果), 由judgeProcessError轉為同一失敗碼
let codeFail = 'E_CONVERT_FAILED'


//failMsg, 組出失敗訊息`[E_CONVERT_FAILED] 原因`, 內部函數(不入JSDoc), 失敗碼與格式僅此一處
function failMsg(detail) {
    return `[${codeFail}] ${detail}`
}


//judgeProcessError, 將wsemi execProcess之reject字串轉為本套件之reject字串, 內部函數(不入JSDoc)
//`code[<離開碼>]:\n<輸出>`(轉檔器未正常結束)改為固定說明加離開碼: 其輸出為轉檔器之traceback, 含暫存解壓路徑與輸入內容, 不轉給呼叫端
//`spawn[<錯誤碼>]:\n<訊息>`(轉檔器未能啟動)原樣回傳: 屬執行環境之問題, 非轉檔失敗, 故不用同一失敗碼
function judgeProcessError(err) {
    let m = /^code\[([^\]]*)\]:/.exec(err)
    if (m === null) {
        return err
    }
    return failMsg(`docx2html.exe ended abnormally (exit code ${m[1]})`)
}


//judgeConvertOutput, 依docx2html.exe之輸出(stdout與stderr合併之字串)判定轉換成敗, 內部函數(不入JSDoc), 回傳{ ok, msg }
//判準為fail-closed: 輸出中任一行以`error:`開頭視為失敗(即使同時有`success`行); 無`error:`行時須有整行為`success`之行才視為成功; 其餘(空輸出, 未知輸出, 非字串)一律視為失敗
//失敗訊息為`[E_CONVERT_FAILED] 原因`, 原因取自exe之`error:`行, 無`error:`行時為固定說明, 不回顯其餘輸出內容
//stderr可能有`Word instance is kept since ...`(R-WORD-02, 不以`error:`起首), 合併後不影響判定
function judgeConvertOutput(out) {
    let lines = sep(out, '\n') //各行去頭尾空白(含CR)並略去空行; 非字串回[]

    //exe自報失敗, 原因為`error:`之後之文字
    let lineErr = lines.find((v) => v.startsWith('error:'))
    if (lineErr !== undefined) {
        let detail = lineErr.slice('error:'.length).trim()
        return { ok: false, msg: failMsg(detail !== '' ? detail : 'docx2html.exe reported an error') }
    }

    //成功須有明確之success行
    if (lines.includes('success')) {
        return { ok: true, msg: '' }
    }

    return { ok: false, msg: failMsg('docx2html.exe returned no success result') }
}


//toStamp, 由statSync(bigint)之結果組出狀態戳(dev, ino, 大小, 修改時間[奈秒]); 以bigint取值免超出安全整數而失真
function toStamp(st) {
    return `${st.dev}:${st.ino}:${st.size}:${st.mtimeNs}`
}


//getFileStamp, 轉檔前檔案之狀態戳(跟隨連結), 取不到(不存在, 無權限)回'', 內部函數(不入JSDoc); fsx供測試注入
//供轉檔後比對fpOut是否為本次所寫: 前後相同者為未被寫過之舊檔. 轉檔器報success而實際未寫fpOut時, 既有之同名舊檔(非空)若不比對, judgeConvertFile會以舊檔通過
function getFileStamp(fp, fsx = fs) {
    try {
        return toStamp(fsx.statSync(fp, { bigint: true }))
    }
    catch (err) {
        return ''
    }
}


//judgeConvertFile, exe報成功後另驗輸出檔: fpOut須為存在且大小>0之檔案, 否則視為失敗, 內部函數(不入JSDoc), 回傳{ ok, msg }
//stampBefore為轉檔前fpOut之狀態戳(getFileStamp; ''或不給表轉檔前不存在或讀不到), fpOut之狀態戳與之相同者(本次未被寫過之舊檔)亦視為失敗
//檔案狀態只讀一次, 存在, 大小與狀態戳皆依同一次之結果判定; 讀不到即視為失敗
//失敗訊息為固定說明, 不回顯路徑; fsx供測試注入
function judgeConvertFile(fp, stampBefore, fsx = fs) {
    let ok = false
    try {
        if (isestr(fp)) {
            let st = fsx.statSync(fp, { bigint: true })
            ok = st.isFile() && st.size > 0n && toStamp(st) !== stampBefore
        }
    }
    catch (err) {
        ok = false
    }
    if (ok) {
        return { ok: true, msg: '' }
    }
    return { ok: false, msg: failMsg('output file was not generated or is empty') }
}


export default judgeConvertOutput
export { judgeProcessError, judgeConvertFile, getFileStamp }
