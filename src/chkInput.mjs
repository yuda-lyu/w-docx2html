import path from 'path'
import str2b64 from 'wsemi/src/str2b64.mjs'
import chkPath from 'wsemi/src/chkPath.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import isPathInside from 'wsemi/src/isPathInside.mjs'
import fsExists from 'wsemi/src/fsExists.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'
import fsIsSameFile from 'wsemi/src/fsIsSameFile.mjs'


//chkInput, WDocx2html之入口檢測(R-INPUT), 內部函數(不入JSDoc): 全部檢查先於任何副作用(建資料夾, 取得執行檔, 起Word), 訊息只含參數名與規則, 不含傳入之值
//  失敗回傳{ err: 說明字串 }; 通過回傳{ err: '', fpOut, timeout, b64Input }, 路徑一律於呼叫當下依工作目錄固定為絕對路徑(其後之非同步步驟期間工作目錄改變不影響落點), timeout為轉換後之數值, b64Input為交轉檔器之引數(內含轉換後之execFontGrow)
//  順序: ①fpIn ②fpOut之路徑形式 ③fpOut不得為fpIn(先比路徑字串, fpOut已存在者再比檔案身分) ④fpOut若已存在須為一般檔案 ⑤opt.execFontGrow, opt.timeout ⑥交轉檔器之引數長度
//  寫法同w-docx2pdf(R-INPUT)與w-docx-split之入口檢測; 與w-docx2pdf不同處: 本套件之opt只有執行參數, 無決定寫入位置或執行檔之路徑鍵, 故無rd.strict之鍵; 輸出為單一檔案(同w-docx2pdf)而非資料夾(w-docx-split)


//execFontGrowMax, opt.execFontGrow之上限: srcPython/docx2html.py以`for i in range(execFontGrow): rng.Font.Grow()`逐次放大字級, 每次一次COM呼叫
//  Word 16.0實測(5種起始字級1, 11, 72, 500, 1600pt, 見sgud/exp/experience.md): 自最小字級1pt起179次即達字級上限1638pt, 其後再呼叫字級不變, 故>180之次數只增加耗時而無任何效果; 未設上限時1e20使迴圈實際上不結束(execProcess未設逾時)
let execFontGrowMax = 180


//TIMEOUT_DEFAULT, opt.timeout之預設毫秒(30分鐘); TIMEOUT_MAX, 計時毫秒之上限
let TIMEOUT_DEFAULT = 1800000
let TIMEOUT_MAX = 2147483647


//argLenMax, 交轉檔器之引數(路徑與選項之JSON轉base64)長度上限(字元): Windows一次啟動之命令列總長上限為32767字元, 預留給執行檔路徑與引號; 超過者啟動時才失敗, 訊息看不出原因
let argLenMax = 30000


//msgSame, fpOut為fpIn(同一檔)時之固定訊息
let msgSame = 'invalid fpOut: must not be fpIn or a path under it'


function chkInput(fpIn, fpOut, opt) {

    //①fpIn: 非空路徑且為既存之檔案(fsIsFile只認實體檔案, 連結不算)
    let msg = chkPath(fpIn, 'fpIn', { nonBlank: true })
    if (msg !== '') {
        return { err: msg }
    }
    let fpInAbs = path.resolve(fpIn) //固定為絕對路徑
    if (!fpInAbs.isWellFormed()) { //孤立代理碼元(含來自工作目錄者): Node之檔案函數以U+FFFD取代後存取, 轉檔器則收到原碼元, 兩者所指不是同一檔
        return { err: 'invalid fpIn: must be a well-formed string without lone surrogates' }
    }
    if (!fsIsFile(fpInAbs)) {
        return { err: 'invalid fpIn: must be an existing file' }
    }

    //②fpOut: 非空且為可寫入之檔案路徑形式
    //  file: 不以分隔字元結尾, 最末段為合法之Windows檔名(拒'.', '..', 含冒號等字元者, 如資料流寫法'x.html::$DATA'), 非具名管道與裝置命名空間寫法
    msg = chkPath(fpOut, 'fpOut', { nonBlank: true, file: true })
    if (msg !== '') {
        return { err: msg }
    }
    let fpOutAbs = path.resolve(fpOut) //固定為絕對路徑
    //  '\\.\C:\...'(裝置命名空間寫法之磁碟路徑)chkPath依其內之磁碟路徑判定而放行, 然Word無法另存至此寫法; 孤立代理碼元同fpIn
    if (fpOutAbs.startsWith('\\\\.\\') || !fpOutAbs.isWellFormed()) {
        return { err: 'invalid fpOut: must be a file path' }
    }
    //  winName: 絕對路徑之每一段(含上層資料夾)皆不得以點或空白結尾, 亦不得為不帶副檔名之保留裝置名(如NUL, CON; Windows會改寫此等名稱, 所建之資料夾與Word寫出之位置即非所給者); 帶副檔名之保留裝置名(如nul.txt, CON.dir)為上層資料夾時放行, Windows 11可正常建立與寫入
    msg = chkPath(fpOutAbs, 'fpOut', { winName: true })
    if (msg !== '') {
        return { err: msg }
    }
    //  無副檔名者Word另存為'<fpOut>.htm', 不會寫到fpOut
    if (path.extname(fpOutAbs) === '') {
        return { err: 'invalid fpOut: must have a file name extension' }
    }

    //③fpOut不得為fpIn: 轉檔(Word SaveAs2)寫出會以html取代原docx. 以toNamespacedPath統一\\?\寫法後比對, 大小寫與分隔字元寫法依Windows語意視為同一檔
    //  路徑字串比對不解析連結, 亦不辨識另一種根或名稱(UNC管理分享\\localhost\C$\..., 8.3短名, 經junction之資料夾), fpOut不存在時只能靠它(不存在之名稱不可能是既存fpIn之別名, 其下之路徑亦只有字串可判)
    //  實測(Word 16.0, 現行docx2html.exe以唯讀開啟fpIn後對同一文件SaveAs2): 上列各別名Word皆自行拒絕而fpIn不變, 然入口不依賴執行檔之版本(舊版執行檔可能被釘選)與Word之判定, 且免啟動Word即失敗
    if (isPathInside(path.toNamespacedPath(fpInAbs), path.toNamespacedPath(fpOutAbs), { includeSelf: true, path })) {
        return { err: msgSame }
    }

    //  fpOut已存在者再以檔案身分比對(wsemi之fsIsSameFile, 跟隨連結之dev與ino): 路徑字串比對放行之別名(UNC管理分享, 8.3短名, 經junction之資料夾, 硬連結); 不存在, 讀不到, 檔案系統不提供ino者無從判定, 放行
    //  限制: 磁碟區層級之複本(陰影複本, 整顆複製之磁碟)可能識別碼相同而內容不同, 此時視為同一檔
    if (fsIsSameFile(fpInAbs, fpOutAbs)) {
        return { err: msgSame }
    }

    //④fpOut若已存在須為一般檔案(資料夾, 符號連結, junction不可; 硬連結為一般檔案, 與fpIn同一檔者已於③擋下), 免轉完才失敗
    if (fsExists(fpOutAbs) && !fsIsFile(fpOutAbs)) {
        return { err: 'invalid fpOut: must be a file or not exist' }
    }

    //⑤opt, 皆為一般執行參數, 無效值視為未給而用預設. execFontGrow: 非整數或超出範圍者不放大; 交exe者一律為轉換後之數值(字串'2'即2, 原樣交出者Python端以isinstance(int)判斷而不放大)
    //  keys: 業務鍵先於debug, funLog讀取且只讀一次, 免debug之getter改動opt而影響其值
    let rd = getOptReader('w-docx2html WDocx2html', opt, { keys: ['execFontGrow', 'timeout'] })
    let execFontGrow = rd.int('execFontGrow', 0, { use: 'count', max: execFontGrowMax }, `an integer from 0 to ${execFontGrowMax}`)

    //timeout, 時限毫秒, 0為不限時, 未給(含null)與無效值取預設
    let timeout = rd.num('timeout', TIMEOUT_DEFAULT, { min: 0, max: TIMEOUT_MAX }, `a number between 0 and ${TIMEOUT_MAX}`)

    //⑥交轉檔器之引數長度; timeLimit為時限毫秒, 由轉檔器自其啟動起計時
    let b64Input = str2b64(JSON.stringify({ fpIn: fpInAbs, fpOut: fpOutAbs, execFontGrow, timeLimit: timeout }))
    if (b64Input.length > argLenMax) {
        return { err: 'invalid fpIn, fpOut: must be shorter (command line limit)' }
    }

    return { err: '', fpOut: fpOutAbs, timeout, b64Input }
}


export { TIMEOUT_MAX }
export default chkInput
