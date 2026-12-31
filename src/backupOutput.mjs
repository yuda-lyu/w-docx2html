import path from 'path'
import fs from 'fs'
import get from 'lodash-es/get.js'
import genID from 'wsemi/src/genID.mjs'
import chkFsResult from 'wsemi/src/chkFsResult.mjs'
import fsCopyFileSafe from 'wsemi/src/fsCopyFileSafe.mjs'
import fsRenameFileSafe from 'wsemi/src/fsRenameFileSafe.mjs'
import fsDeleteFileSafe from 'wsemi/src/fsDeleteFileSafe.mjs'
import fsDeleteFolderSafe from 'wsemi/src/fsDeleteFolderSafe.mjs'
import { getFileStamp } from './judgeConvertOutput.mjs'


//retries, 檔案被占用時之重試次數(wsemi之檔案函數, 第n次重試前等50*n毫秒, 8次共1.8秒)
let retries = 8


//folderSuffixes, 附屬資料夾名稱為主檔名加此尾碼, 尾碼依Word之語言而定(Word物件模型之WebOptions.FolderSuffix); 繁體中文之.files為實測, 其餘依其說明文件
let folderSuffixes = ['.files', '_files', '-Dateien', '_fichiers', '_archivos', '_arquivos', '_ficheiros', '-file', '_bestanden', '-filer', '_tiedostot', '_pliki', '_soubory', '_elemei', '_dosyalar', '_datoteke', '_fajlovi', '_fitxers', '_fitxategiak', '_failid', '_fails', '_bylos']


//reImage, Word於附屬資料夾內寫出之檔(image001.jpg之類, 實測已篩選之html只有此種), 另存中先寫為副檔名末字改成底線者(image001.jp_); reWordTemp, Word自己之暫存檔(~$開頭, ~WRD0000.tmp之類, mso加16進位之.tmp)
let reImage = /^image\d+\.[a-z0-9]+_?$/i
let reWordTemp = /^(?:~\$.*|~wr.*\.tmp|mso[0-9a-f]+\.tmp)$/i


//getWorkFiles, Word另存html期間於fpOut同夾所用之檔(實測): 內容先寫至副檔名末字改成底線者(o.html之o.htm_), 就位時另有主檔名加.rcv者; 完成後兩者皆消失, 另存中被結束者會留下
function getWorkFiles(fp) {
    let { dir, name } = path.parse(fp)
    return [`${fp.slice(0, -1)}_`, path.join(dir, `${name}.rcv`)]
}


//listFolder, 附屬資料夾內屬Word寫出者之檔名(不含子資料夾); 資料夾不存在(或該名稱不是資料夾)回null, 其他原因讀不到即拋錯
function listFolder(fd) {
    try {
        return fs.readdirSync(fd, { withFileTypes: true }).filter((d) => !d.isDirectory() && (reImage.test(d.name) || reWordTemp.test(d.name))).map((d) => d.name)
    }
    catch (err) {
        if (err.code === 'ENOENT' || err.code === 'ENOTDIR') {
            return null
        }
        throw err
    }
}


//backupOutput, 保全既有之輸出(R-CONVERT-WRITE-02), 內部函數(不入JSDoc): 於轉檔前呼叫, 將fpOut, 其同夾之另存用檔(見getWorkFiles), 與其附屬資料夾內可能被Word覆寫之檔(只限image001.jpg之類)複製至fpOut同夾內本次專屬之暫存夾, 沒有既有輸出者不建暫存夾
//  回傳{ msg, stamp, clear, restore }: msg非''者為無法保全之說明字串(此時不得轉檔); stamp為fpOut於轉檔前之狀態戳, 不存在為'';
//    clear(), 轉檔成功後呼叫, 刪除暫存夾; restore(), 轉檔失敗後呼叫, 還原後刪除暫存夾, 回傳須附於失敗訊息之說明(全部還原者為'')
//  還原: 狀態戳已變之舊檔放回, 本次才出現者刪除(fpOut, 其同夾之另存用檔, 附屬資料夾內之image001.jpg之類與Word之暫存檔, 已空之附屬資料夾); 其餘既有之檔(使用者自放者)一律不讀不動
//  why: 由Word直接寫至fpOut, 不經另一資料夾再移入: Word依存檔位置改寫文件內之相對超連結(實測, 自多一層之暫存夾移出者連結會失效)
function backupOutput(fpOut) {
    let fdOut = path.dirname(fpOut)
    let fdBackup = path.join(fdOut, `~${genID(6)}`)
    let fds = []
    let fpsWork = []

    //olds, 轉檔前既有者, 鍵為小寫之路徑; fpBackup為''者未備份, 不需還原
    let olds = new Map()
    let fdsOld = new Set()
    let hasBackup = false

    //clear, 被占用者有上限重試, 仍刪不掉者留於該處, 不改變本次之結果
    let clear = () => {
        if (hasBackup) {
            fsDeleteFolderSafe(fdBackup, { retries })
        }
    }

    let stamp = getFileStamp(fpOut)
    try {

        //fpOld, 既有之fpOut, 檔名取磁碟上所記者: 還原為改名放回, 以fpOut之寫法(大小寫不同, 8.3短名)放回者會改掉原檔名
        let fpOld = stamp === '' ? fpOut : path.join(fdOut, path.basename(fs.realpathSync.native(fpOut)))
        let names = [...new Set([fpOut, fpOld].map((fp) => path.parse(fp).name.toLowerCase()))]
        fds = names.flatMap((name) => folderSuffixes.map((v) => path.join(fdOut, `${name}${v}`)))
        fpsWork = [...new Set([fpOut, fpOld].flatMap(getWorkFiles))]

        let fps = [...(stamp === '' ? [] : [fpOld]), ...fpsWork.filter((fp) => getFileStamp(fp) !== '')]
        for (let fd of fds) {
            let fns = listFolder(fd)
            if (fns !== null) {
                fdsOld.add(fd)
                fps.push(...fns.map((v) => path.join(fd, v)))
            }
        }
        for (let fp of fps) {
            let old = { fp, fpBackup: '' }
            olds.set(fp.toLowerCase(), old)
            if (reWordTemp.test(path.basename(fp)) && fp !== fpOld) {
                continue //他人使用中之暫存檔: 只記其已存在, 不備份
            }
            if (!hasBackup) {
                fs.mkdirSync(fdBackup) //已有同名者拋錯: 只使用與清除本次所建者
                hasBackup = true
            }
            old.stamp = getFileStamp(fp)
            old.fpBackup = path.join(fdBackup, path.relative(fdOut, fp))
            chkFsResult(fsCopyFileSafe(fp, old.fpBackup, { retries }), 'can not copy')
            if (old.stamp === null) {
                throw new Error('can not read the state')
            }
        }
    }
    catch (err) {
        clear()
        return { msg: `failed to back up the previous output files (code ${get(err, 'code', 'UNKNOWN')})` }
    }

    let restore = () => {
        let nLost = 0
        let nLeft = 0

        for (let { fp, stamp, fpBackup } of olds.values()) {
            if (fpBackup !== '' && getFileStamp(fp) !== stamp && fsRenameFileSafe(fpBackup, fp, { overwrite: true, retries }).error) {
                nLost++
            }
        }

        let del = (fp) => {
            if (fsDeleteFileSafe(fp, { retries }).error) {
                nLeft++
            }
        }
        if (stamp === '') {
            del(fpOut)
        }
        for (let fp of fpsWork.filter((v) => !olds.has(v.toLowerCase()))) {
            del(fp)
        }
        for (let fd of fds) {
            let fns = []
            try {
                fns = listFolder(fd) || []
            }
            catch (err) {
                nLeft++
            }
            for (let fp of fns.map((v) => path.join(fd, v)).filter((v) => !olds.has(v.toLowerCase()))) {
                del(fp)
            }
            if (!fdsOld.has(fd)) {
                try {
                    fs.rmdirSync(fd)
                }
                catch (err) {
                    //不存在, 或內有非本次寫出之檔
                }
            }
        }

        if (nLost === 0) {
            clear()
        }
        return `${nLost > 0 ? `; ${nLost} previous output file(s) can not be restored and are kept in the folder ${path.basename(fdBackup)} beside fpOut` : ''}${nLeft > 0 ? `; ${nLeft} file(s) written by this conversion can not be removed` : ''}`
    }

    return { msg: '', stamp, clear, restore }
}


export default backupOutput
