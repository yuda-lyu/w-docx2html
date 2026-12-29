import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import { spawnSync } from 'child_process'


//替身轉檔器(測試用, 不需Word): 以Windows內建之.NET Framework C#編譯器產生一支docx2html.exe替身, 配合模擬安裝夾(只含src/*.mjs, bin/manifest.json, package.json;
//  清單之sha256與大小改為替身者)與本機鏡像, 使WDocx2html()走完整之真實流程(經ensureBins校驗取得執行檔, 實際起行程, 實際寫出檔案)
//  行為同srcPython/docx2html.py之介面: 單一引數為base64之JSON({ fpIn, fpOut, execFontGrow }), 讀fpIn之文字後於fpOut寫出`<html>FAKE <fpIn之內容></html>`,
//  fpOut無副檔名時另存為`<fpOut>.htm`(同Word之SaveAs2); stdout印'success'或'error: <訊息>', 離開碼為0; fpIn之內容以`FAKE-FAIL`起首者印'error: fake failure'而不寫出;
//  以`FAKE-EXIT <碼>`起首者於stderr印一段含路徑之traceback並以該碼結束(模擬轉檔器自身崩潰); 以`FAKE-SLOW <毫秒>`起首者持有佔用標記期間等待該時間; 以`FAKE-UNTIL <路徑>`起首者等到該路徑存在才寫出(逾20秒印error);
//  寫出期間於`<fpOut去副檔名>.busy`建立佔用標記(已存在即失敗, 印error), 結束即刪除: 兩次執行同時寫入同一主檔名者必有一方失敗, 供驗證是否依序執行
//  收到之JSON附加於exe旁之runs.log(一行一次; 同時執行者可能正在寫入, 故遇占用即重試, 至多約2秒)
//  注意: 替身一律直接寫出(不像Word於fpOut與開啟中之fpIn為同一檔時自行拒絕), 故「入口檢測是否攔下」以替身0次執行與fpIn位元不變驗, 「現行exe+Word是否毀fpIn」須以真Word實測
let csSource = `
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

class FakeDocx2html {
    static void AppendLog(string fp, string line) {
        for (int i = 0; ; i++) {
            try { File.AppendAllText(fp, line, new UTF8Encoding(false)); return; }
            catch (IOException) { if (i >= 200) { throw; } Thread.Sleep(10); }
        }
    }

    static int Main(string[] args) {
        try {
            if (args.Length != 1) { Console.WriteLine("error: invalid length of argv"); return 0; }
            string json = Encoding.UTF8.GetString(Convert.FromBase64String(args[0]));
            AppendLog(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "..", "runs.log"), json + "\\n");
            var o = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(json);
            string fpIn = (string)o["fpIn"];
            string fpOut = (string)o["fpOut"];
            string text = File.ReadAllText(fpIn);
            if (text.StartsWith("FAKE-FAIL")) { Console.WriteLine("error: fake failure"); return 0; }
            if (text.StartsWith("FAKE-EXIT ")) {
                Console.Error.WriteLine("Traceback (most recent call last): File C:/SECRET-TEMP/_MEI1/docx2html.py, line 263, in run; UnicodeEncodeError: fake");
                return int.Parse(text.Substring(10));
            }
            string fp = Path.HasExtension(fpOut) ? fpOut : fpOut + ".htm";
            using (new FileStream(Path.ChangeExtension(fpOut, ".busy"), FileMode.CreateNew, FileAccess.Write, FileShare.None, 16, FileOptions.DeleteOnClose)) {
                if (text.StartsWith("FAKE-SLOW ")) { Thread.Sleep(int.Parse(text.Substring(10))); }
                if (text.StartsWith("FAKE-UNTIL ")) {
                    DateTime end = DateTime.UtcNow.AddSeconds(20);
                    while (!File.Exists(text.Substring(11))) {
                        if (DateTime.UtcNow > end) { Console.WriteLine("error: fake wait timed out"); return 0; }
                        Thread.Sleep(20);
                    }
                }
                File.WriteAllText(fp, "<html>FAKE " + text + "</html>", new UTF8Encoding(false));
            }
            Console.WriteLine("success");
        }
        catch (Exception ex) {
            Console.WriteLine("error: " + ex.GetType().Name);
        }
        return 0;
    }
}
`


let fpCsc = path.join(process.env.windir || 'C:\\Windows', 'Microsoft.NET', 'Framework64', 'v4.0.30319', 'csc.exe')


//buildFakePkg, 於fdRoot內建立: 替身exe, 本機鏡像, 模擬安裝夾pkg/(src/*.mjs取自呼叫當下工作目錄之套件)
//  回傳{ fpModule(模擬安裝夾之src/WDocx2html.mjs), env(使ensureBins自鏡像取得), fdCache, runs(), reset() }; 編不出替身即拋錯(測試失敗, 不略過)
//  runs.log位於fdRoot(替身exe執行於快取<fdCache>/<pkg>/<sha256>/內, 往上三層即fdRoot), runs()回傳各次收到之輸入物件
//  fdSrc可指定來源夾(預設'src'), 供以改前之src跑同一組測試
function buildFakePkg(fdRoot, fdSrc = 'src') {
    let fdBuild = path.join(fdRoot, 'build')
    fs.mkdirSync(fdBuild, { recursive: true })
    let fpCs = path.join(fdBuild, 'fake-docx2html.cs')
    let fpExe = path.join(fdBuild, 'docx2html.exe')
    fs.writeFileSync(fpCs, csSource, 'utf8')
    let r = spawnSync(fpCsc, ['/nologo', '/target:exe', '/r:System.Web.Extensions.dll', `/out:${fpExe}`, fpCs], { windowsHide: true, encoding: 'utf8', timeout: 60000 })
    if (r.status !== 0 || !fs.existsSync(fpExe)) {
        throw new Error(`can not compile the fake docx2html: status=${r.status} ${r.error ? r.error.message : ''} ${r.stdout || ''}${r.stderr || ''}`)
    }
    let bytes = fs.readFileSync(fpExe)
    let sha256 = crypto.createHash('sha256').update(bytes).digest('hex')

    let manifest = JSON.parse(fs.readFileSync('bin/manifest.json', 'utf8'))
    manifest.files[0].sha256 = sha256
    manifest.files[0].size = bytes.length

    let fdPkg = path.join(fdRoot, 'pkg')
    fs.mkdirSync(path.join(fdPkg, 'src'), { recursive: true })
    fs.mkdirSync(path.join(fdPkg, 'bin'), { recursive: true })
    for (let fn of fs.readdirSync(fdSrc).filter((v) => v.endsWith('.mjs'))) {
        fs.copyFileSync(path.join(fdSrc, fn), path.join(fdPkg, 'src', fn))
    }
    fs.writeFileSync(path.join(fdPkg, 'bin', 'manifest.json'), JSON.stringify(manifest, null, 2), 'utf8')
    fs.copyFileSync('package.json', path.join(fdPkg, 'package.json'))

    let fdMirror = path.join(fdRoot, 'mirror')
    fs.mkdirSync(path.join(fdMirror, manifest.pkg, sha256), { recursive: true })
    fs.copyFileSync(fpExe, path.join(fdMirror, manifest.pkg, sha256, manifest.files[0].name))

    let fdCache = path.join(fdRoot, 'cache')
    let fpLog = path.join(fdRoot, 'runs.log')
    return {
        fpModule: path.join(fdPkg, 'src', 'WDocx2html.mjs'),
        env: { W_BIN_MIRROR: fdMirror, W_BIN_CACHE: fdCache, W_BIN_OFFLINE: '1' },
        fdCache,
        runs: () => {
            if (!fs.existsSync(fpLog)) {
                return []
            }
            return fs.readFileSync(fpLog, 'utf8').split('\n').filter((v) => v !== '').map((v) => JSON.parse(v))
        },
        reset: () => {
            fs.rmSync(fpLog, { force: true })
        },
    }
}


export { buildFakePkg }
