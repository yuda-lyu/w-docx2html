import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import assert from 'assert'
import { pathToFileURL } from 'url'
import { execFileSync } from 'child_process'
import execProcess from 'wsemi/src/execProcess.mjs'
import { buildFakePkg } from './tools/fakeDocx2html.mjs'


//不需Word之入口檢測與輸出檢查測試(帳本R-INPUT, R-CONVERT-WRITE-01, R-CONVERT-RESULT-01規則4; 時限, 結果之解讀與既有輸出之保全見unit-WDocx2htmlRun.test.mjs): 以test/tools/fakeDocx2html.mjs之替身docx2html.exe走完整真實流程(經ensureBins取得, 實際起行程與寫出)
//  入口檢測之斷言以四項佐證[先於任何副作用]: reject值為固定訊息(不含傳入之值), 工作夾內容(含是否新建資料夾)不變(fpIn位元不變), 替身執行次數為0, 執行檔快取夾未建立(未走到ensureBins)
//  全部寫入目標皆在工作夾內(含應被拒者: 變異放行時亦只寫在夾具內)
//  替身一律直接寫出, 不像Word於輸出與開啟中之輸入為同一檔時自行拒絕; 現行exe與Word之實際行為見WDocx2html.test.mjs之真Word案
function isWindows() {
    return process.platform === 'win32'
}


let sha = (fp) => crypto.createHash('sha256').update(fs.readFileSync(fp)).digest('hex')


//snapshot, 遞迴列出fd內各項: 相對路徑與型別(檔案附雜湊); 連結不跟隨
let snapshot = (fd, base = fd) => {
    let rs = []
    for (let d of fs.readdirSync(fd, { withFileTypes: true })) {
        let fp = path.join(fd, d.name)
        let rel = path.relative(base, fp)
        if (d.isSymbolicLink()) {
            rs.push(`${rel} <link>`)
        }
        else if (d.isDirectory()) {
            rs.push(`${rel}\\`)
            rs.push(...snapshot(fp, base))
        }
        else {
            rs.push(`${rel} ${sha(fp)}`)
        }
    }
    return rs.sort()
}


//uncOf, 本機路徑之管理分享寫法(\\<host>\C$\...)
let uncOf = (p, host = 'localhost') => `\\\\${host}\\${p[0]}$${p.slice(2)}`


//shortNameOf, 以FileSystemObject取8.3短路徑(輸出UTF-8, 免字碼頁使路徑成亂碼); 取不到回''
//  how為'GetFile'(檔案)或'GetFolder'(資料夾)
let shortNameOf = (fp, how = 'GetFile') => {
    let ps = `[Console]::OutputEncoding=[Text.Encoding]::UTF8; [Console]::Out.Write((New-Object -ComObject Scripting.FileSystemObject).${how}($env:W_FP).ShortPath)`
    try {
        return execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(ps, 'utf16le').toString('base64')], { encoding: 'utf8', windowsHide: true, env: { ...process.env, W_FP: fp }, stdio: ['ignore', 'pipe', 'ignore'] }).trim()
    }
    catch (err) {
        return ''
    }
}


describe('WDocx2html input checks and output file (without Word)', function() {
    this.timeout(60000)

    //check
    if (!isWindows()) {
        return
    }

    let fdt = path.resolve('./test/_tmp/WDocx2html-input')
    let fdWork = path.join(fdt, 'work') //放輸入與輸出
    let fdIn = path.join(fdWork, 'in')
    let fpIn = path.join(fdIn, 'InDoc.docx')
    let content = 'user document content'
    let htmlOf = (text = content) => `<html>FAKE ${text}</html>`
    let prefix = '[E_CONVERT_FAILED] '

    let fake = null
    let WDocx2html = null
    //importSrc, 動態匯入模擬安裝夾內之src模組(案內才取: 改前之src無所用之匯出時, 只使該案以載入失敗呈現, 不使整檔before失敗)
    let importSrc = async (name) => import(pathToFileURL(path.join(path.dirname(fake.fpModule), name)).href)
    let keys = ['W_BIN_CACHE', 'W_BIN_MIRROR', 'W_BIN_OFFLINE']
    let saved = {}
    let junctions = []

    let msgSame = 'invalid fpOut: must not be fpIn or a path under it'
    let msgForm = 'invalid fpOut: must be a file path'
    let msgNotFile = 'invalid fpOut: must be a file or not exist'
    let msgName = 'invalid fpOut: must not contain a name that is reserved on Windows or ends with a dot or space'
    let msgExt = 'invalid fpOut: must have a file name extension'
    let msgWell = 'invalid fpIn: must be a well-formed string without lone surrogates'
    let msgLone = 'invalid fpOut: must not contain a lone surrogate'
    let msgLong = 'invalid fpIn, fpOut: must be shorter (command line limit)'

    //call, 呼叫WDocx2html並回傳{ ok, v }, 不拋錯; cwd有給時只在呼叫當下切換工作目錄(其後立即還原, 驗路徑於呼叫當下固定)
    let call = async (a, b, o, cwd = null) => {
        let old = process.cwd()
        if (cwd !== null) {
            process.chdir(cwd)
        }
        let p
        try {
            p = WDocx2html(a, b, o)
        }
        finally {
            process.chdir(old)
        }
        return await p.then((v) => ({ ok: true, v })).catch((e) => ({ ok: false, v: e }))
    }

    //assertRejectedAtEntry, 規格R-INPUT-01: reject固定訊息字串且無任何副作用
    let assertRejectedAtEntry = (r, msg, before, label = '') => {
        assert.strict.equal(r.ok, false, `${label} resolved [${r.v}]`)
        assert.strict.equal(r.v, msg, `${label} ${String(r.v)}`)
        assert.strict.deepStrictEqual(snapshot(fdWork), before, `${label} the work folder was changed`)
        assert.strict.equal(fake.runs().length, 0, `${label} the converter was started`)
        assert.strict.equal(fs.existsSync(fake.fdCache), false, `${label} the executable was fetched`)
    }

    let mkIn = (fp, text = content) => {
        fs.mkdirSync(path.dirname(fp), { recursive: true })
        fs.writeFileSync(fp, text)
        return fp
    }

    //withStat, fun(同步)執行期間以f代替內建fs之statSync(wsemi之fsIsSameFile固定用內建fs), 其後還原
    let withStat = (f, fun) => {
        let org = fs.statSync
        fs.statSync = f
        try {
            return fun()
        }
        finally {
            fs.statSync = org
        }
    }

    let junction = (target, link) => {
        fs.symlinkSync(target, link, 'junction')
        junctions.push(link)
        return link
    }

    let removeJunctions = () => {
        for (let p of junctions.splice(0)) {
            if (fs.existsSync(p)) {
                fs.rmdirSync(p) //先拆junction再遞迴刪除
            }
        }
    }

    before(async function() {
        fs.rmSync(fdt, { recursive: true, force: true })
        fake = buildFakePkg(fdt)
        for (let k of keys) {
            saved[k] = process.env[k]
            process.env[k] = fake.env[k]
        }
        WDocx2html = (await import(pathToFileURL(fake.fpModule).href)).default
    })

    after(function() {
        for (let k of keys) {
            if (saved[k] === undefined) {
                delete process.env[k]
            }
            else {
                process.env[k] = saved[k]
            }
        }
        removeJunctions()
        fs.rmSync(fdt, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    beforeEach(function() {
        removeJunctions()
        fs.rmSync(fdWork, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        fs.rmSync(fake.fdCache, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        mkIn(fpIn)
        fake.reset()
    })

    describe('argument forms and messages (R-INPUT-01, R-INPUT-03)', function() {

        it('rejects fpIn forms with fixed messages that do not echo the value', async function() {
            let fpOut = path.join(fdWork, 'out', 'o.html')
            let cases = [
                [undefined, 'invalid fpIn: must be a non-empty string'],
                [null, 'invalid fpIn: must be a non-empty string'],
                ['', 'invalid fpIn: must be a non-empty string'],
                [123, 'invalid fpIn: must be a non-empty string'],
                ['   ', 'invalid fpIn: must be a non-blank string'],
                ['a\0b', 'invalid fpIn: must not contain a NUL character'],
                [path.join(fdWork, 'SECRET-name.docx'), 'invalid fpIn: must be an existing file'],
                [fdIn, 'invalid fpIn: must be an existing file'],
            ]
            for (let [v, msg] of cases) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(v, fpOut, {}), msg, before, JSON.stringify(v))
            }
        })

        it('rejects an fpOut that is missing, empty, blank or not a string, without echoing the value', async function() {
            let cases = [
                [undefined, 'invalid fpOut: must be a non-empty string'],
                [null, 'invalid fpOut: must be a non-empty string'],
                ['', 'invalid fpOut: must be a non-empty string'],
                [1, 'invalid fpOut: must be a non-empty string'],
                [{ SECRET: 1 }, 'invalid fpOut: must be a non-empty string'],
                ['  ', 'invalid fpOut: must be a non-blank string'],
                ['　', 'invalid fpOut: must be a non-blank string'],
                ['o\0.html', 'invalid fpOut: must not contain a NUL character'],
            ]
            let cwd = process.cwd()
            process.chdir(fdWork) //相對寫法之案解析後亦落在夾具內(修前版或變異放行時不致寫進套件根)
            try {
                for (let [v, msg] of cases) {
                    let before = snapshot(fdWork)
                    assertRejectedAtEntry(await call(fpIn, v, {}), msg, before, JSON.stringify(v))
                }
            }
            finally {
                process.chdir(cwd)
            }
        })

        it('rejects an fpOut that is not a writable file path (names that Windows rewrites or reserves, device namespaces, a folder-like ending)', async function() {
            let base = path.join(fdWork, 'out', 'o.html')
            let values = [
                `${base}\\`,
                `${base}/`,
                `${fdWork}\\.`, //'.', '..'之案一律使解析結果落在本測試夾具內(修前版或變異不致對夾具外動作)
                `${fdWork}\\sub\\..`,
                `${base}.`,
                `${base} `,
                `${fpIn}.`, //Win32會去尾端點而指向fpIn之寫法
                `${fpIn}::$DATA`, //fpIn之預設資料流
                `${base}::$DATA`,
                path.join(fdWork, 'nul.html'),
                path.join(fdWork, 'CON'),
                path.join(fdWork, 'o<x.html'),
                `\\\\.\\${fpIn}`, //裝置命名空間寫法之fpIn
                `//./${base.replace(/\\/g, '/')}`,
                '\\\\?\\Volume{00000000-0000-0000-0000-000000000000}\\o.html', //不存在之磁碟區, 非磁碟亦非UNC之寫法
            ]
            let cwd = process.cwd()
            process.chdir(fdWork)
            try {
                for (let v of values) {
                    let before = snapshot(fdWork)
                    assertRejectedAtEntry(await call(fpIn, v, {}), msgForm, before, JSON.stringify(v.replace(fdWork, '<work>')))
                }
            }
            finally {
                process.chdir(cwd)
            }
        })

        it('rejects an fpOut under a folder whose name Windows reserves or rewrites, at any level and before any side effect', async function() {
            let values = []
            for (let seg of ['nul', 'CON', 'com1', 'sub.', 'sub ', 'Acme Inc.']) {
                values.push(`${fdWork}\\${seg}\\o.html`, `${fdWork}\\${seg}\\deep\\o.html`, `${fdWork}\\a\\${seg}\\o.html`)
            }
            for (let v of values) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, v, {}), msgName, before, JSON.stringify(v.replace(fdWork, '<work>')))
            }
        })

        it('rejects an fpOut that is a named pipe of a host, a root, or a namespace inside a namespace', async function() {
            let values = [
                '\\\\localhost\\pipe\\o.html',
                '//localhost/pipe/o.html',
                '\\\\?\\UNC\\localhost\\pipe\\o.html',
                '\\\\?\\UNC\\.\\share\\o.html',
                `\\\\?\\UNC\\?\\${path.join(fdWork, 'o.html')}`,
                '\\\\localhost\\share.html',
                'C:\\',
            ]
            for (let v of values) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, v, {}), msgForm, before, JSON.stringify(v))
            }
        })

        it('rejects an fpOut without a file name extension (Word would write "<fpOut>.htm"), also when a file of that name exists', async function() {
            fs.writeFileSync(path.join(fdWork, 'old-noext'), 'OLD OUTPUT')
            for (let name of ['noext', 'old-noext', '.html', '.abc', path.join('v1.2', 'noext')]) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, path.join(fdWork, name), {}), msgExt, before, name)
            }
        })

        it('rejects a lone surrogate anywhere in fpIn or fpOut, and accepts well-formed characters outside the system code page', async function() {
            let lone = 'bad\uD800'
            let cases = [
                [path.join(fdIn, `${lone}.docx`), path.join(fdWork, 'o.html'), msgWell],
                [path.join(fdWork, lone, 'in.docx'), path.join(fdWork, 'o.html'), msgWell],
                [fpIn, path.join(fdWork, `${lone}.html`), msgLone],
                [fpIn, path.join(fdWork, lone, 'o.html'), msgLone],
                [fpIn, path.join(fdWork, '\uDC00x', 'deep', 'o.html'), msgLone],
            ]
            mkIn(path.join(fdIn, `${lone}.docx`)) //Node以U+FFFD建立, 以原字串仍讀得到: 存在與否之檢查擋不下
            for (let [a, b, msg] of cases) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(a, b, {}), msg, before, JSON.stringify([a, b]).replaceAll(JSON.stringify(fdWork).slice(1, -1), '<work>'))
            }

            let fpUni = mkIn(path.join(fdIn, '测试📄.docx'))
            let fpOut = path.join(fdWork, '輸出📄', '测试.html')
            let r = await call(fpUni, fpOut, {})
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), htmlOf())
        })

        it('rejects paths whose encoded argument exceeds 30000 characters, and accepts exactly 30000', async function() {
            let chkInput = (await importSrc('chkInput.mjs')).default
            let lenOf = (fpOut) => Buffer.from(JSON.stringify({ fpIn, fpOut, execFontGrow: 0, timeLimit: 1800000 }), 'utf8').toString('base64').length

            //outOf, 使引數之JSON恰為nBytes位元組之fpOut: 各段200字元, 末段補足
            let outOf = (nBytes) => {
                let fd = fdWork
                let sizeOf = (p) => Buffer.byteLength(JSON.stringify({ fpIn, fpOut: p, execFontGrow: 0, timeLimit: 1800000 }), 'utf8')
                while (nBytes - sizeOf(`${fd}\\.html`) > 210) {
                    fd = `${fd}\\${'a'.repeat(200)}`
                }
                return `${fd}\\${'b'.repeat(nBytes - sizeOf(`${fd}\\.html`))}.html`
            }
            let fpMax = outOf(22500)
            let fpOver = outOf(22501)
            assert.strict.deepStrictEqual([lenOf(fpMax), lenOf(fpOver)], [30000, 30004]) //前提
            assert.strict.equal(chkInput(fpIn, fpMax, {}).err, '')
            assert.strict.equal(chkInput(fpIn, fpOver, {}).err, msgLong)

            let before = snapshot(fdWork)
            assertRejectedAtEntry(await call(fpIn, fpOver, {}), msgLong, before, 'over the limit')
        })

        it('rejects an fpOut that already exists as a folder or a junction to a folder, and leaves it untouched', async function() {
            let fdOut = path.join(fdWork, 'out-is-folder.html')
            fs.mkdirSync(fdOut)
            let fdReal = path.join(fdWork, 'junc-target')
            fs.mkdirSync(fdReal)
            let fdJunc = junction(fdReal, path.join(fdWork, 'junc.html'))
            for (let p of [fdOut, fdJunc]) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, p, {}), msgNotFile, before, p)
            }
            assert.strict.deepStrictEqual(fs.readdirSync(fdOut), [])
            assert.strict.deepStrictEqual(fs.readdirSync(fdReal), [])
        })

        it('accepts usable file paths: nested and missing folders, a relative path, an existing output, any extension and a junction as the parent folder', async function() {
            let fdCwd = path.join(fdWork, 'cwd')
            let fdReal = path.join(fdWork, 'real')
            fs.mkdirSync(fdCwd)
            fs.mkdirSync(fdReal)
            let fdJct = junction(fdReal, path.join(fdWork, 'jct'))
            fs.writeFileSync(path.join(fdWork, 'old.html'), 'OLD OUTPUT')
            let cases = [
                { fpOut: path.join(fdWork, 'new', 'deep', 'o.html'), expect: path.join(fdWork, 'new', 'deep', 'o.html') },
                { fpOut: 'rel/o.html', expect: path.join(fdCwd, 'rel', 'o.html'), cwd: fdCwd },
                { fpOut: path.join(fdWork, 'old.html'), expect: path.join(fdWork, 'old.html') },
                { fpOut: path.join(fdWork, 'o.htm'), expect: path.join(fdWork, 'o.htm') },
                { fpOut: path.join(fdWork, 'o.txt'), expect: path.join(fdWork, 'o.txt') },
                { fpOut: path.join(fdWork, 'v1.2 report'), expect: path.join(fdWork, 'v1.2 report') }, //檔名內有點即有副檔名(Word照原名寫出)
                { fpOut: path.join(fdWork, 'nul.txt', 'o.html'), expect: path.join(fdWork, 'nul.txt', 'o.html') }, //上層資料夾為帶副檔名之保留裝置名: 不拒(只拒不帶副檔名者)
                { fpOut: path.join(fdWork, 'a', 'CON.dir', 'b', 'o.html'), expect: path.join(fdWork, 'a', 'CON.dir', 'b', 'o.html') },
                { fpOut: path.join(fdJct, 'o.html'), expect: path.join(fdReal, 'o.html') }, //上層資料夾為junction: 已是資料夾者不重建
            ]
            for (let c of cases) {
                fake.reset()
                let r = await call(fpIn, c.fpOut, {}, c.cwd || null)
                assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], `${c.fpOut} ${String(r.v)}`)
                assert.strict.equal(fs.readFileSync(c.expect, 'utf8'), htmlOf(), c.fpOut)
            }
            assert.strict.equal(fs.readFileSync(fpIn, 'utf8'), content)
        })

        it('hands the converter absolute paths fixed at call time', async function() {
            let fdCwd = path.join(fdWork, 'cwd')
            fs.mkdirSync(fdCwd)
            mkIn(path.join(fdCwd, 'rel.docx'))
            let r = await call('rel.docx', 'out/o.html', {}, fdCwd)
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
            assert.strict.equal(fake.runs()[0].fpIn, path.join(fdCwd, 'rel.docx'))
            assert.strict.equal(fake.runs()[0].fpOut, path.join(fdCwd, 'out', 'o.html'))
        })

    })

    describe('fpOut must not be fpIn (R-INPUT-02)', function() {

        //assertAlias, a為fpIn之寫法, b為fpOut之寫法(同一檔): 入口即拒(固定訊息), 無副作用, fpIn位元不變, 所在夾之項目不增不減
        let assertAlias = async (a, b, label, cwd = null) => {
            let before = snapshot(fdWork)
            let shaIn = sha(fpIn)
            let r = await call(a, b, {}, cwd)
            assert.strict.equal(sha(fpIn), shaIn, `${label} fpIn was changed`)
            assertRejectedAtEntry(r, msgSame, before, label)
        }

        it('rejects every spelling of the same path (case, slashes, ".", "..", relative, namespaced "\\\\?\\") before any side effect, and fpIn keeps its bytes', async function() {
            let rel = path.relative(process.cwd(), fpIn)
            let cases = [
                { name: 'the same string', a: fpIn, b: fpIn },
                { name: 'another letter case (basename)', a: fpIn, b: path.join(fdIn, 'INDOC.DOCX') },
                { name: 'another letter case (whole path)', a: fpIn, b: fpIn.toUpperCase() },
                { name: 'forward slashes', a: fpIn, b: fpIn.replace(/\\/g, '/') },
                { name: 'a ".." segment', a: fpIn, b: `${fdIn}\\..\\in\\InDoc.docx` },
                { name: 'a "." segment', a: fpIn, b: `${fdIn}\\.\\InDoc.docx` },
                { name: 'relative fpOut, absolute fpIn', a: fpIn, b: rel },
                { name: 'relative fpIn, absolute fpOut', a: rel, b: fpIn },
                { name: '"./" prefixed relative fpOut', a: fpIn, b: `./${rel.replace(/\\/g, '/')}` },
                { name: 'namespaced "\\\\?\\" fpOut', a: fpIn, b: `\\\\?\\${fpIn}` },
                { name: 'namespaced "\\\\?\\" fpIn', a: `\\\\?\\${fpIn}`, b: fpIn },
            ]
            for (let c of cases) {
                await assertAlias(c.a, c.b, c.name)
            }
        })

        it('rejects a path under fpIn, in the same spellings (the path does not exist, so only the path strings can tell)', async function() {
            let rel = path.relative(process.cwd(), fpIn)
            let under = [
                { name: 'plain', b: path.join(fpIn, 'x.html') },
                { name: 'another letter case', b: path.join(fpIn.toUpperCase(), 'x.html') },
                { name: 'forward slashes', b: `${fpIn.replace(/\\/g, '/')}/x.html` },
                { name: 'relative', b: `${rel}\\x.html` },
                { name: 'namespaced', b: `\\\\?\\${fpIn}\\x.html` },
            ]
            for (let c of under) {
                await assertAlias(fpIn, c.b, c.name)
            }
        })

        it('does not reject a different file in the same folder, nor a name that only starts with the input name', async function() {
            for (let name of ['InDoc.html', 'InDoc.docx.html', 'InDoc.docx2.html']) {
                let fpOut = path.join(fdIn, name)
                let r = await call(fpIn, fpOut, {})
                assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], `${name} ${String(r.v)}`)
                assert.strict.equal(fs.readFileSync(fpIn, 'utf8'), content)
            }
        })

        it('chkInput with replaced file identities: a file system that gives no ino leaves the path strings as the only guard, and a missing fpOut is never taken for fpIn', async function() {
            let chkInput = (await importSrc('chkInput.mjs')).default
            let noIno = () => ({ dev: 7n, ino: 0n }) //檔案系統不提供ino: 身分層不判
            let rel = path.relative(process.cwd(), fpIn)
            for (let b of [fpIn, fpIn.toUpperCase(), rel, `\\\\?\\${fpIn}`, `${fpIn}\\x.html`]) {
                assert.strict.equal(withStat(noIno, () => chkInput(fpIn, b, {})).err, msgSame, b) //字串層單獨擋(含includeSelf: fpOut即fpIn)
            }

            //fpOut不存在(無身分)不得與fpIn相等而誤拒: 正常轉檔不可因此全失效
            let fpOut = path.join(fdWork, 'out', 'o.html')
            for (let f of [noIno, fs.statSync]) {
                let { b64Input, ...rr } = withStat(f, () => chkInput(fpIn, fpOut, {}))
                assert.strict.deepStrictEqual(rr, { err: '', fpOut, timeout: 1800000 })
                assert.strict.deepStrictEqual(JSON.parse(Buffer.from(b64Input, 'base64').toString('utf8')), { fpIn, fpOut, execFontGrow: 0, timeLimit: 1800000 }) //交轉檔器者與回傳值一致
            }
        })

        it('chkInput compares dev and ino of the followed files, as bigint: the same pair is the same file, any difference, no ino or an unreadable state is not', async function() {
            let chkInput = (await importSrc('chkInput.mjs')).default
            let fpOther = mkIn(path.join(fdIn, 'other.html'), 'x')
            let boom = () => {
                throw Object.assign(new Error('EPERM: fake'), { code: 'EPERM' })
            }
            let judge = (a, b) => withStat((p, o) => {
                assert.strict.equal(o && o.bigint, true) //ino可大於安全整數, 以一般數值取者相鄰二檔會相同
                let v = String(p).endsWith('other.html') ? b : a
                return v === null ? boom() : v
            }, () => chkInput(fpIn, fpOther, {}).err)
            assert.strict.equal(judge({ dev: 7n, ino: 5n }, { dev: 7n, ino: 5n }), msgSame)
            for (let [a, b] of [
                [{ dev: 7n, ino: 5n }, { dev: 7n, ino: 6n }],
                [{ dev: 7n, ino: 5n }, { dev: 8n, ino: 5n }], //不同磁碟區
                [{ dev: 7n, ino: 9007199254740992n }, { dev: 7n, ino: 9007199254740993n }],
                [{ dev: 7n, ino: 0n }, { dev: 7n, ino: 0n }],
                [null, { dev: 7n, ino: 5n }],
                [{ dev: 7n, ino: 5n }, null],
                [null, null],
            ]) {
                assert.strict.equal(judge(a, b), '')
            }
        })

        describe('fpOut that already exists as another name of fpIn is rejected by file identity', function() {

            //withJunction, 夾具之junction置於fdWork下, 用畢由beforeEach拆除
            it('rejects fpOut or fpIn spelled as a UNC administrative share (by name and by address)', async function() {
                if (!fs.existsSync(uncOf(fpIn))) {
                    this.skip() //本機之管理分享不可達(非管理者帳號等)
                }
                await assertAlias(fpIn, uncOf(fpIn), 'unc fpOut by name')
                await assertAlias(fpIn, uncOf(fpIn, '127.0.0.1'), 'unc fpOut by address')
                await assertAlias(uncOf(fpIn), fpIn, 'unc fpIn')
                await assertAlias(uncOf(fpIn), uncOf(fpIn, '127.0.0.1'), 'unc both')
            })

            it('rejects fpOut or fpIn given by the 8.3 short name of fpIn', async function() {
                let short = path.basename(shortNameOf(fpIn))
                if (short === '' || short.toLowerCase() === 'indoc.docx' || !fs.existsSync(path.join(fdIn, short))) {
                    this.skip() //磁碟區未產生8.3短名
                }
                await assertAlias(fpIn, path.join(fdIn, short), `fpOut ${short}`)
                await assertAlias(path.join(fdIn, short), fpIn, `fpIn ${short}`)
            })

            it('rejects fpOut given through the 8.3 short name of the folder of fpIn', async function() {
                let shortDir = shortNameOf(fdIn, 'GetFolder')
                if (shortDir === '' || shortDir.toLowerCase() === fdIn.toLowerCase() || !fs.existsSync(path.join(shortDir, 'InDoc.docx'))) {
                    this.skip() //磁碟區未產生8.3短名
                }
                await assertAlias(fpIn, path.join(shortDir, 'InDoc.docx'), 'short folder fpOut')
                await assertAlias(path.join(shortDir, 'InDoc.docx'), fpIn, 'short folder fpIn')
            })

            it('rejects fpOut or fpIn reached through a junction to the folder of fpIn', async function() {
                let j = junction(fdIn, path.join(fdWork, 'jct-alias'))
                await assertAlias(fpIn, path.join(j, 'InDoc.docx'), 'junction fpOut')
                await assertAlias(path.join(j, 'InDoc.docx'), fpIn, 'junction fpIn')
            })

            it('rejects fpOut that is a hard link to fpIn', async function() {
                let link = path.join(fdIn, 'link.html')
                fs.linkSync(fpIn, link)
                await assertAlias(fpIn, link, 'hard link fpOut')
                await assertAlias(link, fpIn, 'hard link fpIn')
                assert.strict.equal(sha(link), sha(fpIn))
            })

            it('rejects fpOut that is a symbolic link to fpIn (only where the machine lets a symbolic link be created)', async function() {
                let link = path.join(fdIn, 'sym.html')
                try {
                    fs.symlinkSync(fpIn, link, 'file')
                }
                catch (err) {
                    this.skip() //建立檔案符號連結需權限(系統管理員或開發人員模式)
                }
                await assertAlias(fpIn, link, 'symbolic link fpOut')
            })

            it('still writes when fpOut is another file, also through a junction (existing or not yet existing)', async function() {
                let j = junction(fdIn, path.join(fdWork, 'jct-other'))
                let fpOther = path.join(fdIn, 'other.html')
                fs.writeFileSync(fpOther, 'OLD')
                let r1 = await call(fpIn, path.join(j, 'other.html'), {})
                assert.strict.deepStrictEqual([r1.ok, r1.v], [true, 'ok'], String(r1.v))
                assert.strict.equal(fs.readFileSync(fpOther, 'utf8'), htmlOf())
                let r2 = await call(fpIn, path.join(j, 'new.html'), {})
                assert.strict.deepStrictEqual([r2.ok, r2.v], [true, 'ok'], String(r2.v))
                assert.strict.equal(fs.existsSync(path.join(fdIn, 'new.html')), true)
                assert.strict.equal(fs.readFileSync(fpIn, 'utf8'), content)
            })

        })

    })

    describe('opt.execFontGrow (R-INPUT-04)', function() {

        it('hands the converter an integer from 0 to 180 converted to a number, and 0 for anything else', async function() {
            let cases = [
                [undefined, 0],
                [0, 0],
                [3, 3],
                ['3', 3], //字串'3'以轉換後之3交出(原樣交出時exe以isinstance(int)判斷而不放大)
                [' 4 ', 4],
                ['3.0', 3],
                ['1e1', 10],
                [180, 180],
                [181, 0], //超出上限視為未給(1e20使exe迴圈實際上不結束)
                [-1, 0],
                [3.5, 0],
                ['0x10', 0],
                [Infinity, 0],
                [NaN, 0],
                [1e20, 0],
                [9007199254740993n, 0],
                [true, 0],
                [null, 0],
                [[], 0],
                [{}, 0],
            ]
            for (let [v, expected] of cases) {
                fake.reset()
                let fpOut = path.join(fdWork, 'grow', 'o.html')
                fs.rmSync(path.dirname(fpOut), { recursive: true, force: true })
                let r = await call(fpIn, fpOut, { execFontGrow: v })
                let label = typeof v === 'bigint' ? String(v) : JSON.stringify(v) || String(v)
                assert.strict.equal(fake.runs().length, 1, `${label} ${String(r.v)}`)
                assert.strict.equal(typeof fake.runs()[0].execFontGrow, 'number', label) //型別亦須為數值
                assert.strict.equal(fake.runs()[0].execFontGrow, expected, label)
                assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], label)
            }
        })

        it('reads execFontGrow only from a plain opt object (anything else is treated as not given)', async function() {
            class Opt {
                constructor() {
                    this.execFontGrow = 3
                }
            }
            for (let o of [undefined, null, 'abc', 5, [], new Opt(), Object.create({ execFontGrow: 3 })]) {
                fake.reset()
                let r = await call(fpIn, path.join(fdWork, 'o.html'), o)
                assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
                assert.strict.equal(fake.runs()[0].execFontGrow, 0)
            }
        })

        it('reads execFontGrow once and before opt.debug, so a getter of debug can not change it', async function() {
            let reads = []
            let grow = 1
            let opt = {
                get execFontGrow() {
                    reads.push('execFontGrow')
                    return grow
                },
                get debug() {
                    reads.push('debug')
                    grow = 5
                    return false
                },
            }
            let r = await call(fpIn, path.join(fdWork, 'o.html'), opt)
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
            assert.strict.equal(fake.runs()[0].execFontGrow, 1)
            assert.strict.deepStrictEqual(reads, ['execFontGrow', 'debug'])
        })

        it('reports an ignored execFontGrow to opt.funLog when opt.debug is true, with the name of this function', async function() {
            let msgs = []
            let r = await call(fpIn, path.join(fdWork, 'o.html'), { execFontGrow: 181, debug: true, funLog: (msg) => msgs.push(msg) })
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
            assert.strict.equal(fake.runs()[0].execFontGrow, 0)
            assert.strict.equal(msgs.length, 1)
            for (let v of ['w-docx2html WDocx2html', 'execFontGrow', 'an integer from 0 to 180']) {
                assert.strict.equal(msgs[0].includes(v), true, msgs[0])
            }
        })

    })

    describe('output folder creation (R-CONVERT-WRITE-01)', function() {

        it('rejects a string with the system code when the folder of fpOut cannot be created, and does not start the converter', async function() {
            let fp = mkIn(path.join(fdWork, 'a-file.txt'), 'x')
            let before = snapshot(fdWork)
            let r = await call(fpIn, path.join(fp, 'sub', 'o.html'), {})
            assert.strict.equal(r.ok, false, `resolved [${r.v}]`)
            assert.strict.equal(typeof r.v, 'string')
            assert.strict.match(r.v, /^failed to create the output folder \(code (ENOTDIR|ENOENT)\)$/)
            assert.strict.deepStrictEqual(snapshot(fdWork), before)
            assert.strict.equal(fake.runs().length, 0)
        })

        it('says "code UNKNOWN" when the failure carries no system code', async function() {
            let real = fs.mkdirSync
            fs.mkdirSync = (p, ...as) => {
                if (String(p).includes('no-code')) {
                    throw new Error('fake')
                }
                return real(p, ...as)
            }
            let r = null
            try {
                r = await call(fpIn, path.join(fdWork, 'no-code', 'o.html'), {})
            }
            finally {
                fs.mkdirSync = real
            }
            assert.strict.deepStrictEqual([r.ok, r.v], [false, 'failed to create the output folder (code UNKNOWN)'])
            assert.strict.equal(fake.runs().length, 0)
        })

        it('does not create the folder of fpOut when the executable can not be obtained', async function() {
            let before = snapshot(fdWork)
            let r = null
            delete process.env.W_BIN_MIRROR
            try {
                r = await call(fpIn, path.join(fdWork, 'new', 'deep', 'o.html'), {})
            }
            finally {
                process.env.W_BIN_MIRROR = fake.env.W_BIN_MIRROR
            }
            assert.strict.equal(r.ok, false, `resolved [${r.v}]`)
            assert.strict.equal(String(r.v).startsWith('[E_OFFLINE_MISSING] '), true, String(r.v))
            assert.strict.deepStrictEqual(snapshot(fdWork), before)
        })

        it('leaves the folder it created when the conversion fails afterwards', async function() {
            mkIn(fpIn, 'FAKE-FAIL input')
            let fdOut = path.join(fdWork, 'new', 'deep')
            let r = await call(fpIn, path.join(fdOut, 'o.html'), {})
            assert.strict.deepStrictEqual([r.ok, r.v], [false, `${prefix}fake failure`])
            assert.strict.deepStrictEqual(fs.readdirSync(fdOut), [])
        })

    })

    describe('fpOut must be written by this call (R-CONVERT-RESULT-01 rule 4)', function() {

        it('still resolves when an old output exists and the converter overwrites it: also when the new bytes equal the old ones (only the modified time differs)', async function() {
            let fpOut = path.join(fdWork, 'out', 'o.html')
            fs.mkdirSync(path.dirname(fpOut))

            //舊檔之內容與大小同新輸出, 修改時間為遠古: 狀態戳須含修改時間才分得出(同ino就地覆寫, 同大小)
            fs.writeFileSync(fpOut, htmlOf())
            fs.utimesSync(fpOut, new Date('2020-01-01T00:00:00Z'), new Date('2020-01-01T00:00:00Z'))
            let r = await call(fpIn, fpOut, {})
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), htmlOf())
            assert.strict.equal(fs.statSync(fpOut).mtime.getUTCFullYear() > 2020, true)

            //舊檔之內容不同
            fs.writeFileSync(fpOut, 'OLD OUTPUT')
            let r2 = await call(fpIn, fpOut, {})
            assert.strict.deepStrictEqual([r2.ok, r2.v], [true, 'ok'], String(r2.v))
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), htmlOf())
        })

        it('keeps the old fpOut and rejects "[E_CONVERT_FAILED] ..." when the converter reports an error', async function() {
            let fpOut = path.join(fdWork, 'out', 'o.html')
            fs.mkdirSync(path.dirname(fpOut))
            fs.writeFileSync(fpOut, 'OLD OUTPUT')
            mkIn(fpIn, 'FAKE-FAIL input')
            let r = await call(fpIn, fpOut, {})
            assert.strict.deepStrictEqual([r.ok, r.v], [false, `${prefix}fake failure`])
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'OLD OUTPUT')
        })

        it('rejects "[E_CONVERT_FAILED] ..." with a fixed reason and the exit code when the converter itself breaks down, without its traceback', async function() {
            for (let code of [1, 3]) {
                mkIn(fpIn, `FAKE-EXIT ${code}`)
                let r = await call(fpIn, path.join(fdWork, 'o.html'), {})
                assert.strict.deepStrictEqual([r.ok, r.v], [false, `${prefix}docx2html.exe ended abnormally (exit code ${code})`])
            }
        })

        it('getFileStamp: dev, ino, size and modified time of the followed file; empty when it does not exist, null when it can not be read', async function() {
            let { getFileStamp } = await importSrc('judgeConvertOutput.mjs')
            let fp = path.join(fdIn, 'stamp.html')
            fs.writeFileSync(fp, 'abc')
            let s = fs.statSync(fp, { bigint: true })
            assert.strict.equal(getFileStamp(fp), `${s.dev}:${s.ino}:${s.size}:${s.mtimeNs}`)
            assert.strict.equal(/^\d+:\d+:\d+:\d+$/.test(getFileStamp(fp)), true) //狀態戳必為四段數字(或''), 故不會等於任何非狀態戳之字串
            assert.strict.equal(getFileStamp(path.join(fdIn, 'missing.html')), '')
            assert.strict.equal(getFileStamp(path.join(fp, 'under-a-file.html')), '')

            //任一項不同即不同: 大小, 修改時間, ino, dev
            let st = (o) => ({ statSync: () => ({ dev: 7n, ino: 5n, size: 3n, mtimeNs: 1000n, ...o }) })
            let base = getFileStamp('x', st({}))
            assert.strict.equal(getFileStamp('x', st({})), base)
            for (let o of [{ size: 4n }, { mtimeNs: 1001n }, { ino: 6n }, { dev: 8n }]) {
                assert.strict.notEqual(getFileStamp('x', st(o)), base, JSON.stringify(o, (k, v) => (typeof v === 'bigint' ? String(v) : v)))
            }
            let failWith = (code) => ({
                statSync: () => {
                    throw Object.assign(new Error('fake'), { code })
                },
            })
            assert.strict.deepStrictEqual(['ENOENT', 'ENOTDIR', 'EPERM', 'EACCES', 'EBUSY', undefined].map((v) => getFileStamp('x', failWith(v))), ['', '', null, null, null, null])
        })

    })

    describe('calls that write the same output (R-CONVERT-QUEUE-01)', function() {

        //替身於寫出期間持有<主檔名>.busy: 兩次執行同時寫入同一主檔名者必有一方失敗
        let mkSlow = (name, ms = 1200) => mkIn(path.join(fdIn, name), `FAKE-SLOW ${ms}`)
        let slowHtml = (ms = 1200) => htmlOf(`FAKE-SLOW ${ms}`)

        //pair, 同時發出兩次呼叫, 各自於落定當下讀取其輸出與替身已執行之次數
        let pair = async (a, b) => {
            let read = async (p, fp) => {
                let r = await p
                return { ...r, text: fs.existsSync(fp) ? fs.readFileSync(fp, 'utf8') : null, nRun: fake.runs().length }
            }
            return await Promise.all([read(call(a[0], a[1], {}), a[1]), read(call(b[0], b[1], {}), b[1])])
        }

        it('runs them one after another: the same path, another letter case, the "\\\\?\\" spelling, and another extension of the same name', async function() {
            let fpA = mkSlow('a.docx')
            let fpOut = path.join(fdWork, 'Out.html')
            let others = [
                fpOut,
                path.join(fdWork, 'OUT.HTML'),
                `\\\\?\\${fpOut}`,
                path.join(fdWork, 'out.htm'), //同一主檔名共用Word之附屬資料夾
            ]
            for (let v of others) {
                fake.reset()
                let [ra, rb] = await pair([fpA, fpOut], [fpIn, v])
                assert.strict.deepStrictEqual([ra.ok, ra.v, ra.text], [true, 'ok', slowHtml()], `first ${v} ${String(ra.v)}`)
                assert.strict.equal(ra.nRun, 1, `the second call was started before the first one ended: ${v}`)
                if (!v.startsWith('\\\\?\\')) { //替身不支援此寫法之寫出, 故不驗其輸出
                    assert.strict.deepStrictEqual([rb.ok, rb.v, rb.text], [true, 'ok', htmlOf()], `second ${v} ${String(rb.v)}`)
                }
                assert.strict.deepStrictEqual(fake.runs().map((o) => o.fpIn), [fpA, fpIn], v) //依呼叫順序
            }
        })

        it('lets every call report its own result: a failure in front does not affect the calls behind it', async function() {
            let fpOut = path.join(fdWork, 'o.html')
            let fpBad = mkIn(path.join(fdIn, 'bad.docx'), 'FAKE-FAIL input')
            let fpExit = mkIn(path.join(fdIn, 'exit.docx'), 'FAKE-EXIT 1')
            let rs = await Promise.all([fpBad, fpIn, fpExit, fpIn].map((a) => call(a, fpOut, {})))
            assert.strict.deepStrictEqual(rs.map((r) => [r.ok, r.v]), [
                [false, `${prefix}fake failure`],
                [true, 'ok'],
                [false, `${prefix}docx2html.exe ended abnormally (exit code 1)`],
                [true, 'ok'],
            ])
        })

        it('does not queue calls with different outputs: the first one can wait for the output of the second', async function() {
            let cases = [
                [path.join(fdWork, 'a.html'), path.join(fdWork, 'b.html')],
                [path.join(fdWork, 'v.1.html'), path.join(fdWork, 'v.2.html')], //只去最後一段副檔名
                [path.join(fdWork, 'x', 'o.html'), path.join(fdWork, 'y', 'o.html')],
            ]
            for (let [outA, outB] of cases) {
                let fpA = mkIn(path.join(fdIn, 'until.docx'), `FAKE-UNTIL ${outB}`)
                let [ra, rb] = await pair([fpA, outA], [fpIn, outB])
                assert.strict.deepStrictEqual([ra.ok, ra.v], [true, 'ok'], `${outA} ${String(ra.v)}`)
                assert.strict.deepStrictEqual([rb.ok, rb.v], [true, 'ok'], `${outB} ${String(rb.v)}`)
            }
        })

    })

    describe('messages listed in README', function() {

        //rows, README〈失敗訊息〉表之第二欄: 每列一或多個以反引號包住之字串, '<…>'為會變之部分
        let readRows = () => {
            let md = fs.readFileSync(path.resolve('./README.md'), 'utf8').replace(/\r\n/g, '\n')
            let sec = md.split('\n### 失敗訊息\n')[1]
            assert.strict.notEqual(sec, undefined, 'README has no section of messages')
            sec = sec.split(/\n##+ /)[0]
            let items = sec.split('\n').filter((v) => v.startsWith('|')).slice(2).flatMap((v) => {
                return [...v.split(/(?<!\\)\|/)[2].matchAll(/`([^`]+)`/g)].map((m) => m[1].replaceAll('\\|', '|')) //表格內之豎線寫為\|
            })
            let esc = (v) => v.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
            return items.map((text) => ({ text, n: text.replace(/<[^>]+>/g, '').length, re: new RegExp(`^${text.replace(/\\n/g, '\n').split(/<[^>]+>/).map(esc).join('[\\s\\S]+')}$`) }))
        }

        it('are exactly the strings the function rejects with: every message has its row, and every row has a case', async function() {
            let rows = readRows()
            let out = path.join(fdWork, 'o.html')
            fs.mkdirSync(path.join(fdWork, 'folder.html'))
            mkIn(path.join(fdWork, 'file.txt'), 'x')
            let fpBad = mkIn(path.join(fdIn, 'bad.docx'), 'FAKE-FAIL input')
            let fpExit = mkIn(path.join(fdIn, 'exit.docx'), 'FAKE-EXIT 1')
            let got = []
            let add = async (a, b, o = {}) => {
                let r = await call(a, b, o)
                assert.strict.equal(r.ok, false, `resolved [${String(a)}] [${String(b)}]`)
                got.push(r.v)
            }
            for (let v of ['', '  ', 'a/ /b.docx', 'a\0.docx']) {
                await add(v, out)
                await add(fpIn, v)
            }
            await add('bad\uD800.docx', out)
            await add(fpIn, path.join(fdWork, 'bad\uD800.html'))
            await add(path.join(fdWork, 'missing.docx'), out)
            await add(fpIn, `${fdWork}\\`)
            await add(fpIn, path.join(fdWork, 'nul', 'o.html'))
            await add(fpIn, path.join(fdWork, 'a?b', 'o.html'))
            await add(fpIn, path.join(fdWork, 'noext'))
            await add(fpIn, fpIn)
            await add(fpIn, path.join(fdWork, 'folder.html'))
            await add(fpIn, path.join(fdWork, ...Array.from({ length: 130 }, () => 'a'.repeat(200)), 'o.html'))
            await add(fpIn, path.join(fdWork, 'file.txt', 'o.html'))
            await add(fpBad, out)
            await add(fpExit, out)
            let fpSlow = mkIn(path.join(fdIn, 'slow.docx'), 'FAKE-PART slow')
            await add(fpSlow, out, { timeout: 300 })

            //取不到執行檔
            delete process.env.W_BIN_MIRROR
            fs.rmSync(fake.fdCache, { recursive: true, force: true })
            await add(fpIn, out)
            process.env.W_BIN_MIRROR = fake.env.W_BIN_MIRROR

            //非Windows
            let desc = Object.getOwnPropertyDescriptor(process, 'platform')
            Object.defineProperty(process, 'platform', { ...desc, value: 'linux' })
            let p = null
            try {
                p = call(fpIn, out, {})
            }
            finally {
                Object.defineProperty(process, 'platform', desc)
            }
            got.push((await p).v)

            //執行檔無法啟動, 以及轉檔器報成功而輸出不存在: 不經替身即可取得之實際字串
            let { judgeProcessError, judgeConvertFile } = await importSrc('judgeConvertOutput.mjs')
            got.push(judgeProcessError(await execProcess(path.join(fdWork, 'missing.exe'), '').catch((err) => err), 5000))
            got.push(judgeProcessError('timeout[65000ms]:\n', 5000))
            got.push(judgeProcessError('code[1]:\nerror: Word returned no document and no reason, a common cause is that the full path is too long (Word opens paths of up to 259 characters)\n', 5000))
            got.push(judgeConvertFile(path.join(fdWork, 'missing.html')).msg)

            //既有之輸出無法保全; 轉檔失敗後還原不成, 本次寫出者刪不掉
            mkIn(out, 'OLD')
            let real = { mkdirSync: fs.mkdirSync, renameSync: fs.renameSync, unlinkSync: fs.unlinkSync, rmSync: fs.rmSync }
            let fail = (code) => Object.assign(new Error('fake'), { code })
            let fpPart = mkIn(path.join(fdIn, 'part.docx'), 'FAKE-PART fail')
            try {
                fs.mkdirSync = (p, ...as) => {
                    if (/^~\w{6}$/.test(path.basename(String(p)))) {
                        throw fail('EACCES')
                    }
                    return real.mkdirSync(p, ...as)
                }
                await add(fpPart, out)
                fs.mkdirSync = real.mkdirSync
                fs.renameSync = (a, b) => {
                    if (String(b) === out) {
                        throw fail('EACCES')
                    }
                    return real.renameSync(a, b)
                }
                await add(fpPart, out)
                fs.renameSync = real.renameSync
                fs.rmSync = (p, ...as) => {
                    if (path.basename(String(p)) === 'image001.jpg') {
                        throw fail('EACCES')
                    }
                    return real.rmSync(p, ...as)
                }
                fs.unlinkSync = (p) => {
                    if (path.basename(String(p)) === 'image001.jpg') {
                        throw fail('EACCES')
                    }
                    return real.unlinkSync(p)
                }
                await add(fpPart, out)
            }
            finally {
                Object.assign(fs, real)
            }

            //每種訊息各對應一列(取字面最長之相符列), 每列各有一種訊息: 概括之列(如`[E_CONVERT_FAILED] <原因>`)不能代替固定字樣之列
            let hits = [...new Set(got)].map((v) => {
                assert.strict.equal(typeof v, 'string')
                let ms = rows.filter((o) => o.re.test(v)).sort((a, b) => b.n - a.n)
                assert.strict.equal(ms.length > 0, true, `not listed: ${v}`)
                return ms[0].text
            })
            assert.strict.deepStrictEqual(hits.sort(), rows.map((o) => o.text).sort())
        })

    })

})
