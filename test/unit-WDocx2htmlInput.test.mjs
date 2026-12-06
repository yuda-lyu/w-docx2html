import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import assert from 'assert'
import { pathToFileURL } from 'url'
import { execFileSync } from 'child_process'
import { buildFakePkg } from './tools/fakeDocx2html.mjs'


//不需Word之入口檢測與輸出檢查測試(帳本R-INPUT, R-CONVERT-WRITE-01, R-CONVERT-RESULT-01規則4): 以test/tools/fakeDocx2html.mjs之替身docx2html.exe走完整真實流程(經ensureBins取得, 實際起行程與寫出)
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
    let msgNo = `${prefix}output file was not generated or is empty`

    let fake = null
    let WDocx2html = null
    //importSrc, 動態匯入模擬安裝夾內之src模組(案內才取: 改前之src無chkInput.mjs與getFileStamp時, 只使該案以載入失敗呈現, 不使整檔before失敗)
    let importSrc = async (name) => import(pathToFileURL(path.join(path.dirname(fake.fpModule), name)).href)
    let keys = ['W_BIN_CACHE', 'W_BIN_MIRROR', 'W_BIN_OFFLINE']
    let saved = {}
    let junctions = []

    let msgSame = 'invalid fpOut: must not be fpIn or a path under it'
    let msgForm = 'invalid fpOut: must be a file path'
    let msgNotFile = 'invalid fpOut: must be a file or not exist'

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

        it('chkInput with injected file identities: a file system that gives no ino leaves the path strings as the only guard, and a missing fpOut is never taken for fpIn', async function() {
            let chkInput = (await importSrc('chkInput.mjs')).default
            let fsNoIno = { statSync: () => ({ dev: 7n, ino: 0n }) } //檔案系統不提供ino: 身分層不判
            let rel = path.relative(process.cwd(), fpIn)
            for (let b of [fpIn, fpIn.toUpperCase(), rel, `\\\\?\\${fpIn}`, `${fpIn}\\x.html`]) {
                assert.strict.equal(chkInput(fpIn, b, {}, fsNoIno).err, msgSame, b) //字串層單獨擋(含includeSelf: fpOut即fpIn)
            }

            //fpOut不存在(身分為'')不得與fpIn之身分('')相等而誤拒: 正常轉檔不可因此全失效
            let fpOut = path.join(fdWork, 'out', 'o.html')
            let r = chkInput(fpIn, fpOut, {}, fsNoIno)
            assert.strict.deepStrictEqual([r.err, r.fpOut], ['', fpOut])

            //身分比對確實使用注入之fs(不是另取真實之fs): 同身分拒, 不同身分放行
            let fpOther = mkIn(path.join(fdIn, 'other.html'), 'x')
            let fsSame = { statSync: () => ({ dev: 7n, ino: 5n }) }
            let fsDiff = { statSync: (p) => ({ dev: 7n, ino: String(p).endsWith('other.html') ? 6n : 5n }) }
            assert.strict.equal(chkInput(fpIn, fpOther, {}, fsSame).err, msgSame)
            assert.strict.equal(chkInput(fpIn, fpOther, {}, fsDiff).err, '')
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

            it('getFileId: dev and ino of the file followed through links; empty when unknown (missing, unreadable, ino 0)', async function() {
                let { getFileId } = await importSrc('chkInput.mjs')
                let link = path.join(fdIn, 'hl.docx')
                fs.linkSync(fpIn, link)
                let other = path.join(fdIn, 'other.docx')
                fs.writeFileSync(other, content)
                let id = getFileId(fpIn)
                assert.strict.equal(/^\d+:\d+$/.test(id), true, id)
                assert.strict.equal(getFileId(link), id)
                assert.strict.equal(getFileId(other) !== id, true)
                assert.strict.equal(getFileId(path.join(fdIn, 'missing.docx')), '')

                //注入之fs: ino為0(檔案系統不提供)不判, 拋錯不判, ino大於安全整數時以bigint保留全部位數
                let calls = []
                let fsx = (s) => ({
                    statSync: (fp, o) => {
                        calls.push(o)
                        if (s instanceof Error) {
                            throw s
                        }
                        return s
                    },
                })
                assert.strict.equal(getFileId('x', fsx({ dev: 7n, ino: 0n })), '')
                assert.strict.equal(getFileId('x', fsx({ dev: 7n })), '')
                assert.strict.equal(getFileId('x', fsx(new Error('boom'))), '')
                assert.strict.equal(getFileId('x', fsx({ dev: 7n, ino: 9007199254740993n })), '7:9007199254740993')
                assert.strict.equal(calls.every((o) => o && o.bigint === true), true)

                //跟隨連結: 取值用statSync(跟隨), 不用lstatSync(連結本身之ino不同於其指向者, 符號連結別名會因此漏判; 本機無建立檔案符號連結之權限, 故以注入之fs驗)
                let noLstat = () => {
                    throw new Error('lstatSync must not be used')
                }
                let fsxLink = { statSync: () => ({ dev: 7n, ino: 5n }), lstatSync: noLstat }
                assert.strict.equal(getFileId('x', fsxLink), '7:5')

                //同ino不同dev(不同磁碟區)為不同檔; 同dev同ino(不論路徑)為同一檔
                assert.strict.notEqual(getFileId('x', fsx({ dev: 7n, ino: 5n })), getFileId('x', fsx({ dev: 8n, ino: 5n })))
                assert.strict.equal(getFileId('x', fsx({ dev: 7n, ino: 5n })), getFileId('y', fsx({ dev: 7n, ino: 5n })))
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

    })

    describe('output folder creation (R-CONVERT-WRITE-01)', function() {

        it('rejects a fixed-message Error with the system code when the folder of fpOut cannot be created, before the executable is fetched', async function() {
            let fp = mkIn(path.join(fdWork, 'a-file.txt'), 'x')
            let before = snapshot(fdWork)
            let r = await call(fpIn, path.join(fp, 'sub', 'o.html'), {})
            assert.strict.equal(r.ok, false, `resolved [${r.v}]`)
            assert.strict.equal(r.v instanceof Error, true, String(r.v))
            assert.strict.equal(r.v.message, 'failed to create the output folder')
            assert.strict.equal(['ENOTDIR', 'ENOENT'].includes(r.v.code), true, String(r.v.code))
            assert.strict.deepStrictEqual(snapshot(fdWork), before)
            assert.strict.equal(fake.runs().length, 0)
            assert.strict.equal(fs.existsSync(fake.fdCache), false)
        })

    })

    describe('fpOut must be written by this call (R-CONVERT-RESULT-01 rule 4)', function() {

        it('rejects when fpOut has no extension and a non-empty old file of the same name exists: the converter wrote "<fpOut>.htm", not fpOut', async function() {
            let fpOut = path.join(fdWork, 'out', 'noext')
            fs.mkdirSync(path.dirname(fpOut))
            fs.writeFileSync(fpOut, 'STALE-OLD-CONTENT-OF-A-PREVIOUS-RUN')
            let before = sha(fpOut)
            let r = await call(fpIn, fpOut, {})
            assert.strict.equal(r.ok, false, `resolved [${r.v}]`)
            assert.strict.equal(r.v, msgNo)
            assert.strict.equal(fake.runs().length, 1) //前提: 轉檔器確實執行並報success
            assert.strict.equal(fs.readFileSync(`${fpOut}.htm`, 'utf8'), htmlOf()) //前提: 實際輸出在<fpOut>.htm
            assert.strict.equal(sha(fpOut), before) //舊檔不被刪除或改寫
        })

        it('rejects when fpOut has no extension and nothing exists there (unchanged behaviour)', async function() {
            let fpOut = path.join(fdWork, 'out', 'noext')
            let r = await call(fpIn, fpOut, {})
            assert.strict.deepStrictEqual([r.ok, r.v], [false, msgNo])
            assert.strict.equal(fs.existsSync(fpOut), false)
        })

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

        it('getFileStamp: dev, ino, size and modified time of the followed file; empty when unknown', async function() {
            let { getFileStamp } = await importSrc('judgeConvertOutput.mjs')
            let fp = path.join(fdIn, 'stamp.html')
            fs.writeFileSync(fp, 'abc')
            let s = fs.statSync(fp, { bigint: true })
            assert.strict.equal(getFileStamp(fp), `${s.dev}:${s.ino}:${s.size}:${s.mtimeNs}`)
            assert.strict.equal(/^\d+:\d+:\d+:\d+$/.test(getFileStamp(fp)), true) //狀態戳必為四段數字(或''), 故不會等於任何非狀態戳之字串
            assert.strict.equal(getFileStamp(path.join(fdIn, 'missing.html')), '')

            //任一項不同即不同: 大小, 修改時間, ino, dev
            let st = (o) => ({ statSync: () => ({ dev: 7n, ino: 5n, size: 3n, mtimeNs: 1000n, ...o }) })
            let base = getFileStamp('x', st({}))
            assert.strict.equal(getFileStamp('x', st({})), base)
            for (let o of [{ size: 4n }, { mtimeNs: 1001n }, { ino: 6n }, { dev: 8n }]) {
                assert.strict.notEqual(getFileStamp('x', st(o)), base, JSON.stringify(o, (k, v) => (typeof v === 'bigint' ? String(v) : v)))
            }
            let boom = () => {
                throw new Error('boom')
            }
            assert.strict.equal(getFileStamp('x', { statSync: boom }), '')
        })

    })

})
