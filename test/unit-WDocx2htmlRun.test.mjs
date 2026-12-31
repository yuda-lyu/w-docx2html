import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import { execSync } from 'child_process'
import { pathToFileURL } from 'url'
import { buildFakePkg } from './tools/fakeDocx2html.mjs'


//不需Word之轉檔器呼叫測試: 以替身docx2html.exe(test/tools/fakeDocx2html.mjs)走完整之真實流程
//  對應規則: R-INPUT-07(opt.timeout), R-WORD-08(時限), R-CONVERT-RESULT-01(結果判定), R-CONVERT-RESULT-02(不自行輸出), R-CONVERT-WRITE-02(既有輸出之保全)
describe('WDocx2html converter call and previous output (fake docx2html.exe)', function() {
    this.timeout(60000)

    //check
    if (process.platform !== 'win32') {
        return
    }

    let fdW = path.resolve('./test/_tmp/unit-WDocx2htmlRun')
    let fdOut = path.join(fdW, 'out')
    let fpIn = path.join(fdW, 'in.docx')
    let fpOut = path.join(fdOut, 'o.html')
    let html = '<html>FAKE content</html>'
    let prefix = '[E_CONVERT_FAILED] '
    let WDocx2html = null
    let fk = null
    let saved = {}

    //call, 以text為輸入檔之內容(決定替身之行為)呼叫WDocx2html並回傳{ ok, v }, 不拋錯
    let call = async (text = 'content', o = {}, fp = fpOut) => {
        fs.writeFileSync(fpIn, text)
        try {
            return { ok: true, v: await WDocx2html(fpIn, fp, o) }
        }
        catch (err) {
            return { ok: false, v: err }
        }
    }
    let b64 = (v) => Buffer.from(v).toString('base64') || '-'
    let outOf = (stdout, stderr, code) => `FAKE-OUT ${code} ${b64(stdout)} ${b64(stderr)}`

    //tree, 輸出夾內各項, 檔案為[相對路徑, 內容, 修改時間], 資料夾為[相對路徑]
    let tree = () => fs.readdirSync(fdOut, { recursive: true, withFileTypes: true }).map((d) => {
        let fp = path.join(d.parentPath, d.name)
        let rel = path.relative(fdOut, fp).replace(/\\/g, '/')
        return d.isDirectory() ? [rel] : [rel, fs.readFileSync(fp, 'utf8'), fs.statSync(fp).mtimeMs]
    }).sort((a, b) => (a[0] < b[0] ? -1 : 1))
    let names = () => tree().map((v) => v[0])

    //put, 於輸出夾內建檔, 修改時間為遠古(還原後須為原時間)
    let put = (rel, text) => {
        let fp = path.join(fdOut, rel)
        fs.mkdirSync(path.dirname(fp), { recursive: true })
        fs.writeFileSync(fp, text)
        fs.utimesSync(fp, new Date('2020-01-02T03:04:05Z'), new Date('2020-01-02T03:04:05Z'))
    }

    //putOld, 上一次之輸出: 主檔, 附屬資料夾內之圖, 使用者自放之檔與子資料夾
    let putOld = () => {
        put('o.html', 'OLD')
        put('o.files/image001.jpg', 'OLD1')
        put('o.files/image007.jpg', 'OLD7')
        put('o.files/user-notes.txt', 'mine')
        put('o.files/mysub/image001.jpg', 'mine in sub')
    }

    //withFs, fun執行期間替換fs之函數; f收(原函數, 引數)
    let withFs = async (name, f, fun) => {
        let org = fs[name]
        fs[name] = (...as) => f(org, as)
        try {
            return await fun()
        }
        finally {
            fs[name] = org
        }
    }
    let failWith = (code) => {
        throw Object.assign(new Error('fake'), { code })
    }

    //asTimer, 於fun執行期間攔截setTimeout: 記下各次之毫秒; 毫秒等於msHold者不計時, 其函數存於held供案內觸發
    let asTimer = async (msHold, fun) => {
        let org = globalThis.setTimeout
        let mss = []
        let held = []
        globalThis.setTimeout = (f, ms, ...args) => {
            mss.push(ms)
            if (ms === msHold) {
                held.push(f)
                return org(() => {}, 0)
            }
            return org(f, ms, ...args)
        }
        try {
            return await fun(mss, held, org)
        }
        finally {
            globalThis.setTimeout = org
        }
    }

    before(async function() {
        this.timeout(120000)
        fs.rmSync(fdW, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        fs.mkdirSync(fdW, { recursive: true })
        fk = buildFakePkg(fdW)
        for (let k of Object.keys(fk.env)) {
            saved[k] = process.env[k]
            process.env[k] = fk.env[k]
        }
        WDocx2html = (await import(pathToFileURL(fk.fpModule).href)).default
    })

    beforeEach(function() {
        fs.rmSync(fdOut, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        fs.mkdirSync(fdOut, { recursive: true })
        fk.reset()
    })

    after(function() {
        for (let k of Object.keys(saved)) {
            if (saved[k] === undefined) {
                delete process.env[k]
            }
            else {
                process.env[k] = saved[k]
            }
        }
        fs.rmSync(fdW, { recursive: true, force: true, maxRetries: 20, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    describe('opt.timeout and the time limit', function() {

        it('R-WORD-08 gives the converter fpIn, fpOut itself, execFontGrow and the time limit', async function() {
            assert.deepEqual(await call(), { ok: true, v: 'ok' })
            assert.deepEqual(fk.runs(), [{ fpIn, fpOut, execFontGrow: 0, timeLimit: 1800000 }])
            assert.equal(fs.readFileSync(fpOut, 'utf8'), html)
        })

        it('R-INPUT-07 opt.timeout: a number or numeric string between 0 and 2147483647 is used (0 is no limit), anything else including null means the default 1800000', async function() {
            for (let [v, want] of [[0, 0], ['0', 0], [0.5, 0.5], [5, 5], ['600000', 600000], [1800001, 1800001], [2147483647, 2147483647]]) {
                fk.reset()
                assert.equal((await call('content', { timeout: v })).ok, true)
                assert.deepEqual(fk.runs().map((r) => r.timeLimit), [want], `timeout given ${typeof v} should be used as ${want}`)
            }
            let bad = [null, undefined, -1, 2147483648, Infinity, NaN, 'abc', '', ' ', '0x10', true, false, [], [5], {}]
            for (let v of bad) {
                fk.reset()
                assert.equal((await call('content', { timeout: v })).ok, true)
                assert.deepEqual(fk.runs().map((r) => r.timeLimit), [1800000], `timeout given #${bad.indexOf(v)} (${typeof v}) should be the default`)
            }
        })

        it('R-INPUT-07 opt.debug: an opt.timeout that is not used is reported to opt.funLog with the accepted range and the default, and without the given value', async function() {
            let msgs = []
            let funLog = (msg) => msgs.push(msg)
            assert.equal((await call('content', { debug: true, funLog, timeout: 600000 })).ok, true)
            assert.deepEqual(msgs, [])
            assert.equal((await call('content', { debug: true, funLog, timeout: 'secret' })).ok, true)
            assert.deepEqual(msgs, ['[w-docx2html WDocx2html] invalid opt.timeout: must be a number between 0 and 2147483647, using default 1800000'])
        })

        it('R-WORD-08 the backup time limit: 60000 ms more than the limit given to docx2html.exe and at most 2147483647, none without a limit', async function() {
            await call() //先取得執行檔: 首次取得另有鎖之長計時, 不列入下方之計數
            for (let [v, want] of [[undefined, [1860000]], [5000, [65000]], [1, [60001]], [0, []], [2147483647, [2147483647]], [2147423647, [2147483647]], [2147423646, [2147483646]]]) {
                let mss = await asTimer(null, async (mss) => {
                    assert.equal((await call('content', { timeout: v })).ok, true)
                    return mss
                })
                assert.deepEqual(mss.filter((ms) => ms >= 60000), want, `timeout given ${v}`)
            }
        })

        it('R-WORD-08 docx2html.exe that ends itself at the time limit: rejects a timeout message with what it did with Word, and restores the previous output', async function() {
            putOld()
            let before = tree()
            assert.deepEqual(await call('FAKE-PART slow', { timeout: 1500 }), { ok: false, v: `${prefix}TimeoutError: conversion exceeded 1500 ms (Word instance is terminated)` })
            assert.deepEqual(tree(), before)

            //到時之後同一輸入與輸出可再轉
            assert.deepEqual(await call(), { ok: true, v: 'ok' })
        })

        it('R-WORD-08 docx2html.exe that ignores its time limit is ended by the backup limit: rejects a timeout message, and restores the previous output', async function() {
            await call()
            fs.rmSync(fpOut)
            putOld()
            let before = tree()
            let r = await asTimer(65000, async (mss, held, org) => {
                let p = call('FAKE-PART hang', { timeout: 5000 })
                let t0 = Date.now()
                while (fs.readFileSync(fpOut, 'utf8') !== 'PART' && Date.now() - t0 < 15000) { //待其已寫出一部分才觸發, 不實際等待65秒
                    await new Promise((resolve) => org(resolve, 20))
                }
                assert.deepEqual([held.length, fs.readFileSync(fpOut, 'utf8')], [1, 'PART'], 'docx2html.exe should be running with one backup timer')
                held[0]()
                return await p
            })
            assert.deepEqual(r, { ok: false, v: `${prefix}TimeoutError: conversion exceeded 5000 ms (docx2html.exe did not end by itself and is terminated, its Word instance may be left)` })
            assert.deepEqual(tree(), before)
        })

    })

    describe('result of docx2html.exe', function() {

        it('R-CONVERT-RESULT-01 a non-zero exit code: rejects a string with the reason of the "error:" line only, in the same form as an exit code 0 with an "error:" line', async function() {
            let reason = '(-2147352567, \'發生例外狀況。\', (0, \'Microsoft Word\', \'檔案似乎已毀損。 𠮷 😀\', \'wdmain11.chm\', 25272, -2146822496), None)'
            for (let code of [1, 0]) {
                let r = await call(outOf(`error: ${reason}\r\n`, 'save retry 1/5 after 375 ms since SaveAs2 failed with -2146823132\r\n', code))
                assert.deepEqual(r, { ok: false, v: `${prefix}${reason}` }, `exit code ${code}`)
            }
        })

        it('R-CONVERT-RESULT-01 docx2html.exe that dies without an "error:" line, or ends with 0 but without "success": rejects a fixed message that does not echo the output', async function() {
            assert.deepEqual(await call(outOf(`${fpIn}\r\n`, 'Traceback secret\r\n', 3)), { ok: false, v: `${prefix}docx2html.exe ended abnormally (exit code 3)` })
            assert.deepEqual(await call(outOf(`${fpIn}\r\n`, '', 0)), { ok: false, v: `${prefix}docx2html.exe returned no success result` })
        })

        it('R-CONVERT-RESULT-01 rejects when docx2html.exe reports success without writing fpOut: no file, or only the previous one, which is kept', async function() {
            let msg = `${prefix}output file was not generated or is empty`
            assert.deepEqual(await call('FAKE-NOWRITE'), { ok: false, v: msg })
            assert.deepEqual(names(), [])
            putOld()
            let before = tree()
            assert.deepEqual(await call('FAKE-NOWRITE'), { ok: false, v: msg })
            assert.deepEqual(tree(), before)
        })

        it('R-CONVERT-RESULT-01 a reason printed in the system code page is still readable (utf-8 is tried first)', async function() {

            //bs, 「找不到」之big5位元組, 不是合法之utf-8; 期望值以本機主控台字碼頁解碼, 字碼頁不在對照內之機器略過
            let label = { 950: 'big5', 936: 'gbk', 932: 'shift_jis', 949: 'euc-kr' }[execSync('chcp', { shell: 'cmd.exe', windowsHide: true, encoding: 'latin1' }).replace(/\D/g, '')]
            if (!label) {
                this.skip()
            }
            let bs = Buffer.from('a7e4a4a3a8ec', 'hex')
            assert.deepEqual(await call(outOf(Buffer.concat([Buffer.from('error: '), bs, Buffer.from('\r\n')]), '', 1)), { ok: false, v: `${prefix}${new TextDecoder(label).decode(bs)}` })
        })

        it('R-CONVERT-RESULT-02 prints nothing by itself, whether the conversion succeeds or fails', async function() {
            let logs = []
            let org = {}
            for (let k of ['log', 'info', 'warn', 'error', 'debug']) {
                org[k] = console[k]
                console[k] = (...vs) => logs.push([k, ...vs])
            }
            let rs = []
            try {
                rs.push(await call(), await call('FAKE-FAIL'), await call(outOf('', 'x', 3)), await call('FAKE-PART fail'))
            }
            finally {
                Object.assign(console, org)
            }
            assert.deepEqual(rs.map((r) => r.ok), [true, false, false, false])
            assert.deepEqual(logs, [])
        })

    })

    describe('previous output (R-CONVERT-WRITE-02)', function() {

        it('a conversion that fails while writing leaves the previous output as it was, content and modified time, and removes what it wrote', async function() {
            putOld()
            let before = tree()
            assert.deepEqual(before.map((v) => v[0]), ['o.files', 'o.files/image001.jpg', 'o.files/image007.jpg', 'o.files/mysub', 'o.files/mysub/image001.jpg', 'o.files/user-notes.txt', 'o.html'])
            let tars = []
            let r = await withFs('renameSync', (org, as) => {
                tars.push(path.relative(fdOut, String(as[1])).replace(/\\/g, '/'))
                return org(...as)
            }, () => call('FAKE-PART fail'))
            assert.deepEqual(r, { ok: false, v: `${prefix}fake save failure` })
            assert.deepEqual(tree(), before)

            //只放回被改寫者, 沒有被改寫之image007.jpg不動(複製至暫存夾者亦以改名就位, 不計)
            assert.deepEqual(tars.filter((v) => !/^(\.\.|~)/.test(v)).sort(), ['o.files/image001.jpg', 'o.html'])
        })

        it('without a previous output a failed conversion leaves nothing, and a folder that was there before stays with everything the user put in it', async function() {
            assert.deepEqual(await call('FAKE-PART fail'), { ok: false, v: `${prefix}fake save failure` })
            assert.deepEqual(names(), [])

            //只有使用者自己之附屬資料夾名稱之夾: 空夾與其內之檔皆保留
            fs.mkdirSync(path.join(fdOut, 'o.files'))
            assert.deepEqual(await call('FAKE-PART fail'), { ok: false, v: `${prefix}fake save failure` })
            assert.deepEqual(names(), ['o.files'])
            put('o.files/user-notes.txt', 'mine')
            put('o.files/~WRD0001.tmp', 'used by someone else')
            let copied = []
            let r = await withFs('copyFileSync', (org, as) => {
                copied.push(as[0])
                return org(...as)
            }, () => call('FAKE-PART fail'))
            assert.deepEqual(r, { ok: false, v: `${prefix}fake save failure` })
            assert.deepEqual(copied, []) //他人使用中之暫存檔不讀不備份
            assert.deepEqual(names(), ['o.files', 'o.files/user-notes.txt', 'o.files/~WRD0001.tmp'])

            //附屬資料夾之名稱為一般檔案: 不讀不動
            fs.rmSync(path.join(fdOut, 'o.files'), { recursive: true })
            put('o.files', 'a file of the user')
            let before = tree()
            assert.deepEqual(await call('FAKE-FAIL'), { ok: false, v: `${prefix}fake failure` })
            assert.deepEqual(tree(), before)
        })

        it('backs up a previous fpOut whose own name looks like a temp file of Word', async function() {
            put('~$o.html', 'OLD')
            let before = tree()
            assert.deepEqual(await call('FAKE-PART fail', {}, path.join(fdOut, '~$o.html')), { ok: false, v: `${prefix}fake save failure` })
            assert.deepEqual(tree(), before)
        })

        it('restores the files beside fpOut and in the folder of the images that carry the names Word uses while saving (o.htm_, o.rcv, image003.jp_), and touches no other file beside fpOut', async function() {
            putOld()
            for (let v of ['o.htm_', 'o.rcv', 'o.files/image003.jp_', 'o.htm', 'o_', 'x.htm_', 'x.rcv', 'o.html_']) {
                put(v, `mine ${v}`)
            }
            let before = tree()
            let copied = []
            let r = await withFs('copyFileSync', (org, as) => {
                copied.push(path.relative(fdOut, as[0]).replace(/\\/g, '/'))
                return org(...as)
            }, () => call('FAKE-PART fail'))
            assert.deepEqual(r, { ok: false, v: `${prefix}fake save failure` })
            assert.deepEqual(tree(), before)
            assert.deepEqual(copied.sort(), ['o.files/image001.jpg', 'o.files/image003.jp_', 'o.files/image007.jpg', 'o.htm_', 'o.html', 'o.rcv'])
        })

        it('neither copies, restores nor removes the files of the user in the folder of the images: also those changed or added while a conversion that fails is running', async function() {
            putOld()
            let copied = []
            let p = withFs('copyFileSync', (org, as) => {
                copied.push(path.relative(fdOut, as[0]).replace(/\\/g, '/'))
                return org(...as)
            }, () => call('FAKE-PART slow', { timeout: 2000 }))

            //替身寫出一部分後停至2秒, 期間使用者改寫自己之檔並另放一檔
            while (fs.readFileSync(fpOut, 'utf8') !== 'PART') {
                await new Promise((resolve) => setTimeout(resolve, 20))
            }
            put('o.files/user-notes.txt', 'mine, changed')
            put('o.files/user-added.txt', 'mine, added')
            put('o.files/image-of-user.jpg', 'mine, not named like the images of Word')
            assert.deepEqual(await p, { ok: false, v: `${prefix}TimeoutError: conversion exceeded 2000 ms (Word instance is terminated)` })

            assert.deepEqual(copied.sort(), ['o.files/image001.jpg', 'o.files/image007.jpg', 'o.html'])
            assert.deepEqual(tree().map((v) => v.slice(0, 2)), [
                ['o.files'],
                ['o.files/image-of-user.jpg', 'mine, not named like the images of Word'],
                ['o.files/image001.jpg', 'OLD1'],
                ['o.files/image007.jpg', 'OLD7'],
                ['o.files/mysub'],
                ['o.files/mysub/image001.jpg', 'mine in sub'],
                ['o.files/user-added.txt', 'mine, added'],
                ['o.files/user-notes.txt', 'mine, changed'],
                ['o.html', 'OLD'],
            ])
        })

        it('a successful conversion replaces the files of the same name only, keeps every other file, and leaves no temp folder', async function() {
            putOld()
            assert.deepEqual(await call(), { ok: true, v: 'ok' })
            assert.deepEqual(tree().map((v) => v.slice(0, 2)), [
                ['o.files'],
                ['o.files/image001.jpg', 'OLD1'], //替身成功時只寫主檔: 本套件自己不刪不改附屬資料夾內之檔
                ['o.files/image007.jpg', 'OLD7'],
                ['o.files/mysub'],
                ['o.files/mysub/image001.jpg', 'mine in sub'],
                ['o.files/user-notes.txt', 'mine'],
                ['o.html', html],
            ])
        })

        it('finds the folder of the images by the name of fpOut without its last extension, whatever suffix Word uses for its language, and touches no other folder', async function() {
            let fp = path.join(fdOut, 'v1.2.HTM')
            put('v1.2.HTM', 'OLD')
            put('v1.2.files/image001.jpg', 'OLD1')
            let others = ['v1.files/image001.jpg', 'v1.2.HTM.files/image001.jpg', 'v1.2_old/image001.jpg', 'xv1.2.files/image001.jpg']
            others.forEach((v) => put(v, 'other'))
            let before = tree()
            let copied = []
            let r = await withFs('copyFileSync', (org, as) => {
                copied.push(path.relative(fdOut, as[0]).replace(/\\/g, '/'))
                return org(...as)
            }, () => call('FAKE-PART fail', {}, fp))
            assert.deepEqual(r, { ok: false, v: `${prefix}fake save failure` })
            assert.deepEqual(tree(), before)
            assert.deepEqual(copied, ['v1.2.HTM', 'v1.2.files/image001.jpg']) //只備份可能被覆寫者

            //他種語言之Word: 尾碼不同, 作法相同
            for (let v of ['_files', '-Dateien', '_fichiers', '_archivos']) {
                put(`w${v}/image001.png`, 'OLD1')
                copied = []
                await withFs('copyFileSync', (org, as) => {
                    copied.push(path.relative(fdOut, as[0]).replace(/\\/g, '/'))
                    return org(...as)
                }, () => call('FAKE-FAIL', {}, path.join(fdOut, 'w.html')))
                assert.deepEqual(copied, [`w${v}/image001.png`], v)
                fs.rmSync(path.join(fdOut, `w${v}`), { recursive: true })
            }
        })

        it('keeps the previous file name as it is on disk when fpOut is given in another letter case or by its 8.3 short name', async function() {
            fs.mkdirSync(fdOut, { recursive: true })
            put('Long Report Name.html', 'OLD')
            fs.mkdirSync(path.join(fdOut, 'Long Report Name.files'))
            put('Long Report Name.files/image001.jpg', 'OLD1')
            let before = tree()

            //fnShort, 8.3短名(磁碟區未啟用者為空字串, 該案略過)
            let fnShort = path.basename(String(execSync('for %i in ("Long Report Name.html") do @echo %~nxsi', { cwd: fdOut, encoding: 'latin1', windowsHide: true })).trim())
            for (let fn of ['LONG REPORT NAME.HTML', ...(fnShort.includes('~') ? [fnShort] : [])]) {
                let r = await call('FAKE-PART fail', {}, path.join(fdOut, fn))
                assert.deepEqual(r, { ok: false, v: `${prefix}fake save failure` }, fn)
                assert.deepEqual(tree().filter((v) => /^Long Report/i.test(v)), before.filter((v) => /^Long Report/i.test(v)), fn)
            }
        })

        it('makes no temp folder when there is no previous output', async function() {
            let made = []
            await withFs('mkdirSync', (org, as) => {
                made.push(path.basename(String(as[0])))
                return org(...as)
            }, () => call())
            assert.deepEqual(made.filter((v) => v.startsWith('~')), [])
        })

        it('does not start the converter when the previous output can not be backed up: unreadable file, unreadable folder, or no temp folder; the previous output is kept', async function() {
            await call() //取得執行檔
            for (let [name, isTarget, code, want] of [
                ['copyFileSync', (p) => p === fpOut, 'EACCES', 'EACCES'],
                ['copyFileSync', (p) => path.basename(p) === 'image007.jpg', 'EPERM', 'EPERM'],
                ['readdirSync', (p) => p === path.join(fdOut, 'o.files'), 'EACCES', 'EACCES'],
                ['mkdirSync', (p) => /^~\w{6}$/.test(path.basename(p)), 'EEXIST', 'EEXIST'],
                ['mkdirSync', (p) => /^~\w{6}$/.test(path.basename(p)), undefined, 'UNKNOWN'],
            ]) {
                fs.rmSync(fdOut, { recursive: true })
                putOld()
                fk.reset()
                let before = tree()
                let r = await withFs(name, (org, as) => (isTarget(String(as[0])) ? failWith(code) : org(...as)), () => call())
                assert.deepEqual(r, { ok: false, v: `failed to back up the previous output files (code ${want})` }, `${name} ${code}`)
                assert.deepEqual(tree(), before, `${name} ${code}`)
                assert.equal(fk.runs().length, 0, `${name} ${code}`)
            }
        })

        it('neither uses nor removes a folder of someone else that has the name of its temp folder', async function() {
            await call()
            fs.rmSync(fdOut, { recursive: true })
            putOld()
            fk.reset()
            let fdOther = ''
            let r = await withFs('mkdirSync', (org, as) => {
                if (fdOther === '' && /^~\w{6}$/.test(path.basename(String(as[0])))) {
                    fdOther = String(as[0])
                    org(fdOther)
                    fs.writeFileSync(path.join(fdOther, 'other.txt'), 'other')
                }
                return org(...as)
            }, () => call('FAKE-PART fail'))
            assert.deepEqual(r, { ok: false, v: 'failed to back up the previous output files (code EEXIST)' })
            assert.equal(fk.runs().length, 0)
            assert.deepEqual(fs.readdirSync(fdOther), ['other.txt'])
            assert.equal(fs.readFileSync(fpOut, 'utf8'), 'OLD')
        })

        it('does not start the converter when an old image is a link: the file it points to is not touched (the link is simulated, since creating one needs a privilege)', async function() {
            await call()
            fs.rmSync(fdOut, { recursive: true })
            putOld()
            fk.reset()
            let before = tree()
            let r = await withFs('lstatSync', (org, as) => {
                let st = org(...as)
                return String(as[0]) === path.join(fdOut, 'o.files', 'image001.jpg') ? Object.assign(st, { isSymbolicLink: () => true, isFile: () => false }) : st
            }, () => call('FAKE-PART fail'))
            assert.deepEqual(r, { ok: false, v: 'failed to back up the previous output files (code EINVAL)' })
            assert.deepEqual(tree(), before)
            assert.equal(fk.runs().length, 0)
        })

        it('does not take a previous fpOut whose state can not be read for a missing one', async function() {
            await call()
            fs.rmSync(fdOut, { recursive: true })
            putOld()
            fk.reset()
            let before = tree()

            //入口檢測以lstatSync判定, 狀態戳以statSync(bigint)讀取: 只使後者失敗
            let r = await withFs('statSync', (org, as) => (String(as[0]) === fpOut && as[1] && as[1].bigint && new Error().stack.includes('getFileStamp') ? failWith('EPERM') : org(...as)), () => call('FAKE-NOWRITE'))
            assert.deepEqual(r, { ok: false, v: 'failed to back up the previous output files (code UNKNOWN)' })
            assert.deepEqual(tree(), before)
            assert.equal(fk.runs().length, 0)
        })

        it('says so when a previous file can not be restored, and keeps its copy beside fpOut under its own name', async function() {
            putOld()
            let r = await withFs('renameSync', (org, as) => (String(as[1]) === fpOut ? failWith('EACCES') : org(...as)), () => call('FAKE-PART fail'))
            let m = /^\[E_CONVERT_FAILED\] fake save failure; 1 previous output file\(s\) can not be restored and are kept in the folder (~\w{6}) beside fpOut$/.exec(r.v)
            assert.notEqual(m, null, r.v)
            assert.equal(fs.readFileSync(path.join(fdOut, m[1], 'o.html'), 'utf8'), 'OLD')
            assert.equal(fs.readFileSync(path.join(fdOut, 'o.files', 'image001.jpg'), 'utf8'), 'OLD1') //其餘照常還原
        })

        it('says so when a file written by the failed conversion can not be removed', async function() {
            let isTarget = (p) => path.basename(String(p)) === 'image002.jpg'
            let f = (org, as) => (isTarget(as[0]) ? failWith('EACCES') : org(...as))
            let r = await withFs('rmSync', f, () => withFs('unlinkSync', f, () => call('FAKE-PART fail')))
            assert.deepEqual(r, { ok: false, v: `${prefix}fake save failure; 1 file(s) written by this conversion can not be removed` })
            assert.deepEqual(names(), ['o.files', 'o.files/image002.jpg'])
        })

        it('says so when the folder of the images can not be read after the failed conversion, and still restores the previous files', async function() {
            putOld()
            let n = 0
            let r = await withFs('readdirSync', (org, as) => {
                if (as[0] === path.join(fdOut, 'o.files')) {
                    n++
                    if (n > 1) { //第1次為備份時之讀取
                        failWith('EACCES')
                    }
                }
                return org(...as)
            }, () => call('FAKE-PART fail'))
            assert.deepEqual(r, { ok: false, v: `${prefix}fake save failure; 1 file(s) written by this conversion can not be removed` })
            assert.deepEqual(['o.html', 'o.files/image001.jpg'].map((v) => fs.readFileSync(path.join(fdOut, v), 'utf8')), ['OLD', 'OLD1'])
        })

        it('tries an occupied file 8 more times, 1.8 seconds in total, before giving up: when backing up, restoring, removing a written file, and removing the temp folder', async function() {
            await call()
            let reTemp = /^~\w{6}$/
            let base = (v) => path.basename(String(v))
            let failed = `${prefix}fake save failure`
            for (let [step, name, isTarget, want] of [
                ['back up', 'renameSync', (as) => reTemp.test(base(path.dirname(String(as[1])))), 'failed to back up the previous output files (code EBUSY)'],
                ['restore', 'renameSync', (as) => as[1] === fpOut, `${failed}; 1 previous output file(s) can not be restored and are kept in the folder ~ beside fpOut`],
                ['remove a file', 'unlinkSync', (as) => base(as[0]) === 'image002.jpg', `${failed}; 1 file(s) written by this conversion can not be removed`],
                ['remove the temp folder', 'rmSync', (as) => reTemp.test(base(as[0])), failed],
            ]) {
                fs.rmSync(fdOut, { recursive: true })
                putOld()

                //只有替身所造之占用不實際等待, 記下所要求之毫秒; 其他等待照常
                let waits = []
                let isFake = false
                let orgWait = Atomics.wait
                Atomics.wait = (...as) => {
                    if (!isFake) {
                        return orgWait(...as)
                    }
                    isFake = false
                    waits.push(as[3])
                    return 'timed-out'
                }
                let n = 0
                let r = null
                try {
                    r = await withFs(name, (org, as) => {
                        if (isTarget(as)) {
                            n++
                            isFake = n < 9 //第9次失敗後即放棄, 不再等待
                            failWith('EBUSY')
                        }
                        return org(...as)
                    }, () => call('FAKE-PART fail'))
                }
                finally {
                    Atomics.wait = orgWait
                }
                assert.deepEqual({ ok: r.ok, v: String(r.v).replace(/~\w{6}/, '~') }, { ok: false, v: want }, step)
                assert.equal(n, 9, step)
                assert.deepEqual(waits, [50, 100, 150, 200, 250, 300, 350, 400], step)
            }
        })

        it('R-CONVERT-QUEUE-01 two calls with the same output do not overlap: the second one backs up what the first one wrote', async function() {
            await call()
            put('o.html', 'OLD')
            let copied = []
            let rs = await withFs('copyFileSync', (org, as) => {
                copied.push(fs.readFileSync(as[0], 'utf8'))
                return org(...as)
            }, async () => {
                let fpA = path.join(fdW, 'a.docx')
                let fpB = path.join(fdW, 'b.docx')
                fs.writeFileSync(fpA, 'FAKE-SLOW 600')
                fs.writeFileSync(fpB, 'FAKE-PART fail')
                return await Promise.allSettled([WDocx2html(fpA, fpOut), WDocx2html(fpB, path.join(fdOut, 'O.HTML'))])
            })
            assert.deepEqual(rs.map((v) => v.value || v.reason), ['ok', `${prefix}fake save failure`])
            assert.deepEqual(copied, ['OLD', '<html>FAKE FAKE-SLOW 600</html>'])
            assert.equal(fs.readFileSync(fpOut, 'utf8'), '<html>FAKE FAKE-SLOW 600</html>') //後一次失敗, 還原為前一次之輸出
            assert.deepEqual(names(), ['o.html'])
        })

    })

})
