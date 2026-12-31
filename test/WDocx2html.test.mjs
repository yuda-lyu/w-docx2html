import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import { spawnSync, execFileSync } from 'child_process'
import w from 'wsemi'
import assert from 'assert'
import WDocx2html from '../src/WDocx2html.mjs'
import backupOutput from '../src/backupOutput.mjs'
import { setBinEnv } from './tools/binEnv.mjs'
import { genDocx, startGetHoldServer } from './tools/docxFixture.mjs'
import { sleep, wordPids, isAutomationWord, waitWordGone, killNewAutomationWords, listDisabledItems, listStartupItems, listRecoveryItems, clearDisabledItems, startHeldWord, startBorrower, startVisibleWordWatch } from './tools/wordInstance.mjs'


function isWindows() {
    return process.platform === 'win32'
}


describe('WDocx2html', function() {

    //check
    if (!isWindows()) {
        return
    }

    let fpOutTrue = `./test/docoutTrue.html`

    let fpIn = `./test/docin.docx`
    let fpOut = `./test/docout.html`
    let opt = {
        execFontGrow: 1,
    }

    //外部執行檔(規格 O1、O3): 不連外網, 以本機鏡像供檔, 快取放test/_tmp/
    let fdt = path.resolve('./test/_tmp/WDocx2html')
    let fdMirror = path.join(fdt, 'mirror')
    let fdCache = path.join(fdt, 'cache')
    let manifest = JSON.parse(fs.readFileSync('bin/manifest.json', 'utf8'))
    let entry = manifest.files[0]
    let envNames = ['W_BIN_CACHE', 'W_BIN_MIRROR', 'W_BIN_OFFLINE']
    let envOld = {}

    before(function() {
        fs.rmSync(fdt, { recursive: true, force: true })
        let fdSha = path.join(fdMirror, manifest.pkg, entry.sha256)
        fs.mkdirSync(fdSha, { recursive: true })
        fs.copyFileSync('bin/docx2html.exe', path.join(fdSha, entry.name))
        for (let k of envNames) {
            envOld[k] = process.env[k]
        }
        process.env.W_BIN_CACHE = fdCache
        process.env.W_BIN_MIRROR = fdMirror
        process.env.W_BIN_OFFLINE = '1'
    })

    after(function() {
        for (let k of envNames) {
            if (envOld[k] === undefined) {
                delete process.env[k]
            }
            else {
                process.env[k] = envOld[k]
            }
        }
        fs.rmSync(fdt, { recursive: true, force: true })
    })

    it('convert', async function() {
        await WDocx2html(fpIn, fpOut, opt)
        let r = fs.readFileSync(fpOut, 'utf8')
        let rr = fs.readFileSync(fpOutTrue, 'utf8')
        let b = r === rr
        w.fsDeleteFile(fpOut)
        assert.strict.deepEqual(true, b)

        //轉換所用之執行檔應已經由ensureBins自鏡像取得並放入快取<W_BIN_CACHE>/<套件>/<sha256>/<name>(規格 D3), 而非套件內src/docx2html.exe
        let fpCached = path.join(fdCache, manifest.pkg, entry.sha256, entry.name)
        assert.strict.equal(fs.existsSync(fpCached), true)
        assert.strict.equal(fs.statSync(fpCached).size, entry.size)
    })

    //execFontGrow以數字字串給(R-INPUT-04): 交給exe者為轉換後之數值, 故'1'與1同樣放大字型(改前原樣交出, exe以isinstance(int)判斷而不放大)
    //  前提: 不放大(0)之輸出與放大1次之輸出不同(docoutTrue.html為放大1次之輸出), 否則本案無鑑別力
    it('convert with execFontGrow given as the numeric string "1" grows the font like 1 (the converter gets a number)', async function() {
        let fpOut1 = `./test/docout-grow-str.html`
        let fpOut0 = `./test/docout-grow-zero.html`
        let r1 = null
        let r0 = null
        try {
            await WDocx2html(fpIn, fpOut1, { execFontGrow: '1' })
            await WDocx2html(fpIn, fpOut0, { execFontGrow: 0 })
            r1 = fs.readFileSync(fpOut1, 'utf8')
            r0 = fs.readFileSync(fpOut0, 'utf8')
        }
        finally {
            fs.rmSync(fpOut1, { force: true })
            fs.rmSync(fpOut0, { force: true })
            for (let fn of ['docout-grow-str_files', 'docout-grow-zero_files']) {
                fs.rmSync(path.join('./test', fn), { recursive: true, force: true })
            }
        }
        let rr = fs.readFileSync(fpOutTrue, 'utf8')
        assert.strict.equal(r0 !== rr, true, 'premise: growing 0 times must differ from growing once')
        assert.strict.equal(r1, rr)
    })

})


describe('WDocx2html Word instance isolation', function() {

    //check
    if (!isWindows()) {
        return
    }

    //規格: 主控排程第408項(dh408, 2026-11-10, 源自下游w-md2docx之調查; 範本為w-html2docx之hd408): 轉檔器每次另開獨立之Word實例(DispatchEx), 只結束本行程所開者, 輸入檔以唯讀開啟
    //  ①他行程已開之Word(含其未存內容)不被借用, 不被結束; ②兩行程並行轉檔(甲進行中乙完整轉完、同一輸入檔同時與錯開1.5秒)皆成功;
    //  ③例外路徑(輸出路徑無效, 輸入檔不存在)亦只結束自己之實例且不殘留WINWORD; ④本行程之實例被他行程(舊寫法Dispatch)連上並開文件時, 轉完不結束該實例;
    //  ⑤輸出路徑即輸入檔時照改前行為(同一錯誤, 輸入檔不變); ⑥⑦時限到時只結束自己所起之Word並清其殘留, 還原既有之輸出; ⑧另存進行中到時; ⑨該Word內有他行程之文件者不結束;
    //  ⑩兩實例同刻另存; ⑪不列入最近使用清單; ⑫附屬資料夾之名稱與README所載可用之路徑; ⑬轉檔失敗而Word停在對話框者亦結束之
    //  輸入為docx, 連結圖會跳出可見之訊息框而不能用以扣住轉檔: 以大量段落之docx配合execFontGrow次數使轉檔持續數秒至十餘秒, 並以可觀察條件同步(轉檔器之WINWORD出現; 借用者見到實例內文件數達1=輸入檔已開啟)
    //  他行程之Word以PowerShell經COM扮演(見tools/wordInstance.mjs), 一律隱藏; 本組須在無其他Word時執行(見before)

    let fdTmp = path.resolve('./test/_tmp/WDocx2html-word')
    let fdOut = path.join(fdTmp, 'out')

    //nParas, 重型docx之段落數; growLong, 其轉檔使用之execFontGrow次數(使轉檔持續十餘秒); growMid, 並行案使用者
    let nParas = 5000
    let growLong = 60
    let growMax = 180 //opt.execFontGrow之上限, 轉檔持續數十秒, 供時限案使用
    let growMid = 40

    //pre, 本組開始時已存在之WINWORD(須為空, 見before); null為本組未執行(略過或初始化前失敗), 此時after不結束任何WINWORD
    let pre = null

    //restoreBinEnv, docx2html.exe自本機鏡像(取自repo內bin/)取得, 不連外網
    let restoreBinEnv = null

    //watch, 可見Word視窗之監看(規格: 不得開啟可見之Word視窗)
    let watch = null

    //prog, docx2html.exe之路徑(直接呼叫用)
    let prog = null

    //png, 1×1之PNG
    let png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64')

    //msgTooLong, 路徑過長而Word沒有回傳文件時, 轉檔器之訊息(R-WORD-16)
    let msgTooLong = 'Word returned no document and no reason, a common cause is that the full path is too long (Word opens paths of up to 259 characters)'

    let fpStopOf = (name) => {
        return path.join(fdTmp, `${name}.stop`)
    }

    //longPath, 於fd之下(必要時加一層資料夾)取完整路徑恰為n字元之檔名(單一名稱至多200餘字元), 其資料夾先建立
    let longPath = (fd, n, ext) => {
        let rest = n - fd.length - ext.length
        let fdSub = rest > 200 ? path.join(fd, 's'.repeat(100)) : fd
        fs.mkdirSync(fdSub, { recursive: true })
        let fp = path.join(fdSub, 'x'.repeat(n - fdSub.length - 1 - ext.length) + ext)
        assert.strict.deepEqual(n, fp.length)
        return fp
    }

    //pyReady, 本機有python與pywin32(以轉檔器之python程式載入之案所需)
    let pyReady = () => {
        return spawnSync('python', ['-I', '-c', 'import pythoncom, win32com'], { windowsHide: true, timeout: 60000 }).status === 0
    }

    //leftAt, 指向fd之下各檔之停用項目, 開檔中之紀錄與文件復原紀錄(強制結束所留者); 須於起其他Word之前列出(見listRecoveryItems)
    let leftAt = (fd) => {
        return [...listDisabledItems(), ...listStartupItems(), ...listRecoveryItems()].filter((v) => v.fp.toLowerCase().startsWith(fd.toLowerCase()))
    }

    //listTree, fd之下全部檔與資料夾之相對路徑, 檔案另含修改時間與雜湊
    let listTree = (fd) => {
        return fs.readdirSync(fd, { recursive: true, withFileTypes: true }).map((d) => {
            let fp = path.join(d.parentPath, d.name)
            return `${path.relative(fd, fp)}${d.isDirectory() ? '\\' : ` ${fs.statSync(fp).mtimeMs} ${crypto.createHash('sha256').update(fs.readFileSync(fp)).digest('hex')}`}`
        }).sort()
    }

    //convert, 以WDocx2html轉檔, 回傳{ ok, v }(v為resolve值或reject值), 不拋錯
    let convert = (fpIn, fpOut, opt) => {
        return WDocx2html(fpIn, fpOut, opt).then((v) => ({ ok: true, v })).catch((v) => ({ ok: false, v }))
    }

    //genHeavy, 首段為單詞標記marker, 其後nParas個填充段落之docx
    let genHeavy = (name, marker) => {
        let texts = [marker]
        for (let i = 0; i < nParas; i++) {
            texts.push(`filler paragraph ${i} lorem ipsum dolor sit amet consectetur adipiscing elit`)
        }
        return genDocx(path.join(fdTmp, `${name}.docx`), texts)
    }

    //startConv, 以WDocx2html轉檔(本套件之對外API), 立即回傳狀態物件c, c.p於轉檔結束時resolve為c, 不拋錯
    let startConv = (fpIn, name, grow = 0) => {
        let fpOut = path.join(fdOut, `${name}.html`)
        let c = { ok: false, err: '', fpOut, html: '', done: false, p: null }
        c.p = WDocx2html(fpIn, fpOut, { execFontGrow: grow })
            .then((v) => {
                c.ok = v === 'ok'
            })
            .catch((e) => {
                c.err = String(e)
            })
            .then(() => {
                if (fs.existsSync(fpOut)) {
                    c.html = fs.readFileSync(fpOut, 'utf8').replace(/\s+/g, ' ')
                }
                c.ok = c.ok && c.html !== ''
                c.done = true
                return c
            })
        return c
    }

    //runExe, 直接呼叫轉檔器(略過WDocx2html), 回傳{ status, out, err }; 轉檔器以標準輸出(utf-8)回報success或error: ...
    let runExe = (inp) => {
        let r = spawnSync(prog, [Buffer.from(JSON.stringify(inp), 'utf8').toString('base64')], { encoding: 'utf8', windowsHide: true, timeout: 120000 })
        return { status: r.status, out: String(r.stdout).trim(), err: String(r.stderr).trim() }
    }

    //newPids, 本組開始後新出現之WINWORD
    let newPids = () => {
        return wordPids().filter((v) => !pre.includes(v))
    }

    //untilHold, 等轉檔進行到Word向伺服器取範本; 轉檔先結束者回傳false
    let untilHold = async (srv, p) => {
        return Promise.race([srv.firstRequest().then(() => true), p.then(() => false)])
    }

    //untilNewWord, 等(except以外之)新WINWORD出現(即轉檔器所開之實例), 轉檔先結束則回傳false
    let untilNewWord = async (c, except = [], ms = 60000) => {
        let t0 = Date.now()
        while (Date.now() - t0 < ms) {
            if (newPids().filter((v) => !except.includes(v)).length > 0) {
                return true
            }
            if (c.done) {
                return false
            }
            await sleep(100)
        }
        return false
    }

    //assertHeldIntact, H於轉檔後仍在, 其後連續2次讀取之文件數(startHeldWord所開者)與未存文字皆不變, 自始無讀取失敗
    let assertHeldIntact = async (h) => {
        let i = h.lines.length
        for (let k = 0; k < 2; k++) {
            let { i: j, line } = await h.waitLine(/^(DOCS|ERR)/, i)
            assert.strict.deepEqual(`DOCS ${h.docs} ${h.text}`, line)
            i = j + 1
        }
        assert.strict.deepEqual([], h.lines.filter((v) => /^(ERR|STDERR|SPAWNERR)/.test(v)))
        assert.strict.deepEqual(true, wordPids().includes(h.pid), `held WINWORD ${h.pid}`)
    }

    //assertNoVisible, 規格: 自監看第iw行起無可見之Word視窗(等監看再完成一輪後判定)
    let assertNoVisible = async (iw) => {
        assert.strict.deepEqual([], await watch.visibleSince(iw))
    }

    before(async function() {
        this.timeout(120000)

        //前一組之轉檔器所開之Word可能仍在結束中
        await waitWordGone(wordPids().filter(isAutomationWord), 30000)

        //有其他Word(含使用者開啟者)時不跑本組: 修前(Dispatch)之轉檔器會借用並以不儲存結束之; ④之他行程以GetActiveObject連上時亦無法確定連上本行程之實例
        let pids = wordPids()
        if (pids.length > 0) {
            console.log(`skip [Word instance isolation]: other WINWORD is running(${pids.join(',')})`)
            this.skip()
        }
        pre = pids

        restoreBinEnv = setBinEnv('WDocx2html-word-bin')

        //並行轉檔前先取得轉檔器至快取, 免兩個轉檔同時寫快取
        prog = (await WDocx2html.ensureBins({ names: 'docx2html.exe' }))['docx2html.exe']

        fs.rmSync(fdTmp, { recursive: true, force: true })
        fs.mkdirSync(fdOut, { recursive: true })

        //先前被強制結束之Word所留下、指向本套件檔案之停用項目, 會使開檔跳出可見訊息框而停住, 先清除
        let rd = clearDisabledItems(path.resolve('.'))
        if (rd.removed.length > 0 || rd.failed.length > 0) {
            console.log(`Word disabled items under this package: ${JSON.stringify(rd)}`)
        }

        watch = await startVisibleWordWatch(fpStopOf('watch'))
    })

    after(async function() {
        this.timeout(60000)

        //nKilledByWatch, 監看結束之可見視窗所屬Word數(被強制結束者亦會留下停用項目)
        let nKilledByWatch = 0
        if (watch) {
            await watch.stop()
            nKilledByWatch = watch.lines.filter((v) => /^KILLED/.test(v)).length
        }

        //收尾: 只結束本組新出現且經COM自動化啟動之WINWORD(各案已斷言不殘留, 此處為失敗時之清理); 有強制結束者(含監看所結束者)再清其可能留下之停用項目
        if (pre !== null) {
            let rk = await killNewAutomationWords(pre)
            if (rk.killed.length > 0 || nKilledByWatch > 0) {
                let rd = clearDisabledItems(path.resolve('.'))
                console.log(`cleanup: killed WINWORD ${JSON.stringify(rk)}, Word disabled items ${JSON.stringify(rd)}`)
            }
        }
        if (restoreBinEnv) {
            restoreBinEnv()
        }
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    it('①他行程已開之Word(含未存文件)不被借用亦不被結束: 轉檔期間另起WINWORD, 轉完原實例仍在且文件數與未存文字不變, 轉檔器之WINWORD不殘留', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let h = await startHeldWord(fpStopOf('held1'))
        try {
            let c = startConv(genHeavy('held1', 'MarkHeld1'), 'held1', growLong)

            //規格①: 轉檔進行中有H以外之WINWORD, 即轉檔器另起之實例(未借用H)
            assert.strict.deepEqual(true, await untilNewWord(c, [h.pid]), 'conversion ended before another WINWORD appeared')
            let during = newPids()
            assert.strict.deepEqual(true, during.includes(h.pid) && during.filter((v) => v !== h.pid).length >= 1, JSON.stringify({ during, held: h.pid }))
            let mine = during.filter((v) => v !== h.pid)
            let r = await c.p

            //規格①: 轉檔成功, 輸出含來源內容
            assert.strict.deepEqual(true, r.ok, r.err)
            assert.strict.deepEqual(true, r.html.includes('MarkHeld1'))

            //規格①: 轉完H仍在, 文件數與未存文字不變
            await assertHeldIntact(h)

            //規格③: 轉檔器所開之WINWORD轉完即結束
            assert.strict.deepEqual([], await waitWordGone(mine))
        }
        finally {
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))

        //規格: 不得開啟可見之Word視窗
        await assertNoVisible(iw)
    })

    it('③例外路徑亦只結束自己之實例: 輸出路徑無效(文件已開啟後失敗)、輸入檔不存在皆回報error且不產生輸出檔, 他行程之Word仍在且文件不變, 轉檔器之WINWORD不殘留', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let h = await startHeldWord(fpStopOf('held3'))
        try {
            let fpOk = genDocx(path.join(fdTmp, 'ok.docx'), ['MarkFail'])

            //(a)輸出路徑無效: 輸入檔已開啟後SaveAs2失敗, (b)輸入檔不存在: 開啟失敗(訊息含該檔名)
            //  規格(R-CONVERT-RESULT-01): 離開碼1, 標準輸出只有一行`error: <原因>`, 為utf-8(不亂碼)
            let cases = [
                ['saveas', { fpIn: fpOk, fpOut: path.join(fdTmp, 'no-such-dir', 'o.html'), execFontGrow: 0 }, ''],
                ['open', { fpIn: path.join(fdTmp, 'no-such.docx'), fpOut: path.join(fdOut, 'o.html'), execFontGrow: 0 }, 'no-such.docx'],
            ]
            for (let [name, inp, fn] of cases) {
                let rb = runExe(inp)
                assert.strict.deepEqual(true, rb.out.startsWith('error: ') && rb.out.includes(fn), `${name}: ${rb.status} ${rb.out} ${rb.err}`)
                assert.strict.deepEqual([1, 1, true, false], [rb.status, rb.out.split('\n').length, rb.out.includes('Microsoft Word'), rb.out.includes('\uFFFD')], `${name}: ${rb.status} ${rb.out} ${rb.err}`)
                assert.strict.deepEqual(false, fs.existsSync(inp.fpOut), name)

                //規格③: 每一例外之後他行程之Word皆仍在且文件不變
                await assertHeldIntact(h)
            }

            //(c)來源之完整路徑過長(R-WORD-16): Word不拋錯而回傳空值, 轉檔器回報明確之原因(不含路徑); 259字元者可轉檔
            for (let [n, ok] of [[259, true], [261, false], [300, false]]) {
                let fp = longPath(path.join(fdTmp, 'long'), n, '.docx')
                fs.copyFileSync(fpOk, fp)
                let inp = { fpIn: fp, fpOut: path.join(fdOut, `long-${n}.html`), execFontGrow: 0 }
                let rc = runExe(inp)
                assert.strict.deepEqual(ok ? [0, 'success'] : [1, `error: ${msgTooLong}`], [rc.status, rc.out], `${n}`)
                assert.strict.deepEqual(ok, fs.existsSync(inp.fpOut), `${n}`)
                await assertHeldIntact(h)
            }

            //規格(R-WORD-16): 經WDocx2html者之原因相同
            assert.strict.deepEqual({ ok: false, v: `[E_CONVERT_FAILED] ${msgTooLong}` }, await convert(longPath(path.join(fdTmp, 'long'), 261, '.docx'), path.join(fdOut, 'long-api.html')))

            //規格③: 轉檔器所開之WINWORD皆已結束
            assert.strict.deepEqual([], await waitWordGone(newPids().filter((v) => v !== h.pid)))
        }
        finally {
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('②兩行程交錯轉檔: 甲轉檔進行中時乙完整轉完一份, 兩者皆成功且輸出完整, 不殘留WINWORD', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let a = startConv(genHeavy('interleaveA', 'MarkInterleaveA'), 'interleaveA', growLong)

        //甲之Word已啟動(轉檔進行中)
        assert.strict.deepEqual(true, await untilNewWord(a), 'conversion A ended before its WINWORD appeared')
        let b = startConv(genDocx(path.join(fdTmp, 'interleaveB.docx'), ['MarkInterleaveB']), 'interleaveB', 0)
        await b.p

        //乙轉完時甲仍在進行(兩者確實交錯)
        assert.strict.deepEqual(false, a.done, 'conversion A ended before B did')
        await a.p

        //規格②: 兩者皆成功, 各自輸出含其來源內容且不含對方之內容
        assert.strict.deepEqual([true, true], [a.ok, b.ok], JSON.stringify({ A: a.err, B: b.err }))
        assert.strict.deepEqual([true, false], [a.html.includes('MarkInterleaveA'), a.html.includes('MarkInterleaveB')])
        assert.strict.deepEqual([true, false], [b.html.includes('MarkInterleaveB'), b.html.includes('MarkInterleaveA')])

        //規格③: 不殘留WINWORD
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('②兩行程並行轉檔同一輸入檔(同時開始、錯開1.5秒, 各2次): 皆成功且輸出完整, 每次結束後不殘留WINWORD', async function() {
        this.timeout(900000)
        let iw = watch.lines.length
        let fpIn = genHeavy('race', 'MarkRace')
        let rs = []
        for (let rep = 0; rep < 2; rep++) {
            for (let off of [0, 1500]) {
                let name = `race-${off}-${rep}`

                //maxWord, 轉檔期間同時存在之轉檔器WINWORD數(取樣觀察, 用以確認兩個實例確有重疊)
                let maxWord = 0
                let smp = { on: true }
                let sampler = (async () => {
                    while (smp.on) {
                        maxWord = Math.max(maxWord, newPids().length)
                        await sleep(300)
                    }
                })()

                //off為情境參數(乙晚甲off毫秒開始), 非同步點
                let [a, b] = await Promise.all([
                    startConv(fpIn, `${name}-a`, growMid).p,
                    sleep(off).then(() => startConv(fpIn, `${name}-b`, growMid).p),
                ])
                smp.on = false
                await sampler
                let full = (c) => c.ok && c.html.includes('MarkRace')
                let left = await waitWordGone(newPids())
                rs.push({ name, a: full(a) || a.err, b: full(b) || b.err, maxWord, left })
            }
        }

        //規格②: 0失敗, 兩轉檔各自一個實例且期間重疊(同一輸入檔, 輸入檔以唯讀開啟故不跳「檔案使用中」); 規格③: 每次結束後不殘留WINWORD
        assert.strict.deepEqual([], rs.filter((v) => v.a !== true || v.b !== true || v.maxWord < 2 || v.left.length > 0), JSON.stringify(rs))
        await assertNoVisible(iw)
    })

    it('④本行程之Word被他行程(舊寫法Dispatch)連上並開文件時: 轉檔成功, 轉完不結束該實例, 對方之文件保留, 對方用畢結束後不殘留', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let b = null
        let x = []
        let c = startConv(genHeavy('borrowed', 'MarkBorrowed'), 'borrowed', growLong)
        try {

            //x, 轉檔器之實例(本組開始時無其他Word, 故此時僅此一個)
            assert.strict.deepEqual(true, await untilNewWord(c), 'conversion ended before its WINWORD appeared')
            x = newPids()
            assert.strict.deepEqual(1, x.length, JSON.stringify(x))

            //他行程以GetActiveObject連上(轉檔器之Word啟動需時, 有界重試), 待實例內文件數達1(輸入檔已開啟)後新增文件、寫入未存文字
            b = startBorrower(fpStopOf('borrower'), { text: 'unsaved-text-of-the-borrowing-client-408', attachMs: 30000, waitDocs: 1 })
            let { line } = await b.waitLine(/^(ADDED|NOATTACH|VISIBLE|EXIT)/)
            assert.strict.deepEqual('ADDED', line, b.lines.join(' / '))

            //對方新增文件時轉檔仍在進行(其後轉檔器收尾才盤點實例內他人之文件)
            assert.strict.deepEqual(false, c.done, 'conversion ended before the borrower added its document')
            await c.p

            //規格④: 轉檔成功, 輸出不含對方文件之文字
            assert.strict.deepEqual(true, c.ok, c.err)
            assert.strict.deepEqual([true, false], [c.html.includes('MarkBorrowed'), c.html.includes(b.text)])

            //規格④: 對方於轉完後仍持有其同一份文件(文件數1, 以其文件參考讀得其未存文字), 即實例與該文件皆未被轉檔器關閉
            let { line: lt } = await b.waitLine(/^(TEXTSET|SETFAIL|EXIT)/)
            assert.strict.deepEqual('TEXTSET', lt, b.lines.join(' / '))
            await b.stop()
            assert.strict.deepEqual(true, b.lines.includes(`DOCS 1 ${b.text}`), b.lines.join(' / '))
            b = null
        }
        finally {
            if (b) {
                await b.stop()
            }
            await c.p
        }

        //對方用畢以Quit結束該實例, 不殘留
        assert.strict.deepEqual([], await waitWordGone(x))
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑤輸出路徑即輸入檔時照改前行為: 回報與改前相同之error(儲存與開啟中之檔同名), 輸入檔不變, 不殘留WINWORD', async function() {
        this.timeout(180000)
        let iw = watch.lines.length

        //規格(不得改變轉檔之輸出與對外API): 改前fpOut與fpIn同檔時Word回報error(wdmain11.chm 25774, -2146821994), 輸入檔不變; 此為改前行為之保留測試(修前修後皆綠)
        //  轉檔器於此情境仍以可寫開啟(isSamePath例外, 同範本w-html2docx之同檔例外); 於Word 16.0唯讀開啟亦得同一error, 故本案無法區分兩者(變異體「一律唯讀」存活, 屬等價變異)
        let fp = path.join(fdTmp, 'same-path.docx')
        fs.copyFileSync(path.resolve('./test/docin.docx'), fp)
        let bytes = fs.readFileSync(fp)
        let rb = runExe({ fpIn: fp, fpOut: fp, execFontGrow: 0 })
        assert.strict.deepEqual(true, rb.out.startsWith('error: ') && rb.out.includes('-2146821994'), `${rb.status} ${rb.out} ${rb.err}`)
        assert.strict.deepEqual(1, rb.status)
        assert.strict.deepEqual(true, bytes.equals(fs.readFileSync(fp)))
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    //stages, 時限案之兩種到時時點: 放大字型期間(大檔逐次放大), 開檔期間(Word向伺服器取附加範本而被扣住)
    let stages = [
        { no: '⑥', name: '放大字型期間', key: 'grow', grow: growMax },
        { no: '⑦', name: '開檔期間', key: 'open', grow: 0 },
    ]
    for (let c of stages) {
        it(`${c.no}時限於${c.name}到(R-WORD-08, 09, 11, R-CONVERT-WRITE-02): 轉檔器結束自己所起之Word並reject可辨認為逾時之訊息; 他行程之Word不受影響, 既有之輸出不變, 不留暫存檔與停用項目, 同一輸入檔隨即可再轉檔`, async function() {
            this.timeout(240000)
            let iw = watch.lines.length
            let h = await startHeldWord(fpStopOf(`held-${c.key}`))
            let srv = c.key === 'open' ? await startGetHoldServer() : null
            let fdT = path.join(fdTmp, `timeout-${c.key}`)
            let fpIn = srv ? genDocx(path.join(fdT, 'in.docx'), ['MarkTimeout'], { templateUrl: srv.url }) : genHeavy(`timeout-${c.key}/in`, 'MarkTimeout')
            let fpOut = path.join(fdT, 'o.html')
            fs.writeFileSync(fpOut, 'OLD')
            fs.mkdirSync(path.join(fdT, 'o.files'))
            fs.writeFileSync(path.join(fdT, 'o.files', 'image001.png'), 'OLD IMAGE')
            let tree = listTree(fdT)
            try {
                let p = convert(fpIn, fpOut, { execFontGrow: c.grow, timeout: 5000 })
                if (srv) {
                    assert.strict.deepEqual(true, await untilHold(srv, p), `conversion ended before Word requested the template: ${JSON.stringify(srv.log)}`)
                }
                let r = await p

                //規格: 拒絕訊息可辨認為逾時, 並寫明Word已結束
                assert.strict.deepEqual({ ok: false, v: '[E_CONVERT_FAILED] TimeoutError: conversion exceeded 5000 ms (Word instance is terminated)' }, r)

                //規格: 自己之WINWORD不留, 他行程之Word仍在且文件不變
                assert.strict.deepEqual([], await waitWordGone(newPids().filter((v) => v !== h.pid)))
                await assertHeldIntact(h)

                //規格: 既有之輸出不變, 不留暫存檔, 不留停用項目, 開檔中之紀錄與文件復原紀錄
                assert.strict.deepEqual(tree, listTree(fdT))
                assert.strict.deepEqual([], leftAt(fdTmp))

                //規格: 同一輸入檔隨即可再轉檔成功
                if (srv) {
                    srv.release()
                }
                assert.strict.deepEqual({ ok: true, v: 'ok' }, await convert(fpIn, fpOut, { execFontGrow: 0 }))
                assert.strict.deepEqual(true, fs.readFileSync(fpOut, 'utf8').includes('MarkTimeout'))
                assert.strict.deepEqual(['in.docx', 'o.files', 'o.html'], fs.readdirSync(fdT).sort())
                assert.strict.deepEqual([], leftAt(fdTmp))
                await assertHeldIntact(h)
            }
            finally {
                if (srv) {
                    await srv.close()
                }
                await h.stop()
            }
            assert.strict.deepEqual([], await waitWordGone(newPids()))
            await assertNoVisible(iw)
        })
    }

    it('⑧時限於Word另存進行中到(R-WORD-08, 11, R-CONVERT-WRITE-02): 結束自己所起之Word並以逾時結束, 既有之輸出(含圖)還原, 不留Word之暫存檔; 他行程之Word正開啟同一輸入檔者, 其文件復原紀錄不動', async function() {
        this.timeout(240000)
        if (!pyReady()) {
            console.log('skip [⑧]: python with pywin32 is not available')
            this.skip()
        }
        let iw = watch.lines.length

        //以轉檔器之python程式載入, 於大檔之另存寫出圖之暫存檔時始令其到時(以輸出夾之變化認定, 不以時間猜測); 既有之輸出由真Word產生, 保全與還原用本套件之backupOutput
        let fdS = path.join(fdTmp, 'timeout-saving')
        let fpIn = genDocx(path.join(fdS, 'in.docx'), ['MarkSaving'], { image: png })
        let fpOut = path.join(fdS, 'o.html')
        assert.strict.deepEqual({ ok: true, v: 'ok' }, await convert(fpIn, fpOut, {}))
        let tree = listTree(fdS)
        assert.strict.deepEqual(4, tree.length, JSON.stringify(tree)) //in.docx, o.html, o.files, 其內之圖
        assert.strict.deepEqual([], await waitWordGone(newPids()))

        //他行程之Word唯讀開啟同一輸入檔: 其文件復原紀錄(路徑同, 行程代號不同)於轉檔器清理時須保留
        let h = await startHeldWord(fpStopOf('held-saving'), { fpRead: fpIn })
        let rec0 = listRecoveryItems()
        let r = null
        let bk = backupOutput(fpOut)
        try {
            assert.strict.deepEqual([[Number(h.pid), fpIn]], rec0.map((v) => [v.pid, v.fp]))
            assert.strict.deepEqual('', bk.msg)
            r = spawnSync('python', ['-I', '-B', path.resolve('./test/tools/saveTimeoutProbe.py'), path.resolve('./srcPython/docx2html.py'), fpIn, fpOut], { encoding: 'utf8', windowsHide: true, timeout: 180000 })
            assert.strict.deepEqual(rec0, listRecoveryItems(), r.stderr)
            await assertHeldIntact(h)
        }
        finally {
            await h.stop()
        }

        //left, Word結束後留下之另存用檔(圖之副檔名依來源而定, 只取主檔名)
        let left = fs.readdirSync(fdS, { recursive: true }).filter((v) => v.endsWith('_')).map((v) => path.basename(v).replace(/^(image\d+\.).*/, '$1')).sort()
        assert.strict.deepEqual(1, r.status, `${r.stdout} ${r.stderr}`)
        assert.strict.match(r.stdout.trim(), /^error: TimeoutError: conversion exceeded \d+ ms$/)

        //前提: 到時當下確在另存中, 且結束後Word之另存用檔確留在輸出夾, 否則本案空過
        assert.strict.match(r.stderr, /^expired while saving: .*o\.files\/image001\.\w+_ o\.htm_/im)
        assert.strict.deepEqual(['image001.', 'o.htm_'], left)
        assert.strict.deepEqual(true, r.stderr.includes('Word instance is terminated'), r.stderr)
        assert.strict.deepEqual('', bk.restore())
        assert.strict.deepEqual(tree, listTree(fdS), r.stderr)
        assert.strict.deepEqual([], leftAt(fdTmp))
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑨時限到時而實例內有他行程之文件(R-WORD-10): 不結束該Word, 於訊息寫明, 對方之文件保留而可續用', async function() {
        this.timeout(240000)
        let iw = watch.lines.length
        let b = null
        let x = []
        let fpOut = path.join(fdOut, 'timeout-borrowed.html')
        let done = false
        let p = convert(genHeavy('timeout-borrowed', 'MarkTimeoutBorrowed'), fpOut, { execFontGrow: growMax, timeout: 15000 })
        p.then(() => {
            done = true
        })
        try {

            //他行程於轉檔器開啟輸入檔後連上並新增文件, 其後仍在放大字型
            b = startBorrower(fpStopOf('borrower9'), { text: 'unsaved-text-of-the-borrowing-client-9', attachMs: 30000, waitDocs: 1 })
            let { line } = await b.waitLine(/^(ADDED|NOATTACH|VISIBLE|EXIT)/)
            assert.strict.deepEqual('ADDED', line, b.lines.join(' / '))
            assert.strict.deepEqual(false, done, 'conversion ended before the borrower added its document')
            x = newPids()
            assert.strict.deepEqual(1, x.length, JSON.stringify(x))
            let r = await p

            //規格: 仍以逾時reject, 訊息寫明保留之理由; 該WINWORD仍在, 不產生輸出檔
            assert.strict.deepEqual({ ok: false, v: '[E_CONVERT_FAILED] TimeoutError: conversion exceeded 15000 ms (Word instance is kept since 1 document(s) opened by another client)' }, r)
            assert.strict.deepEqual(x, newPids())
            assert.strict.deepEqual(false, fs.existsSync(fpOut))

            //規格: 對方仍持有其文件(以其文件參考讀得其未存文字); 對方用畢以Quit結束該實例
            let { line: lt } = await b.waitLine(/^(TEXTSET|SETFAIL|EXIT)/)
            assert.strict.deepEqual('TEXTSET', lt, b.lines.join(' / '))
            await b.stop()
            assert.strict.deepEqual(true, b.lines.some((v) => /^DOCS \d+ unsaved-text-of-the-borrowing-client-9$/.test(v)), b.lines.join(' / '))
            b = null
        }
        finally {
            if (b) {
                await b.stop()
            }
            await p
        }
        assert.strict.deepEqual([], await waitWordGone(x))
        assert.strict.deepEqual([], leftAt(fdTmp))
        await assertNoVisible(iw)
    })

    it('⑩兩個真實Word實例於同一刻另存html至同一資料夾(R-WORD-15, 10輪): 全部成功且輸出完整, 不殘留WINWORD', async function() {
        this.timeout(300000)
        if (!pyReady()) {
            console.log('skip [⑩]: python with pywin32 is not available')
            this.skip()
        }
        let iw = watch.lines.length

        //本案只驗並行之結果, 自然衝突率見帳本R-WORD-15; 重試之邏輯由unit-docx2html.test.mjs以假物件驗
        let fdR = path.join(fdTmp, 'save-race')
        fs.mkdirSync(fdR, { recursive: true })
        let r = spawnSync('python', ['-I', '-B', path.resolve('./test/tools/saveRaceProbe.py'), path.resolve('./srcPython/docx2html.py'), genDocx(path.join(fdTmp, 'save-race-src.docx'), ['MarkSaveRace'], { image: png }), fdR, '10'], { encoding: 'utf8', windowsHide: true, timeout: 240000 })
        assert.strict.deepEqual(0, r.status, `${r.stdout} ${r.stderr}`)
        let o = JSON.parse(String(r.stdout).trim().split(/\r?\n/).pop())
        assert.strict.deepEqual({ saves: 20, failed: [], bad: [], errs: [] }, { saves: o.saves, failed: o.failed, bad: o.bad, errs: o.errs })
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑪不列入最近使用清單(R-WORD-12): 轉檔後Word之各清單皆無輸入與輸出, 原有之項目不被擠掉', async function() {
        this.timeout(180000)
        let iw = watch.lines.length

        //mru, Word登錄內名稱含MRU之各機碼之全部檔案項目(只讀)
        let mru = () => {
            let out = execFileSync('reg', ['query', 'HKCU\\Software\\Microsoft\\Office\\16.0\\Word', '/s'], { encoding: 'latin1', windowsHide: true, maxBuffer: 64 * 1024 * 1024 })
            let rs = []
            let key = ''
            for (let l of out.split(/\r?\n/)) {
                if (/^HKEY_/.test(l)) {
                    key = l
                }
                else if (/\\(File|Place|User) MRU/i.test(key) && /REG_SZ/.test(l)) {
                    rs.push(l.replace(/^\s+\S+ \d+\s+REG_SZ\s+/, '').replace(/^(\[[^\]]*\])+\*?/, ''))
                }
            }
            return rs
        }

        //檔名取本次獨有之名稱: 清單之項目為路徑(非ASCII字元以系統字碼頁讀出為亂碼, 故以英數之檔名比對)
        let token = `mru${process.pid}${Date.now()}`
        let fdM = path.join(fdTmp, token)
        let fpIn = genDocx(path.join(fdM, `in-${token}.docx`), ['MarkMru'])
        let pre0 = mru()
        assert.strict.deepEqual({ ok: true, v: 'ok' }, await convert(fpIn, path.join(fdM, `out-${token}.html`), {}))
        assert.strict.deepEqual([], await waitWordGone(newPids())) //清單於Word結束時才寫入登錄
        let post0 = mru()
        assert.strict.deepEqual([], post0.filter((v) => v.includes(token)))
        assert.strict.deepEqual([], pre0.filter((v) => !post0.includes(v)))
        await assertNoVisible(iw)
    })

    it('⑫附屬資料夾為fpOut去最後之副檔名加.files(R-CONVERT-WRITE-02保全之對象), 主檔名含空白、#、%、點與非系統字碼頁之字元者亦同; 上層資料夾為帶副檔名之保留裝置名者可用(R-INPUT-05)', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let fpIn = genDocx(path.join(fdTmp, 'names.docx'), ['MarkNames'], { image: png })
        for (let name of ['a b#1%20.v2', '报告 é 😀']) {
            let fdN = path.join(fdTmp, 'names', String(name.length))
            let fpOut = path.join(fdN, `${name}.html`)
            assert.strict.deepEqual({ ok: true, v: 'ok' }, await convert(fpIn, fpOut, {}), name)
            assert.strict.deepEqual([`${name}.files`, `${name}.html`], fs.readdirSync(fdN).sort())
            let fns = fs.readdirSync(path.join(fdN, `${name}.files`))
            assert.strict.deepEqual([1, true], [fns.length, /^image001\.[a-z]+$/.test(fns[0])], JSON.stringify(fns))
        }

        //nul.txt等帶副檔名之保留裝置名作為資料夾: 作業系統容許建立者(Windows 11)即可寫入; 不容許者不在此驗
        let fdNul = path.join(fdTmp, 'names', 'nul.txt')
        let can = true
        try {
            fs.mkdirSync(fdNul)
        }
        catch (err) {
            can = false
        }
        if (can) {
            assert.strict.deepEqual({ ok: true, v: 'ok' }, await convert(fpIn, path.join(fdNul, 'o.html'), {}))
            assert.strict.deepEqual(['o.files', 'o.html'], fs.readdirSync(fdNul).sort())
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        await assertNoVisible(iw)
    })

    it('⑬轉檔失敗而Word停在對話框, 文件關不掉亦無法Quit者(R-WORD-02; 字級放大至Word無法顯示): 回報Word原來之錯誤, 返回時自己之WINWORD與對話框已不在, 不留文件復原紀錄與輸出; 他行程之Word不受影響, 同一輸入檔隨即可再轉檔', async function() {
        this.timeout(240000)
        let iw = watch.lines.length
        let fdT = path.join(fdTmp, 'stuck')
        let fpIn = path.join(fdT, 'in.docx')
        let fpOut = path.join(fdT, 'o.html')
        fs.mkdirSync(fdT)
        fs.copyFileSync('./test/docin.docx', fpIn)
        let h = await startHeldWord(fpStopOf('held-stuck'))
        try {
            let rec0 = listRecoveryItems()

            //規格: 不限時者亦須返回; 錯誤為放大字級時Word所拋者(scode -2146819189), 不是收尾之訊息
            let r = await convert(fpIn, fpOut, { execFontGrow: growMax, timeout: 0 })
            let pids = newPids()
            assert.strict.deepEqual([false, true, true], [r.ok, r.v.startsWith('[E_CONVERT_FAILED] (-2147352567, '), r.v.includes('-2146819189')], r.v)
            assert.strict.deepEqual(false, r.v.includes('Word instance'), r.v)

            //規格: 返回時(不另等待)自己之WINWORD已不在, 文件復原紀錄與轉檔前相同, 沒有輸出與暫存檔
            assert.strict.deepEqual([h.pid], pids)
            assert.strict.deepEqual(rec0, listRecoveryItems())
            assert.strict.deepEqual([], leftAt(fdTmp))
            assert.strict.deepEqual(['in.docx'], fs.readdirSync(fdT))
            await assertHeldIntact(h)

            //規格: 同一輸入檔隨即可再轉檔
            assert.strict.deepEqual({ ok: true, v: 'ok' }, await convert(fpIn, fpOut, {}))
        }
        finally {
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))

        //規格: 對話框不留在桌面(連續可見達5秒者即為留下)
        await assertNoVisible(iw)
    })

    it('⑭Word於開檔時拋錯而該檔其實已開啟者(R-WORD-02, 16; 文字之字級為1638點): 回報Word原來之錯誤, 返回後自己之WINWORD已不在, 不留文件復原紀錄, 輸出與可見視窗; 他行程之Word不受影響, 其後照常轉檔', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let fdT = path.join(fdTmp, 'raised')
        fs.mkdirSync(fdT)
        let fpIn = genDocx(path.join(fdT, 'in.docx'), ['Word instance raised'], { size: 1638 })
        let h = await startHeldWord(fpStopOf('held-raised'))
        try {
            let rec0 = listRecoveryItems()

            //同一輸入檔連續2次: 前一次若留下Word或停用項目, 後一次會停住
            for (let i = 0; i < 2; i++) {
                let t0 = Date.now()
                let { ok, v: err } = await convert(fpIn, path.join(fdT, 'o.html'), {})
                let r = { ok, err }
                let ms = Date.now() - t0

                //規格: 錯誤為開檔時Word所拋者(scode -2146822286, 「Word 無法開始事件」), 沒有收尾之說明(Word未被保留, 亦不需強制結束)
                assert.strict.deepEqual([false, true, false], [r.ok, r.err.includes('-2146822286'), r.err.includes('Word instance')], r.err)

                //規格: Word由轉檔器關閉文件後自行結束(不等收尾之上限30秒), 文件復原紀錄與轉檔前相同, 沒有輸出與暫存檔
                assert.strict.ok(ms < 30000, `${ms} ms`)
                assert.strict.deepEqual([], await waitWordGone(newPids().filter((v) => v !== h.pid), 10000))
                assert.strict.deepEqual(rec0, listRecoveryItems())
                assert.strict.deepEqual(['in.docx'], fs.readdirSync(fdT))
            }
            await assertHeldIntact(h)
            let fpOk = genDocx(path.join(fdT, 'ok.docx'), ['Word instance raised'])
            assert.strict.deepEqual({ ok: true, v: 'ok' }, await convert(fpOk, path.join(fdT, 'o.html'), {}))
        }
        finally {
            await h.stop()
        }
        assert.strict.deepEqual([], await waitWordGone(newPids()))

        //規格: 不出現可見視窗
        await assertNoVisible(iw)
    })

})


describe('WDocx2html when docx2html.exe fails internally', function() {

    //check
    if (!isWindows()) {
        return
    }

    //規格(R-CONVERT-RESULT-01, 主控排程第410項): docx2html.exe轉換失敗時於標準輸出印出`error: <原因>`且離開碼1, WDocx2html不得因此resolve'ok'
    //  ①非docx、損毀docx: reject字串`[E_CONVERT_FAILED] 原因`(原因為exe之診斷, 無亂碼, 不回顯輸入與輸出路徑), 不產生輸出檔;
    //  ②fpOut已有舊檔時同樣reject(呼叫端不得讀到舊檔而不自知); ③無副檔名之fpOut(Word會實寫`<fpOut>.htm`)於入口即拒而不啟動Word(R-INPUT-03); ④失敗之後正常docx仍resolve'ok'且輸出與docoutTrue.html相同
    //  失敗案開檔失敗之Word可能被列入停用項目或跳可見訊息框: 先起可見視窗看門狗, 結束後清除指向本套件之停用項目; 本組須在無其他Word時執行(見before)

    let prefix = '[E_CONVERT_FAILED] '
    let staleText = 'STALE-OLD-CONTENT-OF-A-PREVIOUS-RUN'
    let fdTmp = path.resolve('./test/_tmp/WDocx2html-fail')
    let fdIn = path.join(fdTmp, 'in')
    let fdOut = path.join(fdTmp, 'out')

    //pre, 本組開始時已存在之WINWORD(須為空); null為本組未執行(略過或初始化前失敗), 此時after不結束任何WINWORD
    let pre = null
    let restoreBinEnv = null
    let watch = null

    let newPids = () => {
        return wordPids().filter((v) => !pre.includes(v))
    }

    //conv, 以WDocx2html轉檔, 回傳{ r, err }(r為resolve值, err為reject值, 未發生者為null)
    let conv = async (fpIn, fpOut, opt = {}) => {
        let r = null
        let err = null
        await WDocx2html(fpIn, fpOut, opt)
            .then((v) => {
                r = v
            })
            .catch((e) => {
                err = e
            })
        return { r, err }
    }

    //assertRejected, 規格①: 不得resolve, 以字串reject`[E_CONVERT_FAILED] 原因`, 原因非空、無亂碼(U+FFFD)、不回顯輸入與輸出路徑
    let assertRejected = (rv, fpIn, fpOut) => {
        assert.strict.equal(rv.r, null, `resolved [${rv.r}]`)
        assert.strict.equal(typeof rv.err, 'string', String(rv.err))
        assert.strict.equal(rv.err.startsWith(prefix), true, rv.err)
        assert.strict.equal(rv.err.length > prefix.length, true, rv.err)
        assert.strict.equal(rv.err.includes('�'), false, rv.err)
        for (let fp of [fpIn, fpOut]) {
            assert.strict.equal(rv.err.includes(fp), false, rv.err)
            assert.strict.equal(rv.err.includes(fp.replace(/\\/g, '/')), false, rv.err)
        }
    }

    before(async function() {
        this.timeout(120000)

        //前一組之轉檔器所開之Word可能仍在結束中
        await waitWordGone(wordPids().filter(isAutomationWord), 30000)

        //有其他Word(含使用者開啟者)時不跑本組: 以「本組新出現之WINWORD」判定不殘留, 他人於期間另起者無法區分
        let pids = wordPids()
        if (pids.length > 0) {
            console.log(`skip [when docx2html.exe fails internally]: other WINWORD is running(${pids.join(',')})`)
            this.skip()
        }
        pre = pids

        restoreBinEnv = setBinEnv('WDocx2html-fail-bin')

        fs.rmSync(fdTmp, { recursive: true, force: true })
        fs.mkdirSync(fdIn, { recursive: true })
        fs.mkdirSync(fdOut, { recursive: true })

        //先前被強制結束之Word所留下、指向本套件檔案之停用項目, 會使開檔跳出可見訊息框而停住, 先清除
        let rd = clearDisabledItems(path.resolve('.'))
        if (rd.removed.length > 0 || rd.failed.length > 0) {
            console.log(`Word disabled items under this package: ${JSON.stringify(rd)}`)
        }

        //非docx: 副檔名為docx之純文字檔; 損毀docx: 正常docx只取前一半(zip結尾遺失)
        fs.writeFileSync(path.join(fdIn, 'notdocx.docx'), 'this is plain text, not a docx')
        let buf = fs.readFileSync('./test/docin.docx')
        fs.writeFileSync(path.join(fdIn, 'broken.docx'), buf.subarray(0, Math.floor(buf.length / 2)))

        watch = await startVisibleWordWatch(path.join(fdTmp, 'watch.stop'))
    })

    after(async function() {
        this.timeout(60000)

        //nKilledByWatch, 監看結束之可見視窗所屬Word數(被強制結束者亦會留下停用項目)
        let nKilledByWatch = 0
        if (watch) {
            await watch.stop()
            nKilledByWatch = watch.lines.filter((v) => /^KILLED/.test(v)).length
        }

        //收尾: 只結束本組新出現且經COM自動化啟動之WINWORD(各案已斷言不殘留, 此處為失敗時之清理); 有強制結束者(含監看所結束者)再清其可能留下之停用項目
        if (pre !== null) {
            let rk = await killNewAutomationWords(pre)
            if (rk.killed.length > 0 || nKilledByWatch > 0) {
                let rd = clearDisabledItems(path.resolve('.'))
                console.log(`cleanup: killed WINWORD ${JSON.stringify(rk)}, Word disabled items ${JSON.stringify(rd)}`)
            }
        }
        if (restoreBinEnv) {
            restoreBinEnv()
        }
        fs.rmSync(fdTmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    for (let name of ['notdocx.docx', 'broken.docx']) {

        for (let stale of [false, true]) {

            it(`rejects a string "[E_CONVERT_FAILED] ..." instead of resolving "ok" for ${name}${stale ? ' even if an old file already exists at fpOut' : ''}, writes no new output, does not echo the paths and leaves no WINWORD`, async function() {
                this.timeout(180000)
                let iw = watch.lines.length
                let fpBad = path.resolve(path.join(fdIn, name))
                let fpOut = path.resolve(path.join(fdOut, `${name}${stale ? '-stale' : ''}.html`))
                if (stale) {
                    fs.writeFileSync(fpOut, staleText)
                }
                let rv = await conv(fpBad, fpOut, { execFontGrow: 0 })

                //規格①②: 轉換失敗(含fpOut已有舊檔)不得被當成功
                assertRejected(rv, fpBad, fpOut)

                //規格①: 失敗不產生輸出檔(fpOut已有舊檔者不被改寫為轉換結果, 亦即呼叫端不會得到新輸出)
                if (stale) {
                    assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), staleText)
                }
                else {
                    assert.strict.equal(fs.existsSync(fpOut), false)
                }

                //規格: 轉檔器所開之Word已結束且不開可見視窗
                assert.strict.deepEqual([], await waitWordGone(newPids()))
                assert.strict.deepEqual([], await watch.visibleSince(iw))
            })

        }

    }

    it('rejects at the entry, without starting Word, when fpOut has no file name extension (Word would write "<fpOut>.htm"): nothing is written and an old file of that name is untouched', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let fpIn = path.resolve('./test/docin.docx')
        let fpOld = path.resolve(path.join(fdOut, 'noext-stale'))
        fs.writeFileSync(fpOld, staleText)
        let before = fs.readdirSync(fdOut).sort()
        for (let fpOut of [path.resolve(path.join(fdOut, 'noext')), fpOld]) {
            let rv = await conv(fpIn, fpOut, { execFontGrow: 0 })
            assert.strict.deepEqual([rv.r, rv.err], [null, 'invalid fpOut: must have a file name extension'])
            assert.strict.deepEqual([], newPids(), 'Word was started')
        }
        assert.strict.deepEqual(fs.readdirSync(fdOut).sort(), before)
        assert.strict.equal(fs.readFileSync(fpOld, 'utf8'), staleText)
        assert.strict.deepEqual([], await watch.visibleSince(iw))
    })

    it('rejects at the entry, without starting Word and with fpIn unchanged, when fpOut is another name of fpIn (same path, case, UNC administrative share, hard link)', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let msgSame = 'invalid fpOut: must not be fpIn or a path under it'

        //fpIn為夾具內之副本(改前此案由Word自行拒絕且fpIn不變; 入口檢測不依賴Word之判定與執行檔版本)
        let fpIn = path.resolve(path.join(fdIn, 'alias.docx'))
        fs.copyFileSync('./test/docin.docx', fpIn)
        let shaIn = crypto.createHash('sha256').update(fs.readFileSync(fpIn)).digest('hex')
        let fpLink = path.join(fdOut, 'alias-link.html')
        fs.linkSync(fpIn, fpLink)
        let fpUnc = `\\\\localhost\\${fpIn[0]}$${fpIn.slice(2)}`
        let outs = [fpIn, fpIn.toUpperCase(), fpLink]
        if (fs.existsSync(fpUnc)) {
            outs.push(fpUnc) //本機之管理分享可達時
        }
        for (let o of outs) {
            let t0 = Date.now()
            let rv = await conv(fpIn, o, { execFontGrow: 0 })
            assert.strict.deepEqual([rv.r, rv.err], [null, msgSame], o)
            assert.strict.equal(Date.now() - t0 < 3000, true, `${o} returned after ${Date.now() - t0} ms (Word was started?)`)
            assert.strict.equal(crypto.createHash('sha256').update(fs.readFileSync(fpIn)).digest('hex'), shaIn, `${o} fpIn was changed`)
            assert.strict.deepEqual([], newPids(), `${o} Word was started`)
        }
        assert.strict.deepEqual([], await watch.visibleSince(iw))
    })

    it('still resolves "ok" with the same output as test/docoutTrue.html for a valid docx after the failures (the failure judgement does not break the success path)', async function() {
        this.timeout(180000)
        let iw = watch.lines.length
        let fpOut = path.join(fdOut, 'after-failures.html')
        let rv = await conv('./test/docin.docx', fpOut, { execFontGrow: 1 })

        //規格④: 成功時回傳值與輸出內容照舊
        assert.strict.deepEqual([rv.r, rv.err], ['ok', null])
        assert.strict.equal(fs.readFileSync(fpOut, 'utf8') === fs.readFileSync('./test/docoutTrue.html', 'utf8'), true)
        assert.strict.deepEqual([], await waitWordGone(newPids()))
        assert.strict.deepEqual([], await watch.visibleSince(iw))
    })

})
