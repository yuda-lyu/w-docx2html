import fs from 'fs'
import path from 'path'
import assert from 'assert'
import judgeConvertOutput, * as jco from '../src/judgeConvertOutput.mjs'

//經命名空間取用: 缺某個匯出時只使用到它之案轉紅, 不使整檔載入失敗
let { judgeConvertFile, getFileStamp } = jco
let judgeProcessError = (v, timeout = 5000) => jco.judgeProcessError(v, timeout)


//純函數測試(不需Word): docx2html.exe之輸出與離開碼之判定(R-CONVERT-RESULT-01): 成功為單行success且離開碼0, 失敗為單行`error: <原因>`且離開碼1
describe('judgeConvertOutput', function() {

    let prefix = '[E_CONVERT_FAILED] '

    describe('success (output carries the "success" line and no "error:" line)', function() {

        it('judges the exe success output "success\\r\\n" as ok (R02: a valid conversion is not rejected)', function() {
            assert.strict.deepStrictEqual(judgeConvertOutput('success\r\n'), { ok: true, msg: '' })
            assert.strict.deepStrictEqual(judgeConvertOutput('success\n'), { ok: true, msg: '' })
            assert.strict.deepStrictEqual(judgeConvertOutput('success'), { ok: true, msg: '' })
        })

        it('tolerates extra lines around the success line, e.g. the stderr notes "Word instance is kept since ..." and "save retry ..." merged by execProcess (R02, R-WORD-02, R-WORD-15)', function() {
            assert.strict.equal(judgeConvertOutput('save retry 1/5 after 375 ms since SaveAs2 failed with -2146823132\r\nsuccess\r\n').ok, true)
            assert.strict.equal(judgeConvertOutput('Word instance is kept since 1 document(s) opened by another client\r\nsuccess\r\n').ok, true)
            assert.strict.equal(judgeConvertOutput('success\r\nWord instance is kept since its documents can not be checked\r\n').ok, true)
            assert.strict.equal(judgeConvertOutput('\r\n\r\n  success  \r\nanother line\r\n').ok, true)
        })

        it('splits the output into lines at a bare "\\n" as well (an LF-only note before the success line, or before an error line)', function() {
            assert.strict.deepStrictEqual(judgeConvertOutput('noise\nsuccess\n'), { ok: true, msg: '' })
            assert.strict.deepStrictEqual(judgeConvertOutput('note A\nnote B\nsuccess'), { ok: true, msg: '' })
            assert.strict.deepStrictEqual(judgeConvertOutput('noise\nerror: x\nsuccess\n'), { ok: false, msg: `${prefix}x` })
            assert.strict.deepStrictEqual(judgeConvertOutput('noise\r\nsuccess\n'), { ok: true, msg: '' })
        })

        it('counts only lines that start with "error:" (a note that merely mentions "error:" does not fail a success)', function() {
            assert.strict.equal(judgeConvertOutput('note: the previous error: was ignored\r\nsuccess\r\n').ok, true)
        })

    })

    describe('failure reported by the exe as an "error:" line', function() {

        it('judges the exe output "error: ..." as failure with the code and the exe diagnosis (R01)', function() {
            let r = judgeConvertOutput(`error: (-2147352567, 'Exception occurred.', (0, 'Microsoft Word', 'The file is corrupt.', 'wdmain11.chm', 25272, -2146822496), None)\r\n`)
            assert.strict.equal(r.ok, false)
            assert.strict.equal(r.msg, `${prefix}(-2147352567, 'Exception occurred.', (0, 'Microsoft Word', 'The file is corrupt.', 'wdmain11.chm', 25272, -2146822496), None)`)
        })

        it('judges the invalid-argv output of the exe as failure (R01)', function() {
            assert.strict.deepStrictEqual(judgeConvertOutput('error: invalid length of argv\r\n'), { ok: false, msg: `${prefix}invalid length of argv` })
        })

        it('gives a non-empty fixed reason when the "error:" line carries no text (R01)', function() {
            for (let s of ['error:', 'error:\r\n', 'error:   \r\n']) {
                let r = judgeConvertOutput(s)
                assert.strict.equal(r.ok, false, s)
                assert.strict.equal(r.msg.startsWith(prefix), true, s)
                assert.strict.equal(r.msg.length > prefix.length, true, s)
            }
        })

        it('fails closed: an "error:" line wins even when a "success" line is also present (R01, R03)', function() {
            assert.strict.equal(judgeConvertOutput('success\r\nerror: x\r\n').ok, false)
            assert.strict.equal(judgeConvertOutput('error: x\r\nsuccess\r\n').ok, false)
            assert.strict.equal(judgeConvertOutput('success\r\nerror: x\r\n').msg, `${prefix}x`)
        })

        it('takes the first "error:" line as the reason when there are several', function() {
            assert.strict.equal(judgeConvertOutput('error: first\r\nerror: second\r\n').msg, `${prefix}first`)
        })

        it('still reports the error when the stderr note is merged before the error line', function() {
            assert.strict.deepStrictEqual(judgeConvertOutput('Word instance is kept since 1 document(s) opened by another client\r\nerror: x\r\n'), { ok: false, msg: `${prefix}x` })
        })

    })

    describe('fails closed on anything that is not the success output (R03)', function() {

        let msgNo = `${prefix}docx2html.exe returned no success result`

        it('judges empty or blank output as failure', function() {
            for (let s of ['', ' ', '\r\n', '\n\n']) {
                assert.strict.deepStrictEqual(judgeConvertOutput(s), { ok: false, msg: msgNo }, JSON.stringify(s))
            }
        })

        it('judges unknown output as failure and does not echo it (R04)', function() {
            let s = 'Traceback: C:\\secret\\input.docx failed'
            let r = judgeConvertOutput(s)
            assert.strict.deepStrictEqual(r, { ok: false, msg: msgNo })
            assert.strict.equal(r.msg.includes('secret'), false)
        })

        it('requires the whole line to be "success" (lookalikes are not success)', function() {
            for (let s of ['successful', 'not success', 'success: no', 'Success', 'SUCCESS', 'succes', 'xsuccess']) {
                assert.strict.equal(judgeConvertOutput(s).ok, false, s)
            }
        })

        it('judges non-string input as failure without throwing (R05)', function() {
            let vs = [undefined, null, 0, 1, true, false, {}, [], ['success'], () => 'success', Symbol('x'), NaN]
            for (let v of vs) {
                let r = null
                assert.strict.doesNotThrow(() => {
                    r = judgeConvertOutput(v)
                })
                assert.strict.deepStrictEqual(r, { ok: false, msg: msgNo }, String(typeof v))
            }
        })

    })

})


//轉檔器離開碼非0, 逾時或未能啟動時之訊息(R-CONVERT-RESULT-01 規則8): 輸入為wsemi execProcess之reject字串
//  離開碼非0為`code[N]:\n<輸出>`, 時限到為`timeout[N ms]:\n<輸出>`, 未能啟動為`spawn[碼]:\n<訊息>`
describe('judgeProcessError', function() {

    let prefix = '[E_CONVERT_FAILED] '
    let reasonWord = `(-2147352567, '發生例外狀況。', (0, 'Microsoft Word', '檔案似乎已毀損。', 'wdmain11.chm', 25272, -2146822496), None)`

    it('takes the reason of the "error:" line out of a non-zero exit code, in the same form as with exit code 0 (R01)', function() {
        assert.strict.equal(judgeProcessError(`code[1]:\nerror: ${reasonWord}\r\n`), `${prefix}${reasonWord}`)
        assert.strict.equal(judgeProcessError('code[1]:\nerror: invalid length of argv\r\n'), `${prefix}invalid length of argv`)
        assert.strict.equal(judgeProcessError('code[1]:\nerror: \r\n'), `${prefix}docx2html.exe reported an error`)
        assert.strict.equal(judgeProcessError('code[1]:error: x'), `${prefix}x`)
        assert.strict.equal(judgeProcessError(`code[1]:\nerror: ${reasonWord}\r\n`), judgeConvertOutput(`error: ${reasonWord}\r\n`).msg)
    })

    it('does not add the stderr notes nor any other output to a reason that is not a timeout (R04)', function() {
        let out = [
            'code[1]:',
            'save retry 1/5 after 375 ms since SaveAs2 failed with -2146823132',
            'Word instance is kept since 1 document(s) opened by another client',
            'C:\\SECRET\\in.docx',
            'error: x',
            '',
        ].join('\r\n')
        assert.strict.equal(judgeProcessError(out), `${prefix}x`)
        assert.strict.equal(judgeProcessError('code[1]:\nWord instance is terminated\nerror: a TimeoutError: b'), `${prefix}a TimeoutError: b`)
    })

    it('R-WORD-10: adds what the converter did with its Word instance when the reason is the time limit', function() {
        let mk = (...vs) => ['code[1]:', ...vs, ''].join('\r\n')
        let e = 'error: TimeoutError: conversion exceeded 5000 ms'
        let r = `${prefix}TimeoutError: conversion exceeded 5000 ms`
        assert.strict.equal(judgeProcessError(mk('Word instance is terminated', e)), `${r} (Word instance is terminated)`)
        assert.strict.equal(judgeProcessError(mk(e, 'Word instance is kept since 1 document(s) opened by another client')), `${r} (Word instance is kept since 1 document(s) opened by another client)`)
        assert.strict.equal(judgeProcessError(mk('Word instance a', 'C:\\SECRET', e, 'Word instance b')), `${r} (Word instance a; Word instance b)`)
        assert.strict.equal(judgeProcessError(mk('save retry 1/5', e)), r)
    })

    it('gives a fixed reason with the exit code when the converter died without an "error:" line, and does not echo its output (R03, R04)', function() {
        let msg = (code) => `${prefix}docx2html.exe ended abnormally (exit code ${code})`
        assert.strict.equal(judgeProcessError('code[1]:\nTraceback (most recent call last): C:\\SECRET\\x.py'), msg(1))
        assert.strict.equal(judgeProcessError('code[1]:\nsuccess\r\n'), msg(1))
        assert.strict.equal(judgeProcessError('code[3221225477]:\n'), msg(3221225477))
        assert.strict.equal(judgeProcessError('code[null]:\n'), msg(null)) //因訊號結束
    })

    it('R-WORD-08: reports the backup time limit as a timeout, with opt.timeout rather than the backup limit', function() {
        assert.strict.equal(judgeProcessError('timeout[65000ms]:\nsave retry 1/5'), `${prefix}TimeoutError: conversion exceeded 5000 ms (docx2html.exe did not end by itself and is terminated, its Word instance may be left)`)
    })

    it('keeps the message of a converter that could not be started', function() {
        for (let v of ['spawn[ENOENT]:\noperation failed (code ENOENT)', 'spawn[EPERM]:\ncode[1]:\n', 'x code[1]:\nerror: x', 'x timeout[1ms]:\n', '']) {
            assert.strict.equal(judgeProcessError(v), v)
        }
    })

})


//判成功後另驗輸出檔(R-CONVERT-RESULT-01 規則4): exe報success仍須fpOut存在且大小>0, 否則同碼、固定說明(不回顯路徑)
describe('judgeConvertFile', function() {

    let prefix = '[E_CONVERT_FAILED] '
    let msgNo = `${prefix}output file was not generated or is empty`
    let fdt = path.resolve('./test/_tmp/judgeConvertFile')

    before(function() {
        fs.rmSync(fdt, { recursive: true, force: true })
        fs.mkdirSync(path.join(fdt, 'asdir.html'), { recursive: true })
        fs.writeFileSync(path.join(fdt, 'ok.html'), '<html></html>')
        fs.writeFileSync(path.join(fdt, 'one.html'), 'x')
        fs.writeFileSync(path.join(fdt, 'empty.html'), '')
    })

    after(function() {
        fs.rmSync(fdt, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    it('judges an existing non-empty file as ok (a size of 1 byte is enough)', function() {
        assert.strict.deepStrictEqual(judgeConvertFile(path.join(fdt, 'ok.html')), { ok: true, msg: '' })
        assert.strict.deepStrictEqual(judgeConvertFile(path.join(fdt, 'one.html')), { ok: true, msg: '' })
    })

    it('judges a missing file as failure with the fixed reason and without echoing the path', function() {
        let fp = path.join(fdt, 'missing-secret-name.html')
        let r = judgeConvertFile(fp)
        assert.strict.deepStrictEqual(r, { ok: false, msg: msgNo })
        assert.strict.equal(r.msg.includes('secret'), false)
        assert.strict.equal(r.msg.includes(fdt), false)
    })

    it('judges an empty file as failure', function() {
        assert.strict.deepStrictEqual(judgeConvertFile(path.join(fdt, 'empty.html')), { ok: false, msg: msgNo })
    })

    it('judges a folder at the output path as failure', function() {
        assert.strict.deepStrictEqual(judgeConvertFile(path.join(fdt, 'asdir.html')), { ok: false, msg: msgNo })
    })

    it('judges a non-string or blank path as failure without throwing', function() {
        let vs = [undefined, null, '', 0, {}, []]
        for (let v of vs) {
            let r = null
            assert.strict.doesNotThrow(() => {
                r = judgeConvertFile(v)
            })
            assert.strict.deepStrictEqual(r, { ok: false, msg: msgNo }, String(typeof v))
        }
    })

    describe('with the stamp of fpOut taken before the conversion (R-CONVERT-RESULT-01 rule 4: fpOut must be written by this conversion)', function() {

        it('judges a non-empty file whose stamp is unchanged as failure: it is an old file, not this conversion\'s output', function() {
            let fp = path.join(fdt, 'stale.html')
            fs.writeFileSync(fp, 'old content')
            let stamp = getFileStamp(fp)
            assert.strict.notEqual(stamp, '')
            assert.strict.deepStrictEqual(judgeConvertFile(fp, stamp), { ok: false, msg: msgNo })
            assert.strict.deepStrictEqual(judgeConvertFile(fp), { ok: true, msg: '' }) //不給狀態戳時只驗存在與非空
        })

        it('judges the file as ok once its content, size or modified time differs from the stamp', function() {
            let fp = path.join(fdt, 'rewritten.html')
            fs.writeFileSync(fp, 'abc')
            let stamp = getFileStamp(fp)

            //只有修改時間不同(同ino, 同大小): 內容與大小皆同之重寫仍須判為本次所寫
            let st = fs.statSync(fp)
            fs.utimesSync(fp, st.atime, new Date(st.mtimeMs + 5000))
            assert.strict.equal(getFileStamp(fp) !== stamp, true)
            assert.strict.deepStrictEqual(judgeConvertFile(fp, stamp), { ok: true, msg: '' })

            //大小不同
            let stamp2 = getFileStamp(fp)
            fs.writeFileSync(fp, 'abcdef')
            assert.strict.deepStrictEqual(judgeConvertFile(fp, stamp2), { ok: true, msg: '' })
        })

        it('does not apply the stamp when it is empty (the file did not exist before) or not a string', function() {
            let fp = path.join(fdt, 'ok.html')
            for (let v of ['', undefined, null, 0, {}]) {
                assert.strict.deepStrictEqual(judgeConvertFile(fp, v), { ok: true, msg: '' }, String(typeof v))
            }
        })

        it('getFileStamp tells a file that does not exist from one whose state can not be read', function() {
            let boom = (code) => ({
                statSync: () => {
                    throw Object.assign(new Error('boom'), code === undefined ? {} : { code })
                },
            })
            assert.strict.equal(getFileStamp(path.join(fdt, 'missing.html')), '')
            assert.strict.equal(getFileStamp(path.join(fdt, 'one.html', 'under-a-file.html')), '') //上層為檔案
            assert.strict.equal(getFileStamp('x', boom('ENOENT')), '')
            assert.strict.equal(getFileStamp('x', boom('ENOTDIR')), '')
            for (let code of ['EPERM', 'EACCES', 'EBUSY', 'UNKNOWN', undefined]) {
                assert.strict.equal(getFileStamp('x', boom(code)), null, String(code))
            }
        })

        it('reads the state of the file only once, and fails when it can not be read', function() {
            let n = 0
            let st = { dev: 7n, ino: 5n, size: 3n, mtimeNs: 1000n, isFile: () => true }
            let boom = () => {
                throw new Error('boom')
            }

            //第2次起讀不到: 只讀一次者以第1次之狀態同時判大小與狀態戳
            let fsx = {
                statSync: () => {
                    n++
                    return n === 1 ? st : boom()
                },
            }
            let stamp = '7:5:3:1000'
            assert.strict.deepStrictEqual(judgeConvertFile('x', stamp, fsx), { ok: false, msg: msgNo })
            assert.strict.equal(n, 1)
            n = 0
            assert.strict.deepStrictEqual(judgeConvertFile('x', '7:5:3:999', fsx), { ok: true, msg: '' })
            assert.strict.equal(n, 1)

            for (let v of ['', stamp]) {
                assert.strict.deepStrictEqual(judgeConvertFile('x', v, { statSync: boom }), { ok: false, msg: msgNo })
            }
        })

        it('still fails closed on a missing, empty or folder output whatever the stamp is', function() {
            let stamp = getFileStamp(path.join(fdt, 'one.html'))
            for (let name of ['missing.html', 'empty.html', 'asdir.html']) {
                assert.strict.deepStrictEqual(judgeConvertFile(path.join(fdt, name), stamp), { ok: false, msg: msgNo }, name)
            }
        })

    })

})
