import fs from 'fs'
import assert from 'assert'
import { execSync } from 'child_process'
import fsGetBinManifestEntry from 'wsemi/src/fsGetBinManifestEntry.mjs'
import fsEnsureBins from 'wsemi/src/fsEnsureBins.mjs'


//規格: 外部執行檔之存放下載校驗與離線(制式規格) S1、M1、M2、M4、§8 T1、T2
describe(`bin/manifest.json`, function() {
    this.timeout(120000)

    let manifest = JSON.parse(fs.readFileSync('bin/manifest.json', 'utf8'))
    let fdt = './test/_tmp/binManifest'

    after(function() {
        fs.rmSync(fdt, { recursive: true, force: true })
    })

    it(`should pass the schema check of fsEnsureBins (M1, M2)`, async function() {
        //離線且快取為空資料夾: 清單有效時為E_OFFLINE_MISSING(缺檔), 清單無效時為E_MANIFEST; 不連網
        let err = null
        try {
            await fsEnsureBins('bin/manifest.json', { pkgRoot: '.', cacheDir: `${fdt}/cache`, mirror: '', offline: true })
        }
        catch (e) {
            err = e
        }
        assert.strict.equal(err && err.code, 'E_OFFLINE_MISSING', err && err.message)
    })

    it(`should be a pinned manifest of this package whose commit holds bin/ (M1, M2, U1)`, function() {
        //M1欄位, M2釘選: mode為pinned, commit為40碼小寫十六進位, pkg與repo對應本套件
        let pkg = JSON.parse(fs.readFileSync('package.json', 'utf8'))
        assert.strict.equal(manifest.schema, 1)
        assert.strict.equal(manifest.pkg, pkg.name)
        assert.strict.equal(manifest.mode, 'pinned')
        assert.strict.equal(manifest.repo, `yuda-lyu/${pkg.name}`)
        assert.strict.equal(/^[0-9a-f]{40}$/.test(manifest.commit), true, manifest.commit)
        //S2: 清單所列之檔皆於bin/下, 且為自有檔(path)而非廠商檔(url)
        assert.strict.deepStrictEqual(manifest.files.map((v) => v.path), ['bin/docx2html.exe'])
        assert.strict.deepStrictEqual(manifest.files.map((v) => v.name), ['docx2html.exe'])
    })

    it(`should match the real files in bin/ (M4, T2)`, async function() {
        for (let f of manifest.files) {
            for (let p of [f, ...(f.parts || [])]) {
                if (typeof p.path === 'string') {
                    let e = await fsGetBinManifestEntry(p.path)
                    assert.strict.deepStrictEqual([e.sha256, e.size], [p.sha256, p.size], p.path)
                }
            }
        }
    })

    it(`should keep the legacy file src/docx2html.exe fixed to the executable of version 1.0.99 (S2 舊版相容)`, async function() {
        //舊版於執行時自主幹src/docx2html.exe下載, 且只認離開碼0(1.0.99以前之執行檔失敗時離開碼亦為0); bin/之執行檔失敗時離開碼為1, 換入會改變舊版之行為, 故該檔固定不再更新
        let a = await fsGetBinManifestEntry('src/docx2html.exe')
        assert.strict.deepStrictEqual([a.sha256, a.size], ['2a34ef38d2ad8e4d9df2c1b0117528198da7b1fe46eaca3101a3ee36a8df79bb', 9515276])
    })

    it(`should not pack external executables into the npm package, only bin/manifest.json (S1, T1)`, function() {
        let r = JSON.parse(execSync('npm pack --dry-run --json', { encoding: 'utf8', windowsHide: true }))
        let info = Array.isArray(r) ? r[0] : Object.values(r)[0] //npm 11以前為陣列, npm 12起為以套件名為鍵之物件
        let fps = info.files.map((v) => v.path)
        assert.strict.deepStrictEqual(fps.filter((v) => /\.(exe|dll|msi|zip|7z|\d{3})$/i.test(v)), [])
        assert.strict.deepStrictEqual(fps.filter((v) => v.startsWith('bin/') || v.startsWith('bin-cache/')), ['bin/manifest.json'])
    })

})
