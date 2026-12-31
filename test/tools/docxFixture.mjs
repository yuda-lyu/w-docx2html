import fs from 'fs'
import http from 'http'
import path from 'path'


//測試用docx夾具產生器(不依賴第三方套件): 以僅儲存(STORE)之zip組出最小docx(段落文字, 另可給內嵌圖與附加範本之網址), 供Word實例隔離與時限測試使用
//  不產生含外部連結圖(a:blip r:link, TargetMode=External)之docx: Word會跳出可見之「安全性注意事項」對話框(NUIDialog)而停住(實測)
//  附加範本(templateUrl): Word開啟(Open)期間向網址取範本, 伺服器扣住期間Open不返回, 但Word受理他行程之COM呼叫(實測); 扣住逾約5秒Word顯示可見之下載訊息框, 故扣住須在5秒以內


let tbl = (() => {
    let t = []
    for (let n = 0; n < 256; n++) {
        let c = n
        for (let k = 0; k < 8; k++) {
            c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1)
        }
        t.push(c >>> 0)
    }
    return t
})()


function crc32(buf) {
    let c = 0xFFFFFFFF
    for (let i = 0; i < buf.length; i++) {
        c = tbl[(c ^ buf[i]) & 0xFF] ^ (c >>> 8)
    }
    return (c ^ 0xFFFFFFFF) >>> 0
}


//zipStored, entries為[{ name, data(string|Buffer) }], 回傳zip之Buffer(方法0=僅儲存, UTF-8檔名旗標)
function zipStored(entries) {
    let locals = []
    let centrals = []
    let offset = 0
    for (let e of entries) {
        let name = Buffer.from(e.name, 'utf8')
        let data = Buffer.isBuffer(e.data) ? e.data : Buffer.from(e.data, 'utf8')
        let crc = crc32(data)

        let lh = Buffer.alloc(30)
        lh.writeUInt32LE(0x04034b50, 0)
        lh.writeUInt16LE(20, 4) //version needed
        lh.writeUInt16LE(0x0800, 6) //flags: UTF-8
        lh.writeUInt16LE(0, 8) //method: store
        lh.writeUInt16LE(0, 10) //time
        lh.writeUInt16LE(0x21, 12) //date(1980-01-01)
        lh.writeUInt32LE(crc, 14)
        lh.writeUInt32LE(data.length, 18)
        lh.writeUInt32LE(data.length, 22)
        lh.writeUInt16LE(name.length, 26)
        lh.writeUInt16LE(0, 28)
        locals.push(lh, name, data)

        let ch = Buffer.alloc(46)
        ch.writeUInt32LE(0x02014b50, 0)
        ch.writeUInt16LE(20, 4) //version made by
        ch.writeUInt16LE(20, 6) //version needed
        ch.writeUInt16LE(0x0800, 8)
        ch.writeUInt16LE(0, 10)
        ch.writeUInt16LE(0, 12)
        ch.writeUInt16LE(0x21, 14)
        ch.writeUInt32LE(crc, 16)
        ch.writeUInt32LE(data.length, 20)
        ch.writeUInt32LE(data.length, 24)
        ch.writeUInt16LE(name.length, 28)
        ch.writeUInt32LE(offset, 42)
        centrals.push(ch, name)

        offset += lh.length + name.length + data.length
    }
    let cd = Buffer.concat(centrals)
    let end = Buffer.alloc(22)
    end.writeUInt32LE(0x06054b50, 0)
    end.writeUInt16LE(entries.length, 8)
    end.writeUInt16LE(entries.length, 10)
    end.writeUInt32LE(cd.length, 12)
    end.writeUInt32LE(offset, 16)
    return Buffer.concat([...locals, cd, end])
}


function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}


let nsDoc = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
let nsPic = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'


//picture, 內嵌圖(關聯代號rIdImg)之段落, 顯示為2.54公分見方
let picture = `<w:p><w:r><w:drawing><wp:inline ${nsPic} distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`


//paragraph, size大於0時為字級(點)
function paragraph(text, size = 0) {
    return `<w:p><w:r>${size > 0 ? `<w:rPr><w:sz w:val="${size * 2}"/></w:rPr>` : ''}<w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`
}


function build(texts, { templateUrl = '', image = null, size = 0 } = {}) {
    let body = `${image ? picture : ''}${texts.map((v) => paragraph(v, size)).join('')}`
    let hasSettings = templateUrl !== ''
    let relsOf = (s) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s}</Relationships>`
    let relsDoc = relsOf([
        hasSettings ? '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' : '',
        image ? '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' : '',
    ].join(''))
    let settings = [
        { name: 'word/settings.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${nsDoc}><w:attachedTemplate r:id="rId1"/></w:settings>` },
        { name: 'word/_rels/settings.xml.rels', data: relsOf(`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="${esc(templateUrl)}" TargetMode="External"/>`) },
    ]
    return zipStored([
        { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' + (hasSettings ? '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' : '') + '</Types>' },
        { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' },
        { name: 'word/document.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${nsDoc}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>` },
        { name: 'word/_rels/document.xml.rels', data: relsDoc },
        ...(hasSettings ? settings : []),
        ...(image ? [{ name: 'word/media/image1.png', data: image }] : []),
    ])
}


//genDocx, 寫出含texts各段落之docx, 回傳fp; opt.templateUrl給定時附加範本指向該網址, opt.image(png之Buffer)給定時首段前加一張內嵌圖, opt.size給定時各段落為該字級(點)
function genDocx(fp, texts, opt) {
    fs.mkdirSync(path.dirname(fp), { recursive: true })
    fs.writeFileSync(fp, build(texts, opt))
    return fp
}


//startGetHoldServer, 本機http伺服器(127.0.0.1, 作業系統配發埠), 供附加範本(templateUrl)之扣住點: 只扣住第一個GET請求直到release(), 其餘請求(Word先發之OPTIONS與HEAD等)立即回404
//  why: Word向附加範本網址取範本時先發OPTIONS, HEAD再發GET; HEAD被扣住期間Word不受理他行程之COM呼叫, 只有GET被扣住時才受理(實測), 故不可用扣住全部請求之伺服器(如wordInstance.mjs之startHoldServer)
//  firstRequest()於GET到達時resolve; log為各請求之「方法 路徑」
async function startGetHoldServer() {
    let released = false
    let held = false
    let waiters = []
    let log = []
    let onFirst = null
    let first = new Promise((resolve) => {
        onFirst = resolve
    })
    let server = http.createServer(async (req, res) => {
        log.push(`${req.method} ${req.url}`)
        if (req.method === 'GET' && !held) {
            held = true
            onFirst()
            if (!released) {
                await new Promise((resolve) => waiters.push(resolve))
            }
        }
        res.writeHead(404)
        res.end()
    })
    await new Promise((resolve, reject) => {
        server.once('error', reject)
        server.listen(0, '127.0.0.1', resolve)
    })
    let url = `http://127.0.0.1:${server.address().port}/template.dotx`
    let release = () => {
        released = true
        for (let r of waiters.splice(0)) {
            r()
        }
    }
    let close = async () => {
        release()
        server.closeAllConnections()
        await new Promise((resolve) => server.close(resolve))
    }
    return { url, log, firstRequest: () => first, release, close }
}


export { zipStored, genDocx, startGetHoldServer }
