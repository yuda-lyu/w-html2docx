import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import { pathToFileURL } from 'url'
import { execFileSync } from 'child_process'
import { buildFakePkg } from './tools/fakeHtml2docx.mjs'
import { readU8, readPart, buildDocx, setAuthors, authorsOf, diffParts, field, para, listFields } from './tools/docxFixture.mjs'


//轉檔器啟動前對模板與html之處理, 轉檔後之還原與使用者名稱之清除(規則帳本 R-FIELD-03、R-AUTHOR-01): 以替身轉檔器走完整流程, 不需Word
//  替身把所收之html與模板另存一份(W_FAKE_KEEP), 並以所收模板或指定之docx為產出(W_FAKE_DOCX)
describe('wordFiles(交給轉檔器前後之處理, 替身轉檔器)', function() {

    //check
    if (process.platform !== 'win32') {
        return
    }
    this.timeout(60000)

    let fdW = path.resolve('./test/_tmp/api-wordFiles')
    let fdKeep = path.join(fdW, 'keep')
    let core = 'docProps/core.xml'
    let sp = (k) => `<span style='mso-element:field-${k}'></span>`
    let htmlField = (code) => `<p>${sp('begin')}${code}${sp('separator')}舊${sp('end')}</p>`
    let fk = null
    let WHtml2docx = null
    let seq = 0

    //mkCase: 建立一案之資料夾, 內含in/a.htm與t.docx
    let mkCase = (html, u8Temp) => {
        let fd = path.join(fdW, `c${++seq}`)
        fs.mkdirSync(path.join(fd, 'in'), { recursive: true })
        let c = { fd, fdIn: path.join(fd, 'in'), fpHtml: path.join(fd, 'in', 'a.htm'), fpTemp: path.join(fd, 't.docx'), fpOut: path.join(fd, 'o.docx') }
        fs.writeFileSync(c.fpHtml, html)
        fs.writeFileSync(c.fpTemp, u8Temp)
        return c
    }

    //run: 以環境變數env轉檔, 回傳{ r, e, got(轉檔器收到之路徑與內容), logs }; 並檢查原檔不變、不留暫存檔
    let run = async (c, env = {}, opt = {}) => {
        let bk = { ...process.env }
        let ori = [c.fpHtml, c.fpTemp].map((fp) => fs.readFileSync(fp))
        let out = { r: null, e: null, got: null, logs: [] }
        fk.reset()
        fs.rmSync(fdKeep, { recursive: true, force: true })
        fs.mkdirSync(fdKeep)
        Object.assign(process.env, { W_FAKE_KEEP: fdKeep, W_FAKE_DOCX: '@temp', ...env })
        try {
            out.r = await WHtml2docx(c.fpHtml, c.fpOut, { fpInTemp: c.fpTemp, debug: true, funLog: (msg, t) => out.logs.push([t.key, msg]), ...opt })
        }
        catch (err) {
            out.e = err
        }
        finally {
            for (let k of Object.keys(process.env).filter((v) => !(v in bk))) {
                delete process.env[k]
            }
        }
        let t = fk.runs()[0]
        if (t !== undefined) {
            out.got = { fpHtml: t.fpInSrc, fpTemp: t.fpInTemp }
            if (fs.existsSync(path.join(fdKeep, 'temp'))) {
                Object.assign(out.got, { html: fs.readFileSync(path.join(fdKeep, 'src')), temp: readU8(path.join(fdKeep, 'temp')) })
            }
            assert.equal(out.got.fpTemp === c.fpTemp || !fs.existsSync(out.got.fpTemp), true, 'the copy of the template is deleted')
        }
        assert.ok([c.fpHtml, c.fpTemp].every((fp, i) => fs.readFileSync(fp).equals(ori[i])), 'the inputs are not changed')
        assert.deepEqual(fs.readdirSync(c.fdIn), ['a.htm'])
        assert.deepEqual(fs.readdirSync(c.fd).filter((v) => v.startsWith('wh2d-')), [])
        return out
    }

    //patchFs: fun執行期間以mk(原函數)取代fs之函數
    let patchFs = async (name, mk, fun) => {
        let org = fs[name]
        fs[name] = mk(org)
        try {
            return await fun()
        }
        finally {
            fs[name] = org
        }
    }
    let isSrc = () => new Error().stack.includes('/src/wordFiles.mjs') //呼叫者為被測之模組, 而非測試本身
    let errOf = (code, syscall) => Object.assign(new Error(`${code}: C:\\secret`), { code, syscall })

    before(async function() {
        fs.rmSync(fdW, { recursive: true, force: true })
        fs.mkdirSync(fdW, { recursive: true })
        fk = buildFakePkg(fdW)
        Object.assign(process.env, fk.env)
        WHtml2docx = (await import(pathToFileURL(fk.fpModule).href)).default
    })

    after(function() {
        for (let k of Object.keys(fk?.env ?? {})) {
            delete process.env[k]
        }
        fs.rmSync(fdW, { recursive: true, force: true, maxRetries: 20, retryDelay: 200 })
    })

    it('模板與html皆有不可更新之欄位: 轉檔器收到處理後之副本, html之副本與原檔同資料夾; 產出之欄位還原為原貌', async function() {
        let c = mkCase(`中文${htmlField('PAGE')}${htmlField('ASK a')}`, buildDocx(para(field('ASK b', '舊')) + para(field('PAGE', '1')), { [core]: setAuthors('甲', 'HOST') }))
        let t = await run(c)
        assert.deepEqual([t.r, t.e, t.logs], ['ok', null, []])
        assert.equal(path.dirname(t.got.fpHtml), c.fdIn)
        assert.match(path.basename(t.got.fpHtml), /^wh2d-[0-9A-Za-z]{10}\.htm$/)
        assert.notEqual(path.dirname(t.got.fpTemp), c.fd)
        assert.match(path.basename(t.got.fpTemp), /^wh2d_.*\.docx$/)

        //html與模板用同一個記號, 可更新者不變
        let mark = t.got.html.toString('utf8').match(/W\w{12}/)[0]
        assert.equal(t.got.html.toString('utf8'), `中文${htmlField('PAGE')}${htmlField('ASK a').replace(sp('begin'), `<span style="mso-element:field-begin"></span>${mark} <span style=''></span>`)}`)
        let xml = readPart(t.got.temp, 'word/document.xml')
        assert.deepEqual(listFields(xml).map((f) => f.code.replace(/ +/g, ' ')), [`${mark} ASK b`, 'PAGE'])
        assert.equal(xml.includes('w:fldLock'), true)

        //產出: 除摘要資訊外與模板全同
        let r = readU8(c.fpOut)
        assert.deepEqual(diffParts(readU8(c.fpTemp), r), [core])
        assert.deepEqual(authorsOf(r), ['甲', ''])
    })

    it('沒有須處理之欄位: 轉檔器收到原檔, 不另寫檔; 只有其一須處理者只寫該檔之副本', async function() {
        let [plain, ask] = [buildDocx(para(field('PAGE', '1'))), buildDocx(para(field('ASK b', '舊')))]
        for (let [html, u8, isHtml, isTemp] of [
            [htmlField('PAGE'), plain, true, true],
            [htmlField('ASK a'), plain, false, true],
            [htmlField('PAGE'), ask, true, false],
        ]) {
            let c = mkCase(html, u8)
            let t = await run(c)
            assert.equal(t.r, 'ok')
            assert.deepEqual([t.got.fpHtml === c.fpHtml, t.got.fpTemp === c.fpTemp], [isHtml, isTemp])
            assert.deepEqual(diffParts(u8, readU8(c.fpOut)), [])
        }
    })

    it('轉檔器帶入html之欄位: 產出內之記號移除', async function() {
        let c = mkCase(htmlField('ASK a'), buildDocx())
        let fpMade = path.join(c.fd, 'made.docx')
        let made = (mark) => buildDocx(para(field(`${mark} ASK a`, '舊')) + para(field('PAGE', '1')))

        //記號每次不同, 故以第一次之產出取得記號後, 於替身複製之前置換
        let t = null
        await patchFs('writeFileSync', (org) => (fp, data, ...args) => {
            if (path.dirname(String(fp)) === c.fdIn) {
                org(fpMade, made(Buffer.from(data).toString('utf8').match(/W\w{12}/)[0]))
            }
            return org(fp, data, ...args)
        }, async () => {
            t = await run(c, { W_FAKE_DOCX: fpMade })
        })
        assert.deepEqual([t.r, t.logs], ['ok', []])
        assert.deepEqual(listFields(readPart(readU8(c.fpOut), 'word/document.xml')), [{ code: 'ASK a', text: '舊' }, { code: 'PAGE', text: '1' }])
    })

    it('轉檔失敗、未產出、逾時: 暫存檔皆刪除, 訊息同沒有欄位者, 已存在之輸出檔不變', async function() {
        for (let [mode, opt] of [['partial', {}], ['none', {}], ['empty', {}], ['slow', { timeout: 800 }]]) {
            let es = []
            for (let code of ['PAGE', 'ASK']) {
                let c = mkCase(htmlField(code), buildDocx(para(field(code, '舊'))))
                fs.writeFileSync(c.fpOut, 'old')
                let t = await run(c, { W_FAKE_MODE: mode }, opt)
                assert.equal(t.got.fpHtml === c.fpHtml, code === 'PAGE')
                assert.equal(fs.readFileSync(c.fpOut, 'utf8'), 'old')
                es.push(t.e)
            }
            assert.equal(typeof es[0], 'string')
            assert.equal(es[0], es[1], mode)
        }
    })

    it('來源資料夾不可寫入: html須處理者以固定字串reject而不啟動轉檔器, 不須處理者照常; 模板之副本皆刪除', async function() {
        for (let code of ['PAGE', 'ASK']) {
            let c = mkCase(htmlField(code), buildDocx(para(field('ASK b', '舊'))))
            let icacls = (...args) => execFileSync(path.join(process.env.windir, 'System32', 'icacls.exe'), [c.fdIn, ...args], { windowsHide: true, stdio: 'ignore' })
            icacls('/deny', '*S-1-1-0:(WD)')
            try {
                assert.throws(() => fs.writeFileSync(path.join(c.fdIn, 'x'), ''), { code: 'EPERM' }) //前提
                let fps = []
                let t = await patchFs('writeFileSync', (org) => (fp, ...args) => {
                    fps.push(...(path.basename(String(fp)).startsWith('wh2d_') ? [fp] : []))
                    return org(fp, ...args)
                }, () => run(c))
                assert.deepEqual([fps.length, fps.filter((fp) => fs.existsSync(fp))], [1, []])
                if (code === 'PAGE') {
                    assert.equal(t.r, 'ok')
                }
                else {
                    assert.deepEqual([t.e, t.got], ['can not create a temporary copy of fpInHtml: EPERM', null])
                    assert.equal(fs.existsSync(c.fpOut), false)
                }
            }
            finally {
                icacls('/remove:d', '*S-1-1-0')
            }
        }
    })

    it('模板之副本無法寫出: 以固定字串reject而不含路徑, 不啟動轉檔器', async function() {
        let c = mkCase(htmlField('ASK'), buildDocx(para(field('ASK b', '舊'))))
        let t = await patchFs('writeFileSync', (org) => (fp, ...args) => {
            if (path.basename(String(fp)).startsWith('wh2d_')) {
                throw errOf('ENOSPC', 'write')
            }
            return org(fp, ...args)
        }, () => run(c))
        assert.deepEqual([t.e, t.got], ['can not create a temporary copy of fpInTemp: ENOSPC', null])
    })

    it('讀不出之模板(損壞、加密等)與讀取失敗之檔照原檔交給轉檔器; 讀取時暫時被占用者重試', async function() {
        let ask = buildDocx(para(field('ASK b', '舊')), { [core]: setAuthors('HOST', 'HOST') })
        let fpMade = path.join(fdW, 'made.docx')
        fs.writeFileSync(fpMade, ask)
        for (let b of ['', 'not a docx', Buffer.from('d0cf11e0a1b11ae1', 'hex'), ask.slice(0, -100)]) {
            let c = mkCase('<p>a</p>', b)
            let t = await run(c, { W_FAKE_DOCX: fpMade })
            assert.deepEqual([t.r, t.got.fpTemp, t.logs], ['ok', c.fpTemp, []])
            assert.deepEqual(authorsOf(readU8(c.fpOut)), ['', '']) //模板之作者未知, 與最後修改者相同者為執行者
        }

        //逾可讀上限: 維持原檔
        let big = Object.assign(new RangeError('File size is greater than 2 GiB'), { code: 'ERR_FS_FILE_TOO_LARGE' })
        let c = mkCase(htmlField('ASK'), ask)
        let t = await patchFs('readFileSync', (org) => (fp, ...args) => {
            if ([c.fpHtml, c.fpTemp].includes(fp) && isSrc()) {
                throw big
            }
            return org(fp, ...args)
        }, () => run(c))
        assert.deepEqual([t.r, t.got.fpHtml, t.got.fpTemp], ['ok', c.fpHtml, c.fpTemp])

        //暫時被占用: 重試後照常處理
        let errs = { [c.fpHtml]: ['EBUSY'], [c.fpTemp]: ['EPERM', 'EACCES'] }
        t = await patchFs('readFileSync', (org) => (fp, ...args) => {
            if (errs[fp]?.length > 0 && isSrc()) {
                throw errOf(errs[fp].pop(), 'open')
            }
            return org(fp, ...args)
        }, () => run(c))
        assert.deepEqual([t.r, t.got.fpHtml === c.fpHtml, t.got.fpTemp === c.fpTemp, errs], ['ok', false, false, { [c.fpHtml]: [], [c.fpTemp]: [] }])
    })

    it('無法還原欄位: 不交付產物, 已存在之輸出檔不變, 訊息不含路徑', async function() {
        let c = mkCase('<p>a</p>', buildDocx(para(field('ASK b', '舊'))))
        let fpBad = path.join(c.fd, 'bad.docx')
        fs.writeFileSync(fpBad, 'not a docx')
        fs.writeFileSync(c.fpOut, 'old')
        let t = await run(c, { W_FAKE_DOCX: fpBad })
        assert.match(t.e, /^can not restore the fields: invalid zip data$/)
        let isGen = (fp) => path.basename(String(fp)).startsWith('wh2d-')
        t = await patchFs('readFileSync', (org) => (fp, ...args) => {
            if (isGen(fp)) {
                throw errOf('EIO', 'read')
            }
            return org(fp, ...args)
        }, () => run(c))
        assert.equal(t.e, 'can not restore the fields: EIO')
        t = await patchFs('statSync', (org) => (fp, ...args) => (isGen(fp) && isSrc() ? { size: 2 ** 31 - 1 } : org(fp, ...args)), () => run(c, { W_FAKE_DOCX: fpBad }))
        assert.equal(t.e, 'can not restore the fields: invalid zip data') //上限以內者照常讀取
        t = await patchFs('statSync', (org) => (fp, ...args) => (isGen(fp) && isSrc() ? { size: 2 ** 31 } : org(fp, ...args)), () => run(c))
        assert.equal(t.e, 'can not restore the fields: docx is too large to be read into memory in one piece (2147483648 bytes, over the limit of 2147483647 bytes = 2 GiB)')
        assert.equal(fs.readFileSync(c.fpOut, 'utf8'), 'old')
    })

    it('使用者名稱: 依模板自帶之作者; 產物不是docx者照原樣交付, 只於opt.debug為true時警告; 寫入失敗者reject', async function() {
        for (let [tpl, want] of [['', ''], ['甲', 'HOST']]) { //後者之產出作者非執行者, 不動
            let c = mkCase('<p>a</p>', buildDocx('', { [core]: setAuthors(tpl, '') }))
            let fpMade = path.join(c.fd, 'made.docx')
            fs.writeFileSync(fpMade, buildDocx('', { [core]: setAuthors('HOST', 'HOST') }))
            let t = await run(c, { W_FAKE_DOCX: fpMade })
            assert.deepEqual([t.r, t.logs, authorsOf(readU8(c.fpOut))], ['ok', [], [want, '']])
        }
        let c = mkCase('<p>a</p>', buildDocx())
        let t = await run(c, { W_FAKE_DOCX: c.fpHtml })
        assert.deepEqual([t.r, t.logs], ['ok', [['author', '[w-html2docx WHtml2docx] author not cleared: properties']]])
        assert.ok(fs.readFileSync(c.fpOut).equals(fs.readFileSync(c.fpHtml)))
        t = await run(c, { W_FAKE_DOCX: c.fpHtml }, { debug: false })
        assert.deepEqual([t.r, t.logs], ['ok', []])

        let n = 0
        t = await patchFs('openSync', (org) => (fp, flag, ...args) => {
            if (flag === 'r+') {
                n++
                throw errOf('EBUSY', 'open')
            }
            return org(fp, flag, ...args)
        }, () => run(c))
        assert.equal(t.e, 'can not write fpOutDocx')
        assert.equal(n, 6) //被占用時重試
    })

    it('模板開啟追蹤修訂: 本次所記之修訂不留執行者名稱; 模板原有者不動; 未開啟者不處理', async function() {
        let now = new Date(Date.now() - new Date().getTimezoneOffset() * 60000).toISOString().slice(0, 16) + ':00Z'
        let ins = (author, date) => `<w:p><w:ins w:id="1" w:author="${author}" w:date="${date}"><w:r><w:t>a</w:t></w:r></w:ins></w:p>`
        let track = { 'word/settings.xml': (s) => s.replace('</w:settings>', '<w:trackRevisions/></w:settings>') }
        for (let [edits, want] of [[track, ''], [{}, 'HOST']]) {
            let c = mkCase('<p>a</p>', buildDocx(ins('HOST', '2020-01-01T00:00:00Z'), edits))
            let fpMade = path.join(c.fd, 'made.docx')
            fs.writeFileSync(fpMade, buildDocx(ins('HOST', '2020-01-01T00:00:00Z') + ins('HOST', now), { ...edits, [core]: setAuthors('HOST', 'HOST') }))
            let t = await run(c, { W_FAKE_DOCX: fpMade })
            assert.deepEqual([t.r, t.logs], ['ok', []])
            let authors = [...readPart(readU8(c.fpOut), 'word/document.xml').matchAll(/<w:ins [^>]*w:author="([^"]*)"/g)].map((m) => m[1])
            assert.deepEqual(authors, ['HOST', want])
        }

        //無法處理者照原樣交付而警告
        let c = mkCase('<p>a</p>', buildDocx('', track))
        let t = await run(c, { W_FAKE_DOCX: c.fpHtml })
        assert.deepEqual([t.r, t.logs.map((v) => v[1])], ['ok', ['[w-html2docx WHtml2docx] author not cleared: properties']])
    })

    it('警告出口之回傳值: 只有then之物件不呼叫其then, 拒絕之Promise不成為未處理之rejection', async function() {
        let c = mkCase('<p>a</p>', buildDocx())
        let [n, nLog, us] = [0, 0, []]
        let onU = (err) => us.push(err)
        let outs = [() => ({
            then: () => {
                n++
            }
        }), () => Promise.reject(new Error('x')), () => {
            throw new Error('x')
        }]
        process.on('unhandledRejection', onU)
        try {
            for (let out of outs) {
                let funLog = () => {
                    nLog++
                    return out()
                }
                let t = await run(c, { W_FAKE_STDERR: 'warning: list-spacing: 3\n' }, { funLog })
                assert.equal(t.r, 'ok')
                await new Promise((resolve) => setImmediate(resolve))
            }
        }
        finally {
            process.off('unhandledRejection', onU)
        }
        assert.deepEqual([n, nLog, us], [0, 3, []])
    })

})
