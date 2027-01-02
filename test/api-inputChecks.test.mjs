import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import assert from 'assert'
import { pathToFileURL } from 'url'
import { execSync } from 'child_process'
import { buildFakePkg } from './tools/fakeHtml2docx.mjs'


//WHtml2docx之入口檢測(規則R-INPUT-01~07)與輸出檔之寫出(規則R-OUT-01~05), 見sgud/rule/rulebook.md: 全部以替身轉檔器(test/tools/fakeHtml2docx.mjs)驗證, 不需Word
//  替身經真實流程(ensureBins校驗取得, 實際起行程), 記錄收到之JSON; 「不啟動轉檔器」以runs.log無紀錄斷言, 「不毀輸入」以位元組雜湊斷言
//  替身預設不覆寫既有檔, 且只寫於夾具資料夾之內, 故入口檢測被拿掉之變異亦不致毀損repo內檔案(套件內建模板src/tmp.docx仍以雜湊斷言);
//  R-INPUT-02之案另設W_FAKE_OVERWRITE=1使替身覆寫夾具內之既存檔, 入口檢測失效時輸入檔確實被毀, 雜湊斷言才有鑑別力
//  訊息斷言用assert.ok加固定說明(不內插傳入之值): 實際值可能為已撤銷之Proxy等, 組失敗訊息時會拋錯而使輸出截斷
//  檔案符號連結: 建立須特權(本機得EPERM), 故以asFileLink令lstat回報指定路徑為連結(stat照常跟進)模擬; 有權限之機器另以實際連結驗
describe('WHtml2docx entry checks (fake converter)', function() {

    //check
    if (process.platform !== 'win32') {
        return
    }

    let fdW = path.resolve('./test/_tmp/api-inputChecks')
    let fk = null
    let WHtml2docx = null
    let restoreEnv = null
    let fpHtml = ''
    let fpTemp = ''
    let fpBuiltin = path.resolve('./src/tmp.docx')
    let shaBuiltin = ''
    let seq = 0

    let sha = (fp) => crypto.createHash('sha256').update(fs.readFileSync(fp)).digest('hex')
    let fpNew = () => path.join(fdW, 'out', `o${++seq}.docx`)

    //links, 本測試建立之目錄連結: 由after逐一拆除(只移除連結本身), 再刪除資料夾
    let links = []
    function mkJunction(target, link) {
        fs.symlinkSync(target, link, 'junction')
        links.push(link)
        return link
    }
    function dropLink(link) {
        try {
            fs.lstatSync(link)
        }
        catch (e) {
            return
        }
        fs.rmdirSync(link)
    }

    //asFileLink, 於fun執行期間令lstat回報fps各路徑為檔案符號連結(非檔案), stat照常跟進(不存在者即ENOENT, 等同懸空連結); wsemi與本套件共用內建fs之預設物件
    async function asFileLink(fps, fun) {
        let set = new Set(fps.map((v) => path.resolve(v).toLowerCase()))
        let org = fs.lstatSync
        fs.lstatSync = function(p, ...args) {
            if (typeof p === 'string' && set.has(path.resolve(p).toLowerCase())) {
                return { isSymbolicLink: () => true, isFile: () => false, isDirectory: () => false, isFIFO: () => false, isSocket: () => false, size: 0, dev: 0, ino: 0 }
            }
            return org.call(this, p, ...args)
        }
        try {
            assert.ok(fps.every((v) => fs.lstatSync(v).isSymbolicLink() === true), 'the simulation should be in effect')
            return await fun()
        }
        finally {
            fs.lstatSync = org
        }
    }

    //call, 呼叫並收集結果(不拋錯)
    async function call(fpIn, fpOut, opt) {
        let r = null
        let e = null
        let rejected = false
        try {
            r = await WHtml2docx(fpIn, fpOut, opt)
        }
        catch (err) {
            e = err
            rejected = true
        }
        return { r, e, rejected }
    }

    //asRealPath, 於fun執行期間令realpathSync.native對kp各鍵(路徑)回報所指之值(字串為實際位置, null為取不到), 與asFileLink合用以模擬檔案連結之目標
    async function asRealPath(kp, fun) {
        let map = new Map(Object.keys(kp).map((k) => [path.resolve(k).toLowerCase(), kp[k]]))
        let org = fs.realpathSync.native
        fs.realpathSync.native = function(p, ...args) {
            let k = path.resolve(String(p)).toLowerCase()
            if (map.has(k)) {
                if (map.get(k) === null) {
                    throw Object.assign(new Error('EACCES'), { code: 'EACCES' })
                }
                return map.get(k)
            }
            return org.call(this, p, ...args)
        }
        try {
            return await fun()
        }
        finally {
            fs.realpathSync.native = org
        }
    }

    //withEnv, 於fun執行期間設定環境變數(值為undefined者為移除), 其後還原
    async function withEnv(env, fun) {
        let bk = {}
        let set = (kp) => {
            for (let k of Object.keys(kp)) {
                if (kp[k] === undefined) {
                    delete process.env[k]
                }
                else {
                    process.env[k] = kp[k]
                }
            }
        }
        for (let k of Object.keys(env)) {
            bk[k] = process.env[k]
        }
        set(env)
        try {
            return await fun()
        }
        finally {
            set(bk)
        }
    }

    //isTempOf, 轉檔器收到之fpTmp是否為fpFinal同一資料夾(寫法亦同)之專屬暫存檔名(R-OUT-01)
    function isTempOf(fpTmp, fpFinal) {
        return path.dirname(fpTmp) === path.dirname(fpFinal) && /^wh2d-[0-9A-Za-z]{10}\.docx$/.test(path.basename(fpTmp))
    }

    //okRun, 以合法輸出路徑呼叫並回傳轉檔器收到之JSON(須成功且只啟動一次)
    async function okRun(opt) {
        fk.reset()
        let c = await withEnv({ W_FAKE_DOCX: fpBuiltin }, () => call(fpHtml, fpNew(), opt)) //產出為docx, 否則另有作者未清除之警告
        assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
        let runs = fk.runs()
        assert.ok(runs.length === 1, 'the converter should be started once')
        return runs[0]
    }

    before(function() {
        this.timeout(120000)
        fs.rmSync(fdW, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        fs.mkdirSync(fdW, { recursive: true })
        fk = buildFakePkg(fdW)
        let keys = Object.keys(fk.env)
        let bk = {}
        for (let k of keys) {
            bk[k] = process.env[k]
            process.env[k] = fk.env[k]
        }
        restoreEnv = () => {
            for (let k of keys) {
                if (bk[k] === undefined) {
                    delete process.env[k]
                }
                else {
                    process.env[k] = bk[k]
                }
            }
        }
        fpHtml = path.join(fdW, 'in.html')
        fs.writeFileSync(fpHtml, '<p>input</p>')
        fpTemp = path.join(fdW, 'tpl.docx')
        fs.copyFileSync(fpBuiltin, fpTemp)
        shaBuiltin = sha(fpBuiltin)
        return import(pathToFileURL(fk.fpModule).href)
            .then((m) => {
                WHtml2docx = m.default
            })
    })

    beforeEach(function() {
        fk.reset()
    })

    after(function() {
        if (restoreEnv) {
            restoreEnv()
        }

        //拆除本測試建立之目錄連結(只移除連結, 不跟進目標), 再刪除資料夾
        for (let fpLink of [path.join(fdW, 'alias'), ...links]) {
            dropLink(fpLink)
        }
        fs.rmSync(fdW, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (e) {}
    })

    describe('R-INPUT-01 fpOutDocx之形式', function() {

        //[值, 預期之固定訊息]; 值為字串者含辨識用字樣TOKEN, 訊息不得含它
        let tokenExist = 'TOKEN_NOT_ECHOED'
        let msgEmpty = 'invalid fpOutDocx: must be a non-empty string'
        let msgBlank = 'invalid fpOutDocx: must be a non-blank string'
        let msgNul = 'invalid fpOutDocx: must not contain a NUL character'
        let msgForm = 'invalid fpOutDocx: must be a file path'
        let msgLong = 'invalid fpOutDocx: file name too long'
        let msgExist = 'invalid fpOutDocx: must be a file or not exist'
        let msgUnder = 'invalid fpOutDocx: must be under a folder'
        let rv = Proxy.revocable({}, {})
        rv.revoke()
        let cases = [
            ['undefined', undefined, msgEmpty],
            ['null', null, msgEmpty],
            ['空字串', '', msgEmpty],
            ['數字', 123, msgEmpty],
            ['物件', { a: 1 }, msgEmpty],
            ['陣列', ['x.docx'], msgEmpty],
            ['布林', true, msgEmpty],
            ['Symbol', Symbol('x'), msgEmpty],
            ['已撤銷之Proxy', rv.proxy, msgEmpty],
            ['半形空白', '   ', msgBlank],
            ['全形空白', '\u3000\u3000', msgBlank],
            ['含NUL', `${fdW}/neverMade/${tokenExist}\0.docx`, msgNul],
            ['以/結尾', `${fdW}/neverMade/${tokenExist}/`, msgForm],
            ['以反斜線結尾', `${fdW}\\neverMade\\${tokenExist}\\`, msgForm],
            ['.', '.', msgForm],
            ['..', '..', msgForm],
            ['尾端為.', `${fdW}/neverMade/${tokenExist}/..`, msgForm],
            ['保留裝置名nul.docx', `${fdW}/neverMade/${tokenExist}/nul.docx`, msgForm],
            ['保留裝置名COM1', `${fdW}/neverMade/${tokenExist}/COM1`, msgForm],
            ['資料流寫法', `${fdW}/neverMade/${tokenExist}.docx::$DATA`, msgForm],
            ['含<', `${fdW}/neverMade/${tokenExist}<.docx`, msgForm],
            ['含?', `${fdW}/neverMade/${tokenExist}?.docx`, msgForm],
            ['含|', `${fdW}/neverMade/${tokenExist}|.docx`, msgForm],
            ['尾端為點', `${fdW}/neverMade/${tokenExist}.docx.`, msgForm],
            ['尾端為空白', `${fdW}/neverMade/${tokenExist}.docx `, msgForm],
            ['磁碟根', 'C:\\', msgForm],
            ['磁碟代號', 'C:', msgForm],
            ['UNC分享根', '\\\\localhost\\C$\\', msgForm],
            ['裝置命名空間(具名管道)', `\\\\.\\pipe\\${tokenExist}`, msgForm],
            ['裝置命名空間(磁碟區GUID)', `\\\\?\\Volume{00000000-0000-0000-0000-000000000000}\\${tokenExist}.docx`, msgForm],
            ['遠端具名管道', `\\\\localhost\\pipe\\${tokenExist}`, msgForm],
            ['遠端具名管道(斜線寫法)', `//localhost/pipe/${tokenExist}`, msgForm],
            ['\\\\?\\UNC寫法之遠端具名管道', `\\\\?\\UNC\\localhost\\pipe\\${tokenExist}`, msgForm],
            ['只有伺服器名之UNC', '\\\\localhost', msgForm],
            ['不帶尾端分隔字元之UNC分享根', '\\\\localhost\\C$', msgForm],
            ['檔名超過255字元', `${fdW}/neverMade/${tokenExist}${'a'.repeat(240)}.docx`, msgLong],
        ]

        for (let i = 0; i < cases.length; i++) {
            let [name, v, msg] = cases[i]
            it(`R-INPUT-01 ${name}: 以固定說明字串reject(非TypeError物件), 不回顯傳入之值, 不建資料夾, 不啟動轉檔器`, async function() {
                let c = await call(fpHtml, v)
                assert.ok(c.rejected === true, 'should reject')
                assert.ok(typeof c.e === 'string', 'should reject a string, not an Error object')
                assert.ok(c.e === msg, `message should be the fixed text of case #${i}`)
                assert.ok(c.e.includes(tokenExist) === false, 'message should not echo the given value')
                assert.ok(fk.runs().length === 0, 'the converter should not be started')
                assert.ok(fs.existsSync(path.join(fdW, 'neverMade')) === false, 'no folder should be created before the check')
            })
        }

        it('R-INPUT-01 已存在之資料夾: reject固定說明字串, 不啟動轉檔器', async function() {
            let c = await call(fpHtml, fdW)
            assert.ok(c.rejected === true && c.e === msgExist, 'should reject with the fixed text')
            assert.ok(fk.runs().length === 0, 'the converter should not be started')

            //跟隨連結: 經目錄連結到達之資料夾亦同(下一案之連結由本案建立並於after拆除)
            let fpLink = path.join(fdW, 'alias')
            fs.symlinkSync(fdW, fpLink, 'junction')
            let c2 = await call(fpHtml, fpLink)
            assert.ok(c2.rejected === true && c2.e === msgExist, 'a folder reached by a junction should be rejected too')
            fs.rmdirSync(fpLink)
            assert.ok(fs.existsSync(fdW) === true && fs.existsSync(fpHtml) === true, 'the junction target should be intact')
        })

        it('R-INPUT-01 上層為檔案或不存在之磁碟機: 以固定說明reject, 不回顯路徑, 不啟動轉檔器', async function() {
            let drive = [...'QRSTUVWXYZ'].find((v) => !fs.existsSync(`${v}:\\`))
            assert.ok(drive !== undefined, 'a free drive letter is needed')
            for (let v of [path.join(fpHtml, `${tokenExist}.docx`), path.join(fpHtml, 'sub', `${tokenExist}.docx`), `${drive}:\\${tokenExist}\\x.docx`]) {
                let c = await call(fpHtml, v)
                assert.ok(c.rejected === true && c.e === msgUnder, 'should reject with the fixed text')
                assert.ok(c.e.includes(tokenExist) === false, 'message should not echo the given value')
            }
            assert.ok(fk.runs().length === 0, 'the converter should not be started')
        })

        it('R-INPUT-01 懸空之junction或指向檔案之junction: 為輸出位置者reject「須為檔案或不存在」, 為上層者reject「須位於資料夾之下」, 不啟動轉檔器', async function() {
            let fdGone = path.join(fdW, `gone-${tokenExist}`)
            fs.mkdirSync(fdGone, { recursive: true })
            let jDang = mkJunction(fdGone, path.join(fdW, 'j01-dang'))
            fs.rmdirSync(fdGone)
            let jFile = mkJunction(fpHtml, path.join(fdW, 'j01-file'))
            for (let j of [jDang, jFile]) {
                let c = await call(fpHtml, j)
                assert.ok(c.rejected === true && c.e === msgExist, 'the link itself as the output should be rejected')
                let c2 = await call(fpHtml, path.join(j, `${tokenExist}.docx`))
                assert.ok(c2.rejected === true && c2.e === msgUnder, 'an output below the link should be rejected')
            }
            assert.ok(fk.runs().length === 0, 'the converter should not be started')
            assert.ok(fs.existsSync(fdGone) === false, 'the target of the dangling link should not be created')
            dropLink(jDang)
            dropLink(jFile)
        })

        it('R-INPUT-01 合法輸出路徑(相對, 絕對, 巢狀不存在之資料夾, 含中文與空白之檔名): 轉檔成功並自動建立上層資料夾, 轉檔器收到絕對路徑', async function() {
            let fpRel = path.relative(path.resolve(), path.join(fdW, 'out2', 'sub dir', '輸出 檔.docx'))
            let c = await call(fpHtml, fpRel)
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            let runs = fk.runs()
            assert.ok(runs.length === 1, 'the converter should be started once')
            let fpAbs = path.join(fdW, 'out2', 'sub dir', '輸出 檔.docx')
            assert.strict.deepEqual(true, isTempOf(runs[0].fpOut, fpAbs))
            assert.strict.deepEqual(true, fs.existsSync(fpAbs))
        })

        it('R-INPUT-01 以\\\\?\\起首之磁碟寫法(長路徑寫法)為合法之檔案路徑: 入口不拒收, 轉檔器被啟動(替身之.NET Framework不收此寫法而自行失敗, 與入口檢測無關)', async function() {
            let fpLong = `\\\\?\\${path.join(fdW, 'out3', 'long.docx')}`
            let c = await call(fpHtml, fpLong)
            assert.ok(c.rejected === false || (typeof c.e === 'string' && c.e.startsWith('invalid fpOutDocx') === false), 'should not be rejected by the entry check')
            assert.strict.deepEqual(1, fk.runs().length)
            assert.strict.deepEqual(true, isTempOf(fk.runs()[0].fpOut, fpLong))
        })

    })

    describe('R-INPUT-02 輸出不得毀輸入', function() {

        let shaHtml = ''
        let bkOverwrite

        //替身覆寫夾具內之既存檔(只限夾具內, 見fakeHtml2docx.mjs): 入口檢測失效時輸入檔確實被毀, 使本組之雜湊斷言有鑑別力
        before(function() {
            bkOverwrite = process.env.W_FAKE_OVERWRITE
            process.env.W_FAKE_OVERWRITE = '1'
        })

        after(function() {
            if (bkOverwrite === undefined) {
                delete process.env.W_FAKE_OVERWRITE
            }
            else {
                process.env.W_FAKE_OVERWRITE = bkOverwrite
            }
        })

        beforeEach(function() {
            shaHtml = sha(fpHtml)
        })

        let msgHtml = 'invalid fpOutDocx: must not be the same file as fpInHtml'
        let msgTemp = 'invalid fpOutDocx: must not be the same file as fpInTemp'

        async function rejectSame(fpIn, fpOut, opt, msg) {
            let c = await call(fpIn, fpOut, opt)
            assert.ok(c.rejected === true && typeof c.e === 'string', 'should reject a string')
            assert.ok(c.e === msg, 'should reject with the fixed text')
            assert.ok(fk.runs().length === 0, 'the converter should not be started')
        }

        it('R-INPUT-02 fpOutDocx與fpInHtml為同一路徑(相對, 絕對, 大小寫與分隔字元寫法不同, \\\\?\\寫法): 入口拒收, 輸入html未被更動, 不啟動轉檔器', async function() {
            let abs = path.resolve(fpHtml)
            let rel = path.relative(path.resolve(), abs)
            for (let v of [abs, rel, `./${rel}`, abs.toUpperCase(), abs.replace(/\\/g, '/'), `\\\\?\\${abs}`]) {
                await rejectSame(fpHtml, v, undefined, msgHtml)
            }
            assert.strict.deepEqual(shaHtml, sha(fpHtml))
        })

        it('R-INPUT-02 檔案身分層: fpOutDocx以硬連結, 經junction之資料夾到達fpInHtml(路徑字串不同)亦拒收, 輸入html與其連結皆未被更動', async function() {
            //硬連結
            let fpLk = path.join(fdW, 'hardlink.html')
            fs.rmSync(fpLk, { force: true })
            fs.linkSync(fpHtml, fpLk)
            await rejectSame(fpHtml, fpLk, undefined, msgHtml)
            fs.rmSync(fpLk, { force: true })

            //經junction之資料夾
            let fdReal = path.join(fdW, 'real')
            let fpLink = path.join(fdW, 'alias')
            fs.mkdirSync(fdReal, { recursive: true })
            fs.copyFileSync(fpHtml, path.join(fdReal, 'in2.html'))
            let sha2 = sha(path.join(fdReal, 'in2.html'))
            fs.symlinkSync(fdReal, fpLink, 'junction')
            try {
                await rejectSame(path.join(fdReal, 'in2.html'), path.join(fpLink, 'in2.html'), undefined, msgHtml)
                await rejectSame(path.join(fpLink, 'in2.html'), path.join(fdReal, 'in2.html'), undefined, msgHtml)
            }
            finally {
                fs.rmdirSync(fpLink) //只移除連結
            }
            assert.strict.deepEqual(sha2, sha(path.join(fdReal, 'in2.html')))
            assert.strict.deepEqual(shaHtml, sha(fpHtml))
        })

        it('R-INPUT-02 檔案身分層: UNC管理分享寫法(\\\\localhost\\X$\\...)到達fpInHtml亦拒收(環境無管理分享時略過)', async function() {
            let unc = `\\\\localhost\\${fpHtml[0]}$${fpHtml.slice(2)}`
            if (!fs.existsSync(unc)) {
                console.log(`      (skip) admin share is not reachable: ${unc.replace(fdW, '<fdW>')}`)
                this.skip()
            }
            await rejectSame(fpHtml, unc, undefined, msgHtml)
            assert.strict.deepEqual(shaHtml, sha(fpHtml))
        })

        it('R-INPUT-02 檔案身分層: 8.3短檔名(上層資料夾仍為長名)到達fpInHtml亦拒收, 兩個方向皆然(磁碟區未產生短檔名時略過)', async function() {
            let fpLong = path.join(fdW, 'long input file name.html')
            fs.writeFileSync(fpLong, '<p>long</p>')
            let shaL = sha(fpLong)

            //以cmd之%~snxI取最末段之短檔名(ASCII), 與長名之上層資料夾組合(路徑字串不同, 檔案身分相同)
            let sn = ''
            try {
                sn = execSync(`for %I in ("${fpLong}") do @echo %~snxI`, { shell: 'cmd.exe', windowsHide: true, encoding: 'latin1' }).trim()
            }
            catch (err) {}
            let fpShort = path.join(fdW, sn)
            if (sn === '' || sn.toLowerCase() === path.basename(fpLong).toLowerCase() || !fs.existsSync(fpShort)) {
                console.log('      (skip) 8.3 short names are not available on this volume')
                this.skip()
            }
            assert.ok(fpShort.toLowerCase() !== fpLong.toLowerCase(), 'the short path should be spelled differently')
            await rejectSame(fpLong, fpShort, undefined, msgHtml)
            await rejectSame(fpShort, fpLong, undefined, msgHtml)
            assert.strict.deepEqual(shaL, sha(fpLong))
        })

        it('R-INPUT-02 fpOutDocx為opt.fpInTemp(模板)之同一檔(同一路徑, 硬連結): 入口拒收, 模板未被更動', async function() {
            let shaT = sha(fpTemp)
            await rejectSame(fpHtml, fpTemp, { fpInTemp: fpTemp }, msgTemp)
            await rejectSame(fpHtml, fpTemp.toUpperCase(), { fpInTemp: fpTemp }, msgTemp)
            let fpLk = path.join(fdW, 'tpl-hard.docx')
            fs.rmSync(fpLk, { force: true })
            fs.linkSync(fpTemp, fpLk)
            await rejectSame(fpHtml, fpLk, { fpInTemp: fpTemp }, msgTemp)
            fs.rmSync(fpLk, { force: true })
            assert.strict.deepEqual(shaT, sha(fpTemp))
        })

        it('R-INPUT-02 未給opt.fpInTemp時模板為套件內建者: fpOutDocx為內建模板(src/tmp.docx)之同一檔亦拒收, 內建模板未被更動', async function() {
            await rejectSame(fpHtml, fpBuiltin, undefined, msgTemp)
            await rejectSame(fpHtml, './src/tmp.docx', {}, msgTemp)
            assert.strict.deepEqual(shaBuiltin, sha(fpBuiltin))
        })

        it('R-INPUT-02 兩者皆同時(fpInHtml與fpInTemp為同一檔且即fpOutDocx): 以fpInHtml之說明拒收', async function() {
            await rejectSame(fpHtml, fpHtml, { fpInTemp: fpHtml }, msgHtml)
        })

        it('R-INPUT-02 對照: fpOutDocx為另一個既存檔(內容相同之複本, 同資料夾)或不存在之同名不同副檔名者, 不誤判為同一檔', async function() {
            let fpCopy = path.join(fdW, 'in-copy.html')
            fs.copyFileSync(fpHtml, fpCopy)
            fk.reset()
            let c = await call(fpHtml, fpCopy)
            assert.ok(c.rejected === false && c.r === 'ok', 'a different existing file should not be judged as the input')
            assert.strict.deepEqual(1, fk.runs().length)

            fk.reset()
            let fpSibling = fpHtml.replace(/\.html$/, '.docx')
            let c2 = await call(fpHtml, fpSibling)
            assert.ok(c2.rejected === false && c2.r === 'ok', 'a sibling output should not be judged as the input')
            assert.strict.deepEqual(1, fk.runs().length)
            assert.strict.deepEqual(shaHtml, sha(fpHtml))
        })

    })

    describe('R-INPUT-02 chkOutTarget(檔案身分層)', function() {

        let chkOutTarget = null
        let msg = 'invalid fpOutDocx: must not be the same file as fpInHtml'
        let judge = (fpOut, fpIn) => chkOutTarget(fpOut, [{ key: 'fpInHtml', fp: fpIn }])

        before(async function() {
            let m = await import(pathToFileURL(path.join(fdW, 'pkg', 'src', 'chkInput.mjs')).href)
            chkOutTarget = m.chkOutTarget
        })

        it('路徑字串不同者: 輸出不存在不判; 硬連結判為同一檔; 內容相同之複本不判', function() {
            let fpLk = path.join(fdW, 'id-hard.html')
            let fpCp = path.join(fdW, 'id-copy.html')
            fs.rmSync(fpLk, { force: true })
            fs.linkSync(fpHtml, fpLk)
            fs.copyFileSync(fpHtml, fpCp)
            assert.strict.deepEqual('', judge(path.join(fdW, 'no-such-file.bin'), fpHtml))
            assert.strict.deepEqual(msg, judge(fpLk, fpHtml))
            assert.strict.deepEqual('', judge(fpCp, fpHtml))
            fs.rmSync(fpLk, { force: true })
            fs.rmSync(fpCp, { force: true })
        })

        it('檔案系統不提供ino(0)或取狀態拋錯者不判; 以bigint取狀態(超出安全整數之相異ino不併為同一檔)', function() {
            //以狀態替身驗: 2^60+1與2^60+2轉為Number即相等
            let stats = {
                'zz-zero-a': { dev: 1n, ino: 0n },
                'zz-zero-b': { dev: 1n, ino: 0n },
                'zz-big-a': { dev: 7n, ino: 1152921504606846977n },
                'zz-big-b': { dev: 7n, ino: 1152921504606846978n },
                'zz-big-c': { dev: 7n, ino: 1152921504606846977n },
                'zz-dev': { dev: 8n, ino: 1152921504606846977n },
            }
            let seen = []
            let org = fs.statSync
            fs.statSync = function(p, o) {
                let k = typeof p === 'string' ? path.basename(p) : ''
                if (k.startsWith('zz-')) {
                    seen.push(Boolean(o && o.bigint))
                    if (!stats[k]) {
                        throw new Error('x')
                    }
                    return stats[k]
                }
                return org.apply(this, arguments)
            }
            try {
                let at = (k) => path.join(fdW, k)
                assert.strict.deepEqual('', judge(at('zz-zero-a'), at('zz-zero-b')))
                assert.strict.deepEqual('', judge(at('zz-big-a'), at('zz-big-b')))
                assert.strict.deepEqual('', judge(at('zz-big-a'), at('zz-dev')))
                assert.strict.deepEqual(msg, judge(at('zz-big-a'), at('zz-big-c')))
                assert.strict.deepEqual('', judge(at('zz-big-a'), at('zz-throws')))
                assert.ok(seen.length > 0 && seen.every((v) => v === true), 'the identity should be read with bigint')
            }
            finally {
                fs.statSync = org
            }
        })

    })

    describe('R-INPUT-02 chkOutTarget(路徑字串層: 以不存在之路徑單測, 檔案身分層無從判定者)', function() {

        let chkOutTarget = null
        let fdNo = ''
        let abs = ''
        let absTpl = ''
        let ins = []

        before(async function() {
            let m = await import(pathToFileURL(path.join(fdW, 'pkg', 'src', 'chkInput.mjs')).href)
            chkOutTarget = m.chkOutTarget
            fdNo = path.join(fdW, 'no-such-folder')
            abs = path.join(fdNo, 'in.html')
            absTpl = path.join(fdNo, 'tpl.docx')
            ins = [{ key: 'fpInHtml', fp: abs }, { key: 'fpInTemp', fp: absTpl }]
        })

        it('前提: 測試之路徑皆不存在(檔案身分層取不到, 只有路徑字串層可判)', function() {
            assert.ok(fs.existsSync(fdNo) === false, 'the folder should not exist')
        })

        it('同一路徑之各種寫法(大小寫, 正斜線, 重複分隔字元, 含.與..之路徑, \\\\?\\寫法)皆判為同一檔: 輸入為fpInHtml者回fpInHtml之說明, 為模板者回fpInTemp之說明', function() {
            let spells = [
                abs,
                abs.toUpperCase(),
                abs.toLowerCase(),
                abs.replace(/\\/g, '/'),
                `${fdW}\\\\no-such-folder\\\\in.html`,
                `${fdNo}\\.\\in.html`,
                `${fdNo}\\sub\\..\\in.html`,
                `\\\\?\\${abs}`,
            ]
            for (let v of spells) {
                assert.strict.deepEqual('invalid fpOutDocx: must not be the same file as fpInHtml', chkOutTarget(path.resolve(v), ins), `fpInHtml: ${v.replace(fdW, '<fdW>')}`)
                let t = v.replace(/in\.html$/i, 'tpl.docx')
                assert.strict.deepEqual('invalid fpOutDocx: must not be the same file as fpInTemp', chkOutTarget(path.resolve(t), ins), `fpInTemp: ${t.replace(fdW, '<fdW>')}`)
            }
        })

        it('對照: 名稱相近或位置不同之不存在路徑(副檔名不同, 多一字元, 前綴同名資料夾, 子資料夾, 上層資料夾)不誤判', function() {
            let others = [
                path.join(fdNo, 'in.htm'),
                path.join(fdNo, 'in.html2'),
                path.join(fdNo, 'xin.html'),
                path.join(fdNo, 'in.docx'),
                path.join(fdW, 'no-such-folder2', 'in.html'),
                path.join(fdNo, 'sub', 'in.html'),
                fdNo,
            ]
            for (let v of others) {
                assert.strict.deepEqual('', chkOutTarget(path.resolve(v), ins), `should not be judged: ${v.replace(fdW, '<fdW>')}`)
            }
        })

    })

    describe('R-INPUT-03~05 opt之數值與字型', function() {

        it('合法輸入之轉檔器輸入不變: 欄位, 預設值與絕對路徑(opt未給)', async function() {
            let o = await okRun(undefined)
            assert.strict.deepEqual(true, isTempOf(o.fpOut, path.join(fdW, 'out', `o${seq}.docx`)))
            assert.strict.deepEqual({
                fpInSrc: fpHtml,
                fpInTemp: fpBuiltin,
                fpOut: o.fpOut,
                fontFamilies: ['標楷體', 'Times New Roman'],
                imgRatioWidthMax: 1,
                imgRatioHeightMax: 1,
                imgHeightReserveLines: null,
                saveRetryCount: null,
                saveRetryInterval: null,
                timeLimit: 1800000,
            }, o)
        })

        it('合法輸入之轉檔器輸入不變: 各鍵給合法值(數字與數字字串)', async function() {
            let o = await okRun({ fpInTemp: fpTemp, fontFamilies: ['新細明體', 'Georgia'], imgRatioWidthMax: 0.3, imgRatioHeightMax: '0.7', imgHeightReserveLines: '4', saveRetryCount: 2, saveRetryInterval: '250' })
            assert.strict.deepEqual(fpTemp, o.fpInTemp)
            assert.strict.deepEqual(['新細明體', 'Georgia'], o.fontFamilies)
            assert.strict.deepEqual(0.3, o.imgRatioWidthMax)
            assert.strict.deepEqual(0.7, o.imgRatioHeightMax)
            assert.strict.deepEqual(4, o.imgHeightReserveLines)
            assert.strict.deepEqual(2, o.saveRetryCount)
            assert.strict.deepEqual(250, o.saveRetryInterval)
        })

        //R-INPUT-03(H4): 兩比例之範圍為大於0且至多1, 超出取預設1
        let ratioKeys = ['imgRatioWidthMax', 'imgRatioHeightMax']
        for (let k of ratioKeys) {
            it(`R-INPUT-03 ${k}: 大於0且至多1之數字與數字字串照用`, async function() {
                for (let [v, want] of [[0.5, 0.5], ['0.5', 0.5], [' 0.5 ', 0.5], ['.5', 0.5], ['5e-1', 0.5], [1, 1], ['1', 1], [0.0001, 0.0001], [1e-7, 1e-7]]) {
                    let o = await okRun({ [k]: v })
                    assert.ok(o[k] === want, `${k} given ${typeof v} should be used as ${want}`)
                }
            })
            it(`R-INPUT-03 ${k}: 超出範圍(0, 負數, 大於1, 無限大)或非數字取預設1`, async function() {
                //true若被當成數字(轉為1)恰等於預設1, 本案無從分辨(取預設與取用皆得1), 僅記錄其不致拋錯; 其餘無效值皆非1, 取預設與取用可分辨
                let bad = [0, -0, -0.5, 1.0000001, 1.5, 2, 5, 38, 1e21, Number.MAX_VALUE, Infinity, -Infinity, NaN, '5', '1.0000001', '0', '-0.5', '0x10', '0b11', '1e3', '1e400', '', ' ', 'abc', true, false, [], [0.5], {}, null, undefined]
                for (let v of bad) {
                    let o = await okRun({ [k]: v })
                    assert.ok(o[k] === 1, `${k} given #${bad.indexOf(v)} (${typeof v}) should be the default 1`)
                }
            })
        }

        //R-INPUT-04(H5): 整數類為非負安全整數(數字或十進位數字字串), 數值類為非負有限數, 其餘為null(由轉檔器採其預設)
        for (let k of ['imgHeightReserveLines', 'saveRetryCount']) {
            it(`R-INPUT-04 ${k}: 非負整數(數字與十進位數字字串)照用`, async function() {
                for (let [v, want] of [[0, 0], [1, 1], [3, 3], [38, 38], ['0', 0], ['3', 3], [' 3 ', 3], ['+3', 3], ['3.0', 3], ['1e3', 1000], [2147483647, 2147483647]]) {
                    let o = await okRun({ [k]: v })
                    assert.ok(o[k] === want, `${k} given ${typeof v} should be used as ${want}`)
                }
            })
            it(`R-INPUT-04 ${k}: 負數, 小數, 十六進位或二進位字串, 非有限數, 超出安全整數或非數字為null`, async function() {
                let bad = [-1, '-1', 1.5, '1.5', '3.5', '0x10', '0b11', Infinity, -Infinity, NaN, 1e21, 2 ** 53, Number.MAX_VALUE, '9007199254740993', '', ' ', 'abc', true, false, [], [3], {}, null, undefined]
                for (let v of bad) {
                    let o = await okRun({ [k]: v })
                    assert.ok(o[k] === null, `${k} given #${bad.indexOf(v)} (${typeof v}) should be null`)
                }
            })
        }

        it('R-INPUT-04 saveRetryInterval: 非負有限數(數字與十進位數字字串)照用, 範圍上限由轉檔器判定', async function() {
            for (let [v, want] of [[0, 0], [300, 300], ['250', 250], [1.5, 1.5], ['1.5', 1.5], [1e10, 1e10], [2147483647, 2147483647], [4294967296, 4294967296]]) {
                let o = await okRun({ saveRetryInterval: v })
                assert.ok(o.saveRetryInterval === want, `saveRetryInterval given ${typeof v} should be used as ${want}`)
            }
        })

        it('R-INPUT-04 saveRetryInterval: 負數, 十六進位或二進位字串, 非有限數或非數字為null', async function() {
            let bad = [-1, '-1', '0x10', '0b11', Infinity, -Infinity, NaN, '1e400', '', ' ', 'abc', true, false, [], [3], {}, null, undefined]
            for (let v of bad) {
                let o = await okRun({ saveRetryInterval: v })
                assert.ok(o.saveRetryInterval === null, `saveRetryInterval given #${bad.indexOf(v)} (${typeof v}) should be null`)
            }
        })

        it('R-INPUT-04 各鍵獨立: 一個鍵無效不影響其他鍵(不互相取值)', async function() {
            let o = await okRun({ imgRatioWidthMax: 0.25, imgRatioHeightMax: 5, imgHeightReserveLines: 7, saveRetryCount: -1, saveRetryInterval: 90 })
            assert.strict.deepEqual([0.25, 1, 7, null, 90], [o.imgRatioWidthMax, o.imgRatioHeightMax, o.imgHeightReserveLines, o.saveRetryCount, o.saveRetryInterval])
        })

        //R-INPUT-05(H3): fontFamilies為非空字串或元素皆為非空字串之非空陣列, 任一元素非字串者整個取預設
        let fontsDef = ['標楷體', 'Times New Roman']
        it('R-INPUT-05 fontFamilies: 字串, 元素皆為非空字串之陣列照用(字串視為單一元素, 順序不變)', async function() {
            for (let [v, want] of [['Arial', ['Arial']], [['Arial'], ['Arial']], [['A', 'B', 'C', 'D'], ['A', 'B', 'C', 'D']], [['新細明體', 'Georgia'], ['新細明體', 'Georgia']], [' ', [' ']], [[' '], [' ']]]) {
                let o = await okRun({ fontFamilies: v })
                assert.strict.deepEqual(want, o.fontFamilies)
            }
        })

        it('R-INPUT-05 fontFamilies: 任一元素非字串或為空字串, 空陣列, 非字串非陣列者整個取預設', async function() {
            let bad = [[123], ['A', 123], [123, 'A'], [null], [undefined], ['A', ['B']], ['A', ''], ['', 'A'], [''], [], '', 123, true, {}, { 0: 'A', length: 1 }, null, undefined, Object('A')]
            for (let v of bad) {
                let o = await okRun({ fontFamilies: v })
                assert.strict.deepEqual(fontsDef, o.fontFamilies, `fontFamilies given #${bad.indexOf(v)} should be the default`)
            }
        })

        it('R-INPUT-05 fontFamilies: 以檢測當下之副本送出(元素讀取值隨讀取次數而變之陣列, 其後之讀取不影響送出之值), 且不改動呼叫端之陣列', async function() {
            let src = ['A', 'B']
            let o = await okRun({ fontFamilies: src })
            assert.strict.deepEqual(['A', 'B'], o.fontFamilies)
            assert.strict.deepEqual(['A', 'B'], src)

            //第1次讀取第0個元素為'A'(檢測當下), 其後再讀即為123: 若檢測後仍讀原陣列, 送出之值會含123
            let n = 0
            let px = new Proxy(['A', 'B'], {
                get: (t, k, r) => {
                    if (k === '0') {
                        n++
                        return n === 1 ? 'A' : 123
                    }
                    return Reflect.get(t, k, r)
                },
            })
            let o2 = await okRun({ fontFamilies: px })
            assert.strict.deepEqual(['A', 'B'], o2.fontFamilies)
        })

    })

    describe('R-INPUT-06 opt之讀取', function() {

        class Opt {
            constructor() {
                this.imgRatioWidthMax = 0.5
                this.fontFamilies = ['A']
            }
        }

        it('R-INPUT-06 opt非一般物件(陣列, 函數, 類別實例, 字串, 數字, 繼承鍵)時各鍵視為未給, 全取預設, 不拋錯', async function() {
            let withInherit = Object.create({ imgRatioWidthMax: 0.5, fontFamilies: ['A'] })
            let withProp = []
            withProp.imgRatioWidthMax = 0.5
            let fn = () => 1
            fn.imgRatioWidthMax = 0.5
            for (let v of [withProp, fn, new Opt(), 'x', 5, true, withInherit, null, undefined]) {
                let o = await okRun(v)
                assert.strict.deepEqual([1, 1, null, null, null], [o.imgRatioWidthMax, o.imgRatioHeightMax, o.imgHeightReserveLines, o.saveRetryCount, o.saveRetryInterval])
                assert.strict.deepEqual(['標楷體', 'Times New Roman'], o.fontFamilies)
            }
        })

        it('R-INPUT-06 opt為無原型物件或其屬性為存取器: 取其自有屬性之值; 存取器拋錯視為未給(不以非字串物件reject)', async function() {
            let np = Object.assign(Object.create(null), { imgRatioWidthMax: 0.4 })
            let o = await okRun(np)
            assert.strict.deepEqual(0.4, o.imgRatioWidthMax)

            let calls = 0
            let o2 = await okRun({
                get imgRatioWidthMax() {
                    calls++
                    return 0.6
                },
            })
            assert.strict.deepEqual(0.6, o2.imgRatioWidthMax)
            assert.strict.deepEqual(1, calls) //每鍵只取一次

            let o3 = await okRun({
                get imgRatioWidthMax() {
                    throw new Error('boom')
                },
                get fontFamilies() {
                    throw new Error('boom')
                },
                imgHeightReserveLines: 2,
            })
            assert.strict.deepEqual([1, ['標楷體', 'Times New Roman'], 2], [o3.imgRatioWidthMax, o3.fontFamilies, o3.imgHeightReserveLines])
        })

        it('R-INPUT-06 opt為已撤銷之Proxy, 或fontFamilies為元素讀取即拋錯之陣列(Proxy): 視為未給而取預設, 不拋錯(不以拋出之錯誤物件reject)', async function() {
            let rv = Proxy.revocable({}, {})
            rv.revoke()
            let o = await okRun(rv.proxy)
            assert.strict.deepEqual([1, 1, null, null, null], [o.imgRatioWidthMax, o.imgRatioHeightMax, o.imgHeightReserveLines, o.saveRetryCount, o.saveRetryInterval])
            assert.strict.deepEqual(['標楷體', 'Times New Roman'], o.fontFamilies)

            //Array.isArray為true, 展開時讀第0個元素即拋錯(拋於本套件之判定函數內, 由getOptReader視為無效), 其他鍵不受影響
            let arr = new Proxy(['A', 'B'], {
                get: (t, k, r) => {
                    if (k === '0') {
                        throw new Error('boom')
                    }
                    return Reflect.get(t, k, r)
                },
            })
            let o2 = await okRun({ fontFamilies: arr, imgRatioWidthMax: 0.5 })
            assert.strict.deepEqual(['標楷體', 'Times New Roman'], o2.fontFamilies)
            assert.strict.deepEqual(0.5, o2.imgRatioWidthMax)
        })

        it('R-INPUT-06 全部8個鍵皆只取一次(計數存取器), 取得之值即送出之值', async function() {
            let vals = { fontFamilies: ['A', 'B'], imgRatioWidthMax: 0.5, imgRatioHeightMax: 0.25, imgHeightReserveLines: 3, saveRetryCount: 2, saveRetryInterval: 90, timeout: 600000, fpInTemp: fpTemp }
            let calls = {}
            let opt = {}
            for (let k of Object.keys(vals)) {
                calls[k] = 0
                Object.defineProperty(opt, k, {
                    enumerable: true,
                    get: () => {
                        calls[k]++
                        return vals[k]
                    },
                })
            }
            let o = await okRun(opt)
            for (let k of Object.keys(vals)) {
                assert.strict.deepEqual(1, calls[k], `${k} should be read once`)
            }
            assert.strict.deepEqual(['A', 'B'], o.fontFamilies)
            assert.strict.deepEqual([0.5, 0.25, 3, 2, 90, fpTemp, 600000], [o.imgRatioWidthMax, o.imgRatioHeightMax, o.imgHeightReserveLines, o.saveRetryCount, o.saveRetryInterval, o.fpInTemp, o.timeLimit])
        })

        it('R-INPUT-06 opt.debug為true時, 無效值經opt.funLog警告(內容只含程式常數: 鍵名, 要求, 預設值描述, 不含傳入之值), 有效值不警告', async function() {
            let SECRET = 'SECRET_NOT_ECHOED'
            let logs = []
            let funLog = (msg, info) => {
                logs.push({ msg: String(msg), key: info.key, reason: info.reason })
            }

            //有效值: 不警告
            await okRun({ debug: true, funLog, fontFamilies: ['A'], imgRatioWidthMax: 0.5, imgRatioHeightMax: 0.5, imgHeightReserveLines: 1, saveRetryCount: 1, saveRetryInterval: 1, timeout: 600000, fpInTemp: fpTemp })
            assert.strict.deepEqual([], logs.map((v) => v.msg), 'valid values should not be warned')

            //無效值: 每鍵一則警告, 內容為程式常數(要求與預設值之描述)
            await okRun({ debug: true, funLog, fontFamilies: [SECRET, 1], imgRatioWidthMax: SECRET, imgRatioHeightMax: 5, imgHeightReserveLines: -1, saveRetryCount: 1.5, saveRetryInterval: SECRET, timeout: SECRET, fpInTemp: 123 })
            let want = {
                fontFamilies: ['a non-empty string or a non-empty array of non-empty strings', `['標楷體', 'Times New Roman']`],
                imgRatioWidthMax: ['a number greater than 0 and at most 1', '1'],
                imgRatioHeightMax: ['a number greater than 0 and at most 1', '1'],
                imgHeightReserveLines: ['a non-negative integer', 'null'],
                saveRetryCount: ['a non-negative integer', 'null'],
                saveRetryInterval: ['a non-negative number', 'null'],
                timeout: ['a number between 0 and 2147483647', '1800000'],
                fpInTemp: ['a non-empty string', 'the built-in template'],
            }
            assert.strict.deepEqual(Object.keys(want).sort(), logs.map((v) => v.key).sort(), 'one warning per invalid key')
            for (let l of logs) {
                let [desc, def] = want[l.key]
                assert.ok(l.reason === 'invalid', `${l.key}: reason`)
                assert.ok(l.msg.includes(`invalid opt.${l.key}`), `${l.key}: key in the message`)
                assert.ok(l.msg.includes(`must be ${desc}`), `${l.key}: requirement in the message`)
                assert.ok(l.msg.includes(`using default ${def}`), `${l.key}: default in the message`)
                assert.ok(l.msg.includes(SECRET) === false, `${l.key}: the given value should not be echoed`)
            }
        })

        it('R-INPUT-06 opt.fpInTemp: 非字串或空字串取內建模板; 有給須存在, 否則以固定說明reject', async function() {
            for (let v of [123, '', true, [], {}, null, undefined]) {
                let o = await okRun({ fpInTemp: v })
                assert.strict.deepEqual(fpBuiltin, o.fpInTemp)
            }
            let o2 = await okRun({ fpInTemp: path.relative(path.resolve(), fpTemp) })
            assert.strict.deepEqual(fpTemp, o2.fpInTemp)

            fk.reset()
            let c = await call(fpHtml, fpNew(), { fpInTemp: path.join(fdW, 'no-such.docx') })
            assert.ok(c.rejected === true && c.e === 'invalid fpInTemp: must be an existing file', 'should reject the missing template')
            assert.strict.deepEqual(0, fk.runs().length)
        })

        it('R-INPUT-06 opt.timeout: 0至2147483647之數與數字字串照用而以timeLimit交給轉檔器(0為不限時), 其餘(含null)視為未給, 為預設1800000(30分鐘)', async function() {
            for (let [v, want] of [[0, 0], ['0', 0], [0.5, 0.5], [5, 5], ['600000', 600000], [1800001, 1800001], [2147483647, 2147483647]]) {
                let o = await okRun({ timeout: v })
                assert.strict.equal(o.timeLimit, want, `timeout given ${typeof v} should be used as ${want}`)
            }
            let bad = [null, undefined, -1, -5, 2147483648, Infinity, -Infinity, NaN, 'abc', '', ' ', '0x10', true, false, [], [5], {}]
            for (let v of bad) {
                let o = await okRun({ timeout: v })
                assert.strict.equal(o.timeLimit, 1800000, `timeout given #${bad.indexOf(v)} (${typeof v}) should be the default`)
            }
        })

        it('R-WORD-08 JS端之後備時限: 為交給轉檔器之時限加60000毫秒且不超過計時上限2147483647, 不限時者不設; 轉檔器到時仍未自行結束時由其結束轉檔器並reject, 暫存檔清掉', async function() {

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

            //先取得執行檔: 首次取得另有下載與鎖之長計時, 不列入下方之計數
            await okRun()

            //各時限所設之後備: 60000以上之計時只有後備一個(其餘為鎖與重試之短計時)
            for (let [v, want] of [[undefined, [1860000]], [5000, [65000]], [1, [60001]], [0.5, [60000.5]], [0, []], [2147483646, [2147483647]], [2147483647, [2147483647]], [2147423647, [2147483647]], [2147423646, [2147483646]]]) {
                let mss = await asTimer(null, async (mss) => {
                    await okRun({ timeout: v })
                    return mss
                })
                assert.strict.deepEqual(mss.filter((ms) => ms >= 60000), want, `timeout given ${v}`)
            }

            //轉檔器不理會時限而停住: 後備時限到時結束之(待其已寫出一部分才觸發, 不實際等待65秒)
            fk.reset()
            let fpOut = path.join(fdW, 'out-backup', 'x.docx')
            let fdOut = path.dirname(fpOut)
            fs.mkdirSync(fdOut, { recursive: true })
            await withEnv({ W_FAKE_MODE: 'hang' }, () => asTimer(65000, async (mss, held, org) => {
                let p = call(fpHtml, fpOut, { timeout: 5000 })
                let t0 = Date.now()
                while (!fs.readdirSync(fdOut).some((fn) => fs.statSync(path.join(fdOut, fn)).size === 4) && Date.now() - t0 < 15000) {
                    await new Promise((resolve) => org(resolve, 20))
                }
                assert.strict.deepEqual([held.length, fs.readdirSync(fdOut).length], [1, 1], 'the converter should be running with one backup timer')
                held[0]()
                let c = await p
                assert.ok(c.rejected === true && String(c.e).startsWith('timeout[65000ms]'), `should reject with the backup timeout: ${c.r} ${c.e}`)
            }))
            assert.strict.deepEqual(fs.readdirSync(fdOut), [])
        })

        it('R-POST-01 後處理警告: 轉檔成功而轉檔器stderr有警告行時仍resolve ok, opt.debug為true才輸出, 每行一則, 內容為步驟與未套用處數(或例外類別); 非固定格式之行不輸出', async function() {
            let SECRET = 'SECRET_NOT_ECHOED'
            let sErr = [
                `save retry 1/5 after 300 ms since ${SECRET}`,
                'warning: image-size: 3',
                'warning: font: com_error',
                `warning: ${SECRET}: 1`,
                `warning: alignment: ${SECRET} with text`,
                'warning: list-spacing:',
                ` warning: list-spacing: 9`,
                'x warning: list-spacing: 9',
                'warning: zero-width-space: 12',
                '',
            ].join('\r\n')
            let want = [
                { msg: '[w-html2docx WHtml2docx] image-size not fully applied: 3', fn: 'w-html2docx WHtml2docx', reason: 'warning', key: 'image-size' },
                { msg: '[w-html2docx WHtml2docx] font not fully applied: com_error', fn: 'w-html2docx WHtml2docx', reason: 'warning', key: 'font' },
                { msg: '[w-html2docx WHtml2docx] zero-width-space not fully applied: 12', fn: 'w-html2docx WHtml2docx', reason: 'warning', key: 'zero-width-space' },
            ]
            await withEnv({ W_FAKE_STDERR: sErr }, async () => {
                let logs = []
                let funLog = (msg, info) => {
                    logs.push({ msg, ...info })
                }
                await okRun({ debug: true, funLog })
                assert.strict.deepEqual(logs, want)

                //debug非true: 不輸出, funLog與console.warn皆不呼叫
                logs = []
                let warns = []
                let org = console.warn
                console.warn = (...args) => {
                    warns.push(args)
                }
                try {
                    await okRun({ funLog })
                    await okRun({ debug: 'true', funLog })
                    await okRun(undefined)
                    assert.strict.deepEqual([logs, warns], [[], []])

                    //未給funLog: 由console.warn輸出
                    await okRun({ debug: true })
                    assert.strict.deepEqual(warns, want.map((v) => [v.msg]))
                }
                finally {
                    console.warn = org
                }

                //funLog拋錯, 回傳拒絕: 不影響轉檔結果, 其後之警告仍輸出, 不留未處理之拒絕
                let rejs = []
                let onRej = (err) => {
                    rejs.push(String(err))
                }
                process.on('unhandledRejection', onRej)
                try {
                    let keys = []
                    await okRun({
                        debug: true,
                        funLog: (msg, info) => {
                            keys.push(info.key)
                            throw new Error('from funLog')
                        }
                    })
                    await okRun({
                        debug: true,
                        funLog: async (msg, info) => {
                            keys.push(info.key)
                            throw new Error('from async funLog')
                        }
                    })
                    assert.strict.deepEqual(keys, [...want, ...want].map((v) => v.key))
                    await new Promise((resolve) => setImmediate(resolve))
                }
                finally {
                    process.off('unhandledRejection', onRej)
                }
                assert.strict.deepEqual(rejs, [])
            })

            //轉檔失敗者不另輸出警告: 失敗訊息已含轉檔器之全部輸出
            let logs = []
            await withEnv({ W_FAKE_STDERR: 'warning: font: 1\r\n', W_FAKE_MODE: 'partial' }, async () => {
                let c = await call(fpHtml, fpNew(), {
                    debug: true,
                    funLog: (msg) => {
                        logs.push(msg)
                    }
                })
                assert.ok(c.rejected === true && c.e.includes('warning: font: 1') && c.e.includes('stopped halfway'), 'should reject with the whole output')
            })
            assert.strict.deepEqual(logs, [])
        })

    })

    describe('R-INPUT-07 連結之跟隨', function() {

        let msgHtml = 'invalid fpInHtml: must be an existing file'
        let msgTemp = 'invalid fpInTemp: must be an existing file'

        it('R-INPUT-07 輸出資料夾為指向既有資料夾之junction: 轉檔成功, 產出落於目標資料夾, 其下不存在之資料夾自動建立', async function() {
            let fdReal = path.join(fdW, 'real-out')
            fs.mkdirSync(fdReal, { recursive: true })
            let jn = mkJunction(fdReal, path.join(fdW, 'jn-out'))
            let c = await call(fpHtml, path.join(jn, 'a.docx'))
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.strict.deepEqual(true, isTempOf(fk.runs()[0].fpOut, path.join(jn, 'a.docx')))
            assert.strict.deepEqual(true, fs.existsSync(path.join(fdReal, 'a.docx')))
            let c2 = await call(fpHtml, path.join(jn, 'sub', 'b.docx'))
            assert.ok(c2.rejected === false && c2.r === 'ok', 'should resolve ok')
            assert.strict.deepEqual(true, fs.existsSync(path.join(fdReal, 'sub', 'b.docx')))
            dropLink(jn)
            assert.strict.deepEqual(true, fs.existsSync(path.join(fdReal, 'a.docx')))
        })

        it('R-INPUT-07 fpInHtml, opt.fpInTemp, 套件內建模板為檔案連結(模擬): 跟隨而轉檔, 轉檔器收到連結之路徑', async function() {
            await asFileLink([fpHtml], async () => {
                let o = await okRun(undefined)
                assert.strict.deepEqual(path.resolve(fpHtml), o.fpInSrc)
            })
            await asFileLink([fpTemp], async () => {
                let o = await okRun({ fpInTemp: fpTemp })
                assert.strict.deepEqual(fpTemp, o.fpInTemp)
            })
            await asFileLink([fpBuiltin], async () => {
                let o = await okRun(undefined)
                assert.strict.deepEqual(fpBuiltin, o.fpInTemp)
            })
        })

        it('R-INPUT-07 實際之檔案符號連結為fpInHtml與opt.fpInTemp: 轉檔成功(無建立權限時略過)', async function() {
            let fpLinkHtml = path.join(fdW, 'sym.html')
            let fpLinkTemp = path.join(fdW, 'sym.docx')
            try {
                fs.symlinkSync(fpHtml, fpLinkHtml, 'file')
                fs.symlinkSync(fpTemp, fpLinkTemp, 'file')
            }
            catch (err) {
                if (err.code !== 'EPERM') {
                    throw err
                }
                console.log('      (skip) no privilege to create a file symlink')
                this.skip()
            }
            let c = await call(fpLinkHtml, fpNew(), { fpInTemp: fpLinkTemp })
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.strict.deepEqual([fpLinkHtml, fpLinkTemp], [fk.runs()[0].fpInSrc, fk.runs()[0].fpInTemp])
            fs.rmSync(fpLinkHtml)
            fs.rmSync(fpLinkTemp)
        })

        it('R-INPUT-07 建立輸出資料夾之際該處已由他方建成指向資料夾之junction(模擬): 視為已建立而轉檔', async function() {
            let fdReal = path.join(fdW, 'race-real')
            fs.mkdirSync(fdReal, { recursive: true })
            let jn = path.join(fdW, 'race-jn')
            let org = fs.mkdirSync
            fs.mkdirSync = function(p, ...args) {
                if (typeof p === 'string' && path.resolve(p) === jn && !fs.existsSync(jn)) { //只於首次建立之際由他方建成, 其後(就位前確認上層資料夾)為真的mkdirSync
                    mkJunction(fdReal, jn)
                    return undefined
                }
                return org.call(this, p, ...args)
            }
            let c = null
            try {
                c = await call(fpHtml, path.join(jn, 'x.docx'))
            }
            finally {
                fs.mkdirSync = org
            }
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.strict.deepEqual(true, fs.existsSync(path.join(fdReal, 'x.docx')))
            dropLink(jn)
        })

        it('R-INPUT-07 套件內建模板之第二候選(工作目錄下node_modules/w-html2docx/src/tmp.docx): 第一候選不存在時採用, 為檔案連結(模擬)者亦跟隨; 兩者皆無者拒', async function() {
            //兩候選取自工作目錄, 而工作目錄於模組載入時固定, 故另置一份模擬安裝夾, 於另一工作目錄載入
            let fdPkg3 = path.join(fdW, 'pkg3')
            fs.cpSync(path.join(fdW, 'pkg'), fdPkg3, { recursive: true })
            let fdCwd = path.join(fdW, 'cwd2')
            let fpNM = path.join(fdCwd, 'node_modules', 'w-html2docx', 'src', 'tmp.docx')
            fs.mkdirSync(path.dirname(fpNM), { recursive: true })
            fs.copyFileSync(fpBuiltin, fpNM)
            let cwd = process.cwd()
            let m = null
            process.chdir(fdCwd)
            try {
                m = await import(pathToFileURL(path.join(fdPkg3, 'src', 'WHtml2docx.mjs')).href)
            }
            finally {
                process.chdir(cwd)
            }
            let run = async () => {
                fk.reset()
                assert.strict.deepEqual('ok', await m.default(fpHtml, fpNew()))
                return fk.runs()[0].fpInTemp
            }
            assert.strict.deepEqual(fpNM, await run())
            await asFileLink([fpNM], async () => {
                assert.strict.deepEqual(fpNM, await run())
            })
            fs.rmSync(fpNM)
            fk.reset()
            let e = null
            await m.default(fpHtml, fpNew()).catch((err) => {
                e = err
            })
            assert.strict.deepEqual('can not find folder for tmp.docx', e)
            assert.strict.deepEqual(0, fk.runs().length)
        })

        it('R-INPUT-07 懸空連結, 指向資料夾或檔案之junction, 懸空之檔案連結(模擬)為輸入者仍拒, 不啟動轉檔器', async function() {
            let fdGone = path.join(fdW, 'gone-in')
            fs.mkdirSync(fdGone, { recursive: true })
            let jDang = mkJunction(fdGone, path.join(fdW, 'j07-dang'))
            fs.rmdirSync(fdGone)
            let fdReal = path.join(fdW, 'real-in')
            fs.mkdirSync(fdReal, { recursive: true })
            let jDir = mkJunction(fdReal, path.join(fdW, 'j07-dir'))
            let jFile = mkJunction(fpHtml, path.join(fdW, 'j07-file'))
            let fpNo = path.join(fdW, 'no-such-link.html')

            async function rejectIn(v) {
                let c = await call(v, fpNew())
                assert.ok(c.rejected === true && c.e === msgHtml, 'should reject the input html')
                let c2 = await call(fpHtml, fpNew(), { fpInTemp: v })
                assert.ok(c2.rejected === true && c2.e === msgTemp, 'should reject the template')
            }

            for (let v of [jDang, jDir, jFile]) {
                await rejectIn(v)
            }
            await asFileLink([fpNo], () => rejectIn(fpNo))
            assert.ok(fk.runs().length === 0, 'the converter should not be started')
            for (let v of [jDang, jDir, jFile]) {
                dropLink(v)
            }
            assert.strict.deepEqual(true, fs.existsSync(fdReal) && fs.existsSync(fpHtml))
        })

    })

    describe('R-OUT 輸出檔之寫出與就位', function() {

        let msgNone = 'fpOutDocx was not generated'
        let msgWrite = 'can not write fpOutDocx'
        let kOut = 0

        //newFd, 各案專用之輸出資料夾(列出其內容即知有無殘留之暫存檔)
        function newFd() {
            let fd = path.join(fdW, `rout${++kOut}`)
            fs.mkdirSync(fd, { recursive: true })
            return fd
        }

        it('R-OUT-01 轉檔器收到者為輸出資料夾內之專屬暫存檔名(副檔名恆為.docx, 每次不同), 成功後輸出位置為本次產出, 資料夾內沒有其他檔案', async function() {
            let fd = newFd()
            let names = ['a.docx', 'b.doc', 'noext', '含 空白.docx']
            for (let fn of names) {
                let c = await call(fpHtml, path.join(fd, fn))
                assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
                assert.strict.equal(fs.readFileSync(path.join(fd, fn), 'utf8'), 'FAKE DOCX')
            }
            let outs = fk.runs().map((v) => v.fpOut)
            assert.strict.equal(outs.length, names.length)
            assert.ok(outs.every((v, i) => isTempOf(v, path.join(fd, names[i]))), 'the converter should get a temp name in the same folder')
            assert.strict.equal(new Set(outs).size, names.length)
            assert.strict.deepEqual(fs.readdirSync(fd).sort(), [...names].sort())
        })

        it('R-OUT-01 輸出檔已存在: 轉檔成功時以本次產出取代(1位元組即為非空)', async function() {
            let fd = newFd()
            let fpOut = path.join(fd, 'x.docx')
            fs.writeFileSync(fpOut, 'OLD')
            let c = await call(fpHtml, fpOut)
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'FAKE DOCX')
            let c1 = await withEnv({ W_FAKE_MODE: 'one' }, () => call(fpHtml, fpOut))
            assert.ok(c1.rejected === false && c1.r === 'ok', 'a 1-byte output counts as non-empty')
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'x')
            assert.strict.deepEqual(fs.readdirSync(fd), ['x.docx'])
        })

        for (let [mode, name, chk] of [
            ['none', '離開碼0而未寫檔', (e) => e === 'fpOutDocx was not generated'],
            ['empty', '離開碼0而寫出空檔', (e) => e === 'fpOutDocx was not generated'],
            ['partial', '寫出一部分後以離開碼1結束', (e) => e.startsWith('code[1]') && e.includes('stopped halfway')],
        ]) {
            it(`R-OUT-01 轉檔器${name}: reject, 已存在之輸出檔內容不變, 原無輸出檔者仍無, 不留暫存檔`, async function() {
                let fd = newFd()
                let fpOld = path.join(fd, 'old.docx')
                fs.writeFileSync(fpOld, 'OLD')
                await withEnv({ W_FAKE_MODE: mode }, async () => {
                    for (let fn of ['old.docx', 'new.docx']) {
                        let c = await call(fpHtml, path.join(fd, fn))
                        assert.ok(c.rejected === true && typeof c.e === 'string' && chk(c.e), `should reject with the expected text: ${c.r} ${c.e}`)
                    }
                })
                assert.strict.equal(fk.runs().length, 2)
                assert.strict.equal(fs.readFileSync(fpOld, 'utf8'), 'OLD')
                assert.strict.deepEqual(fs.readdirSync(fd), ['old.docx'])
            })
        }

        it('R-OUT-01 轉檔器之失敗訊息以utf-8或系統字碼頁(舊版轉檔器)印出者, reject之訊息皆為原文', async function() {

            //bsSys, 「找不到」之big5位元組, 不是合法之utf-8; 期望值以本機主控台字碼頁解碼, 字碼頁不在對照內之機器只驗utf-8
            let label = { 950: 'big5', 936: 'gbk', 932: 'shift_jis', 949: 'euc-kr' }[execSync('chcp', { shell: 'cmd.exe', windowsHide: true, encoding: 'latin1' }).replace(/\D/g, '')]
            let bsSys = Buffer.from('a7e4a4a3a8ec', 'hex')
            let cases = [[Buffer.from('找不到', 'utf8'), '找不到']]
            if (label) {
                cases.push([bsSys, new TextDecoder(label).decode(bsSys)])
            }
            for (let [bs, want] of cases) {
                let bsOut = Buffer.concat([Buffer.from('error: '), bs, Buffer.from('\r\n')])
                let c = await withEnv({ W_FAKE_STDOUT64: bsOut.toString('base64') }, () => call(fpHtml, fpNew()))
                assert.ok(c.rejected === true && c.e === `code[1]:\nerror: ${want}`, `should reject with the readable text: ${c.r} ${c.e}`)
            }
        })

        it('R-OUT-01 轉檔器到時自行結束: reject而訊息可辨認為逾時, 已存在之輸出檔內容不變, 已寫出一部分之暫存檔清掉', async function() {
            let fd = newFd()
            let fpOld = path.join(fd, 'old.docx')
            fs.writeFileSync(fpOld, 'OLD')

            //seen, 逾時前確曾出現之暫存檔內容(前提: 替身已寫出一部分)
            let seen = new Set()
            let t = setInterval(() => {
                for (let fn of fs.readdirSync(fd).filter((v) => v !== 'old.docx')) {
                    try {
                        seen.add(fs.readFileSync(path.join(fd, fn), 'utf8'))
                    }
                    catch (err) {}
                }
            }, 50)
            let c = null
            try {
                c = await withEnv({ W_FAKE_MODE: 'slow' }, () => call(fpHtml, fpOld, { timeout: 6000 }))
            }
            finally {
                clearInterval(t)
            }
            assert.ok(c.rejected === true && c.e.startsWith('code[1]:') && c.e.includes('error: TimeoutError: conversion exceeded 6000 ms'), `should reject with the timeout text: ${c.r} ${c.e}`)
            assert.ok(seen.has('PART'), 'the converter should have written a part before the timeout')
            assert.strict.equal(fs.readFileSync(fpOld, 'utf8'), 'OLD')
            assert.strict.deepEqual(fs.readdirSync(fd), ['old.docx'])
        })

        it('R-OUT-01 失敗而暫存檔刪不掉(一直被占用): reject之訊息不變, 暫存檔留下; opt.debug為true時輸出一則警告, 只含固定文字與檔名, 出口拋錯或拒絕不影響; 未開debug, 刪得掉或成功者不輸出', async function() {

            //run, 令暫存檔之刪除前nBusy次皆得EBUSY(其他檔照常), 以收集器為funLog(或攔console.warn)跑一次, 回傳結果, 警告與所留之檔
            let run = async (nBusy, mode, opt) => {
                let fd = newFd()
                let logs = []
                let warns = []
                let n = 0
                let orgUnlink = fs.unlinkSync
                let orgWarn = console.warn
                fs.unlinkSync = function(p, ...args) {
                    if (/^wh2d-/.test(path.basename(String(p))) && ++n <= nBusy) {
                        throw Object.assign(new Error('EBUSY'), { code: 'EBUSY' })
                    }
                    return orgUnlink.call(this, p, ...args)
                }
                console.warn = (...args) => {
                    warns.push(args)
                }
                let funLog = (...args) => {
                    logs.push(args)
                }
                let c = null
                try {
                    c = await withEnv({ W_FAKE_MODE: mode, W_FAKE_DOCX: fpBuiltin }, () => call(fpHtml, path.join(fd, 'x.docx'), typeof opt === 'function' ? opt(funLog) : opt))
                }
                finally {
                    fs.unlinkSync = orgUnlink
                    console.warn = orgWarn
                }
                return { c, logs, warns, n, left: fs.readdirSync(fd) }
            }
            let msgOf = (fn) => `[w-html2docx WHtml2docx] can not delete temporary file: ${fn}`

            //刪不掉: 訊息同刪得掉者, 警告恰一則
            let a = await run(Infinity, 'empty', (funLog) => ({ debug: true, funLog }))
            assert.ok(a.c.rejected === true && a.c.e === msgNone, `should reject with the unchanged text: ${a.c.e}`)
            assert.strict.equal(a.left.length, 1)
            assert.strict.match(a.left[0], /^wh2d-[0-9A-Za-z]{10}\.docx$/)
            assert.strict.deepEqual(a.logs, [[msgOf(a.left[0]), { fn: 'w-html2docx WHtml2docx', reason: 'warning', key: 'temporary-file' }]])
            assert.strict.deepEqual(a.warns, [])
            let b = await run(Infinity, 'partial', { debug: true })
            assert.ok(b.c.rejected === true && b.c.e.startsWith('code[1]:') && b.c.e.includes('stopped halfway') && !b.c.e.includes('wh2d-'), `should reject with the unchanged text: ${b.c.e}`)
            assert.strict.deepEqual(b.warns, [[msgOf(b.left[0])]])

            //出口拋錯, 回傳拒絕: 結果不變
            for (let funLog of [() => {
                throw new Error('from funLog')
            }, () => Promise.reject(new Error('from funLog'))]) {
                let d = await run(Infinity, 'empty', { debug: true, funLog })
                assert.ok(d.c.rejected === true && d.c.e === msgNone, `should reject with the unchanged text: ${d.c.e}`)
                assert.strict.equal(d.left.length, 1)
            }

            //不輸出: 未開debug, 重試後刪掉, 沒有暫存檔可刪, 轉檔成功
            for (let [nBusy, mode, debug, left] of [[Infinity, 'empty', false, 1], [Infinity, 'empty', undefined, 1], [2, 'empty', true, 0], [Infinity, 'none', true, 0], [Infinity, undefined, true, 1]]) {
                let d = await run(nBusy, mode, (funLog) => ({ debug, funLog }))
                assert.strict.deepEqual([d.logs, d.warns, d.left.length], [[], [], left], `${nBusy} ${mode} ${debug}`)
                assert.strict.equal(d.c.rejected, mode !== undefined)
                assert.ok(nBusy !== 2 || d.n === 3, 'the file should be deleted after two retries')
            }
        })

        it('R-OUT-02 輸出檔無法取代(正被開著, 唯讀): 以固定字串reject而不含路徑, 輸出檔內容不變, 不留暫存檔; 解除後同一呼叫成功', async function() {
            let fd = newFd()
            let fpOut = path.join(fd, 'busy.docx')
            fs.writeFileSync(fpOut, 'OLD')

            let h = fs.openSync(fpOut, 'r')
            let c = null
            try {
                c = await call(fpHtml, fpOut)
            }
            finally {
                fs.closeSync(h)
            }
            assert.ok(c.rejected === true && c.e === msgWrite, 'should reject with the fixed text while the output is open')
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'OLD')

            fs.chmodSync(fpOut, 0o444)
            try {
                c = await call(fpHtml, fpOut)
            }
            finally {
                fs.chmodSync(fpOut, 0o666)
            }
            assert.ok(c.rejected === true && c.e === msgWrite, 'should reject with the fixed text while the output is read-only')
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'OLD')
            assert.strict.deepEqual(fs.readdirSync(fd), ['busy.docx'])

            let c2 = await call(fpHtml, fpOut)
            assert.ok(c2.rejected === false && c2.r === 'ok', 'should resolve ok after the output is released')
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'FAKE DOCX')
        })

        it('R-OUT-02 就位時輸出檔暫時被占用: 重試後成功', async function() {
            let fd = newFd()
            let fpOut = path.join(fd, 'x.docx')
            fs.writeFileSync(fpOut, 'OLD')
            let n = 0
            let org = fs.renameSync
            fs.renameSync = function(a, b, ...args) {
                if (path.resolve(String(b)) === fpOut) {
                    n += 1
                    if (n <= 2) {
                        throw Object.assign(new Error('EBUSY'), { code: 'EBUSY' })
                    }
                }
                return org.call(this, a, b, ...args)
            }
            let c = null
            try {
                c = await call(fpHtml, fpOut)
            }
            finally {
                fs.renameSync = org
            }
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.strict.equal(n, 3)
            assert.strict.equal(fs.readFileSync(fpOut, 'utf8'), 'FAKE DOCX')
            assert.strict.deepEqual(fs.readdirSync(fd), ['x.docx'])
        })

        it('R-OUT-03 輸出位置為檔案連結(模擬): 暫存檔與產出皆落於連結目標之資料夾, 連結處不變; 取不到目標者以固定字串reject且兩處皆不變', async function() {
            let fdLink = newFd()
            let fdReal = newFd()
            let fpLink = path.join(fdLink, 'linked.docx')
            let fpReal = path.join(fdReal, 'real.docx')
            fs.writeFileSync(fpLink, 'LINK')
            fs.writeFileSync(fpReal, 'OLD')

            let c = await asFileLink([fpLink], () => asRealPath({ [fpLink]: fpReal }, () => call(fpHtml, fpLink)))
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.ok(isTempOf(fk.runs()[0].fpOut, fpReal), 'the temp file should be beside the link target')
            assert.strict.equal(fs.readFileSync(fpReal, 'utf8'), 'FAKE DOCX')

            fs.writeFileSync(fpReal, 'OLD')
            let c2 = await asFileLink([fpLink], () => asRealPath({ [fpLink]: null }, () => call(fpHtml, fpLink)))
            assert.ok(c2.rejected === true && c2.e === msgWrite, 'should reject with the fixed text')
            assert.strict.equal(fs.readFileSync(fpReal, 'utf8'), 'OLD')

            assert.strict.equal(fs.readFileSync(fpLink, 'utf8'), 'LINK')
            assert.strict.deepEqual([fs.readdirSync(fdLink), fs.readdirSync(fdReal)], [['linked.docx'], ['real.docx']])
        })

        it('R-OUT-03 輸出位置為實際之檔案符號連結: 產出寫入其目標, 連結保留(無建立權限時略過)', async function() {
            let fdLink = newFd()
            let fpReal = path.join(newFd(), 'real.docx')
            let fpLink = path.join(fdLink, 'linked.docx')
            fs.writeFileSync(fpReal, 'OLD')
            try {
                fs.symlinkSync(fpReal, fpLink, 'file')
            }
            catch (err) {
                if (err.code !== 'EPERM') {
                    throw err
                }
                console.log('      (skip) no privilege to create a file symlink')
                this.skip()
            }
            let c = await call(fpHtml, fpLink)
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.strict.equal(fs.lstatSync(fpLink).isSymbolicLink(), true)
            assert.strict.equal(fs.readFileSync(fpReal, 'utf8'), 'FAKE DOCX')
        })

        it('R-OUT-03 輸出資料夾為junction而輸出檔已存在: 轉檔器收到之暫存檔沿用所給之資料夾寫法(不換算為實際路徑), 已存在之輸出檔被取代', async function() {
            let fdReal = newFd()
            let jn = path.join(newFd(), 'jn')
            mkJunction(fdReal, jn)
            fs.writeFileSync(path.join(fdReal, 'x.docx'), 'OLD')
            let fpOut = path.join(jn, 'x.docx')
            let c = await call(fpHtml, fpOut)
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.ok(isTempOf(fk.runs()[0].fpOut, fpOut), 'the temp file should be in the folder as given')
            assert.strict.equal(fs.readFileSync(path.join(fdReal, 'x.docx'), 'utf8'), 'FAKE DOCX')
            assert.strict.deepEqual(fs.readdirSync(fdReal), ['x.docx'])
            dropLink(jn)
        })

        it('R-OUT-03 輸出檔有另一硬連結: 只取代輸出位置, 另一硬連結維持舊內容', async function() {
            let fd = newFd()
            let fpOut = path.join(fd, 'a.docx')
            let fpOther = path.join(fd, 'b.docx')
            fs.writeFileSync(fpOut, 'OLD')
            fs.linkSync(fpOut, fpOther)
            let c = await call(fpHtml, fpOut)
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            assert.strict.deepEqual([fs.readFileSync(fpOut, 'utf8'), fs.readFileSync(fpOther, 'utf8')], ['FAKE DOCX', 'OLD'])
        })

        it('R-OUT-04 同一輸出路徑之並行呼叫: 各寫各的暫存檔而皆成功, 輸出檔為最後完成之呼叫之完整產出, 不留暫存檔', async function() {
            let fd = newFd()
            let fpOut = path.join(fd, 'same.docx')
            let done = []
            let cs = await withEnv({ W_FAKE_ECHO: '1' }, () => Promise.all([1, 2, 3, 4].map(async (i) => {
                let fpIn = path.join(fdW, `same${i}.html`)
                let text = `<p>${String(i).repeat(1000 * i)}</p>`
                fs.writeFileSync(fpIn, text)
                let c = await call(fpIn, fpOut)
                done.push(text)
                return c
            })))
            assert.ok(cs.every((c) => c.rejected === false && c.r === 'ok'), 'every call should resolve ok')
            let outs = fk.runs().map((v) => v.fpOut)
            assert.strict.equal(new Set(outs).size, 4)
            assert.ok(outs.every((v) => isTempOf(v, fpOut)), 'every call should get its own temp name')
            assert.ok(fs.readFileSync(fpOut, 'utf8') === done[3], 'the output should be the complete product of the last finished call')
            assert.strict.deepEqual(fs.readdirSync(fd), ['same.docx'])
        })

        it('R-OUT-05 輸出資料夾於取得轉檔器之後才建立: 取不到轉檔器者不留下新資料夾; 轉檔失敗者資料夾保留', async function() {
            let fdNew = path.join(fdW, 'rout-new')
            let c = await withEnv({ W_BIN_MIRROR: undefined, W_BIN_CACHE: path.join(fdW, 'cache-none') }, () => call(fpHtml, path.join(fdNew, 'sub', 'x.docx')))
            assert.ok(c.rejected === true && c.e.startsWith('[E_OFFLINE_MISSING]'), 'should reject since the converter is missing')
            assert.strict.equal(fs.existsSync(fdNew), false)

            let c2 = await withEnv({ W_FAKE_MODE: 'none' }, () => call(fpHtml, path.join(fdNew, 'sub', 'x.docx')))
            assert.ok(c2.rejected === true && c2.e === msgNone, 'should reject since nothing is written')
            assert.strict.deepEqual(fs.readdirSync(path.join(fdNew, 'sub')), [])
        })

    })

    describe('R-INPUT-07 失敗訊息不回顯路徑', function() {

        it('R-INPUT-07 輸入html不存在, 模板不存在, 無法建立輸出資料夾, 輸出未產生: 固定字串reject, 不含任何傳入之路徑', async function() {
            let token = 'TOKEN_NOT_ECHOED'
            let fdOutside = path.resolve(`./test/_tmp/api-inputChecks-outside-${token}`)
            try {
                let c1 = await call(path.join(fdW, `${token}.html`), fpNew())
                assert.strict.deepEqual('invalid fpInHtml: must be an existing file', c1.e)
                let c2 = await call(fpHtml, fpNew(), { fpInTemp: path.join(fdW, `${token}.docx`) })
                assert.strict.deepEqual('invalid fpInTemp: must be an existing file', c2.e)
                //建立輸出資料夾失敗(模擬: 建立該資料夾者一律拋錯)
                let org = fs.mkdirSync
                let c3 = null
                fs.mkdirSync = function(p, ...args) {
                    if (String(p).includes(token)) {
                        throw Object.assign(new Error('EACCES'), { code: 'EACCES' })
                    }
                    return org.call(this, p, ...args)
                }
                try {
                    c3 = await call(fpHtml, path.join(fdW, 'out5', token, 'x.docx'))
                }
                finally {
                    fs.mkdirSync = org
                }
                assert.strict.deepEqual('can not create folder for fpOutDocx', c3.e)
                //上層資料夾名含<者於入口即拒
                let c5 = await call(fpHtml, path.join(fdW, 'out5', `${token}<`, 'x.docx'))
                assert.strict.deepEqual('invalid fpOutDocx: must not contain a parent folder name with control characters or <>:"|?*', c5.e)
                assert.strict.deepEqual(0, fk.runs().length)
                //夾具外之輸出: 替身印error而離開碼0且不寫檔
                let c4 = await call(fpHtml, path.join(fdOutside, 'x.docx'))
                assert.strict.deepEqual('fpOutDocx was not generated', c4.e)
                assert.strict.deepEqual(1, fk.runs().length)
                for (let c of [c1, c2, c3, c4, c5]) {
                    assert.ok(c.rejected === true && c.e.includes(token) === false, 'message should not echo the path')
                }
            }
            finally {
                fs.rmSync(fdOutside, { recursive: true, force: true })
            }
        })

    })

    describe('R-INPUT-07 轉檔器取不到之拒絕字串', function() {

        async function rejectText(env, fn = WHtml2docx) {
            let keys = Object.keys(env)
            let bk = {}
            for (let k of keys) {
                bk[k] = process.env[k]
                if (env[k] === undefined) {
                    delete process.env[k]
                }
                else {
                    process.env[k] = env[k]
                }
            }
            try {
                let c = { rejected: false, e: null }
                await fn(fpHtml, fpNew()).catch((err) => {
                    c = { rejected: true, e: err }
                })
                let e = null
                await fn.ensureBins().catch((err) => {
                    e = err
                })
                return { c, e }
            }
            finally {
                for (let k of keys) {
                    if (bk[k] === undefined) {
                        delete process.env[k]
                    }
                    else {
                        process.env[k] = bk[k]
                    }
                }
            }
        }

        it('R-INPUT-07 離線缺檔與清單無效: 以wsemi錯誤之rejectText為拒絕字串(錯誤碼, 不含路徑; 離線缺檔者含檔名), 不啟動轉檔器', async function() {
            let a = await rejectText({ W_BIN_MIRROR: undefined, W_BIN_CACHE: path.join(fdW, 'cache-empty') })
            assert.ok(a.c.rejected === true && a.c.e === a.e.rejectText, 'should reject with err.rejectText')
            assert.ok(/^\[E_OFFLINE_MISSING\] htmlToDocx\.exe: /.test(a.c.e), 'code and file name')
            assert.ok(a.c.e.includes(fdW) === false, 'no path')

            //清單無效: 另一份模擬安裝夾(ESM快取使同一路徑不能換內容)之bin/manifest.json改壞
            let fdPkg4 = path.join(fdW, 'pkg4')
            fs.cpSync(path.join(fdW, 'pkg'), fdPkg4, { recursive: true })
            fs.writeFileSync(path.join(fdPkg4, 'bin', 'manifest.json'), '{"schema":1}')
            let m = await import(pathToFileURL(path.join(fdPkg4, 'src', 'WHtml2docx.mjs')).href)
            let b = await rejectText({}, m.default)
            assert.ok(b.c.rejected === true && b.c.e === b.e.rejectText, 'should reject with err.rejectText')
            assert.ok(/^\[E_MANIFEST\] /.test(b.c.e) && b.c.e.includes(fdW) === false, 'code, no path')
            assert.strict.deepEqual(0, fk.runs().length)
        })

        it('R-INPUT-07 ensureBins之拒絕值沒有可用之rejectText(非物件等): 以固定字串reject, 有者原樣', async function() {
            //另一份模擬安裝夾之ensureBins.mjs為替身(ESM快取使同一路徑不能換替身)
            let fdSrc = path.join(fdW, 'pkg2', 'src')
            fs.cpSync(path.join(fdW, 'pkg', 'src'), fdSrc, { recursive: true })
            fs.writeFileSync(path.join(fdSrc, 'ensureBins.mjs'), 'function ensureBins() {\n    return Promise.reject(globalThis.wHtml2docxRejectValue)\n}\nexport default ensureBins\n')
            let m = await import(pathToFileURL(path.join(fdSrc, 'WHtml2docx.mjs')).href)
            let fix = 'can not get htmlToDocx.exe'
            try {
                for (let [v, want] of [['boom', fix], [undefined, fix], [null, fix], [new Error('m'), fix], [{ code: 'E_X', message: 'm' }, fix], [{ rejectText: '' }, fix], [{ rejectText: 5 }, fix], [{ rejectText: '[E_Y] z' }, '[E_Y] z']]) {
                    globalThis.wHtml2docxRejectValue = v
                    let e = null
                    await m.default(fpHtml, fpNew()).catch((err) => {
                        e = err
                    })
                    assert.strict.deepEqual(want, e)
                }
            }
            finally {
                delete globalThis.wHtml2docxRejectValue
            }
        })

    })

    describe('R-INPUT-05 fontFamilies之陣列判定(isarr)', function() {

        it('R-INPUT-05 自帶Symbol.toStringTag之陣列不視為陣列, 取預設', async function() {
            let arr = ['A']
            Object.defineProperty(arr, Symbol.toStringTag, { value: 'X' })
            let o = await okRun({ fontFamilies: arr })
            assert.strict.deepEqual(['標楷體', 'Times New Roman'], o.fontFamilies)
        })

    })

})
