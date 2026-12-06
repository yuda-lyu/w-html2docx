import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import assert from 'assert'
import { pathToFileURL } from 'url'
import { execSync } from 'child_process'
import { buildFakePkg } from './tools/fakeHtml2docx.mjs'


//WHtml2docx之入口檢測(規則R-INPUT-01~06, 見sgud/rule/rulebook.md): 全部以替身轉檔器(test/tools/fakeHtml2docx.mjs)驗證, 不需Word
//  替身經真實流程(ensureBins校驗取得, 實際起行程), 記錄收到之JSON; 「不啟動轉檔器」以runs.log無紀錄斷言, 「不毀輸入」以位元組雜湊斷言
//  替身預設不覆寫既有檔, 且只寫於夾具資料夾之內, 故入口檢測被拿掉之變異亦不致毀損repo內檔案(套件內建模板src/tmp.docx仍以雜湊斷言);
//  R-INPUT-02之案另設W_FAKE_OVERWRITE=1使替身覆寫夾具內之既存檔, 入口檢測失效時輸入檔確實被毀, 雜湊斷言才有鑑別力
//  訊息斷言用assert.ok加固定說明(不內插傳入之值): 實際值可能為已撤銷之Proxy等, 組失敗訊息時會拋錯而使輸出截斷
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

    //okRun, 以合法輸出路徑呼叫並回傳轉檔器收到之JSON(須成功且只啟動一次)
    async function okRun(opt) {
        fk.reset()
        let c = await call(fpHtml, fpNew(), opt)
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

        //拆除本測試建立之目錄連結(只移除連結, 回驗目標仍在), 再刪除資料夾
        let fpLink = path.join(fdW, 'alias')
        if (fs.existsSync(fpLink)) {
            fs.rmdirSync(fpLink)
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
            assert.ok(c.rejected === true && c.e === 'invalid fpOutDocx: must not be an existing folder', 'should reject with the fixed text')
            assert.ok(fk.runs().length === 0, 'the converter should not be started')

            //跟隨連結: 經目錄連結到達之資料夾亦同(下一案之連結由本案建立並於after拆除)
            let fpLink = path.join(fdW, 'alias')
            fs.symlinkSync(fdW, fpLink, 'junction')
            let c2 = await call(fpHtml, fpLink)
            assert.ok(c2.rejected === true && c2.e === 'invalid fpOutDocx: must not be an existing folder', 'a folder reached by a junction should be rejected too')
            fs.rmdirSync(fpLink)
            assert.ok(fs.existsSync(fdW) === true && fs.existsSync(fpHtml) === true, 'the junction target should be intact')
        })

        it('R-INPUT-01 合法輸出路徑(相對, 絕對, 巢狀不存在之資料夾, 含中文與空白之檔名): 轉檔成功並自動建立上層資料夾, 轉檔器收到絕對路徑', async function() {
            let fpRel = path.relative(path.resolve(), path.join(fdW, 'out2', 'sub dir', '輸出 檔.docx'))
            let c = await call(fpHtml, fpRel)
            assert.ok(c.rejected === false && c.r === 'ok', 'should resolve ok')
            let runs = fk.runs()
            assert.ok(runs.length === 1, 'the converter should be started once')
            assert.strict.deepEqual(path.join(fdW, 'out2', 'sub dir', '輸出 檔.docx'), runs[0].fpOut)
            assert.strict.deepEqual(true, fs.existsSync(runs[0].fpOut))
        })

        it('R-INPUT-01 以\\\\?\\起首之磁碟寫法(長路徑寫法)為合法之檔案路徑: 入口不拒收, 轉檔器被啟動(替身之.NET Framework不收此寫法而自行失敗, 與入口檢測無關)', async function() {
            let fpLong = `\\\\?\\${path.join(fdW, 'out3', 'long.docx')}`
            let c = await call(fpHtml, fpLong)
            assert.ok(c.rejected === false || (typeof c.e === 'string' && c.e.startsWith('invalid fpOutDocx') === false), 'should not be rejected by the entry check')
            assert.strict.deepEqual(1, fk.runs().length)
            assert.strict.deepEqual(fpLong, fk.runs()[0].fpOut)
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

    describe('R-INPUT-02 getFileId(檔案身分)', function() {

        it('不存在, 取不到者回空字串; 一般檔案回dev:ino; 硬連結同值, 複本不同值', async function() {
            let { getFileId } = await import(pathToFileURL(path.join(fdW, 'pkg', 'src', 'chkInput.mjs')).href)
            assert.strict.deepEqual('', getFileId(path.join(fdW, 'no-such-file.bin')))
            let id = getFileId(fpHtml)
            assert.ok(/^\d+:\d+$/.test(id), 'should be dev:ino')
            let fpLk = path.join(fdW, 'id-hard.html')
            let fpCp = path.join(fdW, 'id-copy.html')
            fs.rmSync(fpLk, { force: true })
            fs.linkSync(fpHtml, fpLk)
            fs.copyFileSync(fpHtml, fpCp)
            assert.strict.deepEqual(id, getFileId(fpLk))
            assert.ok(getFileId(fpCp) !== id, 'a copy should have another identity')
            fs.rmSync(fpLk, { force: true })
            fs.rmSync(fpCp, { force: true })
        })

        it('檔案系統不提供ino(0)或取值拋錯者回空字串, 不判; 以bigint取值(ino超出安全整數不失真)', async function() {
            let { getFileId } = await import(pathToFileURL(path.join(fdW, 'pkg', 'src', 'chkInput.mjs')).href)
            let seen = []
            let fsx = {
                statSync: (fp, o) => {
                    seen.push(o)
                    if (fp === 'zero') {
                        return { dev: 1n, ino: 0n }
                    }
                    if (fp === 'big') {
                        return { dev: 7n, ino: 1152921504606846977n } //2^60+1, 超出安全整數
                    }
                    throw new Error('x')
                },
            }
            assert.strict.deepEqual('', getFileId('zero', fsx))
            assert.strict.deepEqual('7:1152921504606846977', getFileId('big', fsx))
            assert.strict.deepEqual('', getFileId('throws', fsx))
            assert.strict.deepEqual([{ bigint: true }, { bigint: true }, { bigint: true }], seen)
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
            assert.strict.deepEqual({
                fpInSrc: fpHtml,
                fpInTemp: fpBuiltin,
                fpOut: path.join(fdW, 'out', `o${seq}.docx`),
                fontFamilies: ['標楷體', 'Times New Roman'],
                imgRatioWidthMax: 1,
                imgRatioHeightMax: 1,
                imgHeightReserveLines: null,
                saveRetryCount: null,
                saveRetryInterval: null,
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
            assert.strict.deepEqual([0.5, 0.25, 3, 2, 90, fpTemp], [o.imgRatioWidthMax, o.imgRatioHeightMax, o.imgHeightReserveLines, o.saveRetryCount, o.saveRetryInterval, o.fpInTemp])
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
                timeout: ['a positive number', 'null'],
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

        it('R-INPUT-06 opt.fpInTemp: 非字串或空字串取內建模板; 有給須存在, 否則reject(沿用既有訊息格式)', async function() {
            for (let v of [123, '', true, [], {}, null, undefined]) {
                let o = await okRun({ fpInTemp: v })
                assert.strict.deepEqual(fpBuiltin, o.fpInTemp)
            }
            let o2 = await okRun({ fpInTemp: path.relative(path.resolve(), fpTemp) })
            assert.strict.deepEqual(fpTemp, o2.fpInTemp)

            fk.reset()
            let c = await call(fpHtml, fpNew(), { fpInTemp: path.join(fdW, 'no-such.docx') })
            assert.ok(c.rejected === true && typeof c.e === 'string' && c.e.startsWith('fpInTemp[') && c.e.endsWith('does not exist'), 'should reject the missing template')
            assert.strict.deepEqual(0, fk.runs().length)
        })

        it('R-INPUT-06 opt.timeout: 正數才採用(逾時即reject), 非正數或非數字視為未給', async function() {
            for (let v of [0, -5, 'abc', '', true, [], {}, null, undefined, NaN]) {
                let o = await okRun({ timeout: v })
                assert.ok(o.fpOut !== undefined, 'should convert')
            }

            //最後才驗逾時(被終止之轉檔器不再寫紀錄, 置於最後免影響其他案之紀錄計數)
            fk.reset()
            let c = await call(fpHtml, fpNew(), { timeout: 1 })
            assert.ok(c.rejected === true, 'a timeout of 1 ms should reject')
        })

    })

})
