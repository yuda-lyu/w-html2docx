import fs from 'fs'
import path from 'path'
import assert from 'assert/strict'
import { execFileSync } from 'child_process'
import { unzipSync, zipSync, strToU8 } from 'fflate'
import { readAuthors, dropRevAuthors, clearAuthors } from '../src/docxAuthors.mjs'
import { readU8, readPart, buildDocx, setAuthors, authorsOf, diffParts } from './tools/docxFixture.mjs'


//規則帳本 R-AUTHOR-01、02: 產物之最後修改者為空字串, 作者為模板自帶者, 本次所記之修訂不留執行者名稱; 其餘內容不變
describe('docxAuthors(docx內執行環境之使用者名稱)', function() {

    let core = 'docProps/core.xml'
    let fd = path.resolve('./test/_tmp/unit-docxAuthors')
    let fp = path.join(fd, 'a.docx')

    before(function() {
        fs.mkdirSync(fd, { recursive: true })
    })

    after(function() {
        fs.rmSync(fd, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
    })

    //run: 寫出docx後清除, 回傳清除後之內容
    let run = (u8, creator) => {
        fs.writeFileSync(fp, u8)
        clearAuthors(fp, creator)
        return readU8(fp)
    }

    //rawOf: 各檔於docx內之{ 名稱: 壓縮後之位元組 }(依目錄之次序)
    let rawOf = (u8) => {
        let b = Buffer.from(u8)
        let p = b.readUInt32LE(b.length - 6)
        let out = {}
        while (b.readUInt32LE(p) === 0x02014b50) {
            let n = b.readUInt16LE(p + 28)
            let at = b.readUInt32LE(p + 42)
            let i = at + 30 + b.readUInt16LE(at + 26) + b.readUInt16LE(at + 28)
            out[b.toString('utf8', p + 46, p + 46 + n)] = b.subarray(i, i + b.readUInt32LE(p + 20)).toString('hex')
            p += 46 + n + b.readUInt16LE(p + 30) + b.readUInt16LE(p + 32)
        }
        return out
    }

    it('readAuthors: 作者為模板自帶者, 沒有或只有空白者為空字串; 是否開啟追蹤修訂', function() {
        for (let [edits, want] of [
            [{ [core]: setAuthors('甲 &amp; B', 'x') }, { creator: '甲 &amp; B', isTracked: false }],
            [{ [core]: setAuthors('', 'x') }, { creator: '', isTracked: false }],
            [{ [core]: setAuthors('  ', 'x') }, { creator: '', isTracked: false }],
            [{ [core]: (s) => s.replace('<dc:creator></dc:creator>', '<dc:creator/>') }, { creator: '', isTracked: false }],
            [{ [core]: (s) => s.replace('<dc:creator></dc:creator>', '') }, { creator: '', isTracked: false }],
            [{ [core]: (s) => s.replace('<dc:creator></dc:creator>', '<d:creator xmlns:d="http://purl.org/dc/elements/1.1/">A</d:creator>') }, { creator: 'A', isTracked: false }],
            [{ [core]: null }, { creator: '', isTracked: false }],
            [{ 'word/settings.xml': null }, { creator: '', isTracked: false }],
            [{ [core]: null, 'package/services/metadata/core-properties/1.psmdcp': '<a><dc:creator>A</dc:creator></a>' }, { creator: 'A', isTracked: false }],
            [{ 'word/settings.xml': (s) => s.replace('</w:settings>', '<w:trackRevisions/></w:settings>') }, { creator: '', isTracked: true }],
            [{ 'word/settings.xml': (s) => s.replace('</w:settings>', '<w:trackRevisionsX/></w:settings>') }, { creator: '', isTracked: false }],
        ]) {
            assert.deepEqual(readAuthors(buildDocx('', edits)), want)
        }
        assert.throws(() => readAuthors(strToU8('not a docx')))
        assert.throws(() => readAuthors(buildDocx('', { 'word/settings.xml': '<?xml version="1.0" encoding="big5"?><a/>' })), /^Error: unsupported encoding of an XML part$/)
    })

    it('clearAuthors: 最後修改者清空; 作者於模板沒有時清空, 模板自帶時不動, 讀不出時只清空與最後修改者相同者', function() {
        for (let [a, last, creator, want] of [
            ['HOST', 'HOST', '', ['', '']],
            ['TPL', 'HOST', 'TPL', ['TPL', '']],
            ['HOST', 'HOST', 'HOST', ['HOST', '']], //模板之作者即執行者
            ['HOST', 'HOST', null, ['', '']],
            ['TPL', 'HOST', null, ['TPL', '']],
            ['', '', '', ['', '']],
            ['A&amp;$1$&amp;', '$1', 'x', ['A&amp;$1$&amp;', '']],
        ]) {
            let u8 = buildDocx('', { [core]: setAuthors(a, last) })
            let r = run(u8, creator)
            assert.deepEqual(authorsOf(r), want, `${a} ${last} ${creator}`)
            assert.deepEqual(diffParts(u8, r), a === want[0] && last === '' ? [] : [core])
        }
    })

    it('clearAuthors: 只有摘要資訊之內容改變: 其餘各檔壓縮後之位元組、次序與結尾註解不變, 摘要資訊位於開頭、中間、結尾皆然', function() {
        let u8 = buildDocx('', { [core]: setAuthors('某單位'.repeat(50), 'HOST') })
        let z = unzipSync(u8)
        let ks = Object.keys(z).filter((k) => k !== core)
        for (let n of [0, 5, ks.length]) {
            let names = [...ks.slice(0, n), core, ...ks.slice(n)]
            let src = zipSync(Object.fromEntries(names.map((k) => [k, [z[k], { level: k === core && n === 0 ? 0 : 6, extra: { 0x7777: new Uint8Array([1, 2, 3]) }, comment: `c${k}` }]]))) //不壓縮、帶附加欄位與註解者亦可讀
            let note = Buffer.from('zip comment')
            let b = Buffer.concat([src, note])
            b.writeUInt16LE(note.length, src.length - 2)
            let r = Buffer.from(run(b, ''))
            assert.ok(r.subarray(-note.length).equals(note))
            assert.equal(r.includes('HOST'), false) //原內容不留於檔案內
            assert.equal(r.readUInt32LE(r.indexOf(core) - 20), 0x00210000) //該檔之時間為固定值, 同一輸入得同一輸出
            r.writeUInt16LE(0, r.length - note.length - 2)
            r = r.subarray(0, r.length - note.length)
            assert.equal(r.readUInt32LE(r.length - 10) + r.readUInt32LE(r.length - 6), r.length - 22) //目錄之長度與位置相符
            assert.deepEqual(authorsOf(r), ['', ''])
            let [x, y] = [rawOf(src), rawOf(r)]
            assert.deepEqual(Object.keys(y), names)
            assert.deepEqual(names.filter((k) => x[k] !== y[k]), [core])
            assert.deepEqual(diffParts(src, r), [core])
        }
    })

    it('clearAuthors: 結果可由另一套zip程式讀取(校驗碼正確)', function() {
        run(buildDocx('', { [core]: setAuthors('A', 'HOST') }), '')
        execFileSync(path.join(process.env.windir, 'System32', 'tar.exe'), ['-xf', fp, '-C', fd, core], { windowsHide: true })
        assert.equal(fs.readFileSync(path.join(fd, core), 'utf8').includes('<cp:lastModifiedBy></cp:lastModifiedBy>'), true)
    })

    it('clearAuthors: 沒有摘要資訊、內容已為空者檔案不變; 不是docx者拋錯而檔案不變; 讀寫失敗之錯誤帶syscall', function() {
        for (let u8 of [buildDocx('', { [core]: null }), buildDocx()]) {
            assert.ok(Buffer.from(run(u8, '')).equals(Buffer.from(u8)))
        }
        let ok = Buffer.from(buildDocx('', { [core]: setAuthors('A', 'B') }))
        let edit = (pos, v) => {
            let b = Buffer.from(ok)
            b.writeUInt32LE(v, b.length + pos)
            return b
        }
        for (let b of [Buffer.from(''), Buffer.from('x'), Buffer.from('not a docx'), Buffer.alloc(70000), ok.subarray(0, -30), ok.subarray(0, -1), edit(-6, 0xFFFFFFFF), edit(-10, 0x7FFFFFFF), edit(-6, 0x7FFFFFFF)]) {
            fs.writeFileSync(fp, b)
            assert.throws(() => clearAuthors(fp, ''), (err) => err.syscall === undefined)
            assert.ok(fs.readFileSync(fp).equals(b))
        }
        assert.throws(() => clearAuthors(path.join(fd, 'none.docx'), ''), (err) => err.syscall === 'open')
    })

    it('clearAuthors: 結尾註解為最長(65535位元組)者照常; 每次只讀寫得一部分者結果相同; 讀取中途已到檔尾者拋錯而檔案不變; 檔案皆關閉', function() {
        let u8 = buildDocx('', { [core]: setAuthors('某單位', 'HOST') })
        let note = Buffer.alloc(65535, 65)
        let b = Buffer.concat([u8, note])
        b.writeUInt16LE(note.length, u8.length - 2)
        let want = Buffer.from(run(b, ''))
        assert.deepEqual(authorsOf(want.subarray(0, want.length - note.length)), ['', ''])
        assert.ok(want.subarray(-note.length).equals(note))

        let org = { readSync: fs.readSync, writeSync: fs.writeSync, closeSync: fs.closeSync }
        let nClose = 0
        let patch = (o, fun) => {
            Object.assign(fs, o, {
                closeSync: (fd) => {
                    nClose++
                    org.closeSync(fd)
                },
            })
            try {
                return fun()
            }
            finally {
                Object.assign(fs, org)
            }
        }
        fs.writeFileSync(fp, b)
        patch({
            readSync: (fd, v, i, n, pos) => org.readSync(fd, v, i, Math.min(n, 9973), pos),
            writeSync: (fd, v, i, n, pos) => org.writeSync(fd, v, i, Math.min(n, 9973), pos),
        }, () => clearAuthors(fp, ''))
        assert.ok(fs.readFileSync(fp).equals(want))

        fs.writeFileSync(fp, b)
        let n = 0
        assert.throws(() => patch({ readSync: (...args) => (++n > 100 ? org.readSync(...args) : 0) }, () => clearAuthors(fp, '')), /^Error: unexpected end of the docx$/)
        assert.deepEqual([n, nClose], [1, 2])
        assert.ok(fs.readFileSync(fp).equals(b))
    })

    it('dropRevAuthors: 只清除作者為最後修改者而時刻不早於開始之分鐘者; 人員清單內此人不再有修訂時一併移除', function() {
        let ms = new Date(2027, 0, 2, 8, 14, 59).getTime()
        let rev = (tag, author, date, extra = '') => `<w:${tag} w:id="1" w:author="${author}"${extra} w:date="${date}"/>`
        let person = (a) => `<w15:person w15:author="${a}"><w15:presenceInfo w15:providerId="None" w15:userId="${a}"/></w15:person>`
        let people = (...as) => `<w15:people>${as.map(person).join('')}</w15:people>`
        let mk = (x, as, user = 'HOST') => buildDocx(x, { [core]: setAuthors('T', user), 'word/people.xml': people(...as), 'word/header1.xml': `<w:hdr>${x}</w:hdr>` })
        let now = '2027-01-02T08:14:00Z'
        let same = [rev('ins', 'OTHER', now), rev('ins', 'HOST', '2027-01-02T08:13:00Z'), rev('del', 'HOST', '2026-12-31T23:59:00Z'), '<w:ins w:id="1" w:author="HOST"/>'].join('')
        let own = (a) => [rev('ins', a, now), rev('rPrChange', a, '2027-01-02T08:15:00Z', ' w:x="1"'), rev('del', a, '2028-01-01T00:00:00Z')].join('')

        let r = dropRevAuthors(mk(own('HOST'), ['HOST', 'OTHER']), ms)
        assert.equal(readPart(r, 'word/document.xml').includes(own('')), true)
        assert.equal(readPart(r, 'word/header1.xml'), `<w:hdr>${own('')}</w:hdr>`)
        assert.equal(readPart(r, 'word/people.xml'), people('OTHER'))

        r = dropRevAuthors(mk(own('HOST') + same, ['HOST', 'OTHER']), ms) //原有之修訂不動, 其作者仍列於人員清單
        assert.equal(readPart(r, 'word/document.xml').includes(own('') + same), true)
        assert.equal(readPart(r, 'word/people.xml'), people('HOST', 'OTHER'))

        for (let [s, msec] of [[0, 0], [59, 999]]) { //開始之時刻為該分鐘之首尾皆然
            let t = new Date(2027, 0, 2, 8, 14, s, msec).getTime()
            r = dropRevAuthors(mk(rev('ins', 'HOST', now) + same, ['HOST']), t)
            assert.equal(readPart(r, 'word/document.xml').includes(rev('ins', '', now) + same), true)
        }

        for (let u8 of [mk(same, ['HOST']), mk(own(''), ['HOST'], ''), buildDocx('', { [core]: null }), buildDocx()]) {
            assert.ok(dropRevAuthors(u8, ms) === u8)
        }
    })

})
