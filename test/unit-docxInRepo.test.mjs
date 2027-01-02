import assert from 'assert/strict'
import { execFileSync } from 'child_process'
import { readU8, authorsOf } from './tools/docxFixture.mjs'


//規則帳本 R-AUTHOR-03: 內建模板與版控內之其他docx不帶作者與最後修改者
describe('版控內之docx', function() {

    it('作者與最後修改者皆為空字串', function() {
        let fps = execFileSync('git', ['-c', 'core.quotepath=off', 'ls-files', '-z', '--', '*.docx', '*.dotx', '*.docm'], { encoding: 'utf8', windowsHide: true }).split('\0').filter((v) => v !== '')
        assert.equal(fps.includes('src/tmp.docx'), true)
        for (let v of fps) {
            assert.deepEqual(authorsOf(readU8(v)), ['', ''], v)
        }
    })

})
