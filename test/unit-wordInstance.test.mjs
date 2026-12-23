import assert from 'assert'
import fs from 'fs'
import { isAutomationCmdline } from './tools/wordInstance.mjs'


//規則: 測試收尾與看門狗只結束經COM自動化啟動之Word; 使用者自行開啟, 或把Word文件嵌在他程式內開啟者, 不得結束
describe('wordInstance: 自動化啟動之判定', function() {

    let exe = '"C:\\Program Files\\Microsoft Office\\Root\\Office16\\WINWORD.EXE"'

    it('經COM自動化啟動者為是(不分大小寫)', function() {
        assert.strictEqual(isAutomationCmdline(`${exe} /Automation -Embedding`), true)
        assert.strictEqual(isAutomationCmdline(`${exe} /automation -Embedding`), true)
    })

    it('嵌於他程式內開啟者(只帶-Embedding)為否', function() {
        assert.strictEqual(isAutomationCmdline(`${exe} -Embedding`), false)
    })

    it('使用者自行開啟者與查不到命令列者為否', function() {
        for (let cl of [exe, `${exe} /n "C:\\docs\\a.docx" /o ""`, '', null, undefined]) {
            assert.strictEqual(isAutomationCmdline(cl), false, String(cl))
        }
    })

    it('看門狗腳本與判定函數用同一標記, 不另寫-Embedding之比對', function() {
        let c = fs.readFileSync('./test/tools/wordInstance.mjs', 'utf8')
        assert.strictEqual((c.match(/-match '\$\{markAutomation\}'/g) || []).length, 1)
        assert.strictEqual(/(-match|\.test\()[^\n]*-Embedding/.test(c), false)
    })

})
