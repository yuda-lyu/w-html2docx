import fs from 'fs'
import http from 'http'
import path from 'path'
import { spawn, execFileSync } from 'child_process'


//Word實例隔離測試之輔助(可移植: 不含本套件之轉檔呼叫, 調用Word之套件可原檔複製使用)
//  驗證對象: 轉檔器須每次另開獨立之Word實例且只結束自己者, 不得借用他行程已開之Word(含使用者開啟者)並於轉完結束之
//  COM用戶端以Windows PowerShell(powershell.exe)扮演: New-Object -ComObject即CoCreateInstance(另起實例, 同DispatchEx), GetActiveObject即舊寫法Dispatch之連上既有實例
//  全部Word一律隱藏(不開可見視窗); 結束時只結束本測試新出現且經COM自動化啟動者(命令列含/Automation)
//  前提: Windows, Windows PowerShell 5.1(powershell.exe), Word 2016以後(登錄機碼Office\16.0), Node 18.2以後(server.closeAllConnections);
//  須在測試閘(Word類, 全機一次一個)內執行: 「新出現之自動化Word」以本組開始時之WINWORD差集判定, 他人於期間另起者無法區分


let sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))


//wordPids, 目前全部WINWORD.EXE之pid(字串)
function wordPids() {
    let out = execFileSync('tasklist', ['/FI', 'IMAGENAME eq WINWORD.EXE', '/FO', 'CSV', '/NH'], { encoding: 'latin1', windowsHide: true })
    return out.split(/\r?\n/).filter((l) => /^"WINWORD\.EXE"/i.test(l)).map((l) => l.split('","')[1])
}


//markAutomation, 經COM自動化啟動之Word之命令列標記; 啟動者(CoCreateInstance)之命令列為「WINWORD.EXE /Automation -Embedding」
//  why 不以單獨之-Embedding判定: 使用者把Word文件嵌在他程式(簡報、試算表、郵件等)內開啟編輯時, 命令列亦帶-Embedding而無/Automation, 據以結束即關掉使用者正在編輯之視窗
let markAutomation = '/Automation'


//isAutomationCmdline, 命令列是否為經COM自動化啟動之Word(不分大小寫; 空值為否)
function isAutomationCmdline(cl) {
    return String(cl ?? '').toLowerCase().includes(markAutomation.toLowerCase())
}


//isAutomationWord, 是否為經COM自動化啟動之Word(命令列含/Automation); 使用者自行開啟或嵌於他程式內開啟者為否; 查不到(已結束)為否
function isAutomationWord(pid) {
    try {
        let cl = execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', `(Get-CimInstance Win32_Process -Filter "ProcessId=${Number(pid)}").CommandLine`], { encoding: 'utf8', windowsHide: true })
        return isAutomationCmdline(cl)
    }
    catch (e) {
        return false
    }
}


//waitWordGone, 等待指定pid之WINWORD皆結束, 回傳逾時仍在者
async function waitWordGone(pids, ms = 20000) {
    let t0 = Date.now()
    while (true) {
        let left = wordPids().filter((p) => pids.includes(p))
        if (left.length === 0 || Date.now() - t0 > ms) {
            return left
        }
        await sleep(300)
    }
}


//listDisabledItems, Word之停用項目(HKCU\...\Word\Resiliency\DisabledItems), 回傳[{ sub, name, fp }]; 無此機碼時為[]
//  why: 以taskkill結束開著文件之Word後, Word會將該文件列入停用項目, 此後開啟該檔即跳出可見之「上次開啟時發生嚴重錯誤」訊息框而停住(實測, 模板因此每次轉檔皆停住)
//  值為REG_BINARY: 前12位元組為標頭(第5~8位元組為路徑之位元組數), 其後為UTF-16LE之路徑
let keyResiliency = 'HKCU\\Software\\Microsoft\\Office\\16.0\\Word\\Resiliency'


function readResiliency(sub, offset) {
    let out = ''
    try {
        out = execFileSync('reg', ['query', `${keyResiliency}\\${sub}`], { encoding: 'latin1', windowsHide: true, stdio: ['ignore', 'pipe', 'ignore'] })
    }
    catch (e) {
        return []
    }
    let rs = []
    for (let l of out.split(/\r?\n/)) {
        let m = l.match(/^\s+(\S+)\s+REG_BINARY\s+([0-9A-Fa-f]+)\s*$/)
        if (!m) {
            continue
        }
        let b = Buffer.from(m[2], 'hex').subarray(offset)
        let n = b.length >= 12 ? b.readUInt32LE(4) : 0
        let fp = b.subarray(12, 12 + n).toString('utf16le')
        let i0 = fp.indexOf(String.fromCharCode(0)) //位元組數含結尾之空字元
        rs.push({ sub, name: m[1], fp: i0 >= 0 ? fp.slice(0, i0) : fp })
    }
    return rs
}


function listDisabledItems() {
    return readResiliency('DisabledItems', 0)
}


//listStartupItems, Word開檔中之紀錄(...\Resiliency\StartupItems), 回傳形式同listDisabledItems
//  why: 開檔中被強制結束者先留在此處, 下一個Word啟動時才轉為停用項目(實測), 故強制結束後只查停用項目會漏; 值之前28位元組為標頭(第5~8位元組為Word之行程代號), 其後同停用項目
function listStartupItems() {
    return readResiliency('StartupItems', 28)
}


//listRecoveryItems, Word之文件復原紀錄(...\Resiliency\DocumentRecovery), 回傳[{ sub, name, pid, fp }]; sub為含子機碼之路徑, 沒有值之子機碼亦列一筆(name為null, fp為''); 無此機碼時為[]
//  why: 已開啟文件之Word被強制結束者, 每份文件留下一個子機碼, 使用者下次開啟Word時據以列出可復原之文件; 執行中之Word所開之文件亦各有一筆(正常結束時由Word自行移除)
//  值為REG_BINARY(實測): 第5~8位元組為Word之行程代號, 第9~12位元組為路徑之字數, 第13位元組起為UTF-16LE之路徑, 其後為檔名與時刻等
//  注意: 新起之Word會接手行程已不在者(行程代號改為自己), 啟動完成時移除, 故須於起其他Word之前列出
function listRecoveryItems() {
    let out = ''
    try {
        out = execFileSync('reg', ['query', `${keyResiliency}\\DocumentRecovery`, '/s'], { encoding: 'latin1', windowsHide: true, stdio: ['ignore', 'pipe', 'ignore'] })
    }
    catch (e) {
        return []
    }
    let rs = []
    let sub = ''
    for (let l of out.split(/\r?\n/)) {
        let k = l.match(/^HKEY_CURRENT_USER\\.*\\Resiliency\\(DocumentRecovery\\.+?)\s*$/)
        if (k) {
            sub = k[1]
            rs.push({ sub, name: null, pid: 0, fp: '' })
            continue
        }
        let m = l.match(/^\s+(\S+)\s+REG_BINARY\s+([0-9A-Fa-f]+)\s*$/)
        if (!m || sub === '') {
            continue
        }
        let b = Buffer.from(m[2], 'hex')
        let n = b.length >= 12 ? b.readUInt32LE(8) : 0
        rs.push({ sub, name: m[1], pid: b.length >= 8 ? b.readUInt32LE(4) : 0, fp: b.subarray(12, 12 + n * 2).toString('utf16le') })
    }
    return rs.filter((v) => v.name !== null || !rs.some((w) => w.sub === v.sub && w.name !== null))
}


//clearDisabledItems, 只移除路徑位於fdRoot之下(本套件之模板與測試夾具)之停用項目, 開檔中之紀錄與文件復原紀錄(其子機碼已空者一併移除), 回傳{ removed, failed }(刪除後重讀確認); 路徑在fdRoot以外者不動
function clearDisabledItems(fdRoot) {
    let root = fdRoot.toLowerCase().replace(/\//g, '\\').replace(/\\+$/, '') + '\\'
    let list = () => [...listDisabledItems(), ...listStartupItems(), ...listRecoveryItems()]
    let rs = list().filter((v) => v.fp.toLowerCase().replace(/\//g, '\\').startsWith(root))
    for (let v of rs) {
        try {
            execFileSync('reg', ['delete', `${keyResiliency}\\${v.sub}`, '/v', v.name, '/f'], { windowsHide: true, stdio: 'ignore' })
            if (listRecoveryItems().some((w) => w.sub === v.sub && w.name === null)) {
                execFileSync('reg', ['delete', `${keyResiliency}\\${v.sub}`, '/f'], { windowsHide: true, stdio: 'ignore' })
            }
        }
        catch (e) {
            //重讀確認見下
        }
    }
    let left = list().map((v) => `${v.sub}/${v.name}`)
    let isLeft = (v) => left.includes(`${v.sub}/${v.name}`)
    return { removed: rs.filter((v) => !isLeft(v)), failed: rs.filter(isLeft) }
}


//killNewAutomationWords, 收尾: 不在before內且經COM自動化啟動之WINWORD先等其自行結束, 逾時者以taskkill結束並回驗, 回傳{ left, killed, still }
//  以taskkill結束者若開著文件, Word會將其列入停用項目(見listDisabledItems), 呼叫端於其後以clearDisabledItems清除
async function killNewAutomationWords(before, ms = 20000) {
    let news = wordPids().filter((p) => !before.includes(p))
    let left = await waitWordGone(news, ms)
    let killed = []
    for (let pid of left.filter(isAutomationWord)) {
        try {
            execFileSync('taskkill', ['/F', '/T', '/PID', pid], { windowsHide: true, stdio: 'ignore' })
        }
        catch (e) {
            //回驗見下
        }
        killed.push(pid)
    }
    let still = killed.length > 0 ? await waitWordGone(killed, 10000) : []
    return { left, killed, still }
}


//runPsClient, 以PowerShell執行COM用戶端腳本(腳本只用ASCII), 逐行收stdout為事件; stop以旗標檔通知(腳本內輪詢$env:W_STOP); env為額外環境變數(不改process.env)
function runPsClient(script, fpStop, env = {}) {
    fs.rmSync(fpStop, { force: true })
    let p = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')], {
        windowsHide: true,
        env: { ...process.env, ...env, W_STOP: fpStop },
        stdio: ['ignore', 'pipe', 'pipe'],
    })
    let lines = []
    let listeners = []
    let buf = ''
    let push = (s) => {
        lines.push(s)
        for (let f of listeners.slice()) {
            f()
        }
    }
    p.stdout.on('data', (d) => {
        buf += String(d)
        let ls = buf.split(/\r?\n/)
        buf = ls.pop()
        for (let l of ls) {
            if (l.trim() !== '') {
                push(l.trim())
            }
        }
    })
    p.stderr.on('data', (d) => {
        push(`STDERR ${String(d).trim().slice(0, 300)}`)
    })
    let exited = false
    let done = new Promise((resolve) => {
        let fin = (code) => {
            if (exited) {
                return
            }
            exited = true
            if (buf.trim() !== '') {
                push(buf.trim())
            }
            push(`EXIT ${code}`)
            resolve(code)
        }
        p.on('close', fin)
        p.on('error', (err) => {
            push(`SPAWNERR ${err.message}`)
            fin(null) //無法啟動時不會有close
        })
    })

    //waitLine, 等第一個(自from行起)符合re之行, 回傳{ i, line }; 逾ms或行程結束仍無則reject(含已收各行)
    let waitLine = (re, from = 0, ms = 60000) => new Promise((resolve, reject) => {
        let timer = null
        let check = () => {
            for (let i = from; i < lines.length; i++) {
                if (re.test(lines[i])) {
                    finish()
                    resolve({ i, line: lines[i] })
                    return
                }
            }
            if (exited) {
                finish()
                reject(new Error(`client exited without ${re}: ${lines.join(' / ')}`))
            }
        }
        let finish = () => {
            clearTimeout(timer)
            listeners = listeners.filter((f) => f !== check)
        }
        timer = setTimeout(() => {
            finish()
            reject(new Error(`timeout waiting for ${re}: ${lines.join(' / ')}`))
        }, ms)
        listeners.push(check)
        check()
    })

    //stop, 通知結束並等待行程結束(逾時則結束其行程樹)
    let stop = async (ms = 30000) => {
        fs.writeFileSync(fpStop, '1')
        let timer = null
        let r = await Promise.race([done, new Promise((resolve) => {
            timer = setTimeout(() => resolve('timeout'), ms)
        })])
        clearTimeout(timer) //未清除者使node延後至其到時才結束
        if (r === 'timeout') {
            try {
                execFileSync('taskkill', ['/F', '/T', '/PID', String(p.pid)], { windowsHide: true, stdio: 'ignore' })
            }
            catch (e) {}
            await done
        }
        fs.rmSync(fpStop, { force: true })
    }

    return { lines, waitLine, stop, done }
}


//startHeldWord, 另起一個隱藏Word(H)並新增一份含未存文字之文件, 代表「他行程已開之Word與其未存內容」; 有給fpRead者另以唯讀開啟該既有檔並持有(不得含外部連結, 否則跳出訊息框)
//  事件行: READY(就緒); 其後每250ms一行「DOCS <文件數> <文件文字>」, 讀取失敗為「ERR <訊息>」; stop後關閉文件並結束H, 印END
//  回傳{ pid, text, docs, lines, waitLine, stop }; pid為H之WINWORD(就緒時新出現者), docs為H所開之文件數
async function startHeldWord(fpStop, { text = 'unsaved text held by another Word client', fpRead = '' } = {}) {
    let before = wordPids()
    let script = [
        `$ProgressPreference = 'SilentlyContinue'`,
        `$w = New-Object -ComObject Word.Application`,
        `$w.Visible = $false`,
        `$w.DisplayAlerts = 0`,
        `if ($env:W_READ) { $r = $w.Documents.Open($env:W_READ, $false, $true, $false) }`,
        `$d = $w.Documents.Add()`,
        `$d.Content.Text = $env:W_TEXT`,
        `[Console]::Out.WriteLine('READY')`,
        `for ($i = 0; $i -lt 2400; $i++) {`, //上限10分鐘(防懸置)
        `  Start-Sleep -Milliseconds 250`,
        `  try { [Console]::Out.WriteLine('DOCS ' + $w.Documents.Count + ' ' + $d.Content.Text.Trim()) } catch { [Console]::Out.WriteLine('ERR ' + $_.Exception.Message) }`,
        `  if (Test-Path $env:W_STOP) { break }`,
        `}`,
        `try { $d.Close([ref]0) } catch {}`,
        `try { $w.Quit([ref]0) } catch {}`,
        `[Console]::Out.WriteLine('END')`,
    ].join('\n')
    let c = runPsClient(script, fpStop, { W_TEXT: text, W_READ: fpRead })
    await c.waitLine(/^READY$/)
    let pids = wordPids().filter((p) => !before.includes(p))
    return { pid: pids[0], pids, text, docs: fpRead === '' ? 1 : 2, ...c }
}


//startBorrower, 以GetActiveObject連上現有Word(舊寫法Dispatch之他行程), 僅限隱藏之Word(可見者為使用者之Word, 不碰), 連上後新增一份文件, 寫入未存文字text並持有
//  事件行: ATTACHED; ADDED(已新增文件); TEXTSET(已寫入text)或SETFAIL <訊息>; NOATTACH(無Word)、VISIBLE(連上者可見, 未動作);
//  stop後以自己持有之文件參考印「DOCS <實例文件數> <該文件之文字>」或「DOCSERR <訊息>」, 關閉文件並Quit該實例(同舊寫法用畢即結束), 印END
function startBorrower(fpStop, { text = 'unsaved text of the borrowing client' } = {}) {
    let script = [
        `$ProgressPreference = 'SilentlyContinue'`,
        `try { $w = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { [Console]::Out.WriteLine('NOATTACH ' + $_.Exception.Message); exit 0 }`,
        `[Console]::Out.WriteLine('ATTACHED')`,
        `if ($w.Visible) { [Console]::Out.WriteLine('VISIBLE'); exit 0 }`,
        //Word匯入中(忙碌)時PowerShell之屬性語法取不到型別資訊(實測「找不到屬性 'Text'」), 改以InvokeMember直接經IDispatch讀寫, 並有界重試
        `function GetP($o, $n) { $o.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $o, $null) }`,
        `function SetP($o, $n, $v) { [void]$o.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $o, @($v)) }`,
        `$d = $w.Documents.Add()`,
        `[Console]::Out.WriteLine('ADDED')`,
        //Word匯入中寫入文字會持續被拒(實測), 故先回報ADDED, 再重試至寫入成功(上限60秒)
        `$ok = $false; $err = ''`,
        `for ($k = 0; ($k -lt 240) -and (-not $ok); $k++) { try { SetP (GetP $d 'Content') 'Text' $env:W_TEXT; $ok = $true } catch { $err = $_.Exception.Message; Start-Sleep -Milliseconds 250 } }`,
        `if ($ok) { [Console]::Out.WriteLine('TEXTSET') } else { [Console]::Out.WriteLine('SETFAIL ' + $err) }`,
        `for ($i = 0; $i -lt 2400; $i++) { Start-Sleep -Milliseconds 250; if (Test-Path $env:W_STOP) { break } }`,
        `try { [Console]::Out.WriteLine('DOCS ' + $w.Documents.Count + ' ' + ([string](GetP (GetP $d 'Content') 'Text')).Trim()) } catch { [Console]::Out.WriteLine('DOCSERR ' + $_.Exception.Message) }`,
        `try { $d.Close([ref]0) } catch {}`,
        `try { $w.Quit([ref]0) } catch {}`,
        `[Console]::Out.WriteLine('END')`,
    ].join('\n')
    return { text, ...runPsClient(script, fpStop, { W_TEXT: text }) }
}


//startVisibleWordWatch, 監看可見之Word視窗: 每200ms列出全部WINWORD之可見頂層視窗, 每個新視窗印一行「VISIBLE <pid>|<類別>|<標題>」;
//  同一視窗連續可見達killAfterMs(預設5秒; 連續＝相鄰兩輪皆見到, 輪詢卡頓時為近似)者印「STUCK <pid>|<類別>|<標題>」, 其屬自動化實例(命令列含/Automation)者隨即結束之並印「KILLED <pid>」
//  (保護使用者桌面免於卡住之訊息框; 其後須以clearDisabledItems清停用項目);
//  why: 原寫法見到可見視窗即結束實例, 會誤殺只閃現片刻之訊息框: Word於轉檔時偶發閃出可見之「Microsoft Word」訊息框(類別NUIDialog, 實測約14~223毫秒後自行消失, 轉檔照常完成),
//    看門狗於輪詢相位恰看見它時, 正在轉檔之實例被結束: 轉檔器之錯誤為RPC失敗(0x800706BE)或Open.SaveAs之AttributeError、他行程連上者讀到0x800706BA, 與可見視窗無表面關聯
//    (排程第955項; 重現中看門狗見到該訊息框之回合皆被結束而失敗, 未見到之回合皆成功)
//  每輪印「TICK <n> <待判視窗數>」供呼叫端等到下一輪(事件同步); 待判視窗: 已見而尚未消失、亦未判為STUCK者;
//    就緒印READY; 短於一輪之閃現可能漏看(輪詢相位決定看不看得到, 故閃現(Word主視窗除外)不可作為斷言之依據, 見visibleSince)
async function startVisibleWordWatch(fpStop, { killAfterMs = 5000 } = {}) {
    if (!Number.isInteger(killAfterMs) || killAfterMs <= 0) {
        throw new Error('killAfterMs must be a positive integer')
    }
    let script = [
        `$ProgressPreference = 'SilentlyContinue'`,
        `Add-Type @"`,
        `using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;`,
        `public class WordVisWatch {`,
        `  public delegate bool EnumProc(IntPtr h, IntPtr l);`,
        `  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);`,
        `  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);`,
        `  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);`,
        `  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);`,
        `  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);`,
        `  public static string Esc(string s) { var b = new StringBuilder(); foreach (char ch in s) { if (ch < 32 || ch > 126 || ch == '|') { b.Append("\\\\u" + ((int)ch).ToString("x4")); } else { b.Append(ch); } } return b.ToString(); }`,
        `  public static List<string> List(HashSet<uint> pids) {`,
        `    var r = new List<string>();`,
        `    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p); if (pids.Contains(p) && IsWindowVisible(h)) { var c = new StringBuilder(256); GetClassName(h, c, 256); var t = new StringBuilder(256); GetWindowText(h, t, 256); r.Add(h.ToInt64() + "|" + p + "|" + Esc(c.ToString()) + "|" + Esc(t.ToString())); } return true; }, IntPtr.Zero);`,
        `    return r;`,
        `  }`,
        `}`,
        `"@`,
        `$seen = @{}`, //視窗代號 -> 首次看見之時刻(毫秒); 視窗消失即移除(代號可能被重用)
        `$killed = @{}`,
        `$killAfter = [long]$env:W_KILL_AFTER`,
        `[Console]::Out.WriteLine('READY')`,
        `for ($i = 0; $i -lt 18000; $i++) {`, //上限1小時(防懸置)
        `  $now = [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()`,
        `  $cur = @{}`,
        `  $ps = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)`,
        `  if ($ps.Count -gt 0) {`,
        `    $set = New-Object 'System.Collections.Generic.HashSet[uint32]'`,
        `    foreach ($x in $ps) { [void]$set.Add([uint32]$x.Id) }`,
        `    foreach ($v in [WordVisWatch]::List($set)) {`,
        `      $f = $v.Split('|')`,
        `      $cur[$f[0]] = 1`,
        `      if (-not $seen.ContainsKey($f[0])) {`,
        `        $seen[$f[0]] = $now`,
        `        [Console]::Out.WriteLine('VISIBLE ' + $f[1] + '|' + $f[2] + '|' + $f[3])`,
        `      } elseif ((($now - $seen[$f[0]]) -ge $killAfter) -and (-not $killed.ContainsKey($f[0]))) {`,
        `        $killed[$f[0]] = 1`,
        `        [Console]::Out.WriteLine('STUCK ' + $f[1] + '|' + $f[2] + '|' + $f[3])`,
        `        $cl = (Get-CimInstance Win32_Process -Filter ('ProcessId=' + $f[1])).CommandLine`,
        `        if ($cl -match '${markAutomation}') { & taskkill.exe /F /T /PID $f[1] | Out-Null; [Console]::Out.WriteLine('KILLED ' + $f[1]) }`,
        `      }`,
        `    }`,
        `  }`,
        `  $pend = 0`,
        `  foreach ($k in @($seen.Keys)) { if (-not $cur.ContainsKey($k)) { $seen.Remove($k); $killed.Remove($k) } elseif (-not $killed.ContainsKey($k)) { $pend++ } }`,
        `  [Console]::Out.WriteLine('TICK ' + $i + ' ' + $pend)`,
        `  if (Test-Path $env:W_STOP) { break }`,
        `  Start-Sleep -Milliseconds 200`,
        `}`,
        `[Console]::Out.WriteLine('END')`,
    ].join('\n')
    let c = runPsClient(script, fpStop, { W_KILL_AFTER: String(killAfterMs) })
    await c.waitLine(/^READY$/)

    //visibleSince, 自第i行起之「不得出現」之可見視窗: Word主視窗(類別OpusApp)一出現即算(產品誤設Visible=True之徵狀),
    //  其餘視窗(訊息框)須連續可見達killAfterMs(STUCK/KILLED, 即卡住等人按之對話框)才算; 閃現後自行消失之訊息框只留於VISIBLE行(診斷用), 不算
    //  why: 閃現是否被200ms輪詢看到取決於輪詢相位, 以之斷言則通過與否隨機(排程第955項); 卡住與主視窗出現才是「不開可見視窗」(R-WORD-05)要擋之缺陷
    //  先等其後再一輪(TICK)完成, 使呼叫當下已出現之視窗皆已列入; 再等到無待判視窗之一輪(已見之訊息框不是消失就是判為STUCK), 使閃現與卡住皆已定案
    let visibleSince = async (i) => {
        let { i: j } = await c.waitLine(/^TICK /, c.lines.length)
        await c.waitLine(/^TICK /, j + 1)
        await c.waitLine(/^TICK \d+ 0$/, j + 1, killAfterMs + 10000)
        return c.lines.slice(i).filter((v) => /^(STUCK|KILLED)/.test(v) || /^VISIBLE \d+\|OpusApp\|/.test(v))
    }
    return { ...c, visibleSince }
}


//denyCreateIn, 對資料夾fd加入「拒絕Everyone建立檔案與子資料夾」之權限項目(icacls /deny *S-1-1-0:(WD,AD)), 扮演「目的資料夾暫時無法建立暫存檔」:
//  Word另存至該夾時回報「無法儲存或建立此檔案」(經IDispatch之scode為-2146823132), 與兩個Word實例同時另存至同一資料夾時之失敗同碼(實測); 移除該項目後再存即成功
//  為何不以檔案鎖扮演: 占住輸出檔(FileShare.None等)Word回報「檔案正被另一處理程序使用」(另兩種碼), 占住暫存檔名(~WRD0000.tmp等)Word改用他名而成功, 皆不是此碼
//  回傳{ denied, release }: denied為此刻確以寫檔驗證自己已無法在該夾建立檔案(避免替身未生效而測試空過); release()移除該拒絕項目(只移除Everyone之拒絕項, 不動其他權限)並回驗該夾已可建立檔案,
//  可重複呼叫(呼叫端須於finally呼叫); 僅供本測試自建之資料夾使用(拒絕期間對本行程亦不可建立檔案)
function denyCreateIn(fd) {
    let probe = path.join(fd, '.deny-probe')
    let canCreate = () => {
        try {
            fs.writeFileSync(probe, 'x')
            fs.rmSync(probe, { force: true })
            return true
        }
        catch (e) {
            return false
        }
    }
    execFileSync('icacls', [fd, '/deny', '*S-1-1-0:(WD,AD)'], { windowsHide: true, stdio: 'ignore' })
    let denied = !canCreate()
    let released = false
    let release = () => {
        if (released) {
            return
        }
        execFileSync('icacls', [fd, '/remove:d', '*S-1-1-0'], { windowsHide: true, stdio: 'ignore' })
        released = true
        if (!canCreate()) {
            throw new Error(`the deny entry on ${fd} could not be removed`)
        }
    }
    return { denied, release }
}


//startHoldServer, 本機http伺服器(127.0.0.1, 作業系統配發埠): 對/hold.png之請求一律扣住直到release()才回傳圖片, 供「轉檔進行中」之確定性時點
//  Word匯入html時會向網址取圖, 扣住期間Word仍受理他行程之COM呼叫(實測); firstRequest()於第一個請求到達時resolve
async function startHoldServer(png) {
    let released = false
    let waiters = []
    let urls = []
    let onFirst = null
    let first = new Promise((resolve) => {
        onFirst = resolve
    })
    let server = http.createServer(async (req, res) => {
        urls.push(req.url)
        if (req.url !== '/hold.png') {
            res.writeHead(404)
            res.end()
            return
        }
        onFirst()
        if (!released) {
            await new Promise((resolve) => waiters.push(resolve))
        }
        res.writeHead(200, { 'content-type': 'image/png', 'content-length': String(png.length) })
        res.end(png)
    })
    await new Promise((resolve, reject) => {
        server.once('error', reject)
        server.listen(0, '127.0.0.1', resolve)
    })
    let url = `http://127.0.0.1:${server.address().port}/hold.png`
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
    return { url, urls, firstRequest: () => first, release, close }
}


export { sleep, wordPids, isAutomationCmdline, isAutomationWord, waitWordGone, killNewAutomationWords, listDisabledItems, listStartupItems, listRecoveryItems, clearDisabledItems, startHeldWord, startBorrower, startVisibleWordWatch, denyCreateIn, startHoldServer }
