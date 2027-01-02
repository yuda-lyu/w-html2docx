import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import { spawnSync } from 'child_process'


//替身轉檔器(測試用, 不需Word): 以Windows內建之.NET Framework C#編譯器產生一支htmlToDocx.exe替身, 配合模擬安裝夾(只含src/*.mjs, bin/manifest.json, package.json;
//  清單之sha256與大小改為替身者)與本機鏡像, 使WHtml2docx()走完整之真實流程(經ensureBins校驗取得執行檔, 實際起行程), 用於驗入口檢測與交給轉檔器之值
//  行為: 單一引數為base64之JSON(欄位同srcPython/htmlToDocx.py之入口: fpInSrc, fpInTemp, fpOut, fontFamilies, imgRatioWidthMax, imgRatioHeightMax, imgHeightReserveLines, saveRetryCount, saveRetryInterval, timeLimit),
//  收到之JSON原文附加於runs.log(一行一次; 多個替身並行時該檔可能正被另一個寫入, 遇占用即重試); 輸出檔fpOut預設「不存在時才」寫出(內容'FAKE DOCX'), 已存在者不動, 且只寫於夾具資料夾(runs.log所在之fdRoot)之內
//  (替身不得寫到夾具之外: 入口檢測被拿掉之變異與修前版亦不致毀損repo內檔案或在工作目錄留下雜檔),
//  環境變數W_FAKE_OVERWRITE=1時已存在之輸出檔亦覆寫(仍只限夾具之內): 供「輸出不得毀輸入」之案使入口檢測失效時輸入檔確實被毀, 使位元組雜湊之斷言有鑑別力,
//  stdout印'success'(寫出於夾具外者印'error: outside the fixture folder'), 離開碼0
//  環境變數W_FAKE_MODE扮演轉檔器之各種結束方式(R-OUT-01、R-OUT-02之案), 未給即上述行為; 皆仍只寫於夾具之內:
//    none: 不寫檔, 印error而離開碼0(舊版轉檔器之失敗形態); empty: 寫出空檔而印success; one: 寫出1位元組而印success; partial: 寫出一部分後印error而離開碼1;
//    slow: 寫出一部分後停住, 到timeLimit時如真轉檔器印逾時之error而離開碼1; hang: 同slow而不理會timeLimit(供後備時限之案). 後兩者未給時限時皆至多停20秒
//  環境變數W_FAKE_STDERR有給時, 其文字(可含換行)原樣寫至stderr(供後處理警告之案)
//  環境變數W_FAKE_STDOUT64有給時, 不寫檔, 其base64所示之位元組原樣寫至stdout後以離開碼1結束(供輸出解碼之案)
//  環境變數W_FAKE_ECHO=1時輸出檔內容改為來源html之內容(供辨識就位者為哪一次呼叫之產出)
//  環境變數W_FAKE_DOCX有給而W_FAKE_MODE未給時, 輸出檔改為該檔之複本, 值為@temp者為所收模板之複本(供須為docx之案); W_FAKE_KEEP有給時, 所收之html與模板另複製至該資料夾之src與temp(轉檔後可能已刪除)
//  環境變數W_HTML2DOCX_TEST_SRC: 模擬安裝夾之src/*.mjs取自此資料夾(預設工作目錄之src); 供修前紅與新舊對拍時指向改前之src副本
let csSource = `
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

class FakeHtml2docx {
    static int Main(string[] args) {
        try {
            if (args.Length != 1) { Console.WriteLine("error: invalid length of argv"); return 0; }
            string json = Encoding.UTF8.GetString(Convert.FromBase64String(args[0]));
            for (int i = 0; ; i++) {
                try { File.AppendAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "..", "runs.log"), json + "\\n", new UTF8Encoding(false)); break; }
                catch (IOException) { if (i >= 500) { throw; } System.Threading.Thread.Sleep(10); }
            }
            var o = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(json);
            string fpOut = (string)o["fpOut"];
            string root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "..")).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            if (!Path.GetFullPath(fpOut).StartsWith(root, StringComparison.OrdinalIgnoreCase)) { Console.WriteLine("error: outside the fixture folder"); return 0; }
            string so = Environment.GetEnvironmentVariable("W_FAKE_STDOUT64") ?? "";
            if (so != "") {
                byte[] bo = Convert.FromBase64String(so);
                using (Stream s = Console.OpenStandardOutput()) { s.Write(bo, 0, bo.Length); }
                return 1;
            }
            string mode = Environment.GetEnvironmentVariable("W_FAKE_MODE") ?? "";
            if (mode == "none") { Console.WriteLine("error: nothing is written"); return 0; }
            string text = Environment.GetEnvironmentVariable("W_FAKE_ECHO") == "1" ? File.ReadAllText((string)o["fpInSrc"], new UTF8Encoding(false)) : "FAKE DOCX";
            if (mode == "empty") { text = ""; }
            if (mode == "one") { text = "x"; }
            if (mode == "partial" || mode == "slow" || mode == "hang") { text = "PART"; }
            string fdKeep = Environment.GetEnvironmentVariable("W_FAKE_KEEP") ?? "";
            if (fdKeep != "") { File.Copy((string)o["fpInSrc"], Path.Combine(fdKeep, "src"), true); File.Copy((string)o["fpInTemp"], Path.Combine(fdKeep, "temp"), true); }
            string fpDocx = Environment.GetEnvironmentVariable("W_FAKE_DOCX") ?? "";
            if (fpDocx == "@temp") { fpDocx = (string)o["fpInTemp"]; }
            if (fpDocx != "" && mode == "") { File.Copy(fpDocx, fpOut, true); }
            if (!File.Exists(fpOut) || Environment.GetEnvironmentVariable("W_FAKE_OVERWRITE") == "1") { File.WriteAllText(fpOut, text, new UTF8Encoding(false)); }
            string se = Environment.GetEnvironmentVariable("W_FAKE_STDERR") ?? "";
            if (se != "") {
                byte[] bs = new UTF8Encoding(false).GetBytes(se);
                using (Stream s = Console.OpenStandardError()) { s.Write(bs, 0, bs.Length); }
            }
            if (mode == "partial") { Console.WriteLine("error: stopped halfway"); return 1; }
            if (mode == "hang") { System.Threading.Thread.Sleep(20000); }
            if (mode == "slow") {
                double ms = Convert.ToDouble(o["timeLimit"]);
                System.Threading.Thread.Sleep(ms > 0 && ms < 20000 ? (int)Math.Ceiling(ms) : 20000);
                Console.WriteLine("error: TimeoutError: conversion exceeded " + o["timeLimit"] + " ms");
                return 1;
            }
            Console.WriteLine("success");
        }
        catch (Exception ex) {
            Console.WriteLine("error: " + ex.GetType().Name);
        }
        return 0;
    }
}
`


let fpCsc = path.join(process.env.windir || 'C:\\Windows', 'Microsoft.NET', 'Framework64', 'v4.0.30319', 'csc.exe')


//buildFakePkg, 於fdRoot內建立: 替身exe, 本機鏡像, 模擬安裝夾pkg/(src/*.mjs取自W_HTML2DOCX_TEST_SRC或呼叫當下工作目錄之src)
//  回傳{ fpModule(模擬安裝夾之src/WHtml2docx.mjs), env(使ensureBins自鏡像取得), fdCache, runs(), reset() }; 編不出替身即拋錯(測試失敗, 不略過)
//  runs.log位於fdRoot(替身exe執行於快取<fdCache>/<pkg>/<sha256>/內, 往上三層即fdRoot), runs()回傳各次收到之輸入物件
function buildFakePkg(fdRoot) {
    let fdBuild = path.join(fdRoot, 'build')
    fs.mkdirSync(fdBuild, { recursive: true })
    let fpCs = path.join(fdBuild, 'fake-html2docx.cs')
    let fpExe = path.join(fdBuild, 'htmlToDocx.exe')
    fs.writeFileSync(fpCs, csSource, 'utf8')
    let r = spawnSync(fpCsc, ['/nologo', '/target:exe', '/r:System.Web.Extensions.dll', `/out:${fpExe}`, fpCs], { windowsHide: true, encoding: 'utf8', timeout: 60000 })
    if (r.status !== 0 || !fs.existsSync(fpExe)) {
        throw new Error(`can not compile the fake converter: status=${r.status} ${r.error ? r.error.message : ''} ${r.stdout || ''}${r.stderr || ''}`)
    }
    let bytes = fs.readFileSync(fpExe)
    let sha256 = crypto.createHash('sha256').update(bytes).digest('hex')

    let manifest = JSON.parse(fs.readFileSync('bin/manifest.json', 'utf8'))
    manifest.files[0].sha256 = sha256
    manifest.files[0].size = bytes.length

    let fdSrc = process.env.W_HTML2DOCX_TEST_SRC || 'src'
    let fdPkg = path.join(fdRoot, 'pkg')
    fs.mkdirSync(path.join(fdPkg, 'src'), { recursive: true })
    fs.mkdirSync(path.join(fdPkg, 'bin'), { recursive: true })
    for (let fn of fs.readdirSync(fdSrc).filter((v) => v.endsWith('.mjs'))) {
        fs.copyFileSync(path.join(fdSrc, fn), path.join(fdPkg, 'src', fn))
    }
    fs.writeFileSync(path.join(fdPkg, 'bin', 'manifest.json'), JSON.stringify(manifest, null, 2), 'utf8')
    fs.copyFileSync('package.json', path.join(fdPkg, 'package.json'))

    let fdMirror = path.join(fdRoot, 'mirror')
    fs.mkdirSync(path.join(fdMirror, manifest.pkg, sha256), { recursive: true })
    fs.copyFileSync(fpExe, path.join(fdMirror, manifest.pkg, sha256, manifest.files[0].name))

    let fdCache = path.join(fdRoot, 'cache')
    let fpLog = path.join(fdRoot, 'runs.log')
    return {
        fpModule: path.join(fdPkg, 'src', 'WHtml2docx.mjs'),
        env: { W_BIN_MIRROR: fdMirror, W_BIN_CACHE: fdCache, W_BIN_OFFLINE: '1' },
        fdCache,
        runs: () => {
            if (!fs.existsSync(fpLog)) {
                return []
            }
            return fs.readFileSync(fpLog, 'utf8').split('\n').filter((v) => v !== '').map((v) => JSON.parse(v))
        },
        reset: () => {
            fs.rmSync(fpLog, { force: true })
        },
    }
}


export { buildFakePkg }
