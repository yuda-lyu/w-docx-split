import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import { spawnSync } from 'child_process'


//替身分割器(測試用, 不需Word): 以Windows內建之.NET Framework C#編譯器產生一支splitDocx.exe替身, 配合模擬安裝夾(只含src/*.mjs, bin/manifest.json, package.json;
//  清單之sha256與大小改為替身者)與本機鏡像, 使WDocxSplit()走完整之真實流程(經ensureBins校驗取得執行檔, 實際起行程, 實際寫出檔案)
//  行為同srcPython/splitDocx.py之介面: 單一引數為base64之JSON({ fpIn, strSep, fdOut, padZero }), 輸出2份檔(內容'FAKE SPLIT <序號>'), 檔名依py之規則
//  (padZero為正整數時以0補至該位數), stdout印'success'或'error: <訊息>', 離開碼恆0; 收到之JSON附加於exe旁之runs.log(一行一次)
//  注意: 替身一律直接寫出(不像Word會拒絕覆寫開啟中之檔), 故「是否覆寫輸入檔」之現行行為須以真Word實測, 本替身只用於驗入口檢測與交給exe之值
let csSource = `
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

class FakeSplitDocx {
    static int Main(string[] args) {
        try {
            if (args.Length != 1) { Console.WriteLine("error: invalid length of argv"); return 0; }
            string json = Encoding.UTF8.GetString(Convert.FromBase64String(args[0]));
            File.AppendAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "..", "runs.log"), json + "\\n", new UTF8Encoding(false));
            var o = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(json);
            string fdOut = (string)o["fdOut"];
            object pz = o.ContainsKey("padZero") ? o["padZero"] : null;
            for (int idx = 1; idx <= 2; idx++) {
                string fn = idx.ToString();
                if (pz is int && (int)pz > 0) { fn = fn.PadLeft((int)pz, '0'); }
                File.WriteAllText(fdOut.TrimEnd('\\\\', '/') + "\\\\" + fn + ".docx", "FAKE SPLIT " + idx, new UTF8Encoding(false));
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


//buildFakePkg, 於fdRoot內建立: 替身exe, 本機鏡像, 模擬安裝夾pkg/(src/*.mjs取自呼叫當下工作目錄之套件)
//  回傳{ fpModule(模擬安裝夾之src/WDocxSplit.mjs), env(使ensureBins自鏡像取得), fdCache, runs(), reset() }; 編不出替身即拋錯(測試失敗, 不略過)
//  runs.log位於fdRoot(替身exe執行於快取<fdCache>/<pkg>/<sha256>/內, 往上三層即fdRoot), runs()回傳各次收到之輸入物件
function buildFakePkg(fdRoot) {
    let fdBuild = path.join(fdRoot, 'build')
    fs.mkdirSync(fdBuild, { recursive: true })
    let fpCs = path.join(fdBuild, 'fake-split.cs')
    let fpExe = path.join(fdBuild, 'splitDocx.exe')
    fs.writeFileSync(fpCs, csSource, 'utf8')
    let r = spawnSync(fpCsc, ['/nologo', '/target:exe', '/r:System.Web.Extensions.dll', `/out:${fpExe}`, fpCs], { windowsHide: true, encoding: 'utf8', timeout: 60000 })
    if (r.status !== 0 || !fs.existsSync(fpExe)) {
        throw new Error(`can not compile the fake splitter: status=${r.status} ${r.error ? r.error.message : ''} ${r.stdout || ''}${r.stderr || ''}`)
    }
    let bytes = fs.readFileSync(fpExe)
    let sha256 = crypto.createHash('sha256').update(bytes).digest('hex')

    let manifest = JSON.parse(fs.readFileSync('bin/manifest.json', 'utf8'))
    manifest.files[0].sha256 = sha256
    manifest.files[0].size = bytes.length

    let fdPkg = path.join(fdRoot, 'pkg')
    fs.mkdirSync(path.join(fdPkg, 'src'), { recursive: true })
    fs.mkdirSync(path.join(fdPkg, 'bin'), { recursive: true })
    for (let fn of fs.readdirSync('src').filter((v) => v.endsWith('.mjs'))) {
        fs.copyFileSync(path.join('src', fn), path.join(fdPkg, 'src', fn))
    }
    fs.writeFileSync(path.join(fdPkg, 'bin', 'manifest.json'), JSON.stringify(manifest, null, 2), 'utf8')
    fs.copyFileSync('package.json', path.join(fdPkg, 'package.json'))

    let fdMirror = path.join(fdRoot, 'mirror')
    fs.mkdirSync(path.join(fdMirror, manifest.pkg, sha256), { recursive: true })
    fs.copyFileSync(fpExe, path.join(fdMirror, manifest.pkg, sha256, manifest.files[0].name))

    let fdCache = path.join(fdRoot, 'cache')
    let fpLog = path.join(fdRoot, 'runs.log')
    return {
        fpModule: path.join(fdPkg, 'src', 'WDocxSplit.mjs'),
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
