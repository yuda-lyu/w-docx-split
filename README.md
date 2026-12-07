# w-docx-split
A tool for split docx.

![language](https://img.shields.io/badge/language-JavaScript-orange.svg) 
[![npm version](http://img.shields.io/npm/v/w-docx-split.svg?style=flat)](https://npmjs.org/package/w-docx-split) 
[![license](https://img.shields.io/npm/l/w-docx-split.svg?style=flat)](https://npmjs.org/package/w-docx-split) 
[![npm download](https://img.shields.io/npm/dt/w-docx-split.svg)](https://npmjs.org/package/w-docx-split) 
[![npm download](https://img.shields.io/npm/dm/w-docx-split.svg)](https://npmjs.org/package/w-docx-split) 
[![jsdelivr download](https://img.shields.io/jsdelivr/npm/hm/w-docx-split.svg)](https://www.jsdelivr.com/package/npm/w-docx-split)

## 定位
以Word依分隔字串把docx分割為多個檔之Windows工具

## 何時用 / 不適用
- 適用:一份 docx 以固定字串(如 `[systag:sepline]`)區隔多段內容,要拆成 `1.docx`、`2.docx`…多個檔(含該字串之段落為分界,本身不輸出)
- 適用:拆出之各檔要保留原段落與文字格式
- 不適用:非 Windows,或未安裝 Microsoft Word 之機器
- 不適用:依頁數或章節標題等其他條件分割;各檔須沿用原文件之頁首頁尾或版面邊界者(各檔以 Word 新建之空白文件承接段落)
- 不適用:轉為 pdf 或 html 請用 w-docx2pdf、w-docx2html;以模板套印產出 docx 請用 w-tmper-docx

## API 一覽
<!-- wpt:api:start files=WDocxSplit.mjs,ensureBins.mjs -->

| 名稱 | 參數 | 說明 |
| --- | --- | --- |
| WDocxSplit | fpIn, strSep, fdOut, [opt], [opt.padZero] | 依照指定字串分割Docx檔 |
| ensureBins | [opt] | 取得本套件之外部執行檔splitDocx.exe: 首次使用時下載(或自鏡像取得)並以bin/manifest.json之SHA-256與大小校驗, 之後自快取取得(亦校驗) |

<!-- wpt:api:end -->

## Core
> `w-docx-split` is based on the `win32com` in `python`, and only run in `Windows`.

## Installation

### Using npm(ES6 module):
```alias
npm i w-docx-split
```

#### Example:
> **Link:** [[dev source code](https://github.com/yuda-lyu/w-docx-split/blob/master/g.mjs)]
```alias
import w from 'wsemi'
import WDocxSplit from './src/WDocxSplit.mjs'
//import WDocxSplit from 'w-docx-split/src/WDocxSplit.mjs'
//import WDocxSplit from 'w-docx-split'

async function test() {

    let fpIn = `./test/docin.docx`
    let strSep = '[systag:sepline]'
    let fdOut = `./test/out`
    let opt = {
        padZero: 3,
    }

    let r = await WDocxSplit(fpIn, strSep, fdOut, opt)
    console.log(r)
    // => ok

    w.fsDeleteFolder(fdOut)

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## 用法
前置條件:Windows 且已安裝 Microsoft Word;`splitDocx.exe` 於首次分割時自動下載,離線部署見〈外部執行檔〉.下例把 `./in.docx` 依 `[systag:sepline]` 拆成 `./out/001.docx`、`./out/002.docx`…

```js
import WDocxSplit from 'w-docx-split'

async function test() {

    let r = await WDocxSplit('./in.docx', '[systag:sepline]', './out', { padZero: 3 })
    console.log(r)
    // => ok

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## 輸入參數

`WDocxSplit(fpIn, strSep, fdOut, opt)` 之所有檢查於呼叫當下完成，先於建立資料夾、下載與起分割程式；不通過即 reject 說明字串（只含參數名與規則，不含傳入之值）。相對路徑以呼叫當下之工作目錄固定為絕對路徑。

| 參數 | 接受 | 不通過時之字串 |
|---|---|---|
| `fpIn` | 非空白字串，指向既存之檔案（連結不算） | `invalid fpIn: must be a non-empty string`（或 `… non-blank string`、`… must not contain a NUL character`）；`invalid fpIn: must be an existing file` |
| `strSep` | 非空字串（可為純空白） | `invalid strSep: must be a non-empty string` |
| `fdOut` | 非空白字串，資料夾路徑：尾端分隔字元、`.`、`..` 可用；根以下各段須為合法之 Windows 檔名（尾端非點或空白，不含 `<>:"|?*` 與控制字元，非保留裝置名如 `nul`）；不得為裝置命名空間寫法（`\\.\…`；`\\?\` 起首而非磁碟或 UNC 者，如磁碟區 GUID） | 空值訊息同上；`invalid fdOut: must be a folder path` |
| `fdOut` | 不得為 `fpIn` 或位於 `fpIn` 之下 | `invalid fdOut: must not be fpIn or a path under it` |
| `fdOut` | 不存在（自動建立）或既存之資料夾（指向資料夾之 junction 可用；符號連結因判定跟隨連結而同理，未實測） | `invalid fdOut: must be a folder or not exist` |
| `fdOut` | 既存時須可列舉其內容 | `invalid fdOut: must be a readable folder` |
| `fdOut` | 本次之輸出檔不得覆寫 `fpIn`（見下） | `invalid fdOut: must not be where an output file would overwrite fpIn` |
| `opt.padZero` | 整數或值為整數之數字字串（如 `'3'`、`'3.0'`），0～250（輸出檔名主幹之補零寬度）；非整數、超出範圍或 `opt` 非一般物件者視為未給（不補零） | — |

- **輸出不得毀輸入**：`fdOut` 內已有「檔名為本次輸出命名」（`1.docx`…，`padZero` 為正整數時為依位數補 0 之 `001.docx`…）之項目且**即為 `fpIn`** 時拒收。以檔案身分（裝置與檔案識別碼）判定，故經不同寫法指向同一檔者（大小寫、`.`／`..`、相對路徑、`\\?\`、UNC 管理分享如 `\\localhost\C$\…`、junction、硬連結、8.3 短名）一併判出；檔案符號連結因判定跟隨連結而同理涵蓋（本機無權限建立，未實測）。總份數於分割前未知，故合於命名者即拒（即使份數不足以寫到它）。限制：檔案系統不提供檔案識別碼者無法判定；判定在呼叫當下，其後 `fdOut` 內容之變動不再判。
- **同名覆寫**：`fdOut` 內同名之既存分割檔會被覆寫，其他檔案保留（不清空資料夾）。同名檔為唯讀或正被其他程式開著時，分割回報 `[E_SPLIT_FAILED] …`，該檔不被覆寫，但此前已寫出之份數保留。
- `fdOut` 建立失敗時 reject `Error`，`message` 固定為 `failed to create the output folder`，系統錯誤碼（如 `ENOENT`、`EPERM`）在 `code`。

## Breaking changes

### 入口檢測與輸出保護（下一版）

- 參數檢測之訊息改為固定詞彙、不回顯傳入之值：原 `fpIn[…] does not exist`、`strSep[…] is not an effective string`，現為〈輸入參數〉表列之字串。以字串比對舊訊息者請改。
- `fdOut` 改為入口檢測：原 `''` 時分割檔寫進**工作目錄**並回 `'ok'`、未給時以 `TypeError` 物件 reject；現 `''`、純空白、未給、非字串皆 reject 說明字串。
- 新增拒收：`fdOut` 之任一段為 Windows 會改寫或保留之名稱（原例如 `out.` 時，Node 建立字面之 `out.` 而 Word 寫入既有之 `out`，覆寫其中同名檔）或裝置命名空間寫法；`fdOut` 為 `fpIn` 或其下、既存之非資料夾；`fdOut` 無法列舉。
- 新增拒收：本次之輸出會覆寫 `fpIn`（見〈輸入參數〉）。原行為：`fpIn` 或 `fdOut` 以 UNC 管理分享寫法給時回 `'ok'`，而**輸入檔被分割內容覆寫**（或撞名之那一份遺失）；其他寫法由 Word 拒絕、回 `[E_SPLIT_FAILED]`，但此前之份數已寫出；`fdOut` 內合於命名之 `fpIn` 若超出實際份數，原本可成功，現亦拒收。
- `opt.padZero`：整數字串（如 `'3'`）原本靜默不補零，現補零；超過 250 者（原本整個分割失敗：實測 251 時 Word 回「字串超過 255 個字元」）、`1e20`（原本分割器回報 `Python int too large to convert to C ssize_t`）、`'0x10'` 等視為未給，現照常分割而不補零。`opt` 非一般物件（類別實例、陣列等）者，其 `padZero` 不再讀取。
- `fdOut` 建立失敗原本被忽略（其後以 `[E_SPLIT_FAILED]` 收場），現 reject `Error('failed to create the output folder')`。

### 分割失敗改為 reject（下一版）

- 舊版：`splitDocx.exe` 內部失敗（如輸入非 docx、docx 損毀、Word 無法開啟）時，只在 stdout 印 `error: …` 且離開碼為 0，`WDocxSplit()` 仍 resolve `'ok'`，呼叫端無從得知失敗，也沒有輸出檔。
- 新版：`WDocxSplit()` 依 exe 輸出判定成敗，須有 `success` 行且無 `error:` 行才 resolve `'ok'`；`error:` 行（即使同時有 `success`）、空輸出、未知輸出一律以字串 reject，格式為 `[E_SPLIT_FAILED] 原因`，原因為 exe 輸出之診斷（已依系統字碼頁解碼，不回顯輸入路徑；但 Word 之診斷可能自行含檔名）。
- 其他 reject 型態不變：參數檢測失敗為說明字串；取不到執行檔為 `[錯誤代碼] 原因`；exe 無法執行或離開碼非 0 為 `code[N]:\n…`。
- 下游影響：原本以 `.then` 視為成功之呼叫端，遇上述失敗時改進 `.catch`；需區分失敗種類時以 `err.startsWith('[E_SPLIT_FAILED]')` 判斷。
- 失敗時不產生輸出檔；若分割進行到一半才失敗，失敗前已寫出之檔不會被清除。
- `splitDocx.exe` 本身未重建（離開碼仍恆為 0），判定只靠輸出。

## 外部執行檔

本套件執行時需要下列外部執行檔，不含於 npm 包：

| 檔名 | 用途 | 來源 |
|---|---|---|
| splitDocx.exe | 以 Word 依指定字串分割 docx（僅 Windows） | 本套件 GitHub repo 之 `bin/`（釘選提交） |

- 首次使用到分割功能時自動下載（或預先呼叫本套件匯出之 `ensureBins()`），以 `bin/manifest.json` 所載之 SHA-256 與大小校驗後存於 `<套件根>/bin-cache/`；之後自快取取得（亦校驗）。安裝時不下載。
- 環境變數：
  - `W_BIN_CACHE=<資料夾>`：快取改放 `<資料夾>/w-docx-split/`（套件所在之 `node_modules` 唯讀時使用，多套件可共用同一資料夾）。
  - `W_BIN_MIRROR=<資料夾或 http(s) 網址>`：內網鏡像，先找鏡像再連 GitHub；結構為 `<鏡像>/w-docx-split/<sha256>/splitDocx.exe`。鏡像之檔同樣以清單校驗，不符即不用。
  - `W_BIN_OFFLINE=1`：不連網，只用快取與鏡像；缺檔時錯誤（`E_OFFLINE_MISSING`）之訊息只列缺哪些檔與準備方法（不含 sha256 與路徑）；sha256、大小與應放之完整路徑（`cachePath`、有設鏡像時之 `mirrorPath`）見該錯誤之 `err.missing[]`。
- 離線部署：
  1. 在可連網之電腦設 `W_BIN_CACHE=<空資料夾>`，呼叫本套件之 `ensureBins()` 一次（或使用到分割功能一次）。
  2. 把該資料夾整個帶到內網電腦，設 `W_BIN_MIRROR=<該資料夾>`（全離線時另設 `W_BIN_OFFLINE=1`）。
- 取不到執行檔時，`WDocxSplit()` 以字串 reject，格式為 `[錯誤代碼] 原因`（如 `[E_OFFLINE_MISSING] …`）；離線缺檔之字串只含檔名與固定說明，**不含路徑與 sha256**（字串無結構欄位）。`ensureBins()` 則 reject 帶 `code` 之 Error，離線缺檔（`E_OFFLINE_MISSING`）時其 `err.missing[]` 逐檔載明 `name`、`sha256`、`size`、`cachePath`（應放入快取之完整路徑）、`mirrorPath`（有設鏡像時應放入鏡像之完整路徑，否則為 `null`）、`url` 等；**離線缺檔時之放置位置請自 `err.missing[]` 之 `cachePath`／`mirrorPath` 讀取**（`WDocxSplit()` 收到 `[E_OFFLINE_MISSING]` 字串時，於同環境呼叫 `ensureBins()` 即得）。執行檔取得後分割失敗者見〈Breaking changes〉（`[E_SPLIT_FAILED] 原因`）。
- 舊版之 `src/autoDownloadFiles.mjs` 保留為經 `ensureBins` 之相容層（已標 `@deprecated`），回傳之路徑位於快取而非 `src/`。

```alias
import ensureBins from 'w-docx-split/src/ensureBins.mjs'
//import WDocxSplit from 'w-docx-split'
//亦可用 WDocxSplit.ensureBins()

async function test() {

    //部署前預先取得外部執行檔
    let bins = await ensureBins()
    console.log(bins['splitDocx.exe'])
    // => D:\xxx\node_modules\w-docx-split\bin-cache\<sha256>\splitDocx.exe

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

離線缺檔時，自 `err.missing[]` 讀取應放之位置：

```alias
import ensureBins from 'w-docx-split/src/ensureBins.mjs'

async function test() {

    //W_BIN_OFFLINE=1 且快取與鏡像皆無 splitDocx.exe 時
    try {
        await ensureBins()
    }
    catch (err) {
        if (err.code === 'E_OFFLINE_MISSING') {
            console.log(err.missing)
            // => [ { name: 'splitDocx.exe', sha256: '…', size: …, cachePath: 'D:\\xxx\\…\\<sha256>\\splitDocx.exe', mirrorPath: null, url: '…', … } ]
        }
    }

}
test()
    .catch((err) => {
        console.log('catch', err)
    })
```

## Documentation
To view documentation or get support, visit [docs](https://yuda-lyu.github.io/w-docx-split/global.html).
