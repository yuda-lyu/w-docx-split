import process from 'process'
import get from 'lodash-es/get.js'
import isestr from 'wsemi/src/isestr.mjs'
import str2b64 from 'wsemi/src/str2b64.mjs'
import execProcess from 'wsemi/src/execProcess.mjs'
import fsCreateFolder from 'wsemi/src/fsCreateFolder.mjs'
import chkFsResult from 'wsemi/src/chkFsResult.mjs'
import chkInput, { isDirFollow } from './chkInput.mjs'
import ensureBins from './ensureBins.mjs'
import judgeSplitOutput from './judgeSplitOutput.mjs'


//fnExe, 切分器名稱(bin/manifest.json之name)
let fnExe = 'splitDocx.exe'


function isWindows() {
    return process.platform === 'win32'
}


/**
 * 依照指定字串分割Docx檔
 *
 * 分割由splitDocx.exe調用本機Microsoft Word(win32com)完成，故須於Windows且已安裝Word之機器執行。splitDocx.exe不含於npm包，首次分割時經ensureBins自GitHub(釘選提交)或環境變數W_BIN_MIRROR之鏡像取得，以bin/manifest.json之SHA-256與大小校驗後存於快取(預設為套件根之bin-cache/，可由W_BIN_CACHE改位置)，之後自快取取得(亦校驗)；環境變數W_BIN_OFFLINE=1時不連網。取得失敗則reject字串，內含錯誤代碼(如E_OFFLINE_MISSING、E_HASH_MISMATCH)與原因，詳見README〈外部執行檔〉
 *
 * @param {String} fpIn 輸入來源Docx檔位置字串，須為非空白之既存檔案(連結不算)
 * @param {String} strSep 輸入內文會提供之分割字串，須為非空字串
 * @param {String} fdOut 輸入分割檔之輸出資料夾路徑字串，須為非空白之資料夾路徑(不存在時自動建立，既存時須為資料夾或指向資料夾之連結)；根以下各段須為合法之Windows檔名(尾端分隔字元與`.`、`..`可用)，不得為`\\.\`等裝置命名空間寫法、不得為fpIn或其下；其內合於本次輸出命名(1.docx…，或依padZero補0之001.docx…)之項目不得即為fpIn，且須可列舉。相對路徑以呼叫當下之工作目錄固定。同名之既存分割檔會被覆寫，其餘檔案保留
 * @param {Object} [opt={}] 輸入設定物件，預設{}
 * @param {Integer} [opt.padZero=0] 輸入是否補0位數整數，例如padZero=3時檔名會變成001.docx，可給整數或值為整數之數字字串(如'3')，範圍0至250，非整數或超出範圍視為未給，預設0
 * @returns {Promise} 回傳Promise，resolve回傳成功訊息'ok'，reject回傳錯誤訊息字串或Error。字串有下列型態：參數檢測失敗為固定說明字串(如`invalid fpIn: must be an existing file`、`invalid fdOut: must be a folder path`，不含傳入之值，於任何建檔與起程式之前回報)；取不到執行檔為`[錯誤代碼] 原因`(如`[E_HASH_MISMATCH] ...`；離線缺檔為`[E_OFFLINE_MISSING] `加檔名與固定說明，字串不帶路徑與sha256，放置位置請呼叫`ensureBins()`自其錯誤之`err.missing[]`(`cachePath`、`mirrorPath`)取得)；splitDocx.exe無法執行或離開碼非0為execProcess之訊息(如`code[N]:\n...`)；splitDocx.exe執行後自報失敗(如輸入非docx、docx損毀、Word無法開啟)為`[E_SPLIT_FAILED] 原因`，原因為exe輸出之診斷(已依系統字碼頁解碼，不回顯輸入路徑，但Word之診斷可能自行含檔名)，此時不會產生輸出檔(分割中途失敗時，失敗前已寫出之檔不會被清除)。splitDocx.exe不論成敗離開碼皆為0，故以其輸出判定成敗：須有`success`行且無`error:`行才resolve，空輸出或未知輸出亦視為失敗。輸出資料夾建立失敗時reject訊息為`failed to create the output folder`之Error(系統錯誤碼在`code`)
 * @example
 *
 * import w from 'wsemi'
 * import WDocxSplit from './src/WDocxSplit.mjs'
 * //import WDocxSplit from 'w-docx-split/src/WDocxSplit.mjs'
 * //import WDocxSplit from 'w-docx-split'
 *
 * async function test() {
 *
 *     let fpIn = `./test/docin.docx`
 *     let strSep = '[systag:sepline]'
 *     let fdOut = `./test/out`
 *     let opt = {
 *         padZero: 3,
 *     }
 *
 *     let r = await WDocxSplit(fpIn, strSep, fdOut, opt)
 *     console.log(r)
 *     // => ok
 *
 *     w.fsDeleteFolder(fdOut)
 *
 * }
 * test()
 *     .catch((err) => {
 *         console.log('catch', err)
 *     })
 *
 */
async function WDocxSplit(fpIn, strSep, fdOut, opt = {}) {
    let errTemp = null

    //isWindows
    if (!isWindows()) {
        return Promise.reject('operating system is not windows')
    }

    //入口檢測(R-INPUT), 全部先於任何副作用; 通過後之fpIn, fdOut為呼叫當下固定之絕對路徑, padZero為轉換後之數值
    let inpChk = chkInput(fpIn, strSep, fdOut, opt)
    if (inpChk.err !== '') {
        return Promise.reject(inpChk.err)
    }
    let { padZero } = inpChk
    fpIn = inpChk.fpIn
    fdOut = inpChk.fdOut

    //fdOut, 已是資料夾(含junction指向者)不呼叫fsCreateFolder(其對junction回error)
    if (!isDirFollow(fdOut)) {
        chkFsResult(fsCreateFolder(fdOut), 'failed to create the output folder')
    }

    //prog, 經ensureBins取得splitDocx.exe(快取命中亦校驗, 未命中則自鏡像或GitHub取得並校驗), 本函數以字串reject, 故將帶code之Error轉為字串
    //  訊息不帶路徑與sha256(規格V20): E_OFFLINE_MISSING時wsemi之訊息指向錯誤物件之missing欄位, 但字串無此欄位, 故改為只含檔名與固定說明(放置位置請呼叫ensureBins()自其err.missing[]之cachePath、mirrorPath取得); 其他錯誤碼沿用wsemi之訊息(其已不帶值與路徑)
    let prog = ''
    let errBin = null
    await ensureBins({ names: fnExe })
        .then((r) => {
            prog = r[fnExe]
        })
        .catch((err) => {
            if (get(err, 'code') === 'E_OFFLINE_MISSING') {
                let names = (Array.isArray(get(err, 'missing')) ? err.missing : []).map((v) => get(v, 'name')).filter((v) => isestr(v))
                if (names.length === 0) {
                    names = [fnExe]
                }
                errBin = `[E_OFFLINE_MISSING] offline: ${names.join(', ')} is not in the cache or the mirror; to get where to place it, call ensureBins() of this package and read the err.missing[] (cachePath, mirrorPath) of its E_OFFLINE_MISSING error`
                return
            }
            errBin = `${isestr(get(err, 'code')) ? `[${err.code}] ` : ''}${isestr(get(err, 'message')) ? err.message : String(err)}`
        })
    if (errBin) {
        return Promise.reject(errBin)
    }
    // console.log('prog', prog)

    //inp
    let inp = {
        fpIn,
        strSep,
        fdOut,
        padZero,
    }
    // console.log('inp', inp)

    //input to b64
    let cInput = JSON.stringify(inp)
    let b64Input = str2b64(cInput)
    // console.log('b64Input', b64Input)

    //execProcess, splitDocx.exe以ANSI字碼頁輸出(中文系統為big5), 故codeCmd給auto使失敗訊息不亂碼
    let output = ''
    await execProcess(prog, b64Input, { codeCmd: 'auto' })
        .then((r) => {
            output = r
        })
        .catch((err) => {
            console.log('execProcess catch', err)
            errTemp = err.toString()
        })

    //check
    if (errTemp) {
        return Promise.reject(errTemp)
    }

    //check, splitDocx.exe內部失敗時只於stdout印出`error: ...`且離開碼為0, execProcess不會reject, 故須依輸出判定
    let j = judgeSplitOutput(output)
    if (!j.ok) {
        return Promise.reject(j.msg)
    }

    return 'ok'
}


//ensureBins, 以靜態屬性提供(不另加具名匯出, 使UMD打包後default匯出形態不變): 供部署前預先取得splitDocx.exe, 見README〈外部執行檔〉
WDocxSplit.ensureBins = ensureBins


export default WDocxSplit
