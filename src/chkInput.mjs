import fs from 'fs'
import path from 'path'
import chkPath from 'wsemi/src/chkPath.mjs'
import getOptReader from 'wsemi/src/getOptReader.mjs'
import isestr from 'wsemi/src/isestr.mjs'
import isPathInside from 'wsemi/src/isPathInside.mjs'
import fsExists from 'wsemi/src/fsExists.mjs'
import fsIsFile from 'wsemi/src/fsIsFile.mjs'


//chkInput, WDocxSplit之入口檢測(R-INPUT), 內部函數(不入JSDoc): 全部檢查先於任何副作用(建資料夾, 起程式, 下載), 訊息只含參數名與規則, 不含傳入之值
//  失敗回傳{ err: 說明字串 }; 通過回傳{ err: '', fpIn, fdOut, padZero }, 路徑一律於呼叫當下依工作目錄固定為絕對路徑, padZero為轉換後之數值
//  順序: ①fpIn ②strSep ③fdOut之路徑形式 ④fdOut不得為fpIn或其下 ⑤fdOut若已存在須為資料夾 ⑥opt.padZero ⑦本次之輸出檔不得覆寫fpIn
//  寫法同w-docx2pdf之入口檢測, 因輸出為資料夾而不同者: ③以各段判資料夾路徑形式(允許尾端分隔字元與'.', '..'), ⑤跟隨連結判資料夾, ⑦為本套件所特有


//padZeroMax, opt.padZero之上限: padZero為輸出檔名主幹之補零寬度(srcPython/splitDocx.py之str(idx).zfill(padZero)+'.docx'), 超過250時檔名必逾NTFS單一檔名255字元, 不可能寫出
let padZeroMax = 250


//reDevicePath, 解析後之裝置命名空間寫法: '\\.\'起首(含具名管道), 或'\\?\'起首而其後非磁碟('\\?\C:\')亦非UNC('\\?\UNC\')者(如磁碟區GUID)
let reDevicePath = /^\\\\(?:\.\\|\?\\(?!(?:[a-z]:|unc)\\))/i


//isDirFollow, fd(跟隨連結)是否為資料夾: wsemi之fsIsFolder與fsCreateFolder只認實體資料夾, 而fdOut以junction指向他處者本可使用
function isDirFollow(fd) {
    try {
        return fs.statSync(fd).isDirectory()
    }
    catch (err) {
        return false
    }
}


//isFolderPath, fdOutAbs(已path.resolve)是否為可用之資料夾路徑形式: 非裝置命名空間寫法, 根以下各段皆為合法之Windows檔名
//  拒尾端點或空白, 保留裝置名, 含冒號等字元之段(如'out.', 'nul', 'out::$DATA'): Node依字面建立, Word(Win32)卻改寫其名(實測'out.'寫入既有之'out'), 檢查之夾即非寫入之夾
function isFolderPath(fdOutAbs) {
    if (reDevicePath.test(fdOutAbs)) {
        return false
    }
    let segs = fdOutAbs.slice(path.parse(fdOutAbs).root.length).split(path.sep).filter((v) => v !== '')
    return segs.every((v) => chkPath(v, 'fdOut', { segment: true }) === '')
}


//isOutputName, name是否為本次分割可能寫出之檔名: n.docx(n自1起), padZero>0時n依位數補0; 總數分割前未知故不設n之上限(同srcPython/splitDocx.py之isOutputName), 副檔名不分大小寫
function isOutputName(name, padZero) {
    let m = /^([0-9]+)\.docx$/i.exec(name)
    if (m === null) {
        return false
    }
    let n = Number(m[1])
    return n >= 1 && String(n).padStart(padZero, '0') === m[1]
}


//getFileId, 檔案身分(跟隨連結之dev與ino), 取不到(含檔案系統不提供ino)回''; 以bigint取值免ino超出安全整數而失真
function getFileId(fp) {
    try {
        let s = fs.statSync(fp, { bigint: true })
        return s.ino ? `${s.dev}:${s.ino}` : ''
    }
    catch (err) {
        return ''
    }
}


//chkOutputOverInput, 已存在之fdOut內是否有[檔名為本次輸出命名]且[即fpIn]之項目, 有則分割會寫到輸入檔; 回傳說明字串, 無則''
//  以檔案身分比對而非路徑字串: UNC管理分享(\\localhost\C$\...)寫法之同一檔, Word視為另一檔而覆寫(實測), 路徑字串比對擋不到; junction, 8.3短名, 硬連結等同此一併判出
//  fdOut無法列舉者無從判定, 拒收(可寫而不可列舉之資料夾仍會被Word寫入)
function chkOutputOverInput(fpIn, fdOut, padZero) {
    if (!fsExists(fdOut)) {
        return ''
    }
    let names = []
    try {
        names = fs.readdirSync(fdOut)
    }
    catch (err) {
        return 'invalid fdOut: must be a readable folder'
    }
    let id = getFileId(fpIn)
    if (id !== '' && names.some((v) => isOutputName(v, padZero) && getFileId(path.join(fdOut, v)) === id)) {
        return 'invalid fdOut: must not be where an output file would overwrite fpIn'
    }
    return ''
}


function chkInput(fpIn, strSep, fdOut, opt) {

    //①fpIn: 非空路徑且為既存之檔案(fsIsFile只認實體檔案, 連結不算)
    let msg = chkPath(fpIn, 'fpIn', { nonBlank: true })
    if (msg !== '') {
        return { err: msg }
    }
    if (!fsIsFile(fpIn)) {
        return { err: 'invalid fpIn: must be an existing file' }
    }

    //②strSep, 分隔字串可含任何字元(含純空白), 故只要求非空字串
    if (!isestr(strSep)) {
        return { err: 'invalid strSep: must be a non-empty string' }
    }

    //③fdOut: 非空(''經path.resolve即工作目錄, 分割檔會寫進工作目錄)且為資料夾路徑形式
    msg = chkPath(fdOut, 'fdOut', { nonBlank: true })
    if (msg !== '') {
        return { err: msg }
    }

    //固定為絕對路徑
    let fpInAbs = path.resolve(fpIn)
    let fdOutAbs = path.resolve(fdOut)

    if (!isFolderPath(fdOutAbs)) {
        return { err: 'invalid fdOut: must be a folder path' }
    }

    //④fdOut不得為fpIn或其下: 以toNamespacedPath統一\\?\寫法後比對, 大小寫與分隔字元寫法依Windows語意視為同一路徑
    if (isPathInside(path.toNamespacedPath(fpInAbs), path.toNamespacedPath(fdOutAbs), { includeSelf: true, path })) {
        return { err: 'invalid fdOut: must not be fpIn or a path under it' }
    }

    //⑤fdOut若已存在須為資料夾(跟隨連結: 指向資料夾之junction與符號連結可用)
    if (fsExists(fdOutAbs) && !isDirFollow(fdOutAbs)) {
        return { err: 'invalid fdOut: must be a folder or not exist' }
    }

    //⑥opt, padZero為一般執行參數: 非整數或超出範圍者視為未給而不補零; 交exe者一律為轉換後之數值(字串'3'即3)
    let rd = getOptReader('w-docx-split WDocxSplit', opt)
    let padZero = rd.int('padZero', 0, { use: 'count', max: padZeroMax }, `an integer from 0 to ${padZeroMax}`)

    //⑦輸出不得毀輸入, 須知padZero故置於其後
    msg = chkOutputOverInput(fpInAbs, fdOutAbs, padZero)
    if (msg !== '') {
        return { err: msg }
    }

    return { err: '', fpIn: fpInAbs, fdOut: fdOutAbs, padZero }
}


export { isDirFollow }
export default chkInput
