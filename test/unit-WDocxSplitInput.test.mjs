import fs from 'fs'
import path from 'path'
import crypto from 'crypto'
import assert from 'assert'
import { pathToFileURL } from 'url'
import { execFileSync } from 'child_process'
import { buildFakePkg } from './tools/fakeSplitter.mjs'


//不需Word之入口檢測與寫出測試(帳本R-INPUT, R-SPLIT-WRITE-01): 以test/tools/fakeSplitter.mjs之替身splitDocx.exe走完整真實流程(經ensureBins取得, 實際起行程與寫出)
//  入口檢測之斷言以四項佐證[先於任何副作用]: reject值為固定訊息(不含傳入之值), 工作夾內容(含是否新建資料夾)不變, 替身執行次數為0, 執行檔快取夾未建立(未走到ensureBins)
//  全部寫入目標皆在工作夾內(含應被拒者: 變異放行時亦只寫在夾具內)
function isWindows() {
    return process.platform === 'win32'
}


let sha = (fp) => crypto.createHash('sha256').update(fs.readFileSync(fp)).digest('hex')


//snapshot, 遞迴列出fd內各項: 相對路徑與型別(檔案附雜湊); 連結不跟隨
let snapshot = (fd, base = fd) => {
    let rs = []
    for (let d of fs.readdirSync(fd, { withFileTypes: true })) {
        let fp = path.join(fd, d.name)
        let rel = path.relative(base, fp)
        if (d.isSymbolicLink()) {
            rs.push(`${rel} <link>`)
        }
        else if (d.isDirectory()) {
            rs.push(`${rel}\\`)
            rs.push(...snapshot(fp, base))
        }
        else {
            rs.push(`${rel} ${sha(fp)}`)
        }
    }
    return rs.sort()
}


//uncOf, 本機路徑之管理分享寫法(\\<host>\C$\...)
let uncOf = (p, host = 'localhost') => `\\\\${host}\\${p[0]}$${p.slice(2)}`


//shortNameOf, 以FileSystemObject取8.3短路徑(輸出UTF-8, 免字碼頁使路徑成亂碼); 取不到回''
let shortNameOf = (fp) => {
    let ps = `[Console]::OutputEncoding=[Text.Encoding]::UTF8; [Console]::Out.Write((New-Object -ComObject Scripting.FileSystemObject).GetFile($env:W_FP).ShortPath)`
    try {
        return execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(ps, 'utf16le').toString('base64')], { encoding: 'utf8', windowsHide: true, env: { ...process.env, W_FP: fp }, stdio: ['ignore', 'pipe', 'ignore'] }).trim()
    }
    catch (err) {
        return ''
    }
}


describe('WDocxSplit input checks and output folder (without Word)', function() {
    this.timeout(60000)

    //check
    if (!isWindows()) {
        return
    }

    let fdt = path.resolve('./test/_tmp/WDocxSplit-input')
    let fdWork = path.join(fdt, 'work') //放輸入與輸出
    let fdIn = path.join(fdWork, 'in')
    let fpIn = path.join(fdIn, 'doc.docx')
    let content = 'user document content'
    let sep = '[systag:sepline]'

    let fake = null
    let WDocxSplit = null
    let keys = ['W_BIN_CACHE', 'W_BIN_MIRROR', 'W_BIN_OFFLINE']
    let saved = {}
    let junctions = []

    let msgForm = 'invalid fdOut: must be a folder path'
    let msgUnder = 'invalid fdOut: must not be fpIn or a path under it'
    let msgOver = 'invalid fdOut: must not be where an output file would overwrite fpIn'

    //call, 呼叫WDocxSplit並回傳{ ok, v }, 不拋錯; cwd有給時只在呼叫當下切換工作目錄(其後立即還原, 驗路徑於呼叫當下固定)
    let call = async (a, b, c, o, cwd = null) => {
        let old = process.cwd()
        if (cwd !== null) {
            process.chdir(cwd)
        }
        let p
        try {
            p = WDocxSplit(a, b, c, o)
        }
        finally {
            process.chdir(old)
        }
        return await p.then((v) => ({ ok: true, v })).catch((e) => ({ ok: false, v: e }))
    }

    //assertRejectedAtEntry, 規格R-INPUT-01: reject固定訊息字串且無任何副作用
    let assertRejectedAtEntry = (r, msg, before, label = '') => {
        assert.strict.equal(r.ok, false, `${label} resolved [${r.v}]`)
        assert.strict.equal(r.v, msg, `${label} ${String(r.v)}`)
        assert.strict.deepStrictEqual(snapshot(fdWork), before, `${label} the work folder was changed`)
        assert.strict.equal(fake.runs().length, 0, `${label} the splitter was started`)
        assert.strict.equal(fs.existsSync(fake.fdCache), false, `${label} the executable was fetched`)
    }

    let mkIn = (fp, text = content) => {
        fs.mkdirSync(path.dirname(fp), { recursive: true })
        fs.writeFileSync(fp, text)
        return fp
    }

    let junction = (target, link) => {
        fs.symlinkSync(target, link, 'junction')
        junctions.push(link)
        return link
    }

    let removeJunctions = () => {
        for (let p of junctions.splice(0)) {
            if (fs.existsSync(p)) {
                fs.rmdirSync(p) //先拆junction再遞迴刪除
            }
        }
    }

    before(async function() {
        fs.rmSync(fdt, { recursive: true, force: true })
        fake = buildFakePkg(fdt)
        for (let k of keys) {
            saved[k] = process.env[k]
            process.env[k] = fake.env[k]
        }
        WDocxSplit = (await import(pathToFileURL(fake.fpModule).href)).default
    })

    after(function() {
        for (let k of keys) {
            if (saved[k] === undefined) {
                delete process.env[k]
            }
            else {
                process.env[k] = saved[k]
            }
        }
        removeJunctions()
        fs.rmSync(fdt, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        try {
            fs.rmdirSync(path.resolve('./test/_tmp')) //尚有其他測試之暫存時非空, 略過
        }
        catch (err) {}
    })

    beforeEach(function() {
        removeJunctions()
        fs.rmSync(fdWork, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        fs.rmSync(fake.fdCache, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 })
        mkIn(fpIn)
        fake.reset()
    })

    describe('argument forms and messages (R-INPUT-01, R-INPUT-03)', function() {

        it('rejects fpIn forms with fixed messages that do not echo the value', async function() {
            let fdOut = path.join(fdWork, 'out')
            let cases = [
                [undefined, 'invalid fpIn: must be a non-empty string'],
                ['', 'invalid fpIn: must be a non-empty string'],
                [123, 'invalid fpIn: must be a non-empty string'],
                ['   ', 'invalid fpIn: must be a non-blank string'],
                ['a\0b', 'invalid fpIn: must not contain a NUL character'],
                [path.join(fdWork, 'SECRET-name.docx'), 'invalid fpIn: must be an existing file'],
                [fdIn, 'invalid fpIn: must be an existing file'],
            ]
            for (let [v, msg] of cases) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(v, sep, fdOut, {}), msg, before, JSON.stringify(v))
            }
        })

        it('rejects a strSep that is not a non-empty string, without echoing it, and still accepts a blank separator', async function() {
            let fdOut = path.join(fdWork, 'out')
            for (let v of [undefined, null, '', 123, ['SECRET-sep']]) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, v, fdOut, {}), 'invalid strSep: must be a non-empty string', before, JSON.stringify(v))
            }
            let r = await call(fpIn, '   ', fdOut, {})
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'])
            assert.strict.equal(fake.runs()[0].strSep, '   ')
        })

        it('rejects an fdOut that is missing, empty or blank instead of writing into the working directory (H6)', async function() {
            let fdCwd = path.join(fdWork, 'cwd')
            fs.mkdirSync(fdCwd)
            let cases = [
                ['', 'invalid fdOut: must be a non-empty string'],
                [undefined, 'invalid fdOut: must be a non-empty string'],
                [null, 'invalid fdOut: must be a non-empty string'],
                [0, 'invalid fdOut: must be a non-empty string'],
                ['   ', 'invalid fdOut: must be a non-blank string'],
                ['　', 'invalid fdOut: must be a non-blank string'],
                ['out\0x', 'invalid fdOut: must not contain a NUL character'],
            ]
            for (let [v, msg] of cases) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, sep, v, { padZero: 3 }, fdCwd), msg, before, JSON.stringify(v))
                assert.strict.deepStrictEqual(fs.readdirSync(fdCwd), [], JSON.stringify(v))
            }
        })

        it('rejects an fdOut that is not a usable folder path (names that Windows rewrites or reserves, device namespaces)', async function() {
            let values = [
                `${fdWork}\\out.`,
                `${fdWork}\\out `,
                `${fdWork}\\a.\\b`,
                `${fdWork}\\nul`,
                `${fdWork}\\CON.d\\x`,
                `${fdWork}\\out::$DATA`,
                `${fdWork}\\o<ut`,
                `\\\\.\\${fdWork}\\dev`,
                '\\\\?\\Volume{00000000-0000-0000-0000-000000000000}\\x',
            ]
            for (let v of values) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, sep, v, {}), msgForm, before, JSON.stringify(v.replace(fdWork, '<work>')))
            }
        })

        it('rejects an fdOut that is fpIn or a path under it', async function() {
            let values = [fpIn, fpIn.toUpperCase(), `${fpIn}\\`, `${fpIn}\\sub`, `\\\\?\\${fpIn}`, path.relative(process.cwd(), fpIn)]
            for (let v of values) {
                let before = snapshot(fdWork)
                assertRejectedAtEntry(await call(fpIn, sep, v, {}), msgUnder, before, JSON.stringify(v))
            }
        })

        it('rejects an fdOut that exists and is not a folder', async function() {
            let fp = mkIn(path.join(fdWork, 'a-file.txt'), 'x')
            let before = snapshot(fdWork)
            assertRejectedAtEntry(await call(fpIn, sep, fp, {}), 'invalid fdOut: must be a folder or not exist', before)
        })

        it('accepts usable folder paths: nested and missing, with a trailing separator, ".", "..", a relative path and a junction to a folder', async function() {
            let fdCwd = path.join(fdWork, 'cwd')
            let fdReal = path.join(fdWork, 'real')
            fs.mkdirSync(path.join(fdCwd, 'inner'), { recursive: true })
            fs.mkdirSync(fdReal)
            let fdJct = junction(fdReal, path.join(fdWork, 'jct'))
            let cases = [
                { fdOut: path.join(fdWork, 'new', 'deep'), expect: path.join(fdWork, 'new', 'deep') },
                { fdOut: `${path.join(fdWork, 'trail')}\\`, expect: path.join(fdWork, 'trail') },
                { fdOut: '.', expect: fdCwd, cwd: fdCwd },
                { fdOut: '..', expect: fdCwd, cwd: path.join(fdCwd, 'inner') },
                { fdOut: 'rel/out', expect: path.join(fdCwd, 'rel', 'out'), cwd: fdCwd },
                { fdOut: fdJct, expect: fdReal },
            ]
            for (let c of cases) {
                fake.reset()
                let r = await call(fpIn, sep, c.fdOut, {}, c.cwd || null)
                assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], `${c.fdOut} ${String(r.v)}`)
                assert.strict.equal(fs.existsSync(path.join(c.expect, '1.docx')), true, c.fdOut)
                assert.strict.equal(fs.existsSync(path.join(c.expect, '2.docx')), true, c.fdOut)
                fs.rmSync(path.join(c.expect, '1.docx'))
                fs.rmSync(path.join(c.expect, '2.docx'))
            }
        })

        it('hands the splitter absolute paths fixed at call time', async function() {
            let fdCwd = path.join(fdWork, 'cwd')
            fs.mkdirSync(fdCwd)
            mkIn(path.join(fdCwd, 'rel.docx'))
            let r = await call('rel.docx', sep, 'out', {}, fdCwd)
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'])
            assert.strict.equal(fake.runs()[0].fpIn, path.join(fdCwd, 'rel.docx'))
            assert.strict.equal(fake.runs()[0].fdOut, path.join(fdCwd, 'out'))
        })

    })

    describe('output files must not overwrite fpIn (R-INPUT-02)', function() {

        //assertOverRejected, 輸出會寫到fpIn之寫法一律於入口拒收, fpIn位元不變
        let assertOverRejected = async (a, c, o, fpReal, label, cwd = null) => {
            let before = snapshot(fdWork)
            let shaIn = sha(fpReal)
            let r = await call(a, sep, c, o, cwd)
            assert.strict.equal(sha(fpReal), shaIn, `${label} fpIn was changed`)
            assertRejectedAtEntry(r, msgOver, before, label)
        }

        it('rejects an fpIn inside fdOut whose name is an output name of this call', async function() {
            let fd = path.join(fdWork, 'split')
            let cases = [
                { name: '002.docx', o: { padZero: 3 } },
                { name: '001.docx', o: { padZero: '3' } }, //字串'3'以轉換後之3判定(交exe者亦為3)
                { name: '2.docx', o: {} },
                { name: '1.docx', o: { padZero: 1 } },
                { name: '100.docx', o: { padZero: 2 } }, //位數超過padZero者不補零: str(100).zfill(2)='100'
                { name: '007.DOCX', o: { padZero: 3 } },
                { name: '1.docx', o: { padZero: 251 } }, //超出範圍視為0: 分割器寫1.docx, 判定亦須以0
                { name: '2.docx', o: { padZero: '0x3' } }, //非整數字串視為0
            ]
            for (let c of cases) {
                fs.rmSync(fd, { recursive: true, force: true })
                let fp = mkIn(path.join(fd, c.name))
                await assertOverRejected(fp, fd, c.o, fp, `${c.name} ${JSON.stringify(c.o)}`)
            }
        })

        it('rejects it through other spellings of fpIn or fdOut (case, relative, "\\\\?\\", junction)', async function() {
            let fd = path.join(fdWork, 'split')
            let fp = mkIn(path.join(fd, '002.docx'))
            let fdJct = junction(fd, path.join(fdWork, 'jct'))
            let o = { padZero: 3 }
            await assertOverRejected(fp, fd.toUpperCase(), o, fp, 'upper case fdOut')
            await assertOverRejected(fp.toUpperCase(), `${fd}\\`, o, fp, 'upper case fpIn')
            await assertOverRejected('002.docx', '.', o, fp, 'relative', fd)
            await assertOverRejected(`\\\\?\\${fp}`, fd, o, fp, 'namespaced fpIn')
            await assertOverRejected(fp, fdJct, o, fp, 'junction fdOut')
            await assertOverRejected(path.join(fdJct, '002.docx'), fd, o, fp, 'junction fpIn')
        })

        it('rejects it when fpIn or fdOut is spelled as a UNC administrative share (Word overwrites fpIn through this alias)', async function() {
            let fd = path.join(fdWork, 'split')
            let fp = mkIn(path.join(fd, '002.docx'))
            if (!fs.existsSync(uncOf(fp))) {
                this.skip() //本機之管理分享不可達(非管理者帳號等)
            }
            let o = { padZero: 3 }
            await assertOverRejected(uncOf(fp), fd, o, fp, 'unc fpIn')
            await assertOverRejected(uncOf(fp, '127.0.0.1'), fd, o, fp, 'unc fpIn by address')
            await assertOverRejected(fp, uncOf(fd), o, fp, 'unc fdOut')
        })

        it('rejects it when fpIn is given by its 8.3 short name', async function() {
            let fd = path.join(fdWork, 'split')
            let fp = mkIn(path.join(fd, '002.docx'))
            let short = path.join(fd, path.basename(shortNameOf(fp) || '002.docx'))
            if (short.toLowerCase() === fp.toLowerCase() || !fs.existsSync(short)) {
                this.skip() //磁碟區未產生8.3短名
            }
            await assertOverRejected(short, fd, { padZero: 3 }, fp, path.basename(short))
        })

        it('rejects it when an output name in fdOut is a hard link to fpIn', async function() {
            let fd = path.join(fdWork, 'split')
            fs.mkdirSync(fd)
            fs.linkSync(fpIn, path.join(fd, '002.docx'))
            await assertOverRejected(fpIn, fd, { padZero: 3 }, fpIn, 'hard link')
        })

        it('splits as before when no output name of this call is fpIn', async function() {
            let fd = path.join(fdWork, 'split')
            let cases = [
                { name: '002.docx', o: {} }, //補零0之輸出為1.docx, 2.docx
                { name: '2.docx', o: { padZero: 3 } },
                { name: '02.docx', o: { padZero: 3 } },
                { name: '0002.docx', o: { padZero: 3 } },
                { name: '000.docx', o: { padZero: 3 } }, //序號自1起
                { name: '2.doc', o: {} },
                { name: '2.docx.bak', o: {} },
                { name: 'a2.docx', o: {} },
            ]
            for (let c of cases) {
                fs.rmSync(fd, { recursive: true, force: true })
                let fp = mkIn(path.join(fd, c.name))
                let r = await call(fp, sep, fd, c.o)
                assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], `${c.name} ${String(r.v)}`)
                assert.strict.equal(fs.readFileSync(fp, 'utf8'), content, c.name)
            }
        })

        it('splits as before when fpIn has an output name but is not in fdOut, and still overwrites other files of the same names', async function() {
            let fd = path.join(fdWork, 'split')
            let fpSub = mkIn(path.join(fd, 'sub', '002.docx'))
            let fpOld = mkIn(path.join(fd, '001.docx'), 'older output')
            let fpKeep = mkIn(path.join(fd, 'keep.txt'), 'keep')
            let r = await call(fpSub, sep, fd, { padZero: 3 })
            assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
            assert.strict.equal(fs.readFileSync(fpSub, 'utf8'), content)
            assert.strict.equal(fs.readFileSync(fpOld, 'utf8'), 'FAKE SPLIT 1')
            assert.strict.equal(fs.readFileSync(fpKeep, 'utf8'), 'keep')
        })

        it('rejects an existing fdOut whose content cannot be listed (it can not be told whether an output would overwrite fpIn)', async function() {
            let fd = path.join(fdWork, 'dropbox')
            fs.mkdirSync(fd)
            let user = `${process.env.USERDOMAIN}\\${process.env.USERNAME}`
            let r = null
            execFileSync('icacls', [fd, '/deny', `${user}:(RD)`], { windowsHide: true, stdio: 'ignore' })
            try {
                assert.throws(() => fs.readdirSync(fd), (err) => err.code === 'EPERM') //前提: 確實無法列舉
                r = await call(fpIn, sep, fd, {})
            }
            finally {
                execFileSync('icacls', [fd, '/remove:d', user], { windowsHide: true, stdio: 'ignore' })
            }
            assert.strict.equal(r.ok, false, `resolved [${r.v}]`)
            assert.strict.equal(r.v, 'invalid fdOut: must be a readable folder')
            assert.strict.deepStrictEqual(fs.readdirSync(fd), [])
            assert.strict.equal(fake.runs().length, 0)
        })

    })

    describe('padZero (R-INPUT-04)', function() {

        it('hands the splitter a converted integer from 0 to 250, and 0 for anything else', async function() {
            let cases = [
                [undefined, 0],
                [3, 3],
                ['3', 3],
                [' 4 ', 4],
                ['3.0', 3],
                [250, 250],
                [251, 0],
                [-1, 0],
                [3.5, 0],
                ['0x10', 0],
                [Infinity, 0],
                [1e20, 0],
                [true, 0],
                [null, 0],
            ]
            for (let [v, expected] of cases) {
                fake.reset()
                let fd = path.join(fdWork, 'pad')
                fs.rmSync(fd, { recursive: true, force: true })
                let r = await call(fpIn, sep, fd, { padZero: v })
                let label = String(v)
                assert.strict.equal(fake.runs().length, 1, `${label} ${String(r.v)}`)
                assert.strict.equal(fake.runs()[0].padZero, expected, label) //型別亦須為數值
                if (expected < 100) {
                    assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], label)
                    assert.strict.equal(fs.existsSync(path.join(fd, `${'1'.padStart(expected, '0')}.docx`)), true, label)
                }
            }
        })

        it('reads padZero only from a plain opt object (anything else is treated as not given)', async function() {
            class Opt {
                constructor() {
                    this.padZero = 3
                }
            }
            for (let o of [undefined, null, new Opt(), Object.create({ padZero: 3 })]) {
                fake.reset()
                let r = await call(fpIn, sep, path.join(fdWork, 'pad'), o)
                assert.strict.deepStrictEqual([r.ok, r.v], [true, 'ok'], String(r.v))
                assert.strict.equal(fake.runs()[0].padZero, 0)
            }
        })

    })

    describe('output folder creation (R-SPLIT-WRITE-01)', function() {

        it('rejects a fixed-message Error with the system code when the folder cannot be created, before the executable is fetched', async function() {
            let fp = mkIn(path.join(fdWork, 'a-file.txt'), 'x')
            let before = snapshot(fdWork)
            let r = await call(fpIn, sep, path.join(fp, 'sub'), {})
            assert.strict.equal(r.ok, false, `resolved [${r.v}]`)
            assert.strict.equal(r.v instanceof Error, true, String(r.v))
            assert.strict.equal(r.v.message, 'failed to create the output folder')
            assert.strict.equal(['ENOTDIR', 'ENOENT'].includes(r.v.code), true, String(r.v.code))
            assert.strict.deepStrictEqual(snapshot(fdWork), before)
            assert.strict.equal(fake.runs().length, 0)
            assert.strict.equal(fs.existsSync(fake.fdCache), false)
        })

    })

})
