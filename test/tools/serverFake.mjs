import path from 'path'
import runWithFakeHtml2docx from './fakeHtml2docx.mjs'


//urlSrc: 被測之 src, 依本檔位置定位(不依工作目錄)
let urlSrc = new URL('../../src/', import.meta.url).href


//childMain: 於子程序內執行(以原始碼文字傳入, 不可引用本檔之變數), 備妥 ctx 後執行 body, 並以 '@@RESULT@@' 輸出其回傳值
//  輸出後立即結束行程, 所起之服務隨之結束, 尚在佇列內者不會再執行
async function childMain(body) {
    let fs = (await import('node:fs')).default
    let path = (await import('node:path')).default
    let load = (fn) => import(new URL(fn, process.env.T_SRC).href)
    let utils = await load('utils.mjs')
    let { default: rmApiServer } = await load('rmApiServer.mjs')
    let dirWork = process.env.T_WORK

    //plain: Error 經 JSON.stringify 只得 {}, undefined 於陣列內成為 null, 故先換成可辨認之值
    let plain = (v) => {
        if (v instanceof Error) {
            return { isErr: true, message: v.message, stack: v.stack }
        }
        if (v !== null && typeof v === 'object' && v.err instanceof Error) {
            return { ...v, err: plain(v.err) } //logDetail為true時關卡所輸出之摘要, 原錯誤在其err
        }
        return v === undefined ? '(undefined)' : v
    }

    //logs: 主控台輸出, 每則為 [方法, ...引數]
    let logs = []
    for (let k of ['error', 'warn', 'log']) {
        console[k] = (...a) => {
            logs.push([k, ...a.map(plain)])
        }
    }

    let sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

    //waitFor: 輪詢至 cond 成立, 逾 60 秒即拋錯(不使測試懸置)
    let waitFor = async (cond, name) => {
        let msEnd = Date.now() + 60000
        while (!(await cond())) {
            if (Date.now() > msEnd) {
                throw new Error(`timeout waiting for ${name}`)
            }
            await sleep(10)
        }
    }

    //hold: 占住 Word 佇列, 直到呼叫所回傳之函數
    let hold = async () => {
        let release = null
        let pm = utils.runExclusive(() => new Promise((resolve) => {
            release = resolve
        }))
        await waitFor(() => release !== null, 'the queue to be held')
        return () => {
            release()
            return pm
        }
    }

    //waitQueue: 等到 Word 佇列(整個行程, 含占住者)恰有 n 件; 不起子程序, 故機器忙碌時亦不錯過等候之時限
    let waitQueue = (n) => waitFor(() => utils.getQueueSize() === n, `queue ${n}`)

    //start: 啟動服務(埠由系統配置)並清掉啟動時之輸出; post、get 回傳 { status, body }
    let start = async (opt = {}) => {
        let srv = await rmApiServer({ port: 0, host: '127.0.0.1', dirWork, ...opt })
        logs.length = 0
        let url = `http://127.0.0.1:${srv.server.info.port}`
        let headers = opt.token ? { 'x-api-token': opt.token } : {}
        let read = async (pm) => {
            let res = await pm
            return { status: res.status, body: await res.json() }
        }
        return {
            srv,
            url,
            post: (data, o = {}) => read(fetch(`${url}/api/convert`, { method: 'POST', headers: { 'content-type': 'application/json', ...headers }, body: JSON.stringify(data), ...o })),
            get: (p) => read(fetch(`${url}${p}`, { headers })),
            waitPending: (n) => waitFor(async () => (await srv.getState()).pending === n, `pending ${n}`),
        }
    }

    //lsWork: 工作夾內之名稱以 prefix 開頭者
    let lsWork = (prefix) => fs.readdirSync(dirWork).filter((v) => v.startsWith(prefix))

    let r = await body({ fs, path, load, utils, dirWork, plain, logs, sleep, waitFor, waitQueue, hold, start, lsWork, params: JSON.parse(process.env.T_PARAMS) })
    process.stdout.write('@@RESULT@@' + JSON.stringify(r), () => {
        process.exit(0)
    })
}


/**
 * 於子程序內以假轉檔器執行一段使用轉檔服務之程式, 任何情形皆不啟動 Word
 *
 * @param {Function} body 輸入 async 函數, 收 ctx(見 childMain), 回傳可序列化之結果; 以原始碼文字送入子程序, 不可引用外部變數, 所需之值由 opt.params 給
 * @param {Object} opt 輸入設定物件
 * @param {String} opt.dirWork 輸入服務之工作資料夾
 * @param {*} [opt.params=null] 輸入交予 body 之值(ctx.params), 須可序列化
 * @param {Object} [opt.env={}] 輸入另加之環境變數
 * @param {Integer} [opt.timeout=170000] 輸入子程序之時限毫秒, 逾時即結束該子程序並拋錯(請求永無回覆者以此現形)
 * @returns {*} 回傳 body 之結果; 其餘設定(fpDocx、reject、size、fakeToc)同 runWithFakeHtml2docx
 */
function runServerWithFake(body, opt) {
    let { dirWork, params = null, env = {}, timeout = 170000, ...rest } = opt
    return runWithFakeHtml2docx(`await (${childMain.toString()})(${body.toString()})`, {
        ...rest,
        timeout,
        env: {
            ...env,
            T_SRC: urlSrc,
            T_WORK: path.resolve(dirWork),
            T_PARAMS: JSON.stringify(params),
        },
    })
}


export default runServerWithFake
