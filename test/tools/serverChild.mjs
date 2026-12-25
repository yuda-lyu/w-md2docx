import net from 'net'
import { spawn } from 'child_process'
import { fileURLToPath } from 'url'


//fpChild: 子行程之進入檔, 依本檔位置定位(不依工作目錄)
let fpChild = fileURLToPath(new URL('./rmApiServerChild.mjs', import.meta.url))


/**
 * 以子行程啟動 rmApiServer, 與測試行程分離
 *
 * @param {Object} opt 輸入 rmApiServer 之設定(須可序列化為 JSON); port 給 0 由系統配置, 實際埠號見回傳之 port
 * @returns {Promise} 回傳 Promise, resolve 回傳 { port, stop }, stop 為停止服務並等子行程結束之 async 函數(子行程已結束者直接返回), 子行程未能啟動服務者 reject
 */
function startServerChild(opt) {
    return new Promise((resolve, reject) => {
        let p = spawn(process.execPath, [fpChild], {
            env: { ...process.env, T_OPT: JSON.stringify(opt) },
            windowsHide: true,
            stdio: ['ignore', 'ignore', 'pipe', 'ipc'],
        })
        let errText = ''
        p.stderr.on('data', (b) => {
            errText += b
        })
        let pmExit = new Promise((_resolve) => {
            p.once('exit', _resolve)
        })
        let stop = async () => {
            if (p.connected) {
                p.send('stop', () => {}) //已結束者之送出錯誤交由回呼吸收, 由下列之結束事件判定
            }
            await pmExit
        }
        p.once('error', reject)
        p.once('message', (msg) => {
            if (msg.err) {
                p.disconnect() //子行程於 IPC 中斷時自行結束
                reject(new Error(`the server child failed to start: ${msg.err}`))
                return
            }
            resolve({ port: msg.port, stop })
        })
        pmExit.then((code) => {
            reject(new Error(`the server child exited with ${code} before it was ready: ${errText.slice(-500)}`)) //已 resolve 者此行無作用
        })
    })
}


/**
 * 以原始 socket 送出一個 HTTP/1.1 請求, 請求目標逐字送出(不經用戶端之網址正規化)
 *
 * @param {Integer} port 輸入本機埠號
 * @param {String} method 輸入請求方法
 * @param {String} target 輸入請求目標, 逐字置於請求列
 * @param {Object} [headers={}] 輸入另加之標頭
 * @param {String} [body=''] 輸入請求本體(ASCII), 非空時自帶 content-length
 * @returns {Promise} 回傳 Promise, resolve 回傳 { status, body }, 未得到回應者(連線被拒、中斷或逾 15 秒) status 為 0
 */
function sendRaw(port, method, target, headers = {}, body = '') {
    return new Promise((resolve) => {
        let hs = { host: 'h.test', connection: 'close', ...headers }
        if (body !== '' && hs['content-length'] === undefined) {
            hs['content-length'] = String(Buffer.byteLength(body))
        }
        let text = [`${method} ${target} HTTP/1.1`, ...Object.keys(hs).map((k) => `${k}: ${hs[k]}`), '', body].join('\r\n')
        let chunks = []
        let c = net.connect(port, '127.0.0.1', () => {
            c.write(text)
        })
        c.setTimeout(15000, () => {
            c.destroy()
        })
        c.on('data', (b) => {
            chunks.push(b)
        })
        c.on('error', () => {}) //連線錯誤一律於 close 時以 status 0 呈現
        c.on('close', () => {
            let s = Buffer.concat(chunks).toString('utf8')
            let m = /^HTTP\/1\.1 (\d{3}) /.exec(s)
            let i = s.indexOf('\r\n\r\n')
            resolve({ status: m ? Number(m[1]) : 0, body: i >= 0 ? s.slice(i + 4) : '' })
        })
    })
}


export { startServerChild, sendRaw }
