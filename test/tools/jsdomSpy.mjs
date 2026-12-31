import { JSDOM } from 'jsdom'


//withClosedCount: 執行fun期間, 計算經jsdom開啟之視窗數與其中已關閉者, 結束後還原; 回傳{ value, opened, closed }
//why: 未關閉之視窗使連續解析多份文件時記憶體逐份累積, 由結果看不出來
async function withClosedCount(fun) {
    let desc = Object.getOwnPropertyDescriptor(JSDOM.prototype, 'window')
    let wins = new Set()
    let closed = 0
    Object.defineProperty(JSDOM.prototype, 'window', {
        ...desc,
        get() {
            let w = desc.get.call(this)
            if (!wins.has(w)) {
                wins.add(w)
                let close = w.close
                w.close = () => {
                    closed++
                    close.call(w)
                }
            }
            return w
        },
    })
    try {
        let value = await fun()
        return { value, opened: wins.size, closed }
    }
    finally {
        Object.defineProperty(JSDOM.prototype, 'window', desc)
    }
}


export { withClosedCount }
