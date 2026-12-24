import rmApiServer from '../../src/rmApiServer.mjs'


//rmApiServerChild: 供 test/tools/serverChild.mjs 起之子行程, 以環境變數 T_OPT(JSON)之設定啟動 rmApiServer
//  啟動後以 IPC 送出 { port }(實際埠號), 失敗則送出 { err }; 收到 'stop' 即停止服務並結束; 父行程不在(IPC 中斷)時亦結束, 不留孤兒
async function main() {
    let srv = null
    process.on('disconnect', () => {
        process.exit(0)
    })
    process.on('message', async (msg) => {
        if (msg === 'stop' && srv) {
            await srv.stop()
            process.exit(0)
        }
    })
    try {
        srv = await rmApiServer(JSON.parse(process.env.T_OPT))
        process.send({ port: srv.server.info.port })
    }
    catch (err) {
        process.send({ err: String(err && err.message) })
    }
}


main()
