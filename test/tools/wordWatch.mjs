import { spawn } from 'child_process'


//wordWatch: 監看本次測試期間新出現之WINWORD是否有可見之視窗(對話框), 停住者結束該行程使測試不致等到時限
//  只看開始之後才出現而命令列含/Automation者, 使用者自己開啟之Word不列入也不結束
//  同一視窗連續可見達msStuck毫秒(預設3000)者視為停住; 只閃過者不計
//  startWordWatch() 於開始監看後resolve為 { take, stop }: take取回至今所列之停住視窗 '<類別>|<標題>' 陣列並清空, stop結束監看
//  腳本經powershell.exe之-EncodedCommand執行, 不寫成檔案(規則帳本 R-AV-1)


let script = `
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
Add-Type -TypeDefinition @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public class WordWatch {
    delegate bool Fun(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(Fun f, IntPtr l);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    public static List<string> List() {
        var r = new List<string>();
        EnumWindows((h, l) => {
            if (IsWindowVisible(h)) {
                uint p; GetWindowThreadProcessId(h, out p);
                var a = new StringBuilder(200); var b = new StringBuilder(200);
                GetClassName(h, a, 200); GetWindowText(h, b, 200);
                r.Add(p + "|" + a + "|" + b);
            }
            return true;
        }, IntPtr.Zero);
        return r;
    }
}
'@
$pre = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$auto = @{}
$since = @{}
[Console]::Out.WriteLine('ready')
while ($true) {
    $ids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $pre -notcontains $_.Id } | ForEach-Object { $_.Id })
    foreach ($id in $ids) {
        if (-not $auto.ContainsKey($id)) {
            $c = (Get-CimInstance Win32_Process -Filter "ProcessId=$id").CommandLine
            if ($c) { $auto[$id] = $c -match '/Automation' }
        }
    }
    $now = [DateTime]::UtcNow
    $cur = @([WordWatch]::List() | Where-Object { $auto[[int]$_.Split('|')[0]] })
    foreach ($k in @($since.Keys)) { if ($cur -notcontains $k) { $since.Remove($k) } }
    foreach ($s in $cur) {
        if (-not $since.ContainsKey($s)) { $since[$s] = $now }
        elseif (($now - $since[$s]).TotalMilliseconds -ge [int]$env:W_WATCH_MS) {
            [Console]::Out.WriteLine('stuck ' + $s.Substring($s.IndexOf('|') + 1))
            Stop-Process -Id ([int]$s.Split('|')[0]) -Force -ErrorAction SilentlyContinue
            $since.Remove($s)
        }
    }
    Start-Sleep -Milliseconds 250
}`


async function startWordWatch(msStuck = 3000) {
    let ch = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')], {
        windowsHide: true,
        stdio: ['ignore', 'pipe', 'ignore'],
        env: { ...process.env, W_WATCH_MS: String(msStuck) },
    })
    let buf = ''
    await new Promise((resolve, reject) => {
        ch.stdout.setEncoding('utf8')
        ch.stdout.on('data', (s) => {
            buf += s
            if (/^ready\r?$/m.test(buf)) {
                resolve()
            }
        })
        ch.on('error', reject)
        ch.on('exit', () => reject(new Error('the watcher of Word windows has exited')))
    })
    return {
        take: () => {
            let ls = buf.split(/\r?\n/).filter((l) => l.startsWith('stuck ')).map((l) => l.slice(6))
            buf = ''
            return ls
        },
        stop: () => {
            ch.kill()
        },
    }
}


export default startWordWatch
