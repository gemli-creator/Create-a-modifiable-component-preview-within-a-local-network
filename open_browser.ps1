# 等待本地服务器端口就绪后，自动打开默认浏览器
$port = $args[0]
if (-not $port) { $port = 5000 }
for ($i = 0; $i -lt 40; $i++) {
    try {
        $c = New-Object System.Net.Sockets.TcpClient('127.0.0.1', $port)
        $c.Close()
        Start-Process "http://localhost:$port"
        exit 0
    } catch {
        Start-Sleep -Seconds 1
    }
}
