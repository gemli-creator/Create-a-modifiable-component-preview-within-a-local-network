#!/bin/bash
cd "$(dirname "$0")"

echo "检查 Python..."
if ! command -v python3 &> /dev/null; then
  echo "[错误] 没找到 python3，请先安装 Python 3.11 (mac: brew install python / linux: sudo apt install python3)"
  exit 1
fi

echo "安装依赖(首次较慢)..."
python3 -m pip install -r requirements.txt

PORT=5000
if python3 -c "import socket;s=socket.socket();s.connect(('127.0.0.1',5000));s.close()" 2>/dev/null; then
  PORT=5005
  echo "[提示] 5000 被占用，改用 $PORT"
fi

# 等服务器起来再自动开浏览器
(
  for i in $(seq 1 40); do
    if python3 -c "import socket;s=socket.socket();s.connect(('127.0.0.1',$PORT));s.close()" 2>/dev/null; then
      (command -v xdg-open >/dev/null && xdg-open "http://localhost:$PORT") || (command -v open >/dev/null && open "http://localhost:$PORT")
      break
    fi
    sleep 1
  done
) &

echo "启动中，浏览器将自动打开 http://localhost:$PORT"
PORT=$PORT python3 app.py
