#!/bin/zsh
cd "$(dirname "$0")"

NODE_BIN="/Users/jessiewang/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/bin/node"
if [ ! -x "$NODE_BIN" ]; then
  NODE_BIN="$(command -v node)"
fi

if [ -z "$NODE_BIN" ]; then
  echo "没有找到 Node.js。请先安装 Node.js，或联系我继续处理。"
  read -k 1 "?按任意键退出"
  exit 1
fi

echo "正在启动排班工具 MySQL 同步服务..."
echo "打开地址：http://127.0.0.1:8787"
"$NODE_BIN" mysql_server.js
