#!/bin/bash
# 一键启动「网站数据核对」本地网页（仅限本机，不对外联网服务）
# 双击本文件即可：自动启动本地服务并打开浏览器；服务已在运行时直接打开页面。
cd "$(dirname "$0")" || exit 1
URL="http://127.0.0.1:4173/"

if curl -s -o /dev/null -m 1 "$URL"; then
  echo "服务已在运行，直接打开浏览器：$URL"
  open "$URL"
  exit 0
fi

echo "正在启动本地服务（日志见 server.log）……"
nohup python3 app_server.py > server.log 2>&1 &
for _ in $(seq 1 20); do
  sleep 0.5
  if curl -s -o /dev/null -m 1 "$URL"; then
    echo "服务已启动：$URL"
    open "$URL"
    exit 0
  fi
done

echo "启动失败，server.log 最后 20 行如下："
tail -20 server.log
exit 1
