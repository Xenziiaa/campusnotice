#!/bin/bash
# 双击即可启动 CampusNotice（macOS）
cd "$(dirname "$0")" || exit 1
echo "正在启动 CampusNotice ..."
/usr/bin/python3 server.py
echo
echo "服务已停止。按回车关闭窗口。"
read -r
