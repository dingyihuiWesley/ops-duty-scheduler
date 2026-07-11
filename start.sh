#!/bin/bash
# 运营值班排班工具 - 启动脚本
export $(cat /home/ubuntu/projects/ops-duty-scheduler/files-mentioned-by-the-user-docx/.env | xargs)
cd /home/ubuntu/projects/ops-duty-scheduler/files-mentioned-by-the-user-docx
exec node mysql_server.js
