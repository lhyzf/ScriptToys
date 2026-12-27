#!/bin/sh
cd "$(dirname "$0")" || exit 1
echo "定时任务已启动，将在每天 18:00 执行 Task.sh"
echo "当前时间: $(date '+%Y-%m-%d %H:%M:%S')"
last_run=""
while true; do
    now=$(date '+%Y-%m-%d %H:%M')
    if [ "${now#* }" = "18:00" ] && [ "$now" != "$last_run" ]; then
        last_run=$now
        echo "$now - 开始执行 Task.sh"
        /bin/sh ./Task.sh || echo "Task.sh 执行失败" >&2
    fi
    sleep 1
done
