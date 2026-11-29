#!/bin/sh
# 安裝或更新 systemd 服務（以 root 執行）。
set -eu
APP=/volume1/docker/image-classification
HERE=$(cd "$(dirname "$0")" && pwd)
mkdir -p "$APP/bin" "$APP/logs"
[ -f "$APP/sd-import.ini" ] || cp "$HERE/sd-import.ini.example" "$APP/sd-import.ini"
cp "$HERE/sd-import.service" /etc/systemd/system/sd-import.service
# 讀卡機空卡槽 LUN 補掃（沒接 NS1081 時只是空轉）
tr -d '\r' < "$HERE/usb-rescan.sh" > "$APP/usb-rescan.sh"
cp "$HERE/sd-rescan.service" /etc/systemd/system/sd-rescan.service
systemctl daemon-reload
systemctl enable sd-import.service sd-rescan.service
systemctl restart sd-import.service sd-rescan.service
systemctl --no-pager status sd-import.service | head -5
systemctl --no-pager status sd-rescan.service | head -3
