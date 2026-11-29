#!/bin/sh
# NS1081 讀卡機：DSM hotplugd 會把空卡槽的 LUN 移除，之後插卡就偵測不到。
# 每 300 秒檢查，LUN 少於 2 個就對該 usb-storage host 補掃（只補缺的，不動已存在的）。
# 間隔 10 秒時 hotplugd 每分鐘寫約 216 行 log，會洗掉只放記憶體的 journal，所以先改 30 秒。
# 2026-11-30 再改 300 秒：每次補掃都會讓 hotplugd 判定成一次拔插（讀卡機發出咔噠聲、
# journal 被洗版），30 秒時一天約 2,880 次。插卡自動匯入不是即時需求，5 分鐘延遲可接受。
VIDPID="2537:1081"
LUNS=2
INTERVAL=300
while :; do
  for d in /sys/bus/usb/devices/*; do
    [ -r "$d/idVendor" ] || continue
    [ "$(cat "$d/idVendor"):$(cat "$d/idProduct")" = "$VIDPID" ] || continue
    for h in "$d"/*:*/host*; do
      [ -d "$h" ] || continue
      n=$(ls -d "$h"/target*/*:*:*:* 2>/dev/null | wc -l)
      [ "$n" -lt "$LUNS" ] && echo '- - -' > "/sys/class/scsi_host/$(basename "$h")/scan"
    done
  done
  sleep "$INTERVAL"
done
