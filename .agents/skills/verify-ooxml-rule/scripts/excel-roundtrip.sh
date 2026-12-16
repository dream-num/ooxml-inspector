#!/bin/bash
# 仅用于自己构造且已检查内容的 .xlsx 样张。保留重存前后的文件供逐 Part 比较。
set -euo pipefail

if [[ $# != 1 || $1 != *.xlsx || ! -f $1 ]]; then
    echo "usage: bash $0 fixture.xlsx" >&2
    exit 2
fi

dir=$(mktemp -d /tmp/ooxml-roundtrip.XXXXXXXX)
name="${dir##*/}.xlsx"
echo "scratch=$dir"
cp -- "$1" "$dir/before.xlsx"
cp "$dir/before.xlsx" "$dir/$name"
chmod u+w "$dir/$name"
unzip -tq "$dir/before.xlsx"
# 由系统把副本交给 Excel，避免脚本直接打开时卡在沙盒授权。
open -g -a "Microsoft Excel" "$dir/$name"
osascript - "$dir/$name" "$name" <<'AS'
on run argv
    set expectedPath to item 1 of argv
    set fileName to item 2 of argv
    with timeout of 15 seconds
        tell application "Microsoft Excel"
            repeat 60 times
                if exists workbook fileName then exit repeat
                delay 0.2
            end repeat
            if not (exists workbook fileName) then error "Workbook did not open. Check Excel dialogs."
            set targetBook to workbook fileName
            set actualPath to full name of targetBook
            if actualPath is not expectedPath and actualPath is not ("/private" & expectedPath) then error "Workbook path mismatch"
            if read only of targetBook then error "Read-only copy"
            set excelVersion to get version
            log {excelVersion, actualPath, count of worksheets of targetBook}
            save targetBook
            close targetBook saving no
        end tell
    end timeout
end run
AS
unzip -tq "$dir/$name"
mv "$dir/$name" "$dir/after.xlsx"
if cmp -s "$dir/before.xlsx" "$dir/after.xlsx"; then
    echo 'Identical bytes. Verify that Excel actually rewrote the copy.' >&2
    exit 1
fi
echo "Compare $dir/before.xlsx and $dir/after.xlsx"
