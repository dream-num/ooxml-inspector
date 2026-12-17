#!/bin/bash
# 仅用于自己构造且已检查内容的无宏 .xlsx 样张。保留重存前后的文件供逐 Part 比较。
set -euo pipefail

usage() {
    echo "usage: bash $0 [--no-save] [--timeout <seconds>] <fixture.xlsx>" >&2
}

no_save=0
timeout_sec="${EXCEL_ROUNDTRIP_TIMEOUT:-30}"

while [[ $# -gt 0 ]]; do
    case "$1" in
        --no-save)
            no_save=1
            shift
            ;;
        --timeout)
            if [[ $# -lt 2 ]]; then
                usage
                exit 2
            fi
            timeout_sec="$2"
            shift 2
            ;;
        -h|--help)
            usage
            exit 0
            ;;
        --)
            shift
            break
            ;;
        -*)
            echo "unknown option: $1" >&2
            usage
            exit 2
            ;;
        *)
            break
            ;;
    esac
done

if [[ $# != 1 || ! -f $1 ]]; then
    usage
    exit 2
fi

fixture="$1"
case "$fixture" in
    *.xlsx|*.XLSX)
        ;;
    *.xlsm|*.XLSM|*.xltm|*.XLTM)
        echo "macro-enabled workbooks are rejected for safety: $fixture" >&2
        exit 2
        ;;
    *)
        echo "only .xlsx fixtures are supported: $fixture" >&2
        usage
        exit 2
        ;;
esac

if ! [[ "$timeout_sec" =~ ^[1-9][0-9]*$ ]]; then
    echo "timeout must be a positive integer (seconds): $timeout_sec" >&2
    exit 2
fi

app_plist="/Applications/Microsoft Excel.app/Contents/Info"
short_ver=$(defaults read "$app_plist" CFBundleShortVersionString 2>/dev/null || true)
build_ver=$(defaults read "$app_plist" CFBundleVersion 2>/dev/null || true)

dir=$(mktemp -d /tmp/ooxml-roundtrip.XXXXXXXX)
name="${dir##*/}.xlsx"
# 首行保持 scratch=<dir> 以兼容现有调研脚本解析。
echo "scratch=$dir"
if [[ -n "$short_ver" && -n "$build_ver" ]]; then
    echo "excel_version=$short_ver ($build_ver)"
elif [[ -n "$short_ver" ]]; then
    echo "excel_version=$short_ver"
fi

cp -- "$fixture" "$dir/before.xlsx"
cp "$dir/before.xlsx" "$dir/$name"
chmod u+w "$dir/$name"
unzip -tq "$dir/before.xlsx"

# 由系统把副本交给 Excel，避免脚本直接打开时卡在沙盒授权。
open -g -a "Microsoft Excel" "$dir/$name"
if ! osascript - "$dir/$name" "$name" "$timeout_sec" "$no_save" <<'AS'
on run argv
    set expectedPath to item 1 of argv
    set fileName to item 2 of argv
    set waitSeconds to (item 3 of argv) as integer
    set noSave to ((item 4 of argv) as integer) is 1
    set maxPolls to waitSeconds * 5
    set scriptTimeout to waitSeconds + 15
    with timeout of scriptTimeout seconds
        tell application "Microsoft Excel"
            repeat maxPolls times
                if exists workbook fileName then exit repeat
                delay 0.2
            end repeat
            if not (exists workbook fileName) then error "Workbook did not open within " & waitSeconds & "s. Check Excel dialogs."
            set targetBook to workbook fileName
            set actualPath to full name of targetBook
            if actualPath is not expectedPath and actualPath is not ("/private" & expectedPath) then error "Workbook path mismatch: " & actualPath
            set isReadOnly to read only of targetBook
            if (not noSave) and isReadOnly then error "Read-only copy"
            set excelVersion to get version
            set totalSheets to count of sheets of targetBook
            set worksheetCount to count of worksheets of targetBook
            set chartsheetCount to count of chart sheets of targetBook
            log {excelVersion, actualPath, "readOnly=" & isReadOnly, "sheets=" & totalSheets, "worksheets=" & worksheetCount, "chartsheets=" & chartsheetCount}
            if not noSave then save targetBook
            close targetBook saving no
        end tell
    end timeout
end run
AS
then
    echo "Excel automation failed; inspect $dir and check Excel for open dialogs or leftover windows." >&2
    exit 1
fi

if [[ "$no_save" -eq 1 ]]; then
    rm -f "$dir/$name"
    echo "Opened without saving; original copy retained at $dir/before.xlsx"
    exit 0
fi

unzip -tq "$dir/$name"
mv "$dir/$name" "$dir/after.xlsx"
if cmp -s "$dir/before.xlsx" "$dir/after.xlsx"; then
    echo 'Identical bytes. Verify that Excel actually rewrote the copy.' >&2
    exit 1
fi
echo "Compare $dir/before.xlsx and $dir/after.xlsx"
