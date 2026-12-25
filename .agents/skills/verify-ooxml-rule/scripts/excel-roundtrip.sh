#!/bin/bash
# 仅用于自己构造且已检查内容的无宏 .xlsx 样张。保留重存前后的文件供逐 Part 比较。
set -euo pipefail

_dialog_lib=""
if [[ -n "${OFFICE_DIALOG_LIB:-}" && -f "${OFFICE_DIALOG_LIB}" ]]; then
    _dialog_lib="${OFFICE_DIALOG_LIB}"
elif [[ -n "${BASH_SOURCE[0]:-}" && -f "$(dirname -- "${BASH_SOURCE[0]}")/_office-dialog-lib.sh" ]]; then
    _dialog_lib="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)/_office-dialog-lib.sh"
fi
if [[ -z "$_dialog_lib" ]]; then
    echo "missing _office-dialog-lib.sh; keep it alongside this script or set OFFICE_DIALOG_LIB" >&2
    exit 2
fi
# shellcheck source=_office-dialog-lib.sh
source "$_dialog_lib"

usage() {
    echo "usage: bash $0 [--no-save] [--probe-dialogs] [--timeout <seconds>] <fixture.xlsx>" >&2
}

no_save=0
probe_dialogs=0
timeout_sec="${EXCEL_ROUNDTRIP_TIMEOUT:-30}"

while [[ $# -gt 0 ]]; do
    case "$1" in
        --no-save)
            no_save=1
            shift
            ;;
        --probe-dialogs)
            probe_dialogs=1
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

# 打开前确认 Excel 无既有弹窗，避免后续误操作用户已有文档。
office_require_no_dialogs "Microsoft Excel"

# 默认后台打开（不抢焦点、不激活无文档窗口）；仅在显式 --probe-dialogs 探测预期弹窗样本时前台打开。
if [[ "$probe_dialogs" -eq 1 ]]; then
    open -a "Microsoft Excel" "$dir/$name"
else
    open -g -a "Microsoft Excel" "$dir/$name"
fi
if ! as_err=$(osascript - "$dir/$name" "$name" "$timeout_sec" "$no_save" 2>&1 <<'AS'
on hasModalDialog(procName)
    tell application "System Events"
        if not (exists process procName) then return false
        tell process procName
            set winList to {}
            try
                set winList to windows
            end try
            repeat with w in winList
                try
                    if (count of sheets of w) > 0 then return true
                end try
                set wsub to ""
                set wtitle to ""
                try
                    set wsub to value of attribute "AXSubrole" of w
                end try
                try
                    set wtitle to name of w
                end try
                if wsub is not "AXStandardWindow" then
                    set isMainChrome to false
                    try
                        if (count of toolbars of w) > 0 then set isMainChrome to true
                    end try
                    try
                        if (count of splitter groups of w) > 0 then set isMainChrome to true
                    end try
                    if (not isMainChrome) and (wsub is "AXDialog" or wsub is "AXSystemDialog" or wsub is "AXSheet" or wtitle is procName or wtitle contains "警告" or wtitle contains "Alert" or wtitle contains "密码" or wtitle contains "Password") then
                        return true
                    end if
                end if
            end repeat
        end tell
    end tell
    return false
end hasModalDialog

on run argv
    set expectedPath to item 1 of argv
    set fileName to item 2 of argv
    set waitSeconds to (item 3 of argv) as integer
    set noSave to ((item 4 of argv) as integer) is 1
    set startTime to current date
    set isOpen to false
    set scriptTimeout to waitSeconds + 15
    with timeout of scriptTimeout seconds
        repeat
            if my hasModalDialog("Microsoft Excel") then error "OFFICE_DIALOG_DETECTED"
            try
                with timeout of 2 seconds
                    tell application "Microsoft Excel"
                        if exists workbook fileName then set isOpen to true
                    end tell
                end timeout
            on error errMsg number errNum
                if errNum is not -1712 then error errMsg number errNum
            end try
            if isOpen then exit repeat
            if my hasModalDialog("Microsoft Excel") then error "OFFICE_DIALOG_DETECTED"
            set elapsedSec to (current date) - startTime
            if elapsedSec >= waitSeconds then exit repeat
            delay 0.2
        end repeat
        if not isOpen then error "OFFICE_OPEN_TIMEOUT: Workbook did not open within " & waitSeconds & "s."
        tell application "Microsoft Excel"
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
); then
    echo "$as_err" >&2
    if [[ "$as_err" == *"OFFICE_DIALOG_DETECTED"* || "$as_err" == *"OFFICE_OPEN_TIMEOUT"* ]]; then
        office_sweep_dialogs "Microsoft Excel" || true
    fi
    echo "Excel automation failed; inspect $dir and check Excel for open dialogs or leftover windows." >&2
    exit 1
fi
if [[ -n "$as_err" ]]; then
    echo "$as_err" >&2
fi

if [[ "$no_save" -eq 1 ]]; then
    rm -f "$dir/$name"
    echo "Opened without saving; original copy retained at $dir/before.xlsx"
    exit 0
fi

unzip -tq "$dir/$name"
mv "$dir/$name" "$dir/after.xlsx"
office_compare_roundtrip "$dir/before.xlsx" "$dir/after.xlsx" "Excel"
echo "Compare $dir/before.xlsx and $dir/after.xlsx"
