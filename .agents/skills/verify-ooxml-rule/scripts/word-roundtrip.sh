#!/bin/bash
# 仅用于自己构造且已检查内容的无宏 .docx 样张。保留重存前后的文件供逐 Part 比较。
set -euo pipefail

script_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
# shellcheck source=_office-dialog-lib.sh
source "$script_dir/_office-dialog-lib.sh"

usage() {
    echo "usage: bash $0 [--no-save] [--timeout <seconds>] <fixture.docx>" >&2
}

no_save=0
timeout_sec="${WORD_ROUNDTRIP_TIMEOUT:-45}"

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
    *.docx|*.DOCX)
        ;;
    *.docm|*.DOCM|*.dotm|*.DOTM)
        echo "macro-enabled documents are rejected for safety: $fixture" >&2
        exit 2
        ;;
    *)
        echo "only .docx fixtures are supported: $fixture" >&2
        usage
        exit 2
        ;;
esac

if ! [[ "$timeout_sec" =~ ^[1-9][0-9]*$ ]]; then
    echo "timeout must be a positive integer (seconds): $timeout_sec" >&2
    exit 2
fi

app_plist="/Applications/Microsoft Word.app/Contents/Info"
short_ver=$(defaults read "$app_plist" CFBundleShortVersionString 2>/dev/null || true)
build_ver=$(defaults read "$app_plist" CFBundleVersion 2>/dev/null || true)

dir=$(mktemp -d /tmp/ooxml-docx-roundtrip.XXXXXXXX)
name="${dir##*/}.docx"
# 首行保持 scratch=<dir> 以兼容调研脚本解析。
echo "scratch=$dir"
if [[ -n "$short_ver" && -n "$build_ver" ]]; then
    echo "word_version=$short_ver ($build_ver)"
elif [[ -n "$short_ver" ]]; then
    echo "word_version=$short_ver"
fi

cp -- "$fixture" "$dir/before.docx"
cp "$dir/before.docx" "$dir/$name"
chmod u+w "$dir/$name"
unzip -tq "$dir/before.docx"

# 由系统把副本交给 Word，避免脚本直接打开时卡在沙盒授权。
open -g -a "Microsoft Word" "$dir/$name"
if ! osascript - "$dir/$name" "$name" "$timeout_sec" "$no_save" <<'AS'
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
                    if wsub is "AXDialog" or wsub is "AXSystemDialog" or wsub is "AXSheet" or wtitle is procName or wtitle contains "警告" or wtitle contains "Alert" or wtitle contains "密码" or wtitle contains "Password" then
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
    set maxPolls to waitSeconds * 5
    set scriptTimeout to waitSeconds + 15
    with timeout of scriptTimeout seconds
        repeat with pollIdx from 1 to maxPolls
            if my hasModalDialog("Microsoft Word") then error "OFFICE_DIALOG_DETECTED"
            set isOpen to false
            tell application "Microsoft Word"
                if exists document fileName then set isOpen to true
            end tell
            if isOpen then exit repeat
            if pollIdx is 15 then
                try
                    tell application "Microsoft Word" to activate
                end try
            end if
            delay 0.2
        end repeat
        tell application "Microsoft Word"
            if not (exists document fileName) then error "Document did not open within " & waitSeconds & "s. Check Word dialogs."
            set targetDoc to document fileName
            set actualHfs to get full name of targetDoc
            set actualPath to POSIX path of actualHfs
            if actualPath is not expectedPath and actualPath is not ("/private" & expectedPath) then error "Document path mismatch: " & actualPath
            set isReadOnly to get read only of targetDoc
            if (not noSave) and isReadOnly then error "Read-only copy"
            set paraCount to count of paragraphs of targetDoc
            log {actualPath, "readOnly=" & isReadOnly, "paragraphs=" & paraCount}
            if not noSave then
                set saved of targetDoc to false
                save targetDoc
            end if
            close targetDoc saving no
        end tell
    end timeout
end run
AS
then
    office_sweep_dialogs "Microsoft Word" || true
    echo "Word automation failed; inspect $dir and check Word for open dialogs or leftover windows." >&2
    exit 1
fi

if [[ "$no_save" -eq 1 ]]; then
    rm -f "$dir/$name"
    echo "Opened without saving; original copy retained at $dir/before.docx"
    exit 0
fi

unzip -tq "$dir/$name"
mv "$dir/$name" "$dir/after.docx"
office_compare_roundtrip "$dir/before.docx" "$dir/after.docx" "Word"
echo "Compare $dir/before.docx and $dir/after.docx"
