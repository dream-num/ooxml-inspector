#!/bin/bash
# 仅用于自己构造且已检查内容的无宏 .docx 样张。保留重存前后的文件供逐 Part 比较。
set -euo pipefail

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
on run argv
    set expectedPath to item 1 of argv
    set fileName to item 2 of argv
    set waitSeconds to (item 3 of argv) as integer
    set noSave to ((item 4 of argv) as integer) is 1
    set maxPolls to waitSeconds * 5
    set scriptTimeout to waitSeconds + 15
    with timeout of scriptTimeout seconds
        tell application "Microsoft Word"
            repeat maxPolls times
                if exists document fileName then exit repeat
                delay 0.2
            end repeat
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
cmp_rc=0
cmp -s "$dir/before.docx" "$dir/after.docx" || cmp_rc=$?
if [[ "$cmp_rc" -eq 0 ]]; then
    echo 'Identical bytes. Verify that Word actually rewrote the copy.' >&2
    exit 1
elif [[ "$cmp_rc" -ne 1 ]]; then
    echo "Failed to compare before.docx and after.docx (cmp exit $cmp_rc)." >&2
    exit "$cmp_rc"
fi
echo "Compare $dir/before.docx and $dir/after.docx"
