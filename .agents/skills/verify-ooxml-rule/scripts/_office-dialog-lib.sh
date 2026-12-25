#!/bin/bash
# macOS Microsoft Office（Excel / PowerPoint / Word）重存脚本共用辅助库：
# 1. 打开前预检无既有模态弹窗，避免误操作用户已有文档。
# 2. System Events 模态弹窗检测、原文提取、分类与外层循环安全关闭（处理二段串联弹窗）。
# 3. cmp 字节差异比对（区分相同、不同与比较出错）。

office_classify_dialog_text() {
    local text="$1"
    local lower
    lower=$(printf '%s' "$text" | tr '[:upper:]' '[:lower:]')
    if [[ "$lower" == *"部分内容有问题"* || "$lower" == *"无法读取的内容"* || "$lower" == *"是否恢复"* || "$lower" == *"修复"* || "$lower" == *"repair"* || "$lower" == *"unreadable content"* || "$lower" == *"found a problem"* ]]; then
        echo "repair"
    elif [[ "$lower" == *"输入密码以"* || "$lower" == *"密码保护"* || "$lower" == *"encrypted"* || "$lower" == *"password"* ]]; then
        echo "password"
    elif [[ "$lower" == *"无法打开"* || "$lower" == *"遇到错误"* || "$lower" == *"cannot open"* || "$lower" == *"experienced an error"* || "$lower" == *"corrupt"* || "$lower" == *"损坏"* || "$lower" == *"格式与文件扩展名"* || "$lower" == *"invalid"* ]]; then
        echo "error"
    elif [[ "$lower" == *"恢复"* || "$lower" == *"recover"* ]]; then
        echo "repair"
    else
        echo "prompt"
    fi
}

# 预检目标进程当前是否存在既有模态弹窗/sheet；存在则拒绝自动操作，避免误点用户文档弹窗。
office_require_no_dialogs() {
    local proc_name="$1"
    local check_out
    if ! check_out=$(osascript - "$proc_name" <<'AS'
on run argv
    set procName to item 1 of argv
    tell application "System Events"
        if not (exists process procName) then return "CLEAN"
        tell process procName
            set winList to windows
            repeat with w in winList
                if (count of sheets of w) > 0 then return "EXISTING_DIALOG"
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
                        return "EXISTING_DIALOG"
                    end if
                end if
            end repeat
        end tell
    end tell
    return "CLEAN"
end run
AS
); then
        echo "dialog_status=system_events_error" >&2
        echo "System Events pre-flight check failed for $proc_name; verify Accessibility permissions." >&2
        return 2
    fi
    if [[ "$check_out" != "CLEAN" ]]; then
        echo "dialog_status=preexisting_dialog" >&2
        echo "$proc_name already has an open dialog or sheet; resolve it manually before running roundtrip." >&2
        return 1
    fi
    return 0
}

office_dismiss_one_dialog() {
    local proc_name="$1"
    osascript - "$proc_name" <<'AS'
on run argv
    set procName to item 1 of argv
    set btnPrefixes to {"禁用宏", "Disable Macros", "不更新", "Don't Update", "否", "No", "取消", "Cancel", "忽略", "Ignore", "确定", "OK"}
    tell application "System Events"
        if not (exists process procName) then return "CLEAN"
        tell process procName
            set candidates to {}
            set winList to windows
            repeat with w in winList
                set sheetList to {}
                try
                    set sheetList to sheets of w
                end try
                repeat with s in sheetList
                    set end of candidates to s
                end repeat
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
                        set end of candidates to w
                    end if
                end if
            end repeat

            if (count of candidates) is 0 then return "CLEAN"

            set boxItem to item 1 of candidates
            set textParts to {}
            set allItems to {}
            try
                set allItems to entire contents of boxItem
            end try
            repeat with elemItem in allItems
                set roleVal to ""
                try
                    set roleVal to role of elemItem
                end try
                if roleVal is "AXStaticText" then
                    set txtVal to ""
                    try
                        set txtVal to value of elemItem as text
                    end try
                    if txtVal is not "" then set end of textParts to txtVal
                end if
            end repeat
            set AppleScript's text item delimiters to " | "
            set joinedText to textParts as text
            set AppleScript's text item delimiters to ""

            set btnList to {}
            try
                set btnList to buttons of boxItem
            end try
            set grpList to {}
            try
                set grpList to groups of boxItem
            end try
            repeat with g in grpList
                try
                    set grpBtns to buttons of g
                    repeat with gb in grpBtns
                        set end of btnList to gb
                    end repeat
                end try
            end repeat

            repeat with pfx in btnPrefixes
                set pfxText to pfx as text
                repeat with b in btnList
                    set btitle to ""
                    try
                        set btitle to title of b
                    end try
                    if btitle starts with pfxText then
                        click b
                        return "DISMISSED	" & btitle & "	" & joinedText
                    end if
                end repeat
            end repeat

            return "UNHANDLED	" & joinedText
        end tell
    end tell
end run
AS
}

# 扫描并循环关闭模态弹窗（最多 10 轮），输出 dialog_status/dialog_action/dialog_text 到 stderr。
# 返回码：0 = 至少捕获并处理过弹窗；1 = 无弹窗；2 = System Events 异常或未匹配到安全按钮。
office_sweep_dialogs() {
    local proc_name="$1"
    local found=0
    local pass out dlg_status action text kind
    for pass in 1 2 3 4 5 6 7 8 9 10; do
        if ! out=$(office_dismiss_one_dialog "$proc_name"); then
            echo "dialog_status=system_events_error" >&2
            return 2
        fi
        if [[ "$out" == "CLEAN" ]]; then
            if [[ "$found" -eq 1 ]]; then
                return 0
            fi
            return 1
        fi
        found=1
        dlg_status="${out%%	*}"
        if [[ "$dlg_status" == "DISMISSED" ]]; then
            local rest="${out#*	}"
            action="${rest%%	*}"
            text="${rest#*	}"
            text="${text//$'\n'/ }"
            text="${text//$'\r'/ }"
            kind=$(office_classify_dialog_text "$text")
            echo "dialog_status=$kind" >&2
            echo "dialog_action=$action" >&2
            echo "dialog_text=$text" >&2
            sleep 0.4
        else
            text="${out#*	}"
            text="${text//$'\n'/ }"
            text="${text//$'\r'/ }"
            kind=$(office_classify_dialog_text "$text")
            echo "dialog_status=$kind" >&2
            echo "dialog_action=unhandled" >&2
            echo "dialog_text=$text" >&2
            return 2
        fi
    done
    echo "dialog_status=loop_limit" >&2
    return 2
}

office_compare_roundtrip() {
    local before="$1"
    local after="$2"
    local app_label="$3"
    local cmp_rc=0
    cmp -s "$before" "$after" || cmp_rc=$?
    if [[ "$cmp_rc" -eq 0 ]]; then
        echo "Identical bytes. Verify that $app_label actually rewrote the copy." >&2
        exit 1
    elif [[ "$cmp_rc" -ne 1 ]]; then
        echo "Failed to compare $before and $after (cmp exit $cmp_rc)." >&2
        exit "$cmp_rc"
    fi
}
