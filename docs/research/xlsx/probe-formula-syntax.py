"""在 macOS Microsoft Excel 对象模型中复现公式优先级、消歧与引用偏移实测。

仅依赖 Python 标准库与本机 Microsoft Excel（osascript）；运行后创建临时内存工作簿并
以 saving no 关闭，不修改磁盘文件。运行方式：

    python3 docs/research/xlsx/probe-formula-syntax.py
"""

from __future__ import annotations

import subprocess
import sys


APPLESCRIPT = r'''
on tryFormula(ws, refStr, exprStr)
    tell application "Microsoft Excel"
        try
            set formula of range refStr of ws to exprStr
            set f to get formula of range refStr of ws
            set v to get value of range refStr of ws
            return "OK    " & refStr & " | in=" & exprStr & " | out=" & (f as text) & " | val=" & (v as text)
        on error errMsg number errNum
            return "ERR   " & refStr & " | in=" & exprStr & " | err=" & errNum & ":" & errMsg
        end try
    end tell
end tryFormula

on probeShift(ws, srcRef, dstRef, exprStr)
    tell application "Microsoft Excel"
        try
            set formula of range srcRef of ws to exprStr
            set fSrc to get formula of range srcRef of ws
            copy range (range srcRef of ws) destination (range dstRef of ws)
            set fDst to get formula of range dstRef of ws
            return "SHIFT " & srcRef & "->" & dstRef & " | in=" & exprStr & " | src=" & (fSrc as text) & " | dst=" & (fDst as text)
        on error errMsg number errNum
            return "SERR  " & srcRef & "->" & dstRef & " | in=" & exprStr & " | err=" & errNum & ":" & errMsg
        end try
    end tell
end probeShift

tell application "Microsoft Excel"
    set wb to make new workbook
    set ws1 to worksheet 1 of wb
    set name of ws1 to "Sheet1"
    set ws2 to make new worksheet at end of wb
    set name of ws2 to "Sheet2"
    set ws3 to make new worksheet at end of wb
    set name of ws3 to "Q1's Data"

    set s1 to worksheet "Sheet1" of wb
    set s2 to worksheet "Sheet2" of wb
    set s3 to worksheet "Q1's Data" of wb

    set value of range "A1" of s1 to 1
    set value of range "B1" of s1 to 2
    set value of range "C1" of s1 to 3
    set value of range "D1" of s1 to 4
    set value of range "E1" of s1 to 5
    set value of range "A1" of s2 to 100
    set value of range "B1" of s2 to 200
    set value of range "A1" of s3 to 777

    set results to {}
    set tests to { ¬
        {"A2", "=AREAS((A1:B1,C1:D1 D1:E1))"}, ¬
        {"B2", "=AREAS(((A1:B1,C1:D1) D1:E1))"}, ¬
        {"C2", "=SUM((A1:B1,C1:D1 D1:E1))"}, ¬
        {"D2", "=SUM(((A1:B1,C1:D1) D1:E1))"}, ¬
        {"E2", "=-2^2"}, ¬
        {"F2", "=2^-3"}, ¬
        {"G2", "=-2^-3"}, ¬
        {"H2", "=10%^2"}, ¬
        {"I2", "=-10%^2"}, ¬
        {"J2", "=10%%"}, ¬
        {"K2", "=+A1"}, ¬
        {"L2", "=--5"}, ¬
        {"M2", "=+-5"}, ¬
        {"N2", "=SUM({-1,+2,3})"}, ¬
        {"O2", "={1;2,3}"}, ¬
        {"A3", "=SUM( A1 : B1 )"}, ¬
        {"B3", "=SUM(A1:C1   B1:D1)"}, ¬
        {"C3", "=SUM((A1:C1)  (B1:D1))"}, ¬
        {"D3", "=SUM(A1:B1:C1)"}, ¬
        {"E3", "=SUM(Sheet2!A1:Sheet2!B1)"}, ¬
        {"F3", "=SUM(Sheet1:Sheet2!A1)"}, ¬
        {"G3", "='Q1''s Data'!A1"}, ¬
        {"H3", "=LOG10(100)"}, ¬
        {"I3", "=LOG10"}, ¬
        {"J3", "=XFD1"}, ¬
        {"K3", "=XFE1"}, ¬
        {"L3", "=1e2+1.5E-1+.5+5."}, ¬
        {"M3", "=LET(x,10,x*2)"}, ¬
        {"N3", "=LAMBDA(x,x+1)(5)"}, ¬
        {"O3", "=INDEX(A1:E1,,3)"}, ¬
        {"C5", "=SEQUENCE(3)"}, ¬
        {"D5", "=SUM(C5#)"}, ¬
        {"E5", "=SUM(C5#:D5)"}, ¬
        {"A6", "=#GETTING_DATA"}, ¬
        {"B6", "=#N/A"}, ¬
        {"C6", "=#SPILL!"}, ¬
        {"D6", "=#CALC!"}, ¬
        {"E6", "=#FIELD!"}, ¬
        {"F6", "=#CONNECT!"}, ¬
        {"G6", "=#BLOCKED!"}, ¬
        {"H6", "=#UNKNOWN!"} ¬
    }
    repeat with pair in tests
        set end of results to my tryFormula(s1, item 1 of pair, item 2 of pair)
    end repeat

    set shifts to { ¬
        {"A8", "A9", "=A1+$B1+A$1+$B$1+LOG10(100)+LEN(\"A1\")"}, ¬
        {"B8", "B9", "=SUM(XFD1048576)"}, ¬
        {"C8", "D8", "=SUM(XFD1)"}, ¬
        {"E8", "F8", "=SUM($A$1:XFD1)"}, ¬
        {"N8", "O8", "=SUM(A1:XFD1)"}, ¬
        {"P8", "P9", "=SUM(A1:A1048576)"}, ¬
        {"G8", "G9", "=SUM(Sheet2!XFD1048576)"}, ¬
        {"H8", "I8", "=SUM('Q1''s Data'!XFD1)"}, ¬
        {"J8", "J9", "=SUM(1048575:1048576)"}, ¬
        {"K8", "L8", "=SUM(XFC:XFD)"}, ¬
        {"M8", "M9", "=SUM(Sheet2!1048576:1048576)"}, ¬
        {"C12", "C11", "=A1"}, ¬
        {"D12", "C12", "=A1"}, ¬
        {"E12", "E11", "=SUM(A1:$C$1)"}, ¬
        {"F12", "E12", "=SUM(A1:$C$1)"}, ¬
        {"G12", "G11", "=SUM(1:$5)"}, ¬
        {"I12", "H12", "=SUM(A:$C)"}, ¬
        {"J12", "J11", "=SUM(Sheet2!A1:B2)"}, ¬
        {"K12", "K11", "=SUM(Sheet1:Sheet2!A1)"}, ¬
        {"L12", "L13", "=SUM(A1#)"}, ¬
        {"M12", "M11", "=SUM(A1#)"}, ¬
        {"N12", "N11", "=SUM(A1:INDEX(B:B,1))"}, ¬
        {"O12", "O11", "=SUM(A1:B1:C1)"}, ¬
        {"P12", "P11", "=SUM(A2:B1:C2)"}, ¬
        {"Q12", "Q11", "=SUM(Sheet2!A1:Sheet2!B2)"}, ¬
        {"F16", "F15", "=SUM(A1 B2)"}, ¬
        {"G16", "G15", "=SUM(B2 A1)"}, ¬
        {"H16", "H15", "=SUM(A1:B2 A2:C3)"}, ¬
        {"I16", "I15", "=SUM(1:2:4:5)"}, ¬
        {"J16", "J15", "=SUM(Sheet2!1:2:4:5)"}, ¬
        {"L16", "K16", "=SUM(A:B:D:E)"}, ¬
        {"N16", "M16", "=SUM(Sheet2!A:B:D:E)"} ¬
    }
    repeat with sPair in shifts
        set end of results to my probeShift(s1, item 1 of sPair, item 2 of sPair, item 3 of sPair)
    end repeat

    close wb saving no
    set AppleScript's text item delimiters to linefeed
    return results as text
end tell
'''


def main() -> int:
    proc = subprocess.run(["osascript", "-"], input=APPLESCRIPT, text=True, check=False)
    return proc.returncode


if __name__ == "__main__":
    sys.exit(main())
