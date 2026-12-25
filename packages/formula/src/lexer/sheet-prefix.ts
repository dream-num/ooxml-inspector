import { FormulaError } from '../primitives/errors.js';
import type { TextRange } from '../primitives/errors.js';

/**
 * 工作表 / 3D / 外部工作簿前缀。
 * @public
 */
export interface SheetPrefix {
    /** 外部工作簿标识（如 `[1]` 中的 `'1'`）或已解码的 Windows 完整路径，本地引用为 `undefined`。 */
    readonly workbook: string | undefined;
    /** 起始工作表名（已解码 `''` → `'`），工作簿级前缀时为 `undefined`。 */
    readonly sheet: string | undefined;
    /** 3D 工作表范围的结束表名（已解码 `''` → `'`），非 3D 引用时为 `undefined`。 */
    readonly endSheet: string | undefined;
    /** 原文是否以单引号包裹。 */
    readonly quoted: boolean;
}

const FORBIDDEN_SHEET_CHARS = /[\\/?*[\]]/;

function invalidSheetPrefix(message: string, range: TextRange): never {
    throw new FormulaError('INVALID_SHEET_PREFIX', message, range);
}

function decodeQuotedContent(quotedBody: string, range: TextRange): string {
    let out = '';
    let i = 0;
    while (i < quotedBody.length) {
        const ch = quotedBody[i];
        if (ch === "'") {
            if (quotedBody[i + 1] !== "'") {
                invalidSheetPrefix('Unescaped single quote in quoted sheet prefix', range);
            }
            out += "'";
            i += 2;
        } else {
            out += ch;
            i += 1;
        }
    }
    return out;
}

function validateSheetName(name: string, range: TextRange): void {
    if (name.length === 0) {
        invalidSheetPrefix('Sheet name in prefix cannot be empty', range);
    }
    if (FORBIDDEN_SHEET_CHARS.test(name)) {
        invalidSheetPrefix(`Invalid character in sheet name: "${name}"`, range);
    }
}

/** 分离盘符路径中的工作簿与可选表名，避免将盘符冒号解析为三维范围。 */
function splitWorkbookPath(
    body: string,
    range: TextRange,
): { workbook: string; sheetPart: string } {
    const fileStart = body.lastIndexOf('\\') + 1;
    const directory = body.slice(0, fileStart);
    let file = body.slice(fileStart);
    let sheetPart = '';
    if (file.startsWith('[')) {
        const close = file.indexOf(']');
        if (close === -1 || close === file.length - 1) {
            invalidSheetPrefix('Expected "[workbook]sheet" in external workbook path', range);
        }
        sheetPart = file.slice(close + 1);
        file = file.slice(1, close);
    }

    const workbook = directory + file;
    if (
        !/^.+\.xls[xmb]?$/i.test(file) ||
        workbook.includes('\\\\') ||
        /[/:*?"<>|[\]\p{Cc}]/u.test(workbook.slice(2))
    ) {
        invalidSheetPrefix(`Invalid external workbook path: "${body}"`, range);
    }
    return { workbook, sheetPart };
}

/**
 * 解析包含尾随 `!` 的工作表 / 3D / 外部工作簿前缀。
 * 支持 `Sheet1!`、`'Q1''s Data'!`、`Sheet1:Sheet3!`、`[1]Sheet1!`、`[1]Sheet1:Sheet3!`、
 * `'[1]Sheet 1:Sheet 3'!`、工作簿级前缀 `[1]!` / `'[1]'!` 与带单引号的 Windows 盘符路径。
 */
export function parseSheetPrefix(raw: string, baseOffset = 0): SheetPrefix {
    const range: TextRange = { start: baseOffset, end: baseOffset + raw.length };
    if (raw.length < 2 || !raw.endsWith('!')) {
        invalidSheetPrefix(`Sheet prefix must end with "!": "${raw}"`, range);
    }

    const withoutBang = raw.slice(0, -1);
    let quoted = false;
    let body: string;

    if (withoutBang.startsWith("'")) {
        if (withoutBang.length < 2 || !withoutBang.endsWith("'")) {
            invalidSheetPrefix(`Quoted sheet prefix is missing closing quote: "${raw}"`, range);
        }
        quoted = true;
        body = decodeQuotedContent(withoutBang.slice(1, -1), range);
    } else {
        if (withoutBang.includes("'")) {
            invalidSheetPrefix(`Unexpected single quote in unquoted sheet prefix: "${raw}"`, range);
        }
        body = withoutBang;
    }

    if (body.length === 0) {
        invalidSheetPrefix(`Empty sheet prefix: "${raw}"`, range);
    }

    let workbook: string | undefined;
    let sheetPart = body;

    if (quoted && /^[A-Za-z]:\\/.test(body)) {
        ({ workbook, sheetPart } = splitWorkbookPath(body, range));
    } else if (body.startsWith('[')) {
        const closeIdx = body.indexOf(']');
        if (closeIdx === -1) {
            invalidSheetPrefix(`Unclosed external workbook bracket in prefix: "${raw}"`, range);
        }
        const wb = body.slice(1, closeIdx);
        if (wb.length === 0 || wb.includes('[')) {
            invalidSheetPrefix(`Invalid external workbook specifier in prefix: "${raw}"`, range);
        }
        workbook = wb;
        sheetPart = body.slice(closeIdx + 1);
    }

    if (sheetPart.length === 0) {
        if (workbook === undefined) {
            invalidSheetPrefix(`Missing sheet name in prefix: "${raw}"`, range);
        }
        return {
            workbook,
            sheet: undefined,
            endSheet: undefined,
            quoted,
        };
    }

    const firstColon = sheetPart.indexOf(':');
    if (firstColon === -1) {
        validateSheetName(sheetPart, range);
        return {
            workbook,
            sheet: sheetPart,
            endSheet: undefined,
            quoted,
        };
    }

    if (sheetPart.indexOf(':', firstColon + 1) !== -1) {
        invalidSheetPrefix(`Multiple ":" separators in 3D sheet prefix: "${raw}"`, range);
    }

    const startSheet = sheetPart.slice(0, firstColon);
    const endSheet = sheetPart.slice(firstColon + 1);
    validateSheetName(startSheet, range);
    validateSheetName(endSheet, range);

    return {
        workbook,
        sheet: startSheet,
        endSheet,
        quoted,
    };
}
