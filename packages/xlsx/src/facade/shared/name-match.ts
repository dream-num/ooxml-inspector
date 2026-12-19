/** 页签、定义名称、命名样式与表格共用的大小写不敏感查找键。 */
export function normalizeName(name: string): string {
    // 先小写再大写可合并 ẞ/ß/SS 与 Σ/σ/ς。跳过无点 ı（U+0131），避免将它与 I/i 合并。
    const lower = name.toLowerCase();
    return lower.includes('ı')
        ? lower.replace(/[^ı]+/gu, (part) => part.toUpperCase())
        : lower.toUpperCase();
}
