/** 统一工作簿/工作表名称查找的大小写不敏感归一化键（先小写再大写，与 Unicode 折叠对齐）。 */
export function normalizeName(name: string): string {
    return name.toLowerCase().toUpperCase();
}
