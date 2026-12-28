/** CSV/TSV 解析与序列化(RFC 4180,零依赖) */
/** 序列化为 CSV(CRLF 行尾;含分隔符/引号/换行/首尾空白的字段加引号) */
export declare function toCsv(rows: unknown[][], delimiter?: string): string;
export declare function readCsvPage(path: string, separator: string | undefined, offset: number, limit: number, maxChars: number): Promise<{
    totalRows: number;
    text: string;
    truncated: boolean;
}>;
