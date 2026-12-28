import { open } from 'node:fs/promises';
/** CSV/TSV 解析与序列化(RFC 4180,零依赖) */
/** 序列化为 CSV(CRLF 行尾;含分隔符/引号/换行/首尾空白的字段加引号) */
export function toCsv(rows, delimiter = ',') {
    const lines = rows.map(row => row
        .map(cell => {
        const s = cell === null || cell === undefined ? '' : String(cell);
        const needQuote = s.includes(delimiter) || s.includes('"') || s.includes('\n') || s.includes('\r') || /^\s|\s$/.test(s);
        return needQuote ? '"' + s.replace(/"/g, '""') + '"' : s;
    })
        .join(delimiter));
    return lines.join('\r\n') + '\r\n';
}
// Detect separators on the first physical line without buffering it.
// Positional reads leave the stream at byte 0. These separators are ASCII.
async function sniff(file) {
    const bytes = Buffer.allocUnsafe(8192);
    const counts = [0, 0, 0, 0];
    let pos = 0;
    for (;;) {
        const { bytesRead } = await file.read(bytes, 0, bytes.length, pos);
        if (!bytesRead)
            break;
        let i = 0;
        for (; i < bytesRead && bytes[i] !== 10; i++) {
            switch (bytes[i]) {
                case 44:
                    counts[0]++;
                    break;
                case 9:
                    counts[1]++;
                    break;
                case 59:
                    counts[2]++;
                    break;
                case 124:
                    counts[3]++;
                    break;
            }
        }
        if (i !== bytesRead)
            break;
        pos += bytesRead;
    }
    return [',', '\t', ';', '|'][counts.indexOf(Math.max(...counts))];
}
// Keep only the requested TSV preview. Continue counting logical records
// beyond the preview, including quoted newlines and chunk-split escapes.
export async function readCsvPage(path, separator, offset, limit, maxChars) {
    const file = await open(path, 'r');
    try {
        const delimiter = separator ?? await sniff(file);
        let text = '', totalRows = 0, inQuotes = false, afterQuote = false, nonempty = false;
        function append(ch) {
            if (totalRows >= offset && totalRows < offset + limit && text.length <= maxChars) {
                if (!nonempty && totalRows > offset)
                    text += '\n';
                text += ch;
            }
            nonempty = true;
        }
        for await (const chunk of file.createReadStream({ encoding: 'utf8', autoClose: false })) {
            for (let i = 0; i < chunk.length; i++) {
                const ch = chunk[i];
                if (afterQuote) {
                    afterQuote = false;
                    if (ch === '"') {
                        append(ch);
                        continue;
                    }
                    inQuotes = false;
                }
                if (inQuotes) {
                    if (ch === '"')
                        afterQuote = true;
                    else
                        append(ch);
                }
                else if (ch === '"')
                    inQuotes = true;
                else if (ch === '\n') {
                    if (nonempty)
                        totalRows++;
                    nonempty = false;
                }
                else if (ch !== '\r')
                    append(ch === delimiter ? '\t' : ch);
            }
        }
        if (nonempty)
            totalRows++;
        return { totalRows, text: text.slice(0, maxChars), truncated: text.length > maxChars || totalRows > offset + limit };
    }
    finally {
        await file.close();
    }
}
