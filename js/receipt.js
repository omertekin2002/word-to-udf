/**
 * Conversion receipt: the notes on a conversion as a plain-text file the user saves and hands on,
 * for example from the staff member who converts to the lawyer who signs. It is built and saved in
 * the browser, like the .udf: nothing leaves the page.
 *
 * The notes come from noteGroups() in js/app.js, the same model the page lists them from, and the
 * checks for the UYAP editor are the list the page shows (editorChecks() in js/editor-checks.js),
 * so the receipt and the screen say the same thing. The text is written in the page's current language.
 */

// Windows Notepad's line ending, so the receipt reads as lines there too
const RECEIPT_EOL = '\r\n';
// A UTF-8 byte order mark, so Notepad reads the Turkish letters as UTF-8
const RECEIPT_BOM = '\uFEFF';
// The receipt's media type
const RECEIPT_TYPE = 'text/plain;charset=utf-8';

/**
 * The receipt's file name, in the current language: the source's name without .docx or .pdf (the way
 * toUdfFilename() takes it), then "-donusum-notlari.txt" in Turkish or "-conversion-notes.txt"
 * in English
 * @param {string} sourceName - The .docx or .pdf file's name
 * @returns {string}
 */
function receiptFilename(sourceName) {
    const base = sourceName.replace(/\.(?:docx|pdf)$/i, '');
    return t('receipt.filename', { name: base || 'document' });
}

/**
 * The SHA-256 of a file's or blob's bytes, as lowercase hex, worked out in the browser with
 * crypto.subtle. Null where there is no crypto.subtle (a page served over plain HTTP from another
 * machine is not a secure context) or the bytes can't be read: the receipt then has no hash lines.
 * @param {Blob|ArrayBuffer|ArrayBufferView} data
 * @returns {Promise<?string>}
 */
async function sha256Hex(data) {
    const subtle = globalThis.crypto && globalThis.crypto.subtle;
    if (!subtle || typeof subtle.digest !== 'function') return null;
    try {
        const bytes = data && typeof data.arrayBuffer === 'function' ? await data.arrayBuffer() : data;
        const digest = await subtle.digest('SHA-256', bytes);
        return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join('');
    } catch (error) {
        return null;
    }
}

/**
 * One location or example line of a note, as the page shows it: the location's parts, then its
 * example, separated by LOCATION_SEPARATOR
 * @param {{parts: Array<[string, Object]>, example: ?string}} line - See noteGroups()
 * @returns {string}
 */
function noteLineText({ parts, example }) {
    const pieces = parts.map(([key, params]) => t(key, params));
    if (example !== null) pieces.push(example);
    return pieces.join(LOCATION_SEPARATOR);
}

/**
 * Write the receipt, in the current language: a title and the line saying it hasn't been checked
 * in the UYAP Document Editor; the source (name, size and last-modified time, as the result shows
 * it) and its SHA-256; the .udf's name and its SHA-256; when the conversion finished; then the
 * notes, ranked as on the page (content, layout, formatting; an empty tier left out), each with its
 * count and its location or example lines. With no notes, it says so. Then, when there are any, what
 * to check in the UYAP editor under its own heading, each with its count where it has one. A missing
 * hash leaves its line out. Lines end with \r\n and the text starts with a UTF-8 byte order mark.
 * @param {Object} receipt
 * @param {{name: string, size: {fileSize: number}, lastModified: ?number, output: string}} receipt.source
 * @param {number} receipt.convertedAt - When the conversion finished (ms since the epoch)
 * @param {?string} receipt.sourceHash - SHA-256 of the source, or null
 * @param {?string} receipt.outputHash - SHA-256 of the .udf, or null
 * @param {Array} receipt.findings - The parser's findings
 * @param {Array<{key: string, count: ?number}>} [receipt.checks] - What to check in the UYAP editor (editorChecks())
 * @returns {string}
 */
function buildReceipt({ source, convertedAt, sourceHash, outputHash, findings, checks = [] }) {
    const lines = [];
    const groups = noteGroups(findings || []);

    lines.push(t('receipt.title'), t('receipt.notVerified'), '');

    lines.push(source.lastModified === null
        ? t('result.sourceUndated', { name: source.name, size: source.size })
        : t('result.source', { name: source.name, size: source.size, modified: { dateTime: source.lastModified } }));
    if (sourceHash) lines.push(t('receipt.sourceHash', { hash: sourceHash }));
    lines.push(t('receipt.output', { output: source.output }));
    if (outputHash) lines.push(t('receipt.outputHash', { hash: outputHash }));
    lines.push(t('receipt.converted', { time: { dateTime: convertedAt } }), '');

    lines.push(t('notes.title'));
    if (groups.length === 0) {
        lines.push(t('receipt.noNotes'));
    } else {
        if (groups.some(group => group.notes.some(note => note.located))) lines.push(t('notes.locationHelp'));
        for (const { key, notes } of groups) {
            const heading = t(key);
            lines.push('', heading, '-'.repeat(heading.length));
            for (const { key: noteKey, count, label, lines: noteLines } of notes) {
                lines.push('', `* ${t(noteKey)}`);
                if (count !== null) lines.push(`  ${t('notes.count', { count })}`);
                if (label !== null) {
                    lines.push(`  ${t(label)}`);
                    for (const line of noteLines) lines.push(`  - ${noteLineText(line)}`);
                }
            }
        }
    }

    if (checks.length > 0) {
        lines.push('', t('checks.title'), t('checks.help'));
        for (const { key, count } of checks) {
            lines.push('', `* ${t(key)}`);
            if (count !== null) lines.push(`  ${t('notes.count', { count })}`);
        }
    }

    // A line break inside document text would start a line of its own; the page shows it as a space
    return RECEIPT_BOM + lines.map(line => line.replace(/\r\n|[\r\n\u2028\u2029]/g, ' ')).join(RECEIPT_EOL) + RECEIPT_EOL;
}
