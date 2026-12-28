/**
 * Utility functions for Word to UDF Converter
 */

/**
 * Format file size in human-readable format, in the page's current language (js/i18n.js)
 * @param {number} bytes - File size in bytes
 * @returns {string} Formatted file size
 */
function formatFileSize(bytes) {
  const k = 1024;
  const units = [t('fileSize.bytes'), 'KB', 'MB', 'GB'];
  const i = bytes > 0 ? Math.floor(Math.log(bytes) / Math.log(k)) : 0;
  return (bytes / Math.pow(k, i)).toLocaleString(currentLanguage(), { maximumFractionDigits: 2 }) + ' ' + units[i];
}

/**
 * Trigger file download from a Blob
 * @param {Blob} blob - The file blob
 * @param {string} filename - The filename for download
 */
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/**
 * Text with every character XML 1.0 forbids (control characters, U+FFFE, U+FFFF, half a surrogate
 * pair) replaced by U+FFFD: one of them would make the whole file unreadable. The length stays
 * the same, so offsets into the text still hold.
 * @param {string} text
 * @returns {string}
 */
function xmlCharacters(text) {
  return text.replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]|[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/g,
    found => (found.length === 2 ? found : '\uFFFD'));
}

/**
 * Escape special XML characters
 * @param {string} text - Text to escape
 * @returns {string} Escaped text
 */
function escapeXml(text) {
  if (!text) return '';
  return xmlCharacters(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Wrap text in a CDATA section. Every "]]>" is split across two sections so it
 * can't end the section early; the parsed text is unchanged. A carriage return is written as the
 * line feed every XML reader reads it as; one before a line feed, which a reader would join with it into one
 * character and so shift every offset after it, as a space. The text keeps its length.
 * @param {string} text - Text to wrap
 * @returns {string} CDATA markup
 */
function cdata(text) {
  return '<![CDATA[' + xmlCharacters(text || '').replace(/\r(?=\n)/g, ' ').replace(/\r/g, '\n').replace(/]]>/g, ']]]]><![CDATA[>') + ']]>';
}

/**
 * Convert ArrayBuffer to Base64 string
 * @param {ArrayBuffer} buffer - The array buffer
 * @returns {string} Base64 encoded string
 */
function arrayBufferToBase64(buffer) {
  let binary = '';
  const bytes = new Uint8Array(buffer);
  const len = bytes.byteLength;
  for (let i = 0; i < len; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

/**
 * The bytes of a Base64 string; white space in it doesn't count
 * @param {string} text
 * @returns {Uint8Array|null} null for a string that isn't Base64
 */
function base64ToBytes(text) {
  let binary;
  try {
    binary = atob(text);
  } catch (error) {
    return null;
  }
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

/**
 * Get file extension from filename
 * @param {string} filename - The filename
 * @returns {string} The extension (without dot)
 */
function getFileExtension(filename) {
  return filename.split('.').pop().toLowerCase();
}

/**
 * Output filename for a converted file: a trailing .docx or .pdf (any case) becomes .udf
 * @param {string} filename - The input filename
 * @returns {string} The .udf filename
 */
function toUdfFilename(filename) {
  const base = filename.replace(/\.(?:docx|pdf)$/i, '');
  return (base || 'document') + '.udf';
}

/**
 * Generate a unique ID
 * @returns {string} Unique ID
 */
function generateId() {
  return Date.now().toString(36) + Math.random().toString(36).substr(2);
}

// How long nextFrame() waits for an animation frame before going on without one
const NEXT_FRAME_FALLBACK_MS = 100;

/**
 * Wait until the browser has had a chance to paint what was just put on screen.
 * Runs after the next animation frame; falls back to a timer where there are no
 * animation frames (jsdom) or they are paused (a hidden tab), so it never stalls.
 * @returns {Promise<void>}
 */
function nextFrame() {
  return new Promise(resolve => {
    let done = false;
    const finish = () => {
      if (!done) {
        done = true;
        resolve();
      }
    };
    if (typeof requestAnimationFrame === 'function') {
      // Animation frame callbacks run just before the paint, so continue on the task after it
      requestAnimationFrame(() => setTimeout(finish, 0));
      setTimeout(finish, NEXT_FRAME_FALLBACK_MS);
    } else {
      setTimeout(finish, 0);
    }
  });
}

/**
 * Parse XML string to Document
 * @param {string} xmlString - XML content
 * @returns {Document} Parsed XML document
 */
function parseXml(xmlString) {
  const parser = new DOMParser();
  return parser.parseFromString(xmlString, 'application/xml');
}

/**
 * Get text content from XML element, handling namespaces
 * @param {Element} element - The XML element
 * @param {string} tagName - Tag name to find
 * @param {string} namespace - XML namespace
 * @returns {string|null} Text content or null
 */
function getXmlText(element, tagName, namespace) {
  const el = element.getElementsByTagNameNS(namespace, tagName)[0];
  return el ? el.textContent : null;
}

/**
 * Direct child elements of an element, optionally filtered by namespace and local name.
 * Unlike getElementsByTagNameNS, this never matches deeper descendants.
 * @param {Element} element - The parent element
 * @param {string} [localName] - Local name to match (any if omitted)
 * @param {string} [namespace] - XML namespace (defaults to Word ML)
 * @returns {Array<Element>} Matching children in document order
 */
function childElements(element, localName, namespace = WORD_NS) {
  return Array.from(element.children).filter(child =>
    child.namespaceURI === namespace && (!localName || child.localName === localName));
}

/**
 * First direct child element with the given local name. It walks the children until it finds one,
 * without listing them all first, so asking for a table's w:tblPr or a paragraph's w:pPr once per
 * row or run doesn't cost the number of rows or runs each time.
 * @param {Element} element - The parent element
 * @param {string} localName - Local name to match
 * @param {string} [namespace] - XML namespace (defaults to Word ML)
 * @returns {Element|null} The child or null
 */
function childElement(element, localName, namespace = WORD_NS) {
  for (let child = element.firstElementChild; child; child = child.nextElementSibling) {
    if (child.namespaceURI === namespace && (!localName || child.localName === localName)) return child;
  }
  return null;
}

/**
 * Work out which cells of a parsed table belong to a vertical merge. A w:vMerge
 * continuation cell joins the cell above it that starts in the same grid column
 * (counting gridSpan, and the grid columns a row leaves out before its first cell,
 * w:gridBefore), if that cell is part of a merge too. The parser and the generator
 * both use this, so they agree on which cells are written empty.
 * @param {Object} table - Parsed table; only its rows' gridBefore and its cells' vMergeStart,
 *   vMergeContinue and colspan are read
 * @returns {Array<Array<{joinsAbove: boolean, joinsBelow: boolean, first: Object}>>}
 *   Per row and cell: whether it continues the cell above, whether the cell below
 *   continues it, and the merge's first cell (the cell itself outside a merge)
 */
function verticalMerges(table) {
  const merges = [];
  let above = new Map(); // grid column -> index of the cell starting there in the row above

  for (let i = 0; i < table.rows.length; i++) {
    const cells = table.rows[i].cells;
    const row = [];
    const starts = new Map();
    let column = table.rows[i].gridBefore || 0;

    for (let j = 0; j < cells.length; j++) {
      const cell = cells[j];
      const merge = { joinsAbove: false, joinsBelow: false, first: cell };

      const k = above.get(column);
      const upper = k === undefined ? null : table.rows[i - 1].cells[k];
      if (cell.vMergeContinue && upper && (upper.vMergeStart || upper.vMergeContinue)) {
        const upperMerge = merges[i - 1][k];
        upperMerge.joinsBelow = true;
        merge.joinsAbove = true;
        merge.first = upperMerge.first;
      }

      row.push(merge);
      starts.set(column, j);
      column += Math.max(1, cell.colspan || 1);
    }

    merges.push(row);
    above = starts;
  }

  return merges;
}

/**
 * Convert a hex color to a Java-style signed ARGB integer with full alpha
 * @param {string} hex - Hex color (e.g. "#FF0000" or "FF0000")
 * @returns {number} Signed 32-bit ARGB; black (-16777216) for an empty value
 */
function hexToRgbInt(hex) {
  if (!hex) return -16777216; // Black

  hex = hex.replace('#', '');
  const r = parseInt(hex.substring(0, 2), 16);
  const g = parseInt(hex.substring(2, 4), 16);
  const b = parseInt(hex.substring(4, 6), 16);

  // Java-style signed RGB (0xFFRRGGBB as signed 32-bit)
  const rgb = (255 << 24) | (r << 16) | (g << 8) | b;
  return rgb | 0; // Convert to signed 32-bit
}

/**
 * Whether an item is a tab Word draws a line or color along: an underlined, struck or highlighted one, as
 * fill-in and signature lines are made. White shading, which text pasted from a web page brings, doesn't
 * show on the page, so it draws nothing.
 * @param {Object} item - A parsed item (see DocxParser.parseRun)
 * @returns {boolean}
 */
function isDrawnTab(item) {
  return item.type === 'tab' && Boolean(item.underline || item.strike ||
    (item.background && item.background.toUpperCase() !== '#FFFFFF'));
}

/**
 * The relative luminance of a color (WCAG 2.x, sRGB), 0 for black to 1 for white
 * @param {?string} hex - '#RRGGBB' or 'RRGGBB'
 * @returns {number} NaN for a missing color or one that isn't 6 hex digits
 */
function relativeLuminance(hex) {
  const digits = (hex || '').replace('#', '');
  if (!/^[0-9A-Fa-f]{6}$/.test(digits)) return NaN;
  const linear = i => {
    const channel = parseInt(digits.substring(i, i + 2), 16) / 255;
    return channel <= 0.04045 ? channel / 12.92 : Math.pow((channel + 0.055) / 1.055, 2.4);
  };
  return 0.2126 * linear(0) + 0.7152 * linear(2) + 0.0722 * linear(4);
}

/**
 * The contrast between two colors (WCAG 2.x), 1 for the same luminance to 21 for black on white
 * @param {string} a - '#RRGGBB' or 'RRGGBB'
 * @param {string} b
 * @returns {number} NaN for a color that can't be read
 */
function contrastRatio(a, b) {
  const [light, dark] = [relativeLuminance(a), relativeLuminance(b)].sort((x, y) => y - x);
  return (light + 0.05) / (dark + 0.05);
}

/**
 * Whether a color is dark enough that white text reads better on it than black: its relative
 * luminance (see relativeLuminance) is below about 0.179, where white and black contrast with it equally.
 * Word draws automatic-color text white on a dark background, but its exact threshold isn't
 * documented, so a color near this one may come out differently from Word.
 * @param {?string} hex - '#RRGGBB' or 'RRGGBB'
 * @returns {boolean} false for a missing color or one that isn't 6 hex digits
 */
function isDarkColor(hex) {
  // White contrasts better while (1 + 0.05) / (L + 0.05) > (L + 0.05) / (0 + 0.05)
  return relativeLuminance(hex) < Math.sqrt(1.05 * 0.05) - 0.05;
}

// <cell borderStyle> for the Word border styles (ST_Border w:val) that have a documented
// equivalent. Any other line style (triple, thinThick*, wave, 3-D and art borders...) is
// approximated as solid.
const CELL_BORDER_STYLES = new Map([
  ['single', 'borderStyle-solid'],
  ['thick', 'borderStyle-solid'],
  ['dotted', 'borderStyle-dotted'],
  ['dashed', 'borderStyle-dashed'],
  ['dashSmallGap', 'borderStyle-dashed'],
  ['dotDash', 'borderStyle-dashed'],
  ['dotDotDash', 'borderStyle-dashed'],
  ['dashDotStroked', 'borderStyle-dashed'],
  ['double', 'borderStyle-double']
]);

// How heavy each <cell borderStyle> is, for lines of equal width: double > solid > dashed > dotted
const CELL_BORDER_STYLE_WEIGHTS = new Map([
  ['borderStyle-dotted', 1],
  ['borderStyle-dashed', 2],
  ['borderStyle-solid', 3],
  ['borderStyle-double', 4]
]);

// The number Word weighs a border style by where two cells' lines meet (MS-OI29500, 17.4.66), in the order
// that decides between equal weights. Dotted and dashed lines always weigh 1.
const BORDER_NUMBERS = new Map([
  ['single', 1], ['thick', 2], ['double', 3], ['dotted', 0], ['dashed', 0], ['dotDash', 8], ['dotDotDash', 9], ['triple', 10],
  ['thinThickSmallGap', 11], ['thickThinSmallGap', 12], ['thinThickThinSmallGap', 13], ['thinThickMediumGap', 14],
  ['thickThinMediumGap', 15], ['thinThickThinMediumGap', 16], ['thinThickLargeGap', 17], ['thickThinLargeGap', 18],
  ['thinThickThinLargeGap', 19], ['wave', 20], ['doubleWave', 21], ['dashSmallGap', 22], ['dashDotStroked', 23],
  ['threeDEmboss', 24], ['threeDEngrave', 25], ['outset', 26], ['inset', 27]
]);

// Word's default table line: single, ½ pt (4 eighths of a point), automatic (black) color
const DEFAULT_BORDER_LINE = Object.freeze({ val: 'single', size: 4, color: 'auto' });

/**
 * The <cell> border attributes of a parsed border line (see DocxParser.readBorders)
 * @param {{val: string, size: number, color: string}} line - Word's w:val, w:sz in eighths
 *   of a point, and w:color ('auto' or RRGGBB)
 * @returns {{borderStyle: string, borderWidth: string, borderColor: number, documented: boolean}}
 *   documented is false when the style has no documented equivalent and was approximated as solid.
 *   borderWidth is in points, with at least one decimal place ("0.5", "1.0", "2.25").
 */
function cellBorderLine(line) {
  const style = CELL_BORDER_STYLES.get(line.val);
  const points = line.size / 8;
  return {
    borderStyle: style || 'borderStyle-solid',
    borderWidth: Number.isInteger(points * 10) ? points.toFixed(1) : String(points),
    borderColor: line.color === 'auto' ? -16777216 : hexToRgbInt(line.color),
    documented: Boolean(style)
  };
}

/**
 * Whether a parsed border line is Word's default line (single, ½ pt, automatic or black), which
 * the generator leaves to the editor's own default line: no <cell> border attributes
 * @param {{val: string, size: number, color: string}} line
 * @returns {boolean}
 */
function isDefaultBorderLine(line) {
  return line.val === DEFAULT_BORDER_LINE.val && line.size === DEFAULT_BORDER_LINE.size &&
    cellBorderLine(line).borderColor === cellBorderLine(DEFAULT_BORDER_LINE).borderColor;
}

/**
 * How a border line ranks against another where they meet: its weight (its width in eighths of a point
 * times its style's number), the place of its style, last for one Word doesn't list, and how
 * dark its color is, in the three measures Word compares in turn
 * @param {{val: string, size: number, color: string}} line - A parsed border line
 * @returns {number[]} The higher first number that differs wins
 */
function borderLineRank({ val, size, color }) {
  const styles = [...BORDER_NUMBERS.keys()];
  const number = BORDER_NUMBERS.get(val) ?? 1;
  const [red, green, blue] = (color === 'auto' ? ['00', '00', '00'] : color.match(/../g)).map(hex => parseInt(hex, 16));
  const place = styles.indexOf(val);
  return [number ? size * number : 1, -(place < 0 ? styles.length : place), -(red + blue + 2 * green), -(blue + 2 * green), -green];
}

/**
 * The line Word shows of two that meet at an edge: the heavier one, else the one it prefers by style, else the
 * darker one, else the first (MS-OI29500, 17.4.66; see borderLineRank). Either may be null or
 * undefined (no line).
 * @param {Object|null|undefined} a - A parsed border line
 * @param {Object|null|undefined} b - A parsed border line
 * @returns {Object|null} The line that wins, or null when neither draws one
 */
function winningBorderLine(a, b) {
  if (!a) return b || null;
  if (!b) return a;
  const [first, second] = [borderLineRank(a), borderLineRank(b)];
  const differs = first.findIndex((value, i) => value !== second[i]);
  return differs >= 0 && second[differs] > first[differs] ? b : a;
}

/**
 * The heavier of two border lines: the wider one, else the one whose <cell borderStyle> is
 * heavier (double > solid > dashed > dotted), else the first. For the one line a cell can have;
 * where two cells' lines meet, Word's rule decides (see winningBorderLine). Either may be null or
 * undefined (no line).
 * @param {Object|null|undefined} a - A parsed border line
 * @param {Object|null|undefined} b - A parsed border line
 * @returns {Object|null} The heavier line, or null when neither draws one
 */
function heavierBorderLine(a, b) {
  if (!a) return b || null;
  if (!b) return a;
  if (a.size !== b.size) return a.size > b.size ? a : b;
  const weight = line => CELL_BORDER_STYLE_WEIGHTS.get(cellBorderLine(line).borderStyle);
  return weight(b) > weight(a) ? b : a;
}

/**
 * The border lines a parsed cell draws in the UDF: its resolved edges (cell.borders), less the
 * edges a vertical merge joins it by
 * @param {Object} cell - Parsed cell; a cell without parsed edges draws none here
 * @param {{joinsAbove: boolean, joinsBelow: boolean}} merge - The cell's vertical merge (see verticalMerges)
 * @returns {{top: Object|null, right: Object|null, bottom: Object|null, left: Object|null}}
 */
function drawnCellEdges(cell, merge) {
  const edges = cell.borders || {};
  return {
    top: merge.joinsAbove ? null : edges.top || null,
    right: edges.right || null,
    bottom: merge.joinsBelow ? null : edges.bottom || null,
    left: edges.left || null
  };
}

/**
 * The one line a cell's border attributes describe, since the format has one style, width and
 * color per cell: the heaviest of the lines it draws (see heavierBorderLine). The parser and the
 * generator both use this, so the tableBorders note matches what is written.
 * @param {Object} cell - Parsed cell
 * @param {{joinsAbove: boolean, joinsBelow: boolean}} merge - The cell's vertical merge
 * @returns {{line: Object|null, approximated: boolean, mixed: boolean}} line: null when the cell
 *   draws no edge. approximated: a drawn line's style has no documented equivalent. mixed: the
 *   drawn lines differ in written style, width or color, so one was chosen for the whole cell.
 */
function cellBorderChoice(cell, merge) {
  const lines = Object.values(drawnCellEdges(cell, merge)).filter(Boolean);
  const written = lines.map(cellBorderLine);
  const key = attrs => `${attrs.borderStyle} ${attrs.borderWidth} ${attrs.borderColor}`;
  return {
    line: lines.reduce(heavierBorderLine, null),
    approximated: written.some(attrs => !attrs.documented),
    mixed: new Set(written.map(key)).size > 1
  };
}

/**
 * Whether the generator writes a parsed paragraph as a paragraph. In the document body it
 * doesn't when the paragraph holds manual page breaks and nothing that becomes text or a list
 * marker (see listMarkerShown): only the page breaks are written, and the paragraph's own
 * formatting goes nowhere. In a table cell a page break is a line break, and every paragraph is
 * written. The parser and the generator both use this, so paragraph findings are recorded for
 * exactly the paragraphs that are written.
 * @param {Object} paragraph - Parsed paragraph; only its numbering and its runs' type and data are read
 * @param {boolean} [inCell] - Whether the paragraph is in a table cell
 * @returns {boolean}
 */
function paragraphIsWritten(paragraph, inCell = false) {
  return inCell || !holdsOnlyPageBreaks(paragraph) || Boolean(paragraph.numbering && listMarkerShown(paragraph.numbering));
}

/**
 * Whether a parsed paragraph holds manual page breaks and nothing that becomes text. A picture
 * whose data is missing is skipped, so it is not text.
 * @param {Object} paragraph - Parsed paragraph; only its runs' type and data are read
 * @returns {boolean}
 */
function holdsOnlyPageBreaks(paragraph) {
  const becomesText = run => run.type !== 'pageBreak' && (run.type !== 'image' || Boolean(run.data));
  return paragraph.runs.some(run => run.type === 'pageBreak') && !paragraph.runs.some(becomesText);
}

// A4, the only paper the UDF's <pageFormat> describes (mediaSizeName="1"), in points: width and height
const A4_POINTS = [595.3, 841.9];

// The <pageFormat> left and right margins written when the document's page setup gives none, in
// points, as written before page setup was read from the document (see UdfGenerator DEFAULT_PAGE_FORMAT)
const DEFAULT_SIDE_MARGINS = { left: '42.51968479156494', right: '28.34645652770996' };

/**
 * The width the text runs across on the written page: A4, in the orientation the <pageFormat>
 * gives, less its left and right margins as written (see UdfGenerator.generatePageFormat). The
 * generator measures Word's default tab stops up to it, and the parser places positional tabs by it.
 * @param {Object} pageSetup - The parsed page setup (see DocxParser.parsePageSetup)
 * @returns {number} Points
 */
function writtenTextWidth(pageSetup) {
  const setup = pageSetup || {};
  const margin = (value, fallback) => (Number.isFinite(value) && value >= 0 ? value : Number(fallback));
  const pageWidth = setup.landscape === true ? A4_POINTS[1] : A4_POINTS[0];
  return pageWidth - margin(setup.leftMargin, DEFAULT_SIDE_MARGINS.left) -
    margin(setup.rightMargin, DEFAULT_SIDE_MARGINS.right);
}

/**
 * How high the text area of the written page is: A4, in its orientation, less its top and bottom margins
 * @param {Object} pageSetup - The parsed page setup (see DocxParser.parsePageSetup)
 * @returns {number} Points
 */
function writtenTextHeight(pageSetup) {
  return (pageSetup.landscape === true ? A4_POINTS[0] : A4_POINTS[1]) - pageSetup.topMargin - pageSetup.bottomMargin;
}

// The left and right margins of a table cell together, in points (Word's default, 0.19 cm each),
// which its text can't use
const CELL_SIDE_MARGINS = 10.8;

/**
 * The widths a table's columns are written with (columnSpans), in whole points, which is what
 * Docs.md gives them in; an editor that takes them as shares reads the same proportions. A table
 * wider than its room is scaled to it, and no column is written with less than a point. A column
 * without a width takes an average one, and a table without any is as wide as its room.
 * @param {Object} table - Parsed table
 * @param {number} space - The width it can take, in points
 * @returns {number[]} One per column: as many as columnWidths has, or as the widest row needs
 */
function writtenColumnWidths(table, space) {
  const count = table.rows.reduce((most, row) => Math.max(most, (row.gridBefore || 0) + (row.gridAfter || 0) +
    row.cells.reduce((sum, cell) => sum + Math.max(1, cell.colspan || 1), 0)), Math.max(1, table.columnWidths.length));
  const usable = width => width > 0 && Number.isFinite(width);
  const given = table.columnWidths.filter(usable);
  const average = given.length > 0 ? given.reduce((sum, width) => sum + width, 0) / given.length : space / count;
  const widths = Array.from({ length: count }, (_, c) => (usable(table.columnWidths[c]) ? table.columnWidths[c] : average));
  const total = widths.reduce((sum, width) => sum + width, 0);
  const scale = total > space ? space / total : 1;
  return widths.map(width => Math.max(1, Math.round(width * scale)));
}

// The bullet characters each documented BulletType draws (Docs.md, "Madde İşareti Türleri":
// ELLIPSE •, RECTANGLE ■, ARROW ➤, DIAMOND ◆, DIAMOND_2 ◊, TRIANGLE ▲, RECTANGLE_D □), with the
// Word bullet glyphs closest to each. A bullet character not listed has no documented equivalent.
const BULLET_TYPES = {
  BULLET_TYPE_ELLIPSE: ['•', '●', '⋅', '·'],
  BULLET_TYPE_RECTANGLE: ['■', '▪', '◼', '◾'],
  BULLET_TYPE_RECTANGLE_D: ['□', '❏', '❐', '❑', '❒'],
  BULLET_TYPE_DIAMOND: ['◆', '♦', '❖', '⬩'],
  BULLET_TYPE_DIAMOND_2: ['◊'],
  BULLET_TYPE_TRIANGLE: ['▲'],
  BULLET_TYPE_ARROW: ['➤', '➢', '►', '▶']
};

// The NumberType family of each number format (w:numFmt) UDF has
const NUMBER_TYPE_FAMILIES = {
  decimal: 'NUMBER',
  lowerLetter: 'CHAR_SMALL',
  upperLetter: 'CHAR_BIG',
  lowerRoman: 'ROMAN_SMALL',
  upperRoman: 'ROMAN_BIG'
};

// How many letters a list counts through before Word doubles them (z, aa, bb)
const LETTER_COUNT = 26;

/**
 * The documented BulletType for a list level's bullet character
 * @param {string} [bullet] - The level's bullet as Unicode text (see DocxParser.parseLevel)
 * @returns {string|null} BULLET_TYPE_* value, or null when no documented type draws it
 */
function bulletType(bullet) {
  if (!bullet) return null;
  const type = Object.keys(BULLET_TYPES).find(name => BULLET_TYPES[name].includes(bullet));
  return type || null;
}

/**
 * The NumberType that draws a numbered list level's marker exactly: the level text is just its own
 * number followed by ".", ")" or, for decimal, "-" (spaces around it aside), in a format UDF has
 * @param {Object} numbering - Paragraph numbering (level, format and lvlText)
 * @returns {string|null} NUMBER_TYPE_* value, or null when none draws it
 */
function listNumberType({ level, format, lvlText = '' }) {
  const family = Object.hasOwn(NUMBER_TYPE_FAMILIES, format) ? NUMBER_TYPE_FAMILIES[format] : null;
  const text = lvlText.trim();
  const placeholder = `%${level + 1}`;
  if (!family || !text.startsWith(placeholder)) return null;
  const suffix = text.slice(placeholder.length);
  if (suffix === '.') return `NUMBER_TYPE_${family}_DOT`;
  if (suffix === ')') return `NUMBER_TYPE_${family}_PARENTHESIS`;
  return suffix === '-' && family === 'NUMBER' ? 'NUMBER_TYPE_NUMBER_TRE' : null;
}

/**
 * Whether Word shows a marker before a list paragraph at all. It shows none for a level text that
 * is empty, or that names the number of a deeper level (MS-OI29500, 17.9.11 note c), nor for a
 * level without a number (numFmt none) whose text is only its number. A level numbering.xml
 * doesn't define is taken to show one.
 * @param {Object} numbering - Paragraph numbering (level, and from numbering.xml format, lvlText,
 *   bullet and picture)
 * @returns {boolean}
 */
function listMarkerShown({ level, format, lvlText = '', bullet = '', picture }) {
  if (format === undefined) return true;
  if (format === 'bullet') return Boolean(picture) || lvlText.trim() !== '' || bullet.trim() !== '';
  if (Array.from(lvlText.matchAll(/%([1-9])/g)).some(([, number]) => Number(number) > level + 1)) return false;
  const text = format === 'none' ? lvlText.replaceAll(`%${level + 1}`, '') : lvlText;
  return text.trim() !== '';
}

// Roman numeral digits, largest first
const ROMAN_NUMERALS = [
  [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
  [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']
];

// Word's chicago number format: these marks, then each one doubled, tripled, ...
const CHICAGO_MARKS = ['*', '\u2020', '\u2021', '\u00A7'];

/**
 * A number in letters, as Word counts them: the letters once, then each doubled, tripled, ...
 * @param {number} number - Zero has no letter
 * @param {Array<string>} letters
 * @returns {string}
 */
function repeatedLetter(number, letters) {
  return number > 0 ? letters[(number - 1) % letters.length].repeat(Math.ceil(number / letters.length)) : '';
}

/**
 * Write a note or list number in a Word number format
 * @param {number} number - A whole number, not negative; zero has no letter, Roman numeral or mark
 * @param {string} format - decimal, lowerRoman, upperRoman, lowerLetter, upperLetter or chicago;
 *   anything else is decimal
 * @returns {string}
 */
function formatNumber(number, format) {
  if (format === 'chicago') return repeatedLetter(number, CHICAGO_MARKS);
  if (format === 'lowerRoman' || format === 'upperRoman') {
    let roman = '';
    let rest = number;
    for (const [value, digits] of ROMAN_NUMERALS) {
      while (rest >= value) {
        roman += digits;
        rest -= value;
      }
    }
    return format === 'upperRoman' ? roman.toUpperCase() : roman;
  }
  if (format === 'lowerLetter' || format === 'upperLetter') {
    const letter = repeatedLetter(number, Array.from('abcdefghijklmnopqrstuvwxyz'));
    return format === 'upperLetter' ? letter.toUpperCase() : letter;
  }
  return String(number);
}

// Number words up to 999, by language: ones and teens, tens, the word for hundred, and the ordinal
// forms. Turkish ordinals add their suffix to the last word.
const TURKISH_ONES = ['', 'bir', 'iki', 'üç', 'dört', 'beş', 'altı', 'yedi', 'sekiz', 'dokuz'];
const TURKISH_TENS = ['', 'on', 'yirmi', 'otuz', 'kırk', 'elli', 'altmış', 'yetmiş', 'seksen', 'doksan'];
const TURKISH_ORDINALS = {
  bir: 'birinci', iki: 'ikinci', üç: 'üçüncü', dört: 'dördüncü', beş: 'beşinci', altı: 'altıncı', yedi: 'yedinci',
  sekiz: 'sekizinci', dokuz: 'dokuzuncu', on: 'onuncu', yirmi: 'yirminci', otuz: 'otuzuncu', kırk: 'kırkıncı', elli: 'ellinci',
  altmış: 'altmışıncı', yetmiş: 'yetmişinci', seksen: 'sekseninci', doksan: 'doksanıncı', yüz: 'yüzüncü'
};
const ENGLISH_ONES = ['', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve',
  'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
const ENGLISH_TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
const ENGLISH_ORDINALS = {
  one: 'first', two: 'second', three: 'third', five: 'fifth', eight: 'eighth', nine: 'ninth', twelve: 'twelfth'
};

/**
 * A number in words, with its first letter a capital, as Word's cardinalText and ordinalText show it
 * @param {number} number - 1 to 999
 * @param {boolean} ordinal - Birinci, First rather than Bir, One
 * @param {boolean} turkish - Turkish rather than English
 * @returns {string}
 */
function numberWords(number, ordinal, turkish) {
  const [hundreds, rest] = [Math.floor(number / 100), number % 100];
  const words = [];
  if (turkish) {
    if (hundreds > 1) words.push(TURKISH_ONES[hundreds]);
    if (hundreds > 0) words.push('yüz');
    words.push(TURKISH_TENS[Math.floor(rest / 10)], TURKISH_ONES[rest % 10]);
  } else {
    if (hundreds > 0) words.push(ENGLISH_ONES[hundreds], 'hundred');
    if (rest < 20) words.push(ENGLISH_ONES[rest]);
    else words.push([ENGLISH_TENS[Math.floor(rest / 10)], ENGLISH_ONES[rest % 10]].filter(Boolean).join('-'));
  }
  let text = words.filter(Boolean).join(' ');
  if (ordinal) {
    text = text.replace(/[^ -]+$/, last => (turkish ? TURKISH_ORDINALS[last]
      : ENGLISH_ORDINALS[last] || (last.endsWith('y') ? `${last.slice(0, -1)}ieth` : `${last}th`)));
  }
  const [first, ...others] = Array.from(text);
  return (turkish ? first.toLocaleUpperCase('tr-TR') : first.toUpperCase()) + others.join('');
}

// The letters of Word's Turkish list numbering, whose w:numFmt/w:format starts "a, ç" (MS-DOCX, numFmt Extensions)
const TURKISH_LETTERS = Array.from('abcçdefgğhıijklmnoöprsştuüvyz');

// Formats that have one character for each number from 1 to 20, by the first of them
const ENCLOSED_NUMBERS = { decimalEnclosedCircle: 0x2460, decimalEnclosedParen: 0x2474, decimalEnclosedFullstop: 0x2488 };

/**
 * A list number as Word shows it in the level's number format
 * @param {number} number - A whole number, not negative
 * @param {string} format - The level's w:numFmt w:val
 * @param {string} [pattern] - The w:format of a custom format, e.g. "001, 002, 003, ..."
 * @param {string} [lang] - The language of the marker's text, e.g. "tr-TR"; Turkish when not set
 * @returns {{text: string, exact: boolean}} exact: false for a format not known here, written as decimal
 */
function listNumberText(number, format, pattern = '', lang = '') {
  const exactly = text => ({ text, exact: true });
  const language = lang ? lang.toLowerCase().split('-')[0] : 'tr';
  if (format === 'none' || format === 'bullet') return exactly('');
  if (['decimal', 'decimalHalfWidth', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman', 'chicago'].includes(format)) {
    return exactly(formatNumber(number, format));
  }
  if (format === 'decimalZero') return exactly(String(number).padStart(2, '0'));
  if (format === 'custom') {
    const [first, second = ''] = pattern.split(',').map(part => part.trim());
    if (/^0+1$/.test(first)) return exactly(String(number).padStart(first.length, '0'));
    if (first === 'a' && second === 'ç') return exactly(repeatedLetter(number, TURKISH_LETTERS));
    if (first === 'A' && second === 'Ç') return exactly(repeatedLetter(number, TURKISH_LETTERS).toLocaleUpperCase('tr-TR'));
  }
  if (format === 'hex') return exactly(number.toString(16).toUpperCase());
  if (format === 'numberInDash') return exactly(`- ${number} -`);
  if (format === 'decimalFullWidth') {
    return exactly(String(number).replace(/\d/g, digit => String.fromCharCode(0xFF10 + Number(digit))));
  }
  if (Object.hasOwn(ENCLOSED_NUMBERS, format) && number >= 1 && number <= 20) {
    return exactly(String.fromCharCode(ENCLOSED_NUMBERS[format] + number - 1));
  }
  if ((format === 'cardinalText' || format === 'ordinalText') && ['tr', 'en'].includes(language) && number >= 1 && number <= 999) {
    return exactly(numberWords(number, format === 'ordinalText', language === 'tr'));
  }
  if (format === 'ordinal' && language === 'en') {
    const teen = number % 100 >= 11 && number % 100 <= 13;
    return exactly(number + ((!teen && ['', 'st', 'nd', 'rd'][number % 10]) || 'th'));
  }
  // Turkish writes an ordinal number with a point; whether Word does so too isn't known
  if (format === 'ordinal' && language === 'tr') return { text: `${number}.`, exact: false };
  return { text: String(number), exact: false };
}

/**
 * Whether the browser can no longer read a chosen file. It gives a page the file as it was when it was
 * chosen, and refuses every read once the file on the disk is saved again, moved or deleted. Asked
 * of the file itself, since the libraries that read it pass the error on in words of their own.
 * @param {File} file
 * @returns {Promise<boolean>}
 */
async function isUnreadableFile(file) {
  if (typeof file.arrayBuffer !== 'function') return false;
  try {
    await file.slice(0, 1).arrayBuffer();
    return false;
  } catch (error) {
    return true;
  }
}

/**
 * The words of the document that no finding may quote: those a reader can't see, unless they stand elsewhere where they
 * can be seen. All findings go through quote() last (see listFindings in js/docx-parser.js and buildDocument in js/pdf-parser.js), however they came by their example.
 */
class UnseenWords {
  constructor() {
    this.words = { seen: new Set(), unseen: new Set() };
    // Two words in a row: a hidden sentence may be made of words that each stand elsewhere too
    this.pairs = { seen: new Set(), unseen: new Set() };
    // What shows of the words that are unseen in part
    this.shares = new Map();
  }

  /** The words of a text, spelled one way: small letters, a dotted and a dotless i alike */
  static split(text) {
    return Array.from(text.matchAll(/[\p{L}\p{N}]+/gu), ({ 0: word, index }) =>
      ({ word: word.toLocaleLowerCase('tr').replaceAll('\u0131', 'i').normalize('NFC'), start: index, end: index + word.length }));
  }

  /**
   * Take in a paragraph, or text that isn't written
   * @param {Array<{text: string, isSeen: boolean}>} parts - Its pieces in order. A word with an unseen letter is unseen.
   */
  read(parts) {
    const text = parts.map(part => part.text).join('');
    const hidden = [];
    let at = 0;
    for (const { text: { length }, isSeen } of parts) {
      if (!isSeen) hidden.push([at, at + length]);
      at += length;
    }
    let k = 0;
    let before = null;
    for (const { word, start, end } of UnseenWords.split(text)) {
      while (k < hidden.length && hidden[k][1] <= start) k++;
      const kind = k < hidden.length && hidden[k][0] < end ? 'unseen' : 'seen';
      this.words[kind].add(word);
      if (kind === 'unseen') {
        let share = '';
        let from = start;
        for (let i = k; i < hidden.length && hidden[i][0] < end; i++) {
          share += text.slice(from, Math.max(from, hidden[i][0]));
          from = hidden[i][1];
        }
        this.shares.set(word, share + text.slice(Math.min(from, end), end));
      }
      if (before && before.kind === kind) this.pairs[kind].add(`${before.word} ${word}`);
      before = { word, kind };
    }
  }

  /**
   * An example without the words that mustn't be told
   * @param {string} example - Cut short with an ellipsis, maybe in the middle of a word (see shortExample)
   * @returns {string}
   */
  quote(example) {
    if (!example || this.words.unseen.size === 0) return example;
    const { words, pairs } = this;
    const only = (kinds, key) => kinds.unseen.has(key) && !kinds.seen.has(key);
    const found = UnseenWords.split(example);
    const secret = found.map(({ word }) => only(words, word));
    for (let i = 1; i < found.length; i++) {
      if (only(pairs, `${found[i - 1].word} ${found[i].word}`)) secret[i - 1] = secret[i] = true;
    }
    // Cut short, also in front of an arrow
    found.forEach(({ word, end }, i) => {
      if (example[end] !== '\u2026' || words.seen.has(word)) return;
      const starts = other => other.startsWith(word);
      if ([...words.unseen].some(starts) && ![...words.seen].some(starts)) secret[i] = true;
    });
    if (!secret.includes(true)) return example;
    let rest = '';
    let at = 0;
    found.forEach(({ start, end }, i) => {
      if (!secret[i]) return;
      // A sign before such a word goes with it, as the plus of an equation does
      rest += (this.shares.get(found[i].word) ? example.slice(at, start) : example.slice(at, start).replace(/[^\s\p{L}\p{N}\p{P}]+$/u, '')) +
        (words.unseen.has(found[i].word) ? this.shares.get(found[i].word) : '');
      at = end;
    });
    rest = (rest + example.slice(at)).replace(/\s+/g, ' ').trim();
    return /[\p{L}\p{N}]/u.test(rest) ? rest : '';
  }
}

// Word ML namespace
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PICTURE_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WORDML_DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const MARKUP_COMPATIBILITY_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const VML_NS = 'urn:schemas-microsoft-com:vml';
const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
