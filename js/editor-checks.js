/**
 * What to check in the UYAP Document Editor: a short list built from the constructs the generated
 * content.xml actually contains, which nobody has yet checked the official editor shows as Word
 * did. It reads the output, not the generator's own judgement, so a document with no notes still
 * says where to look before filing.
 *
 * Each check is listed at most once, in EDITOR_CHECKS order, with a count where one makes sense.
 * `covers` names the attributes (and values) the check stands for, as "element attribute" or
 * "element attribute=value": tests/editor-checks.test.js requires every unverified attribute and
 * value the vocabulary test allows to be covered by a check that finds it.
 */

// The most checks a result lists
const MAX_EDITOR_CHECKS = 11;

/** Elements named `name` anywhere in the document */
const elementsNamed = (doc, name) => Array.from(doc.getElementsByTagName(name));

/** How many `name` elements have `attribute`, or `attribute` with `value` */
const countWith = (doc, name, attribute, value = null) => elementsNamed(doc, name)
    .filter(el => el.hasAttribute(attribute) && (value === null || el.getAttribute(attribute) === value)).length;

/**
 * A cell that holds nothing: one paragraph whose only <content> covers no characters. The
 * generator writes one for each continued vertical merge (the format has no rowspan) and for the
 * grid columns a row leaves out.
 */
function isPlaceholderCell(cell) {
    const children = Array.from(cell.children);
    if (children.length !== 1 || children[0].tagName !== 'paragraph') return false;
    const runs = Array.from(children[0].children);
    return runs.length === 1 && runs[0].tagName === 'content' && runs[0].getAttribute('length') === '0';
}

/**
 * About how high a cell's text is, in points: its letters take half their size in width on average.
 * A table in the cell counts by its text.
 */
function cellTextHeight(cell, width) {
    return elementsNamed(cell, 'paragraph').reduce((height, paragraph) => {
        const runs = elementsNamed(paragraph, 'content');
        const size = Math.max(...runs.map(run => Number(run.getAttribute('size')) || 12), 0) || 12;
        const letters = runs.reduce((sum, run) => sum + Number(run.getAttribute('length')), 0);
        return height + Math.max(1, Math.ceil(letters * size * 0.45 / width)) * size * 1.15;
    }, 0);
}

/** How many rows of the body's tables hold more text than a page has room for */
function tallRowCount(doc) {
    const [format] = elementsNamed(doc, 'pageFormat');
    const isLandscape = Boolean(format) && format.getAttribute('paperOrientation') === '2';
    const margin = name => Number((format && format.getAttribute(name)) || 70.9);
    const room = (isLandscape ? 595 : 842) - margin('topMargin') - margin('bottomMargin');
    return elementsNamed(doc, 'row').filter(row => {
        const spans = (row.parentNode.getAttribute('columnSpans') || '').split(',').map(Number);
        let at = 0;
        return Array.from(row.children).some(cell => {
            const count = Number(cell.getAttribute('colspan')) || 1;
            const width = spans.slice(at, at + count).reduce((sum, span) => sum + span, 0);
            at += count;
            return width > 0 && cellTextHeight(cell, width) > room;
        });
    }).length;
}

/** Characters outside the Basic Multilingual Plane (each two UTF-16 units) in the text */
function astralCount(text) {
    const matches = text.match(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g);
    return matches ? matches.length : 0;
}

/**
 * The checks, in the order they are listed. `count(doc, text)` says how many of the construct the
 * output has (0: the check isn't listed); `counted` is false where a count wouldn't help.
 */
const EDITOR_CHECKS = [
    {
        id: 'headerFooter',
        covers: [],
        counted: false,
        count: doc => elementsNamed(doc, 'header').length + elementsNamed(doc, 'footer').length
    },
    {
        // Whether the editor draws the picture behind the text, at its place and size
        id: 'pageBackground',
        covers: [],
        counted: false,
        count: doc => elementsNamed(doc, 'bgImage').length
    },
    {
        id: 'hangingIndent',
        covers: [],
        counted: true,
        count: doc => elementsNamed(doc, 'paragraph')
            .filter(el => Number(el.getAttribute('FirstLineIndent')) < 0).length
    },
    {
        id: 'tabStops',
        covers: [],
        counted: true,
        count: doc => countWith(doc, 'paragraph', 'TabSet')
    },
    {
        id: 'tableLayout',
        covers: [],
        counted: true,
        count: doc => elementsNamed(doc, 'table').length
    },
    {
        // Whether the editor breaks a row over pages, or cuts off what doesn't fit on one
        id: 'tallRows',
        covers: [],
        counted: true,
        count: tallRowCount
    },
    {
        id: 'tableMergesBorders',
        covers: ['table border=borderNone'],
        counted: true,
        count: doc => countWith(doc, 'table', 'border', 'borderNone') + elementsNamed(doc, 'cell')
            .filter(cell => cell.hasAttribute('colspan') || cell.hasAttribute('borderSpec') ||
                cell.getAttribute('border') === 'borderNone' || cell.hasAttribute('borderStyle') ||
                isPlaceholderCell(cell)).length
    },
    {
        // Where the editor puts a list item's marker and wrapped lines, and how it formats the marker
        id: 'automaticLists',
        covers: [],
        counted: true,
        count: doc => countWith(doc, 'paragraph', 'Numbered', 'true') + countWith(doc, 'paragraph', 'Bulleted', 'true')
    },
    {
        id: 'dashNumbering',
        covers: ['paragraph NumberType=NUMBER_TYPE_NUMBER_TRE'],
        counted: true,
        count: doc => countWith(doc, 'paragraph', 'NumberType', 'NUMBER_TYPE_NUMBER_TRE')
    },
    {
        id: 'superscriptStrike',
        covers: ['content superscript=true', 'content strikethrough=true'],
        counted: true,
        count: doc => elementsNamed(doc, 'content')
            .filter(el => el.getAttribute('superscript') === 'true' || el.getAttribute('strikethrough') === 'true').length
    },
    {
        id: 'astralCharacters',
        covers: [],
        counted: true,
        count: (doc, text) => astralCount(text)
    }
];

/**
 * The checks a generated content.xml needs, in EDITOR_CHECKS order, at most MAX_EDITOR_CHECKS.
 * Nothing for XML that doesn't parse.
 * @param {string} contentXml - The content.xml the generator wrote
 * @returns {Array<{id: string, key: string, count: ?number}>} Each check's message key
 *   (`checks.<id>`), and its count where it has one and it is more than 1
 */
function editorChecks(contentXml) {
    if (typeof contentXml !== 'string' || contentXml === '') return [];
    const doc = new DOMParser().parseFromString(contentXml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length > 0 || !doc.documentElement) return [];
    // The CDATA text pool, <template>'s own <content> (runs are <content> elements inside <elements>)
    const pool = Array.from(doc.documentElement.children).find(el => el.tagName === 'content');
    const text = pool ? pool.textContent : '';

    const checks = [];
    for (const { id, counted, count } of EDITOR_CHECKS) {
        const found = count(doc, text);
        if (found > 0) checks.push({ id, key: `checks.${id}`, count: counted && found > 1 ? found : null });
    }
    return checks.slice(0, MAX_EDITOR_CHECKS);
}
