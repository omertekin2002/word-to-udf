/**
 * What a reader of a UDF sees of a word: a small model of the editor's drawing, for the tests that compare it with
 * what a reader of the original saw (tests/hidden-matrix.test.js)
 */

const { textOf } = require('./index');

const PAGE = [255, 255, 255];
const channels = value => [16, 8, 0].map(shift => (Number(value) >> shift) & 255);
const luminance = color => color.map(value => value / 255).map(value => (value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4))
    .reduce((sum, value, i) => sum + value * [0.2126, 0.7152, 0.0722][i], 0);
const contrast = (a, b) => {
    const [dark, light] = [luminance(a), luminance(b)].sort((x, y) => x - y);
    return (light + 0.05) / (dark + 0.05);
};

/**
 * How a word stands in a UDF
 * @param {{doc: Document, content: string}} udf
 * @param {string} word - One word, the same everywhere
 * @returns {'absent'|'unseen'|'shown'} shown if it, or a part of three letters of it, can be read anywhere
 */
function shownIn({ doc, content }, word) {
    let state = 'absent';
    // Runs beside each other that look alike are read as one, as a word may be cut into several
    const texts = new Map();
    for (const element of doc.querySelectorAll('elements [startOffset]')) {
        if (element.children.length > 0) continue;
        const text = textOf(element, content);
        const cell = element.closest('cell[fillColor]') || element.closest('table[fillColor]');
        const ground = element.hasAttribute('background') ? channels(element.getAttribute('background')) : cell ? channels(cell.getAttribute('fillColor')) : PAGE;
        const ink = element.hasAttribute('foreground') ? channels(element.getAttribute('foreground')) : [0, 0, 0];
        const isSeen = Number(element.getAttribute('size') || 12) > 1 && contrast(ink, ground) > 1.1;
        texts.set(isSeen, (texts.get(isSeen) || '') + text);
    }
    if ((texts.get(false) || '').toLocaleUpperCase('tr').includes(word.toLocaleUpperCase('tr'))) state = 'unseen';
    const seen = (texts.get(true) || '').toLocaleUpperCase('tr');
    if (seen.includes(word.toLocaleUpperCase('tr'))) state = 'shown';
    return state;
}

module.exports = { shownIn, contrast, channels };
