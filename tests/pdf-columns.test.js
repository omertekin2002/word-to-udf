const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// Columns as programs draw them, each to its foot before the next: every sentence stays whole, and the
// texts come in the order they are read in, whatever stands in, over, between and under the columns

const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
/** The texts of some elements in order, those in cells too, empty lines left out */
const texts = elements => Array.from(elements || []).flatMap(element => {
    if (element.type === 'pageBreak') return [];
    if (element.type !== 'table') return [textOf(element)];
    return Array.from(element.rows).flatMap(row => Array.from(row.cells).flatMap(cell => texts(cell.blocks || cell.paragraphs)));
}).filter(text => text !== '');
const tablesOf = elements => Array.from(elements).filter(({ type }) => type === 'table');
const codes = parsed => Array.from(parsed.findings, ({ code }) => code);
const convert = async pages => (await convertPdf(buildPdf([].concat(pages)))).parsed;
const lettersOf = text => text.replace(/[^\p{L}\p{N}]/gu, '');

const WORDS = ('dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt teslim kusur zarar bedel süre talep cevap delil ortak ' +
    'şirket vekil madde hüküm kurul genel').split(' ');

/** Numbers from 0 to 1 that are the same on every run */
function randomFrom(seed) {
    let state = seed * 7919 + 17;
    return () => ((state = (state * 48271) % 2147483647) / 2147483647);
}

/** Sentences and what stands around them, drawn in reading order and noted down */
class Layout {
    constructor(seed) {
        this.random = randomFrom(seed);
        this.page = new PdfPage();
        this.pages = [this.page];
        this.items = [];
        this.count = 0;
    }

    pick(from, to) {
        return from + Math.floor(this.random() * (to - from + 1));
    }

    /** A sentence with a name of its own */
    sentence(count) {
        this.count++;
        return [`Metin${this.count}`, ...Array.from({ length: count }, () => WORDS[this.pick(0, WORDS.length - 1)]), `sonu${this.count}.`].join(' ');
    }

    linesOf(text, width, size) {
        const lines = [[]];
        for (const word of text.split(' ')) {
            if (lines[lines.length - 1].length > 0 && widthOf([...lines[lines.length - 1], word].join(' '), size) > width) lines.push([]);
            lines[lines.length - 1].push(word);
        }
        return lines.map(words => words.join(' '));
    }

    drawLine({ x, width, text, isLast, font }, y, { size, justify }) {
        const gaps = text.split(' ').length - 1;
        this.page.text(x, y, text, { size, font, wordSpacing: justify && !isLast && gaps > 0 ? (width - widthOf(text, size)) / gaps : 0 });
    }

    /** What a column holds, as lines of a height each: { height, draw(x, y) } */
    content(width, style) {
        const blocks = [];
        const { size, leading } = style;
        const prose = (text, font) => {
            this.items.push(text);
            this.linesOf(text, width, size).forEach((line, i, all) => blocks.push({ height: i === all.length - 1 ? leading * 1.4 : leading, draw: (x, y) => this.drawLine({ x, width, text: line, isLast: i === all.length - 1, font }, y, style) }));
        };
        for (let i = 0, count = this.pick(3, 5); i < count; i++) {
            const kind = this.random();
            if (kind < 0.2) prose(`Başlık${++this.count} Hükümler`, 'B');
            if (kind > 0.85) {
                for (const label of ['Davacı', 'Davalı', 'Konu']) {
                    const [name, value] = [`${label}${++this.count}`, `: Kişi${this.count} Örnek`];
                    this.items.push(name + value);
                    blocks.push({ height: leading, draw: (x, y) => this.page.text(x, y, name, { size, font: 'B' }).text(x + size * 5, y, value, { size }) });
                }
                blocks[blocks.length - 1].height *= 1.4;
            } else if (kind > 0.7) {
                const rows = Array.from({ length: 3 }, () => [`Kalem${++this.count}`, `Tutar${this.count}`]);
                this.items.push(...rows.flat());
                const step = size * 1.6;
                blocks.push({ height: step * 3 + leading * 1.5, draw: (x, y) => {
                    const [xs, top] = [[x, x + width / 2, x + width], y - size];
                    for (const at of xs) this.page.line(at, top, at, top + step * 3);
                    for (let k = 0; k <= 3; k++) this.page.line(x, top + step * k, x + width, top + step * k);
                    rows.forEach((row, k) => row.forEach((text, j) => this.page.text(xs[j] + 4, top + step * k + size * 1.1, text, { size })));
                } });
            }
            prose(this.sentence(this.pick(12, 40)));
        }
        return blocks;
    }

    /** Columns that fill the page's width from y down: @returns {number} where they end */
    columns(y, count, style) {
        const gap = this.pick(16, 36);
        const width = (this.page.width - 144 - gap * (count - 1)) / count;
        const blocks = this.content(width, style);
        const total = blocks.reduce((all, { height }) => all + height, 0);
        // Evened out, or as a last page's are: the first ones full, the last one short
        const limit = total / count * (this.random() < 0.5 ? 1 : 1.15) + style.leading;
        let [column, at, bottom] = [0, y, y];
        for (const { height, draw } of blocks) {
            if (at > y && at + height - y > limit && column < count - 1) [column, at] = [column + 1, y];
            draw(72 + column * (width + gap), at);
            at += height;
            bottom = Math.max(bottom, at);
        }
        return bottom;
    }

    /** A paragraph over all of the page's width */
    whole(y, words, style) {
        const text = this.sentence(words);
        this.items.push(text);
        const lines = this.linesOf(text, this.page.width - 144, style.size);
        lines.forEach((line, i) => this.drawLine({ x: 72, width: this.page.width - 144, text: line, isLast: i === lines.length - 1 }, y + i * style.leading, style));
        return y + lines.length * style.leading + style.leading;
    }
}

/** Draw columns with what stands over, between and under them */
function drawLayout(layout) {
    const size = layout.pick(8, 10);
    const style = { size, leading: size * (1.2 + layout.random() * 0.3), justify: layout.random() < 0.6 };
    let y = 90;
    if (layout.random() < 0.7) y = layout.whole(y, layout.pick(16, 40), style);
    y = layout.columns(y, layout.random() < 0.7 ? 2 : 3, style);
    if (layout.random() < 0.6) {
        y = layout.whole(y + style.leading, layout.pick(16, 40), style);
        if (y < 480) layout.columns(y, 2, style);
    }
    return layout;
}

const layoutOf = seed => drawLayout(new Layout(seed));

/** The texts that aren't whole in some converted ones, or not in their order */
function misplaced(items, found) {
    const text = lettersOf(found.join(''));
    let at = 0;
    return items.filter(item => {
        const next = text.indexOf(lettersOf(item), at);
        if (next >= 0) at = next + lettersOf(item).length;
        return next < 0;
    });
}

test('every text of a page with columns is whole and in its place, in layouts of all kinds', async () => {
    for (let seed = 1; seed <= 60; seed++) {
        const layout = layoutOf(seed);
        const parsed = await convert(layout.pages);
        assert.deepEqual(misplaced(layout.items, texts(parsed.elements)), [], `layout ${seed}`);
    }
});

test('a file that draws its page line by line from the top down keeps every line whole', async () => {
    // Nothing in the order shows the columns there: a line may stand elsewhere, its words may not
    const placeOf = operator => {
        const [, x, y] = operator.match(/ (\S+) (\S+) Tm /) || [];
        return y === undefined ? [-1, 0] : [842 - y, Number(x)];
    };
    for (let seed = 1; seed <= 40; seed++) {
        const layout = new Layout(seed);
        const { page } = layout;
        const { text } = page;
        const lines = [];
        page.text = function (x, y, own, options) {
            lines.push(own);
            return text.call(this, x, y, own, options);
        };
        drawLayout(layout);
        page.operators.sort((a, b) => placeOf(a)[0] - placeOf(b)[0] || placeOf(a)[1] - placeOf(b)[1]);
        const found = lettersOf(texts((await convert(page)).elements).join(''));
        assert.deepEqual(lines.filter(line => !found.includes(lettersOf(line))), [], `layout ${seed}`);
    }
});

test('a justified sentence keeps its words where some of them stand right under the values of labels', async () => {
    for (let seed = 1; seed <= 60; seed++) {
        const layout = new Layout(seed);
        const { page } = layout;
        const [size, right] = [layout.pick(9, 12), layout.pick(210, 420)];
        const value = 72 + size * layout.pick(4, 8);
        const labels = ['Davacı', 'Davalı', 'Konu', 'Tarih'].map((name, i) => [`${name}${i}`, `Kişi${i} Örnek`]);
        labels.forEach(([name, own], i) => page.text(72, 90 + i * size * 1.3, name, { size }).text(value, 90 + i * size * 1.3, own, { size }));
        const text = layout.sentence(70);
        let y = page.paragraph(90 + 4 * size * 1.3 + layout.pick(0, 8), text, { size, right, leading: size * 1.3, justify: true });
        labels.forEach(([name, own], i) => page.text(72, y + i * size * 1.3, `${name}b`, { size }).text(value, y + i * size * 1.3, `${own}b`, { size }));
        const parsed = await convert(page);
        const items = [...labels.map(own => own.join('')), text, ...labels.map(own => own.map(part => `${part}b`).join(''))];
        assert.deepEqual(misplaced(items, texts(parsed.elements)), [], `seed ${seed}`);
    }
});
