/**
 * PDF Columns Module
 * Tells the columns of a PDF page from the order its text is drawn in. Programs write a column to its
 * foot before they start the next one, further up and to the right: a step only columns and the
 * cells of one row have. Lines read across the page never are, so where the order shows columns,
 * each is taken for itself (lines, tables, labels), and their texts can't be mixed. Where a file
 * draws its text line by line over the whole page, nothing is found here, and js/pdf-parser.js goes
 * by the strips the text leaves empty (see splitColumns there).
 *
 * A set is what stands side by side: { columns, top, bottom, first, last }, first and last being the
 * order of its letters. A column is { key, set, left, right, x0, x1, top, bottom }: left and right are
 * the text's edges, x0 and x1 the middle of the strips beside it. Its letters, lines and tables have
 * its key as `column`.
 */

/**
 * The stretches of text drawn in one go along a line, in drawing order: { chars, x0, x1, y0, y, size }.
 * A table whose letters are drawn together is one, over all its height.
 */
function drawnStretches(letters, tables) {
    const inTable = new Map();
    for (const table of tables) {
        const own = letters.filter(char => isInBox(table, (char.x0 + char.x1) / 2, char.y - char.size / 3));
        // (Two tables taken for one, over two columns, aren't drawn together)
        if (own.length > 0 && letters.indexOf(own[own.length - 1]) - letters.indexOf(own[0]) < own.length) for (const char of own) inTable.set(char, table);
    }
    const found = [];
    let last = null;
    for (const char of letters) {
        const run = found[found.length - 1];
        const table = inTable.get(char);
        if (table) {
            if (run && run.table === table) run.chars.push(char);
            else found.push({ chars: [char], table, x0: table.x0, x1: table.x1, y0: table.y0, y: table.y1, size: char.size });
        } else if (run && !run.table && Math.abs(char.y - last.y) <= Math.max(char.size, last.size) * 0.5 && char.x0 > last.x0 - char.size * 0.5) {
            run.chars.push(char);
            run.x1 = Math.max(run.x1, char.x1);
            // A line stands where its larger letters do, not a raised mark's
            if (char.size > run.size * 1.1) Object.assign(run, { size: char.size, y: char.y, y0: char.y - char.size * 0.75 });
        } else {
            found.push({ chars: [char], table: null, x0: char.x0, x1: char.x1, y0: char.y - char.size * 0.75, y: char.y, size: char.size });
        }
        last = char;
    }
    return found;
}

/** The rows some stretches make, from the top down: { x0, x1, y0, y, size, first }, first: the width of its first word */
function rowsOfStretches(stretches) {
    const rows = [];
    for (const own of [...stretches].sort((a, b) => a.y - b.y || a.x0 - b.x0)) {
        const row = rows[rows.length - 1];
        if (row && !own.table && !row.table && own.y - row.y <= Math.max(own.size, row.size) * 0.5) {
            Object.assign(row, { x0: Math.min(row.x0, own.x0), x1: Math.max(row.x1, own.x1) });
            row.chars.push(...own.chars);
        } else {
            rows.push({ ...own, chars: [...own.chars] });
        }
    }
    for (const row of rows) {
        if (row.table) continue;
        row.chars.sort((a, b) => a.x0 - b.x0);
        const end = row.chars.findIndex((char, i) => i > 0 && char.x0 - row.chars[i - 1].x1 > char.size * 0.14);
        row.first = (end < 0 ? row.x1 : row.chars[end - 1].x1) - row.x0;
        row.words = 1 + row.chars.filter((char, i) => i > 0 && char.x0 - row.chars[i - 1].x1 > char.size * 0.14).length;
    }
    return rows;
}

/**
 * How a column's lines break: at how many the next one's first word had no room, and how many of those go
 * on in small letters, as a sentence does and a label doesn't: { wraps, goesOn, close }
 */
function wrapsOfRows(rows, right) {
    let [wraps, goesOn, close] = [0, 0, 0];
    const hasLonger = rows.filter(({ words }) => words > 1).length > rows.length / 5;
    for (let i = 1; i < rows.length; i++) {
        const [above, row] = [rows[i - 1], rows[i]];
        if (above.table || row.table || row.y - above.y > above.size * 2.6) continue;
        close++;
        const isOn = /^["“”'‘]*[\p{Ll}\d]/u.test(row.chars.slice(0, 3).map(({ text }) => text).join(''));
        // (A line of one word is a label's or a heading's, unless it stands among longer ones)
        if ((above.words > 1 || (isOn && hasLonger)) && above.chars.length > above.words * 2.5 && above.x1 + above.size * 0.25 + row.first > right + 0.5) {
            wraps++;
            if (isOn) goesOn++;
        }
    }
    return { wraps, goesOn, close };
}

/**
 * Whether a sentence goes on from the last line of a text to the first one of the next: it stops in the
 * middle where the next word had no room, and goes on in small letters
 */
function goesOver(left, next) {
    const [chars, more] = [left[left.length - 1].chars, next[0].chars];
    const lineOf = (own, { y, size }) => own.filter(char => Math.abs(char.y - y) <= size * 0.5);
    const isGap = (char, i, own) => i > 0 && char.x0 - own[i - 1].x1 > char.size * 0.14;
    const [last, first] = [lineOf(chars, chars[chars.length - 1]), lineOf(more, more[0])];
    const end = first.findIndex(isGap);
    const width = first[(end < 0 ? first.length : end) - 1].x1 - first[0].x0;
    const right = most(left.flatMap(own => own.chars).map(({ x1 }) => x1));
    return last.filter(isGap).length > 1 && last[last.length - 1].x1 + last[0].size * 0.25 + width > right &&
        /[\p{L}\d,]/u.test(last[last.length - 1].text) && /\p{Ll}/u.test(first[0].text);
}

/**
 * Whether two texts drawn one after the other, side by side, are read one after the other. Forms can be
 * drawn so, too, all labels first and then what was filled in: there each entry is level with its label,
 * and the lines don't run on.
 * @param {Array<Object>} next - What stands in the next column, where further ones are beside it
 */
function areReadApart(left, right, next) {
    const [first, second, all] = [left, next, right].map(rowsOfStretches);
    // Columns are filled from the first on: a short text beside a long one is its label ...
    const heightOf = rows => rows[rows.length - 1].y - rows[0].y0;
    const isShort = heightOf(first) < heightOf(second) * 0.5;
    const runs = [first, second].map(rows => wrapsOfRows(rows, most(rows.map(({ x1 }) => x1))));
    const isLevel = (row, others) => others.some(other => Math.abs(other.y - row.y) <= row.size * 0.3);
    const level = all.filter(row => isLevel(row, first)).length;
    const isProse = ({ wraps, goesOn, close }) => wraps > 1 && wraps >= close * 0.3 && goesOn >= wraps * 0.3;
    // (unless it is prose itself, or has a table)
    if (isShort && !isProse(runs[0]) && !first.some(({ table }) => table)) return false;
    // Nothing but a table beside a text that ends there is one the text flows around
    if (right.every(({ table }) => table) && !goesOver(left, next)) return false;
    return runs.some(isProse) || goesOver(left, next) || (level < all.length * 0.6 && first.length > 2 && all.length > 2);
}

/** Whether one of two texts is much narrower than the other: it numbers, names or answers it, line by line */
function isLabelling(left, right) {
    const widthOf = own => most(own.map(({ x1 }) => x1)) - least(own.map(({ x0 }) => x0));
    return widthOf(left) < widthOf(right) * 0.2 || (rowsOfStretches(right).length > 1 && widthOf(right) < widthOf(left) * 0.2);
}

/**
 * The columns among some stretches in drawing order. After a step up and to the right, what was drawn
 * before it is the first column, down from there, and what follows is the next, as long as nothing
 * drawn starts further left.
 * @param {Array<Object>} [loose] - Gets the texts side by side that nothing shows to be columns, in the same form
 * @param {number} [width] - How wide the column before these is, where they are the right side of one: as
 *   wide a text at the start of them is the next column, whatever is written in it
 * @returns {Array<{sides: Array<Array<Object>>, from: number, to: number}>} The stretches of each column, from the first on
 */
function parseColumns(stretches, start = 0, stop = stretches.length, loose = [], width = 0) {
    const found = [];
    // What is drawn next starts anew, as a page's text does after its number: up, and not to the right
    const isNew = i => stretches[i].y < stretches[i - 1].y - stretches[i].size * 2 && stretches[i].x0 < stretches[i - 1].x0 + stretches[i].size && stretches[i].chars.length > 4;
    const isStepUp = i => stretches[i].y0 < stretches[i - 1].y - Math.max(stretches[i].size, stretches[i - 1].size) * 0.5;
    for (let i = start + 1; i < stop; i++) {
        const next = stretches[i];
        if (!isStepUp(i) || next.x0 < stretches[i - 1].x0) continue;
        const reach = next.size * 0.5;
        const leftOver = floor => {
            let from = i;
            while (from > floor && stretches[from - 1].y > next.y0 + reach * 0.5 && (from === i || !isNew(from))) from--;
            return { from, floor, edge: most(stretches.slice(from, i).map(({ x1 }) => x1)) };
        };
        // What looked like columns before can be all in the first one, as the cells of a table's row are
        const last = found.length > 0 ? found[found.length - 1].to : start;
        // (but never as wide as two of the next)
        const widthOf = own => most(own.map(({ x1 }) => x1)) - least(own.map(({ x0 }) => x0));
        const isLeft = own => own.from < i && next.x0 >= own.edge + reach && (own.from >= last || widthOf(stretches.slice(i, i + 12)) > widthOf(stretches.slice(own.from, i)) * 0.6);
        const whole = [leftOver(start), leftOver(last)].find(isLeft);
        if (!whole) continue;
        const { edge, floor } = whole;
        let { from } = whole;
        const left = stretches.slice(from, i);
        let to = i;
        // (A page's number can stand right of the first column's edge as well: well under the second, and out of
        // its line; one with a word, or another footer, is the last of the text)
        const isShort = k => stretches[k].chars.length <= (k + 1 === stretches.length || isNew(k + 1) ? 40 : 4);
        const isNumber = k => isShort(k) && stretches[k].y - stretches[k - 1].y > next.size * 3 && stretches[k].x0 < least(stretches.slice(i, k).map(({ x0 }) => x0)) - 1;
        // (and a header drawn after the text: well over both of them)
        const top = Math.min(next.y0, least(left.map(({ y0 }) => y0)));
        const isOver = k => top - stretches[k].y > next.size * 3;
        while (to < stop && stretches[to].x0 > edge + reach * 0.5 && (to === i || !(isNew(to) || isNumber(to) || isOver(to)))) to++;
        const beside = stretches.findIndex((_, k) => k > i && k < to && isStepUp(k));
        const right = stretches.slice(i, to);
        // (A header drawn after the text is above it, and beside nothing)
        if (most(right.map(({ y }) => y)) <= least(left.map(({ y0 }) => y0))) continue;
        const isNext = width > 0 && from <= start + 2 && Math.abs(widthOf(left) - width) <= width * 0.2 && next.x0 - edge < width * 0.5;
        if (!isNext && (isLabelling(left, right) || !areReadApart(left, right, stretches.slice(i, beside < 0 ? to : beside)))) {
            loose.push({ sides: [left, right], from, to, isLoose: true });
            continue;
        }
        from = topOfColumn(stretches, from, floor, next, edge);
        // The third column, and so on, are the second's
        const own = widthOf(stretches.slice(from, i));
        const [inner] = parseColumns(stretches, i, to, [], widthOf(right) > own * 1.6 ? own : 0);
        const isOne = !inner || (!inner.isNext && inner.sides[0].length < (inner.to - i) * 0.1) || stretches.slice(i, inner.from).some(own => own.x1 > inner.sides[1][0].x0);
        const sides = isOne ? [stretches.slice(i, to)] : [stretches.slice(i, inner.from + inner.sides[0].length), ...inner.sides.slice(1)];
        to = isOne ? to : inner.to;
        while (found.length > 0 && found[found.length - 1].to > from) found.pop();
        found.push({ sides: [stretches.slice(from, i), ...sides], from, to, isNext });
        i = to - 1;
    }
    return found;
}

/**
 * Where the first column starts, which can stand a little higher than the second one's first line: with the
 * lines close above, unless they are the end of a wider paragraph. A sentence is never cut: its lines
 * stand higher still over the text at the foot of a cell beside them, or under a picture
 */
function topOfColumn(stretches, from, floor, next, edge) {
    const stepAt = k => stretches[k].y - stretches[k - 1].y;
    const isUnder = (k, step) => k > floor && stepAt(k) > 0 && stepAt(k) <= step && !stretches[k - 1].table && !stretches[k].table;
    if (isUnder(from, next.size * 1.8) && /^\p{Ll}/u.test(stretches[from].chars[0].text)) {
        const step = stepAt(from) * 1.05;
        let start = from;
        while (isUnder(start, step) && stretches[start - 1].x1 < next.x0 - next.size * 0.5) start--;
        if (!isUnder(start, step)) from = start;
    }
    if (Math.abs(stretches[from].y - next.y) <= next.size * 0.4) return from;
    const isClose = k => stretches[k].y > stretches[k - 1].y && stretches[k].y - stretches[k - 1].y < next.size * 1.8;
    let up = from;
    while (up > floor && isClose(up) && stretches[up - 1].x1 <= edge + 1 && next.y0 - stretches[up - 1].y0 < next.size * 3) up--;
    return up > floor && isClose(up) && stretches[up - 1].x1 > edge + 1 ? from : up;
}

/**
 * Leave out what are the rows of a table: its cells are drawn one after the other as well. Several rows
 * stand under each other, parted at one place, some with much more in one cell than in the other, or
 * with a line for each; lines or shades run over all of a row, or a row of headings stands over them.
 * A program evens out the columns of a text, or fills the first one to the foot of the page.
 */
function withoutTableRows(found, loose, stretches, page, tables) {
    // (Several rows show better than each alone what they are)
    const sets = [...found, ...loose.filter(own => !found.some(({ from, to }) => own.from < to && own.to > from))].sort((a, b) => a.from - b.from);
    const countOf = ({ sides }) => most(sides.map(side => rowsOfStretches(side).length));
    const edgesOf = ({ sides }) => [most(sides[0].map(({ x1 }) => x1)), least(sides[1].map(({ x0 }) => x0))];
    const isClear = (own, from, to) => own.table === null && (own.x1 <= from + 1 || own.x0 >= to - 1 || !own.chars.some(char => char.x1 > from + 1 && char.x0 < to - 1));
    const isLikeNext = (a, b) => {
        const [[from, to], [start, end]] = [a, b].map(edgesOf);
        const [left, right] = [Math.max(from, start), Math.min(to, end)];
        return a.sides.length === b.sides.length && right - left > 3 && Math.abs(to - end) <= 1 &&
            stretches.slice(a.to, b.from).every(own => isClear(own, left, right));
    };
    // (A table right under columns has its own)
    const isOwn = box => !tables.some(table => box.x0 > table.x0 - 3 && box.x1 < table.x1 + 3 && box.y0 > table.y0 - 3 && box.y1 < table.y1 + 3);
    const drawn = [...page.rules.filter(rule => rule.horizontal).map(ruleBox), ...page.fills].filter(isOwn);
    const isTable = all => {
        const run = all.filter(({ isLoose }) => !isLoose);
        const others = all.filter(({ isLoose }) => isLoose);
        if (run.length === 0) return false;
        if (others.length > 0 && most(run.map(countOf)) <= most(others.map(countOf)) * 3) return true;
        const [from, to] = [most(run.map(own => edgesOf(own)[0])), least(run.map(own => edgesOf(own)[1]))];
        const text = run.flatMap(({ sides }) => sides.flat());
        const [top, bottom] = [least(text.map(({ y0 }) => y0)), most(text.map(({ y }) => y))];
        const { size } = text[0];
        // (A line can be drawn in pieces, one for each cell)
        // (nor is the shade under some lines of a cell's text, as under a heading, a row's)
        const isPart = box => box.y1 - box.y0 > size * 0.5 && run.some(({ sides }) => {
            const [from, to] = [least(sides.flat().map(({ y0 }) => y0)), most(sides.flat().map(({ y }) => y))];
            return box.y1 > from + size * 0.5 && box.y0 < to - size * 0.5 && (box.y0 > from + size * 0.5 || box.y1 < to - size * 0.5);
        });
        const near = drawn.filter(box => box.y1 > top - size * 2.5 && box.y0 < bottom + size * 2.5 && !isPart(box));
        const middle = box => (box.y0 + box.y1) / 2;
        const boxes = clusterPositions(near.map(middle), 1).filter(at => {
            const own = near.filter(box => Math.abs(middle(box) - at) <= 1);
            return own.some(box => box.x0 < from - size * 2 && box.x1 > from - 1) && own.some(box => box.x1 > to + size * 2 && box.x0 < to + 1);
        });
        const before = stretches[run[0].from - 1];
        const hasBoth = own => own.x0 < from && own.x1 > to && isClear(own, from, to);
        const hasHeads = Boolean(before) && top - before.y < size * 2.5 && hasBoth(before);
        // Lines over all of them and between them, or shades: more than the one under a heading
        const rows = clusterPositions(boxes, size * 0.5).length;
        const isEven = (own, i) => {
            const [top0, ...ends] = [least(own.sides[0].map(({ y0 }) => y0)), ...own.sides.map(side => most(side.map(({ y }) => y)))];
            const counts = own.sides.map(side => rowsOfStretches(side).length);
            // (The end of a text can stand in the first lines of a column only beside one of some length)
            if (most(counts.slice(1)) < counts[0] * 0.5 && counts[0] < 8) return false;
            return (i === run.length - 1 && ends[0] > page.height * 0.75) || Math.abs(ends[0] - most(ends.slice(1))) <= Math.max(size * (run.length > 1 ? 3 : 4.5), (ends[0] - top0) * 0.25);
        };
        // A row over or under it whose texts stand on one line, one starting where the second column does, or
        // centered over it as headings are
        const hasRow = (at, step, isHeads = false) => {
            for (let last = null; stretches[at] && isClear(stretches[at], from, to); at += step) {
                const own = stretches[at];
                const gap = last ? Math.abs(own.y - last.y) : own.y0 > top ? own.y0 - bottom : top - own.y;
                if (gap > size * 4 || own.size < size - 0.5) return false;
                if (hasBoth(own)) return isHeads || own.chars.some(char => Math.abs(char.x0 - to) <= 1);
                last = own;
            }
            return false;
        };
        if (run.length === 1) return (rows > 0 && (hasHeads || hasRow(run[0].from - 1, -1, true) || !isEven(run[0], 0))) || hasRow(run[0].from - 1, -1) || hasRow(run[0].to, 1);
        // With nothing between them they are rows, unless a heading stands over the second one
        const isHeading = ({ sides: [[first, second]] }) => first.chars.every(char => char.bold || char.font.bold) || Boolean(second && first.size > second.size + 0.5);
        if (run.some((own, i) => i > 0 && !isHeading(own) && stretches.slice(run[i - 1].to, own.from).every(({ chars }) => chars.length < 4))) return true;
        return rows > 1 || hasHeads || run.length > 3 || !run.every(isEven) || stretches.slice(run[0].from, run[run.length - 1].to).some(hasBoth);
    };
    const kept = [];
    for (let from = 0, to; from < sets.length; from = to) {
        to = from + 1;
        while (to < sets.length && isLikeNext(sets[to - 1], sets[to])) to++;
        const run = sets.slice(from, to);
        if (!isTable(run)) kept.push(...run.filter(({ isLoose }) => !isLoose));
    }
    return kept;
}

/**
 * The sets of columns the order of a page's text shows. Marks the letters in them with `column`.
 * @param {Object} page - Its letters, before they are put into lines
 * @param {Array<Object>} tables - Those its drawn lines show
 * @returns {Array<Object>} In drawing order
 */
function findColumns(page, tables) {
    const letters = page.chars.filter(char => char.text !== ' ' && !char.isMark).sort((a, b) => a.order - b.order);
    const stretches = drawnStretches(letters, tables);
    const loose = [];
    const sets = withoutTableRows(parseColumns(stretches, 0, stretches.length, loose), loose, stretches, page, tables).map(({ sides }, i) => {
        const set = {};
        set.columns = sides.map((stretches, k) => {
            const [left, right] = [least(stretches.map(({ x0 }) => x0)), most(stretches.map(({ x1 }) => x1))];
            const column = { key: `${page.number} ${i} ${k}`, set, left, right, top: least(stretches.map(({ y0 }) => y0)), bottom: most(stretches.map(({ y }) => y)) };
            for (const { chars } of stretches) for (const char of chars) char.column = column.key;
            return column;
        });
        const { columns } = set;
        columns.forEach((column, k) => {
            const [before, after] = [columns[k - 1], columns[k + 1]];
            column.x0 = before ? (before.right + column.left) / 2 : column.left - (after.left - column.right) / 2;
            column.x1 = after ? (column.right + after.left) / 2 : column.right + (column.left - before.right) / 2;
        });
        const orders = letters.filter(char => char.column && columns.some(({ key }) => key === char.column)).map(({ order }) => order);
        return Object.assign(set, { top: least(columns.map(({ top }) => top)), bottom: most(columns.map(({ bottom }) => bottom)), first: orders[0], last: orders[orders.length - 1] });
    });
    // What is drawn later beside a column's lines, over or under the other column's, is that one's
    for (const { chars, x0, x1, y0, y } of stretches) {
        if (chars[0].column) continue;
        const beside = sets.filter(({ top, bottom }) => y0 >= top - 1 && y0 < bottom - chars[0].size * 0.5 && y <= bottom + 1)
            .flatMap(({ columns }) => columns).find(({ left, right }) => x0 >= left - 3 && x1 <= right + 3);
        if (!beside) continue;
        for (const char of chars) char.column = beside.key;
        beside.bottom = Math.max(beside.bottom, y);
        beside.top = Math.min(beside.top, y0);
    }
    // Spaces, and marks made of drawings, go with the letters around them
    for (const char of page.chars) if (!char.column && (char.text === ' ' || char.isMark)) {
        const column = columnAt(sets, { x0: char.x0, x1: char.x1, y0: char.y - char.size * 0.5, y1: char.y });
        if (column) char.column = column.key;
    }
    return sets;
}

/** The column a box stands in, or undefined. `reach` is how far over or under its text it may stand */
function columnAt(sets, { x0, x1, y0, y1 }, reach = 3) {
    const [x, y] = [(x0 + x1) / 2, (y0 + y1) / 2];
    return sets.flatMap(({ columns }) => columns).find(column => x > column.x0 && x < column.x1 && y > column.top - reach && y < column.bottom + reach && x0 >= column.x0 - 3 && x1 <= column.x1 + 3);
}

/**
 * The column a line or a filled area is part of: the first or last line of a table can stand well over
 * or under the text of its column, as long as no text outside the columns is as near
 */
function columnOfBox({ sets, chars }, box) {
    const column = columnAt(sets, box) || columnAt(sets, box, 24);
    if (!column) return undefined;
    const far = Math.max(column.top - box.y1, box.y0 - column.bottom);
    const isNear = far <= 3 || !chars.some(char => !char.column && char.text !== ' ' && char.x0 < box.x1 && char.x1 > box.x0 &&
        char.y > box.y0 - far && char.y - char.size < box.y1 + far);
    return isNear ? column : undefined;
}

/**
 * A page taken apart: what is in none of its columns, then each column, as pages of their own that have
 * only its letters, lines, rules and fills
 */
function columnParts(page) {
    if (!page.sets || page.sets.length === 0) return [page];
    const keyOf = box => (columnOfBox(page, box) || {}).key;
    const [rules, fills] = [page.rules.map(rule => [keyOf(ruleBox(rule)), rule]), page.fills.map(fill => [keyOf(fill), fill])];
    return [{}, ...page.sets.flatMap(({ columns }) => columns)].map(({ key }) => ({
        ...page, sets: null, column: key, tables: null, strokes: null,
        chars: page.chars.filter(char => char.column === key),
        ...(page.lines && { lines: page.lines.filter(line => line.column === key) }),
        rules: rules.filter(([own]) => own === key).map(([, rule]) => rule),
        fills: fills.filter(([own]) => own === key).map(([, fill]) => fill)
    }));
}
