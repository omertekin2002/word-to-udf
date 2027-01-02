/**
 * PDF Tables Module
 * Works out a PDF page's tables from what js/pdf-reader.js read: the lines ruled across and down,
 * whole or in dashes and dots, the shaded areas side by side and, where a table is ruled in part
 * only, the empty strips its text leaves. js/pdf-parser.js writes them, with what is in their cells.
 *
 * A table is a grid: { x0, y0, x1, y1, xs, ys, across, down, rules, has, inner }. xs and ys are the
 * positions of its lines, across and down the rules on each of those positions, rules all of the
 * page's own rules in it, and inner the tables in its cells. A rule is { horizontal, at, from, to,
 * thickness, color, style }; one that is `virtual` parts cells, and nothing is drawn there.
 */

// Lines closer than this, in points, are one line of a table
const RULE_JOIN = 3;
// The widest strip between two lines of a table that counts as a double line, not as a row or column
const DOUBLE_LINE = 6;
// The widest gap between cells drawn as boxes of their own (HTML's cell spacing)
const CELL_SPACING = 12;
// The longest piece of a dashed line
const MAX_DASH = 12;
// The thickest filled bar that can be a table's line
const MAX_THICK_RULE = 7;
// How many tables deep a table is written in another's cells, as for a Word table
const MAX_NESTED_LEVELS = 3;

const isBetween = (value, from, to) => value >= from && value <= to;

// ---- Dashed and dotted lines -----------------------------------------------------------------

/**
 * Put lines drawn piece by piece, as browsers draw dashed and dotted borders, together again
 * @param {Object} page - Its rules, its dots (pieces under a point long) and its drawings, among
 *   which the larger round dots are
 * @returns {{rules: Array<Object>, drawings: Array<Object>}} rules: those drawn whole, and one for
 *   each line of pieces, with style, and the paths of its pieces
 */
function joinDashes({ rules, dots, drawings }) {
    const isRound = ({ curved, fills, strokes, ...box }) => curved && fills && !strokes &&
        boxWidth(box) <= 3.6 && Math.abs(boxWidth(box) - boxHeight(box)) <= 0.6;
    const pieces = [
        ...[...rules.filter(rule => rule.to - rule.from <= MAX_DASH && !rule.style), ...dots].map(rule => {
            const box = ruleBox(rule);
            const half = rule.thickness / 2;
            return { source: rule, ...(rule.horizontal ? { ...box, y0: rule.at - half, y1: rule.at + half } : { ...box, x0: rule.at - half, x1: rule.at + half }) };
        }),
        ...drawings.filter(isRound).map(drawing => ({ source: drawing, x0: drawing.x0, y0: drawing.y0, x1: drawing.x1, y1: drawing.y1 }))
    ];
    if (pieces.length < 4) return { rules, drawings };

    const used = new Set();
    const joined = [];
    const sparse = [];
    for (const horizontal of [true, false]) {
        const own = pieces.map(({ source, x0, y0, x1, y1 }) => (horizontal
            ? { source, at: (y0 + y1) / 2, from: x0, to: x1, thickness: y1 - y0 }
            : { source, at: (x0 + x1) / 2, from: y0, to: y1, thickness: x1 - x0 }))
            .filter(piece => piece.to - piece.from >= piece.thickness * 0.7);
        for (const row of levelRules(own, 0.3)) {
            const alike = new Map();
            for (const piece of row) {
                const key = `${piece.source.color} ${Math.round(piece.thickness * 2)}`;
                if (!alike.has(key)) alike.set(key, []);
                alike.get(key).push(piece);
            }
            for (const line of alike.values()) {
                let chain = [];
                let evenly = false;
                const close = () => {
                    const rule = dashedRule(chain, horizontal);
                    if (rule) {
                        joined.push(rule);
                        if (evenly) sparse.push({ ...rule, pieces: chain.map(({ source }) => source), rule });
                        for (const { source } of chain) used.add(source);
                    }
                    chain = [];
                    evenly = false;
                };
                const sorted = line.sort((a, b) => a.from - b.from);
                // Small dots far apart are a line only where many stand as far from each other
                // (one drawn twice, or one that stands further off, has no place among them)
                const pitches = sorted.slice(1).map((piece, i) => (piece.from - sorted[i].to <= 6 && Math.abs(piece.to - piece.from - sorted[i].to + sorted[i].from) < 0.2 ? piece.from - sorted[i].from : -1));
                const isEven = new Set();
                for (let i = 0; i < pitches.length;) {
                    let end = i + 1;
                    while (end < pitches.length && Math.abs(pitches[end] - pitches[i]) < 0.15) end++;
                    if (pitches[i] > 0.15 && end - i >= 9) for (let k = i; k < end; k++) isEven.add(sorted[k + 1]);
                    i = end;
                }
                for (const piece of sorted) {
                    const last = chain[chain.length - 1];
                    if (last && piece.from - last.to > Math.max(1, Math.min(8, (last.to - last.from) * 2.2))) {
                        if (isEven.has(piece)) evenly = true;
                        else close();
                    }
                    chain.push(piece);
                }
                close();
            }
        }
    }
    // Rows of them close under each other are a pattern, not lines
    for (const { rule, pieces } of sparse.filter(line => sparse.filter(other => other.horizontal === line.horizontal && Math.abs(other.at - line.at) < 9 && other.from < line.to && other.to > line.from).length > 2)) {
        joined.splice(joined.indexOf(rule), 1);
        for (const piece of pieces) used.delete(piece);
    }
    return { rules: [...rules.filter(rule => !used.has(rule)), ...joined], drawings: drawings.filter(drawing => !used.has(drawing)) };
}

/** Rules in order of their position, those within `tolerance` of the one before in one group */
function levelRules(rules, tolerance) {
    const groups = [];
    for (const rule of [...rules].sort((a, b) => a.at - b.at)) {
        const group = groups[groups.length - 1];
        if (group && rule.at - group[group.length - 1].at <= tolerance) group.push(rule);
        else groups.push([rule]);
    }
    return groups;
}

/** The line some pieces in a row make, or null if they aren't alike, evenly apart and four or more */
function dashedRule(pieces, horizontal) {
    // (The edge two cells share can be drawn for each of them, one on the other)
    const chain = pieces.filter((piece, i) => i === 0 || piece.from - pieces[i - 1].from > 0.1 || Math.abs(piece.to - pieces[i - 1].to) > 0.1);
    if (chain.length < 4) return null;
    const lengths = chain.map(({ from, to }) => to - from);
    const length = median(lengths);
    const gaps = chain.slice(1).map((piece, i) => piece.from - chain[i].to).filter(gap => gap > 0.05);
    const gap = median(gaps);
    const share = (values, usual) => values.filter(value => Math.abs(value - usual) <= Math.max(0.3, usual * 0.3)).length;
    if (gaps.length < chain.length * 0.5 || gap < length * 0.15 || share(lengths, length) < lengths.length * 0.6 || share(gaps, gap) < gaps.length * 0.6) return null;
    const { color, order, path } = chain[0].source;
    const thickness = median(chain.map(piece => piece.thickness));
    return {
        horizontal, at: sum(chain.map(({ at }) => at)) / chain.length, from: chain[0].from, to: most(chain.map(({ to }) => to)),
        thickness, color, order, path, paths: pieces.map(({ source }) => source.path), style: length <= thickness * 1.5 ? 'dotted' : 'dashed'
    };
}

// ---- Lines -----------------------------------------------------------------------------------

/** A page's letters by the height they stand at, to find those next to a line quickly */
class LetterRows {
    constructor(chars) {
        this.rows = new Map();
        for (const char of chars) {
            if (char.text === ' ') continue;
            const key = Math.floor(char.y / 16);
            if (!this.rows.has(key)) this.rows.set(key, []);
            this.rows.get(key).push(char);
        }
    }

    /** The letters whose baselines are from one height to another */
    between(from, to) {
        const found = [];
        for (let key = Math.floor(from / 16); key <= Math.floor(to / 16); key++) {
            for (const char of this.rows.get(key) || []) if (isBetween(char.y, from, to)) found.push(char);
        }
        return found;
    }

    /** The letters whose middle is in a box */
    inBox(box) {
        return this.between(box.y0, box.y1 + 40).filter(char => isInBox(box, ...letterPoint(char)));
    }
}

/**
 * Filled bars too thick for a line of their own that are a table's lines: both their ends meet
 * another bar or line going the other way. A thin shaded row has lines along it instead.
 */
function thickRules(page, letters) {
    const bars = page.fills.filter(fill => !fill.isClear && isBetween(Math.min(boxWidth(fill), boxHeight(fill)), MAX_RULE_THICKNESS, MAX_THICK_RULE) &&
        Math.max(boxWidth(fill), boxHeight(fill)) >= Math.min(boxWidth(fill), boxHeight(fill)) * 2.5);
    if (bars.length < 2 || bars.length > 3000) return [];
    const rules = bars.map(fill => {
        const horizontal = boxWidth(fill) > boxHeight(fill);
        const [x, y] = boxCenter(fill);
        return {
            horizontal, at: horizontal ? y : x, from: horizontal ? fill.x0 : fill.y0, to: horizontal ? fill.x1 : fill.y1,
            thickness: Math.min(boxWidth(fill), boxHeight(fill)), color: fill.color, parts: [fill]
        };
    });
    const all = [...rules, ...page.rules];
    // A strip along all of a larger area of its color is part of that
    const isPart = ({ parts: [strip], horizontal, thickness }) => page.fills.some(fill => fill !== strip && fill.color === strip.color &&
        Math.min(boxWidth(fill), boxHeight(fill)) > thickness * 1.2 && boxesTouch(fill, strip, 0.3) &&
        (horizontal ? Math.min(fill.x1, strip.x1) - Math.max(fill.x0, strip.x0) : Math.min(fill.y1, strip.y1) - Math.max(fill.y0, strip.y0)) > (horizontal ? boxWidth(strip) : boxHeight(strip)) * 0.9);
    const [across, down] = [true, false].map(horizontal => new RuleRows(all.filter(rule => rule.horizontal === horizontal)));
    return rules.filter(rule => {
        const others = rule.horizontal ? down : across;
        const reach = rule.thickness / 2 + 1;
        const meets = end => others.near(end, reach).some(other => other.from <= rule.at + reach && other.to >= rule.at - reach &&
            Math.abs(end - other.at) <= Math.max(reach, other.thickness / 2 + 1));
        const alongside = [-1, 1].every(side => (rule.horizontal ? across : down).near(rule.at + side * rule.thickness / 2, 0.8)
            .some(other => other.thickness <= MAX_RULE_THICKNESS && other.from <= rule.from + 2 && other.to >= rule.to - 2));
        return meets(rule.from) && meets(rule.to) && !alongside && letters.inBox(rule.parts[0]).length === 0 && !isPart(rule);
    });
}

/** Rules of one direction by position, to find those near a place without going through all */
class RuleRows {
    constructor(rules) {
        this.rules = [...rules].sort((a, b) => a.at - b.at);
    }

    near(at, reach) {
        let [low, high] = [0, this.rules.length];
        while (low < high) {
            const middle = (low + high) >> 1;
            if (this.rules[middle].at < at - reach) low = middle + 1;
            else high = middle;
        }
        const found = [];
        for (; low < this.rules.length && this.rules[low].at <= at + reach; low++) found.push(this.rules[low]);
        return found;
    }
}

/**
 * Join the rules that carry each other on: borders are often drawn cell by cell
 * @returns {Array<Object>} Rules with parts: the page's own rules they are made of
 */
function joinRules(rules) {
    const joined = [];
    for (const horizontal of [true, false]) {
        for (const row of levelRules(rules.filter(rule => rule.horizontal === horizontal), 0.6)) {
            const open = [];
            for (const rule of row.sort((a, b) => a.from - b.from)) {
                const parts = rule.parts || [rule];
                const last = open.find(other => rule.from <= other.to + RULE_JOIN && other.color === rule.color &&
                    Math.abs(other.thickness - rule.thickness) <= Math.max(0.3, other.thickness * 0.3));
                if (!last) {
                    open.push({ ...rule, parts: [...parts] });
                    continue;
                }
                // The longest piece says how the line is drawn
                if (rule.to - rule.from > last.longest) Object.assign(last, { style: rule.style, longest: rule.to - rule.from });
                last.to = Math.max(last.to, rule.to);
                last.longest = last.longest || last.to - last.from;
                last.parts.push(...parts);
            }
            for (const rule of open) joined.push(rule);
        }
    }
    return joined.filter(rule => rule.to - rule.from > RULE_JOIN);
}

/**
 * Whether a line underlines or strikes out the words it runs along: it begins and ends where they
 * do. A border with text on it goes on to the lines at the cell's sides.
 */
function isTextRule(rule, letters, across, down) {
    if (!rule.horizontal || rule.thickness > 2.5) return false;
    const own = letters.between(rule.at - 40, rule.at + 40).filter(char => {
        const height = (char.y - rule.at) / char.size;
        const middle = (char.x0 + char.x1) / 2;
        return ((height > 0.15 && height < 0.5) || (height <= 0.05 && height > -0.35)) && middle > rule.from - 0.5 && middle < rule.to + 0.5;
    });
    if (own.length === 0) return false;
    const [start, end] = [least(own.map(char => char.x0)), most(own.map(char => char.x1))];
    const { size } = own[0];
    const touches = (at, own) => down.near(at, 0.7).some(other => other.from <= own.at + 0.7 && other.to >= own.at - 0.7);
    if (Math.abs(rule.from - start) > 1.5 || rule.to - end < -1.5 || rule.to - end > size * 0.35) {
        // One all along a cell, and the cell's own line right under it
        return Math.abs(rule.from - start) <= RULE_JOIN && !touches(rule.from, rule) && !touches(rule.to, rule) &&
            across.near(rule.at + 2.5, 2.3).some(other => other.from < rule.from && other.to > rule.to);
    }
    return !(touches(rule.from, rule) && touches(rule.to, rule));
}

/** The lines of a table's grid in one direction: positions, each with the rules on it */
function gridLines(rules) {
    return levelRules(rules, RULE_JOIN).map(own => ({ at: sum(own.map(rule => rule.at)) / own.length, rules: own }));
}

/** How much of a stretch some rules cover, overlaps counted once */
function coveredLength(rules, start, end) {
    let covered = 0;
    let reached = start;
    for (const { from, to } of [...rules].sort((a, b) => a.from - b.from)) {
        covered += Math.max(0, Math.min(to, end) - Math.max(from, reached));
        reached = Math.max(reached, Math.min(to, end));
    }
    return covered;
}

/**
 * A table from the lines of its grid
 * @param {Array<{at: number, rules: Array<Object>}>} across - From the top down
 * @param {Array<{at: number, rules: Array<Object>}>} down - From left to right
 */
function makeTable(across, down) {
    const [xs, ys] = [down.map(({ at }) => at), across.map(({ at }) => at)];
    const all = [...across, ...down].flatMap(({ rules }) => rules).filter(rule => !rule.virtual);
    return {
        x0: xs[0], x1: xs[xs.length - 1], y0: ys[0], y1: ys[ys.length - 1], xs, ys, across, down, inner: [],
        rules: new Set(all.flatMap(rule => rule.parts || [rule])),
        /** The rule along a line of the grid, by its number, from one place to another; or null */
        has(horizontal, index, start, end) {
            const own = (horizontal ? across : down)[index].rules.filter(rule => rule.to > start && rule.from < end);
            const enough = (end - start) * 0.6;
            const drawn = own.filter(rule => !rule.virtual);
            if (coveredLength(drawn, start, end) <= enough) return coveredLength(own, start, end) > enough ? { virtual: true } : null;
            const rule = drawn.reduce((a, b) => (b.thickness > a.thickness ? b : a));
            // Two thin lines side by side, both all along it, are a double one
            const lines = levelRules(drawn, 0.5).filter(line => coveredLength(line, start, end) > enough);
            const isDouble = lines.length > 1 && rule.thickness <= 2 && lines[1][0].at - lines[0][0].at > rule.thickness * 1.5;
            return isDouble ? { ...rule, style: 'double' } : rule;
        }
    };
}

/**
 * Take the lines of a grid with nothing between them, as double borders have, for one line
 * @param {function(number, number): boolean} isEmpty - Whether nothing is between two positions
 */
function joinDoubleLines(lines, isEmpty, reach) {
    const result = [];
    lines.forEach((line, i) => {
        const last = result[result.length - 1];
        if (!last || line.at - last.end > reach || !isEmpty(last.end, line.at)) {
            result.push({ at: line.at, start: line.at, end: line.at, rules: line.rules });
            return;
        }
        last.end = line.at;
        last.rules = [...last.rules, ...line.rules];
        // Outside, the table ends at its outer line
        last.at = last === result[0] ? last.start : (i === lines.length - 1 ? last.end : (last.start + last.end) / 2);
    });
    return result.map(({ at, rules }) => ({ at, rules }));
}

/**
 * The table some rules that meet make, or null
 * @param {Array<Object>} rules - See joinRules
 * @param {LetterRows} letters - The page's letters
 * @param {number} [reach] - How far apart two lines with nothing between them may be and still be one
 */
function gridOf(rules, page, letters, reach = DOUBLE_LINE) {
    let across = gridLines(rules.filter(rule => rule.horizontal));
    let down = gridLines(rules.filter(rule => !rule.horizontal));
    const endsOf = lines => lines.map(({ rules: own }) => ({ from: least(own.map(rule => rule.from)), to: most(own.map(rule => rule.to)) }));
    // A table open at its sides ends where most of its lines across do
    const [starts, ends] = [endsOf(across).map(({ from }) => from), endsOf(across).map(({ to }) => to)];
    const open = at => ({ at, rules: [] });
    const agreeing = (values, at) => values.filter(value => Math.abs(value - at) <= RULE_JOIN).length;
    if (across.length >= 2) {
        // (Beside a cell over several rows most of them end at its side, but not the first and the last)
        const last = across.length - 1;
        const isClosed = values => Math.abs(values[0] - values[last]) <= RULE_JOIN;
        const from = isClosed(starts) && last > 1 ? Math.min(starts[0], median(starts)) : median(starts);
        const to = isClosed(ends) && last > 1 ? Math.max(ends[0], median(ends)) : median(ends);
        const isShared = (values, at) => agreeing(values, at) >= Math.max(2, isClosed(values) && last > 1 ? 0 : across.length * 0.5);
        if (isShared(starts, from) && (down.length === 0 || from < down[0].at - 10)) down = [open(from), ...down];
        if (isShared(ends, to) && to > down[down.length - 1].at + 10) down = [...down, open(to)];
    }
    // And one open at its top or foot, as at a page's end, where most of its lines down do
    if (down.length >= 2) {
        const [x0, x1] = [down[0].at, down[down.length - 1].at];
        const upright = endsOf(down.filter(({ rules: own }) => own.length > 0));
        for (const isTop of [true, false]) {
            const values = upright.map(({ from, to }) => (isTop ? from : to));
            const at = heaviestGroup(values.map(value => [value, 1]), 2).value;
            const edge = across.length > 0 ? across[isTop ? 0 : across.length - 1].at : null;
            // (With none at its sides, the one between two columns tells it if several rows have a line)
            const fewest = upright.length === 1 && across.length > 2 ? 1 : 2;
            if (agreeing(values, at) < Math.max(fewest, upright.length * 0.5) || (edge !== null && (isTop ? edge - at : at - edge) <= 5)) continue;
            const strip = isTop ? { x0, x1, y0: at, y1: edge === null ? Infinity : edge } : { x0, x1, y0: edge === null ? at - 1 : edge, y1: at };
            if (edge !== null && letters.inBox(strip).length === 0) continue;
            across = isTop ? [open(at), ...across] : [...across, open(at)];
        }
    }
    if (across.length < 2 || down.length < 2) return null;

    const box = { x0: down[0].at, x1: down[down.length - 1].at, y0: across[0].at, y1: across[across.length - 1].at };
    // Text between two lines, or a strip with a color of its own, makes them a row or a column
    const inside = letters.inBox(box).map(letterPoint);
    const isEmpty = index => (from, to) => !inside.some(point => isBetween(point[index], from, to)) &&
        !page.fills.some(fill => (index === 0 ? isBetween(fill.x0, from - 1, to) && isBetween(fill.x1, from, to + 1) && boxHeight(fill) > boxHeight(box) * 0.5 && boxesTouch(fill, box)
            : isBetween(fill.y0, from - 1, to) && isBetween(fill.y1, from, to + 1) && boxWidth(fill) > boxWidth(box) * 0.5 && boxesTouch(fill, box)));
    [across, down] = [joinDoubleLines(across, isEmpty(1), reach), joinDoubleLines(down, isEmpty(0), reach)];
    if (across.length < 2 || down.length < 2) return null;
    const table = makeTable(across, down);
    if (boxWidth(table) < 20 || boxHeight(table) < 8) return null;
    // A drawing of lines (a chart) has far more of them than cells with text
    return (across.length - 1) * (down.length - 1) > 4000 || down.length > MAX_TABLE_COLUMNS + 1 ? null : table;
}

/**
 * Gather the rules that meet, directly or through others
 * @returns {Array<Array<Object>>}
 */
function meetingRules(rules) {
    const parent = rules.map((rule, i) => i);
    const find = i => {
        while (parent[i] !== i) i = parent[i] = parent[parent[i]];
        return i;
    };
    const numbered = rules.map((rule, i) => ({ ...rule, i }));
    const [across, down] = [new RuleRows(numbered.filter(rule => rule.horizontal)), new RuleRows(numbered.filter(rule => !rule.horizontal))];
    for (const h of across.rules) {
        for (const v of down.near((h.from + h.to) / 2, (h.to - h.from) / 2 + RULE_JOIN)) {
            if (h.at >= v.from - RULE_JOIN && h.at <= v.to + RULE_JOIN) parent[find(h.i)] = find(v.i);
        }
    }
    const groups = new Map();
    rules.forEach((rule, i) => {
        const root = find(i);
        if (!groups.has(root)) groups.set(root, []);
        groups.get(root).push(rule);
    });
    return [...groups.values()].flatMap(partFrame);
}

/**
 * Part a frame drawn close under the top, or beside another side, of a larger one from it: nothing of it
 * touches the larger one, and it comes near on that side only. The cells of a table with double borders
 * are such frames too, but each has a line of the table or of the next cell on every side.
 * @param {Array<Object>} group - Rules that meet, see meetingRules
 * @returns {Array<Array<Object>>} The group, or its frame and the rest of it
 */
function partFrame(group) {
    if (group.length < 8 || group.length > 400) return [group];
    const [across, down] = [group.filter(rule => rule.horizontal), group.filter(rule => !rule.horizontal)];
    const isAt = (a, b) => Math.abs(a - b) <= 0.8;
    const closes = (rule, from, to) => isAt(rule.from, from) && isAt(rule.to, to);
    const outer = { x0: least(down.map(({ at }) => at)), x1: most(down.map(({ at }) => at)), y0: least(across.map(({ at }) => at)), y1: most(across.map(({ at }) => at)) };
    for (const top of across) {
        const [left, right] = [top.from, top.to].map(x => down.find(rule => isAt(rule.at, x) && isAt(rule.from, top.at)));
        if (!left || !right || left === right || !isAt(left.to, right.to)) continue;
        const bottom = across.find(rule => rule !== top && isAt(rule.at, left.to) && closes(rule, top.from, top.to));
        const box = { x0: left.at, x1: right.at, y0: top.at, y1: left.to };
        if (!bottom || !isWithin(box, outer) || boxWidth(box) < 20 || boxHeight(box) < 8) continue;
        const own = group.filter(rule => isWithin(ruleBox(rule), growBox(box, 0.8)));
        const others = group.filter(rule => !own.includes(rule));
        if (others.some(rule => boxesTouch(ruleBox(rule), box, 0.8))) continue;
        // How far the next line outside is, on each side
        const isLevel = (rule, from, to) => rule.from < to && rule.to > from;
        const rows = others.filter(rule => rule.horizontal && isLevel(rule, box.x0, box.x1));
        const columns = others.filter(rule => !rule.horizontal && isLevel(rule, box.y0, box.y1));
        const room = [least(rows.filter(({ at }) => at < box.y0).map(({ at }) => box.y0 - at)), least(rows.filter(({ at }) => at > box.y1).map(({ at }) => at - box.y1)),
            least(columns.filter(({ at }) => at < box.x0).map(({ at }) => box.x0 - at)), least(columns.filter(({ at }) => at > box.x1).map(({ at }) => at - box.x1))];
        if (room.every(value => value < Infinity) && room.filter(value => value > DOUBLE_LINE * 1.5).length >= 3) return [own, ...partFrame(others)];
    }
    return [group];
}

// ---- Tables ruled in part, or only shaded ----------------------------------------------------

const columnEdges = new WeakMap(); // See isColumnGap
// What stands before an item of a list
const ITEM_NUMBER = /^(?:[\p{L}\p{N}]{1,3}[.):-]+|\P{L}?)$/u;

/**
 * Whether a space hardly wider than one between words parts two columns, as where the text of a cell
 * fills it: two other lines near have a wide space that starts or ends there, or begin there, or have
 * one just like it that isn't the space after an item's number. One no wider than the margins of two
 * cells can leave takes four lines of different words that have it at the very same place.
 */
function isColumnGap(lines, line, from, to) {
    if (!columnEdges.has(lines)) {
        const edges = [];
        for (const { words, size, y } of lines) {
            edges.push({ y, from: -Infinity, to: words[0].x0, isWide: true, isMarker: false });
            words.slice(1).forEach((word, i) => { if (word.x0 - words[i].x1 >= size * 0.4) edges.push({ y, from: words[i].x1, to: word.x0, texts: [words[i].text, word.text], isNarrow: word.x0 - words[i].x1 < size * 0.55, isWide: word.x0 - words[i].x1 >= size * 0.9, isMarker: ITEM_NUMBER.test(words[i].text) }); });
        }
        columnEdges.set(lines, edges);
    }
    const near = columnEdges.get(lines).filter(edge => Math.abs(edge.y - line.y) > line.size * 0.5 && Math.abs(edge.y - line.y) < line.size * 20);
    if (to - from < line.size * 0.55) {
        const alike = near.filter(edge => !edge.isMarker && edge.texts && Math.abs(edge.from - from) <= 0.7 && Math.abs(edge.to - to) <= 0.7);
        return alike.length > 2 && [0, 1].every(side => new Set(alike.map(({ texts }) => texts[side])).size > 1);
    }
    const isAt = (a, b) => Math.abs(a - b) <= 1.5;
    // (Of an item's number, the lines under its first one begin there)
    const [marker] = line.words.filter(word => isAt(word.x1, from));
    const isItem = marker === line.words[0] && ITEM_NUMBER.test(marker.text);
    return near.filter(edge => edge.isWide && (edge.from > -Infinity || !isItem) && isAt(edge.to, to)).length > 1 || near.filter(edge => edge.isWide && isAt(edge.from, from)).length > 1 ||
        near.filter(edge => !edge.isMarker && !edge.isNarrow && isAt(edge.from, from) && isAt(edge.to, to)).length > 1;
}

/**
 * A word as two where its letters change between bold and not at the very place at which two other
 * lines near start again after a wide space: a label that fills its column, and touches the value beside it
 */
function columnWords(lines, line, word) {
    const { chars } = word;
    const at = chars ? chars.findIndex((char, i) => i > 0 && Boolean(char.bold) !== Boolean(chars[i - 1].bold)) : -1;
    if (at < 0) return [word];
    const { x0 } = chars[at];
    const isStart = ({ y, size, words }) => Math.abs(y - line.y) > line.size * 0.5 && Math.abs(y - line.y) < line.size * 20 &&
        words.some((other, i) => i > 0 && Math.abs(other.x0 - x0) <= 0.7 && other.x0 - words[i - 1].x1 >= size * 0.9);
    if (lines.filter(isStart).length < 2) return [word];
    const partOf = own => ({ ...word, chars: own, text: own.map(char => char.text).join(''), x0: own[0].x0, x1: most(own.map(char => char.x1)) });
    return [partOf(chars.slice(0, at)), { ...partOf(chars.slice(at)), isParted: true }];
}

/**
 * The stretches of a line in a table that text fills: words no further apart than words are
 * @param {Array<Object>} lines - The page's lines
 * @param {Object} box - Only the words in it count
 * @param {Array<Object>} [around] - The lines that tell its columns, where `lines` are only some of the page's
 * @returns {Array<{y: number, size: number, spans: Array<{from: number, to: number, words: Array<Object>}>}>}
 */
function textSpans(lines, box, around = lines) {
    const result = [];
    for (const line of lines) {
        const y = line.y - line.size / 3;
        if (y <= box.y0 || y >= box.y1) continue;
        const spans = [];
        for (const word of line.words.flatMap(own => columnWords(around, line, own))) {
            const middle = (word.x0 + word.x1) / 2;
            if (middle <= box.x0 - 1 || middle >= box.x1 + 1) continue;
            const last = spans[spans.length - 1];
            const gap = last ? word.x0 - last.to : 0;
            if (last && !word.isParted && gap < line.size * 0.9 && !(gap >= line.size * 0.4 && isColumnGap(around, line, last.to, word.x0))) {
                last.to = Math.max(last.to, word.x1);
                last.words.push(word);
            } else {
                // (The columns are apart, though their texts are not)
                if (word.isParted) last.to = Math.max(last.from, Math.min(last.to, word.x0 - line.size * 0.4));
                spans.push({ from: word.x0, to: word.x1, words: [word] });
            }
        }
        if (spans.length > 0) result.push({ y: line.y, size: line.size, spans });
    }
    return result;
}

/** Part the spans of lines between two words at some positions, unless a word lies across one */
function cutSpans(lines, xs) {
    const sorted = [...xs].sort((a, b) => a - b);
    for (const line of lines) {
        line.spans = line.spans.flatMap(span => {
            const at = sorted.filter(x => span.words.some(word => word.x1 <= x + 1) && span.words.some(word => word.x0 >= x - 1) && span.words.every(word => word.x1 <= x + 1 || word.x0 >= x - 1));
            const parts = [-Infinity, ...at].map((x, i) => span.words.filter(word => word.x0 >= x - 1 && (i === at.length || word.x1 <= at[i] + 1)));
            return at.length === 0 ? [span] : parts.filter(words => words.length > 0).map(words => ({ from: words[0].x0, to: words[words.length - 1].x1, words }));
        });
    }
    return lines;
}

/**
 * Part the spans of lines at some columns; where there is only a space between two words, not in a text over
 * several columns: the second word then stands level with other texts of its column
 */
function cutAtColumns(lines, xs) {
    const others = lines.flatMap(({ spans }) => spans);
    for (const line of cutSpans(lines, xs)) {
        line.spans = line.spans.reduce((spans, span) => {
            const last = spans[spans.length - 1];
            const isOne = last && span.from - last.to < line.size * 0.4 && !others.includes(span) && !isLevelWith(span, others.filter(({ words }) => !words.includes(span.words[0])));
            if (isOne) spans[spans.length - 1] = { from: last.from, to: span.to, words: [...last.words, ...span.words] };
            else spans.push(span);
            return spans;
        }, []);
    }
    return lines;
}

/** Part the spans of lines where a text that fills its column comes as near to the next one's as a word, but most other lines have a wide gap */
function cutFullCells(lines) {
    const parted = lines.filter(({ spans }) => spans.length > 1);
    const isGap = x => parted.filter(({ spans }) => spans.some((span, i) => i > 0 && spans[i - 1].to <= x && span.from >= x)).length > Math.max(1, parted.length * 0.6);
    const xs = parted.flatMap(({ spans }) => spans.flatMap(({ words }) => words.slice(1).map((word, i) => (words[i].x1 + word.x0) / 2))).filter(isGap);
    return xs.length === 0 ? lines : cutAtColumns(lines, xs);
}

/** Spans joined where they overlap or nearly touch */
function joinSpans(spans, gap) {
    const result = [];
    for (const { from, to } of [...spans].sort((a, b) => a.from - b.from)) {
        const last = result[result.length - 1];
        if (last && from - last.to < gap) last.to = Math.max(last.to, to);
        else result.push({ from, to });
    }
    return result;
}

/** The lines with the texts of each column as one: a space beside other rows' gaps can part a text too */
function joinCells(lines, xs) {
    return lines.map(line => {
        const spans = [];
        for (const span of line.spans) {
            const last = spans[spans.length - 1];
            if (last && !xs.some(x => last.from < x - 1 && span.from >= x - 1)) spans[spans.length - 1] = { from: last.from, to: span.to, words: [...last.words, ...span.words] };
            else spans.push(span);
        }
        return { ...line, spans };
    });
}

/**
 * Which lines of a table's text only carry on the ones above them, in cells too narrow for these:
 * each of their texts stands under one its first word had no room beside, even in a cell no wider
 * than the column's widest text, or than the next column leaves it if that one's texts start level
 * @param {Array<Object>} lines - See textSpans
 * @param {Array<number>} xs - Where the columns part
 * @returns {Array<boolean>}
 */
function carriedOn(lines, xs) {
    const columnOf = span => xs.filter(x => span.from >= x - 1).length;
    // A title across the columns tells nothing about their width
    const isWithin = span => !xs.some(x => span.from < x - 1 && span.to > x + 1);
    const widest = [];
    const starts = [];
    for (const span of lines.flatMap(line => line.spans).filter(isWithin)) {
        const column = columnOf(span);
        widest[column] = Math.max(widest[column] || 0, span.to - span.from);
        (starts[column] = starts[column] || []).push(span.from);
    }
    xs.forEach((x, i) => {
        if (!starts[i] || !starts[i + 1]) return;
        const [own, next] = [least(starts[i]), least(starts[i + 1])];
        const isLevel = starts[i + 1].filter(from => from - next < 1).length >= Math.max(3, starts[i + 1].length * 0.7);
        if (isLevel) widest[i] = Math.max(widest[i], x - 5.4 - own);
    });
    const isValue = ({ words }) => words.every(({ text }) => /^(?:[\d.,/%-]+|TL|[₺$€])$/.test(text));
    return lines.map(({ spans, size }, i) => i > 0 && spans.every(span => {
        const above = lines[i - 1].spans.find(own => columnOf(own) === columnOf(span));
        return above && isWithin(above) && isWithin(span) && above.words.length > 1 && !(isValue(above) && isValue(span)) &&
            above.to - above.from + size * 0.2 + span.words[0].x1 - span.words[0].x0 > widest[columnOf(span)] - 0.5;
    }));
}

/**
 * Join a column that only the first or the last row has text in with the one next to it that is empty
 * there: the word before a total, or a heading that doesn't stand over any of its values, such as one
 * at the left over amounts at the right
 */
function joinLoneColumns(columns, rows) {
    const rowsOf = column => rows.filter(own => own.some(span => span.from < column.to && span.to > column.from));
    for (let i = 0; i < columns.length; i++) {
        const own = rowsOf(columns[i]);
        if (own.length !== 1 || ![rows[0], rows[rows.length - 1]].includes(own[0])) continue;
        const near = [i - 1, i + 1].filter(k => columns[k] && rowsOf(columns[k]).length > 1 && !rowsOf(columns[k]).includes(own[0]));
        // Between two it could belong to either
        if (near.length !== 1) continue;
        const at = Math.min(i, near[0]);
        columns = [...columns.slice(0, at), { from: columns[at].from, to: columns[at + 1].to }, ...columns.slice(at + 2)];
        i = -1;
    }
    return columns;
}

/**
 * Where the columns of some rows part: the empty strips that run through all rows with text in two
 * places or more. Rows with one text, such as a title or a total, may lie across them.
 * @param {Array<Array<Object>>} rows - Each row's lines, see textSpans
 * @returns {?{xs: Array<number>, isCrossed: function(Array<Object>, number): boolean}} The positions,
 *   and whether a row's text lies across one; null where the text isn't in columns
 */
function textColumns(rows) {
    const filled = rows.filter(lines => lines.length > 0);
    const size = median(filled.flatMap(lines => lines.map(line => line.size)));
    const spansOf = lines => joinSpans(lines.flatMap(line => line.spans), size * 0.38);
    const spans = rows.map(spansOf);
    const parted = spans.filter(own => own.length > 1);
    if (parted.length < 2) return null;
    const columnsOf = own => joinLoneColumns(joinSpans(own.flat(), size * 0.38), own);
    let columns = columnsOf(parted);
    let gaps = null;
    if (parted.length > 3) {
        // The word before a total, at the end of a cell over several columns, can come close to the next one's heading
        const last = parted[parted.length - 1];
        const others = columnsOf(parted.slice(0, -1));
        const isParted = (own, { from, to }) => !own.some(column => column.from < from && column.to > to);
        if (others.length >= columns.length && last.length < others.length && others.some(({ to }, i) => i + 1 < others.length && !isParted(columns, { from: to, to: others[i + 1].from }))) {
            columns = others;
            gaps = columns.slice(1).map(({ from }, i) => ({
                from: most(last.map(span => span.to).filter(at => isBetween(at, columns[i].to, from - 1)), columns[i].to),
                to: least(last.map(span => span.from).filter(at => isBetween(at, columns[i].to + 1, from)), from)
            }));
        }
    }
    if (columns.length < 2 || columns.length > MAX_TABLE_COLUMNS) return null;
    const isIn = (span, column) => span.from < column.to && span.to > column.from;
    // Every column has to have text in more than one row
    if (columns.some(column => parted.filter(own => own.some(span => isIn(span, column))).length < 2)) return null;
    if (columns.length === 2) {
        // "DAVACI : Ad Soyad" and the items of a list are text at a tab, not a table
        const first = rows.flatMap(lines => lines.flatMap(line => line.spans.filter(span => isIn(span, columns[0]))));
        const second = rows.flatMap(lines => lines.flatMap(line => line.spans.filter(span => isIn(span, columns[1]))));
        const last = ({ words }) => words[words.length - 1].text;
        const labels = first.filter(span => /:$/.test(last(span)) || (span.words.length === 1 && LIST_MARKER.test(last(span)))).length;
        if (labels > first.length * 0.4 || second.filter(({ words }) => words[0].text.startsWith(':')).length > second.length * 0.4) return null;
    }
    const xs = columns.slice(1).map((column, i) => (gaps ? gaps[i] : { from: columns[i].to, to: column.from })).map(({ from, to }) => to - Math.min(5, (to - from) / 2));
    // Single lines that only carry on a cell's text are no rows
    const carried = filled.every(lines => lines.length === 1) ? carriedOn(filled.flat(), xs).filter((isCarried, i) => isCarried && filled[i][0].spans.length === 1).length : 0;
    if (parted.length < (filled.length - carried) * 0.6) return null;
    return { xs, isCrossed: (lines, x) => spansOf(lines).some(span => span.from < x && span.to > x) };
}

/** Whether a line only has the rest of sentences, in other columns than the first: it begins no row */
const isRest = ({ spans }, start) => spans.every(({ from, words }) => from >= start && /^\p{Ll}/u.test(words[0].text));

/** Whether a line can carry on the one above: the first column has no text in it, or one whose first word had no room there or is written small */
function carriesOn({ spans: [first], size }, { spans: [above] }, start) {
    const [word] = first.words;
    return first.from >= start || /^\p{Ll}/u.test(word.text) || (above.from < start && above.to + word.x1 - word.x0 > start - size * 0.5);
}

/**
 * Where rows begin by the little room their cells have over and under them: all steps between lines
 * are either alike or wider, and every line after a wider one has text in the first column and another
 * (a remark in brackets explains the text above it), and the others can carry on the line above: rows
 * of one line differ a little in their steps too, by rounding
 * @returns {?Array<number>} The numbers of those lines, from 0; null where that isn't so
 */
function spacedRows(lines, start) {
    const steps = lines.slice(1).map((line, i) => line.y - lines[i].y);
    const smallest = least(steps);
    const begins = steps.map((step, i) => (step > smallest * 1.1 ? i + 1 : 0)).filter(Boolean);
    const isClear = steps.every(step => step <= smallest * 1.04 || step > smallest * 1.1);
    const isCarried = lines.every((line, i) => i === 0 || begins.includes(i) || carriesOn(line, lines[i - 1], start));
    return isClear && isCarried && begins.length > 1 && begins.length < steps.length && begins.every(i => lines[i].spans.length > 1 && lines[i].spans[0].from < start && !/^\(/.test(lines[i].spans[0].words[0].text)) ? [0, ...begins] : null;
}

/**
 * Where the rows of a table without lines between them begin, among the lines of its text: at a
 * wider step than its other lines have or, where all are alike, where the first column has a text
 * that doesn't carry on the one above
 * @param {Array<number>} xs - Where the columns part
 * @param {boolean} isParted - Whether lines part the columns: then a paragraph in one of them can
 *   have space above it too, and a row begins with text in the first or in more than one
 * @returns {Array<number>} The numbers of the lines that begin one, from 0
 */
function textRows(lines, xs, isParted) {
    const [start] = xs;
    const spaced = isParted ? null : spacedRows(lines, start);
    if (spaced) return spaced;
    const carried = isParted ? [] : carriedOn(lines, xs);
    const steps = lines.slice(1).map((line, i) => line.y - lines[i].y);
    const smallest = least(steps);
    const isEven = most(steps) <= smallest * 1.25;
    const begins = [0];
    for (let i = 1; i < lines.length; i++) {
        const [first, above] = [lines[i].spans[0], lines[i - 1].spans[0]];
        const isInFirst = first.from < start;
        // The word had no room left above
        const isFull = above.to + first.words[0].x1 - first.words[0].x0 > start - lines[i].size * 0.5;
        const goesOn = isInFirst && isFull && above.from < start && /^\p{Ll}/u.test(first.words[0].text) && !/[.:;]$/.test(above.words[above.words.length - 1].text);
        const canBegin = !isParted || isInFirst || lines[i].spans.length > 1;
        const isWrapped = carried[i] && lines[i].spans.length === 1;
        // A total can begin further in (between lines down, too, if its amount stands under another whole one)
        const [sum, amount] = [lines[i], lines[i - 1]].map(({ spans }) => spans[spans.length - 1]);
        // (There can be several, up to the last line)
        const isSum = lines.slice(i).every(({ spans }) => spans.length > 1 && spans[0].from >= start) && /^\p{Lu}/u.test(first.words[0].text) && sum.from < amount.to && sum.to > amount.from &&
            [sum, amount].every(({ words }) => WHOLE_VALUE.test(words.map(({ text }) => text).join(' ')));
        const isTotal = (!isParted || isSum) && !isInFirst && lines[i].spans.length > 1 && !carried[i] && !isRest(lines[i], start);
        // A label with its value begins one at any step wider than the least, if it carries nothing on
        // ("(Belirtiniz)" explains the one above)
        const isLabelled = !isParted && isInFirst && !/^\(/.test(first.words[0].text) && !goesOn && !carried[i] && lines[i].spans.length > 1 && steps[i - 1] > smallest * 1.12;
        if (isEven ? (isInFirst && !goesOn && !isWrapped) || isTotal : (steps[i - 1] > smallest * 1.25 && canBegin) || isLabelled) begins.push(i);
    }
    return begins;
}

/**
 * The rows of a table whose cells are centered from top to bottom: the lines with text in the first
 * column, each with the lines around it that have it as their middle
 * @returns {?Array<Array<Object>>}
 */
function centeredRows(lines, [start]) {
    const middles = lines.filter(({ spans }) => spans.length > 1 && spans[0].from < start);
    if (middles.length < 2 || middles.length === lines.length || lines.some(line => line.spans[0].from < start && !middles.includes(line))) return null;
    const rows = middles.map(() => []);
    for (const line of lines) {
        const steps = middles.map(({ y }) => Math.abs(y - line.y));
        const nearest = least(steps);
        // In the middle between two, as where labels stand beside the first lines of their values, it can be either's
        if (steps.filter(step => step - nearest < line.size * 0.1).length > 1) return null;
        rows[steps.indexOf(nearest)].push(line);
    }
    return rows.every((own, i) => Math.abs((own[0].y + own[own.length - 1].y) / 2 - middles[i].y) <= middles[i].size * 0.1) ? rows : null;
}

/**
 * Whether every line has a text of its own in each column but the first, where a name stands only beside
 * the first line it is for, such as a party beside its evidence and what became of each
 */
function isFilledList(lines, xs) {
    const columnOf = span => xs.filter(x => span.from >= x - 1).length;
    if (xs.length < 2 || lines.length < 3 || columnOf(lines[0].spans[0]) > 0) return false;
    return !carriedOn(lines, xs).includes(true) && lines.every(({ spans }) => new Set(spans.map(columnOf).filter(column => column > 0)).size === xs.length &&
        !spans.some(({ words }) => /^\p{Ll}/u.test(words[0].text)));
}

/**
 * The rows some lines of text between two lines of a table are, or null if they can as well be the
 * lines of one: each row has text in the first column and another, and no prose is cut
 * @param {boolean} [isRuled] - Whether lines part the columns: then a row of single lines can have nothing in the first
 * @returns {?Array<Array<Object>>}
 */
function tableRows(lines, xs, isRuled = false) {
    const centered = centeredRows(lines, xs);
    if (centered) return centered;
    const begins = textRows(lines, xs, false);
    const steps = lines.slice(1).map((line, i) => line.y - lines[i].y);
    const isEven = most(steps) <= least(steps) * 1.25;
    const isSingle = isRuled && begins.length === lines.length && lines.filter(({ spans }) => spans[0].from < xs[0]).length > 2;
    if (isFilledList(lines, xs)) return lines.map(line => [line]);
    if (begins.length < 3 || !begins.every((i, k) => lines[i].spans.length > 1 && (lines[i].spans[0].from < xs[0] || k === begins.length - 1 || (isSingle && k > 0)))) return null;
    // Where most of them can as well carry on the row above, they are the lines of a paragraph in each cell
    const carried = carriedOn(lines, xs);
    if (begins.filter(i => carried[i]).length > (begins.length - 1) / 2) return null;
    // or in one of them, where small letters begin the lines under several words
    const isProse = [-Infinity, ...xs].some((from, k) => {
        const inColumn = lines.map(({ spans }) => spans.find(span => span.from >= from - 1 && !(span.from >= xs[k] - 1)));
        return begins.filter(i => i > 0 && inColumn[i] && inColumn[i - 1] && inColumn[i - 1].words.length > 2 &&
            /^\p{Ll}/u.test(inColumn[i].words[0].text)).length > (begins.length - 1) / 2;
    });
    if (isProse) return null;
    if (isEven && !spacedRows(lines, xs[0]) && begins.length < lines.length * 0.8 && !lines.every((line, i) => carried[i] || begins.includes(i) || isRest(line, xs[0]))) return null;
    return begins.map((from, i) => lines.slice(from, begins[i + 1]));
}

/**
 * Whether the columns in a frame are texts to be read one after the other: in each, most lines end
 * where the next one's first word wouldn't have fitted
 * @param {Array<Object>} lines - See textSpans
 * @param {Array<number>} xs - Where the columns part
 * @param {number} [share] - How many of the lines end so
 */
function areProse(lines, xs, share = 0.7) {
    return [-Infinity, ...xs].every((start, i) => {
        const spans = lines.flatMap(line => line.spans.filter(({ from }) => from >= start && from < (i < xs.length ? xs[i] : Infinity)));
        const end = most(spans.map(span => span.to));
        const wraps = spans.slice(1).filter(({ words: [first] }, k) => spans[k].words.length > 1 && spans[k].to + first.x1 - first.x0 > end - 1.5).length;
        return spans.length >= 5 && wraps >= (spans.length - 1) * share;
    });
}

/**
 * The rows of prose side by side, such as claims beside the answers to them: on both sides of a strip
 * without text, paragraphs start level again and again, also where one side was left blank before
 * because its cell was the shorter one. In columns to be read one after the other, a paragraph starts
 * level with another only by chance, and the most start beside a line that goes on.
 * @param {Array<Object>} lines - See textSpans; the strip isn't crossed in them
 * @param {number} x - Where the strip is
 * @param {boolean} [isRuled] - Whether lines drawn around the text or across both sides show a table
 * @param {boolean} [isRest] - Whether they go on from rows on the page before, so that one is enough
 * @returns {?{rows: Array<Array<Object>>, end: number}} end: the number of the first line under the
 *   rows; null where the text isn't in rows
 */
function levelRows(lines, x, isRuled = false, isRest = false) {
    const sides = [span => span.to <= x, span => span.from >= x].map(isOn => lines.map(({ y, size, spans }, i) => {
        const own = spans.filter(isOn);
        return own.length === 0 ? null : { i, y, size, to: own[own.length - 1].to, words: own.flatMap(({ words }) => words) };
    }).filter(Boolean));
    if (sides.some(own => own.length < 2) || Math.abs(sides[0][0].y - sides[1][0].y) > 1.5) return null;
    const steps = sides.flatMap(own => own.slice(1).map((line, k) => line.y - own[k].y).filter((step, k) => step > own[k].size * 0.9));
    if (steps.length === 0) return null;
    const pitch = least(steps);
    const isBold = ({ words }) => words.every(({ chars }) => chars.every(char => char.bold));
    for (const own of sides) {
        const right = most(own.map(({ to }) => to));
        own.forEach((line, k) => {
            const above = own[k - 1];
            line.step = above ? line.y - above.y : 0;
            if (!above) return;
            const [first, last] = [line.words[0], above.words[above.words.length - 1]];
            const isEnd = /[.:;!?]["”’)]?$/.test(last.text);
            const hadRoom = above.to + above.size * 0.25 + first.x1 - first.x0 < right - 1.5;
            const isOpen = !isEnd && /^["“”'‘(]?\p{Ll}/u.test(first.text);
            line.starts = !isOpen && (line.step > pitch * 1.35 || hadRoom);
            line.canStart = line.starts || (isEnd && /^["“(]?[\p{Lu}\d]/u.test(first.text)) || (k === 1 && isBold(above) && !isBold(line));
        });
    }
    const levelWith = (line, others, reach) => others.find(other => Math.abs(other.y - line.y) <= reach);
    const begins = [0];
    const gaps = [];
    let [uneven, against] = [0, 0];
    const yBefore = i => lines[i].y - lines[i - 1].y;
    let end = lines.length;
    const rowGap = () => least([...gaps, Infinity]);
    for (let i = 1; i < lines.length; i++) {
        const [a, b] = sides.map(own => own.find(line => line.i === i));
        const own = a || b;
        if (!own) continue;
        const other = (a && b) || levelWith(own, sides[a ? 1 : 0], 1.5);
        if (other && other.i < i) continue;
        // (A little more room on both sides at once is a row's, however little)
        const isRoomy = other && [own, other].every(({ step }) => step > pitch * 1.15);
        if (other && own.canStart && other.canStart && (own.starts || other.starts || isRoomy)) {
            begins.push(i);
            gaps.push(yBefore(i));
            if (Math.abs(own.step - other.step) > pitch * 0.5) uneven++;
        } else if (!other && own.starts && gaps.length > 0 && yBefore(i) > Math.max(rowGap() * 1.2, pitch * 1.35)) {
            // Further below both sides than a row is: text of the page's whole width
            end = i;
            break;
        } else {
            for (const [line, others] of [[a, sides[1]], [b, sides[0]]]) {
                const beside = line && line.starts && levelWith(line, others, pitch * 0.6);
                if (beside && !beside.canStart) against++;
            }
        }
    }
    const count = begins.length - 1;
    const isHeaded = sides.every(([first, second]) => isBold(first) && !isBold(second));
    const isRows = isRest ? against <= count / 3 : isRuled ? count >= 1 && (count > 1 || uneven > 0) && against <= count / 3
        : against <= count / 5 && ((count >= 2 && uneven > 0) || (count >= 3 && isHeaded));
    if (!isRows) return null;
    const rows = begins.map((from, k) => lines.slice(from, Math.min(end, begins[k + 1] ?? end)));
    // The first row can be the table's heading; headings again and again belong to the texts under them
    const isHeading = row => row.length === 1 && row[0].spans.every(isBold);
    const isEach = rows.filter(isHeading).length > 1;
    return { rows: rows.reduce((all, row, k) => (isEach && k > 0 && isHeading(rows[k - 1]) && !isHeading(row) ? [...all.slice(0, -1), [...rows[k - 1], ...row]] : [...all, row]), []), end };
}

/** The rows of prose (see levelRows) that one of the strips between a table's columns shows best */
function proseRows(lines, xs) {
    return xs.map(x => levelRows(lines, x, true)).filter(found => found && found.end === lines.length && found.rows.length > 1)
        .reduce((best, { rows }) => (!best || rows.length > best.length ? rows : best), null);
}

/**
 * The rows of a table of which only some have the text of their first column in the middle of the others'
 * lines, and the rest at their first line (where it can have been put, see PdfParser.levelRows)
 * @returns {?Array<Array<Object>>}
 */
function mixedRows(lines, xs) {
    const [start] = xs;
    const heads = lines.flatMap((line, i) => (line.spans[0].from < start ? [i] : []));
    if (heads.length < 3 || lines.length > 300 || heads.filter(i => lines[i].spans.length < 2).length > heads.length / 2) return null;
    const isEven = (from, head, to) => Math.abs((lines[from].y + lines[to - 1].y) / 2 - lines[head].y) <= lines[head].size * 0.1;
    // No further from the line above than from the one below, a line begins no row that carries on the text
    // above, nor where every label can as well stand at its row's first line
    const carried = carriedOn(lines, xs);
    const isCarried = i => (carried[i] || heads[0] === 0) && lines[i].y - lines[i - 1].y <= (lines[i + 1].y - lines[i].y) * 1.1;
    let tries = 2000;
    // Which line each row ends before, from the k-th on, that one beginning at `from`
    const ends = (k, from) => {
        const last = k === heads.length - 1;
        const next = last ? lines.length : heads[k + 1];
        const isWhole = to => from === heads[k] || (!isCarried(from) && isEven(from, heads[k], to));
        if (last) return isWhole(next) ? [next] : null;
        // Rows part where the widest step is
        const places = Array.from({ length: next - heads[k] }, (_, i) => heads[k] + 1 + i).sort((a, b) => (lines[b].y - lines[b - 1].y) - (lines[a].y - lines[a - 1].y));
        for (const to of places) {
            const rest = tries-- > 0 && isWhole(to) ? ends(k + 1, to) : null;
            if (rest) return [to, ...rest];
        }
        return null;
    };
    const found = ends(0, 0);
    return found && found.map((to, k) => lines.slice(k > 0 ? found[k - 1] : 0, to));
}

/**
 * The first table of three columns or more without any lines or shading among some lines of text, where
 * more than one cell of a row wraps, or its cells are centered from top to bottom: read line by line,
 * the texts of the cells would mix. One with a single text of several lines reads well as lines with tabs.
 * @param {Array<Object>} lines - See textSpans, one for each line of the page's text
 * @returns {?{rows: Array<Array<Object>>, x: number, from: number, to: number}} x: where the first two columns part
 */
function openRows(lines) {
    for (let first = 0; first < lines.length; first++) {
        const count = lines[first].spans.length;
        if (count < 3 || count > MAX_TABLE_COLUMNS) continue;
        // Up and down as long as every text stays in its column, and the strips between those clear
        const columns = lines[first].spans.map(span => ({ from: span.from, to: span.to }));
        const partsOf = ({ spans, size }) => {
            const wider = columns.map(column => ({ ...column }));
            const parts = [];
            for (const span of spans) {
                const own = wider.filter(column => span.from < column.to && span.to > column.from);
                // (Words of a justified line can stand far apart)
                const last = parts[parts.length - 1];
                if (own.length === 0 && last && !wider.some(column => column.from > last.column.from && column.from < span.from)) own.push(last.column);
                if (own.length !== 1) return null;
                const [column] = own;
                Object.assign(column, { from: Math.min(column.from, span.from), to: Math.max(column.to, span.to) });
                if (last && last.column === column) Object.assign(last, { to: span.to, words: [...last.words, ...span.words] });
                else parts.push({ column, from: span.from, to: span.to, words: span.words });
            }
            if (wider.some((column, i) => i > 0 && column.from - wider[i - 1].to < size * 0.55)) return null;
            Object.assign(columns, wider);
            return parts.map(({ column, ...part }) => part);
        };
        const near = [{ ...lines[first] }];
        let from = first;
        let to = first + 1;
        for (let parts; to < lines.length && lines[to].y - lines[to - 1].y < lines[to].size * 3 && (parts = partsOf(lines[to])); to++) near.push({ ...lines[to], spans: parts });
        for (let parts; from > 0 && lines[from].y - lines[from - 1].y < lines[from].size * 3 && (parts = partsOf(lines[from - 1])); from--) near.unshift({ ...lines[from - 1], spans: parts });
        const inFirst = line => line.spans[0].from < columns[0].to;
        const top = from;
        while (to - from > 1 && lines[to - 1].spans.length === 1 && inFirst(near[to - 1 - top])) to--;
        const xs = columns.slice(1).map(({ from: start }, i) => (start + columns[i].to) / 2);
        // With middle-centered cells, texts of the first row can stand over its date; so can a title
        // over the table, which leaves the rows uneven
        for (; from <= first; from++) {
            // (But not the end of a row that isn't one of the table's)
            const isCut = !inFirst(near[from - top]) && from > 0 && lines[from].y - lines[from - 1].y < lines[from].size * 1.4;
            const rows = isCut ? null : openRowsOf(near.slice(from - top, to - top), columns, xs);
            if (rows) return { rows, x: xs[0], from, to };
            if (near[from - top].spans.length > 1) break;
        }
    }
    return null;
}

/** The rows of a table without any lines, see openRows, if the texts of its cells would mix; or null */
function openRowsOf(lines, columns, xs) {
    const inFirst = line => line.spans[0].from < columns[0].to;
    if (lines.filter(({ spans }) => spans.length === columns.length).length < 3 || (lines[0].spans.length === 1 && inFirst(lines[0]))) return null;
    const whole = tableRows(lines, xs) || mixedRows(lines, xs);
    // One text at the left can go for several rows: "2023", its months and their amounts, or "1." and its
    // "a)" and "b)". Rows can also stand as close as the lines in one. A line that starts anew in more than
    // one column is a row of its own
    const carried = carriedOn(lines, xs);
    const isAnew = line => line.spans.length > 1 && !carried[lines.indexOf(line)] &&
        line.spans.every(({ words: [word] }) => !/^\p{Ll}(?![.)])/u.test(word.text));
    const rows = whole && whole.flatMap(row => {
        const begins = inFirst(row[0]) ? row.flatMap((line, i) => (i === 0 || isAnew(line) ? [i] : [])) : [0];
        return begins.map((begin, i) => row.slice(begin, begins[i + 1]));
    });
    const cellOf = (row, i) => row.flatMap(({ spans }) => spans.filter(span => span.from < columns[i].to && span.to > columns[i].from));
    const isMixed = row => (!inFirst(row[0]) && row.length > 1 && row.some(inFirst)) || columns.filter((_, i) => cellOf(row, i).length > 1).length > 1;
    // The lines of a cell start level, but for centered ones
    const isLevel = row => columns.every((_, i) => {
        const own = cellOf(row, i);
        return own.length < 2 || [({ from: x }) => x, span => (span.from + span.to) / 2].some(place => most(own.map(place)) - least(own.map(place)) <= 2);
    });
    return rows && rows.some(isMixed) && rows.every(isLevel) && !areProse(lines, xs) ? rows : null;
}

/** The empty strips that run down through all of some lines, as positions in their middle */
function emptyStrips(lines) {
    const spans = joinSpans(lines.flatMap(line => line.spans), lines[0].size * 0.6);
    return spans.slice(1).map(({ from }, i) => (spans[i].to + from) / 2);
}

// An amount or a date written out: nothing of it is missing
const WHOLE_VALUE = /^[-(]?(?:\d{1,3}(?:\.\d{3})*,\d{2}|\d{1,2}[./]\d{1,2}[./]\d{4}|\d{1,2}\/\d{4})\)?(?: ?(?:TL|[₺€$]))?$/;

/**
 * Lines drawn across a part of a table's columns, two at least, but not under its first ones: they
 * part the rows that a label at the left goes for together
 * @param {Object} above - The table's line over them; `below` is the next one
 * @param {Array<Object>} bands - The edges of colors that do the same, see partialBands
 */
function partialRules(table, page, xs, above, below, bands) {
    const edges = [...xs, table.x1];
    const isInside = ({ at }) => at > above.at + 3 && at < below.at - 3;
    const drawn = joinRules(page.rules.filter(rule => rule.horizontal && isInside(rule) && rule.to > table.x0 && rule.from < table.x1));
    return [...drawn, ...bands.filter(rule => isInside(rule) && !drawn.some(({ at }) => Math.abs(at - rule.at) <= 3))]
        .filter(({ from, to }) => Math.abs(to - table.x1) <= 6 && edges.some((x, i) => i < edges.length - 2 && Math.abs(from - x) <= 6))
        .sort((a, b) => a.at - b.at);
}

/**
 * The line drawn between a row of text and the first line of the next, if there is one of some. Where
 * both rows have text beside it, labels of their own, those are parted too.
 */
function drawnBetween(rules, above, first, { x0 }) {
    const own = rules.filter(({ at }) => at > above[above.length - 1].y - 1 && at < first.y);
    if (own.length === 0) return null;
    const [{ at }] = own;
    const from = least(own.map(rule => rule.from));
    const hasLabel = line => line.spans.some(span => span.to < from);
    return { at, rules: above.some(hasLabel) && hasLabel(first) ? [virtualRule(true, at, x0, from), ...own] : own };
}

/** The line, not drawn, between a row of text and the first line of the next */
function rowLine(above, first, { x0, x1 }) {
    const last = above[above.length - 1];
    const at = (last.y + last.size * 0.25 + first.y - first.size * 0.8) / 2;
    return { at, rules: [virtualRule(true, at, x0, x1)] };
}

/** Rules that part cells where nothing is drawn */
const virtualRule = (horizontal, at, from, to) => ({ horizontal, at, from, to, thickness: 0, color: null, virtual: true });

/**
 * How texts one under the other are aligned, as they show it by what they have in common though they
 * differ in width: where they begin, where they end or their middle. Texts all as wide show nothing.
 * @param {Array<{x0: number, x1: number}>} texts - Those of a column, or the lines of a paragraph
 * @returns {Array<?{alignment: string, count: number, isSure: boolean}>} For each text; count: how many
 *   widths say so; isSure: whether those are three, or two of several texts each, which is no chance
 */
function sharedAlignments(texts) {
    const places = { left: ({ x0 }) => x0, right: ({ x1 }) => x1, center: ({ x0, x1 }) => (x0 + x1) / 2 };
    // (In a long table many texts have the same place)
    const known = new Map();
    const sharedAt = (alignment, place, at) => {
        const own = texts.filter(other => Math.abs(place(other) - at) <= 0.7);
        const widths = [];
        for (const width of own.map(({ x0, x1 }) => x1 - x0).sort((a, b) => a - b)) {
            const last = widths[widths.length - 1];
            if (last && width - last[0] <= 1.5) last.push(width);
            else widths.push([width]);
        }
        const count = widths.length;
        return { alignment, count, size: own.length, isSure: count > 2 || (count > 1 && widths.every(alike => alike.length > 1)), isUsual: own.length >= texts.length * 0.5 || count > 3 };
    };
    return texts.map(text => {
        const found = Object.entries(places).map(([alignment, place]) => {
            const key = `${alignment} ${place(text).toFixed(2)}`;
            if (!known.has(key)) known.set(key, sharedAt(alignment, place, place(text)));
            return known.get(key);
        }).sort((a, b) => b.count - a.count || b.size - a.size);
        const [{ alignment, count, size, isSure, isUsual }, second] = found;
        return count > 1 && (count > second.count || size > second.size) && isUsual ? { alignment, count, isSure } : null;
    });
}

/**
 * Where the columns of a table are written to part, so that each text stands in its cell as it does on
 * the page: texts at the left begin a cell's margin after an edge, those at the right end one before
 * it, and centered ones have the edges as far away on both sides. What doesn't show stays in the space
 * between the texts, but the first of some columns at the right is as wide as the next, if there is room.
 * @param {Array<Array<Object>>} rows - Each row's lines, see textSpans; without the texts over several columns
 * @param {Array<number>} xs - Places between the columns
 * @param {Object} table
 * @param {Array<Object>} drawn - The lines across it as they were drawn: often one for each cell
 * @param {Array<number>} known - Those of the places that the page shows, by its lines or colors
 */
function writtenEdges(rows, xs, { x0, x1 }, drawn, known) {
    const spans = rows.flat().flatMap(line => line.spans);
    const heading = new Set((rows[0] || []).flatMap(line => line.spans));
    const columns = [x0, ...xs].map((start, i) => {
        const own = spans.filter(({ from, to }) => from >= start - 1 && to <= (i < xs.length ? xs[i] : x1) + 1);
        const texts = own.map(({ from, to }) => ({ x0: from, x1: to }));
        const shown = sharedAlignments(texts);
        const placeOf = (alignment, place) => {
            const at = texts.filter((_, k) => shown[k] && shown[k].alignment === alignment).map(place);
            return at.length > 0 ? median(at) : null;
        };
        return {
            count: most(shown.map(found => (found && found.alignment !== 'center' ? found.count : 0)), 0),
            from: least(texts.map(text => text.x0)), to: most(texts.map(text => text.x1)),
            left: placeOf('left', text => text.x0), right: placeOf('right', text => text.x1), middle: placeOf('center', text => (text.x0 + text.x1) / 2),
            headings: own.flatMap((span, k) => (heading.has(span) ? [{ text: texts[k], shown: shown[k] }] : []))
        };
    });
    // Where headings are centered, so is one over texts that aren't
    const named = columns.flatMap(({ headings }) => headings.filter(({ shown }) => shown));
    if (named.length > 1 && named.every(({ shown }) => shown.alignment === 'center')) {
        for (const column of columns) {
            if (column.middle === null && column.headings.length === 1) column.named = (column.headings[0].text.x0 + column.headings[0].text.x1) / 2;
        }
    }
    const last = columns.length - 1;
    const isMargin = value => value >= 0 && value <= 14;
    const margin = columns[0].left !== null && isMargin(columns[0].left - x0) ? columns[0].left - x0
        : columns[last].right !== null && isMargin(x1 - columns[last].right) ? x1 - columns[last].right : 5.4;
    const edges = [x0, ...xs.map(() => null), x1];
    const place = (i, at) => {
        if (edges[i] === null && at > columns[i - 1].to - 0.5 && at < columns[i].from + 0.5) edges[i] = at;
    };
    const ends = drawn.filter(({ from, to }) => to - from >= 12).flatMap(({ from, to }) => [[from, 1], [to, 1]]);
    xs.forEach((x, i) => {
        // (Dashes end anywhere)
        const near = ends.filter(([at]) => at > columns[i].to + 0.5 && at < columns[i + 1].from - 0.5);
        const own = heaviestGroup(near, 1);
        if (known.includes(x)) edges[i + 1] = x;
        else if (own.weight > 0 && own.weight === near.length) edges[i + 1] = own.value;
    });
    // What more texts show goes first
    columns.flatMap(({ left, right, count }, i) => [
        ...(i > 0 && left !== null ? [{ edge: i, at: left - margin, count }] : []), ...(i < last && right !== null ? [{ edge: i + 1, at: right + margin, count }] : [])
    ]).sort((a, b) => b.count - a.count).forEach(({ edge, at }) => place(edge, at));
    // (So does the middle several texts have, before that of a heading alone: it can be too wide for its column)
    for (let round = 0; round < last * 2; round++) {
        columns.forEach(({ middle: shared, named = null }, i) => {
            const middle = shared === null && round >= last ? named : shared;
            if (middle === null || (edges[i] === null) === (edges[i + 1] === null)) return;
            if (edges[i] === null) place(i, middle * 2 - edges[i + 1]);
            else place(i + 1, middle * 2 - edges[i]);
        });
    }
    for (let i = last; i > 0; i--) {
        if (edges[i] !== null) continue;
        const isFirst = columns[i].right !== null && edges[i + 1] !== null && i < last && columns[i + 1].right !== null;
        const start = isFirst && edges[i + 2] !== null ? edges[i + 1] - (edges[i + 2] - edges[i + 1]) : -Infinity;
        edges[i] = start > columns[i - 1].to + 5.4 && start < xs[i - 1] ? start : xs[i - 1];
    }
    return edges.slice(1, -1);
}

// ---- Rows and columns told by the text --------------------------------------------------------

/** The text of each line by column: { y, size, cells }, a text over several columns in its first one as `wide` */
function byColumn(lines, xs) {
    return lines.map(({ y, size, spans }) => {
        const cells = Array(xs.length + 1).fill(null);
        for (const span of spans) {
            const [start, end] = [xs.filter(x => span.from >= x - 1).length, xs.filter(x => span.to > x + 1).length];
            const last = cells[start];
            if (last) Object.assign(last, { to: span.to, words: [...last.words, ...span.words], end: Math.max(last.end, end) });
            else cells[start] = { from: span.from, to: span.to, words: span.words, end: Math.max(start, end) };
        }
        return { y, size, cells };
    });
}

// What a text of one word or one value looks like, whatever its digits and letters are
const shapeOf = ({ words }) => words.map(({ text }) => text).join(' ').replace(/\d+/g, '0').replace(/\p{L}+/gu, 'a');
const isBoldText = ({ words }) => words.every(({ chars }) => chars.every(char => char.bold));

// The first word of a remark in brackets, not an item's letter or number
const REMARK = /^\((?!\P{L}|\p{L}\)|\p{Ll}{2}\)|[IVX]{2}\))|^\([%₺€$]\)/u;

/**
 * How little it looks as if a text carries on the one over it in the same cell: 0 where its first
 * word had no room there
 */
function wrapCost(above, below, widest, size) {
    const [word] = below.words;
    const [upper, lower] = [above, below].map(({ words }) => words.map(({ text }) => text).join(' '));
    // Two numbers, dates or item numbers alike are two values
    if (shapeOf(above) === shapeOf(below) && !/\p{L}{2}/u.test(upper + lower)) return 2.5;
    if (/\d/.test(upper) && upper.replace(/\d+/g, '0') === lower.replace(/\d+/g, '0')) return 2.5;
    if (WHOLE_VALUE.test(upper) && WHOLE_VALUE.test(lower)) return 2.5;
    // An amount or a date under a finished sentence is the next row's
    if (/\p{L}{2}\.$/u.test(upper) && WHOLE_VALUE.test(lower)) return 3.5;
    if (isBoldText(above) !== isBoldText(below)) return 2;
    // A remark explains the text over it
    if (REMARK.test(word.text)) return 0.4;
    const isFull = above.to - above.from + size * 0.2 + word.x1 - word.x0 > widest - 0.5;
    return isFull ? 0 : /^\p{Ll}/u.test(word.text) ? 1 : 2.2;
}

/** How much it looks as if a row's text only carries on the one over it, though it begins a row */
function cutCost(above, below, widest, size) {
    if (wrapCost(above, below, widest, size) >= 2) return 0;
    if (REMARK.test(below.words[0].text)) return 3;
    if (/^\p{Ll}/u.test(below.words[0].text)) return 2;
    return below.words.length > 1 || above.words.length > 1 ? 0.6 : 0.2;
}

/** The values that come up among some numbers, those within `reach` of each other as one, from the smallest */
function levelsOf(values, reach) {
    const levels = [];
    for (const value of [...values].sort((a, b) => a - b)) {
        const last = levels[levels.length - 1];
        if (last && value - last.from <= reach) last.values.push(value);
        else levels.push({ from: value, values: [value] });
    }
    return levels.map(({ values: own }) => ({ value: median(own), count: own.length }));
}

/**
 * The rows that lines of text in columns stand in, where nothing is drawn between them. In one table
 * the lines of a cell are evenly apart, the cells of a row have their first lines, their middles or
 * their last ones level, and from the lowest line of a row to the highest of the next it is as far
 * everywhere, however high the rows are. Of all the ways to part the lines that go by this, the one is
 * taken that leaves the fewest texts cut where they wrap or joined where they end.
 * @param {Array<Object>} lines - See textSpans
 * @param {Array<number>} xs - Where the columns part
 * @param {number} [gain] - How much less than one row several have to cost: more where the page shows that these are likely one
 * @param {number|null} [end] - The table's right edge, if a line shows it
 * @returns {{rows: Array<Array<Object>>, cost: number, whole: number, gap: number, pitch: number}} whole: what they cost as one row
 */
function rowsByText(lines, xs, gain = 0.5, end = null) {
    if (lines.length < 2) return { rows: lines.map(line => [line]), cost: 0, gap: 0, pitch: 0 };
    const own = byColumn(lines, xs);
    const size = median(own.map(line => line.size));
    // A title over the rows of a part of the table, in all of its columns or as the only bold text there
    const isPlain = !own.every(({ cells }) => cells.every(cell => !cell || isBoldText(cell)));
    const isTitle = own.map(({ cells: [first, ...others] }) => Boolean(first) && others.every(cell => !cell) && (first.end > 0 || (isPlain && isBoldText(first))));
    // (Browsers put lines on whole pixels)
    const reach = size * 0.05 + 0.5;
    const columns = own[0].cells.map((_, k) => own.flatMap(({ cells }, i) => (cells[k] ? [{ i, ...cells[k] }] : [])));
    const widest = columns.map((texts, k) => {
        const width = most(texts.filter(({ end }) => end === k).map(({ from, to }) => to - from), 0);
        // Where the next column's texts start level, there is room up to a little before them
        const startsOf = own => own.map(({ from }) => from);
        const isEven = starts => starts.filter(from => from - least(starts) < 1).length >= Math.max(2, starts.length * 0.6);
        const next = startsOf(columns[k + 1] || []);
        const isLevel = isEven(next);
        if (k === xs.length && end !== null && isEven(startsOf(texts))) return Math.max(width, end - 7 - least(startsOf(texts)));
        return isLevel && texts.length > 0 ? Math.max(width, least(next) - 10.8 - least(texts.map(({ from }) => from))) : width;
    });
    // (Where the labels of the rows are bold, one that the label over it had no room for goes on from it)
    const labels = columns[0].filter(({ i }) => own[i].cells.filter(Boolean).length > 1);
    if (labels.filter(isBoldText).length > labels.length / 2) {
        columns[0].slice(1).forEach((label, n) => {
            const above = columns[0][n];
            const step = own[label.i].y - own[above.i].y;
            const isClose = labels.length < 2 || labels.slice(1).some(({ i }, k) => own[i].y - own[labels[k].i].y > step + reach && !own.some((line, n) => n > 0 && line.y - own[n - 1].y < step - reach));
            if (label.end === 0 && isClose && wrapCost(above, label, widest[0], size) === 0) isTitle[label.i] = false;
        });
    }
    const stepsIn = columns.flatMap(texts => texts.slice(1).map(({ i }, n) => own[i].y - own[texts[n].i].y));
    const pitches = levelsOf(stepsIn.filter(step => step > size * 0.9), reach).slice(0, 2).map(({ value }) => value);
    if (pitches.length === 0) return { rows: lines.map(line => [line]), cost: 0, gap: 0, pitch: 0 };
    const steps = own.map(({ y }, i) => (i > 0 ? y - own[i - 1].y : 0));
    // Lines with a text in each of several columns that none starts small are rows: hardly all of a row's texts wrap at once
    const isFullLine = own.map(({ cells }) => cells.length > 2 && cells.every(cell => cell && !/^\p{Ll}/u.test(cell.words[0].text) && !REMARK.test(cell.words[0].text)) && !cells.every(isBoldText));
    const longest = 60;

    let best = null;
    let whole = Infinity;
    for (const pitch of pitches) {
        // Where each line further down than one of a cell begins a row at its label, those as near as that begin none
        const far = own.filter((_, i) => i > 0 && steps[i] > pitch + reach);
        const isSpaced = far.length > 0 && far.every(({ cells }) => cells[0] && cells.filter(Boolean).length > 1) && !own.some(({ cells }, i) => i > 0 && steps[i] <= pitch + reach && cells[0]);
        const cut = own.map((line, i) => (i === 0 ? 0 : sum(line.cells.map((cell, k) => {
            const above = cell && columns[k].findLast(text => text.i < i);
            return above && line.y - own[above.i].y <= pitch * 1.3 ? cutCost(above, cell, widest[k], size) : 0;
        }))));
        for (const mode of ['first', 'middle', 'last']) {
            // What each run of lines costs as one row
            const costs = own.map((_, from) => {
                const cells = columns.map(() => null);
                const result = [];
                let inside = 0;
                let widestStep = 0;
                for (let i = from; i < Math.min(own.length, from + longest); i++) {
                    own[i].cells.forEach((cell, k) => {
                        if (!cell) return;
                        const known = cells[k];
                        if (known) {
                            if (isTitle[i] !== isTitle[known.last]) inside += 2;
                            const step = own[i].y - own[known.last].y;
                            // (Further apart, they are paragraphs)
                            const wrap = isSpaced && step <= pitch + reach ? Math.min(0.6, wrapCost(known.cell, cell, widest[k], size)) : wrapCost(known.cell, cell, widest[k], size);
                            // (A line without the row's label, or with one in the middle, can begin a paragraph, with more room before it)
                            if (mode !== 'middle' && own[i].cells[0] && k > 0) widestStep = Math.max(widestStep, step);
                            inside += step < pitch - reach ? 4 : step <= pitch + reach ? wrap : step <= pitch * 2.1 ? 1.3 + (wrap > 2.2 ? wrap : 0) : 5;
                            Object.assign(known, { last: i, cell });
                        } else {
                            cells[k] = { first: i, last: i, cell };
                        }
                    });
                    if (i > from && isFullLine[i] && isFullLine[i - 1]) inside += 2.5;
                    const filled = cells.filter(Boolean);
                    const placeOf = ({ first, last }) => (mode === 'first' ? own[first].y : mode === 'last' ? own[last].y : (own[first].y + own[last].y) / 2);
                    const at = mode === 'first' ? own[from].y : mode === 'last' ? own[i].y : (own[from].y + own[i].y) / 2;
                    const apart = filled.filter(cell => Math.abs(placeOf(cell) - at) > size * 0.12).length;
                    const isWide = filled.length === 1 && filled[0].cell.end > cells.indexOf(filled[0]);
                    const isOwn = isWide || (filled.length === 1 && isTitle[from]);
                    // (In no column do two rows stand closer than the lines inside a cell)
                    const tight = [from, i + 1].filter(at => at > 0 && at < own.length && steps[at] < widestStep - reach && own[at].cells.some((cell, k) => cell && own[at - 1].cells[k])).length;
                    result.push(inside + tight * 5 + apart * 3 + (filled.length === 1 && !isOwn ? 2 : filled.length > 1 && isTitle[from] ? 1 : 0) + (cells[0] ? 0 : 0.8));
                    if (inside > 40) break;
                }
                return result;
            });
            const gaps = levelsOf(steps.slice(1).filter(step => step >= pitch - reach), reach);
            for (const { value: gap } of gaps.length > 6 ? gaps.sort((a, b) => b.count - a.count).slice(0, 6) : gaps) {
                const found = [{ cost: 0, from: 0 }];
                for (let to = 1; to <= own.length; to++) {
                    let min = { cost: Infinity, from: 0 };
                    for (let from = Math.max(0, to - longest); from < to; from++) {
                        const row = costs[from][to - from - 1];
                        if (row === undefined) continue;
                        const between = from === 0 ? 0 : cut[from] + (Math.abs(steps[from] - gap) <= reach * 1.5 ? 0 : steps[from] > gap ? 0.7 : 3);
                        const cost = found[from].cost + row + between;
                        if (cost < min.cost - 1e-9) min = { cost, from };
                    }
                    found.push(min);
                }
                const { cost } = found[own.length];
                if (costs[0].length === own.length) whole = Math.min(whole, costs[0][own.length - 1]);
                if (!best || cost < best.cost - 1e-9) best = { cost, found, gap, pitch, mode };
            }
        }
    }
    if (!best || best.cost + gain > whole) return { rows: [lines], cost: whole, whole, gap: 0, pitch: 0 };
    const rows = [];
    for (let to = lines.length; to > 0; to = best.found[to].from) rows.unshift(lines.slice(best.found[to].from, to));
    return { rows, cost: best.cost, whole, gap: best.gap, pitch: best.pitch, mode: best.mode };
}

/**
 * Where the text of some lines leaves strips from top to bottom, each with text on both sides again and
 * again. A few titles and totals may lie across one: among the first and the last lines, or by themselves.
 * @returns {Array<number>} Positions between the columns
 */
function clearStrips(lines) {
    if (lines.length === 0) return [];
    const size = median(lines.map(line => line.size));
    const places = [...new Set(lines.flatMap(({ spans }) => spans.flatMap(({ from, to }) => [from, to])))].sort((a, b) => a - b);
    // (With cells centered from top to bottom, the texts of a row stand at half a line from each other)
    const near = lines.map(line => lines.filter(({ y }) => Math.abs(y - line.y) < size * 0.95).flatMap(({ spans }) => spans));
    const isAt = i => i < Math.min(3, lines.length / 3) || i >= lines.length - Math.min(2, lines.length / 3);
    const left = least(lines.map(({ spans }) => spans[0].from));
    const isTitle = ({ spans: [span, ...more] }) => more.length === 0 && (isBoldText(span) || (span.from - left < 1 && /^\p{Lu}/u.test(span.words[0].text)));
    const canCross = lines.map((line, i) => isAt(i) || isTitle(line));
    // Under two names in bold, texts at both sides are in two columns also where no line has them both, as with labels in the middle
    const [names, ...body] = lines;
    const isBold = ({ spans }) => spans.every(isBoldText);
    const isUnderNames = body.length > 2 && areNames([names]) && body.filter(isBold).length < body.length / 2;
    const isParted = (own, start, end) => own.some(({ to }) => to <= start + 0.01) && own.some(({ from }) => from >= end - 0.01);
    // Strips next to each other, by how many lines lie across each
    const groups = [];
    let last = null;
    places.slice(1).forEach((end, i) => {
        const start = places[i];
        const crossing = lines.filter(({ spans }) => spans.some(({ from, to }) => from < end - 0.01 && to > start + 0.01));
        const across = crossing.length;
        const beside = near.filter(spans => spans.some(({ to }) => to <= start + 0.01) && spans.some(({ from }) => from >= end - 0.01)).length;
        const isClear = (beside >= Math.max(2, across * 2) || (isUnderNames && across === 0 && isParted(names.spans, start, end) && isParted(body.flatMap(({ spans }) => spans), start, end))) && crossing.every(line => canCross[lines.indexOf(line)]) && across <= Math.max(1, lines.length * 0.3);
        if (!isClear) {
            last = null;
            return;
        }
        if (!last) groups.push(last = []);
        last.push({ start, end, across, isBetweenAll: beside === lines.length });
    });
    // (Texts so close are only parted where something shows it: enough where every line has one on both sides)
    const isWide = ({ start, end, isBetweenAll }) => end - start >= size * (lines.length > 4 || (isBetweenAll && lines.length > 3) ? 0.3 : 0.55);
    return groups.flatMap(group => {
        // Of a strip that some lines reach into, the parts that the fewest do: two around a heading's text that
        // stands over none of its column's. What is left beside the end of a title is no wider than a hair, though
        for (const reach of [...new Set(group.map(({ across }) => across))].sort((x, y) => x - y)) {
            const found = [];
            for (const strip of group.filter(({ across }) => across <= reach)) {
                const before = found[found.length - 1];
                if (before && before.end === strip.start) before.end = strip.end;
                else found.push({ ...strip });
            }
            const wide = found.filter(isWide);
            if (wide.length > 0) return wide;
        }
        return [];
    }).map(({ start, end }) => end - Math.min(5, (end - start) / 2));
}

/**
 * The columns by a heading with a name for each: names at the left over numbers at the right stand between
 * two columns, but in their order each belongs to one. Under a heading over several columns, the first
 * can have its name higher up
 * @returns {?Array<number>} See clearStrips; null if there is no such heading
 */
function namedColumns(lines) {
    let best = null;
    const isBold = ({ spans }) => spans.every(isBoldText);
    for (let i = 0; i < Math.min(4, lines.length - 2) && isBold(lines[i]); i++) {
        const body = lines.slice(i + 1);
        if (body.filter(isBold).length > body.length / 2) continue;
        const xs = clearStrips(body);
        const texts = body.flatMap(({ spans }) => spans).filter(({ from, to }) => !xs.some(x => from < x - 1 && to > x + 1));
        const columns = xs.concat(Infinity).map((x, k) => {
            const own = texts.filter(({ from }) => from < x - 1 && (k === 0 || from >= xs[k - 1] - 1));
            return { from: least(own.map(({ from }) => from)), to: most(own.map(({ to }) => to)) };
        });
        const names = [...lines[i].spans];
        const above = lines.slice(0, i).flatMap(({ spans }) => spans).find(({ to }) => to < names[0].from);
        if (names.length === xs.length && above) names.unshift(above);
        if (xs.length === 0 || names.length !== columns.length || (best && best.length >= xs.length)) continue;
        const ends = columns.slice(1).map((column, k) => [most([columns[k].to, names[k].to]), least([column.from, names[k + 1].from])]);
        if (ends.every(([end, start]) => start - end > 1)) best = ends.map(([end, start]) => start - Math.min(5, (start - end) / 2));
    }
    return best;
}

/**
 * Part a text over several columns where its widest spaces are, if each piece then stands in a column of
 * its own: headings of narrow columns come as near to each other as words
 */
function partHeadings(lines, xs) {
    const spans = lines.flatMap(line => line.spans);
    const columnOf = x => xs.filter(at => x >= at - 1).length;
    const middles = xs.concat(0).map((_, k) => {
        const own = spans.filter(({ from, to }) => columnOf(from) === k && !xs.some(x => from < x - 1 && to > x + 1));
        return own.length > 0 ? (least(own.map(({ from }) => from)) + most(own.map(({ to }) => to))) / 2 : null;
    });
    return lines.map(line => ({
        ...line, spans: line.spans.flatMap(span => {
            const crossed = xs.map((x, k) => k).filter(k => span.from < xs[k] - 1 && span.to > xs[k] + 1);
            const gaps = span.words.slice(1).map((word, i) => ({ at: i + 1, width: word.x0 - span.words[i].x1, middle: (word.x0 + span.words[i].x1) / 2 }));
            if (crossed.length === 0 || gaps.length < crossed.length) return [span];
            const widest = [...gaps].sort((a, b) => b.width - a.width);
            const cuts = widest.slice(0, crossed.length).sort((a, b) => a.at - b.at);
            const others = widest.slice(crossed.length).map(({ width }) => width);
            const isWide = least(cuts.map(({ width }) => width)) >= Math.max(line.size * 0.34, most(others, 0) * 1.25);
            const isBetweenThem = cuts.every(({ middle }, i) => (middles[crossed[i]] === null || middle > middles[crossed[i]]) && (middles[crossed[i] + 1] === null || middle < middles[crossed[i] + 1]));
            if (!isWide || !isBetweenThem) return [span];
            return [0, ...cuts.map(({ at }) => at)].map((from, i) => span.words.slice(from, cuts[i] ? cuts[i].at : undefined))
                .map((words, i) => ({ from: words[0].x0, to: words[words.length - 1].x1, words, column: crossed[0] + i }));
        })
    }));
}

/**
 * The columns and rows of some parts of a table, those between its lines, as their text shows them
 * @param {Array<Array<Object>>} parts - The lines of each, see textSpans
 * @param {Array<number>} [known] - Where the colors of its cells part columns
 * @param {number|null} [end] - See rowsByText
 * @param {boolean} [isBanded] - Whether rows are shaded in turn, each part a row unless its texts clearly say more
 */
function gridByText(parts, known = [], end = null, isBanded = false) {
    const spans = parts.flat().flatMap(line => line.spans);
    // Of a strip whose place the colors tell, the text's own guess isn't needed
    const isSame = (a, b) => !spans.some(({ from, to }) => ![a, b].some(x => from < x - 1 && to > x + 1) && (from + to) / 2 > Math.min(a, b) && (from + to) / 2 < Math.max(a, b));
    // Between two known edges, texts that are never beside each other are one column's: a name in its middle over those at its left
    const isBeside = x => {
        const [left, right] = [most(known.filter(other => other < x)), least(known.filter(other => other > x))];
        const areIn = (line, from, to) => line.spans.some(span => span.from >= from - 1 && span.to <= to + 1);
        return parts.some(lines => lines.some(line => areIn(line, left, x) && lines.some(other => Math.abs(other.y - line.y) < line.size * 0.95 && areIn(other, x, right))));
    };
    let xs = [...known, ...(namedColumns(parts.flat()) || clearStrips(parts.flat())).filter(x => !known.some(other => isSame(x, other)) && (known.length === 0 || isBeside(x)))].sort((a, b) => a - b);
    for (;;) {
        const cut = cutAtColumns(parts.flatMap((lines, part) => lines.map(line => ({ ...line, part }))), xs);
        let own = parts.map((lines, i) => partHeadings(joinCells(cut.filter(({ part }) => part === i), xs), xs));
        // Between the texts of the columns as they are now
        const all = own.flat().flatMap(line => line.spans).filter(span => span.column !== undefined || !xs.some(x => span.from < x - 1 && span.to > x + 1))
            .map(span => ({ ...span, column: span.column ?? xs.filter(x => span.from >= x - 1).length }));
        if (own.flat().some(({ spans: texts }) => texts.some(({ column }) => column !== undefined))) {
            xs = xs.map((x, k) => {
                const [end, start] = [most(all.filter(({ column }) => column === k).map(({ to }) => to)), least(all.filter(({ column }) => column === k + 1).map(({ from }) => from))];
                return Number.isFinite(start - end) && end < start && !known.includes(x) ? start - Math.min(5, (start - end) / 2) : x;
            });
            own = own.map(lines => joinCells(lines, xs));
        }
        let rows = own.map((lines, i) => rowsByText(lines, xs, isBanded ? 4 : parts.length > 1 && (parts.length > 3 || i === 0) ? 2 : 0.5, end));
        // Where nearly each row has its lines, a part with several more likely is one, with a label of two lines
        const isLined = !isBanded && parts.length > 3 && rows.filter(part => part.rows.length < 2).length >= parts.length * 0.75;
        if (isLined) rows = rows.map((part, i) => (part.rows.length < 2 ? part : rowsByText(own[i], xs, 4, end)));
        const cells = rows.flatMap(part => part.rows).map(row => byColumn(row, xs).flatMap(line => line.cells.flatMap((cell, k) => (cell ? [[k, cell.end]] : []))));
        const filled = cells.map(row => xs.concat(0).map((_, k) => row.some(([start, end]) => start <= k && end >= k)));
        // Two columns that no row has a text each in are one: a heading in the middle over texts at the left.
        // First those that a text lies across
        const single = xs.map((x, k) => k).filter(k => !known.includes(xs[k]) && !cells.some(row => row.some(([, end]) => end === k) && row.some(([start]) => start === k + 1)));
        const at = single.find(k => cells.some(row => row.some(([start, end]) => start <= k && end > k))) ?? single[0] ?? -1;
        const empty = xs.concat(0).findIndex((_, k) => !known.includes(xs[Math.max(0, k - 1)]) && !filled.some(row => row[k]));
        if (xs.length === 0 || (at < 0 && empty < 0)) return { xs, known, parts: own, rows };
        const gone = at >= 0 ? at : Math.max(0, empty - 1);
        xs = xs.filter((_, k) => k !== gone);
    }
}

/**
 * The columns under each text of a heading that is over several, by the names under them: where one
 * column has only an upper text and another only a lower one, neither is the rest of the other's cell
 * @param {Array<Object>} own - See byColumn
 * @param {number} at - The line of the names
 * @returns {?Array<Array<number>>} The first and the last column of each such text
 */
function groupsOver(own, at) {
    const names = own[at].cells;
    const upper = own.slice(0, at).flatMap(({ cells }) => cells.flatMap((cell, k) => (cell ? [{ ...cell, start: k }] : [])));
    const count = names.length;
    const isFilled = k => upper.some(({ start, end }) => k >= start && k <= end);
    // A text in the middle over two names, but over neither of them, goes for both
    const between = names.every((cell, k) => cell && cell.end === k) ? upper.map(({ from, to }) => names.findIndex((cell, k) => k + 1 < count && cell.to < from && names[k + 1].from > to && Math.abs(from + to - cell.from - names[k + 1].to) <= 8)) : [-1];
    if (between.length > 0 && !between.includes(-1) && new Set(between).size === between.length) return between.map(k => [k, k + 1]);
    if (names.some((cell, k) => (cell ? cell.end > k : !isFilled(k))) || names.every(Boolean) || names.every((cell, k) => !cell || isFilled(k)) || own.slice(at + 1).some(({ cells }) => cells.some(Boolean))) return null;
    const groups = [];
    for (let from = 0, to; from < count; from = to) {
        to = from + 1;
        if (!names[from]) continue;
        while (to < count && names[to]) to++;
        const texts = upper.filter(({ start, end }) => start < to && end >= from).sort((a, b) => a.from - b.from);
        if (texts.length === 0 || texts.length > to - from) return null;
        // Each text over the columns that it is in the middle of or begins with
        const over = ({ from: x0, to: x1 }, [first, last]) => Math.min(Math.abs(x0 + x1 - names[first].from - names[last].to) / 2, Math.abs(x0 - names[first].from));
        let best = { cost: Infinity };
        const place = (i, first, cost, found) => {
            if (cost >= best.cost) return;
            if (i === texts.length) {
                if (first === to) best = { cost, found };
                return;
            }
            for (let last = first; last < to; last++) {
                if (texts[i].start >= first && texts[i].start <= last) place(i + 1, last + 1, cost + over(texts[i], [first, last]), [...found, [first, last]]);
            }
        };
        place(0, from, 0, []);
        if (!best.found) return null;
        groups.push(...best.found);
    }
    return groups.some(([first, last]) => last > first) ? groups : null;
}

/**
 * The two rows of a heading in which a text stands over several columns, each with a name of its own
 * under it; the others' texts go down both rows
 * @returns {?{rows: Array<Array<Object>>, under: Array<Array<number>>}} under: the first and the last column of each such text
 */
function groupedHeading(lines, xs) {
    if (lines.length < 2 || lines.length > 5) return null;
    const own = byColumn(lines, xs);
    const last = own.length - 1;
    const groups = own[last].y - own[last - 1].y > own[last].size * 0.4 ? groupsOver(own, last) : null;
    if (groups) return { rows: [lines.slice(0, last), lines.slice(last)], under: groups };
    const wide = own.flatMap(({ cells, y }) => cells.flatMap((cell, k) => (cell && cell.end > k ? [{ y, start: k, end: cell.end }] : [])));
    if (wide.length === 0 || wide.some(({ y }) => Math.abs(y - wide[0].y) > 1)) return null;
    const isUnder = k => wide.some(({ start, end }) => k >= start && k <= end);
    const names = own.filter(({ y, cells }) => y > wide[0].y + 1 && cells.some((cell, k) => cell && isUnder(k)));
    if (names.length === 0 || !own[0].cells.every((_, k) => !isUnder(k) || names.some(({ cells }) => cells[k] && cells[k].end === k))) return null;
    const first = own.indexOf(names[0]);
    return { rows: [lines.slice(0, first), lines.slice(first)], under: wide.map(({ start, end }) => [start, end]) };
}

/**
 * A table of rows of text: its lines across, with those between the rows that have none, and its columns
 * @param {Array<{at: number, rules: Array<Object>}>} across - The lines known to be there, one more than parts
 * @param {Object} grid - See gridByText
 * @param {Array<{at: number, rules: Array<Object>}>} down - Its two sides
 * @param {Array<Object>} [bands] - See partialBands
 */
function tableOfText(across, { xs, known, parts, rows: found }, down, page, bands = []) {
    const [x0, x1] = [down[0].at, down[down.length - 1].at];
    const isAcross = (row, x) => row.some(({ spans }) => spans.some(({ from, to }) => from < x - 1 && to > x + 1));
    const lines = [];
    const rows = [];
    const drawn = [];
    let isFirst = true;
    let grouped = null;
    parts.forEach((part, i) => {
        lines.push(across[i]);
        if (part.length === 0) {
            rows.push([]);
            return;
        }
        // A heading in two levels, with the table's other rows under it where no line parts these
        const all = isFirst ? found[i].rows : [];
        const isNamed = rows => !rows.flat().some(({ spans }) => spans.some(({ words }) => words.some(({ text }) => /\d/.test(text))));
        const count = [1, 2].find(n => all.length > n && isNamed(all.slice(0, n)) && groupedHeading(all.slice(0, n).flat(), xs));
        const heading = !isFirst ? null : groupedHeading(count ? all.slice(0, count).flat() : part, xs);
        const body = count ? all.slice(count) : [];
        isFirst = false;
        const cuts = part.length > 1 ? partialRules({ x0, x1 }, page, xs, across[i], across[i + 1], bands) : [];
        drawn.push(...cuts);
        // Lines that leave out a label going for several rows part these, wherever between them it stands
        const cutRow = row => {
            const at = cuts.map(cut => cut.at).filter(y => row.some(line => line.y < y) && row.some(line => line.y > y));
            return [-Infinity, ...at].map((y, k) => row.filter(line => isBetween(line.y, y, k < at.length ? at[k] : Infinity)));
        };
        const own = heading ? [...heading.rows, ...body] : found[i].rows.flatMap(cutRow);
        if (heading) grouped = { row: rows.length, under: heading.under };
        own.forEach((row, k) => {
            rows.push(row);
            if (k === 0) return;
            const line = heading && k === 1 ? lineUnderGroups(heading, page, xs, { x0, x1 }) : drawnBetween(cuts, own[k - 1], row[0], { x0 }) || rowLine(own[k - 1], row[0], { x0, x1 });
            drawn.push(...line.rules.filter(rule => !rule.virtual));
            lines.push(line);
        });
    });
    lines.push(across[across.length - 1]);
    // (A text over several columns is none of theirs)
    const isGroup = ({ from }) => grouped.under.some(([start, end]) => from >= (start > 0 ? xs[start - 1] : x0) - 1 && (end >= xs.length || from < xs[end] - 1));
    // (In a heading of two levels, the names and what stands beside them)
    const single = rows.map((row, i) => (grouped && i === grouped.row ? row.map(line => ({ ...line, spans: line.spans.filter(span => !isGroup(span)) })) : row));
    const named = grouped ? [...single.slice(0, grouped.row), single.slice(grouped.row, grouped.row + 2).flat(), ...single.slice(grouped.row + 2)] : single;
    const edges = writtenEdges(named, xs, { x0, x1 }, [...across, ...drawn.map(rule => ({ rules: [rule] }))].flatMap(({ rules }) => rules.filter(rule => !rule.virtual).flatMap(rule => rule.parts || [rule])), known);
    const added = xs.map((x, k) => ({ at: edges[k], rules: rows.flatMap((row, i) => (isAcross(row, x) || (grouped && i === grouped.row && grouped.under.some(([start, end]) => k >= start && k < end)) ? [] : [virtualRule(false, edges[k], lines[i].at, lines[i + 1].at)])) }));
    return makeTable(lines, [down[0], ...added, down[down.length - 1]]);
}

/** The line between a heading's two rows (see groupedHeading), only under its texts over several columns, drawn or not */
function lineUnderGroups({ rows: [first, second], under }, page, xs, { x0, x1 }) {
    const edges = [x0, ...xs, x1];
    const [[start]] = under;
    const group = first.find(({ spans }) => spans.some(({ from, to }) => xs.some(x => from < x - 1 && to > x + 1))) || first.find(({ spans }) => spans.some(({ from }) => from >= edges[start] - 1));
    const own = joinRules(page.rules.filter(rule => rule.horizontal && rule.at > group.y && rule.at < second[0].y - second[0].size * 0.5 && rule.from > x0 - 1 && rule.to < x1 + 1));
    const { at } = own[0] || rowLine([group], second[0], { x0, x1 });
    return { at, rules: [...under.map(([start, end]) => virtualRule(true, at, edges[start], edges[end + 1])), ...own.filter(rule => Math.abs(rule.at - at) <= 1)] };
}

/** Where lines across a table are drawn cell by cell, the places between its cells */
function cellEdges(rules, x0, x1) {
    const ends = rules.filter(rule => !rule.style).flatMap(({ parts = [] }) => {
        const own = parts.filter(({ from, to }) => to - from > MAX_DASH).sort((a, b) => a.from - b.from);
        return own.slice(1).filter(({ from }, i) => Math.abs(from - own[i].to) <= 1.5).map(({ from }) => from);
    });
    return levelsOf(ends.filter(x => x > x0 + 8 && x < x1 - 8), RULE_JOIN).map(({ value }) => value);
}

/** How many columns a row has text in */
const filledIn = (row, xs) => new Set(row.flatMap(({ spans }) => spans.map(({ from }) => xs.filter(x => from >= x - 1).length))).size;

/** Whether the names of a table of few columns start, or have their middles, where texts under them do, unlike a page's header with a text at each side */
function standsOver(heading, lines, xs) {
    const places = lines.flatMap(({ spans }) => spans.flatMap(({ from, to }) => [from, (from + to) / 2]));
    const isOver = heading.flatMap(({ spans }) => spans.slice(1)).map(({ from, to }) => places.some(x => Math.abs(x - from) <= 1 || Math.abs(x - (from + to) / 2) <= 1));
    return xs.length < 2 ? isOver.every(Boolean) : isOver.some(Boolean);
}

/** Whether the last text of a heading has any text of the lines under it below it */
function isOverText(heading, lines) {
    const last = heading.flatMap(({ spans }) => spans).reduce((found, span) => (span.from > found.from ? span : found));
    return lines.some(({ spans }) => spans.some(({ from, to }) => from < last.to + 1 && to > last.from - 1));
}

/** Whether lines are only labels with a colon or a list's marks with their text */
function isLabelList(lines, xs) {
    if (xs.length !== 1) return false;
    const cells = byColumn(lines, xs).map(line => line.cells);
    const [first, second] = [0, 1].map(k => cells.map(own => own[k]).filter(Boolean));
    const last = ({ words }) => words[words.length - 1].text;
    return first.filter(cell => /:$/.test(last(cell)) || (cell.words.length === 1 && (LIST_MARKER.test(last(cell)) || !/[\p{L}\p{N}]/u.test(last(cell))))).length > first.length * 0.4 ||
        second.filter(({ words }) => words[0].text.startsWith(':')).length > second.length * 0.4;
}

/**
 * The lines over or under some that keep to their columns, each a text's length from the one before
 * @param {Array<Object>} lines - From those outwards
 * @param {Array<{from: number, to: number}>} columns - What the text of each takes; made wider here
 */
function linesInColumns(lines, columns, at) {
    const found = [];
    let last = at;
    for (const line of lines) {
        if (line.isOut || Math.abs(line.y - last) > line.size * 3.2) break;
        // A note under the table begins at its edge, not at its cells' texts, or is in smaller letters
        const [{ from }] = line.spans;
        if (line.spans.length === 1 && found.length > 0 && (from < least(found.map(({ spans }) => spans[0].from)) - 1.5 || Math.abs(line.size - found[0].size) > 0.3)) break;
        const wider = columns.map(column => ({ ...column }));
        const away = (column, { from, to }) => Math.max(column.from - to, from - column.to);
        const isPlaced = line.spans.every(span => {
            const own = wider.filter(column => away(column, span) < 0);
            if (own.length > 1) return false;
            const [column] = own.length === 1 ? own : wider.map(other => other).sort((a, b) => away(a, span) - away(b, span));
            Object.assign(column, { from: Math.min(column.from, span.from), to: Math.max(column.to, span.to) });
            return true;
        });
        if (!isPlaced || wider.some((column, i) => i > 0 && column.from - wider[i - 1].to < line.size * 0.2)) break;
        wider.forEach((column, i) => Object.assign(columns[i], column));
        found.push(line);
        last = line.y;
    }
    return found;
}

/** What a line alone parts: the heading over it, which says how many columns there are, and the rows under it */
function underHeading(over, under, top) {
    const [near] = over;
    if (!near || near.isOut || top - near.y > near.size * 2.6) return null;
    const isBold = ({ spans }) => spans.every(isBoldText);
    // A line by itself in letters of another size, or that counts the tables, is a caption, no name
    const isCaption = ({ size, spans }) => spans.length === 1 && (Math.abs(size - near.size) > 0.3 || /^(?:Tablo|Çizelge|Şekil|Table) \d/u.test(spans[0].words.map(({ text }) => text).join(' ')));
    // A name is no longer than half of the table: more is a sentence
    const texts = [near, ...under.filter(({ isOut }) => !isOut)].flatMap(({ spans }) => spans);
    const width = most(texts.map(({ to }) => to)) - least(texts.map(({ from }) => from));
    const isSentence = ({ spans }) => spans.some(({ from, to }) => to - from > width * 0.6);
    let count = 1;
    while (count < Math.min(over.length, 4) && !over[count].isOut && !isCaption(over[count]) && !isSentence(over[count]) && over[count - 1].y - over[count].y <= near.size * 1.9 && isBold(over[count]) === isBold(near)) count++;
    // Plain lines in which sentences end are the last ones of columns of prose
    const endsSentence = ({ spans }) => spans.some(({ words }) => words.some(({ text }) => /\p{Ll}{3}\.$/u.test(text)));
    if (count > 1 && !isBold(near) && over.slice(0, count).filter(endsSentence).length > 1) return null;
    for (; count > 0; count--) {
        const heading = over.slice(0, count).reverse();
        const names = heading.findLast(({ spans }) => spans.length > 1);
        if (!names) continue;
        const isGroup = span => names.spans.filter(({ from, to }) => from < span.to && to > span.from).length > 1;
        const spans = heading.flatMap(line => line.spans);
        // (Blanks to sign on, over the names of those who do, name nothing)
        if (!spans.every(({ words }) => words.some(({ text }) => /[\p{L}\p{N}]/u.test(text)))) return null;
        const columns = joinSpans(spans.filter(span => !isGroup(span)), near.size * 0.3);
        if (columns.length < 2) continue;
        // A title over the table stands over all of it, not in one of its columns
        const isTitle = ({ spans: [first, ...more] }) => more.length === 0 && (isGroup(first) ? names.spans.every(({ from, to }) => from < first.to && to > first.from) : first.to - first.from > (columns[columns.length - 1].to - columns[0].from) * 0.5);
        if (count > 1 && isTitle(heading[0])) continue;
        // (Up to the heading of the next table)
        const next = under.findIndex((line, i) => i > 0 && areNames([line]) && !isBold(under[i - 1]));
        const rest = linesInColumns(next < 0 ? under : under.slice(0, next), columns, top);
        if (rest.length > 0) return { heading, rest };
    }
    return null;
}

/** The rows without a line of their own over the first and under the last of some lines: in the columns of the others, and as near to the line */
function besideLines(between, over, under, own) {
    const inside = between.flat();
    const xs = clearStrips(inside);
    if (xs.length === 0) return { heading: [], rest: [] };
    const all = inside.flatMap(({ spans }) => spans);
    const columns = [-Infinity, ...xs].map((x, i) => {
        const texts = all.filter(({ from, to }) => from >= x - 1 && to <= (i < xs.length ? xs[i] : Infinity) + 1);
        return { from: least(texts.map(({ from }) => from)), to: most(texts.map(({ to }) => to)) };
    });
    const isBold = ({ spans }) => spans.every(isBoldText);
    const steps = inside.slice(1).map((line, i) => line.y - inside[i].y).filter(step => step > inside[0].size * 0.9);
    // (A few steps can all be to a row further away)
    const pitch = least(steps.length > 3 ? steps : [...steps, inside[0].size * 1.9]);
    const rowAt = (lines, isUp) => {
        const at = own[isUp ? 0 : own.length - 1].at;
        const found = linesInColumns(lines, columns.map(column => ({ ...column })), at);
        const end = found.findIndex((line, i) => i > 0 && Math.abs(line.y - found[i - 1].y) > pitch * 1.1);
        const row = end < 0 ? found : found.slice(0, end);
        // Under the last row, the next table's heading can come
        if (!isUp && areNames(row) && !inside.every(isBold)) return [];
        // Over the names under a text over several columns there is that text's line
        const group = isUp && [1, 2].map(more => lines.slice(0, row.length + more)).find(own => own.length > row.length && own.every(line => !line.isOut && isBold(line)) &&
            at - own[own.length - 1].y < pitch * own.length * 1.3 && groupsOver(byColumn(cutAtColumns(own.map(line => ({ ...line })).reverse(), xs), xs), own.length - 1));
        if (group && !inside.every(isBold)) return group;
        // A title in larger letters is over the table
        while (row.length > 1 && row[row.length - 1].spans.length === 1 && row[row.length - 1].size > row[0].size + 0.3) row.pop();
        const room = between.map((part, i) => (part.length === 0 ? 0 : isUp ? own[i + 1].at - part[part.length - 1].y : part[0].y - own[i].at));
        if (row.length === 0 || Math.abs(row[0].y - at) > most(room) + 1.5) return [];
        const count = Math.max(filledIn(row, xs), ...row.map(({ spans }) => spans.length));
        const isHeading = isUp && count > xs.length * 0.7 && row.every(isBold) && !inside.every(isBold);
        const texts = row.flatMap(({ spans }) => spans);
        // (A total's label can be anywhere in the columns before it)
        return count > 1 && (isHeading || texts.filter(span => isLevelWith(span, all)).length >= Math.max(1, texts.length * 0.5)) ? row : [];
    };
    return { heading: rowAt(over, true).reverse(), rest: rowAt(under, false) };
}

/** The lines with texts that have room between them in one column, at the same places again (those of justified lines aren't): they are in columns of their own */
function looseLines(lines, xs) {
    const loose = lines.map(({ spans, size }) => spans.filter((span, i) => i > 0 && span.from - spans[i - 1].to > size && !xs.some(x => x >= spans[i - 1].to - 1 && x <= span.from + 1)));
    const isAgain = (span, i) => loose.some((others, k) => k !== i && others.some(({ from }) => Math.abs(from - span.from) <= 1));
    return lines.filter((line, i) => loose[i].some(span => isAgain(span, i)));
}

/**
 * Whether rows of text that only two lines or a frame show are a table's, not labels, a list, prose or a form
 * @param {Object} grid - See gridByText
 * @param {Array<Object>} own - The same lines before their texts were joined by column
 */
function isPlainGrid({ xs, parts, rows }, own) {
    const lines = parts.flat();
    const all = rows.flatMap(part => part.rows);
    if (looseLines(own, xs).length > Math.max(1, own.length * 0.2)) return false;
    return all.length > 1 && all.filter(row => filledIn(row, xs) > 1).length >= Math.max(2, all.length * 0.6) && !isLabelList(lines, xs) && !areProse(lines, xs);
}

/** Whether a column has a number, or an amount, in most of some rows: of names under signatures or labels with their values, none has */
function hasNumbers(rows, xs, shape = /^[^\p{L}]*\d/u) {
    const cells = rows.map(row => byColumn(row, xs).flatMap(line => line.cells.map((cell, column) => ({ cell, column })).filter(({ cell }) => cell)));
    const isNumber = ({ words: [{ text }] }) => shape.test(text);
    return [...xs, Infinity].some((_, k) => cells.filter(row => row.some(({ cell, column }) => column === k && isNumber(cell))).length >= rows.length * 0.8);
}

/**
 * Whether rows between two lines, which can as well part any two sections of a page, are a table's: with
 * numbers all down one column, of three or more, of two with their names in bold or of amounts, or with more rows under such names
 */
function isNumberGrid({ xs, rows: [{ rows }] }) {
    const start = rows.findIndex(row => !row.every(({ spans }) => spans.every(isBoldText)));
    // (Names can be plain as well)
    const isPlainHeading = start === 0 && rows.length > 2 && !rows[0].some(({ spans }) => spans.some(({ words }) => words.some(({ text }) => /\d/.test(text))));
    const body = rows.slice(isPlainHeading ? 1 : start);
    const isNamed = start > 0 && areNames(rows[start - 1]) && filledIn(rows[start - 1], xs) === xs.length + 1;
    const isFull = body.filter(row => filledIn(row, xs) > xs.length * 0.7).length >= body.length * 0.8;
    // (Under names that people sign below, there are only their own and a date)
    if (start < 0 || body.length < 2) return false;
    return hasNumbers(body, xs) ? isNamed || (isFull && (xs.length > 1 || (body.length > 2 && hasNumbers(body, xs, /^[^\p{L}]*\d,\d{2}$/u)))) : isNamed && isFull && body.length > 3;
}

/**
 * Whether three lines or more are a table's and don't only part the sections of a page: many stand between
 * single rows, or right under names in bold, or numbers go all down one column
 */
function isRuledGrid({ xs, rows }) {
    const parts = rows.filter(part => part.rows.length > 0);
    // (With texts level with each other: a blank and the next title are no row)
    const single = parts.filter(part => part.rows.length === 1 && part.rows[0].some(line => filledIn([line], xs) > 1));
    const all = parts.flatMap(part => part.rows);
    const names = parts[0].rows[parts[0].rows.length - 1];
    const body = all.slice(all.indexOf(names) + 1);
    return single.length >= Math.max(1, parts.length * 0.5) || areNames(names) || hasNumbers(body.length > 0 ? body : all, xs);
}

/**
 * The lines of a table with the last of the shorter ones under them, which part the rows that one label
 * goes for: of the same length as those between its lines, and no further apart
 */
function withShorterEnd(own, bounds, page) {
    const [first, last] = [own[0], own[own.length - 1]];
    if (own.length < 2 || first.rules.length === 0) return own;
    const [x0, x1] = [least(first.rules.map(({ from }) => from)), most(first.rules.map(({ to }) => to))];
    const shorter = page.rules.filter(({ horizontal, at, from, to }) => horizontal && at > first.at + 3 && from > x0 + 6 && Math.abs(to - x1) <= RULE_JOIN).sort((a, b) => a.at - b.at);
    const inner = shorter.filter(({ at }) => at < last.at - 3);
    if (inner.length === 0) return own;
    const ats = [...own, ...inner].map(({ at }) => at).sort((a, b) => a - b);
    const step = most(ats.slice(1).map((at, i) => at - ats[i])) * 1.2;
    let end = last;
    for (const rule of shorter.filter(({ at, from }) => at > last.at + 3 && at < bounds.y1 && Math.abs(from - inner[0].from) <= RULE_JOIN)) {
        if (rule.at - end.at > step) break;
        end = { at: rule.at, rules: [rule] };
    }
    return end === last ? own : [...own, end];
}

/**
 * The table of some lines across the page, one under the other or a single one under a heading: the
 * text between them and, right over and under them, the rows that have no line of their own there
 * @param {Array<{at: number, rules: Array<Object>}>} lined - The lines, as wide as each other
 * @param {{y0: number, y1: number}} bounds - Where the next such lines are that aren't the table's
 * @param {Array<number>} edges - Where its columns part, as shorter lines or colors show it
 * @param {Array<number>} [bands] - See bandEdges
 * @param {Array<Object>} [partial] - See partialBands
 * @returns {?Object}
 */
function rowTable(lined, bounds, page, edges, bands = [], partial = []) {
    const own = withShorterEnd(lined, bounds, page);
    const wide = own.flatMap(({ rules }) => rules);
    const [x0, x1] = [least(wide.map(({ from }) => from)), most(wide.map(({ to }) => to))];
    const linesIn = (y0, y1) => textSpans(page.lines, { x0: -Infinity, x1: Infinity, y0, y1 }, page.lines).map(line => {
        const spans = line.spans.filter(({ from, to }) => to > x0 && from < x1);
        const others = line.spans.filter(span => !spans.includes(span));
        // Text that goes on past the lines is none of the table's
        const isOut = spans.some(({ from, to }) => from < x0 - 1.5 || to > x1 + 1.5) || others.some(({ from, to }) => (to <= x0 ? x0 - to : from - x1) < line.size * 1.5);
        return { ...line, spans, isOut };
    }).filter(({ spans }) => spans.length > 0);
    const [top, bottom] = [own[0].at, own[own.length - 1].at];
    const inside = cutFullCells(linesIn(top, bottom));
    if (inside.some(({ isOut }) => isOut)) return null;
    const between = own.slice(1).map(({ at }, i) => inside.filter(({ y, size }) => isBetween(y - size / 3, own[i].at, at)));
    const [over, under] = [linesIn(bounds.y0, top).reverse(), linesIn(bottom, bounds.y1)];
    // The heading of a single line is over it, or between two if the page ends before the last one
    const isBold = lines => lines.length > 0 && lines.every(({ spans }) => spans.every(isBoldText));
    const names = own.length === 1 ? over : own.length === 2 && isBold(inside) && under.length > 0 && !isBold(under.slice(0, 1)) ? [...inside].reverse() : null;
    const named = names && underHeading(names, under, bottom);
    if (own.length === 1 && !named) return null;
    const isAlone = Boolean(named) && (own.length === 1 || named.heading.length === inside.length);
    const found = !isAlone ? besideLines(between, over, under, own) : own.length === 1 ? named : { ...named, heading: [] };
    // (A page's header, its first text, reaches from one end of its line to the other, isn't in bold or stands nearer to the paper's edge than text begins)
    const isHeader = found.heading.length > 0 && !page.lines.some(({ y }) => y < found.heading[0].y - found.heading[0].size * 0.5) &&
        (found.heading.some(({ spans }) => spans.length > 1 && spans[0].from - x0 <= 2 && x1 - spans[spans.length - 1].to <= 2) || (!isAlone && !isBold(found.heading)) || found.heading[0].y - found.heading[0].size < 42.5);
    const heading = isHeader && !isAlone ? [] : found.heading;
    // Text from one edge to the other, whatever its spaces, is a paragraph's after the table: a cell has margins
    const isStretched = ({ spans }) => spans[0].from - x0 <= 1.5 && x1 - spans[spans.length - 1].to <= 1.5;
    const after = found.rest.findIndex((line, i) => i > 0 && isStretched(line) && found.rest.slice(0, i).every(({ spans }) => spans[0].from - x0 > 3));
    let rest = after < 0 ? found.rest : found.rest.slice(0, after);
    // Where several texts of its last line go on right under it, though not in the columns, it is the lines of texts beside each other
    const last = rest[rest.length - 1];
    const next = last && under[under.indexOf(last) + 1];
    const goesOn = next && !next.isOut && next.y - last.y <= last.size * 1.5 && next.spans.filter(({ from }) => last.spans.some(span => Math.abs(span.from - from) <= 1)).length > (isAlone && rest.length === 1 ? 0 : 1);
    if (goesOn && isAlone) return null;
    if (goesOn) rest = [];

    const gridOfParts = () => gridByText([...(heading.length > 0 ? [heading] : []), ...between, ...(rest.length > 0 ? [rest] : [])], edges, x1);
    let grid = gridOfParts();
    if (isAlone) {
        // Names to sign under can follow it, in columns of their own (but a justified line can have a wide space after each word)
        const isStretchedOut = ({ spans }) => spans.length > grid.xs.length + 3 && spans.filter(({ words }) => words.length === 1).length > spans.length * 0.6;
        const [apart] = looseLines(rest.filter(line => !isStretchedOut(line)), grid.xs);
        if (apart) {
            rest = rest.slice(0, rest.indexOf(apart));
            if (rest.length === 0) return null;
            grid = gridOfParts();
        }
        // Its last row is the one before a wider step, or before a text by itself
        const { rows, gap } = grid.rows[1];
        const isNext = (row, step) => step <= gap * 1.1 + 1 || (step <= gap * 1.5 && filledIn(row, grid.xs) > Math.max(1, grid.xs.length * 0.6));
        let count = rows.findIndex((row, i) => i > 0 && !isNext(row, row[0].y - rows[i - 1][rows[i - 1].length - 1].y));
        if (count < 0) count = rows.length;
        while (count > 0 && filledIn(rows[count - 1], grid.xs) < 2) count--;
        const kept = rest.slice(0, sum(rows.slice(0, count).map(row => row.length)));
        if (kept.length === 0) return null;
        if (kept.length < rest.length) {
            // Texts whose next line had no room on their last aren't at their end there
            const [above, below] = byColumn(rest.slice(kept.length - 1, kept.length + 1), grid.xs);
            const widest = grid.xs.concat(0).map((_, k) => most(byColumn(kept, grid.xs).map(({ cells }) => (cells[k] ? cells[k].to - cells[k].from : 0)), 0));
            const isCut = below.y - above.y <= above.size * 1.5 && below.cells.some((cell, k) => cell && above.cells[k] && above.cells[k].words.length > 4 && wrapCost(above.cells[k], cell, widest[k], above.size) === 0);
            if (isCut) return null;
            rest = kept;
            grid = gridOfParts();
        }
        const [names, { rows: body }] = grid.rows;
        const isHeading = isBold(named.heading) && !isBold(rest);
        if (names.rows.length > 1 && !groupedHeading(grid.parts[0], grid.xs)) return null;
        if (body.filter(row => filledIn(row, grid.xs) > 1).length < Math.max(isHeading ? 1 : 2, body.length * 0.6)) return null;
        if (areProse(rest, grid.xs) && body.length < 2) return null;
        // Rows that fit hardly better than a single one are the lines of a page's columns of text
        if (grid.rows[1].cost > Math.max(grid.rows[1].whole * 0.6, 4)) return null;
        // A page's header with a text at each side also stands over a line, and labels with their values can come under it
        if (grid.xs.length < 2 && !isOverText(named.heading, rest)) return null;
        if (!isHeading && grid.xs.length < 3 && !standsOver(named.heading, rest, grid.xs)) return null;
        // (Its texts reach from one end of the line to the other)
        const isFull = named.heading.some(({ spans }) => spans.length > 1 && spans[0].from - x0 <= 2 && x1 - spans[spans.length - 1].to <= 2);
        if (isHeader || (isFull && (!isHeading && grid.xs.length < 2) || (filledIn(named.heading, grid.xs) < (grid.xs.length + 1) * 0.6 && !groupedHeading(grid.parts[0], grid.xs)))) return null;
    }
    let across = [
        ...(heading.length > 0 ? [{ at: heading[0].y - heading[0].size * 1.1, rules: [] }] : []), ...own,
        ...(rest.length > 0 ? [{ at: rest[rest.length - 1].y + rest[rest.length - 1].size * 0.4, rules: [] }] : [])
    ];
    const banded = isAlone ? null : atBands(across, grid, bands, { x0, x1 });
    const cut = banded && gridByText(banded.parts, edges, x1, true);
    const isBanded = Boolean(cut) && cut.xs.length === grid.xs.length && cut.xs.every((x, i) => Math.abs(x - grid.xs[i]) <= RULE_JOIN);
    if (isBanded) [grid, { across }] = [cut, banded];
    const { xs } = grid;
    if (xs.length === 0 || xs.length >= MAX_TABLE_COLUMNS || (edges.length === 0 && cutsSentences(grid))) return null;
    if (own.length === 2 && !isAlone && heading.length === 0 && !(isPlainGrid(grid, inside) && (edges.length > 0 || isBanded || isNumberGrid(grid)))) return null;
    // (Lines between rows that leave out a label going for several of them show a table too, with text on them where a blank has none)
    const isParted = () => {
        const shorter = page.rules.filter(({ horizontal, at, from, to }) => horizontal && at > own[0].at + 3 && at < own[own.length - 1].at - 3 && from > x0 + 6 && Math.abs(to - x1) <= RULE_JOIN &&
            inside.some(({ y, size, spans }) => at - y > 0 && at - y < size * 1.5 && spans.some(span => span.from >= from - 1)));
        return shorter.some((rule, i) => shorter.some((other, k) => k > i && other.at - rule.at > 3 && Math.abs(other.from - rule.from) <= RULE_JOIN));
    };
    // Columns of prose that weren't found as the page's own are read across outside a table, and one after the other in it
    const hasColumns = () => grid.parts.some(part => part.filter(({ spans }) => spans.filter(({ words }) => words.length > 3).length > 1).length > 2);
    if (own.length > 2 && edges.length === 0 && !isRuledGrid(grid) && !isParted() && !hasColumns()) return null;
    // Between a page's header over a line and one under the first part of its text, labels with their values are no table
    if (!isAlone && heading.length > 0 && !isBold(heading) && xs.length < 3 && between.some(part => part.length > 2) && (isLabelList(inside, xs) || !standsOver(heading, inside, xs)) && !hasColumns()) return null;
    return tableOfText(across, grid, [x0, x1].map(at => ({ at, rules: [] })), page, partial);
}

/** Where rows shaded in turn begin and end: areas of color all across, one or more side by side */
function bandEdges(fills, from, to) {
    const all = gridLines(fillEdges(fills).filter(({ horizontal }) => horizontal)).filter(({ rules }) => coveredLength(rules, from, to) > (to - from) * 0.95);
    return all.length > 2 ? all.map(({ at }) => at) : [];
}

/** The edges of such rows that leave out a label going for several of them, as lines nothing is drawn on */
function partialBands(fills, x0, x1) {
    const all = gridLines(fillEdges(fills).filter(({ horizontal }) => horizontal)).map(({ at, rules }) => ({ at, rules, from: least(rules.map(({ from }) => from)) }))
        .filter(({ rules, from }) => from > x0 + 6 && coveredLength(rules, from, x1) > (x1 - from) * 0.95);
    return all.length > 1 ? all.map(({ at, from }) => virtualRule(true, at, from, x1)) : [];
}

/**
 * The parts of a table between its lines, cut where the color of its rows changes as well: no row
 * goes over such an edge, wherever in their cells its texts stand
 * @returns {?{across: Array<Object>, parts: Array<Array<Object>>}} null if no edge is between texts
 */
function atBands(across, { parts }, bands, { x0, x1 }) {
    const result = { across: [], parts: [] };
    parts.forEach((part, i) => {
        const at = bands.filter(y => y > across[i].at && y < across[i + 1].at && part.some(line => line.y < y) && part.some(line => line.y > y));
        // (Edges with no text between them are those of an empty row, or of one color over another)
        const cuts = at.filter((y, k) => k === 0 || part.some(line => isBetween(line.y, at[k - 1], y)));
        [across[i], ...cuts.map(y => ({ at: y, rules: [virtualRule(true, y, x0, x1)] }))].forEach((line, k) => {
            result.across.push(line);
            result.parts.push(part.filter(({ y }) => (k === 0 || y > cuts[k - 1]) && (k === cuts.length || y <= cuts[k])));
        });
    });
    result.across.push(across[across.length - 1]);
    return result.parts.length > parts.length ? result : null;
}

/**
 * Tables that nothing drawn shows, only where nothing else looks like them: three columns or more, each with
 * its name in bold in one line, over three rows or more in the same columns, with numbers all down one. Names
 * under signatures, labels with their values and lists stay text
 */
function namedGrids(page, tables) {
    const found = [];
    const lines = textSpans(page.lines, { x0: -Infinity, x1: Infinity, y0: -Infinity, y1: Infinity });
    const isBold = ({ spans }) => spans.every(isBoldText);
    lines.forEach((line, i) => {
        const next = lines[i + 1];
        if (line.spans.length < 3 || !areNames([line]) || !next || isBold(next) || (found.length > 0 && line.y < found[found.length - 1].y1)) return;
        const y1 = least(tables.filter(({ y0 }) => y0 > line.y).map(({ y0 }) => y0));
        const at = line.y + line.size * 0.35;
        // (The names can go over several lines)
        const from = lines.slice(0, i).findLastIndex((above, k) => !areNames([above, line]) || lines[k + 1].y - above.y > line.size * 1.3) + 1;
        const named = underHeading(lines.slice(from, i + 1).reverse(), lines.slice(i + 1).filter(({ y }) => y < y1), at);
        if (!named) return;
        const spans = [...named.heading, ...named.rest].flatMap(own => own.spans);
        // The last column reaches as far to the right of its middle as to the left, where its texts stand there
        const [before, last] = line.spans.slice(-2);
        const middle = (last.from + last.to) / 2;
        const own = spans.filter(({ from, to }) => from < last.to && to > last.from);
        const half = own.every(({ from, to }) => Math.abs((from + to) / 2 - middle) <= 1) ? (middle - (before.from + before.to) / 2) / 2 : 0;
        const rule = virtualRule(true, at, least(spans.map(({ from }) => from)) - 5, Math.max(most(spans.map(({ to }) => to)) + 5, middle + half));
        const table = rowTable([{ at, rules: [rule] }], { y0: named.heading[0].y - line.size, y1 }, page, []);
        if (!table || table.xs.length < 4 || table.ys.length < 5) return;
        const xs = table.xs.slice(1, -1);
        const rows = table.ys.slice(2).map((y, k) => textSpans(page.lines, { ...table, y0: table.ys[k + 1], y1: y }));
        const isFull = rows.filter(row => filledIn(row, xs) > xs.length * 0.7).length >= rows.length * 0.8;
        if (isFull && hasNumbers(rows, xs)) found.push(table);
    });
    return found;
}

/**
 * Give a table with no lines down it its columns, and the rows that have no line between them, where
 * the text in it stands in them
 * @param {boolean} [isBanded] - See gridByText
 * @returns {?Object} The table with them, or null if its text isn't in columns
 */
function splitByText(table, page, isBanded = false) {
    const { across, down, ys } = table;
    const inside = down.slice(1, -1);
    if (inside.some(({ rules }) => rules.some(rule => !rule.virtual))) return null;
    const parts = ys.slice(1).map((y, i) => textSpans(page.lines, { x0: table.x0, x1: table.x1, y0: ys[i], y1: y }));
    const [line] = parts.flat();
    if (line && across.length < 4 && inside.length === 0 && hasProseAcross(parts.flat(), table.x1 - line.size * 0.5)) return null;
    cutFullCells(parts.flat());
    const grid = gridByText(parts, inside.map(({ at }) => at), table.x1, isBanded);
    if (grid.xs.length === 0 || grid.xs.length >= MAX_TABLE_COLUMNS || (inside.length === 0 && cutsSentences(grid))) return null;
    // (Columns of prose are read one after the other, unless their paragraphs start level each time)
    const [{ rows, cost, whole }] = grid.rows;
    const areBeside = () => rows.length > 1 && cost <= whole * 0.45 && cost + 4 <= whole && rows.slice(1).every(row => filledIn(row, grid.xs) > 1) && areProse(parts.flat(), grid.xs, 0.6);
    if (across.length === 2 && !isPlainGrid(grid, parts.flat()) && !areBeside()) return null;
    const result = tableOfText(across, grid, [down[0], down[down.length - 1]], page);
    for (const rule of table.rules) result.rules.add(rule);
    return result;
}

/**
 * Give a table with lines down it the rows that have none between them: where lines of text stand
 * between two of its lines across, in all of its columns
 */
function addTextRows(table, page) {
    const { xs, ys, inner } = table;
    if (xs.length < 3) return table;
    const inside = xs.slice(1, -1);
    const isAllBold = own => own.every(({ spans }) => spans.every(isBoldText));
    // (Names so close that they read as one, a little over the lines drawn between them, are over no group of columns)
    const headingOf = lines => {
        // (Its rows are in bold, over others that aren't)
        const bold = lines.findIndex(line => !isAllBold([line]));
        const found = groupedHeading(bold > 1 ? lines.slice(0, bold) : lines, inside);
        const heading = found && bold > 1 ? { ...found, body: lines.slice(bold) } : found;
        // (but one drawn only from under a text over two columns on parts their names)
        const [first, second] = lines;
        const startsUnder = k => isAllBold([first, second]) && !table.down[k + 1].rules.some(rule => rule.from < Math.min(first.y - 1, ys[1]) && rule.to > ys[0]);
        const isParted = ([start, end]) => inside.some((_, k) => k >= start && k < end && !(table.has(false, k + 1, ys[0], ys[1]) || { virtual: true }).virtual && !startsUnder(k));
        return heading && !heading.under.some(isParted) ? heading : null;
    };
    const parts = ys.slice(1).map((y, row) => {
        // A cell that goes on over or under the row isn't cut
        const isClosed = xs.slice(1).every((x, i) => [row, row + 1].every(at => at === 0 || at === ys.length - 1 || table.has(true, at, xs[i], x)));
        // (The wide spaces of justified text part no columns, as the lines tell where these are)
        const lines = isClosed ? joinCells(cutSpans(textSpans(page.lines, { x0: table.x0, x1: table.x1, y0: ys[row], y1: y }), xs), inside) : [];
        const isAcross = lines.some(({ spans }) => spans.some(({ from, to }) => xs.some(x => from < x - 1 && to > x + 1)));
        return isAcross && (row > 0 || !headingOf(lines)) ? [] : lines;
    });
    const isRuled = ys.length > 4;
    const added = parts.flatMap((lines, part) => {
        const heading = part === 0 && headingOf(lines);
        if (heading) {
            // (The first rows can stand right under the names, with no line between them)
            const { body = [] } = heading;
            const rows = body.length > 0 ? [heading.rows[1], ...rowsByText(body, inside, 0.5, table.x1).rows] : [];
            return [lineUnderGroups(heading, page, inside, table), ...rows.slice(1).map(([first], i) => rowLine(rows[i], first, table))];
        }
        if (lines.length < (isRuled ? 3 : 2)) return [];
        // Lists beside each other, as in a page's columns, are read one after the other
        const marked = lines.flatMap(({ spans }) => spans).filter(({ from, words }) => from >= inside[0] - 1 && words.length > 1 && LIST_MARKER.test(words[0].text));
        if (marked.length > lines.length * 0.3) return [];
        if (!isRuled) {
            const { rows, cost, whole, gap } = rowsByText(lines, inside, 0.5, table.x1);
            // Room left between some lines, as for a signature, parts no rows
            const apart = rows.slice(1).filter(([first], i) => first.y - rows[i][rows[i].length - 1].y > gap * 1.8);
            if (apart.length > (rows.length - 1) * 0.3) return [];
            // Two paragraphs beside two others can be one row, but hardly in four columns. Names that wrap
            // leave columns empty in their second line
            const isWide = xs.length > 4;
            const isRow = row => (row.length === 1 || isWide) && filledIn(row, inside) === xs.length - 1;
            // (Two that are counted are rows, however long they are)
            const numberOf = row => {
                const own = row.flatMap(({ spans }) => spans).filter(({ from }) => from < inside[0]);
                return own.length === 1 && own[0].words.length === 1 && /^\d+[.)]?$/.test(own[0].words[0].text) ? parseInt(own[0].words[0].text, 10) : NaN;
            };
            const areCounted = rows.length === 2 && numberOf(rows[1]) === numberOf(rows[0]) + 1 && rows.every(row => filledIn(row, inside) === xs.length - 1);
            if (rows.length < 2 || cost + (isWide ? 1.5 : 2) > whole || (rows.length === 2 && !rows.every(isRow) && !areCounted) || rows.filter(row => filledIn(row, inside) > 1).length < rows.length * 0.6) return [];
            return rows.slice(1).map(([first], i) => rowLine(rows[i], first, table));
        }
        const rows = areProse(lines, inside) ? null : tableRows(lines, inside, true);
        // Paragraphs one under the other in the cells of a row begin level too, but a row's first cell is short
        const isShort = own => own.filter(({ spans }) => spans[0].from < xs[1]).length <= 1;
        if (rows && rows.filter(isShort).length < rows.length * 0.75) return [];
        return rows ? rows.slice(1).map(([first], i) => rowLine(rows[i], first, table)) : [];
    });
    if (added.length === 0) return table;
    return Object.assign(makeTable([...table.across, ...added].sort((a, b) => a.at - b.at), table.down), { rules: table.rules, inner });
}

/**
 * Whether lines across a page only underline the headings of a form's parts: each has a text by
 * itself right over it, and there are labels with a blank to fill in, drawn after them, between them
 */
function isForm(rules, page) {
    const [{ from, to, at: top }] = rules;
    const isIn = line => line.x0 >= from - 3 && line.x0 < to;
    const isHeading = ({ at }) => page.lines.some(line => isIn(line) && isBetween(at - line.y, 0, line.size) && line.words.every((word, i) => i === 0 || word.x0 - line.words[i - 1].x1 < line.size) &&
        !/[:.]$/.test(line.words[line.words.length - 1].text));
    const blanks = page.rules.filter(rule => rule.horizontal && rule.at > top && rule.at < rules[rules.length - 1].at && rule.from > from + 12 && rule.to <= to + 3);
    const isLabelled = ({ at, from: start }) => page.lines.some(line => isBetween(at - line.y, -1, line.size * 0.5) && line.x1 <= start + 3 && /:$/.test(line.words[line.words.length - 1].text));
    return rules.every(isHeading) && blanks.filter(isLabelled).length > 1;
}

/** Whether lines are a heading's by themselves: names in bold, none of them a number */
const areNames = lines => lines.some(({ spans }) => spans.length > 1) && lines.every(({ spans }) => spans.every(span => isBoldText(span) && !/\d/.test(span.words.map(({ text }) => text).join(''))));

/**
 * Whether columns found by the text cut its sentences: lines parted at spaces no wider than those between
 * the words at both sides, as where the spaces of a few justified lines come to stand one under the other
 * @param {Object} grid - See gridByText
 */
function cutsSentences({ xs, parts }) {
    const lines = parts.flat();
    // (Justified cells have wide spaces too, but each of their lines begins at the column's edge)
    const starts = xs.map((x, k) => {
        const own = lines.flatMap(({ spans }) => spans).map(({ from }) => from).filter(from => from >= x - 1 && (k + 1 >= xs.length || from < xs[k + 1] - 1));
        const { value, weight } = heaviestGroup(own.map(from => [from, 1]), 1.5);
        return weight > own.length * 0.5 ? value : null;
    });
    const isLevel = from => starts.some(start => start !== null && Math.abs(from - start) <= 1.5);
    return lines.filter(({ spans }) => {
        const gaps = spans.flatMap(({ words }) => words.slice(1).map((word, i) => word.x0 - words[i].x1));
        return gaps.length > 2 && spans.slice(1).some(({ from }, i) => !isLevel(from) && from - spans[i].to <= median(gaps) * 1.35 + 0.1);
    }).length > 1;
}

/**
 * Whether a paragraph runs on from line to line over the places where other lines have the texts of their
 * columns: then the lines are parts of a page one under the other, not a table's
 * @param {Array<Object>} lines - See textSpans
 * @param {number} right - Where the page or the table leaves text no more room
 */
function hasProseAcross(lines, right) {
    const left = least(lines.map(({ spans }) => spans[0].from));
    const starts = lines.flatMap(({ spans }) => spans.slice(1).map(({ from }) => from));
    const others = lines.filter(({ spans }) => spans.length > 1).length;
    return others > 0 && lines.slice(1).some(({ y, spans: [below, ...more] }, i) => {
        const { y: at, size, spans: [above, ...rest] } = lines[i];
        const [word] = below.words;
        return rest.length === 0 && more.length === 0 && y - at < size * 1.9 && below.from - left <= 1 && above.from - left < size * 4 && above.words.length > 3 &&
            above.to + size * 0.2 + word.x1 - word.x0 > right - size * 0.5 && starts.some(from => from > above.from + size * 2 && from < above.to - size);
    });
}

/**
 * The runs of lines that are one table each, of some with rows of text between them: two tables of the
 * same width can have nothing drawn under the first and over the second, whose last and first rows then
 * stand between the same two lines, often with a note or a title between them
 * @returns {Array<Array<number>>} The first and the last line of each
 */
function tableRuns(stack, from, to, page) {
    if (to === from) return [[from, to]];
    const box = { x0: stack[from].from - 1, x1: stack[from].to + 1 };
    const whole = stack.slice(from, to).map((rule, i) => textSpans(page.lines, { ...box, y0: rule.at, y1: stack[from + i + 1].at }));
    const parts = whole.map(lines => cutFullCells(lines.map(line => ({ ...line }))));
    const isBold = lines => lines.length > 0 && lines.every(({ spans }) => spans.every(isBoldText));
    // A title, a note or prose across the columns of the rows over or under it, with more text between the same lines
    const nearby = (i, k) => clearStrips(parts.slice(Math.max(0, i), k).flat());
    const isBroken = (lines, i) => {
        const [first, second] = lines;
        // A caption or a sentence over the heading, under a line that isn't this table's
        const isCaption = lines.length === 2 && first.spans.length === 1 && second.spans.length > 1 && second.y - first.y > first.size * 1.2 && (i === 0 || areNames([second])) &&
            (Math.abs(first.size - second.size) > 0.3 || isBold([first]) !== isBold([second]));
        if (isCaption) return true;
        // Text far under a page header's line and close over the first one of a table is none of the table's
        const last = lines[lines.length - 1];
        if (i === 0 && last && first.y - stack[from].at > first.size * 4 && stack[from + 1].at - last.y < first.size * 2) return true;
        if (lines.length < 3) return false;
        // (Between rows of one table only the columns of both sides count: a few rows leave more strips free)
        const [above, below] = [nearby(i - 6, i), nearby(i + 1, i + 7)];
        const shared = above.filter(x => below.some(other => Math.abs(other - x) <= 6));
        const xs = shared.length > 0 && shared.length === Math.min(above.length, below.length) ? shared : [...above, ...below];
        const heading = i === 0 ? clearStrips(parts.flat()) : [];
        return whole[i].some(({ spans: [span, ...more] }) => more.length === 0 && xs.some(x => span.from < x - 1 && span.to > x + 1)) && !(heading.length > 0 && groupedHeading(lines, heading));
    };
    // The next table's heading over its own line, under the last rows of the one before, which has none under them
    const endsInHeading = i => {
        const lines = parts[i];
        const first = lines.findLastIndex(line => !areNames([line])) + 1;
        if (first < 2 || first === lines.length || isBold([lines[first - 1]])) return false;
        // (What stays over it has to be a table by itself: names over a single line)
        const names = i > 0 ? [] : textSpans(page.lines, { ...box, y0: stack[from].at - lines[0].size * 2.6, y1: stack[from].at });
        if (i === 0 && !names.some(({ spans }) => spans.length > 1)) return false;
        const { at } = stack[from + i + 1];
        const [under] = cutFullCells(textSpans(page.lines, { ...box, y0: at, y1: at + lines[first].size * 2.6 }));
        return Boolean(under) && under.spans.length > 1 && !isBold([under]);
    };
    // Or columns of prose between them, which are read by themselves
    const hasColumns = i => (page.others || []).some(({ top, bottom }) => top > stack[from + i].at - 1 && bottom < stack[from + i + 1].at + 1);
    // (nor are the items of a list, each a bullet beside text that goes on under itself, a row's)
    const isList = lines => {
        const items = lines.filter(({ spans: [first, ...rest] }) => rest.length > 0 && first.words.length === 1 && /^[^\p{L}\p{N}]$/u.test(first.words[0].text));
        const starts = items.map(({ spans }) => spans[1].from);
        const isUnder = ({ spans: [first] }) => Math.abs(first.from - starts[0]) <= 1.5;
        const own = lines.slice(lines.indexOf(items[0]), lines.indexOf(items[items.length - 1]));
        return items.length > 1 && own.length >= items.length && starts.every(x => Math.abs(x - starts[0]) <= 1.5) && own.every(line => items.includes(line) || isUnder(line));
    };
    const hasProse = i => hasColumns(i) || hasProseAcross(whole[i], stack[from].to) || isList(whole[i]);
    if (to - from < 2) return endsInHeading(0) || hasProse(0) ? [[from, from], [to, to]] : [[from, to]];
    const xs = clearStrips(parts.flat());
    const rows = parts.map(lines => rowsByText(joinCells(lines, xs), xs).rows);
    const isSingle = rows.map(own => own.length < 2);
    const isEven = xs.length > 0 && isSingle.filter(Boolean).length >= Math.max(1, rows.length * 0.5);
    // Or a text by itself in a part of several rows, over which there is more room than in any row
    const isSeam = i => isEven && !isSingle[i] && i > 0 && rows[i].length > 2 && filledIn(rows[i][0], xs) > 1 && filledIn(rows[i][rows[i].length - 1], xs) > 1 &&
        rows[i].slice(1, -1).some(row => row.every(({ spans }) => spans.length === 1));
    // Or the next table's heading
    const isHeading = i => i > 0 && !isBold(parts[i - 1]) && areNames(parts[i]);
    const seams = parts.map((lines, i) => i).filter(i => isBroken(parts[i], i) || isSeam(i) || isHeading(i) || endsInHeading(i) || hasProse(i));
    const starts = [0, ...seams.map(i => i + 1)];
    // One table right under another shares its line: the rows over it and those under it have other columns
    // (A name over several columns, or a text alone, shows fewer than its table has)
    const countsOf = (own, gap) => own.map(({ spans, size }) => joinSpans(spans, size * gap).length);
    const stripsOf = own => {
        const counts = countsOf(own, 0.6);
        return emptyStrips(own.filter((line, i) => counts[i] >= most(counts) * 0.6)).length;
    };
    // (Names in the middle over short texts at the left leave strips inside a column, and so do the wide spaces
    // of stretched text)
    // (nor have lines drawn cell by cell, all with the same cells, two tables between them)
    const cellsOf = ({ parts: own = [] }) => own.map(rule => Math.round(rule.from)).join();
    const isOneGrid = (stack[from].parts || []).length > 1 && stack.slice(from, to + 1).every(rule => cellsOf(rule) === cellsOf(stack[from]));
    // (nor rows with the same room from top to bottom between their columns)
    const isSame = (above, below) => above.length > 0 && above.length === below.length && above.every((x, i) => Math.abs(x - below[i]) <= 6);
    const isOther = (above, below) => !isOneGrid && above.length > 3 && below.length > 3 && Math.abs(stripsOf(above) - stripsOf(below)) > 1 && most(countsOf(above, 1.5)) !== most(countsOf(below, 1.5)) &&
        !isSame(clearStrips(above), clearStrips(below));
    return starts.flatMap((start, k) => {
        const end = k < seams.length ? seams[k] : to - from;
        const own = [];
        let first = start;
        for (let at = start + 1; at < end; at++) {
            if (!isOther(parts.slice(first, at).flat(), parts.slice(at, end).flat())) continue;
            own.push([from + first, from + at]);
            first = at;
        }
        return [...own, [from + first, from + end]];
    });
}

/**
 * Tables with lines only across, or only down: three or more of the same length, one under or next
 * to the other, with text in columns or cells between them
 * @param {Array<Object>} rules - The page's rules that meet no other
 * @param {Array<Object>} fills - See cellFills
 */
function openTables(rules, fills, page, letters) {
    const tables = [];
    for (const horizontal of [true, false]) {
        const stacks = [];
        for (const rule of rules.filter(own => own.horizontal === horizontal && own.to - own.from >= (horizontal ? 60 : 24)).sort((a, b) => a.at - b.at)) {
            const stack = stacks.find(([first]) => Math.abs(first.from - rule.from) <= RULE_JOIN && Math.abs(first.to - rule.to) <= RULE_JOIN);
            if (stack) stack.push(rule);
            else stacks.push([rule]);
        }
        const isWider = (rule, [first]) => rule.horizontal && (rule.from < first.from - RULE_JOIN || rule.to > first.to + RULE_JOIN) && rule.from < first.to && rule.to > first.from;
        for (const stack of stacks.filter(own => (horizontal || own.length > 1) && !(horizontal && isForm(own, page)))) {
            if (!horizontal) {
                const [first] = stack;
                const table = gridOf(withOuterColumns(stack, page), page, letters);
                if (!table || table.xs.length < 3) continue;
                // Between columns of prose they are the columns', unless paragraphs beside each other are rows,
                // in all of them: beside one line they can start level by chance (Headings, short paragraphs and
                // lists stand among them: half of the lines will do)
                const isOpen = [table.down[0], table.down[table.down.length - 1]].every(({ rules: own }) => own.every(rule => rule.virtual));
                const text = isOpen ? joinCells(textSpans(page.lines, table), table.xs.slice(1, -1)) : [];
                if (isOpen && areProse(text, table.xs.slice(1, -1), 0.5) && !table.xs.slice(1, -1).every(x => proseRows(text, [x]))) continue;
                if (first.to - first.from > page.height * 0.6) {
                    // Rules between columns of prose, down the page, aren't a table's, but it may go
                    // on over a whole page between its outer lines
                    if (table.down[0].rules.some(rule => !rule.virtual) && table.down[table.down.length - 1].rules.some(rule => !rule.virtual)) {
                        const rows = table.across.length === 2 && tableRows(joinCells(textSpans(page.lines, table), table.xs.slice(1, -1)), table.xs.slice(1, -1));
                        tables.push(rows ? addTextRows(table, page) : table);
                    }
                    continue;
                }
                const cells = table.xs.slice(1).map((x, i) => letters.inBox({ x0: table.xs[i], x1: x, y0: table.y0, y1: table.y1 }).length);
                const isCrossed = textSpans(page.lines, table).some(({ spans }) => spans.some(({ from, to }) => table.xs.slice(1, -1).some(x => from < x - 1 && to > x + 1)));
                if (cells.filter(count => count > 0).length > 1 && !isCrossed) tables.push(addTextRows(table, page));
                continue;
            }
            // Text all across parts one table from the next, and what is over or under a table from it
            const box = { x0: stack[0].from, x1: stack[0].to };
            // Under lines drawn cell by cell, one in one piece over which a text of its own stands at the margin is
            // the border of a heading, not the table's
            const isParted = rule => (rule.parts || []).length > 1;
            if (stack.length > 3 && stack.slice(0, -1).every(isParted) && !isParted(stack[stack.length - 1])) {
                const own = textSpans(page.lines, { ...box, y0: stack[stack.length - 2].at, y1: stack[stack.length - 1].at });
                const last = own[own.length - 1];
                if (own.length > 1 && last.spans.length === 1 && last.spans[0].from < box.x0 + 8 && last.y - own[own.length - 2].y > last.size * 1.8) stack.pop();
            }
            const steps = stack.slice(1).map((rule, i) => rule.at - stack[i].at);
            const isRow = stack.slice(1).map((rule, i) => {
                const own = textSpans(page.lines, { ...box, y0: stack[i].at, y1: rule.at });
                // (An item's number stands as close to its text as some columns do, but there are only the two)
                // Under a line of the page's header, a title in the middle of the page isn't in a table's first row
                const [title, ...rest] = own;
                const isInMiddle = ({ spans: [span] }) => Math.abs(span.from + span.to - box.x0 - box.x1) <= 3;
                const isTitle = i === 0 && rest.length > 0 && title.spans.length === 1 && isInMiddle(title) && title.size > rest[rest.length - 1].size * 1.1;
                // (nor are the end of a paragraph or a header's text, a heading and the table's own title, apart from each other)
                const areApart = i === 0 && rest.length > 0 && own.every(({ spans }) => spans.length === 1) && own.some(isInMiddle) && !own.every(isInMiddle) &&
                    rest.some((line, k) => line.y - own[k].y > line.size * 1.8);
                // (nor are a table's last row, which has no line under it, a heading at the margin apart from what is over
                // and under it, and the names of the next table's columns)
                const isAtMargin = ({ spans }) => spans.length === 1 && spans[0].from < box.x0 + 8;
                const isHeadingOver = (line, k) => k > 0 && k < own.length - 1 && isAtMargin(line) && line.y - own[k - 1].y > line.size * 1.8 && own[k + 1].y - line.y > own[k + 1].size * 1.5;
                const isBetweenTables = own.length > 2 && rule.at - stack[i].at > median(steps) * 2.5 && own[0].spans.length > 1 && own[own.length - 1].spans.length > 1 && own.some(isHeadingOver);
                // (nor are lines of text all across, such as a note and a list, over those names)
                // (but the lines of a cell's text end before the next column)
                const areWide = (lines, row) => lines.every(isAcross) && lines.some(({ spans }) => spans[spans.length - 1].to > row.spans[1].from + 1);
                const isAcross = line => joinSpans(line.spans, line.size * 1.5).length === 1 && line.spans[0].from < box.x0 + (box.x1 - box.x0) * 0.2;
                const areOver = own.length > 2 && rule.at - stack[i].at > median(steps) * 2.5 && own[own.length - 1].spans.length > 2 && areWide(own.slice(0, -1), own[own.length - 1]);
                // (nor is what follows a last row without a line under it, up to the next line as wide: a paragraph, a heading)
                const isRunOut = own.length > 1 && rule.at - stack[i].at > median(steps) * 2.5 && own[0].spans.length > 1 && own[1].y - own[0].y > own[1].size * 1.8 && areWide(own.slice(1), own[0]);
                if (isTitle || areApart || isBetweenTables || areOver || isRunOut) return null;
                const countAt = gap => joinSpans(own.flatMap(line => line.spans), own[0].size * gap).length;
                return own.length > 0 && rule.at - stack[i].at < page.height * 0.5 && (countAt(0.9) > 1 || countAt(0.55) > 2);
            });
            // Where a text fills its column up to the next, the strips of the rows over or under it show it
            const lined = isRow.some(Boolean) || stack.some(rule => headingBefore(rule, page)) ? cutFullCells(textSpans(page.lines, { ...box, y0: stack[0].at, y1: stack[stack.length - 1].at })) : [];
            const linesOf = i => lined.filter(({ y, size }) => isBetween(y - size / 3, stack[i].at, stack[i + 1].at));
            isRow.forEach((isOne, i) => {
                if (isOne === null) return;
                const near = isOne ? [] : [i - 1, i + 1].filter(k => isRow[k] === true).map(linesOf).filter(own => own.length > 0);
                const spans = near.length > 0 && stack[i + 1].at - stack[i].at < page.height * 0.5 ? linesOf(i).flatMap(line => line.spans) : [];
                const isParted = xs => xs.length > 0 && xs.every(x => spans.some(({ to }) => to <= x + 1) && spans.some(({ from }) => from >= x - 1) && !spans.some(({ from, to }) => from < x - 1 && to > x + 1));
                if ((spans.length > 0 && near.some(own => isParted(emptyStrips(own)))) || (!isOne && (headingLine(stack[i], stack[i + 1], page) || (linesOf(i).length > 0 && headingBefore(stack[i], page))))) isRow[i] = 'filled';
            });
            // Between lines drawn cell by cell, all with the same cells, a label whose value is empty is a row, too
            const cellsOf = rule => (isParted(rule) ? rule.parts.map(({ from }) => Math.round(from)).join() : null);
            isRow.forEach((isOne, i) => {
                const own = isOne === false ? textSpans(page.lines, { ...box, y0: stack[i].at, y1: stack[i + 1].at }) : [];
                if (own.length === 1 && own[0].spans.length === 1 && cellsOf(stack[i]) && cellsOf(stack[i]) === cellsOf(stack[i + 1]) && [i - 1, i + 1].some(k => isRow[k] === true && cellsOf(stack[k]) === cellsOf(stack[k + 1]) && cellsOf(stack[k]) === cellsOf(stack[i]))) isRow[i] = 'filled';
            });
            // The rest of a row of the page before can have text only in a further column, where the next rows have it as well
            if (stack[0].at < page.height * 0.25 && isRow[0] === false && isRow[1] === true) {
                const [rest, next] = [0, 1].map(k => textSpans(page.lines, { ...box, y0: stack[k].at, y1: stack[k + 1].at }));
                const all = next.flatMap(({ spans }) => spans.map(({ from }) => from));
                const starts = all.filter(x => x > least(all) + 12);
                // (At the page's top: whether that page ends with a table isn't known yet)
                if (rest.length > 0 && rest.every(({ spans }) => spans.length === 1 && starts.some(x => Math.abs(x - spans[0].from) <= 1.5))) isRow[0] = 'filled';
            }
            // Right under a heading, the rest of a row that the page's end cut can be empty
            isRow.forEach((isOne, i) => {
                if (!isOne && isRow[i + 1] && textSpans(page.lines, { ...box, y0: stack[i].at, y1: stack[i + 1].at }).length === 0 && headingLine(stack[i], stack[i + 2], page)) isRow[i] = 'empty';
            });
            const isSentence = i => {
                const words = textSpans(page.lines, { ...box, y0: stack[i].at, y1: stack[i + 1].at }).flatMap(({ spans }) => spans.flatMap(span => span.words));
                return words.length > 3 && /\.$/.test(words[words.length - 1].text);
            };
            // Each run of rows is a table, and so can be what is under a heading over a line by itself
            const runs = [];
            for (let from = 0, to; from < stack.length; from = to + 1) {
                to = from;
                // A title or a total between rows is one of them, a sentence stands between two tables
                while (to < isRow.length && (isRow[to] || (to > from && isRow[to + 1] && stack[to + 1].at - stack[to].at < 40 && !isSentence(to)))) to++;
                runs.push(...tableRuns(stack, from, to, page));
            }
            let end = -Infinity;
            runs.forEach(([from, to], i) => {
                const lines = stack.slice(from, to + 1).map(rule => ({ at: rule.at, rules: [rule] }));
                const [{ from: left, to: right }] = stack;
                const colored = fills.filter(({ x0, x1, y0, y1: end }) => from < to && x0 > left - 1.5 && x1 < right + 1.5 && y0 > stack[from].at - 1.5 && end < stack[to].at + 1.5);
                const drawn = cellEdges(stack.slice(from, to + 1), left, right);
                // (Colors that meet side by side show where the columns part too)
                const edges = drawn.length > 0 ? drawn : levelsOf(meetingFills(colored).filter(x => x > left + 8 && x < right - 8), RULE_JOIN).map(({ value }) => value);
                const [bands, partial] = [bandEdges(colored, left, right), partialBands(colored, left, right)];
                // (A line under some names of a heading, over the table's own line, begins no table)
                const wider = from === to ? page.rules.filter(rule => rule.at > stack[to].at && isWider(rule, stack)).map(({ at }) => at) : [];
                const y1 = least([i + 1 < runs.length ? stack[to + 1].at : Infinity, ...wider]);
                const start = k => Math.max(end, k > 0 ? stack[k - 1].at : -Infinity);
                // The first row can be a title over the others, but only right under the table's heading
                const isTitled = from > 0 && stack[from].at - stack[from - 1].at < 40 && stack[from - 1].at > end && textSpans(page.lines, { ...box, y0: stack[from - 1].at, y1: stack[from].at }).length === 1;
                const titled = isTitled ? rowTable([{ at: stack[from - 1].at, rules: [stack[from - 1]] }, ...lines], { y0: start(from - 1), y1 }, page, edges, bands, partial) : null;
                const table = titled && titled.y0 < stack[from - 1].at - 1 ? titled : rowTable(lines, { y0: start(from), y1 }, page, edges, bands, partial);
                if (!table) return;
                tables.push(table);
                end = table.y1;
            });
        }
    }
    // The lines that leave out a label going for several rows are a part of the table of those all across
    const isPart = (table, other) => other !== table && boxWidth(other) > boxWidth(table) + 3 && [table.x0, table.x1].every(x => other.xs.some(at => Math.abs(at - x) <= 3)) &&
        Math.min(table.y1, other.y1) - Math.max(table.y0, other.y0) > boxHeight(table) * 0.8;
    return tables.filter(table => !tables.some(other => isPart(table, other)));
}

/**
 * The texts of a line right over or under a table: not those beside it that are in another column of
 * the page, where the next line starts at the same place
 */
function spansAt(line, { x0, x1 }, page) {
    const [{ spans }] = textSpans([line], { x0: -Infinity, x1: Infinity, y0: -Infinity, y1: Infinity }, page.lines);
    const own = spans.filter(span => span.to > x0 && span.from < x1);
    const rest = spans.filter(span => !own.includes(span));
    if (own.length === 0 || rest.length === 0) return spans;
    const isApart = [...rest.map(({ to }) => x0 - to), ...rest.map(({ from }) => from - x1)].filter(gap => gap > 0).every(gap => gap > line.size * 1.5);
    const isColumn = start => page.lines.filter(({ y, words }) => isBetween(y - line.y, 0, line.size * 2.5) && words.some((word, i) => Math.abs(word.x0 - start) <= 1.5 && words.length > i + 3)).length > 0;
    const sides = [rest.filter(({ to }) => to <= x0), rest.filter(({ from }) => from >= x1)].filter(side => side.length > 0);
    return isApart && sides.every(([first]) => isColumn(first.from)) ? own : spans;
}

/** Whether all words of some spans are bold */
const areBold = spans => spans.every(isBoldText);

/**
 * The edge, not drawn, over a heading without a line of its own there: bold texts right over the first
 * line of a table, one for each column of what is under it, which isn't all bold
 * @returns {?Object} A virtual rule
 */
function headingLine(top, bottom, page) {
    const near = page.lines.filter(line => isBetween(top.at - line.y, 0, line.size * 0.8) && line.x0 < top.to && line.x1 > top.from);
    const under = cutFullCells(textSpans(page.lines, { x0: top.from, x1: top.to, y0: top.at, y1: bottom.at }));
    if (near.length !== 1 || under.length === 0) return null;
    const [line] = near;
    const spans = spansAt(line, { x0: top.from, x1: top.to }, page);
    const xs = emptyStrips(under);
    const isOwn = (span, i) => span.from >= (i > 0 ? xs[i - 1] : top.from - 1) && span.to <= (i < xs.length ? xs[i] : top.to + 1);
    if (xs.length === 0 || spans.length !== xs.length + 1 || !spans.every(isOwn) || !areBold(spans) || areBold(under.flatMap(own => own.spans))) return null;
    return virtualRule(true, line.y - line.size * 1.1, top.from, top.to);
}

/** The lines down a table without any at its sides, with those where the text of its outer columns ends */
function withOuterColumns(rules, page) {
    const [first, last] = [rules[0], rules[rules.length - 1]];
    const box = { x0: -Infinity, x1: Infinity, y0: first.from, y1: first.to };
    const spans = textSpans(page.lines, box).flatMap(line => line.spans);
    // All its text parted by its lines
    if (spans.some(span => rules.some(rule => span.from < rule.at - 1 && span.to > rule.at + 1))) return rules;
    const [before, after] = [spans.filter(span => span.to <= first.at + 1), spans.filter(span => span.from >= last.at - 1)];
    const isFar = first.at - Math.min(first.at, ...before.map(span => span.from)) > page.width * 0.6 || Math.max(last.at, ...after.map(span => span.to)) - last.at > page.width * 0.6;
    if (isFar) return rules;
    return [
        ...(before.length > 1 ? [virtualRule(false, least(before.map(span => span.from)) - 5.4, first.from, first.to)] : []), ...rules,
        ...(after.length > 1 ? [virtualRule(false, most(after.map(span => span.to)) + 5.4, first.from, first.to)] : [])
    ];
}

/**
 * The other lines of a row under the last line of a table: those that go on in its columns after a line
 * without room for their first word, and what else its other columns hold as close as in the rows above
 * @returns {Array<Object>} See textSpans
 */
function openRowRest(first, { x0, x1, xs, ys }, page) {
    const cut = own => cutSpans(own, xs.slice(1, -1));
    const all = { x0: -Infinity, x1: Infinity };
    const columnOf = ({ from }) => xs.findLastIndex(x => from >= x - 1);
    const steps = ys.slice(1).flatMap((y, i) => {
        const own = textSpans(page.lines, { ...all, y0: ys[i], y1: y });
        return own.slice(1).map((line, k) => line.y - own[k].y);
    });
    const inside = cut(textSpans(page.lines, { x0, x1, y0: ys[0], y1: ys[ys.length - 1] })).flatMap(line => line.spans);
    const [start, ...lines] = cut(textSpans(page.lines, { ...all, y0: first.y - first.size * 0.5, y1: Infinity }, page.lines));
    const own = [start];
    const isWrapped = span => {
        const upper = own.flatMap(line => line.spans).findLast(other => columnOf(other) === columnOf(span));
        const [word] = span.words;
        return Boolean(upper) && (/^(?:\(|\p{Ll})/u.test(word.text) || upper.to + word.x1 - word.x0 + first.size * 0.2 > xs[columnOf(upper) + 1] - Math.min(Math.max(0, upper.from - xs[columnOf(upper)]), first.size));
    };
    for (const line of lines) {
        if (line.y - own[own.length - 1].y > most(steps, 0) + 0.5) break;
        if (line.spans.some(({ from, to }) => from < x0 - 1 || to > x1 + 1 || xs.slice(1, -1).some(x => from < x - 1 && to > x + 1))) break;
        const goesOn = line.spans.every(isWrapped);
        if (!goesOn && !(own.length > 1 && line.spans.every(span => columnOf(span) > 0 && isLevelWith(span, inside)))) break;
        own.push(line);
    }
    return own.slice(1);
}

/**
 * Give a table the row right over or under it that has no lines, as a heading or a total without
 * borders: two texts or more that line up with those in its columns
 */
function addOpenRows(table, page, tables) {
    if (table.xs.length < 3) return table;
    const { xs, x0, x1, inner } = table;
    const inside = textSpans(page.lines, table).flatMap(line => line.spans);
    let result = table;
    for (const isTop of [true, false]) {
        const edge = isTop ? table.y0 : table.y1;
        const near = page.lines.filter(line => (isTop ? isBetween(edge - line.y, 0, line.size * 0.8) : isBetween(line.y - edge, line.size * 0.5, line.size * 1.5)));
        if (near.length !== 1) continue;
        const [line] = near;
        const all = spansAt(line, table, page);
        const isInColumn = span => xs.some((x, i) => i > 0 && span.from >= xs[i - 1] - 1 && span.to <= x + 1);
        // (A heading in bold, one for each column, can stand in the middle over texts at the left)
        const isHeading = isTop && all.length === xs.length - 1 && areBold(all) && all.every((span, i) => span.from >= xs[i] - 1 && span.to <= xs[i + 1] + 1) &&
            !areBold(textSpans(page.lines, { x0, x1, y0: table.ys[0], y1: table.ys[1] }).flatMap(own => own.spans));
        if (all.length < 2 || !all.every(span => isInColumn(span) && (isHeading || isLevelWith(span, inside)))) continue;
        const rest = isTop ? [] : openRowRest(line, table, page);
        const at = isTop ? line.y - line.size * 1.1 : (rest.length > 0 ? rest[rest.length - 1] : line).y + line.size * 0.35;
        const band = { x0, x1, y0: Math.min(at, edge), y1: Math.max(at, edge) };
        if (tables.some(other => other !== table && boxesTouch(other, band, -1))) continue;
        // Text that goes on in columns further away, such as names for signatures, is no row (words of a
        // justified line stand a little apart, too)
        const isNext = other => isBetween(isTop ? line.y - other.y : other.y - line.y, line.size * 0.5, line.size * 2.2);
        if (rest.length === 0 && textSpans(page.lines.filter(isNext), { x0, x1, y0: -Infinity, y1: Infinity }, page.lines).some(({ spans, size }) => spans.some((span, i) => i > 0 && span.from - spans[i - 1].to > size * 1.5))) continue;
        const row = { at, rules: [] };
        const down = result.down.map(({ at: x, rules }) => ({ at: x, rules: [...rules, virtualRule(false, x, band.y0, band.y1)] }));
        const { rules } = result;
        const across = result.across.map((own, i) => (i === (isTop ? 0 : result.across.length - 1) ? { at: own.at, rules: [...own.rules, virtualRule(true, own.at, x0, x1)] } : own));
        result = makeTable(isTop ? [row, ...across] : [...across, row], down);
        Object.assign(result, { rules, inner });
    }
    return result;
}

/**
 * The start of a table at the foot of a page, too short to be told by itself: its heading, which the
 * table at the top of the next page has again at the same places, and what stands under it
 * @param {Object} page
 * @param {Object} next - The page after it, both with their lines
 * @returns {?Object} The table
 */
function tableStart(page, next) {
    const [table] = findPageTables(next).tables;
    if (!table || table.xs.length < 3 || table.ys.length < 3) return null;
    const { x0, x1, xs } = table;
    const all = { x0: -Infinity, x1: Infinity, y0: -Infinity, y1: Infinity };
    const again = next.lines.filter(line => isBetween(line.y - line.size / 3, table.y0, table.ys[1]));
    const isSame = line => line.text === again[0].text && Math.abs(line.x0 - again[0].x0) <= 1.5 && Math.abs(line.x1 - again[0].x1) <= 1.5;
    const from = again.length === 1 && again[0].words.length > 1 ? page.lines.findLastIndex(isSame) : -1;
    if (from < 0) return null;
    const [heading, ...rest] = textSpans(page.lines.slice(from), all, page.lines);
    const under = [];
    for (const line of rest) {
        const isApart = line.y - (under[under.length - 1] || heading).y > line.size * 2.5;
        if (isApart || line.spans.some(span => span.from < x0 - 1 || span.to > x1 + 1 || xs.slice(1, -1).some(x => span.from < x - 1 && span.to > x + 1))) break;
        under.push(line);
    }
    if (under.length === 0 || under[0].spans.length < 2) return null;
    const last = under[under.length - 1];
    const rows = [[heading], ...rowsByText(under, xs.slice(1, -1), 0.5, x1).rows];
    const drawn = joinRules(page.rules.filter(rule => rule.horizontal && rule.from >= x0 - RULE_JOIN && rule.to <= x1 + RULE_JOIN));
    const edge = (at, low, high) => {
        const near = drawn.filter(rule => isBetween(rule.at, low, high)).sort((a, b) => Math.abs(a.at - at) - Math.abs(b.at - at));
        // (One further off can underline a title over the table)
        const rules = near.filter(rule => Math.abs(rule.at - near[0].at) <= RULE_JOIN);
        return { at: rules.length > 0 ? rules[0].at : at, rules };
    };
    const top = page.fills.find(fill => isBetween(heading.y - heading.size / 3, fill.y0, fill.y1) && fill.x0 >= x0 - RULE_JOIN && fill.x1 <= x1 + RULE_JOIN && boxHeight(fill) < heading.size * 4);
    const across = [
        edge(top ? top.y0 : heading.y - heading.size * 1.1, heading.y - heading.size * 2, heading.y - heading.size * 0.5),
        ...rows.slice(1).map(([first], i) => {
            const own = edge(i === 0 && top ? top.y1 : rowLine(rows[i], first, table).at, rows[i][rows[i].length - 1].y, first.y - first.size * 0.5);
            return { at: own.at, rules: [...own.rules, virtualRule(true, own.at, x0, x1)] };
        }),
        edge(last.y + last.size * 0.4, last.y, last.y + last.size * 1.5)
    ];
    return makeTable(across, xs.map(at => ({ at, rules: [virtualRule(false, at, across[0].at, across[across.length - 1].at)] })));
}

/**
 * The line a page starts with again where a table broke, though nothing shows the table itself: as wide as the
 * last one of the page before, with text right under both. Under a blank to write on is none
 * @returns {?Object}
 */
function openTop(page, before) {
    const linesOf = ({ rules }) => joinRules(rules.filter(rule => rule.horizontal && !rule.isRunning)).sort((a, b) => a.at - b.at);
    const isOver = ({ at, from, to }, { lines }) => lines.some(line => line.y > at && line.y - at < line.size * 1.8 && line.x0 < to && line.x1 > from);
    const [top] = linesOf(page);
    const last = linesOf(before).pop();
    const isLevel = top && last && last.at > before.height * 0.6 && Math.abs(top.from - last.from) <= RULE_JOIN && Math.abs(top.to - last.to) <= RULE_JOIN;
    const isFirst = isLevel && !page.lines.some(line => line.y < top.at && line.y > page.height * 0.12);
    return isFirst && isOver(top, page) && isOver(last, before) ? top : null;
}

/**
 * The end of a table at the top of a page, too short to be told by itself: one row, or the rest of one, between
 * two lines as wide as the table that ends the page before, with its texts in that one's columns
 * @param {Object} page
 * @param {Object} before - The page before it, both with their lines
 * @returns {{table: ?Object, top: ?Object}} The table; or only the line over it, where there is more to it than that
 */
function tableEnd(page, before) {
    const none = { table: null, top: openTop(page, before) };
    const over = findPageTables(before).tables.pop();
    if (!over || over.xs.length < 3 || over.ys.length < 3 || over.y1 < before.height * 0.6) return none;
    const { x0, x1, xs } = over;
    const isBeside = ({ from, to }) => Math.abs(from - x0) <= RULE_JOIN && Math.abs(to - x1) <= RULE_JOIN;
    // (Only a footer can stand under it on that page, and only a header over it on this one)
    if (before.lines.some(line => line.y > over.y1 + line.size && line.y < before.height * 0.92)) return none;
    const drawn = joinRules(page.rules.filter(rule => rule.horizontal && !rule.isRunning)).filter(isBeside).sort((a, b) => a.at - b.at);
    const [top, next] = drawn;
    // (A line further down ends the rows of a whole table, not one)
    const bottom = next && next.at < page.height * 0.4 ? next : null;
    if (!top || page.lines.some(line => line.y < top.at && line.y > page.height * 0.12)) return none;
    const under = cutSpans(textSpans(page.lines, { x0: -Infinity, x1: Infinity, y0: top.at, y1: bottom ? bottom.at : Infinity }), xs.slice(1, -1));
    // Without a line under them, only the first ones, as close as in a cell, in a column further on: the rest of a row
    const isRest = (line, i) => line.spans.every(({ from }) => from >= xs[1] - 1) && line.y - (i > 0 ? under[i - 1].y : top.at) < line.size * 1.6;
    const after = under.findIndex((line, i) => !isRest(line, i));
    const lines = bottom || after < 0 ? under : under.slice(0, after);
    if (lines.length === 0) return { table: null, top };
    const spans = lines.flatMap(line => line.spans);
    const isInColumn = ({ from, to }) => xs.some((x, i) => i > 0 && from >= xs[i - 1] - 1 && to <= x + 1);
    // (One text all along the first column can be anything between two lines)
    const isRow = drawn.length <= 2 && spans.every(isInColumn) && lines.every(line => isSetAsIn(over, before, line)) && spans.some(({ from }) => from >= xs[1]);
    if (!isRow) return { table: null, top };
    const last = lines[lines.length - 1];
    const end = bottom || virtualRule(true, last.y + last.size * 0.4, x0, x1);
    const table = makeTable([top, end].map(rule => ({ at: rule.at, rules: [rule] })), xs.map(at => ({ at, rules: [virtualRule(false, at, top.at, end.at)] })));
    return { table, top };
}

/** Whether a text begins, ends or has its middle where one of some others does */
const isLevelWith = (span, others) => others.some(other => other !== span && (Math.abs(other.from - span.from) <= 1 || Math.abs(other.to - span.to) <= 1 ||
    Math.abs(other.from + other.to - span.from - span.to) <= 2));

/**
 * Part a row's cells at the columns of the other rows where nothing is drawn between them, as in
 * tables whose heading alone has cells of its own: its texts line up with those in the columns
 */
function partRows(table, page) {
    const { xs, ys, inner } = table;
    if (xs.length < 3 || ys.length < 3) return table;
    const rows = ys.slice(1).map((y, row) => textSpans(page.lines, { x0: table.x0, x1: table.x1, y0: ys[row], y1: y }).flatMap(line => line.spans));
    const added = [];
    rows.forEach((spans, row) => {
        const open = xs.slice(1, -1).filter((x, i) => !table.has(false, i + 1, ys[row], ys[row + 1]));
        // With a line down it anywhere, a row shows its merged cells itself
        if (open.length < xs.length - 2) return;
        const isParted = open.filter(x => spans.some(span => span.to < x) && spans.some(span => span.from > x)).length > 0;
        const others = rows.flatMap((own, i) => (i === row ? [] : own));
        if (!isParted || spans.some(span => open.some(x => span.from < x - 1 && span.to > x + 1)) || !spans.every(span => isLevelWith(span, others))) return;
        added.push(row);
    });
    if (added.length === 0) return table;
    const down = table.down.map(({ at, rules }, i) => (i === 0 || i === xs.length - 1 ? { at, rules }
        : { at, rules: [...rules, ...added.map(row => virtualRule(false, at, ys[row], ys[row + 1]))] }));
    return Object.assign(makeTable(table.across, down), { rules: table.rules, inner });
}

/** Whether a filled area only colors the words on it: it is as high as their line and ends with them */
function isHighlight(fill, letters) {
    const own = letters.inBox(fill);
    if (own.length === 0) return false;
    const [start, end] = [least(own.map(char => char.x0)), most(own.map(char => char.x1))];
    const size = most(own.map(char => char.size));
    return boxHeight(fill) <= size * 1.7 && start - fill.x0 <= 2.5 && fill.x1 - end <= size * 0.35 + 1;
}

/** The filled areas that can be the color of a table's cells */
function cellFills(page, letters) {
    if (page.fills.length > 5000) return [];
    const isKept = fill => page.pictures && page.pictures.some(picture => isWithin(fill, growBox(picture, 2)));
    return page.fills.filter(fill => boxWidth(fill) >= 8 && boxHeight(fill) >= MAX_THICK_RULE + 1 && !page.bars.has(fill.order) &&
        !isHighlight(fill, letters) && !isKept(fill));
}

/** The edges of cells' colors as lines nothing is drawn on */
function fillEdges(fills) {
    return fills.flatMap(({ x0, y0, x1, y1 }) => [virtualRule(true, y0, x0, x1), virtualRule(true, y1, x0, x1), virtualRule(false, x0, y0, y1), virtualRule(false, x1, y0, y1)]);
}

/** The grid of cells' colors, with the columns going on through the rows that have none */
function shadedGrid(parts, page, letters) {
    const table = gridOf(fillEdges(parts), page, letters);
    if (!table || table.xs.length < 3) return table;
    const { across, xs, ys } = table;
    const down = table.down.map(({ at, rules }, i) => ({
        at, rules: [...rules, ...ys.slice(1).filter((y, row) => i > 0 && i < xs.length - 1 && !table.has(false, i, ys[row], y) &&
            coveredLength(parts.map(({ y0, y1 }) => ({ from: y0, to: y1 })), ys[row], y) < (y - ys[row]) * 0.4 &&
            textSpans(page.lines, { x0: table.x0, x1: table.x1, y0: ys[row], y1: y }).every(({ spans }) => spans.every(span => span.from > at - 1 || span.to < at + 1)))
            .map(y => virtualRule(false, at, ys[ys.indexOf(y) - 1], y))]
    }));
    return makeTable(across, down);
}

/**
 * The rows without a color of their own under a heading whose cells have one, as in a table with
 * white lines: lines of text that keep to the heading's columns, at least two in most rows
 */
function withPlainRows(heading, page) {
    const { x0, x1, y1, xs } = heading;
    const under = [];
    let last = null;
    for (const line of textSpans(page.lines, { x0: 0, x1: page.width, y0: y1, y1: page.height })) {
        const isApart = line.y - (last ? last.y : y1) > line.size * 2.5;
        if (isApart || line.spans.some(({ from, to }) => from < x0 - 1 || to > x1 + 1 || xs.slice(1, -1).some(x => from < x - 1 && to > x + 1))) break;
        under.push(line);
        last = line;
    }
    if (under.filter(({ spans }) => spans.length > 1).length < Math.max(2, under.length * 0.6)) return heading;
    const begins = textRows(under, xs.slice(1, -1), true);
    const rows = begins.map((from, i) => under.slice(from, begins[i + 1]));
    if (rows.length < 2 || areProse(under, xs.slice(1, -1))) return heading;
    const added = [...rows.slice(1).map(([first], i) => rowLine(rows[i], first, heading)), { at: last.y + last.size * 0.4, rules: [] }];
    const ends = [y1, ...added.map(({ at }) => at)];
    return makeTable([...heading.across, ...added], heading.down.map(({ at, rules }) => ({ at, rules: [...rules, ...added.map((line, i) => virtualRule(false, at, ends[i], ends[i + 1]))] })));
}

/** A table with the lines drawn along its grid, as some shaded tables have over and under their heading */
function withDrawnRules(table, rules) {
    const own = rules.filter(rule => (rule.horizontal ? rule.from >= table.x0 - RULE_JOIN && rule.to <= table.x1 + RULE_JOIN
        : rule.from >= table.y0 - RULE_JOIN && rule.to <= table.y1 + RULE_JOIN));
    const add = (lines, horizontal) => lines.map(({ at, rules: known }) => ({
        at, rules: [...known, ...own.filter(rule => rule.horizontal === horizontal && Math.abs(rule.at - at) <= RULE_JOIN && !known.includes(rule))]
    }));
    return own.length > 0 ? makeTable(add(table.across, true), add(table.down, false)) : table;
}

/**
 * Tables that only the color of their cells or rows shows: areas side by side, or bands of one
 * width with the text of other rows between them, in columns
 * @param {Array<Object>} rules - The page's rules that make no table by themselves
 */
function shadedTables(fills, rules, page, letters) {
    const tables = [];
    const groups = mergeTouchingBoxes(fills, RULE_JOIN).sort((a, b) => a.y0 - b.y0);
    // Bands with a row between them
    const stacks = [];
    for (const group of groups) {
        const stack = stacks.findLast(own => {
            const last = own[own.length - 1];
            if (Math.abs(last.x0 - group.x0) > 2 || Math.abs(last.x1 - group.x1) > 2 || group.y0 < last.y1) return false;
            // A title between two tables is one text, and has space around it
            const lines = textSpans(page.lines, { x0: group.x0, x1: group.x1, y0: last.y1, y1: group.y0 });
            const isRow = lines.some(({ spans }) => spans.length > 1);
            // (The band of a heading over a table leaves a little room, too little for a row, or has the table's caption under it)
            const lowest = least([last, group].flatMap(({ parts }) => parts.map(boxHeight)));
            const isHeading = own.length === 1 && last.parts.length === 1 && group.parts.length > 1;
            if (isHeading && (lines.length > 0 ? !isRow : isBetween(group.y0 - last.y1, 2.5, lowest * 0.8))) return false;
            // A row of any height keeps to the columns and has no more space in it than text has
            const xs = last.parts.map(({ x1 }) => x1).filter(x => x < last.x1 - 2 && group.parts.some(part => Math.abs(part.x1 - x) <= 2));
            const isFull = isRow && xs.length > 0 && [...lines.map(({ y }) => y), group.y0].every((y, i) => y - (i > 0 ? lines[i - 1].y : last.y1) < lines[0].size * 2.2) &&
                !lines.some(({ spans }) => spans.some(({ from, to }) => xs.some(x => from < x - 1 && to > x + 1)));
            if (isFull) return true;
            // Bands in other columns, with text across the edges of both between them, are another table's
            const edgesOf = own => own.parts.map(({ x1 }) => x1).filter(x => x < own.x1 - 2);
            const isAcross = own => lines.some(({ spans }) => spans.some(({ from, to }) => edgesOf(own).some(x => from < x - 1 && to > x + 1)));
            if (xs.length === 0 && isAcross(last) && isAcross(group)) return false;
            return group.y0 - last.y1 <= Math.max(...[last, group].map(({ parts }) => least(parts.map(boxHeight)))) * (isRow ? 2.5 : 1.35);
        });
        if (stack) stack.push(group);
        else stacks.push([group]);
    }
    for (const stack of stacks) {
        const parts = stack.flatMap(group => group.parts);
        if (parts.length < 2) continue;
        const table = shadedGrid(parts, page, letters);
        if (!table) continue;
        // Up to one row over and under them has no color
        const isRowOf = columns => box => {
            const lines = textSpans(page.lines, box);
            const spans = lines.flatMap(line => line.spans);
            // (A heading at the left over a caption in the middle are two lines, not two cells)
            const isLevel = lines.some((line, i) => line.spans.length > 1 || (i > 0 && line.y - lines[i - 1].y < line.size));
            return isLevel && !columns.some(x => spans.some(span => span.from < x && span.to > x)) &&
                columns.filter(x => spans.some(span => span.to < x) && spans.some(span => span.from > x)).length > 0;
        };
        const split = table.xs.length > 2 ? table : splitByText(table, page, stack.length > 1);
        if (!split || split.xs.length < 3) continue;
        const height = median(split.ys.slice(1).map((y, i) => y - split.ys[i]));
        const isRow = isRowOf(split.xs.slice(1, -1));
        // Such a row ends at its line, if it has one
        const wide = rules.filter(rule => rule.horizontal && Math.abs(rule.from - split.x0) <= RULE_JOIN && Math.abs(rule.to - split.x1) <= RULE_JOIN).map(({ at }) => at);
        const edgeFrom = (at, step) => [...wide].sort((a, b) => (a - b) * step).find(y => (y - at) * step > height * 0.6 && (y - at) * step < height * 2) || at + step * height;
        const isLined = at => wide.some(y => Math.abs(y - at) <= RULE_JOIN);
        // Without one, it is as high as its text, however high the others are
        const rowEdge = (grid, step) => {
            const at = edgeFrom(step < 0 ? grid.y0 : grid.y1, step);
            const found = isLined(at) ? null : plainRow(grid, page, step < 0);
            if (!found) return at;
            const { last, next } = found;
            return step < 0 ? Math.max(Math.min(at, last.y - last.size), next ? Math.min(next.y + next.size * 0.3, last.y - last.size * 0.8) : -Infinity)
                : Math.min(Math.max(at, last.y + last.size * 0.4), next ? Math.max(next.y - next.size * 0.9, last.y + last.size * 0.3) : Infinity);
        };
        const edges = [rowEdge(split, -1), rowEdge(split, 1)];
        const bands = [{ y0: edges[0], y1: split.y0 }, { y0: split.y1, y1: edges[1] }];
        // Where it goes on from the page before, one band is enough, and a cell's rest can stand over it
        const isRest = goesOnFrom(split, page);
        const [over, under] = bands.map((band, i) => (isRow({ x0: split.x0, x1: split.x1, ...band }) && (isLined(edges[i]) || !standsApart(split, page, i === 0))) || (isRest && i === 0 && plainLines(split, page, true).some(line => !repeats(line, page) && isSetAsIn(split, page, line))));
        // Two over them, where the upper one is the heading
        const overs = [];
        if (over && stack.length > 1) {
            const [top, y0, y1] = [rowEdge({ ...split, y0: edges[0] }, -1), edges[0], split.y0];
            if (isHeadingOver({ x0: split.x0, x1: split.x1, y0: top, y1: y0 }, { x0: split.x0, x1: split.x1, y0, y1 }, page, wide) && isRow({ x0: split.x0, x1: split.x1, y0: top, y1: y0 })) {
                overs.push({ at: top, rules: [] });
            }
        }
        let result = split.ys.length === 2 && split.xs.length > 3 && parts.length === split.xs.length - 1 ? withPlainRows(split, page) : split;
        if ((stack.length > 1 || isRest) && (over || under)) {
            const isDrawn = isLined(edges[0]);
            if (over) overs.push({ at: edges[0], rules: overs.length > 0 && !isDrawn ? [virtualRule(true, edges[0], split.x0, split.x1)] : [] });
            const across = [...overs, ...split.across, ...(under ? [{ at: edges[1], rules: [] }] : [])];
            const down = split.down.map(({ at, rules }) => ({ at, rules: [...rules,
                ...(over ? [virtualRule(false, at, overs[0].at, split.y0)] : []), ...(under ? [virtualRule(false, at, split.y1, edges[1])] : [])] }));
            result = makeTable(across, down);
        }
        const cells = cellsOf(result).cells.filter(cell => letters.inBox(cell).length > 0);
        const isGrid = new Set(cells.map(cell => cell.row)).size > 1 && new Set(cells.map(cell => cell.column)).size > 1;
        if (isGrid) tables.push(withDrawnRules(result, rules));
    }
    return tables;
}

/**
 * Whether the text over or under a table's bands stands further from them than that in any of its rows
 * does from the row's edge there, as a page's header does: then it is no row of the table
 */
function standsApart({ x0, x1, y0, y1, ys }, page, isOver) {
    const linesIn = (from, to) => textSpans(page.lines, { x0, x1, y0: from, y1: to });
    const [near] = isOver ? linesIn(-Infinity, y0).slice(-1) : linesIn(y1, Infinity);
    const rests = ys.slice(1).flatMap((y, i) => {
        const own = linesIn(ys[i], y);
        return own.length === 0 ? [] : [isOver ? y - own[own.length - 1].y : own[0].y - ys[i]];
    });
    return !near || (isOver ? y0 - near.y : near.y - y1) > Math.max(near.size * 2.2, most(rests, 0) + near.size * 0.5);
}

/** Whether a line of text stands at the same place on the page before, as a header does */
const repeats = ({ y, spans }, { before = [] }) => {
    const words = spans.flatMap(span => span.words);
    return before.some(line => Math.abs(line.y - y) <= 0.5 && words.every(({ text, x0 }) => line.words.some(word => word.text === text && Math.abs(word.x0 - x0) <= 0.5)));
};

/**
 * The frame that a table of the page before goes on in, under its heading written again: a row or a rest of
 * one shows too little of the columns, which are that table's
 * @returns {?Object}
 */
function splitAsBefore(table, page) {
    const { over, before = [] } = page;
    const { x0, x1, y0, y1, across, down } = table;
    if (!over || over.xs.length < 3 || down.length !== 2 || Math.abs(over.xs[0] - x0) > RULE_JOIN || Math.abs(over.xs[over.xs.length - 1] - x1) > RULE_JOIN) return null;
    const xs = over.xs.slice(1, -1);
    const lines = cutSpans(textSpans(page.lines, { x0, x1, y0, y1 }), xs);
    const textOf = ({ spans }) => spans.flatMap(({ words }) => words.map(({ text }) => text)).join(' ');
    const isHeading = lines.length > 1 && lines[0].spans.length > 1 && before.some(line => line.text === textOf(lines[0]) && line.y > over.y0 - line.size * 1.5);
    if (!isHeading || lines.some(({ spans }) => spans.some(({ from, to }) => xs.some(x => from < x - 1 && to > x + 1)))) return null;
    const added = xs.map(at => ({ at, rules: [virtualRule(false, at, y0, y1)] }));
    const under = across.length === 2 ? [rowLine([lines[0]], lines[1], table)] : [];
    return Object.assign(makeTable([across[0], ...under, ...across.slice(1)], [down[0], ...added, down[1]]), { rules: table.rules });
}

/** The edge, not drawn, over the heading written again of a table that goes on from the page before: see headingLine */
function headingBefore({ at, from, to }, { over, before = [], lines }) {
    if (!over || Math.abs(over.x0 - from) > RULE_JOIN || Math.abs(over.x1 - to) > RULE_JOIN) return null;
    const line = lines.find(own => isBetween(at - own.y, 0, own.size * 0.8) && own.x0 < to && own.x1 > from);
    return line && line.words.length > 1 && before.some(other => other.text === line.text && Math.abs(other.x0 - line.x0) <= 1.5 && other.y > over.y0 - other.size * 1.5) ? virtualRule(true, line.y - line.size * 1.1, from, to) : null;
}

/** Whether a page's first table can go on from the last one of the page before: it has the same columns */
const goesOnFrom = ({ xs, y0 }, { over, lines }) => Boolean(over) && over.xs.length === xs.length && over.xs.every((x, i) => Math.abs(x - xs[i]) <= RULE_JOIN) &&
    !lines.some(line => line.y < y0 && (line.x0 < xs[0] - 1 || line.x1 > xs[xs.length - 1] + 1));

/** Whether a line's texts start, end or center where texts in the columns of a table do */
function isSetAsIn({ x0, x1, xs, y0, y1 }, page, { spans }) {
    const inside = cutSpans(textSpans(page.lines, { x0, x1, y0, y1 }), xs.slice(1, -1)).flatMap(line => line.spans);
    const places = ({ from, to }) => [from, to, (from + to) / 2];
    return spans.every(span => inside.some(other => places(other).some((at, i) => Math.abs(at - places(span)[i]) <= 1.5)));
}

/**
 * The row without a color over or under a table's bands, up to the last line of its text (see plainLines):
 * around the one that has the row's texts in the first column and others, more lines belong to it where
 * their texts broke because the next word had no room in the column, or stand around that one's middle
 * @returns {?{last: Object, next: ?Object}} Its line furthest from the bands, and the one beyond it
 */
function plainRow(table, page, isOver) {
    const { xs, y0, y1 } = table;
    const own = plainLines(table, page, isOver);
    const main = own.findIndex(({ spans }) => spans.length > 1 && spans[0].from < xs[1]);
    if (own.length === 0) return null;
    const columnOf = ({ from }) => xs.findLastIndex(x => from >= x - 1);
    const isWrapped = (above, below) => (isOver ? above : below).spans.every(span => {
        const [upper, lower] = [above, below].map(({ spans }) => spans.find(other => columnOf(other) === columnOf(span)));
        if (!upper || !lower) return false;
        const [word] = lower.words;
        const margin = Math.max(0, upper.from - xs[columnOf(upper)]);
        return /^(?:\(|\p{Ll})/u.test(word.text) || upper.to + word.x1 - word.x0 + above.size * 0.2 > xs[columnOf(upper) + 1] - Math.min(margin, above.size);
    });
    let count = main < 0 ? own.length : main + 1;
    while (main >= 0 && count < own.length) {
        const [near, line] = [own[count - 1], own[count]];
        const isAround = line.spans.every(span => columnOf(span) > 0) && count - main <= main;
        if (!isAround && !(isOver ? isWrapped(line, near) : isWrapped(near, line))) break;
        count++;
    }
    const last = own[count - 1];
    const beyond = textSpans(page.lines, { x0: -Infinity, x1: Infinity, ...(isOver ? { y0: -Infinity, y1: y0 } : { y0: y1, y1: Infinity }) });
    const next = isOver ? beyond.findLast(({ y }) => y < last.y - 1) : beyond.find(({ y }) => y > last.y + 1);
    return { last, next: next || null };
}

/**
 * The lines right over or under a table that keep to its columns and stand no further apart than those
 * in it: a row without a color of its own
 * @returns {Array<Object>} From the table outwards, see textSpans
 */
function plainLines({ x0, x1, xs, y0, y1, ys }, page, isOver) {
    const all = { x0: -Infinity, x1: Infinity };
    const inside = textSpans(page.lines, { ...all, y0, y1 });
    const lines = textSpans(page.lines, { ...all, ...(isOver ? { y0: -Infinity, y1: y0 } : { y0: y1, y1: Infinity }) }, page.lines);
    if (isOver) lines.reverse();
    const steps = inside.slice(1).map((line, i) => line.y - inside[i].y).filter((step, i) => step > inside[i].size * 0.9);
    // Lines as far apart as the lowest row is high are rows themselves, unless they carry on the one above
    const lowest = least(ys.slice(1).map((y, i) => y - ys[i]));
    const own = [];
    for (const line of cutSpans(lines, xs.slice(1, -1))) {
        const pitch = Math.min(line.size * 1.8, Math.max(line.size * 1.2, least([...steps, Infinity])));
        const last = own[own.length - 1];
        const isCarried = last && (isOver ? carriesOn(last, line, xs[1]) : carriesOn(line, last, xs[1]));
        if (last ? Math.abs(line.y - last.y) > (isCarried ? pitch * 1.15 : Math.min(pitch * 1.15, lowest * 0.95)) : (isOver ? y0 - line.y : line.y - y1) > line.size * 2.2) break;
        if (line.spans.some(({ from, to }) => from < x0 - 1 || to > x1 + 1 || xs.slice(1, -1).some(x => from < x - 1 && to > x + 1))) break;
        own.push(line);
    }
    return own;
}

/**
 * Whether the text over a table's first row is its heading: without numbers or the colon of a label,
 * and bold where the row isn't, or with lines over and under it
 * @param {Array<number>} wide - Where lines as wide as the table are
 */
function isHeadingOver(box, row, page, wide) {
    const [heading, below] = [box, row].map(own => textSpans(page.lines, own).flatMap(line => line.spans));
    if (heading.some(({ words }) => words.some(({ text }) => /\d{2}|^:|:$/.test(text)))) return false;
    const isBold = spans => spans.length > 0 && spans.every(({ words }) => words.every(({ chars }) => chars.every(char => char.bold)));
    return (isBold(heading) && !isBold(below)) || [box.y0, box.y1].every(at => wide.some(y => Math.abs(y - at) <= RULE_JOIN));
}

/** Where two areas of color as high as each other meet side by side */
function meetingFills(fills) {
    return fills.filter(b => fills.some(a => Math.abs(a.x1 - b.x0) <= RULE_JOIN && Math.abs(a.y0 - b.y0) <= 2 && Math.abs(a.y1 - b.y1) <= 2)).map(({ x0 }) => x0);
}

/**
 * Part a ruled table's cells where the colors in them change: rows shaded in turn, or cells of
 * their own color, with no line between them
 */
function splitByFills(table, fills) {
    const own = fills.filter(fill => isWithin(fill, growBox(table, RULE_JOIN)));
    if (own.length < 1) return table;
    const isNew = (lines, at) => lines.every(line => Math.abs(line.at - at) > RULE_JOIN);
    const add = (lines, horizontal) => {
        const edges = gridLines(fillEdges(own).filter(rule => rule.horizontal === horizontal));
        const width = horizontal ? boxWidth(table) : 0;
        const added = edges.filter(({ at, rules }) => {
            if (!isNew(lines, at)) return false;
            // A row's color goes all across. Down, two colors have to meet (one cell can be as high as two beside it).
            if (horizontal) return coveredLength(rules, table.x0, table.x1) > width * 0.8;
            return meetingFills(own).some(x => Math.abs(x - at) <= RULE_JOIN);
        });
        return added.length === 0 ? lines : [...lines, ...added].sort((a, b) => a.at - b.at);
    };
    const [across, down] = [add(table.across, true), add(table.down, false)];
    if (across === table.across && down === table.down) return table;
    return makeTable(across, down);
}

/**
 * A table without lines of its own from rows of prose (see levelRows), with the lines across that are
 * drawn between and around them
 * @param {Array<Array<Object>>} rows
 * @param {number} x - Where a strip between two of its columns is
 * @param {Array<Object>} rules - Those that may be its own
 */
function proseTable(rows, x, rules, like = null) {
    const lines = rows.flat();
    const [first, last] = [lines[0], lines[lines.length - 1]];
    const spans = lines.flatMap(line => line.spans);
    const isAt = rule => rule.at > first.y - first.size * 2 && rule.at < last.y + last.size * 1.5;
    const own = rules.filter(isAt);
    const box = { x0: least([...spans.map(({ from }) => from - 5.4), ...own.map(({ from }) => from)]), x1: most([...spans.map(({ to }) => to + 5.4), ...own.map(({ to }) => to)]) };
    // A line drawn between two rows is where they part
    const between = (from, to) => own.filter(({ at }) => at > from && at < to);
    const edge = (at, found) => ({ at: found.length > 0 ? found[0].at : at, rules: found });
    const across = [
        edge(first.y - first.size, between(-Infinity, first.y - first.size * 0.5).slice(-1)),
        ...rows.slice(1).map(([line], i) => {
            const drawn = between(rows[i][rows[i].length - 1].y, line.y - line.size * 0.5);
            if (drawn.length > 0) return edge(0, drawn);
            // Right over the row, whose texts start level at its top
            const at = Math.max(line.y - line.size, rowLine(rows[i], line, box).at);
            return { at, rules: [virtualRule(true, at, box.x0, box.x1)] };
        }),
        edge(last.y + last.size * 0.4, between(last.y, Infinity).slice(0, 1))
    ];
    // In the middle between the columns' texts, which shows centered ones
    const xs = (textColumns(rows) || { xs: [x] }).xs.map(at => (most(spans.filter(({ to }) => to <= at + 1).map(({ to }) => to)) + least(spans.filter(({ from }) => from >= at - 1).map(({ from }) => from))) / 2);
    const down = (like ? like.xs : [box.x0, ...xs, box.x1]).map(at => ({ at, rules: [virtualRule(false, at, across[0].at, across[across.length - 1].at)] }));
    return makeTable(across, down);
}

// ---- Cells -----------------------------------------------------------------------------------

/**
 * A table's cells: squares of its grid with no line between them are one
 * @returns {{cells: Array<Object>, owner: Array<Array<Object>>}} cells: { row, column, right,
 *   bottom, x0, x1, y0, y1 }, right and bottom being the lines they end at; owner: by row and column
 */
function cellsOf(table) {
    if (table.cells) return table.cells;
    const { xs, ys } = table;
    const [columns, rowCount] = [xs.length - 1, ys.length - 1];
    const owner = Array.from({ length: rowCount }, () => Array(columns).fill(null));
    const cells = [];
    for (let row = 0; row < rowCount; row++) {
        for (let column = 0; column < columns; column++) {
            if (owner[row][column]) continue;
            // Grow right, then down, while no line is in the way
            let right = column + 1;
            while (right < columns && !owner[row][right] && !table.has(false, right, ys[row], ys[row + 1])) right++;
            let bottom = row + 1;
            // (Where the space below goes on to the side, past a line that ends here, it is a cell of its own,
            // with the text that runs across it)
            const isClosed = (at, line) => line === 0 || line === columns || table.has(false, line, ys[at], ys[at + 1]);
            const isOpen = at => {
                if (!isClosed(at, column) || !isClosed(at, right)) return false;
                for (let k = column; k < right; k++) {
                    if (owner[at][k] || table.has(true, at, xs[k], xs[k + 1])) return false;
                    if (k > column && table.has(false, k, ys[at], ys[at + 1])) return false;
                }
                return true;
            };
            while (bottom < rowCount && isOpen(bottom)) bottom++;
            const cell = { row, column, right, bottom, x0: xs[column], x1: xs[right], y0: ys[row], y1: ys[bottom] };
            for (let r = row; r < bottom; r++) for (let c = column; c < right; c++) owner[r][c] = cell;
            cells.push(cell);
        }
    }
    table.cells = { cells, owner };
    return table.cells;
}

/** The cell of a table a point is in, or the nearest one */
function cellAt(table, x, y) {
    const indexOf = (positions, value) => {
        let i = 0;
        while (i < positions.length - 2 && value >= positions[i + 1]) i++;
        return i;
    };
    return cellsOf(table).owner[indexOf(table.ys, y)][indexOf(table.xs, x)];
}

/** Whether a table has no line at its top, or at its foot: at a page's end, it may go on there */
const isOpenAt = (table, isTop) => table.across[isTop ? 0 : table.across.length - 1].rules.every(rule => rule.virtual);

/** Whether a table is one cell */
const isBox = table => table.xs.length === 2 && table.ys.length === 2;

/**
 * Put cells drawn as boxes of their own, with an even gap between them, into one table, less the
 * gap. A frame as far around them is the table's own border.
 * @param {Array<{table: Object, rules: Array<Object>}>} found
 */
function joinSpacedCells(found, page, letters) {
    const boxes = found.filter(({ table }) => isBox(table));
    if (boxes.length < 4) return found;
    // The boxes by where they start, to look only at the next ones
    const next = (box, isRight) => {
        const [start, end, side, far] = isRight ? ['x1', 'x0', 'y0', 'y1'] : ['y1', 'y0', 'x0', 'x1'];
        let best = null;
        for (const other of boxes) {
            const gap = other.table[end] - box.table[start];
            if (gap <= 0 || gap > CELL_SPACING || (best && gap >= best.gap)) continue;
            if (Math.min(other.table[far], box.table[far]) - Math.max(other.table[side], box.table[side]) < Math.min(other.table[far] - other.table[side], box.table[far] - box.table[side]) * 0.9) continue;
            best = { other, gap };
        }
        return best;
    };
    if (boxes.length > 600) return found;
    const links = boxes.flatMap(box => [true, false].map(isRight => ({ box, isRight, link: next(box, isRight) }))).filter(({ link }) => link);
    if (links.length === 0) return found;
    const root = new Map(boxes.map(box => [box, box]));
    const find = box => (root.get(box) === box ? box : find(root.get(box)));
    for (const { box, link } of links) root.set(find(box), find(link.other));
    const joined = new Map();
    for (const box of boxes) {
        const key = find(box);
        if (!joined.has(key)) joined.set(key, []);
        joined.get(key).push(box);
    }
    const gone = new Set();
    const made = [];
    for (const [key, group] of joined) {
        const own = links.filter(({ box }) => find(box) === key);
        const gaps = own.map(({ link }) => link.gap);
        // Rows of more than one box, one under the other
        if (group.length < 4 || !own.some(({ isRight }) => isRight) || !own.some(({ isRight }) => !isRight) || most(gaps) - least(gaps) > 1.5) continue;
        const reach = most(gaps) + 1;
        const around = group.map(({ table }) => table).reduce(unionBoxes);
        const frame = found.find(({ table }) => isBox(table) && !group.some(box => box.table === table) && isWithin(around, table) && isWithin(table, growBox(around, reach + 1)));
        const table = gridOf([...group, ...(frame ? [frame] : [])].flatMap(({ rules }) => rules), page, letters, reach);
        if (!table || cellsOf(table).cells.length < group.length * 0.8) continue;
        made.push({ table, rules: group.flatMap(({ rules }) => rules) });
        for (const box of [...group, ...(frame ? [frame] : [])]) gone.add(box);
    }
    return made.length === 0 ? found : [...found.filter(entry => !gone.has(entry)), ...made];
}

/**
 * Take a frame drawn close around a table, the outer line of a double border, for its own border
 * @param {Array<{table: Object, rules: Array<Object>}>} found
 */
function joinFrames(found, page, letters) {
    const frames = found.filter(({ table }) => isBox(table));
    const gone = new Set();
    const joined = found.map(entry => {
        if (isBox(entry.table)) return entry;
        const frame = frames.find(({ table }) => !gone.has(table) && isWithin(entry.table, growBox(table, 1)) && isWithin(table, growBox(entry.table, DOUBLE_LINE + 1)));
        const table = frame && gridOf([...entry.rules, ...frame.rules], page, letters);
        if (!table) return entry;
        gone.add(frame.table);
        return { table, rules: [...entry.rules, ...frame.rules] };
    });
    return joined.filter(({ table }) => !gone.has(table));
}

/**
 * Join the parts of a table without lines at its sides that a row of one cell over all of its columns
 * lies between: the lines down the table stop over it and go on under it at the same places
 * @param {Array<{table: Object, rules: Array<Object>}>} found
 */
function joinOverRows(found, page, letters) {
    const isOpen = ({ down }) => [down[0], down[down.length - 1]].every(({ rules }) => rules.length === 0);
    const result = found.filter(({ table }) => !isOpen(table) || table.xs.length < 3);
    for (const entry of found.filter(own => !result.includes(own)).sort((a, b) => a.table.y0 - b.table.y0)) {
        const i = result.findIndex(({ table: above }) => {
            const { table } = entry;
            const isAlike = isOpen(above) && above.xs.length === table.xs.length && above.xs.every((x, k) => Math.abs(x - table.xs[k]) <= 1.5);
            if (!isAlike || !isBetween(table.y0 - above.y1, 6, 60)) return false;
            const own = letters.between(above.y1, table.y0);
            // As close to both lines as in a row
            return own.length > 0 && own.every(char => char.x0 > table.x0 && char.x1 < table.x1) &&
                least(own.map(char => char.y - char.size * 0.8)) - above.y1 <= 14 && table.y0 - most(own.map(char => char.y)) <= 14;
        });
        const rules = i < 0 ? [] : [...result[i].rules, ...entry.rules];
        const table = i < 0 ? null : gridOf(rules, page, letters);
        if (table) result[i] = { table, rules };
        else result.push(entry);
    }
    return result;
}

/**
 * Put each table that lies in a cell of another into that table (inner). One that lies across
 * another's lines, or too deep, is left out; its lines are then the outer one's.
 * @returns {{tables: Array<Object>, left: number}} left: how many were left out for their depth
 */
function nestTables(tables) {
    const sorted = [...tables].sort((a, b) => boxArea(b) - boxArea(a));
    const top = [];
    const level = new Map();
    let left = 0;
    sorted.forEach((table, i) => {
        const outer = sorted.slice(0, i).filter(other => level.has(other) && isWithin(table, growBox(other, 1))).pop();
        if (!outer) {
            level.set(table, 1);
            top.push(table);
            return;
        }
        const cell = cellAt(outer, ...boxCenter(table));
        const isWhole = isWithin(table, growBox(cell, 1));
        // A small empty square is a box to fill in, or a mark
        const isSmall = isBox(table) && (boxWidth(table) < 30 || boxHeight(table) < 14);
        if (isWhole && !isSmall && level.get(outer) < MAX_NESTED_LEVELS) {
            level.set(table, level.get(outer) + 1);
            outer.inner.push(table);
            return;
        }
        if (isWhole && !isSmall) left++;
        for (const rule of table.rules) outer.rules.add(rule);
    });
    return { tables: top, left };
}

/**
 * The box from the page before where it goes on over a whole page: only its two sides are drawn there
 * @param {Object} box - A table of one cell with no line at its foot
 * @param {Array<Object>} tables - The page's tables; those in the box are put into it
 * @returns {?Array<Object>} The page's tables with it, or null where it doesn't go on
 */
function withOpenBox(page, box, tables) {
    const sides = [box.x0, box.x1].map(x => page.rules.filter(rule => !rule.horizontal && Math.abs(rule.at - x) <= RULE_JOIN));
    if (sides.some(own => own.length === 0)) return null;
    const table = gridOf(sides.flat(), page, new LetterRows(page.chars));
    if (!table || !isBox(table) || boxHeight(table) < page.height * 0.5) return null;
    // The end of the box has a line of its own, and is found by that
    const isOwn = other => sides.flat().some(rule => other.rules.has(rule)) || (Math.abs(other.x0 - table.x0) <= RULE_JOIN && Math.abs(other.x1 - table.x1) <= RULE_JOIN);
    if (tables.some(other => isOwn(other) || (!isWithin(other, growBox(table, 1)) && boxesTouch(other, table)))) return null;
    return nestTables([...tables, table]).tables.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
}

/**
 * Put tables standing side by side into one row, with an empty column between them: one table
 * where their rows are level, else a table in each cell. Tables in columns of text aren't.
 */
function joinSideBySide(tables, page) {
    const result = [];
    const isLevel = (a, b) => Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0) > Math.min(boxHeight(a), boxHeight(b)) * 0.7 && Math.abs(a.y0 - b.y0) <= Math.min(boxHeight(a), boxHeight(b)) * 0.5;
    for (const table of [...tables].sort((a, b) => a.x0 - b.x0)) {
        const row = result.find(own => own.every(other => other.x1 < table.x0 + 1) && isLevel(own[own.length - 1], table) && !hasTextBeside([...own, table], page));
        if (row) row.push(table);
        else result.push([table]);
    }
    return result.map(row => {
        if (row.length === 1) return row[0];
        const [first] = row;
        const isAlike = row.every(({ ys }) => ys.length === first.ys.length && ys.every((y, i) => Math.abs(y - first.ys[i]) <= RULE_JOIN));
        const inner = isAlike ? row.flatMap(table => table.inner) : row;
        const box = row.reduce(unionBoxes);
        const across = isAlike ? first.across.map(({ at }, i) => ({ at, rules: row.flatMap(table => table.across[i].rules) }))
            : [{ at: box.y0, rules: [] }, { at: box.y1, rules: [] }];
        const down = (isAlike ? row.flatMap(table => table.down) : row.flatMap(({ x0, x1 }) => [x0, x1].map(at => ({ at, rules: [virtualRule(false, at, box.y0, box.y1)] }))))
            .filter(({ at }, i, all) => i === 0 || at - all[i - 1].at > 1);
        if (down.length > MAX_TABLE_COLUMNS + 1) return row;
        // Rows of one table that have no line between them in the other's stay rows
        const joined = makeTable(across, down);
        joined.inner = inner;
        for (const table of row) for (const rule of table.rules) joined.rules.add(rule);
        return joined;
    }).flat();
}

/** Whether lines of text run beside some tables, level with them: a page set in columns */
function hasTextBeside(tables, page) {
    const box = tables.reduce(unionBoxes);
    const isIn = (x, y) => tables.some(table => isInBox(growBox(table, 1), x, y));
    let count = 0;
    for (const line of page.lines) {
        const y = line.y - line.size / 3;
        if (y > box.y0 && y < box.y1 && line.words.filter(word => !isIn((word.x0 + word.x1) / 2, y)).length > 2) count++;
    }
    return count > 1;
}

/**
 * The labels on one side of a table, a line for each of its rows or at least every other, or null
 * @param {number} reach - How far from the table's edge they can end
 */
function labelsBeside(table, page, isLeft, reach) {
    const { x0, x1, y0, y1, ys } = table;
    const labels = [];
    for (const line of page.lines) {
        const y = line.y - line.size / 3;
        if (y <= y0 || y >= y1) continue;
        const words = line.words.filter(word => (isLeft ? (word.x0 + word.x1) / 2 < x0 : (word.x0 + word.x1) / 2 > x1));
        if (words.length === 0) continue;
        labels.push({ row: ys.findIndex((at, i) => y >= at && y < ys[i + 1]), x0: words[0].x0, x1: words[words.length - 1].x1, size: line.size, words });
    }
    const isNear = label => (isLeft ? x0 - label.x1 : label.x0 - x1) <= reach && label.x1 - label.x0 < page.width * 0.4 &&
        // Prose that runs beside the table goes on from line to line
        !(labels.length > 1 && /^\p{Ll}/u.test(label.words[0].text)) &&
        label.words.slice(1).every((word, i) => word.x0 - label.words[i].x1 < label.size * 2);
    // (as it does under the table)
    const end = labels[labels.length - 1];
    const isProse = end && page.lines.some(line => isBetween(line.y - y1, 0, line.size * 2) && line.words.some((word, i) => Math.abs(word.x0 - end.x0) <= 1.5 &&
        /^\p{Ll}/u.test(word.text) && (i === 0 || word.x0 - line.words[i - 1].x1 > line.size)));
    const isEach = !isProse && new Set(labels.map(({ row }) => row)).size === labels.length && labels.length >= (ys.length - 1) * 0.5;
    return labels.length > 0 && labels.every(isNear) && isEach ? labels : null;
}

/**
 * Give a table a column without borders for the labels beside its rows ("TC Kimlik No:" before
 * eleven boxes), one a row at most. Longer text beside a table runs past it.
 */
function addLabels(table, page, tables) {
    let result = table;
    for (const isLeft of [true, false]) {
        const { x0, x1, y0, y1 } = table;
        let labels = labelsBeside(table, page, isLeft, 60);
        if (!labels) {
            // Short labels stand further off: they are read as those of the fields under and over them
            labels = labelsBeside(table, page, isLeft, page.width * 0.4);
            const isAlike = other => other !== table && Math.abs(other.x0 - x0) <= 2 && Math.abs(other.x1 - x1) <= 2;
            const isLevel = others => others && Math.abs(others[0].x0 - labels[0].x0) <= 2;
            if (!labels) continue;
            const alike = tables.filter(isAlike);
            // (or as those of a form with several more fields, all of them as far off)
            if (!alike.some(other => isLevel(labelsBeside(other, page, isLeft, 60))) &&
                alike.filter(other => isLevel(labelsBeside(other, page, isLeft, page.width * 0.25))).length < 3) continue;
        }
        const from = isLeft ? least(labels.map(label => label.x0)) - 2 : x1;
        const to = isLeft ? x0 : most(labels.map(label => label.x1)) + 2;
        if (tables.some(other => other !== table && boxesTouch(other, { x0: from, x1: to, y0, y1 }, -1))) continue;
        const edge = { at: isLeft ? from : to, rules: [] };
        const { rules, inner } = result;
        result = makeTable(result.across.map(({ at, rules: own }) => ({ at, rules: [...own, virtualRule(true, at, from, to)] })),
            isLeft ? [edge, ...result.down] : [...result.down, edge]);
        // Its side may have no line, and the label still isn't in the first cell
        result.down[isLeft ? 1 : result.down.length - 2].rules.push(virtualRule(false, isLeft ? x0 : x1, y0, y1));
        Object.assign(result, { rules, inner });
    }
    return result;
}

/**
 * Quotations with a line down their left side alone, as one cell each with that border: whole lines set
 * further in than the page's text, right beside the line. One in the margin marks a change instead, and
 * one with text on both sides parts columns.
 */
function barredTexts(rules, page) {
    const left = least(page.lines.map(line => line.x0));
    return rules.filter(rule => !rule.horizontal && rule.at > left + 4 && rule.to - rule.from < page.height * 0.6).flatMap(rule => {
        const own = page.lines.filter(line => line.y > rule.from && line.y - line.size * 0.7 < rule.to);
        const [start, right] = [least(own.map(line => line.x0)), most(page.lines.map(line => line.x1))];
        const isWhole = own.length > 0 && own.every(line => line.x0 > rule.at && line.y - line.size * 0.7 >= rule.from - 1 && line.y <= rule.to + 1);
        if (!isWhole || start - rule.at > own[0].size * 1.5 || own.some(line => line.x0 > start + line.size * 4) || rule.to - rule.from > own.length * own[0].size * 3) return [];
        const table = makeTable([rule.from, rule.to].map(at => ({ at, rules: [] })), [{ at: rule.at, rules: [rule] }, { at: right + 5.4, rules: [] }]);
        return [table];
    });
}

/**
 * Take out the rows only the text shows, with no line between them, where the order it is drawn in tells
 * that they are the lines of one row's cells: all of the first cell, then all of the next, whose
 * texts run on or stand at heights of their own
 */
function withoutFalseRows(table, chars) {
    const isVirtual = i => i > 0 && i < table.ys.length - 1 && table.across[i].rules.length > 0 && table.across[i].rules.every(rule => rule.virtual);
    const wrong = new Set();
    for (let from = 0, to; from < table.ys.length - 1; from = to) {
        to = from + 1;
        while (isVirtual(to)) to++;
        if (to === from + 1) continue;
        const letters = chars.filter(char => char.text !== ' ' && !char.isMark && isInBox({ x0: table.x0, x1: table.x1, y0: table.ys[from], y1: table.ys[to] }, (char.x0 + char.x1) / 2, char.y - char.size / 3))
            .sort((a, b) => a.order - b.order);
        const stretches = drawnStretches(letters, []);
        // (A heading over several columns is a row of its own)
        if (stretches.some(own => table.xs.some(x => own.x0 < x - 3 && own.x1 > x + 3))) continue;
        const sides = [];
        for (const own of stretches) {
            const k = table.xs.findLastIndex(x => x <= own.x0 + 1);
            (sides[k] ||= []).push(own);
        }
        const cells = sides.filter(Boolean);
        const isAfter = cells.every((own, k) => k === 0 || own[0].chars[0].order > cells[k - 1][cells[k - 1].length - 1].chars[0].order);
        if (cells.length < 2 || !isAfter) continue;
        const [first, ...rest] = [...cells].sort((a, b) => rowsOfStretches(b).length - rowsOfStretches(a).length);
        if (areReadApart(first, rest.flat(), rest[0])) for (let i = from + 1; i < to; i++) wrong.add(i);
    }
    if (wrong.size === 0) return table;
    return Object.assign(makeTable(table.across.filter((_, i) => !wrong.has(i)), table.down), { rules: table.rules, inner: table.inner });
}

/**
 * Find the tables of a page
 * @param {Object} page - See readPdfPage. Before its letters are put into lines, only the tables
 *   that lines close are found.
 * @returns {{tables: Array<Object>, frames: Array<Object>, left: number}} tables: from the top down;
 *   frames: those around the page, which were left out; left: see nestTables
 */
function findPageTables(page) {
    const letters = new LetterRows(page.chars);
    const rules = joinRules([...page.rules.filter(rule => !rule.isRunning), ...thickRules(page, letters)]);
    const [across, down] = [true, false].map(horizontal => new RuleRows(rules.filter(rule => rule.horizontal === horizontal)));
    const ruling = rules.filter(rule => !isTextRule(rule, letters, across, down));
    let found = [];
    const alone = [];
    for (const group of meetingRules(ruling)) {
        const isCrossed = group.some(rule => rule.horizontal) && group.some(rule => !rule.horizontal);
        const table = isCrossed ? gridOf(group, page, letters) : null;
        if (table) found.push({ table, rules: group });
        else if (!isCrossed) alone.push(...group);
    }
    found = joinOverRows(joinFrames(joinSpacedCells(found, page, letters), page, letters), page, letters);
    // A frame around the page is decoration, also when a line under a heading meets it
    const isPageFrame = table => table.xs.length === 2 && table.ys.length <= 4 && boxWidth(table) > page.width * 0.8 && boxHeight(table) > page.height * 0.75;
    let tables = found.map(({ table }) => table);
    const frames = tables.filter(isPageFrame);
    tables = tables.filter(table => !isPageFrame(table));

    if (page.lines) {
        const holdsTable = table => tables.some(other => other !== table && isWithin(other, table));
        const fills = cellFills(page, letters);
        tables = tables.map(table => {
            const shaded = splitByFills(table, fills);
            if (holdsTable(table)) return partRows(shaded, page);
            return splitByText(shaded, page, shaded.ys.length > table.ys.length + 1) || (shaded.xs.length === 2 && splitAsBefore(shaded, page)) || partRows(addTextRows(shaded, page), page);
        });
        const isFree = box => !tables.some(table => boxesTouch(table, box, -1));
        tables.push(...openTables(alone, fills, page, letters).filter(isFree));
        tables.push(...shadedTables(fills.filter(isFree), alone, page, letters).filter(isFree));
        tables.push(...barredTexts(alone, page).filter(isFree));
        tables.push(...namedGrids(page, tables).filter(isFree));
    }
    if (page.start && !tables.some(table => boxesTouch(table, page.start, -1))) tables.push(page.start);
    if (page.end && !tables.some(table => boxesTouch(table, page.end, -1))) tables.push(page.end);
    const nested = nestTables(tables);
    tables = nested.tables;
    if (page.lines) {
        tables = joinSideBySide(tables, page);
        tables = tables.map(table => addOpenRows(table, page, tables));
        tables = tables.map(table => addLabels(table, page, tables));
        tables = tables.map(table => withoutFalseRows(table, page.chars));
    }
    return { tables: tables.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0), frames, left: nested.left };
}

// ---- What is in the cells --------------------------------------------------------------------

/**
 * A page's letters in the pieces they were written in. A text too wide for its cell goes on over
 * the next one, so its letters' places don't say which cell they are in, but where it starts does.
 * @param {Array<Object>} chars - The letters of the page's lines
 * @returns {Array<{chars: Array<Object>, follows: boolean}>} Letters written on without a gap;
 *   follows: whether they start a space after the ones before
 */
function writtenPieces(chars) {
    const pieces = [];
    for (const char of [...chars].sort((a, b) => a.order - b.order)) {
        const piece = pieces[pieces.length - 1];
        const last = piece && piece.chars[piece.chars.length - 1];
        const gap = last ? char.x0 - last.x1 - last.spaced : Infinity;
        const isLevel = last && Math.abs(char.y - last.y) <= last.size * 0.4 && char.x0 >= last.x0 && gap < char.size * 2;
        const isSame = last && char.show === last.show;
        // One operation can write a whole row, with a jump from cell to cell wider than its spaces
        const isWritten = isSame ? gap <= Math.max(char.size * 0.3, (char.spacesWidth || 0) + char.size * 0.2) : Math.abs(gap) <= char.size * 0.02 && Boolean(char.bold) === Boolean(last.bold);
        if (isLevel && isWritten) piece.chars.push(char);
        else pieces.push({ chars: [char], follows: isLevel && gap > -char.size * 0.1 && gap <= char.size * 0.6 });
    }
    return pieces;
}

/** The cell a piece of text is written in: where it starts or, set to the right, where it ends */
function cellOfText(table, chars) {
    const [first, last] = [chars[0], chars[chars.length - 1]];
    const y = median(chars.map(char => char.y - char.size / 3));
    const [start, end] = [first, last].map(char => cellAt(table, (char.x0 + char.x1) / 2, y));
    if (start === end || first.x0 - start.x0 <= 8) return start;
    if (end.x1 - last.x1 >= 0 && end.x1 - last.x1 <= 8) return end;
    const shared = cell => Math.min(last.x1, cell.x1) - Math.max(first.x0, cell.x0);
    return cellsOf(table).cells.filter(cell => y > cell.y0 && y < cell.y1).reduce((best, cell) => (shared(cell) > shared(best) ? cell : best), start);
}

/** The table a point is in, that in another's cell before the other, or null */
function innermostTable(tables, x, y) {
    const table = tables.find(own => isInBox(growBox(own, 1), x, y));
    return table ? innermostTable(table.inner, x, y) || table : null;
}

/**
 * Give each table the letters in it
 * @param {Array<Object>} tables
 * @param {Array<Object>} pieces - See writtenPieces
 * @returns {Set<Object>} The letters in tables
 */
function fillTables(tables, pieces) {
    const taken = new Set();
    // Where texts start that don't go on from others: the left sides of the columns' texts
    const starts = new Set(pieces.filter(({ follows }) => !follows).map(({ chars: [first] }) => Math.round(first.x0 * 2)));
    const isStart = ({ x0 }) => [-1, 0, 1].some(shift => starts.has(Math.round(x0 * 2) + shift));
    let before = null;
    for (const { chars, follows } of pieces) {
        const point = char => [(char.x0 + char.x1) / 2, char.y - char.size / 3];
        const [first, last] = [chars[0], chars[chars.length - 1]];
        const middle = [(first.x0 + last.x1) / 2, first.y - first.size / 3];
        const text = chars.map(char => char.text).join('').trim();
        // The next words of a text that has run out of its cell, unless the next cell's text starts there
        // or it is a value of its own after another one: amounts set to the right start where no others do
        const isNext = before && first.x0 >= before.cell.x1 && (isStart(first) || (WHOLE_VALUE.test(text) && WHOLE_VALUE.test(before.text)));
        const isOver = follows && before && before.end > before.cell.x1 + 0.5 && !isNext;
        const table = isOver ? before.table : [point(first), middle].map(at => innermostTable(tables, ...at)).find(Boolean);
        if (!table) {
            before = null;
            continue;
        }
        const cell = isOver ? before.cell : cellOfText(table, chars);
        cell.letters ||= [];
        for (const char of chars) {
            cell.letters.push(char);
            taken.add(char);
        }
        before = { table, cell, end: last.x1, text };
    }
    return taken;
}

/** Whether an area painted white over a filled one is what shows at a point */
const isWhitened = (fill, x, y, whites) => whites.some(white => white.order > fill.order && isInBox(white, x, y));

// How much of a cell one filled area has to cover to be the cell's color
const SHADED_SHARE = 0.7;

/**
 * Color the cells that a filled area covers, or several of one color together, as shading painted
 * line by line is
 * @returns {Set<Object>} The areas that are cells' color
 */
function shadeCells(tables, { fills, whites }, letters) {
    const used = new Set();
    for (const table of tables) {
        const own = fills.filter(fill => boxesTouch(fill, table, 0));
        for (const cell of cellsOf(table).cells) {
            const near = own.filter(fill => boxArea(intersectBoxes(fill, cell)) > 0 && !table.rules.has(fill) &&
                !(whites.length > 0 && isWhitened(fill, ...boxCenter(cell), whites)));
            const reaches = box => [box.x0 <= cell.x0 + 3.5, box.x1 >= cell.x1 - 3.5, box.y0 <= cell.y0 + 3.5, box.y1 >= cell.y1 - 3.5].filter(Boolean).length > 2;
            let color = null;
            for (const fill of near) {
                if (boxArea(intersectBoxes(fill, cell)) > boxArea(cell) * SHADED_SHARE && (reaches(fill) || !isHighlight(fill, letters))) {
                    color = fill.color;
                    used.add(fill);
                    continue;
                }
                const strips = near.filter(other => other.color === fill.color && Math.min(other.x1, cell.x1) - Math.max(other.x0, cell.x0) > boxWidth(cell) * 0.8)
                    .map(({ y0, y1 }) => ({ from: y0, to: y1 }));
                if (strips.length < 2 || used.has(fill) || coveredLength(strips, cell.y0, cell.y1) < boxHeight(cell) * 0.8) continue;
                color = fill.color;
                for (const other of near) if (other.color === fill.color) used.add(other);
            }
            cell.bgColor = color;
        }
        for (const fill of shadeCells(table.inner, { fills, whites }, letters)) used.add(fill);
    }
    return used;
}

/**
 * Text turned to run up or down a page, as its letters would stand if it ran across, by the cell
 * of a table it is in. Turned text that goes on over a cell's edge isn't a table's.
 * @param {Array<Object>} tables
 * @param {Array<{text: string, chars: Array<Object>}>} turned - See readPdfPage
 * @returns {Array<Object>} The entries of `turned` that are in no cell
 */
function placeTurnedText(tables, turned) {
    const left = [];
    for (const entry of turned) {
        const runs = [];
        for (const char of entry.chars) {
            const run = runs[runs.length - 1];
            const last = run && run[run.length - 1];
            if (last && Math.abs(char.path[0] - last.path[0]) <= char.size * 0.5 && Math.hypot(char.path[1] - last.path[3], char.path[0] - last.path[2]) < char.size * 1.5) run.push(char);
            else runs.push([char]);
        }
        const placed = runs.filter(run => run.some(char => char.text !== ' ')).map(run => {
            const { angle, font, size } = run[0];
            if (Math.abs(angle) !== 90 || font.vertical) return null;
            const ends = run.flatMap(({ path }) => [path[1], path[3]]);
            const [x] = run[0].path;
            // From the feet of the letters to their heads: to the left of text that runs up
            const box = { x0: angle < 0 ? x - size * 0.7 : x, x1: angle < 0 ? x : x + size * 0.7, y0: least(ends), y1: most(ends) };
            const table = innermostTable(tables, ...boxCenter(box));
            const cell = table && cellAt(table, ...boxCenter(box));
            return cell && isWithin(box, growBox(cell, 1.5)) ? { cell, run } : null;
        });
        if (placed.length === 0 || placed.includes(null)) {
            left.push(entry);
            continue;
        }
        for (const { cell, run } of placed) {
            (cell.turned ||= []).push(...run.map(({ path: [x0, y0, x1, y1], ...char }) => (char.angle < 0
                ? { ...char, x0: -y0, x1: -y1, y: x0, angle: 0, exactAngle: 0 } : { ...char, x0: y0, x1: y1, y: -x0, angle: 0, exactAngle: 0 })));
        }
    }
    return left;
}

/**
 * How far the text of the cells stays from their sides: one margin for the whole table, the least
 * that more than one cell has. What a cell or a column has more is an indent, or how it is aligned.
 * @param {Array<Object>} cells - With lines; gives them insetLeft, insetRight and hasMargin, whether any text shows it
 */
function measureCells(cells) {
    const filled = cells.filter(cell => cell.lines.length > 0);
    const slacks = filled.map(cell => ({ isLine: cell.lines.length === 1, left: least(cell.lines.map(line => line.x0)) - cell.x0, right: cell.x1 - most(cell.lines.map(line => line.x1)) }));
    const leastOf = some => least(some.flatMap(({ left, right }) => [left, right]).filter(value => value >= 0));
    const smallest = leastOf(slacks);
    // (A line too wide for its cell begins or ends at the margin, and has less on the other side)
    const isTooWide = ({ isLine, left, right }, value) => isLine && Math.min(left, right) < value - 0.6 && Math.abs(Math.max(left, right) - value) <= 0.6;
    const leastShared = side => {
        // (A text in the middle of its cell shows no margin, unless it fills it)
        const sorted = slacks.filter(({ left, right }) => left >= 0 && right >= 0 && (Math.abs(left - right) > 1.5 || least([left, right]) <= 8))
            .map(slack => slack[side]).sort((a, b) => a - b);
        // (Nor does one that fills it up to its side, unless the others do too)
        const found = sorted.filter((value, i) => sorted[i + 1] - value <= 0.6);
        const shared = found.find(value => value >= 1.5) ?? found[0];
        // More than usual only where no text has less
        return shared === undefined || shared > 14 || (shared > 8 && leastOf(slacks.filter(slack => !isTooWide(slack, shared))) < shared - 0.6) ? null : shared;
    };
    const [left, right] = ['left', 'right'].map(leastShared);
    // On a side where no text shows it, the other's
    const margin = left === null && right === null ? Math.min(5.4, smallest) : least([left, right].filter(value => value !== null));
    const limit = value => Math.max(value !== null && value - margin <= 1.5 ? value : margin, 1.5);
    for (const cell of filled) Object.assign(cell, { insetLeft: limit(left), insetRight: limit(right), hasMargin: left !== null || right !== null });
    // (Of all lines of the cells that begin, or end, at the same line down the table)
    const slacksBy = (key, slackOf) => {
        const all = new Map();
        for (const cell of filled) {
            if (!all.has(cell[key])) all.set(cell[key], { slacks: [] });
            const { slacks } = all.get(cell[key]);
            // (Lines in the middle of their cell begin and end where their words happen to, not at its margin)
            const isEven = ({ x0, x1 }) => Math.abs(x0 - cell.x0 - (cell.x1 - x1)) <= 1.5;
            const widths = cell.lines.map(({ x0, x1 }) => x1 - x0);
            const isCentered = cell.lines.every(isEven) && most(widths) - least(widths) > 3;
            cell.lines.forEach((line, i) => slacks.push({ slack: slackOf(cell, line), goesOn: !isCentered && i < cell.lines.length - 1 }));
        }
        for (const own of all.values()) {
            own.least = least(own.slacks.map(({ slack }) => slack));
            own.most = most(own.slacks.map(({ slack }) => slack));
            const near = own.slacks.filter(({ slack }) => slack - own.least <= 0.7);
            Object.assign(own, { near: near.length, goingOn: near.filter(({ goesOn }) => goesOn).length });
        }
        return all;
    };
    const lefts = slacksBy('column', (cell, line) => line.x0 - cell.x0);
    const rights = slacksBy('right', (cell, line) => cell.x1 - line.x1);
    // A column of texts that go on over lines shows its own, as beside the gap between two languages
    for (const cell of filled) {
        const [starts, ends] = [lefts.get(cell.column), rights.get(cell.right)];
        for (const [side, own] of [['insetLeft', starts], ['insetRight', ends]]) {
            if (own.least > cell[side] && own.least <= 14 && own.goingOn > 1) cell[side] = own.least;
            // And one that begins further out than the others has less
            else if (side === 'insetLeft' && own.least >= 0 && own.least < cell[side] - 1 && own.near > 1) cell[side] = Math.max(own.least, 1.5);
        }
        // Where all its texts begin at the same margin and none comes nearer to the other side, that has it too
        // (All as wide, they can just as well stand in the middle)
        const start = starts.least;
        if (starts.slacks.length > 2 && start > cell.insetRight && start <= 14 && starts.most - start <= 0.7 && ends.least >= start && ends.most - ends.least > 1.5) cell.insetRight = start;
    }
}

/**
 * Where the lines of a justified text in a cell end, if that is well before the cell's side: most
 * lines end there, their spaces stretched by different amounts to reach it
 * @returns {?number}
 */
function justifiedEnd(lines) {
    if (lines.length < 3) return null;
    const ends = heaviestGroup(lines.map(line => [line.x1, 1]), 1.5);
    const full = lines.filter(line => Math.abs(line.x1 - ends.value) <= 1.5 && line.words.length > 2);
    if (full.length < 2 || full.length < (lines.length - 1) * 0.5 || lines.some(line => line.x1 > ends.value + 2)) return null;
    // (The gap after a list's number is its tab's)
    const gaps = full.map(line => median(line.words.slice(LIST_MARKER.test(line.words[0].text) ? 2 : 1).map(word => word.gap)) / line.size);
    return most(gaps) - least(gaps) > 0.04 || least(gaps) > 0.32 ? ends.value : null;
}

/**
 * Whether the spaces of a paragraph's lines are stretched for them to end at one edge: they differ
 * from line to line, or from those of its last line, or many lines end there
 */
function isStretched(lines, right) {
    const full = lines.slice(0, -1);
    if (full.some(line => Math.abs(line.x1 - right) > 2)) return false;
    if (full.length > 3) return true;
    const gaps = lines.filter(line => line.words.length > 1).map(line => median(line.words.slice(1).map(word => word.gap)) / line.size);
    return gaps.length > 1 && most(gaps) - least(gaps) > 0.025;
}

/** All the page's own rules in a table and the tables in it */
const rulesOfTable = table => [...table.rules, ...table.inner.flatMap(rulesOfTable)];
