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

/** Part the spans of lines where a text that fills its column comes as near to the next one's as a word, but most other lines have a wide gap */
function cutFullCells(lines) {
    const parted = lines.filter(({ spans }) => spans.length > 1);
    const isGap = x => parted.filter(({ spans }) => spans.some((span, i) => i > 0 && spans[i - 1].to <= x && span.from >= x)).length > Math.max(1, parted.length * 0.6);
    const xs = parted.flatMap(({ spans }) => spans.flatMap(({ words }) => words.slice(1).map((word, i) => (words[i].x1 + word.x0) / 2))).filter(isGap);
    return xs.length === 0 ? lines : cutSpans(lines, xs);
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

/** Whether some lines stand less than a line apart: those of a cell in the middle of its row beside those of another */
const standBetween = lines => lines.some((line, i) => i > 0 && line.y - lines[i - 1].y < line.size * 0.9);

/**
 * The rows of a table whose cells are centered from top to bottom, where labels take several lines too: as
 * many as there can be with the labels and the values of each on one middle, and more room between two
 * than between the lines of one text
 * @returns {?Array<Array<Object>>} Null where several ways are as good
 */
function middleRows(lines, [start]) {
    const texts = [lines.filter(({ spans }) => spans[0].from < start), lines.filter(({ spans }) => spans.some(({ from }) => from >= start))];
    const pitch = least(texts.flatMap(own => own.slice(1).map((line, i) => line.y - own[i].y)));
    const middleOf = own => (own[0].y + own[own.length - 1].y) / 2;
    const isRow = own => {
        const [labels, values] = texts.map(some => own.filter(line => some.includes(line)));
        return labels.length > 0 && (values.length === 0 || Math.abs(middleOf(labels) - middleOf(values)) <= own[0].size * 0.15);
    };
    // From the last line on: the rows of what follows a line
    const best = [...lines.map(() => null), { rows: [], ways: 1 }];
    for (let from = lines.length - 1; from >= 0; from--) {
        for (let to = from + 1; to <= lines.length; to++) {
            const isApart = to === lines.length || lines[to].y - lines[to - 1].y > pitch * 1.1;
            if (!best[to] || !isApart || !isRow(lines.slice(from, to))) continue;
            const count = best[to].rows.length + 1;
            if (!best[from] || count > best[from].rows.length) best[from] = { rows: [lines.slice(from, to), ...best[to].rows], ways: best[to].ways };
            else if (count === best[from].rows.length) best[from].ways += best[to].ways;
        }
    }
    return best[0] && best[0].ways === 1 && best[0].rows.length > 1 ? best[0].rows : null;
}

/**
 * The rows of a form in two columns: bold labels, each beside the first line of its value or of a blank one
 * @returns {?Array<Array<Object>>}
 */
function labelRows(lines, xs) {
    const [start] = xs;
    const heads = lines.flatMap((line, i) => (line.spans[0].from < start ? [i] : []));
    if (xs.length > 1 || heads.length < 3 || heads[0] !== 0) return null;
    const spans = lines.flatMap(line => line.spans);
    const isBold = ({ words }) => words.every(({ chars }) => chars.every(char => char.bold));
    if (!spans.every(span => isBold(span) === span.from < start)) return null;
    const valueOf = i => lines[i].spans.find(({ from }) => from >= start);
    // Labels a little too long for one line to hold two of them can as well be the lines of one
    const carried = heads.filter(i => i > 0 && lines[i - 1].spans[0].from < start && carriesOn(lines[i], lines[i - 1], start));
    const isOwn = i => /^[\p{Lu}\d(]/u.test(lines[i].spans[0].words[0].text) && !(valueOf(i) && /^\p{Ll}/u.test(valueOf(i).words[0].text));
    return heads.every(isOwn) && carried.every(valueOf) && carried.length <= heads.length / 2 ? heads.map((from, k) => lines.slice(from, heads[k + 1])) : null;
}

/**
 * The rows of a table whose first column has the dates: each starts at one, with a text that isn't the rest of a sentence
 * (a line without a date, but with texts in two others, can be a row too, such as the total)
 * @returns {?Array<Array<Object>>}
 */
function dateRows(lines, xs) {
    const heads = lines.flatMap((line, i) => (line.spans[0].from < xs[0] ? [i] : []));
    const isDate = ({ words }) => /^\d{1,2}[./-]\d{1,2}[./-]\d{4}$/.test(words.map(({ text }) => text).join(' '));
    const isStart = i => isDate(lines[i].spans[0]) && lines[i].spans.length > 1 && !/^\p{Ll}/u.test(lines[i].spans[1].words[0].text);
    const isRest = ({ spans }, i) => heads.includes(i) || spans.length === 1;
    return heads.length > 1 && heads[0] === 0 && heads.every(isStart) && lines.every(isRest) ? heads.map((from, k) => lines.slice(from, heads[k + 1])) : null;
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
 */
function partialRules(table, page, xs, above, below) {
    const edges = [...xs, table.x1];
    return joinRules(page.rules.filter(({ horizontal, at, from, to }) => horizontal && at > above.at + 3 && at < below.at - 3 && to > table.x0 && from < table.x1))
        .filter(({ from, to }) => Math.abs(to - table.x1) <= 6 && edges.some((x, i) => i < edges.length - 2 && Math.abs(from - x) <= 6))
        .sort((a, b) => a.at - b.at);
}

/** Lines of text parted where lines are drawn between them */
function cutAtRules(lines, rules) {
    const placeOf = ({ y, size }) => rules.filter(({ at }) => at < y - size / 3).length;
    return rules.map((rule, i) => i).concat(rules.length).map(place => lines.filter(line => placeOf(line) === place)).filter(own => own.length > 0);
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

/**
 * The rows that some lines of text between two lines of a table are where a number stands in the same
 * column of each. A label at the left can go for several of them: these have nothing there
 * @returns {?Array<Array<Object>>}
 */
function valueRows(lines, xs) {
    const columnOf = span => xs.filter(x => span.from >= x - 1).length;
    const isNumber = ({ words }) => /^\D{0,3}\d[\d.,]*\D{0,3}$/.test(words.map(({ text }) => text).join(''));
    for (let column = xs.length; column > 0; column--) {
        const hasValue = lines.map(({ spans }) => spans.some(span => columnOf(span) === column));
        const starts = lines.filter((line, i) => hasValue[i]);
        if (starts.length < 2 || !hasValue[0]) continue;
        // With a label each, they could as well be the lines of a cell's text, but not beside whole amounts
        const labels = lines.map(({ spans }) => spans[0]).filter(span => columnOf(span) === 0);
        if (labels.length === starts.length && !(starts.length === lines.length && lines.every(({ spans }) => WHOLE_VALUE.test(spans.find(span => columnOf(span) === column).words.map(({ text }) => text).join(' '))) &&
            !lines.some(({ spans }) => /^\p{Ll}/u.test(spans[0].words[0].text)) && !carriedOn(lines.map(line => ({ ...line, spans: line.spans.slice(0, 1) })), xs).includes(true))) continue;
        const isRow = ({ spans }) => spans.some(span => columnOf(span) === column && isNumber(span)) && spans.some(span => columnOf(span) > 0 && columnOf(span) !== column);
        // A label that begins beside no number is one of its own height, or goes on in the next line
        const isLabel = line => columnOf(line.spans[0]) === 0 && !/^\p{Ll}/u.test(line.spans[0].words[0].text);
        if (!starts.every(isRow) || lines.some((line, i) => !hasValue[i] && (line.spans.length > 1 || isLabel(line)))) continue;
        const begins = lines.map((line, i) => i).filter(i => hasValue[i]);
        // An amount too wide for its column goes on in the next line: "90.603,2" and "2 TL"
        const textAt = i => lines[i].spans.filter(span => columnOf(span) === column).flatMap(({ words }) => words.map(({ text }) => text)).join(' ');
        if (begins.some((from, i) => i > 0 && !WHOLE_VALUE.test(textAt(begins[i - 1])) && WHOLE_VALUE.test(textAt(begins[i - 1]) + textAt(from)))) continue;
        return begins.map((from, i) => lines.slice(from, begins[i + 1]));
    }
    return null;
}

/**
 * The two levels of a table's heading, where a text goes over several columns that are named under it.
 * The other texts stand beside both, at any height. A line drawn under the first level tells them apart,
 * or else that nothing stands over or under the others.
 * @param {Array<Object>} lines - The heading's, see textSpans
 * @param {Array<Object>} rules - The lines drawn in the heading, all at one height
 * @returns {?{upper: Array<Object>, lower: Array<Object>, beside: Array<Object>}} Their spans
 */
function headingLevels(lines, rules) {
    const isOver = (a, b) => a.from < b.to && a.to > b.from;
    const all = lines.flatMap(({ y, size, spans }) => spans.map(span => ({ ...span, y: y - size / 3 })));
    if (rules.length > 0) {
        const own = all.filter(span => rules.some(rule => isOver(span, rule)));
        const [upper, lower] = [own.filter(span => span.y < rules[0].at), own.filter(span => span.y > rules[0].at)];
        return { upper, lower, beside: all.filter(span => !own.includes(span)) };
    }
    if (lines.length > 3) return null;
    const isBeside = span => !all.some(other => other.y !== span.y && isOver(span, other));
    const beside = all.filter(span => lines.length === 3 && span.y === lines[1].y - lines[1].size / 3);
    const rest = all.filter(span => !beside.includes(span));
    const levels = { upper: rest.filter(({ y }) => y === rest[0].y), lower: rest.filter(({ y }) => y !== rest[0].y), beside };
    return beside.every(isBeside) ? levels : null;
}

/**
 * Which columns each text of a heading's first level goes over: some next to each other for each, so that
 * the texts stand over their middles or begin where they do
 * @param {Array<Object>} texts - From left to right
 * @param {Array<Object>} columns - All of the table's, { from, to }
 * @param {Array<number>} named - Which of them have a name in the second level
 * @param {Array<Object>} rules - The lines drawn between the levels: a text's columns are over one of them
 * @returns {?Array<Array<number>>}
 */
function headingGroups(texts, columns, named, rules, { x0, x1 }) {
    const startOf = i => (i === 0 ? x0 : (columns[i - 1].to + columns[i].from) / 2);
    const endOf = i => (i === columns.length - 1 ? x1 : startOf(i + 1));
    const ruleOf = i => rules.findIndex(rule => rule.from < columns[i].to && rule.to > columns[i].from);
    const costOf = (text, own) => {
        const [first, last] = [own[0], own[own.length - 1]];
        if (last - first !== own.length - 1 || (rules.length > 0 && new Set(own.map(ruleOf)).size > 1)) return Infinity;
        if (text.from < startOf(first) - 6 || text.to > endOf(last) + 6) return Infinity;
        return Math.min(Math.abs(text.from + text.to - startOf(first) - endOf(last)) / 2, Math.abs(text.from - columns[first].from), Math.abs(text.to - columns[last].to));
    };
    // The best way to share out the columns from the k-th on to the texts from the i-th on
    const known = new Map();
    const share = (i, k) => {
        const left = named.length - k;
        if (i === texts.length) return left === 0 ? { cost: 0, groups: [] } : { cost: Infinity };
        const key = `${i} ${k}`;
        if (known.has(key)) return known.get(key);
        let best = { cost: Infinity };
        for (let count = 1; count <= left - (texts.length - i - 1); count++) {
            const own = named.slice(k, k + count);
            const cost = costOf(texts[i], own);
            const rest = cost < best.cost ? share(i + 1, k + count) : { cost: Infinity };
            if (cost + rest.cost < best.cost) best = { cost: cost + rest.cost, groups: [own, ...rest.groups] };
        }
        known.set(key, best);
        return best;
    };
    return share(0, 0).groups || null;
}

/**
 * The columns of the rows under a table's heading, where the heading's texts hide the room between
 * them: set to the left over values set to the right, or over several columns at once, with each of
 * those named under it
 * @param {Array<Array<Object>>} rows - Each row's lines, see textSpans; the first is the heading
 * @param {Object} table
 * @param {Array<Object>} drawn - The page's lines in the heading that go over a part of the table
 * @returns {?Object} See textColumns, with `heading`, its lines, and `groups`, the columns that each text
 *   of its first line goes over, where some go over several
 */
function columnsUnder([cut, ...rows], table, drawn) {
    if (cut.length === 0) return null;
    // (The rows' columns can have parted a text at one of its spaces)
    const lines = cut.map(line => ({
        ...line, spans: line.spans.reduce((all, span) => {
            const last = all[all.length - 1];
            if (last && span.from - last.to < line.size * 0.45) all[all.length - 1] = { from: last.from, to: span.to, words: [...last.words, ...span.words] };
            else all.push(span);
            return all;
        }, [])
    }));
    const body = textColumns(rows) || textColumns(rows.flat().map(line => [line]));
    if (!body || body.xs.length < 2) return null;
    const spans = rows.flat().flatMap(line => line.spans);
    const columns = [-Infinity, ...body.xs].map((x, i) => {
        const own = spans.filter(span => span.from >= x - 1 && (i === body.xs.length || span.to <= body.xs[i] + 1));
        return own.length > 0 ? { from: least(own.map(span => span.from)), to: most(own.map(span => span.to)) } : null;
    });
    if (columns.includes(null)) return null;
    const widen = (i, { from, to }) => Object.assign(columns[i], { from: Math.min(columns[i].from, from), to: Math.max(columns[i].to, to) });
    let groups = null;
    let heading = lines;
    if (lines.length === 1) {
        if (lines[0].spans.length !== columns.length) return null;
        lines[0].spans.forEach((span, i) => widen(i, span));
    } else {
        const rules = drawn.filter(({ at }) => Math.abs(at - drawn[0].at) <= 1);
        const levels = headingLevels(lines, rules);
        if (!levels || levels.upper.length === 0 || drawn.length > rules.length) return null;
        // Each column has one name: the texts of the first level furthest from any in the second are some too
        const names = [...levels.lower, ...levels.beside];
        const farFrom = span => least(levels.lower.map(({ from, to }) => Math.max(from - span.to, span.from - to)));
        const count = columns.length - names.length;
        const alone = count > 0 ? [...levels.upper].sort((a, b) => farFrom(b) - farFrom(a)).slice(0, count) : [];
        if (count < 0 || alone.length < count || alone.some(span => farFrom(span) <= 0)) return null;
        const single = [...names, ...alone].sort((a, b) => a.from - b.from);
        const isIn = (span, column) => span.from < column.to && span.to > column.from;
        if (single.some((span, i) => columns.some(column => isIn(span, column)) && !isIn(span, columns[i]))) return null;
        single.forEach((span, i) => widen(i, span));
        const placeOf = span => single.indexOf(span);
        const upper = levels.upper.filter(span => !alone.includes(span));
        const named = levels.lower.map(placeOf).sort((a, b) => a - b);
        const shared = headingGroups(upper, columns, named, rules, table);
        if (!shared || shared.every(own => own.length === 1)) return null;
        const first = [...upper.map((span, i) => ({ span, own: shared[i] })), ...[...alone, ...levels.beside].map(span => ({ span, own: [placeOf(span)] }))]
            .sort((a, b) => a.span.from - b.span.from);
        // (One text alone over all columns can be the first line of a cell)
        if (first.length < 2) return null;
        groups = first.map(({ own }) => own);
        const lineOf = own => ({ ...lines.find(({ y, size }) => y - size / 3 === own[0].y), spans: own });
        heading = [{ ...lineOf(upper), spans: first.map(({ span }) => span) }, lineOf(levels.lower)];
    }
    if (columns.some((column, i) => i > 0 && column.from - columns[i - 1].to < 1.5)) return null;
    const xs = columns.slice(1).map((column, i) => column.from - Math.min(5, (column.from - columns[i].to) / 2));
    return { ...body, xs, groups, heading };
}

/**
 * A heading's line whose texts stand closer to each other than columns do, parted where the rows under
 * it are, if the widest spaces in it are there
 */
function partHeading(lines, xs) {
    if (lines.length !== 1) return lines;
    const [{ spans, size }] = lines;
    return [{
        ...lines[0], spans: spans.flatMap(span => {
            const crossed = xs.filter(x => span.from < x - 1 && span.to > x + 1).length;
            const gaps = span.words.slice(1).map((word, i) => ({ i: i + 1, gap: word.x0 - span.words[i].x1 })).sort((a, b) => b.gap - a.gap);
            const [last, next] = [gaps[crossed - 1], gaps[crossed]];
            if (!last || last.gap < size * 0.45 || (next && last.gap < next.gap * 1.3)) return [span];
            const at = [0, ...gaps.slice(0, crossed).map(({ i }) => i).sort((a, b) => a - b)];
            const parts = at.map((from, i) => span.words.slice(from, at[i + 1]));
            // Each over a column of its own
            const placeOf = ([first]) => xs.filter(x => first.x1 > x + 1 && first.x0 > x - size * 2).length;
            if (new Set(parts.map(placeOf)).size < parts.length) return [span];
            return parts.map(words => ({ from: words[0].x0, to: words[words.length - 1].x1, words }));
        })
    }];
}

/** A page's lines drawn across a part of a table between two of its own */
function rulesIn(page, { x0, x1 }, top, bottom) {
    return page.rules.filter(({ horizontal, at, from, to }) => horizontal && at > top + 3 && at < bottom - 3 && from > x0 - 3 && to < x1 + 3 && to - from < x1 - x0 - 6);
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
 */
function writtenEdges(rows, xs, { x0, x1 }, drawn) {
    const spans = rows.flat(2).flatMap(line => line.spans);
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
        if (own.weight > 0 && own.weight === near.length) edges[i + 1] = own.value;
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

/**
 * Give a table its missing columns, and one with lines only around it or down it its missing rows,
 * where the text in it stands in them
 * @returns {?Object} The table with them, or null if its text isn't in columns
 */
function splitByText(table, page) {
    const { across, down } = table;
    const boxOf = row => ({ x0: table.x0, x1: table.x1, y0: table.ys[row], y1: table.ys[row + 1] });
    let lines = across;
    let rows = lines.slice(1).map((line, i) => textSpans(page.lines, boxOf(i)));
    if (down.length === 2) cutFullCells(rows.flat());
    let columns = down.length > 2 ? { xs: [], isCrossed: () => false } : null;
    const drawn = [];
    const below = [];
    if (across.length === 2) {
        const [own] = rows;
        if (own.length < 2) return null;
        columns = columns || textColumns(own.map(line => [line]));
        let prose = null;
        if (!columns || (columns.xs.length > 0 && areProse(own, columns.xs))) {
            prose = down.length > 2 ? null : proseRows(own, emptyStrips(own));
            columns = prose && textColumns(prose);
            if (!columns) return null;
        }
        const xs = down.length > 2 ? table.xs.slice(1, -1) : columns.xs;
        const dated = xs.length > 0 && dateRows(own, xs);
        const begins = prose || dated ? (dated || prose).map(([first]) => own.indexOf(first)) : textRows(joinCells(own, xs), xs, down.length > 2);
        rows = begins.map((from, i) => own.slice(from, begins[i + 1]));
        const added = rows.slice(1).map(([first], i) => rowLine(rows[i], first, table));
        lines = [across[0], ...added, across[1]];
        columns = columns.xs.length > 0 ? textColumns(rows) || columns : columns;
        if (columns.xs.length === 0 && added.length === 0) return null;
        if (columns.xs.length > 0 && rows.length < 2) return null;
    } else {
        if (columns) return null;
        // Under a ruled heading, several rows can stand between two lines
        columns = textColumns(rows) || textColumns(rows.flat().map(line => [line]));
        const under = rows.length > 1 ? columnsUnder(rows, table, joinRules(rulesIn(page, table, lines[0].at, lines[1].at))) : null;
        if (under && (under.groups || under.xs.length > (columns ? columns.xs.length : 0))) columns = under;
        if (!columns) return null;
        const { groups } = columns;
        if (!groups) rows = [partHeading(rows[0], columns.xs), ...rows.slice(1)];
        else {
            // A line under a text over several columns has their names under it
            const [first, second] = columns.heading;
            const own = joinRules(rulesIn(page, table, lines[0].at, lines[1].at));
            const { at } = own[0] || rowLine([first], second, table);
            below.push(...groups.filter(({ length }) => length > 1).map(columnsOf => ({ ...virtualRule(true, at, table.x0, table.x1), columns: columnsOf })));
            drawn.push(...own);
            lines = [lines[0], { at, rules: [...below, ...own] }, ...lines.slice(1)];
            rows = [[first], [second], ...rows.slice(1)];
        }
        rows = rows.map(own => joinCells(own, columns.xs));
        // (One line over a sum parts no more than the sum from the rows above it)
        const pieces = rows.map((own, i) => {
            const cuts = own.length > 1 ? partialRules(table, page, columns.xs, lines[i], lines[i + 1]) : [];
            drawn.push(...cuts);
            return cuts.length > 0 ? cutAtRules(own, cuts) : [own];
        });
        const split = pieces.map(own => own.map(piece => {
            // (In columns of prose, the room at the ends of its lines tells a row from a sentence)
            const isProse = piece.length > 2 && areProse(piece, columns.xs);
            const found = (piece.length > 2 && ((isProse && proseRows(piece, columns.xs)) || tableRows(piece, columns.xs) || proseRows(piece, columns.xs))) || [piece];
            const values = valueRows(piece, columns.xs) || (piece.length > 1 && areRowsOfOneLine(piece, [table.x0, ...columns.xs, table.x1]) ? piece.map(line => [line]) : null);
            return values && values.length > found.length ? values : found;
        }));
        const parts = split.map(own => own.flat());
        // Several rows that can't be told apart are better left as lines than put into one
        const isMixed = own => own.length > 2 && !areProse(own, columns.xs) && carriedOn(own, columns.xs)
            .filter((isCarried, i) => !isCarried && own[i].spans.length > 1 && own[i].spans[0].from < columns.xs[0]).length > 2;
        if (split.flat().some(([own, ...more]) => more.length === 0 && isMixed(own))) return null;
        lines = lines.flatMap((line, i) => [line, ...(parts[i] || []).slice(1).map(([first], k) =>
            drawnBetween(drawn, parts[i][k], first, table) || rowLine(parts[i][k], first, table))]);
        rows = parts.flat();
    }
    // (Of a heading in two levels, the names and what stands beside them)
    const isGroup = span => below.length > 0 && columns.groups[columns.heading[0].spans.indexOf(span)].length > 1;
    const single = below.length === 0 ? rows : [[...rows[0].map(line => ({ ...line, spans: line.spans.filter(span => !isGroup(span)) })), ...rows[1]], ...rows.slice(2)];
    const edges = writtenEdges(single, columns.xs, table, [...table.rules, ...drawn.flatMap(rule => rule.parts || [rule])].filter(rule => rule.horizontal));
    const added = columns.xs.map((x, k) => ({
        at: edges[k],
        rules: rows.flatMap((row, i) => (columns.isCrossed(row, x) || (i === 0 && below.some(rule => rule.columns.includes(k) && rule.columns.includes(k + 1))) ? [] : [virtualRule(false, edges[k], lines[i].at, lines[i + 1].at)]))
    }));
    const sides = [table.x0, ...edges, table.x1];
    for (const rule of below) Object.assign(rule, { from: sides[rule.columns[0]], to: sides[rule.columns[rule.columns.length - 1] + 1] });
    const result = makeTable(lines, [...down, ...added].sort((a, b) => a.at - b.at));
    result.rules = drawn.length > 0 ? new Set([...table.rules, ...drawn.flatMap(({ parts }) => parts)]) : table.rules;
    return result;
}

/**
 * Whether every line is a row of its own: it has a text in each column, and those of two columns are whole
 * amounts, or none goes on with a small letter and a column had room for the next line's first word
 * @param {Array<number>} xs - The edges of the columns, the table's own among them
 */
function areRowsOfOneLine(lines, xs) {
    const columns = xs.slice(1).map((x, k) => lines.map(({ spans }) => spans.filter(({ from }) => (k === 0 || from >= xs[k] - 1) && (k === xs.length - 2 || from < x - 1))));
    // Numbers that count on in the first column are the rows', though a cell further on is empty
    const numbers = columns[0].map(([span]) => (span && span.words.length === 1 && /^\d{1,3}[.)]?$/.test(span.words[0].text) ? Number.parseInt(span.words[0].text, 10) : NaN));
    if (columns.length > 2 && numbers.length > 1 && numbers.every((number, i) => (i === 0 ? number >= 0 : number === numbers[i - 1] + 1))) return true;
    if (!columns.every(own => own.every(spans => spans.length === 1))) return false;
    const isAmount = ([{ words }]) => WHOLE_VALUE.test(words.map(({ text }) => text).join(' '));
    if (columns.slice(1).filter(own => own.every(isAmount)).length > 1) return true;
    if (columns.length < 4 || columns.some(own => own.slice(1).some(([{ words }]) => /^\p{Ll}/u.test(words[0].text)))) return false;
    // (as far from the column's right edge as the texts start from its left one)
    const hasRoom = (own, k) => own.slice(1).every(([{ words: [word] }], i) =>
        own[i][0].to + word.x1 - word.x0 + word.chars[0].size * 0.25 < xs[k + 1] - (least(own.map(([{ from }]) => from)) - xs[k]));
    return columns.some(hasRoom);
}

/**
 * The heading rows over a ruled table's lines of text: one all in bold with a text for each column over
 * others, or one with a text over several columns and their names under it
 * @returns {{heading: Array<Array<Object>>, body: Array<Object>}}
 */
function headedLines(lines, xs) {
    const isBold = ({ spans }) => spans.every(({ words }) => words.every(({ chars }) => chars.every(char => char.bold)));
    const [first, second, third] = lines;
    if (!isBold(first) || !third) return { heading: [], body: lines };
    const isAcross = first.spans.some(({ from, to }) => xs.some(x => from < x - 1 && to > x + 1));
    if (isAcross) {
        const isNames = isBold(second) && second.spans.length > 1 && second.spans[0].from >= xs[0] - 1 && !isBold(third);
        return isNames && first.spans[0].from < xs[0] ? { heading: [[first], [second]], body: lines.slice(2) } : { heading: [], body: lines };
    }
    const columns = new Set(first.spans.map(({ from }) => xs.filter(x => from >= x - 1).length));
    return columns.size === xs.length + 1 && !second.spans.some(span => isBold({ spans: [span] })) ? { heading: [[first]], body: lines.slice(1) } : { heading: [], body: lines };
}

/**
 * Give a table with lines down it the rows that have none between them: where three or more lines of
 * text stand between two of its lines across, in all of its columns
 */
function addTextRows(table, page) {
    const { xs, ys, inner } = table;
    if (xs.length < 3) return table;
    const added = ys.slice(1).flatMap((y, row) => {
        // A cell that goes on over or under the row isn't cut
        const isClosed = xs.slice(1).every((x, i) => [row, row + 1].every(at => at === 0 || at === ys.length - 1 || table.has(true, at, xs[i], x)));
        // (The wide spaces of justified text part no columns, as the lines tell where these are)
        const lines = isClosed ? joinCells(cutSpans(textSpans(page.lines, { x0: table.x0, x1: table.x1, y0: ys[row], y1: y }), xs), xs.slice(1, -1)) : [];
        const inner = xs.slice(1, -1);
        // (Two lines can be enough)
        if (lines.length < 3) return lines.length === 2 && areRowsOfOneLine(lines, xs) ? [rowLine([lines[0]], lines[1], table)] : [];
        const { heading, body } = headedLines(lines, inner);
        if (body.some(({ spans }) => spans.some(({ from, to }) => xs.some(x => from < x - 1 && to > x + 1)))) return [];
        // (Labels, each of a row of its own, can fill their column as prose does)
        const found = body.length < 2 ? null : (standBetween(body) && middleRows(body, inner)) || dateRows(body, inner) || (areProse(body, inner) ? null : tableRows(body, inner, true)) || (!standBetween(body) && labelRows(body, inner)) || proseRows(body, inner) ||
            (heading.length > 0 ? valueRows(body, inner) : null) || (areRowsOfOneLine(body, xs) ? body.map(line => [line]) : null);
        // Paragraphs one under the other in the cells of a row begin level too, but a row's first cell is short
        const isShort = own => own.filter(({ spans }) => spans[0].from < xs[1]).length <= 1;
        if (found && found.filter(isShort).length < found.length * 0.75) return [];
        const rows = [...heading, ...(found || [body])];
        return rows.slice(1).map(([first], i) => rowLine(rows[i], first, table));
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
        for (const stack of stacks.filter(own => own.length > 1 && !(horizontal && isForm(own, page)))) {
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
                        tables.push((rows && splitByText(table, page)) || table);
                    }
                    continue;
                }
                const cells = table.xs.slice(1).map((x, i) => letters.inBox({ x0: table.xs[i], x1: x, y0: table.y0, y1: table.y1 }).length);
                const isCrossed = textSpans(page.lines, table).some(({ spans }) => spans.some(({ from, to }) => table.xs.slice(1, -1).some(x => from < x - 1 && to > x + 1)));
                if (cells.filter(count => count > 0).length > 1 && !isCrossed) tables.push(splitByText(table, page) || table);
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
                const isAcross = line => joinSpans(line.spans, line.size * 1.5).length === 1 && line.spans[0].from < box.x0 + (box.x1 - box.x0) * 0.2;
                const areOver = own.length > 2 && rule.at - stack[i].at > median(steps) * 2.5 && own[own.length - 1].spans.length > 2 && own.slice(0, -1).every(isAcross);
                // (nor is what follows a last row without a line under it, up to the next line as wide: a paragraph, a heading)
                const isRunOut = own.length > 1 && rule.at - stack[i].at > median(steps) * 2.5 && own[0].spans.length > 1 && own[1].y - own[0].y > own[1].size * 1.8 && own.slice(1).every(isAcross);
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
            for (let from = 0, to, isShared; from < isRow.length; from = isShared ? to : to + 1) {
                to = from;
                isShared = false;
                // A title or a total between rows is one of them
                while (to < isRow.length && (isRow[to] || (to > from && isRow[to + 1] && stack[to + 1].at - stack[to].at < 40))) to++;
                if (to === from) continue;
                // One table right under another shares its line: the rows over it and those under it have other columns
                const linesFrom = (start, end) => Array.from({ length: end - start }, (_, k) => linesOf(start + k)).flat();
                // (A name over several columns, or a text alone, shows fewer than its table has)
                const countsOf = (own, gap = 0.6) => own.map(({ spans, size }) => joinSpans(spans, size * gap).length);
                const stripsOf = own => {
                    const counts = countsOf(own);
                    return emptyStrips(own.filter((line, i) => counts[i] >= most(counts) * 0.6)).length;
                };
                const isOther = at => {
                    const [above, below] = [linesFrom(from, at), linesFrom(at, to)];
                    // (Names in the middle over short texts at the left leave strips inside a column, and so do
                    // the wide spaces of stretched text)
                    return above.length > 3 && below.length > 3 && Math.abs(stripsOf(above) - stripsOf(below)) > 1 && most(countsOf(above, 1.5)) !== most(countsOf(below, 1.5));
                };
                for (let at = from + 1; at < to; at++) {
                    if (!isOther(at)) continue;
                    to = at;
                    isShared = true;
                }
                const heading = headingLine(stack[from], stack[to], page) || headingBefore(stack[from], page);
                // A single row can only be told by its heading
                if (to - from === 1 && !heading) continue;
                const tableOf = (own, colors = fills) => {
                    const table = gridOf(own, page, letters);
                    return table && table.xs.length === 2 ? splitByText(splitByFills(table, colors), page) || splitAsBefore(table, page) : null;
                };
                const own = stack.slice(from, to + 1);
                const split = to - from > 1 ? tableOf(own) : null;
                // Where each row has its line under it, the first has none above it
                const over = split ? rowsOver(split, own, page, fills) : [];
                const whole = over.length > 0 && !stack.some(({ at }) => at > over[0].at - 3 && at < split.y0 - 3) ?
                    // (The heading's cells can have a color each, which the text parts as it does the others)
                    tableOf([...over, ...own], fills.filter(fill => fill.y1 > split.y0 + 3)) : null;
                const table = whole && whole.xs.length === split.xs.length ? whole : heading ? tableOf([heading, ...own]) : split;
                if (table) tables.push(table);
            }
        }
    }
    return tables;
}

/**
 * The edges, not drawn, of the rows over a table that has a line under each of its rows and nothing
 * over the first: those up to a band of color as wide as the table, its heading, or else one that
 * stands as far over its line as the others do over theirs, and in all of their columns
 * @param {Array<Object>} rules - The table's lines
 * @returns {Array<Object>}
 */
function rowsOver(table, rules, page, fills) {
    const { x0, x1, y0, xs } = table;
    if (xs.length < 4) return [];
    const linesIn = (from, to) => textSpans(page.lines, { x0: -Infinity, x1: Infinity, y0: from, y1: to });
    const rows = rules.slice(1).map(({ at }, i) => ({ at, height: at - rules[i].at, lines: linesIn(rules[i].at, at) })).filter(({ lines }) => lines.length > 0);
    const inside = rows.flatMap(({ lines }) => lines.flatMap(line => line.spans));
    const restOf = (lines, at) => at - lines[lines.length - 1].y;
    const rest = median(rows.map(({ lines, at }) => restOf(lines, at)));
    const tallest = most(rows.map(({ height }) => height));
    const isRow = (lines, count) => {
        const spans = lines.flatMap(line => line.spans);
        const columnsOf = span => xs.slice(1).map((x, i) => i).filter(i => span.to > xs[i] && span.from < xs[i + 1]);
        return spans.every(({ from, to }) => from >= x0 - 1 && to <= x1 + 1) && new Set(spans.flatMap(columnsOf)).size >= count &&
            lines.some(line => line.spans.length >= count && line.spans.every(span => isLevelWith(span, inside)));
    };
    const edge = at => virtualRule(true, at, x0, x1);
    // (Each cell of the band can be colored by itself)
    const [near] = fills.filter(fill => fill.y1 <= y0 + 3 && fill.x0 >= x0 - RULE_JOIN && fill.x1 <= x1 + RULE_JOIN).sort((a, b) => b.y1 - a.y1);
    const band = near ? fills.filter(fill => Math.abs(fill.y0 - near.y0) <= 2 && Math.abs(fill.y1 - near.y1) <= 2) : [];
    if (near && y0 - near.y1 <= tallest * 1.2 && coveredLength(band.map(fill => ({ from: fill.x0, to: fill.x1 })), x0, x1) > (x1 - x0) * 0.95) {
        const [heading, first] = [linesIn(near.y0, near.y1), linesIn(near.y1, y0)];
        const isUnder = y0 - near.y1 <= 3;
        if (heading.length > 0 && isRow(heading, 2) && (isUnder || (first.length > 0 && isRow(first, 2) && Math.abs(restOf(first, y0) - rest) <= 2))) return [near.y0, ...(isUnder ? [] : [near.y1])].map(edge);
        return [];
    }
    const [line, above] = linesIn(y0 - tallest * 1.2, y0).reverse();
    if (!line || !isRow([line], Math.max(3, xs.length - 2)) || Math.abs(restOf([line], y0) - rest) > 2) return [];
    const at = Math.max(y0 - median(rows.map(({ height }) => height)), above ? above.y + above.size * 0.3 : -Infinity);
    return at < line.y - line.size * 0.7 ? [edge(at)] : [];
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
const areBold = spans => spans.every(({ words }) => words.every(({ chars }) => chars.every(char => char.bold)));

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
    const begins = textRows(under, xs.slice(1, -1), true);
    const rows = [[heading], ...begins.map((start, i) => under.slice(start, begins[i + 1]))];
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
 * The end of a table at the top of a page, too short to be told by itself: one row, or the rest of one, between
 * two lines as wide as the table that ends the page before, with its texts in that one's columns
 * @param {Object} page
 * @param {Object} before - The page before it, both with their lines
 * @returns {{table: ?Object, top: ?Object}} The table; or only the line over it, where there is more to it than that
 */
function tableEnd(page, before) {
    const none = { table: null, top: null };
    const over = findPageTables(before).tables.pop();
    if (!over || over.xs.length < 3 || over.ys.length < 3 || over.y1 < before.height * 0.6) return none;
    const { x0, x1, xs } = over;
    const isBeside = ({ from, to }) => Math.abs(from - x0) <= RULE_JOIN && Math.abs(to - x1) <= RULE_JOIN;
    // (Only a footer can stand under it on that page, and only a header over it on this one)
    if (before.lines.some(line => line.y > over.y1 + line.size && line.y < before.height * 0.92)) return none;
    const drawn = joinRules(page.rules.filter(rule => rule.horizontal)).filter(isBeside).sort((a, b) => a.at - b.at);
    const [top, bottom] = drawn;
    if (!bottom || page.lines.some(line => line.y < top.at && line.y > page.height * 0.12)) return none;
    const lines = cutSpans(textSpans(page.lines, { x0: -Infinity, x1: Infinity, y0: top.at, y1: bottom.at }), xs.slice(1, -1));
    const spans = lines.flatMap(line => line.spans);
    const isInColumn = ({ from, to }) => xs.some((x, i) => i > 0 && from >= xs[i - 1] - 1 && to <= x + 1);
    // (One text all along the first column can be anything between two lines)
    const isRow = drawn.length === 2 && spans.every(isInColumn) && lines.every(line => isSetAsIn(over, before, line)) && spans.some(({ from }) => from >= xs[1]);
    if (!isRow) return { table: null, top };
    const table = makeTable([top, bottom].map(rule => ({ at: rule.at, rules: [rule] })), xs.map(at => ({ at, rules: [virtualRule(false, at, top.at, bottom.at)] })));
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
        const split = table.xs.length > 2 ? table : splitByText(table, page);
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
            return own.some(a => Math.abs(a.x1 - at) <= RULE_JOIN && own.some(b => Math.abs(b.x0 - at) <= RULE_JOIN && (Math.abs(a.y0 - b.y0) <= 2 || Math.abs(a.y1 - b.y1) <= 2)));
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
            return (shaded.xs.length === 2 && (splitByText(shaded, page) || splitAsBefore(shaded, page))) || partRows(addTextRows(shaded, page), page);
        });
        const isFree = box => !tables.some(table => boxesTouch(table, box, -1));
        tables.push(...openTables(alone, fills, page, letters).filter(isFree));
        tables.push(...shadedTables(fills.filter(isFree), alone, page, letters).filter(isFree));
        tables.push(...barredTexts(alone, page).filter(isFree));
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
