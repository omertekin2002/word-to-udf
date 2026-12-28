/**
 * PDF Graphics Module
 * Works out what a PDF page's pictures and shapes are, from what js/pdf-reader.js read: which
 * letters something painted later hides, whether a picture has writing of its own or lies behind
 * the text, which small squares are check boxes, and which shapes make up a drawing, a chart or a
 * bar code. js/pdf-parser.js decides from that what is written as text and what as a picture.
 *
 * Positions are in points from the page's top left corner, with y down.
 */

// Darker than this (0 to 255), a mark in a picture counts as writing or drawing
const DARK_INK = 140;
// Darker than this, a filled area is a mark of its own; paler ones are shading and form fields
const DARK_FILL = 200;
// A bar this dark, painted over text, blacks it out; under a paler one the place just looks empty
const DARK_BAR = 160;
// The most a letter drawn as a shape can be high, in points
const MAX_DRAWN_LETTER = 40;
// The most letters a chart or a stamp may hold and still be drawn with them, as one picture
const MAX_LABEL_LETTERS = 60;


/** How bright one of a picture's pixels is and how solid, 0 to 255 each */
function pixelReader({ data, kind, width, height, tone, isStencil = false }) {
    if (!data || typeof data === 'string' || !width || !height) return null;
    if (isStencil) {
        const row = (width + 7) >> 3;
        return (column, line) => [tone, (data[line * row + (column >> 3)] >> (7 - (column & 7))) & 1 ? 0 : 255];
    }
    if (kind === 1) {
        // One bit a pixel, each row starting a new byte
        const row = (width + 7) >> 3;
        return (column, line) => [(data[line * row + (column >> 3)] >> (7 - (column & 7))) & 1 ? 255 : 0, 255];
    }
    const size = kind === 3 ? 4 : 3;
    return (column, line) => {
        const at = (line * width + column) * size;
        return [tone === undefined ? 0.299 * data[at] + 0.587 * data[at + 1] + 0.114 * data[at + 2] : tone, size === 4 ? data[at + 3] : 255];
    };
}

/**
 * How a picture looks at a point of the page
 * @param {Object} image - See PdfPageInterpreter.addImage
 * @returns {?function(number, number): ?Array<number>} Gives [brightness, opacity], 0 to 255, or
 *   null outside the picture; null if its pixels aren't known
 */
function pictureSampler(image) {
    const { pixels, matrix: m } = image;
    const read = pixels ? pixelReader(pixels) : null;
    const determinant = m[0] * m[3] - m[1] * m[2];
    if (!read || !determinant) return null;
    return (x, y) => {
        const [dx, dy] = [x - m[4], y - m[5]];
        const across = (dx * m[3] - dy * m[2]) / determinant;
        const up = (dy * m[0] - dx * m[1]) / determinant;
        if (across < 0 || across >= 1 || up <= 0 || up > 1) return null;
        return read(Math.floor(across * pixels.width), Math.min(pixels.height - 1, Math.floor((1 - up) * pixels.height)));
    };
}

/** Whether nothing of a picture shows: all of it is transparent */
function isTransparent({ pixels }) {
    if (!pixels || !pixels.data || pixels.kind !== 3) return false;
    for (let at = 3; at < pixels.data.length; at += 4) {
        if (pixels.data[at] > 8) return false;
    }
    return true;
}

/** Whether a picture the size of the page came out black all over: a scan that couldn't be decoded */
function isUndecoded(image, page) {
    if (boxArea(image) < page.width * page.height * 0.5) return false;
    const sample = pictureSampler(image);
    if (!sample) return false;
    for (let step = 0; step < 10000; step++) {
        const seen = sample(image.x0 + (step % 100 + 0.5) / 100 * boxWidth(image), image.y0 + (Math.floor(step / 100) + 0.5) / 100 * boxHeight(image));
        if (seen && (seen[0] > 2 || seen[1] < 255)) return false;
    }
    return true;
}

/** Whether something painted (see PdfPageInterpreter.addCover) hides a point of the page */
function coversPoint(cover, x, y) {
    if (x < cover.x0 || x > cover.x1 || y < cover.y0 || y > cover.y1) return false;
    if (cover.contains && !cover.contains(x, y)) return false;
    if (isSeeThrough(cover)) {
        if (cover.sample === undefined) cover.sample = pictureSampler(cover.image);
        const seen = cover.sample && cover.sample(x, y);
        if (!seen || seen[1] < 255 * OPAQUE) return false;
    }
    return cover.clips.every(({ outlines, evenOdd }) => isInside(outlines, evenOdd, x, y));
}

/** Whether a cover is a picture that can be transparent in places */
const isSeeThrough = ({ image }) => Boolean(image) && (image.isMask || Boolean(image.pixels && image.pixels.kind === 3));

/** Points across a letter, half way up its small letters' height, as far to each side as given */
function pointsAcross({ body }, reach, count) {
    const [[x0, y0], [x, y], [x1, y1]] = body;
    const length = Math.hypot(x1 - x0, y1 - y0) || 1;
    return Array.from({ length: count }, (_, i) => {
        const along = reach * (2 * i / (count - 1) - 1);
        return [x - (y1 - y0) / length * along, y + (x1 - x0) / length * along];
    });
}

/** A letter's width, that of one that doesn't stand upright taken as usual for its size */
const letterWidth = char => (Math.abs(char.angle) <= 2 ? char.x1 - char.x0 : char.size * 0.5);

/** How bright a color is to the eye, from 0 to 1 */
function luminance(color) {
    const [red, green, blue] = [1, 3, 5].map(i => {
        const value = parseInt(color.substring(i, i + 2), 16) / 255;
        return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
    });
    return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
}

/** The contrast of two colors, from 1 for none to 21 for black on white */
function contrastOf(a, b) {
    const [dark, light] = [luminance(a), luminance(b)].sort((one, other) => one - other);
    return (light + 0.05) / (dark + 0.05);
}

/** Whether two colors look the same to a reader */
const isSameColor = (a, b) => [1, 3, 5].every(i => Math.abs(parseInt(a.substring(i, i + 2), 16) - parseInt(b.substring(i, i + 2), 16)) <= 24);

/**
 * What a page's covers do to its letters
 * @param {Array<Object>} covers - See PdfPageInterpreter.addCover, in painting order
 * @param {Array<Object>} unclear - Boxes of what is painted without its colors being known, see there too
 * @returns {function(Object): ?Object} Gives the cover that hides a letter, or null
 */
function coverFinder(covers, unclear) {
    // By strips of the page, so a letter is compared only with what is near it
    const strip = 24;
    const strips = new Map();
    for (const cover of covers) {
        for (let at = Math.floor(cover.y0 / strip); at <= Math.floor(cover.y1 / strip); at++) {
            if (!strips.has(at)) strips.set(at, []);
            strips.get(at).push(cover);
        }
    }
    const near = y => strips.get(Math.floor(y / strip)) || [];
    // Letters typed as blocks, twice or half over one another, don't hide each other
    const isOver = (cover, char) => cover.order > char.painted && !(cover.glyph && char.isBlock);
    // Several that each let some of it through hide it together
    const coverAt = (char, [x, y]) => {
        const candidates = near(y);
        let [seen, top] = [1, null];
        for (let i = candidates.length - 1; i >= 0 && candidates[i].order > char.painted; i--) {
            if (!isOver(candidates[i], char) || !coversPoint(candidates[i], x, y)) continue;
            top = top || candidates[i];
            seen *= 1 - candidates[i].opacity;
            if (seen <= 1 - OPAQUE + 1e-6) return top;
        }
        return null;
    };
    const overIt = char => {
        const middle = coverAt(char, char.body[1]);
        if (!middle) return null;
        // All the way up its middle: a line through a word hides only a part. A dark bar drawn a
        // little too high or too low blacks out what is under it all the same.
        const [[x0, y0], , [x1, y1]] = char.body;
        const found = [0, 1, 2, 3, 4, 5, 6].filter(i => coverAt(char, [x0 + (x1 - x0) * i / 6, y0 + (y1 - y0) * i / 6])).length;
        const isBar = middle.color !== null && !middle.isThin && brightness(middle.color) <= DARK_BAR;
        if (found < (isBar ? 5 : 7)) return null;
        // And across it: a table's border can run down the middle of a letter
        if (pointsAcross(char, letterWidth(char) * 0.4, 5).filter(point => coverAt(char, point)).length < 3) return null;
        // What isn't a plain area has to be wider than the stroke of a signature, which can cover a
        // narrow letter whole and still leave the word readable
        const isPlain = !middle.contains && middle.clips.length === 0 && !isSeeThrough(middle);
        return isPlain || pointsAcross(char, char.size * 0.8, 21).filter(point => coverAt(char, point)).length >= 9 ? middle : null;
    };
    // The color a letter's ink stands on at a point, seen through what lets some of it through:
    // { color, cover }, the latest thing painted there or none on bare paper; null if it isn't known
    const groundAt = (char, [x, y]) => {
        const candidates = near(y);
        const layers = [];
        let isPicture = false;
        const blend = color => layers.reduceRight((under, { paint, opacity }) => blendColor(paint, opacity, under), color);
        let top = null;
        for (let i = candidates.length - 1; i >= 0; i--) {
            const cover = candidates[i];
            if (cover.order >= char.painted || (cover.glyph && char.isBlock) || !coversPoint(cover, x, y)) continue;
            let { paint, opacity } = cover;
            if (cover.image) {
                if (cover.sample === undefined) cover.sample = pictureSampler(cover.image);
                const seen = cover.sample ? cover.sample(x, y) : null;
                if (!seen) return null;
                isPicture = true;
                paint = `#${Math.round(seen[0]).toString(16).padStart(2, '0').repeat(3)}`;
                opacity *= seen[1] / 255;
            }
            if (!paint) return null;
            top = top || cover;
            layers.push({ paint, opacity });
            if (opacity >= OPAQUE) return { color: blend(paint), cover: top, order: cover.order, isPicture };
        }
        return { color: blend('#FFFFFF'), cover: top, order: -1, isPicture };
    };
    // Whether a picture is as dark as a letter all around it. In a scan, or beside a letterhead's emblem,
    // a dark spot under a part of a letter still leaves it readable.
    const isAllDark = (char, groundOf) => {
        const [[x0, y0], , [x1, y1]] = char.body;
        return Array.from({ length: 9 }, (_, i) => -0.5 + i * 0.35).every(up => {
            const middle = [x0 + (x1 - x0) * up, y0 + (y1 - y0) * up];
            const shifted = { body: [char.body[0], middle, char.body[2]] };
            return pointsAcross(shifted, letterWidth(char) / 2 + char.size * 0.1, 9).every(point => groundOf(point));
        });
    };
    // Letters typed in the color they stand on, or so transparent that they look so, are as unreadable as under it
    const underIt = char => {
        if (!char.solid || char.isBlock) return null;
        const isLight = brightness(char.solid) > DARK_BAR;
        const groundOf = point => {
            const ground = groundAt(char, point);
            if (!ground) return null;
            const isAlike = char.faint ? contrastOf(ground.color, blendColor(char.solid, char.alpha, ground.color)) < 1.1
                : isSameColor(ground.color, char.solid) && !(isLight && contrastOf(ground.color, char.solid) >= 1.1);
            if (!isAlike) return null;
            const isUnclear = unclear.some(box => box.order < char.painted && box.order > ground.order && isInBox(box, ...point));
            return isUnclear ? null : ground;
        };
        const middle = groundOf(char.body[1]);
        if (!middle) return null;
        const points = [char.body[0], char.body[2], ...pointsAcross(char, letterWidth(char) * 0.4, 5)];
        if (!points.every(point => groundOf(point))) return null;
        // It would be written darker than it is
        if (char.alpha < MIN_TEXT_OPACITY) return { image: null, ...middle.cover, color: null, glyph: null };
        // White on bare paper is white in the document too
        char.isBare = middle.cover === null;
        if (char.faint || (!isLight && middle.isPicture && !isAllDark(char, groundOf))) return null;
        return middle.cover && !middle.cover.isThin ? middle.cover : null;
    };
    return char => overIt(char) || underIt(char);
}

/**
 * Take the letters hidden by something painted over them later out of a page's letters. The page
 * doesn't show them, and whoever covered them (a name blacked out, a wrong amount painted white)
 * meant them not to be read.
 * @param {PdfPageInterpreter} interpreter - Its chars are changed; letters under a picture count
 *   as invisible, like the text layer of a scan
 * @returns {Array<{char: Object, cover: Object}>} The letters taken out, without spaces and without
 *   those that show all the same, as they are painted again on top
 */
function takeHiddenLetters(interpreter) {
    const { chars, covers, unclear, repeated } = interpreter;
    if (chars.length + repeated.length === 0) return [];
    const hidden = [];
    const coverOf = coverFinder(covers, unclear);
    // Text of a pattern is only quoted in a note, so what covers it leaves no bar in a line
    interpreter.repeated = repeated.map(own => own.filter(char => {
        const cover = coverOf(char);
        if (cover && char.text !== ' ') hidden.push({ char, cover: { ...cover, color: null, image: null } });
        return !cover;
    }));
    interpreter.chars = chars.filter(char => {
        const cover = coverOf(char);
        if (cover && char.text !== ' ') hidden.push({ char, cover });
        return !cover;
    });
    if (hidden.length === 0) return hidden;
    const place = (char, dx = 0, dy = 0) => `${char.text} ${Math.round(char.x0) + dx} ${Math.round(char.y) + dy}`;
    const shown = new Set(interpreter.chars.map(char => place(char)));
    const away = hidden.filter(({ char }) => ![-1, 0, 1].some(dx => [-1, 0, 1].some(dy => shown.has(place(char, dx, dy)))));
    interpreter.invisible += away.filter(({ cover }) => cover.image).length;
    return away;
}

// ---- Text and shapes on the page ---------------------------------------------------------------

/** Where a letter counts as standing: the middle of it, a little above its baseline */
const letterPoint = char => [(char.x0 + char.x1) / 2, char.y - char.size / 3];

/** A page's letters whose middle is in a box, without spaces */
function lettersInBox(page, box) {
    return page.chars.filter(char => char.text !== ' ' && isInBox(box, ...letterPoint(char)));
}

/** The baselines some letters stand on, those nearly level taken as one */
const rowsOf = letters => clusterPositions(letters.map(char => char.y), 3).length;

/** Letters near each other on one baseline, as pieces of text: { chars, x0, x1, y0, y1 } */
function textPieces(letters) {
    const pieces = [];
    for (const char of [...letters].sort((a, b) => Math.round(a.y / 2) - Math.round(b.y / 2) || a.x0 - b.x0)) {
        const piece = pieces[pieces.length - 1];
        const box = { x0: char.x0, y0: char.y - char.size * 0.75, x1: char.x1, y1: char.y + char.size * 0.2 };
        const last = piece && piece.chars[piece.chars.length - 1];
        // (one a hair higher, at the end of the line, comes before the line's first)
        if (last && Math.abs(last.y - char.y) < char.size * 0.3 && Math.abs(char.x0 - last.x1) < char.size) {
            piece.chars.push(char);
            Object.assign(piece, unionBoxes(piece, box));
        } else {
            pieces.push({ ...box, chars: [char] });
        }
    }
    return pieces;
}

/**
 * How much of the pictures on a page is writing or drawing of their own: the share of small squares
 * that hold a dark mark on something lighter, away from the page's edges and from the page's own
 * letters. A letterhead or a pale emblem behind typed text has next to none.
 * @returns {{dark: number, faint: number}} 0 to 1, faint with pale marks counted too; 1 if the pixels
 *   aren't known, so the picture is kept
 */
function ownDetail(page, images, box) {
    const samplers = images.map(image => ({ image, sample: pictureSampler(image) }));
    if (samplers.some(({ sample }) => !sample)) return { dark: 1, faint: 1 };
    const cell = Math.max(8, Math.max(page.width, page.height) / 70);
    const inner = intersectBoxes(box, { x0: page.width * 0.08, y0: page.height * 0.12, x1: page.width * 0.92, y1: page.height * 0.88 });
    const taken = new Set();
    for (const char of page.chars) {
        for (let x = Math.floor((char.x0 - 3) / cell); x <= Math.floor((char.x1 + 3) / cell); x++) {
            for (let y = Math.floor((char.y - char.size - 3) / cell); y <= Math.floor((char.y + char.size * 0.3 + 3) / cell); y++) taken.add(`${x} ${y}`);
        }
    }
    let [count, dark, faint] = [0, 0, 0];
    for (let x = Math.ceil(inner.x0 / cell); (x + 1) * cell <= inner.x1; x++) {
        for (let y = Math.ceil(inner.y0 / cell); (y + 1) * cell <= inner.y1; y++) {
            if (taken.has(`${x} ${y}`)) continue;
            count++;
            let [least, most] = [255, 0];
            for (let step = 0; step < 100; step++) {
                const [px, py] = [(x + (step % 10 + 0.5) / 10) * cell, (y + (Math.floor(step / 10) + 0.5) / 10) * cell];
                const { image, sample } = samplers.findLast(({ image }) => isInBox(image, px, py)) || {};
                const seen = sample ? sample(px, py) : null;
                const solid = seen ? seen[1] / 255 * image.alpha : 0;
                const value = seen ? seen[0] * solid + 255 * (1 - solid) : 255;
                [least, most] = [Math.min(least, value), Math.max(most, value)];
            }
            if (least <= DARK_INK && most - least >= 60) dark++;
            if (most - least >= 30) faint++;
        }
    }
    return { dark: dark / (count || 1), faint: faint / (count || 1) };
}

/** Whether a picture lies behind text that runs over it: painted first, with nothing dark in it */
function isBehindText(page, box) {
    const first = least(box.parts.map(part => part.order));
    const letters = lettersInBox(page, box).filter(char => char.painted > first);
    if (letters.length <= MAX_LABEL_LETTERS || rowsOf(letters) < 3) return false;
    // Lines of text that run through it, not labels written on it
    const across = textPieces(letters).filter(piece => piece.x1 - piece.x0 > boxWidth(box) * 0.5);
    return across.length >= 3 && box.parts.every(image => isPale(image));
}

/** Whether a picture has no dark mark to speak of, so text over it can be read */
function isPale(image) {
    const sample = pictureSampler(image);
    if (!sample) return false;
    let [count, dark] = [0, 0];
    for (let step = 0; step < 2500; step++) {
        const seen = sample(image.x0 + (step % 50 + 0.5) / 50 * boxWidth(image), image.y0 + (Math.floor(step / 50) + 0.5) / 50 * boxHeight(image));
        if (!seen) continue;
        count++;
        const solid = seen[1] / 255 * image.alpha;
        if (seen[0] * solid + 255 * (1 - solid) <= DARK_INK) dark++;
    }
    return count > 0 && dark / count < 0.01;
}

// ---- Check boxes -------------------------------------------------------------------------------

// Characters that are the mark in a check box, where one is typed into it
const TICKS = /^[✓✔√☑]$/;
const CROSSES = /^[xX×✕✖✗✘☒■●•*]$/;

/** Whether an outline goes around near the edges of its box, and whether it is round */
function edgeOutline({ outline }) {
    const box = boxAround(outline);
    const side = Math.min(boxWidth(box), boxHeight(box));
    // Between its points too: a zigzag has all its points at the edges
    const between = outline.flatMap(([ax, ay], i) => {
        const [bx, by] = outline[(i + 1) % outline.length];
        return [0, 0.25, 0.5, 0.75].map(part => [ax + (bx - ax) * part, ay + (by - ay) * part]);
    });
    const isAlong = between.every(([x, y]) => Math.min(x - box.x0, box.x1 - x, y - box.y0, box.y1 - y) <= side * 0.16);
    const reaches = [([x]) => x - box.x0, ([x]) => box.x1 - x, ([, y]) => y - box.y0, ([, y]) => box.y1 - y]
        .every(distance => outline.filter(point => distance(point) <= side * 0.06 + 0.3).length > 0);
    // How far it stays from the corners: a circle by 0.29 of the way to the middle
    const corner = least(outline.map(([x, y]) => Math.hypot(x - box.x0, y - box.y0))) / (Math.hypot(boxWidth(box), boxHeight(box)) / 2 || 1);
    return { isAlong: isAlong && reaches && outline.length > 3, isRound: corner > 0.24 };
}

/** Squares of a check box's size that four of a page's lines close */
function ruledSquares(rules) {
    const short = rules.filter(rule => rule.to - rule.from >= 4.5 && rule.to - rule.from <= MAX_CHECK_BOX);
    const across = short.filter(rule => rule.horizontal).sort((a, b) => a.at - b.at);
    const down = short.filter(rule => !rule.horizontal).sort((a, b) => a.at - b.at);
    const isNear = (a, b) => Math.abs(a - b) <= 1.6;
    // In units of how far the lines of one square can stand from each other
    const placeOf = (rule, i) => ({ x0: rule.from / 1.6, y0: rule.at / MAX_CHECK_BOX, rule, i });
    const beginningNear = nearbyBoxes(across.map(placeOf), 1);
    const downFrom = nearbyBoxes(down.map(rule => ({ x0: rule.at, y0: rule.from, rule })), 1.6);
    const squares = [];
    across.forEach((top, i) => {
        for (const { rule: bottom, i: k } of beginningNear(placeOf(top, i))) {
            if (k <= i || bottom.at - top.at > MAX_CHECK_BOX) continue;
            const [width, height] = [top.to - top.from, bottom.at - top.at];
            if (!isNear(top.from, bottom.from) || !isNear(top.to, bottom.to) || height < 4.5 || height < width * 0.5 || height > width * 1.33) continue;
            const sides = [top.from, top.to].map(x => downFrom({ x0: x, y0: top.at }).map(({ rule }) => rule)
                .find(rule => isNear(rule.at, x) && isNear(rule.from, top.at) && isNear(rule.to, bottom.at)));
            if (sides.every(Boolean)) squares.push({ x0: sides[0].at, y0: top.at, x1: sides[1].at, y1: bottom.at, isRound: false });
        }
    });
    return squares;
}

/**
 * What is painted at a point by some shapes, the latest first, allowing for thin lines
 * @returns {?string} A color, or null for bare paper
 */
function paintAt(shapes, x, y) {
    for (let i = shapes.length - 1; i >= 0; i--) {
        const { subpaths, evenOdd, width, fill, stroke } = shapes[i];
        if (!isInBox(growBox(shapes[i], width + 1), x, y)) continue;
        if (stroke && isOnOutline(subpaths, Math.max(width / 2, 0.45), x, y)) return stroke;
        if (fill && isInside(subpaths.map(({ outline }) => outline), evenOdd, x, y)) return fill;
    }
    return null;
}

/**
 * The mark inside a check box, seen on a grid of points
 * @returns {?string} 'empty', 'tick' or 'cross', or null for a box filled all over, which is no
 *   check box but a bullet
 */
function markIn(square, shapes) {
    const side = Math.max(boxWidth(square), boxHeight(square));
    const at = (across, down) => {
        const color = paintAt(shapes, square.x0 + boxWidth(square) * across, square.y0 + boxHeight(square) * down);
        return color !== null && brightness(color) < DARK_FILL;
    };
    // Clear of the outline, however thick: as far in as a line along the side is dark all along
    const isLine = distance => [0.3, 0.4, 0.5, 0.6, 0.7].every(along => at(...distance(along)));
    const border = toPoint => {
        let depth = 0;
        for (let step = 0; step <= 0.3; step += 0.25 / side) if (isLine(along => toPoint(step, along))) depth = step;
        return Math.max(square.isRound ? 0.26 : 0.12, 1.6 / side, depth + 0.8 / side);
    };
    const [left, right, top, bottom] = [(step, along) => [step, along], (step, along) => [1 - step, along],
        (step, along) => [along, step], (step, along) => [along, 1 - step]].map(border);
    const count = 14;
    const steps = Array.from({ length: count }, (_, i) => i / (count - 1));
    const dark = steps.map(down => steps.map(across => at(left + (1 - left - right) * across, top + (1 - top - bottom) * down)));
    const share = sum(dark.map(row => row.filter(Boolean).length)) / (count * count);
    if (share > 0.97) {
        // Filled to its edges, or a smaller square inside it
        const gap = [0.1, 0.13, 0.16].some(near => [[near, 0.5], [1 - near, 0.5], [0.5, near], [0.5, 1 - near]].filter(point => !at(...point)).length >= 3);
        return gap ? 'cross' : null;
    }
    if (share < 0.03) return 'empty';
    // White on a dark square, as browsers draw theirs
    const isMark = share > 0.55 ? (x, y) => !dark[y][x] : (x, y) => dark[y][x];
    const third = Math.floor(count / 3);
    const has = (fromX, fromY) => {
        for (let x = fromX; x < fromX + third; x++) for (let y = fromY; y < fromY + third; y++) if (isMark(x, y)) return true;
        return false;
    };
    const far = count - third;
    return [[0, 0], [far, 0], [0, far], [far, far]].every(([x, y]) => has(x, y)) ? 'cross' : 'tick';
}

/**
 * A letter standing for something drawn: a check box, a bar over a name, a small picture in a line
 * @param {Object} page - Numbers it after its own letters, never next to one: see `order`
 * @param {Object} letter - text, x0, x1, y, size, font, and what differs from an ordinary letter
 */
function markLetter(page, letter) {
    page.marks = (page.marks || 0) + 1;
    return {
        unread: false, angle: 0, exactAngle: 0, show: -page.marks, spaced: 0, tracking: 0, order: 1e9 + page.marks * 2, painted: Infinity,
        isMark: true, bold: false, italic: false, faint: false, color: null, solid: null, ...letter
    };
}

/**
 * The text boxes some forms have as check boxes, larger than a line of text: empty or with a mark,
 * two or more of a size, each right before its label. A cell of a table shares its edges with others.
 */
function largeCheckBoxes(page) {
    const found = page.shapes.filter(shape => {
        const [width, height] = [boxWidth(shape), boxHeight(shape)];
        if (Math.max(width, height) <= MAX_CHECK_BOX || width > 30 || height > 24 || height < 10 || width > height * 1.5 || height > width * 1.5) return false;
        const outline = edgeOutline(shape.subpaths[0]);
        if (!outline.isAlong || outline.isRound || lettersInBox(page, shape).length > 1) return false;
        const [x, y] = boxCenter(shape);
        const isLabelled = page.chars.some(char => char.text !== ' ' && y > char.y - char.size && y < char.y + char.size * 0.25 && char.x0 > x && char.x0 >= shape.x1 - 1 && char.x0 - shape.x1 < char.size * 1.5);
        const isShared = (at, from, to, horizontal) => page.rules.some(rule => rule.order !== shape.order && rule.horizontal === horizontal && Math.abs(rule.at - at) <= 1 && rule.from < to - 1 && rule.to > from + 1);
        const shared = [isShared(shape.x0, shape.y0, shape.y1, false), isShared(shape.x1, shape.y0, shape.y1, false), isShared(shape.y0, shape.x0, shape.x1, true), isShared(shape.y1, shape.x0, shape.x1, true)];
        return isLabelled && shared.filter(Boolean).length < 2;
    });
    const isAlike = (a, b) => Math.abs(boxWidth(a) - boxWidth(b)) <= 1 && Math.abs(boxHeight(a) - boxHeight(b)) <= 1;
    return found.filter(shape => found.some(other => !boxesTouch(other, shape, 2) && isAlike(other, shape)));
}

/**
 * Take the check boxes and round choice buttons drawn as shapes off a page, and put characters for
 * them among its letters: ☐, ☑ or ☒, ○ or ◉. Squares side by side are boxes for digits, and
 * a square with another letter in it isn't one.
 */
function takeCheckBoxes(page) {
    const large = largeCheckBoxes(page);
    const drawn = page.shapes.filter(shape => {
        const [width, height] = [boxWidth(shape), boxHeight(shape)];
        return large.includes(shape) || Math.min(width, height) >= 4.5 && Math.max(width, height) <= MAX_CHECK_BOX && width < height * 1.33 && height < width * 1.33;
    }).map(shape => ({ shape, ...edgeOutline(shape.subpaths[0]) })).filter(({ isAlong }) => isAlong)
        .map(({ shape, isRound }) => ({ x0: shape.x0, y0: shape.y0, x1: shape.x1, y1: shape.y1, isRound }));
    const squares = [];
    // The outermost of those inside one another
    for (const square of [...ruledSquares(page.rules), ...drawn].sort((a, b) => boxArea(b) - boxArea(a))) {
        const isInside = squares.some(other => isInBox(growBox(other, 0.5), ...boxCenter(square)) && boxArea(square) <= boxArea(other) * 1.05);
        if (!isInside) squares.push(square);
    }
    const isAlone = square => !squares.some(other => other !== square && boxesTouch(growBox(square, -0.5), growBox(other, -0.5), 2.2));
    const letters = page.chars.filter(char => char.text !== ' ');
    for (const square of squares.filter(isAlone)) {
        const inside = lettersInBox(page, square);
        const typed = inside.length === 1 ? inside[0].text : '';
        if (inside.length > 1 || (typed && !TICKS.test(typed) && !CROSSES.test(typed))) continue;
        if (page.images.some(image => isInBox(square, ...boxCenter(image)))) continue;
        const around = growBox(square, 1.5);
        const isPart = box => box.x0 >= around.x0 - boxWidth(square) * 0.3 && box.x1 <= around.x1 + boxWidth(square) * 0.3 &&
            box.y0 >= around.y0 - boxHeight(square) * 0.3 && box.y1 <= around.y1 + boxHeight(square) * 0.3 && isInBox(square, ...boxCenter(box));
        // Part of a larger drawing
        if (page.drawings.some(drawing => !isPart(drawing) && boxesTouch(drawing, square, 2) && !edgeOutline(drawing).isAlong)) continue;
        const parts = page.shapes.filter(shape => isPart(shape));
        // An O among the letters of a name drawn as shapes
        const [side, middle] = [boxWidth(square), boxCenter(square)[1]];
        if (page.shapes.some(shape => !isPart(shape) && boxHeight(shape) > side * 0.4 && boxWidth(shape) > side * 0.15 && shape.y0 < middle && shape.y1 > middle &&
            !boxesTouch(shape, square) && boxesTouch(shape, square, side * 0.9) && brightness(shape.fill || shape.stroke) < DARK_FILL &&
            !squares.some(other => isInBox(growBox(other, 1), ...boxCenter(shape))))) continue;
        if (!typed && parts.length > 0 && parts.every(({ fill, stroke }) => brightness(fill || stroke) > 245)) continue;
        const mark = typed ? (TICKS.test(typed) ? 'tick' : 'cross') : markIn(square, parts);
        if (mark === null) continue;

        const text = square.isRound ? (mark === 'empty' ? '○' : '◉') : { empty: '☐', tick: '☑', cross: '☒' }[mark];
        // On the baseline of the text beside it, else standing by itself
        const [, y] = boxCenter(square);
        const beside = letters.filter(char => y > char.y - char.size && y < char.y + char.size * 0.25 && !inside.includes(char))
            .sort((a, b) => Math.abs(a.x0 - square.x1) - Math.abs(b.x0 - square.x1))[0];
        const size = beside ? beside.size : boxHeight(square) * 1.1;
        page.chars = page.chars.filter(char => !inside.includes(char));
        page.chars.push(markLetter(page, {
            text, x0: square.x0, x1: square.x1, y: beside ? beside.y : square.y1 - size * 0.1, size,
            font: { id: 'mark', family: beside ? beside.font.family : 'Times New Roman', known: true }
        }));
        const isUsed = box => isInBox(around, ...boxCenter(box)) && isPart(box);
        page.rules = page.rules.filter(rule => {
            const box = ruleBox(rule);
            return !(box.x0 >= around.x0 && box.x1 <= around.x1 && box.y0 >= around.y0 && box.y1 <= around.y1);
        });
        page.fills = page.fills.filter(fill => !isUsed(fill));
        page.drawings = page.drawings.filter(drawing => !isUsed(drawing));
    }
}

/** Take pictures as thin as a line for what they are: a dark one is a line, whose parts are its pixels */
function takeThinPictures(page) {
    page.images = page.images.filter(image => {
        if (boxHeight(image) > 3 || boxWidth(image) < 20) return true;
        const sample = pictureSampler(image);
        const y = (image.y0 + image.y1) / 2;
        const seen = sample ? [0.1, 0.3, 0.5, 0.7, 0.9].map(part => sample(image.x0 + boxWidth(image) * part, y)) : [];
        if (seen.length === 0 || !seen.every(value => value && value[0] < DARK_FILL && value[1] * image.alpha > 128)) return true;
        const shade = Math.round(median(seen.map(([value]) => value))).toString(16).padStart(2, '0').toUpperCase();
        page.rules.push({
            horizontal: true, at: y, from: image.x0, to: image.x1, thickness: Math.max(boxHeight(image), 0.25), color: `#${shade.repeat(3)}`,
            isArea: true, isDotted: false, order: image.order, path: ''
        });
        return false;
    });
}

/**
 * Take the bullets of lists drawn as small shapes, as browsers do, off a page, and put characters
 * for them among its letters: a dot, a ring, a square or a dash alone before the first word of a
 * line, at the height of its small letters
 */
function takeBullets(page) {
    const isSize = box => boxWidth(box) >= 1.8 && boxWidth(box) <= 8 && boxHeight(box) <= 8;
    const drawn = page.shapes.filter(shape => isSize(shape) && shape.subpaths.length <= 2 && brightness(shape.fill || shape.stroke) < DARK_FILL);
    if (drawn.length === 0 || drawn.length > 2000) return;
    const rows = new LetterRows(page.chars);
    const used = [];
    for (const shape of drawn) {
        const [x, y] = boxCenter(shape);
        const [width, height] = [boxWidth(shape), boxHeight(shape)];
        const isDash = height < 1.5 && width > height * 3;
        if (!isDash && (height < 1.8 || Math.abs(width - height) > Math.max(0.8, width * 0.2))) continue;
        const line = rows.between(y, y + 16).filter(char => char.y - y > char.size * 0.12 && char.y - y < char.size * 0.5);
        const next = line.filter(char => char.x0 > shape.x1).reduce((a, b) => (a && a.x0 <= b.x0 ? a : b), null);
        if (!next || next.x0 - shape.x1 > next.size * 2.5 || next.x0 - shape.x1 < next.size * 0.12 || Math.max(width, height) > next.size * 0.62) continue;
        // Text before it on the line, but for that of another cell, makes it a mark in a sentence
        const before = line.filter(char => char.x0 < shape.x1);
        const start = Math.max(-Infinity, ...page.rules.filter(rule => !rule.horizontal && rule.at < shape.x0 && rule.from < y && rule.to > y).map(rule => rule.at));
        if (before.some(char => char.x1 > start && shape.x0 - char.x1 < next.size * 3)) continue;
        // Pieces of a line, and letters drawn as shapes, stand next to each other
        if (page.shapes.some(other => other !== shape && other.order !== shape.order && boxesTouch(other, shape, next.size * 0.6) && Math.abs(boxCenter(other)[1] - y) < next.size)) continue;
        const { isRound } = edgeOutline(shape.subpaths[0]);
        const text = isDash ? '–' : { true: { true: '•', false: '○' }, false: { true: '▪', false: '□' } }[Boolean(isRound)][Boolean(shape.fill)];
        page.chars.push(markLetter(page, { text, x0: shape.x0, x1: shape.x1, y: next.y, size: next.size, font: { ...next.font, id: 'mark', known: true, symbol: false }, color: next.color, solid: next.solid }));
        used.push(shape);
    }
    if (used.length === 0) return;
    // All it is drawn as, but not a table's lines painted in the same step
    const isLeft = (box, { order }) => !used.some(shape => shape.order === order && isWithin(box, growBox(shape, 0.5)));
    page.rules = page.rules.filter(rule => isLeft(ruleBox(rule), rule));
    for (const name of ['fills', 'drawings']) page[name] = page[name].filter(item => isLeft(item, item));
}

// ---- Drawings, charts and codes ----------------------------------------------------------------

/**
 * Put together the shading of table cells that Word paints in pieces: a strip at the left and at the
 * right, as wide as the cell's margins, right after each other, an area for each line of text
 * between them, and one above and below. Each piece alone could pass for a line, a drawing or a bar
 * over a name. Thin strips are among the page's lines.
 */
function joinShading(page) {
    const pieces = [...page.fills.filter(fill => !fill.isClear && !page.bars.has(fill.order)),
        ...page.rules.filter(rule => rule.isArea).map(rule => ({ rule, color: rule.color, order: rule.order, path: rule.path, ...thickenRule(rule) }))].sort((a, b) => a.order - b.order);
    const isAt = (a, b) => Math.abs(a - b) <= 0.4;
    const isLevel = (a, b) => isAt(a.y0, b.y0) && isAt(a.y1, b.y1);
    const isAbove = (a, b) => isAt(a.x0, b.x0) && isAt(a.x1, b.x1) && isAt(a.y1, b.y0);
    const used = new Map(); // Each piece used, and the cell's whole area for its first
    for (let i = 0; i + 2 < pieces.length; i++) {
        const [start, end] = [pieces[i], pieces[i + 1]];
        if (used.has(start) || start.color !== end.color || !isLevel(start, end) || start.x1 >= end.x0) continue;
        const own = [start, end];
        let reach = start.y0;
        for (let k = i + 2; k < pieces.length && !isAt(reach, start.y1); k++) {
            const line = pieces[k];
            // (The one below comes before the lines)
            if (line.color === start.color && isAt(line.x0, start.x1) && isAt(line.x1, end.x0) && isAt(line.y0, reach)) {
                own.push(line);
                reach = line.y1;
            } else if (k > i + 2) {
                break;
            }
        }
        if (!isAt(reach, start.y1)) continue;
        const cell = { x0: start.x0, x1: end.x1, y0: start.y0, y1: start.y1 };
        const [before, after] = [pieces[i - 1], pieces[i + 2]];
        if (before && !used.has(before) && before.color === start.color && isAbove(before, cell)) {
            own.unshift(before);
            cell.y0 = before.y0;
        }
        if (after.color === start.color && isAbove(cell, after)) {
            own.push(after);
            cell.y1 = after.y1;
        }
        for (const piece of own) used.set(piece, null);
        used.set(own[0], { ...cell, color: start.color, order: own[0].order, path: own[0].path, isClear: false, isCell: true });
    }
    if (used.size === 0) return;
    const rules = new Set([...used.keys()].map(({ rule }) => rule));
    page.rules = page.rules.filter(rule => !rules.has(rule));
    page.fills = [...page.fills.filter(fill => !used.has(fill)), ...[...used.values()].filter(Boolean)].sort((a, b) => a.order - b.order);
}

/** Whether a dark filled area is the shading of one of the squares of a table's grid, or more */
function isCellShading(tables, fill) {
    const [x, y] = boxCenter(fill);
    return tables.some(({ xs, ys }) => {
        const [column, row] = [xs.findIndex((at, i) => x >= at && x <= xs[i + 1]), ys.findIndex((at, i) => y >= at && y <= ys[i + 1])];
        if (column < 0 || row < 0) return false;
        const cell = { x0: xs[column], x1: xs[column + 1], y0: ys[row], y1: ys[row + 1] };
        return boxArea(intersectBoxes(cell, fill)) > boxArea(cell) * 0.5;
    });
}

/**
 * Bar codes and square codes, drawn as many small dark areas close together that no text stands
 * among. A table's lines, drawn as areas too, leave most of its box empty.
 * @returns {Array<Object>} Their boxes, with `parts`
 */
function findCodes(page) {
    const isDark = item => brightness(item.color) < 130;
    const areas = [...page.fills.filter(isDark), ...page.rules.filter(rule => rule.isArea && isDark(rule)).map(rule => (
        { rule, ...thickenRule(rule) }))].filter(area => Math.min(boxWidth(area), boxHeight(area)) < 40);
    if (areas.length < 12) return [];
    return mergeTouchingBoxes(areas, 5).filter(box => box.parts.length >= 12 && Math.min(boxWidth(box), boxHeight(box)) >= 10 &&
        Math.max(boxWidth(box), boxHeight(box)) <= 300 && lettersInBox(page, box).length === 0 &&
        sum(box.parts.map(boxArea)) > boxArea(box) * 0.22 && most(box.parts.map(boxArea)) < boxArea(box) * 0.25);
}

/** The area a line drawn as a thin area covers */
function thickenRule(rule) {
    const { x0, y0, x1, y1 } = ruleBox(rule);
    const half = rule.thickness / 2;
    return rule.horizontal ? { x0, x1, y0: y0 - half, y1: y1 + half } : { x0: x0 - half, x1: x1 + half, y0, y1 };
}

/** Whether a line drawn by hand or by a pen runs through some letters */
function crossesLetters({ outline, closed }, letters) {
    return letters.some(char => {
        const box = { x0: char.x0, x1: char.x1, y0: char.y - char.size * 0.6, y1: char.y };
        return outline.some(([ax, ay], i) => {
            const next = outline[i + 1] || (closed ? outline[0] : null);
            if (!next || Math.min(ax, next[0]) > box.x1 || Math.max(ax, next[0]) < box.x0 ||
                Math.min(ay, next[1]) > box.y1 || Math.max(ay, next[1]) < box.y0) return false;
            for (let step = 0; step <= 12; step++) {
                if (isInBox(box, ax + (next[0] - ax) * step / 12, ay + (next[1] - ay) * step / 12)) return true;
            }
            return false;
        });
    });
}

/**
 * Whether the text in a drawing's box is labels of its own: short, and not part of lines that go on
 * outside it
 */
function areLabels(page, box, letters) {
    if (letters.length > MAX_LABEL_LETTERS) return false;
    const own = new Set(letters);
    const near = lettersInBox(page, { x0: box.x0 - 60, y0: box.y0 - 2, x1: box.x1 + 60, y1: box.y1 + 2 });
    return textPieces(near).every(piece => {
        const inside = piece.chars.filter(char => own.has(char)).length;
        return inside === 0 || (inside === piece.chars.length && inside <= 30);
    });
}

/**
 * What a drawing with letters in its box is
 * @param {Object} box - From mergeTouchingBoxes, over drawings
 * @returns {string} 'ink': a signature or a stamp's strokes over the text, kept without it;
 *   'figure': a chart or a stamp, kept with its labels; 'behind': a background or a frame
 */
function kindOfDrawing(page, box, letters) {
    const strokes = box.parts.filter(part => !part.fills);
    const fills = box.parts.filter(part => part.fills);
    const labels = areLabels(page, box, letters);
    const isRing = part => {
        const { isAlong, isRound } = edgeOutline(part);
        return isAlong && isRound && Math.min(boxWidth(part), boxHeight(part)) > 25;
    };
    // Wedges and other areas in several colors, not one shape with its text on it
    const isColored = new Set(fills.map(part => part.color)).size > 1 && boxWidth(box) < boxHeight(box) * 4;
    if (labels && letters.length <= MAX_LABEL_LETTERS && (strokes.some(isRing) || isColored)) return 'figure';
    const isDark = part => part.color === null || brightness(part.color) < DARK_FILL;
    const lines = strokes.filter(part => isDark(part) && !edgeOutline(part).isAlong);
    if (lines.length > 0 && lines.length >= fills.length && (crossesLettersAny(lines, letters) || lines.length === box.parts.length)) return 'ink';
    // Painted over the text, and yet it shows
    const last = most(letters.map(char => (char.isMark ? 0 : char.painted)));
    if (fills.some(part => part.order > last && isDark(part) && !edgeOutline(part).isAlong)) return 'ink';
    return 'behind';
}

/** Whether a drawing stands on a chart's axes: a line across and one down that aren't a table's */
function hasAxes(page, box, tables) {
    const axes = page.rules.filter(rule => rule.to - rule.from > 20 && rule.to - rule.from < Math.max(boxWidth(box), boxHeight(box)) * 2 &&
        boxesTouch(ruleBox(rule), box, 12) && !tables.some(table => table.rules.has(rule)));
    return axes.some(rule => rule.horizontal && axes.some(other => !other.horizontal && boxesTouch(ruleBox(rule), ruleBox(other), 3)));
}

const crossesLettersAny = (parts, letters) => parts.some(part => crossesLetters(part, letters));

/** A chart's box grown over its axes and the short labels next to it */
function growChart(page, box) {
    let grown = { x0: box.x0, y0: box.y0, x1: box.x1, y1: box.y1 };
    const reach = Math.max(boxWidth(box), boxHeight(box)) * 2;
    // Twice: an axis can stand clear of the chart and touch only the other axis
    for (let pass = 0; pass < 2; pass++) {
        grown = [grown, ...page.rules.filter(rule => rule.to - rule.from < reach).map(ruleBox).filter(rule => boxesTouch(rule, grown, 6))].reduce(unionBoxes);
    }
    const near = textPieces(lettersInBox(page, growBox(grown, 60)));
    const labels = near.filter(piece => piece.chars.length <= 12 && boxesTouch(piece, grown, 14) &&
        ((piece.x0 > grown.x0 - 20 && piece.x1 < grown.x1 + 20) || (piece.y0 > grown.y0 - 10 && piece.y1 < grown.y1 + 10)));
    return growBox([grown, ...labels].reduce(unionBoxes), 1);
}

/** Whether a small drawing can be a letter or a digit, or a few joined: dark filled shapes higher than a comma or a dot */
const isDrawnLetter = box => boxHeight(box) >= 3.5 && boxHeight(box) <= MAX_DRAWN_LETTER && boxWidth(box) >= 1.5 && boxWidth(box) <= boxHeight(box) * 1.6 * (box.letters || 1) &&
    box.parts.every(part => part.fills && part.color && brightness(part.color) < DARK_FILL);

/** Whether a drawing stands on the line another one does: as high up as its letters, or a part of them */
const isOnLineOf = (box, other) => Math.min(box.y1, other.y1) - Math.max(box.y0, other.y0) >= Math.min(boxHeight(box), boxHeight(other)) * 0.7;

/**
 * The line of the page's text a drawing the size of a letter stands on, as a letter of it would, which
 * can also reach below it: "ş"
 * @returns {?number} Its baseline, or null
 */
function lineUnder(page, box) {
    const level = page.chars.filter(({ text, isMark, y, size }) => text !== ' ' && !isMark && box.y1 - y >= -size * 0.15 && box.y1 - y <= size * 0.3 &&
        y - box.y0 >= size * 0.3 && boxHeight(box) >= size * 0.35 && boxHeight(box) <= size);
    // Further out than any of the page's text is a page's ornament, level with a line by chance
    const reach = level.length > 0 ? level[0].size * 3 : 0;
    const isWithinText = page.chars.some(({ x0 }) => x0 - reach < box.x1) && page.chars.some(({ x1 }) => x1 + reach > box.x0);
    return level.length > 0 && isWithinText ? level[0].y : null;
}

/**
 * Join letters drawn as shapes to the lines they make: words a space apart, and the digits, commas and
 * short words between them
 * @param {Array<Object>} boxes - Drawings, from mergeTouchingBoxes
 * @returns {Array<Object>} The same, with those of one line as one
 */
function joinDrawnLetters(page, boxes) {
    // A plain area can be an I or an E, if it isn't wide
    const isPart = box => boxHeight(box) <= MAX_DRAWN_LETTER && (boxWidth(box) <= boxHeight(box) * 1.2 || box.parts.some(part => part.points.length > 0)) &&
        box.parts.every(part => part.fills && part.color && brightness(part.color) < DARK_FILL) && lettersInBox(page, box).length === 0;
    // (A map's thousands of shapes are no lines of text)
    const letters = boxes.length > 5000 ? [] : boxes.filter(isPart);
    if (letters.length === 0) return boxes;
    const used = new Set(letters);
    // An l, an E or a dash is made of straight sides, and so among the page's lines and areas
    const isDark = color => brightness(color) < DARK_FILL;
    let straight = [...page.rules.filter(rule => rule.isArea && rule.to - rule.from <= (rule.horizontal ? 8 : MAX_DRAWN_LETTER) && isDark(rule.color)).map(thickenRule),
        ...page.fills.filter(fill => boxHeight(fill) <= MAX_DRAWN_LETTER && boxWidth(fill) <= boxHeight(fill) * 1.2 && isDark(fill.color) && !letters.some(box => isWithin(fill, box)))
    ].filter(box => lettersInBox(page, box).length === 0);
    if (straight.length > 1000) straight = [];
    // Those beside a letter as high as it, or between two, and then those beside these: "ll"
    const near = [];
    const isBeside = (box, letter) => boxHeight(letter) >= 2 && box.y0 >= letter.y0 - boxHeight(letter) * 0.6 && box.y1 <= letter.y1 + boxHeight(letter) * 0.3 &&
        boxesTouch({ ...box, y0: letter.y0, y1: letter.y1 }, letter, boxHeight(letter) * 0.8);
    for (let from = letters, tries = 0; from.length > 0 && tries < 4; tries++) {
        const next = straight.filter(box => from.some(letter => isBeside(box, letter)));
        straight = straight.filter(box => !next.includes(box));
        // As far as the letter's own, which a dash is much lower than
        near.push(...next.map(box => ({ ...box, reach: most(from.filter(letter => isBeside(box, letter)).map(boxHeight)) })));
        from = next;
    }
    // As far to each side as half a space of its size reaches
    const reach = box => {
        const far = (box.reach || boxHeight(box)) * 0.4;
        return { box, x0: box.x0 - far, x1: box.x1 + far, y0: box.y0, y1: box.y1 };
    };
    const joined = mergeTouchingBoxes([...letters, ...near].map(reach), 0).flatMap(({ parts }) => {
        const all = parts.map(({ box }) => box);
        const own = all.filter(box => used.has(box));
        if (own.length === 0) return [];
        const whole = all.reduce(unionBoxes);
        if (boxHeight(whole) > MAX_DRAWN_LETTER || lettersInBox(page, whole).length > 0) return own;
        return [{ ...whole, dpi: 0, parts: own.flatMap(box => box.parts), letters: own.reduce((count, box) => count + box.parts.length, 0) }];
    });
    return [...boxes.filter(box => !used.has(box)), ...joined];
}

/** Join drawings close together, with nothing written between them: the letters of a name drawn as shapes */
function joinDrawings(page, boxes) {
    const small = boxes.filter(box => boxHeight(box) <= 40);
    if (small.length < 6) return boxes;
    const joined = mergeTouchingBoxes(small, 14);
    // One under the other in lines of text, each belongs to its own line
    const areInLines = parts => {
        const lines = parts.map(part => lineUnder(page, part)).filter(y => y !== null);
        return lines.length > parts.length / 2 && most(lines) - least(lines) > 3;
    };
    return [...boxes.filter(box => !small.includes(box)),
        ...joined.flatMap(box => (box.parts.length > 1 && lettersInBox(page, box).length === 0 && !areInLines(box.parts) ? [box] : box.parts))];
}

/** Whether a box is as thin as a line: many dots or dashes in one are a dotted line, not a picture */
const isStrip = box => Math.min(boxWidth(box), boxHeight(box)) < 8 && Math.max(boxWidth(box), boxHeight(box)) > Math.min(boxWidth(box), boxHeight(box)) * 8;

/** Whether a drawing goes around text rather than through it: a frame, or a shape text stands on */
const isFrame = drawing => {
    const { isAlong, isRound } = edgeOutline(drawing);
    return isAlong && !isRound;
};

/**
 * The lines of a drawing, from its own corner, to tell whether another is the same one drawn a
 * hair larger or elsewhere
 * @returns {?Array<number>} null for a picture made of pixels, or a very detailed one
 */
function outlinesOf(box) {
    const parts = box.parts || [];
    const points = parts.flatMap(({ outline = [] }) => outline);
    if (points.length === 0 || points.length > 5000) return null;
    const [x, y] = [least(points.map(point => point[0])), least(points.map(point => point[1]))];
    return points.flatMap(([px, py]) => [px - x, py - y]);
}

/** Whether two pictures on different pages are one: the same pixels, or the same lines */
function isSamePicture(a, b) {
    if (a.data === b.data) return true;
    return Boolean(a.outlines && b.outlines) && a.outlines.length === b.outlines.length && a.outlines.every((value, i) => Math.abs(value - b.outlines[i]) < 0.75);
}
