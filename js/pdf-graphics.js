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
// The most contrast with white of a color that can hardly be made out on it, whatever its hue
const PALE_CONTRAST = 1.04;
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

/**
 * Join the strips and tiles one picture is cut into, but not pictures that only stand close, as in the
 * rows of a table that are as high as the photos in them: those have the table's line between them, are the
 * same picture twice, or don't go on in each other
 * @returns {Array<Object>} See mergeTouchingBoxes
 */
function joinPictures(page) {
    const { images, rules } = page;
    const uses = new Map();
    for (const { id } of images) uses.set(id, (uses.get(id) || 0) + 1);
    const areApart = (a, b) => {
        const isStacked = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
        const [start, end, near, far] = isStacked ? ['x0', 'x1', 'y0', 'y1'] : ['y0', 'y1', 'x0', 'x1'];
        const [first, second] = a[near] <= b[near] ? [a, b] : [b, a];
        const [from, to] = [Math.max(a[start], b[start]), Math.min(a[end], b[end])];
        const gap = second[near] - first[far];
        // Two that meet at a corner only are joined through those beside them, if at all
        if (to - from <= 0) return true;
        if (gap < -0.5 || to - from < MIN_PICTURE_SIDE) return false;
        // A line under both shows only in a gap between them
        const between = rules.filter(rule => rule.horizontal === isStacked && rule.at > first[far] - 1 && rule.at < second[near] + 1 &&
            (gap > 0.1 || rule.order > Math.max(a.order, b.order)));
        if (coveredLength(between, from, to) > (to - from) * 0.7) return true;
        // Strips are cut much wider than high, or the other way around
        const isWhole = image => Math.min(boxWidth(image), boxHeight(image)) >= 40 && (image[end] - image[start]) < (image[far] - image[near]) * 4;
        // As wide as the page only a scan is, whatever its bands show where they meet
        if (gap < 0.02 || !isWhole(a) || !isWhole(b) || to - from > (isStacked ? page.width : page.height) * 0.85) return false;
        if (a.id !== null && a.id === b.id) return uses.get(a.id) < 12;
        const samples = [first, second].map(pictureSampler);
        if (!samples.every(Boolean)) return false;
        /** How much two lines along the seam differ, each a distance into one of the pictures */
        const differenceOf = (one, other) => sum(Array.from({ length: 40 }, (_, i) => {
            const along = from + (to - from) * (i + 0.5) / 40;
            const [before, after] = [one, other].map(([sample, at]) => (isStacked ? sample(along, at) : sample(at, along)));
            return before && after ? Math.abs(before[0] - after[0]) : 0;
        })) / 40;
        const [above, below] = [first[far], second[near]];
        const seam = differenceOf([samples[0], above - 0.4], [samples[1], below + 0.4]);
        // More than one picture differs from a line of its pixels to the next itself, as a photo of leaves does
        const [stepAbove, stepBelow] = [first, second].map(image => Math.max(0.8, (image[far] - image[near]) / (isStacked ? image.pixels.height : image.pixels.width)));
        const usual = Math.max(differenceOf([samples[0], above - 0.4 - stepAbove], [samples[0], above - 0.4]), differenceOf([samples[1], below + 0.4], [samples[1], below + 0.4 + stepBelow]));
        return seam > 25 && seam > usual * 1.5;
    };
    return mergeTouchingBoxes(images, 1, areApart);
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

/** Whether two colors are so much alike that text in one on the other may not be seen, though they aren't the same */
const isNearlyLost = (a, b) => contrastOf(a, b) < 1.1 && [1, 3, 5].every(i => Math.abs(parseInt(a.substring(i, i + 2), 16) - parseInt(b.substring(i, i + 2), 16)) <= 48);

/** Whether text in a color can hardly be read on white, though its hue tells it apart: a pale yellow */
const isLostOnWhite = (color, ground) => contrastOf(ground, '#FFFFFF') < 1.1 && contrastOf(color, ground) <= PALE_CONTRAST;

// What the blend modes that work on red, green and blue by themselves make of ink over a ground, 0 to 1 each
const BLEND_MODES = {
    multiply: (ink, ground) => ink * ground, screen: (ink, ground) => ink + ground - ink * ground,
    darken: Math.min, lighten: Math.max, difference: (ink, ground) => Math.abs(ink - ground), exclusion: (ink, ground) => ink + ground - 2 * ink * ground,
    overlay: (ink, ground) => (ground <= 0.5 ? 2 * ink * ground : 1 - 2 * (1 - ink) * (1 - ground)),
    'hard-light': (ink, ground) => (ink <= 0.5 ? 2 * ink * ground : 1 - 2 * (1 - ink) * (1 - ground)),
    'color-burn': (ink, ground) => (ground >= 1 ? 1 : ink <= 0 ? 0 : 1 - Math.min(1, (1 - ground) / ink)),
    'color-dodge': (ink, ground) => (ground <= 0 ? 0 : ink >= 1 ? 1 : Math.min(1, ground / (1 - ink)))
};

/** The color ink has on a ground through some blend modes; null if one of them isn't known */
function mixInk(color, modes, ground) {
    const channels = value => [1, 3, 5].map(i => parseInt(value.substring(i, i + 2), 16) / 255);
    if (!modes.every(mode => BLEND_MODES[mode])) return null;
    const under = channels(ground);
    const mixed = modes.reduce((ink, mode) => ink.map((value, i) => BLEND_MODES[mode](value, under[i])), channels(color));
    return `#${mixed.map(value => Math.round(value * 255).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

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
        const covered = [0, 1, 2, 3, 4, 5, 6].map(i => Boolean(coverAt(char, [x0 + (x1 - x0) * i / 6, y0 + (y1 - y0) * i / 6])));
        const found = covered.filter(Boolean).length;
        const across = pointsAcross(char, letterWidth(char) * 0.4, 5).filter(point => coverAt(char, point)).length;
        if (found < 7) {
            const isArea = middle.color !== null && !middle.isThin;
            // Under a pale area as well where only the letters' feet show. Where their upper half does, as
            // when the next line's background reaches up over them, they can be read.
            const top = [x0 + (x1 - x0) * 1.5, y0 + (y1 - y0) * 1.5]; // As high up as capitals reach, nearly
            const isOnFeet = covered.indexOf(true) <= 2 && !covered.slice(covered.indexOf(true)).includes(false) && across === 5 && Boolean(coverAt(char, top));
            if (!isArea || !(brightness(middle.color) <= DARK_BAR ? found >= 5 : isOnFeet)) {
                char.isPartlyHidden = isArea && !middle.contains && !middle.glyph && across === 5 && (covered[0] || (covered[6] && Boolean(coverAt(char, top))));
                return null;
            }
        }
        // And across it: a table's border can run down the middle of a letter
        if (across < 3) return null;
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
            if (!paint) paint = cover.colorAt ? cover.colorAt(x, y) : null;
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
        const inkOn = ground => (char.modes && char.modes.length > 0 ? mixInk(char.solid, char.modes, ground.color) || char.solid : char.solid);
        const isMixed = Boolean(char.modes) && char.modes.some(mode => BLEND_MODES[mode]);
        const isLight = brightness(char.solid) > DARK_BAR;
        const seemsAlike = (ground, ink) => (char.faint ? contrastOf(ground.color, blendColor(ink, char.alpha, ground.color)) < 1.1
            : isSameColor(ground.color, ink) && !(brightness(ink) > DARK_BAR && contrastOf(ground.color, ink) >= 1.1));
        const groundOf = point => {
            const ground = groundAt(char, point);
            if (!ground || !seemsAlike(ground, inkOn(ground))) {
                // Light ink multiplied with what isn't known, or dark ink laid over it as light: it may not show
                if (!ground && isMixed) char.isPartlyHidden = isLight === char.modes.some(mode => mode === 'multiply' || mode === 'darken');
                // Dark on dark that is only a little different, it can hardly be made out
                if (ground && isNearlyLost(ground.color, inkOn(ground))) char.isPartlyHidden = true;
                return null;
            }
            // Fading into the end of a gradient, it shows up to somewhere: no letters are taken out of a word there
            const { colors } = ground.cover || {};
            if (colors && !colors.every(color => color && seemsAlike({ ...ground, color }, inkOn({ ...ground, color })))) {
                char.isPartlyHidden = true;
                return null;
            }
            const isUnclear = unclear.some(box => box.order < char.painted && box.order > ground.order && isInBox(box, ...point));
            return isUnclear ? null : ground;
        };
        const middle = groundOf(char.body[1]);
        if (!middle) {
            const ground = groundAt(char, char.body[1]);
            if (ground && isLostOnWhite(inkOn(ground), ground.color)) char.isPale = true;
            return null;
        }
        const points = [char.body[0], char.body[2], ...pointsAcross(char, letterWidth(char) * 0.4, 5)];
        if (!points.every(point => groundOf(point))) return null;
        // It would be written darker than it is
        if (char.alpha < MIN_TEXT_OPACITY) return { image: null, ...middle.cover, color: null, glyph: null };
        // Mixed with the paper or what is on it, its own color would show
        if (isMixed && !seemsAlike(middle, char.solid)) return { image: null, ...middle.cover, color: null, glyph: null };
        // White on bare paper is white in the document too
        char.isBare = middle.cover === null;
        if (char.faint) return null;
        if (!isLight && middle.isPicture && !isAllDark(char, groundOf)) {
            char.isPartlyHidden = true;
            return null;
        }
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

/**
 * The stretches of a line that something painted later hides, as [from, to]
 * @param {Array<Object>} covers - Those near it. One hides it only where it reaches past it on both sides:
 *   a cell's color ends on the cell's lines, or just over them
 */
function hiddenStretches({ horizontal, at, from, to, thickness, order }, covers) {
    const aside = thickness + 0.75;
    const stretches = [];
    for (const cover of covers) {
        const [near, far, start, end] = horizontal ? [cover.y0, cover.y1, cover.x0, cover.x1] : [cover.x0, cover.x1, cover.y0, cover.y1];
        const [first, last] = [Math.max(from, start), Math.min(to, end)];
        if (cover.order <= order || near > at - aside || far < at + aside || last < first) continue;
        if (!cover.contains && cover.clips.length === 0 && !isSeeThrough(cover)) {
            stretches.push([first, last]);
            continue;
        }
        const step = Math.max(1, (last - first) / 400);
        const isHidden = along => [at - aside, at, at + aside].every(across => (horizontal ? coversPoint(cover, along, across) : coversPoint(cover, across, along)));
        for (let along = first + step / 2; along < last; along += step) if (isHidden(along)) stretches.push([along - step / 2, along + step / 2]);
    }
    return stretches.sort((a, b) => a[0] - b[0]);
}

/**
 * Take the lines, areas and drawings hidden by something painted over them later off a page, as the
 * letters are: a table or a check box under a white area isn't there for a reader, and one that is ticked
 * under a black bar isn't to be known. A line that only passes under something keeps its whole length.
 * @param {PdfPageInterpreter} interpreter - Its rules, dots, fills, drawings and shapes are changed
 * @param {Array<{char: Object, cover: Object}>} hidden - The letters taken out, see takeHiddenLetters
 * @returns {Array<{char: Object, cover: Object}>} The check boxes and marks taken out, in the same form
 */
function takeHiddenShapes(interpreter, hidden) {
    const items = ['rules', 'dots', 'fills', 'drawings', 'shapes'].flatMap(name => interpreter[name]);
    const first = items.reduce((order, item) => Math.min(order, item.order), Infinity);
    const covers = interpreter.covers.filter(cover => cover.opacity >= OPAQUE && !cover.isThin && cover.order > first && Math.min(boxWidth(cover), boxHeight(cover)) >= 2);
    if (covers.length === 0) return [];
    // By strips of the page, as in coverFinder
    const strip = 24;
    const strips = new Map();
    for (const cover of covers) {
        for (let at = Math.floor(cover.y0 / strip); at <= Math.floor(cover.y1 / strip); at++) {
            if (!strips.has(at)) strips.set(at, []);
            strips.get(at).push(cover);
        }
    }
    const coversNear = ({ y0, y1 }) => {
        const found = new Set();
        for (let at = Math.floor(y0 / strip); at <= Math.floor(y1 / strip); at++) for (const cover of strips.get(at) || []) found.add(cover);
        return [...found];
    };
    const coverOf = (box, order) => coversNear(box).find(cover => {
        if (cover.order <= order || !isWithin(box, cover)) return false;
        if (!cover.contains && cover.clips.length === 0 && !isSeeThrough(cover)) return true;
        const steps = [0.02, 0.25, 0.5, 0.75, 0.98];
        return steps.every(down => steps.every(across => coversPoint(cover, box.x0 + boxWidth(box) * across, box.y0 + boxHeight(box) * down)));
    });

    // Lines whole, though they are drawn cell by cell: [where it first shows, where it last does], or null
    const seenOf = line => {
        let [from, to] = [line.from, line.to];
        const stretches = hiddenStretches(line, coversNear(ruleBox(line)));
        for (const [start, end] of stretches) if (start <= from + 1.5) from = Math.max(from, end);
        for (const [start, end] of stretches.sort((a, b) => b[1] - a[1])) if (end >= to - 1.5) to = Math.min(to, start);
        return to - from > (line.to - line.from > 3 ? 1.5 : 0) ? [from, to] : null;
    };
    const seen = new Map();
    for (const line of joinRules(interpreter.rules)) {
        // (Painted in more than one step, a part can lie over what hides the others)
        const orders = line.parts.map(({ order }) => order);
        const isAtOnce = !coversNear(ruleBox(line)).some(({ order }) => order > least(orders) && order <= most(orders));
        const ends = isAtOnce ? seenOf(line) : null;
        for (const rule of line.parts) seen.set(rule, isAtOnce ? ends : seenOf(rule));
    }
    const gone = { chars: [...interpreter.chars, ...hidden.map(({ char }) => char)], images: [], rules: [], fills: [], drawings: [], shapes: [] };
    interpreter.rules = interpreter.rules.flatMap(rule => {
        const ends = seen.has(rule) ? seen.get(rule) : seenOf(rule);
        const [from, to] = ends ? [Math.max(rule.from, ends[0]), Math.min(rule.to, ends[1])] : [0, 0];
        if (from === rule.from && to === rule.to) return [rule];
        if (to - from > 1) return [{ ...rule, from, to }];
        gone.rules.push(rule);
        return [];
    });
    interpreter.dots = interpreter.dots.filter(dot => hiddenStretches(dot, coversNear(ruleBox(dot))).length === 0);
    for (const name of ['fills', 'drawings', 'shapes']) {
        interpreter[name] = interpreter[name].filter(item => {
            const isShown = !coverOf(name === 'shapes' && item.stroke ? growBox(item, item.width / 2) : item, item.order);
            if (!isShown) gone[name].push(item);
            return isShown;
        });
    }
    if (gone.shapes.length + gone.rules.length === 0) return [];
    const letters = new Set(gone.chars);
    takeCheckBoxes(gone);
    const boxes = gone.chars.filter(char => !letters.has(char));
    if (boxes.length === 0) return [];
    // One drawn anew over the white it was painted over with, as a form's fields are, shows all the same
    const page = { ...interpreter, chars: [...interpreter.chars] };
    takeCheckBoxes(page);
    const isShown = char => page.chars.some(other => other.isMark && other.text === char.text && Math.abs(other.x0 - char.x0) <= 2 && Math.abs(other.y - char.y) <= 3);
    return boxes.filter(char => !isShown(char)).map(char => {
        const box = { x0: char.x0, x1: char.x1, y0: char.y - char.size * 0.5, y1: char.y - char.size * 0.2 };
        return { char, cover: coverOf(box, first) };
    }).filter(({ cover }) => cover);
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

/** Whether a letter can be seen, so a note may quote it: not white or nearly so on white */
const isShown = char => !char.isBare && !char.isPale;

/** The words that follow a mark on its line, or stand before it at its end, to find it by: at most a few */
function textBeside(page, mark) {
    const line = page.chars.filter(char => !char.unread && isShown(char) && Math.abs(char.y - mark.y) < mark.size * 0.4).sort((a, b) => a.x0 - b.x0);
    const [before, after] = [line.filter(char => char.x0 < mark.x0), line.filter(char => char.x0 >= mark.x0)];
    const isWritten = chars => chars.some(char => char.text !== ' ');
    const near = isWritten(after) ? after.slice(0, 40) : before.slice(-40);
    // These are in the order the page has them, which reads backwards in Hebrew and Arabic
    if (near.some(char => /[\p{Script=Hebrew}\p{Script=Arabic}]/u.test(char.text))) return '';
    return near.map((char, i) => (i > 0 && char.text !== ' ' && near[i - 1].text !== ' ' && char.x0 - near[i - 1].x1 > char.size * 0.2 ? ' ' : '') + char.text).join('').trim();
}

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

/** Squares of a check box's size, or oblongs up to another, that four of a page's lines close */
function ruledSquares(rules, longest = MAX_CHECK_BOX) {
    const short = rules.filter(rule => rule.to - rule.from >= 4.5 && rule.to - rule.from <= longest);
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
            if (!isNear(top.from, bottom.from) || !isNear(top.to, bottom.to) || height < 4.5 || height < width * (longest > MAX_CHECK_BOX ? 0.45 : 0.5) || height > width * 1.33) continue;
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
    // In the corners of the mark, which an oblong box is wider than, unless it is only a dot: that one
    // is dark in the middle of its edges as well
    const [columns, lines] = [steps.map((_, x) => steps.some((_, y) => isMark(x, y))), steps.map((_, y) => steps.some((_, x) => isMark(x, y)))];
    const [left0, top0, right0, bottom0] = [columns.indexOf(true), lines.indexOf(true), columns.lastIndexOf(true), lines.lastIndexOf(true)];
    const isHollow = !isMark(Math.round((left0 + right0) / 2), top0) && !isMark(Math.round((left0 + right0) / 2), bottom0);
    const isDrawn = isHollow ? right0 - left0 > 1 && bottom0 - top0 > 1 : right0 - left0 > third && bottom0 - top0 >= count * 0.6;
    const [x0, y0, x1, y1] = isDrawn ? [left0, top0, right0, bottom0] : [0, 0, count - 1, count - 1];
    const [wide, high] = [x1 - x0, y1 - y0].map(length => Math.min(third, Math.ceil((length + 1) / 3)));
    const has = (fromX, fromY) => steps.some((_, x) => x >= fromX && x < fromX + wide && steps.some((__, y) => y >= fromY && y < fromY + high && isMark(x, y)));
    return [y0, y1 - high + 1].every(y => [x0, x1 - wide + 1].every(x => has(x, y))) ? 'cross' : 'tick';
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

/** The lines nearest around a box on all four sides, along all of it, as the edges of its table's cell; null without them */
function cellAround(rules, box) {
    const nearest = (horizontal, isBefore) => {
        const [from, to, near, far] = horizontal ? [box.x0, box.x1, box.y0, box.y1] : [box.y0, box.y1, box.x0, box.x1];
        const own = rules.filter(rule => rule.horizontal === horizontal && rule.from <= from - 1 && rule.to >= to + 1 && (isBefore ? rule.at <= near : rule.at >= far)).map(({ at }) => at);
        return isBefore ? most(own) : least(own);
    };
    const cell = { x0: nearest(false, true), y0: nearest(true, true), x1: nearest(false, false), y1: nearest(true, false) };
    return Object.values(cell).every(Number.isFinite) ? cell : null;
}

/**
 * The oblong check boxes of forms made in a spreadsheet: closed on four sides, each alone in a cell of a
 * table, clear of its lines, and two or more of a size
 */
function oblongCheckBoxes(page) {
    const isMark = ({ text }) => TICKS.test(text) || CROSSES.test(text);
    const isAlike = (box, other) => Math.abs(boxWidth(box) - boxWidth(other)) <= 1 && Math.abs(boxHeight(box) - boxHeight(other)) <= 1;
    const closed = ruledSquares(page.rules, 30).filter(box => boxWidth(box) > MAX_CHECK_BOX && boxHeight(box) >= 10 && boxHeight(box) <= 24);
    // One with a value typed in it is a field to fill in, and so are those like it
    const fields = closed.filter(box => lettersInBox(page, box).some(char => !isMark(char)));
    const found = closed.filter(box => {
        if (fields.some(field => isAlike(field, box))) return false;
        const cell = cellAround(page.rules.filter(rule => !isWithin(ruleBox(rule), growBox(box, 1.7))), box);
        if (!cell || !isWithin(growBox(box, 1), cell) || lettersInBox(page, cell).length > lettersInBox(page, box).length) return false;
        return !page.rules.some(rule => boxesTouch(ruleBox(rule), box, 1) && !isWithin(ruleBox(rule), growBox(box, 1.7)));
    });
    return found.filter(box => found.some(other => !boxesTouch(other, box, 2) && isAlike(box, other)));
}

/**
 * What a small drawing of straight strokes is: the mark someone made in a form
 * @param {Object} box - From mergeTouchingBoxes, over drawings
 * @returns {?string} 'X', '✓' or null for another
 */
function drawnMark(box) {
    const segments = box.parts.flatMap(({ outline, closed }) => outline.slice(1).map((point, i) => [outline[i], point]).concat(closed && outline.length > 2 ? [[outline[outline.length - 1], outline[0]]] : []));
    const lines = segments.map(([a, b]) => (a[0] <= b[0] ? [a, b] : [b, a]));
    if (lines.length < 2 || lines.length > 4) return null;
    const area = boxAround(lines.flat());
    const reaches = ([a, b], isRising) => b[0] - a[0] > boxWidth(area) * 0.7 && (isRising ? a[1] - b[1] : b[1] - a[1]) > boxHeight(area) * 0.7;
    if (lines.every(line => reaches(line, true) || reaches(line, false)) && [true, false].every(isRising => lines.some(line => reaches(line, isRising)))) return 'X';
    if (lines.length !== 2) return null;
    // Short and down, then long and up
    const [[start, turn], [again, end]] = lines.sort((a, b) => a[0][0] - b[0][0]);
    const isJoined = Math.hypot(turn[0] - again[0], turn[1] - again[1]) < 1;
    return isJoined && turn[1] > start[1] && end[1] < start[1] && turn[1] - end[1] > (turn[1] - start[1]) * 1.3 ? '✓' : null;
}

/**
 * Whether a small stroked drawing is a mark made in a form, not a speck, an arrow's head or a point of a
 * chart: right beside text on its line, or alone in a cell of a table
 * @param {Array<Object>} others - The boxes of the page's other drawings
 */
function isFormMark(page, box, others) {
    if (!box.parts.every(part => part.strokes && !part.fills && part.color && brightness(part.color) < DARK_FILL)) return false;
    if (Math.min(boxWidth(box), boxHeight(box)) < MIN_PICTURE_SIDE || page.rules.some(rule => boxesTouch(ruleBox(rule), box, 0.5))) return false;
    const [, y] = boxCenter(box);
    if (others.some(other => other !== box && boxesTouch(other, box, 14) && Math.max(boxWidth(other), boxHeight(other)) > Math.max(boxWidth(box), boxHeight(box)) * 1.5)) return false;
    const isBeside = page.chars.some(char => char.text !== ' ' && y > char.y - char.size && y < char.y + char.size * 0.25 &&
        (Math.abs(char.x0 - box.x1) < char.size * 2.5 || Math.abs(box.x0 - char.x1) < char.size * 2.5));
    const cell = isBeside ? null : cellAround(page.rules, box);
    return isBeside || Boolean(cell && lettersInBox(page, cell).length === 0 && !others.some(other => other !== box && boxesTouch(other, cell)));
}

/**
 * Tick a box that is a character (☐), as programs that write on a PDF leave it: they draw over it
 * @returns {boolean} Whether the drawing is such a mark
 */
function tickTypedBox(page, box) {
    const inside = lettersInBox(page, box);
    const mark = inside.length === 1 && /^[☐□▢]$/.test(inside[0].text) && Math.max(boxWidth(box), boxHeight(box)) < inside[0].size * 2 ? drawnMark(box) : null;
    if (mark) inside[0].text = mark === 'X' ? '☒' : '☑';
    return Boolean(mark);
}

/** Put a mark drawn with strokes among a page's letters */
function writeMark(page, box, text) {
    const [, y] = boxCenter(box);
    const beside = page.chars.filter(char => char.text !== ' ' && y > char.y - char.size && y < char.y + char.size * 0.25)
        .sort((a, b) => Math.abs(a.x0 - box.x1) - Math.abs(b.x0 - box.x1))[0];
    const size = beside ? beside.size : Math.max(boxHeight(box) * 1.3, 8);
    page.chars.push(markLetter(page, {
        text, x0: box.x0, x1: box.x1, y: beside ? beside.y : box.y1, size, font: { id: 'mark', family: beside ? beside.font.family : 'Times New Roman', known: true }
    }));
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
    for (const square of [...ruledSquares(page.rules), ...oblongCheckBoxes(page), ...drawn].sort((a, b) => boxArea(b) - boxArea(a))) {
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
        // A piece of a marker's color over a text, which goes on beside it
        if (parts.some(({ fill, stroke, ...part }) => fill && !stroke && page.fills.some(other => other.color === fill && !isPart(other) &&
            Math.abs(other.y0 - part.y0) <= 0.5 && Math.abs(other.y1 - part.y1) <= 0.5 && Math.min(Math.abs(other.x0 - part.x1), Math.abs(other.x1 - part.x0)) <= 0.5))) continue;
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

/**
 * Whether a dark filled area is the shading of one of the squares of a table's grid, or more
 * @param {number} [share] - How much of the square it has to cover
 */
function isCellShading(tables, fill, share = 0.5) {
    const [x, y] = boxCenter(fill);
    return tables.some(({ xs, ys }) => {
        const [column, row] = [xs.findIndex((at, i) => x >= at && x <= xs[i + 1]), ys.findIndex((at, i) => y >= at && y <= ys[i + 1])];
        if (column < 0 || row < 0) return false;
        const cell = { x0: xs[column], x1: xs[column + 1], y0: ys[row], y1: ys[row + 1] };
        return boxArea(intersectBoxes(cell, fill)) > boxArea(cell) * share;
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

// Where a stroke over a letter crosses it out, in parts of its size above its foot: not under it, nor over it
const CROSSED_BAND = [0.1, 0.6];
// The same for the middle of a line along them: one drawn under a word by hand can run into its last letters
const MIN_CROSSED_MIDDLE = 0.2;
// The most paths on a page to look for crossed out text in
const MAX_PEN_STROKES = 500;

/** Every straight stroke of a drawing's paths, from left to right */
const segmentsOf = part => part.outline.slice(1).map((point, i) => (point[0] >= part.outline[i][0] ? [part.outline[i], point] : [point, part.outline[i]]));

/**
 * A stroke with two points only if it is a line drawn by hand, which wavers a little
 * @returns {Object} The path, or a straight one, with the path as `source`
 */
function asStraight(source) {
    const { outline } = source;
    const [[x0, y0], [x1, y1]] = [outline[0], outline[outline.length - 1]];
    const length = Math.hypot(x1 - x0, y1 - y0);
    const run = sum(outline.slice(1).map(([x, y], i) => Math.hypot(x - outline[i][0], y - outline[i][1])));
    const isStraight = length >= 8 && run < length * 1.1 && outline.every(([x, y]) => Math.abs((x - x0) * (y1 - y0) - (y - y0) * (x1 - x0)) / length <= Math.min(3, Math.max(1, length * 0.03)));
    return isStraight ? { ...source, outline: [outline[0], outline[outline.length - 1]], curved: false, source } : { ...source, source };
}

/** Letters by the lines of text they are on */
function rowsOfLetters(letters) {
    const rows = [];
    for (const char of [...letters].sort((a, b) => a.y - b.y || a.x0 - b.x0)) {
        const row = rows[rows.length - 1];
        if (row && char.y - row[0].y < char.size * 0.3) row.push(char);
        else rows.push([char]);
    }
    return rows;
}

/**
 * The text someone crossed out with slanted strokes or put a ring around: a rule says so for lines that
 * are level, but one drawn by hand rises. The letters under a line along them, under an X or a zigzag are
 * marked as struck through, and the strokes are taken off the page's drawings; text that a longer line
 * only passes, and the word in a ring, are written as they are and the drawing stays.
 * (A signature over a name is neither: its strokes bend.)
 * @param {Array<Object>} drawings - Paths, see PdfPageInterpreter
 * @returns {{left: Array<Object>, texts: Array<string>}} The drawings to go on with, and the text concerned
 */
function takeCrossings(page, drawings) {
    const letters = page.chars.filter(char => char.text !== ' ' && !char.isMark && !char.font.symbol && isShown(char));
    const [texts, used, reported] = [[], new Set(), new Set()];
    const report = chars => {
        const text = rowsOfLetters(chars).map(row => row.sort((a, b) => a.x0 - b.x0)
            .map((char, i) => (i > 0 && char.x0 - row[i - 1].x1 > char.size * 0.15 ? ' ' : '') + char.text).join('')).join(' ');
        if (text) texts.push(text);
    };
    // Whole words, by where most of each is: a stroke seldom ends just where they do
    const wordsOf = (chars, share) => {
        const own = new Set(chars);
        return rowsOfLetters(letters.filter(char => chars.some(({ y, size }) => Math.abs(char.y - y) < size * 0.3))).flatMap(row => {
            const words = [];
            for (const char of row.sort((a, b) => a.x0 - b.x0)) {
                const word = words[words.length - 1];
                if (word && char.x0 - word[word.length - 1].x1 < char.size * 0.15) word.push(char);
                else words.push([char]);
            }
            return words.filter(word => word.filter(char => own.has(char)).length > word.length * share).flat();
        });
    };
    const hasWords = chars => chars.some(({ text }) => /[\p{L}\p{N}]/u.test(text));
    const strike = (chars, parts) => {
        const words = wordsOf(chars, 0.45);
        if (words.length === 0) {
            // A part of one: the year of a date
            report(wordsOf(chars, 0));
            return;
        }
        for (const char of words) char.strike = true;
        for (const part of parts) used.add(part).add(part.source);
        report(words);
    };
    const sizeOf = chars => most(chars.map(({ size }) => size));
    const widthOf = chars => sum(chars.map(char => char.x1 - char.x0));
    const between = (from, to) => letters.filter(char => (char.x0 + char.x1) / 2 > from && (char.x0 + char.x1) / 2 < to);
    const heightAt = ([[ax, ay], [bx, by]], x) => ay + (by - ay) * (x - ax) / ((bx - ax) || 1);
    const isCrossed = (line, char) => {
        const over = (char.y - heightAt(line, (char.x0 + char.x1) / 2)) / char.size;
        return over > CROSSED_BAND[0] && over < CROSSED_BAND[1];
    };
    // (Not a highlighter's, which is as wide as the letters or pale)
    const usual = median(letters.map(({ size }) => size));
    const inked = drawings.filter(({ strokes, fills, closed, outline, width, color }) => strokes && !fills && !closed && outline.length > 1 &&
        !(width > usual * 0.35) && !(color && brightness(color) > DARK_FILL)).map(asStraight);
    // A map or a plan, not a few strokes of a pen
    if (inked.length > MAX_PEN_STROKES) return { left: drawings, texts };
    // A signature can have straight strokes too, also where a program writes each piece of it as a path
    const endsOf = ({ outline }) => [outline[0], outline[outline.length - 1]];
    const isInSignature = part => inked.some(other => other !== part && (other.curved ? boxesTouch(other, part)
        : endsOf(part).some(([x, y]) => endsOf(other).some(([ox, oy]) => Math.hypot(ox - x, oy - y) < 0.7))));
    const loose = inked.filter(part => !isInSignature(part));

    // A line along a line of text, no steeper than from the foot of its first letter to the top of its last
    const crossLine = part => {
        const line = [part.outline[0], part.outline[part.outline.length - 1]].sort((a, b) => a[0] - b[0]);
        const [length, rise] = [line[1][0] - line[0][0], Math.abs(line[1][1] - line[0][1])];
        if (length < 8) return;
        const near = between(line[0][0], line[1][0]);
        const rows = rowsOfLetters(near).filter(row => row.some(char => isCrossed(line, char)));
        const crossed = near.filter(char => isCrossed(line, char));
        if (rows.length === 1) {
            const [row] = rows;
            const { size, y } = row[0];
            const middle = (y - (line[0][1] + line[1][1]) / 2) / size;
            const isAlong = rise <= size * 1.6 && rise <= length * 0.6 && middle > MIN_CROSSED_MIDDLE && middle < CROSSED_BAND[1] && row.length > 1;
            // Most of what stands there: a line between two columns' values passes none of them
            const covered = row.filter(char => crossed.includes(char)).length;
            if (isAlong && covered >= row.length * 0.4 && widthOf(row) > length * 0.45) {
                strike(row, [part]);
                return;
            }
        }
        if (crossed.length > 3 && widthOf(crossed) > sizeOf(crossed) * 1.5) {
            report(rows.length === 1 ? rows[0] : wordsOf(crossed, 0));
        } else if (rows.length === 1 && hasWords(crossed)) {
            // Through a digit, or the letter of an answer
            const words = wordsOf(crossed, 0.45);
            if (words.length > 2 || widthOf(words) > length * 0.4) report(words);
        }
    };

    // Two strokes across each other over the same text, or one path that makes both
    const strokes = loose.filter(part => !part.curved && part.outline.length <= 5).flatMap(part => segmentsOf(part).map(line => ({ part, line, box: boxAround(line) })));
    const isRising = ({ line }) => line[0][1] > line[1][1];
    for (const first of strokes) {
        if (used.has(first.part) || boxWidth(first.box) < 5 || boxHeight(first.box) < 2) continue;
        const second = strokes.find(other => !used.has(other.part) && isRising(other) !== isRising(first) &&
            boxWidth(intersectBoxes(first.box, other.box)) > Math.max(boxWidth(first.box), boxWidth(other.box)) * 0.7 &&
            boxHeight(intersectBoxes(first.box, other.box)) > Math.max(boxHeight(first.box), boxHeight(other.box)) * 0.5);
        if (!second) continue;
        const box = unionBoxes(first.box, second.box);
        const inside = letters.filter(char => isInBox(box, (char.x0 + char.x1) / 2, char.y - char.size * 0.3));
        if (!hasWords(inside) || !inside.some(char => isCrossed(first.line, char)) || !inside.some(char => isCrossed(second.line, char))) continue;
        const rows = rowsOfLetters(inside);
        // Over the letter of an answer (E / H) it can also be how that one was chosen
        if (inside.length === 1) {
            if (boxWidth(box) < inside[0].size * 1.8) {
                report(wordsOf(inside, 0));
                reported.add(first.part).add(second.part);
            }
            continue;
        }
        // Over the text rather than in a drawing that some labels stand in
        if (widthOf(inside) >= boxWidth(box) * rows.length * 0.35 && sizeOf(inside) * rows.length >= boxHeight(box) * 0.4) strike(inside, [first.part, second.part]);
    }

    for (const part of loose) {
        if (used.has(part) || reported.has(part)) continue;
        const { outline } = part;
        const [start, end] = [outline[0], outline[outline.length - 1]];
        const isRing = part.curved && Math.hypot(start[0] - end[0], start[1] - end[1]) < Math.max(boxWidth(part), boxHeight(part)) * 0.15;
        if (isRing) continue;
        if (outline.length === 2) {
            crossLine(part);
        } else if (!part.curved && outline.length > 4) {
            // Up and down along the text, always onward
            const isZigzag = outline.slice(2).every((point, i) => (point[1] - outline[i + 1][1]) * (outline[i + 1][1] - outline[i][1]) < 0) &&
                (outline.slice(1).every((point, i) => point[0] >= outline[i][0]) || outline.slice(1).every((point, i) => point[0] <= outline[i][0]));
            const rows = rowsOfLetters(between(part.x0, part.x1)).filter(([{ y, size }]) => part.y0 < y - size * 0.3 && part.y1 > y - size * 0.3);
            if (!isZigzag || rows.length !== 1) continue;
            const [row] = rows;
            const { y, size } = row[0];
            const middle = (y - (part.y0 + part.y1) / 2) / size;
            if (middle > CROSSED_BAND[0] && middle < CROSSED_BAND[1] && boxHeight(part) < size * 1.6 && row.length > 1 && widthOf(row) > boxWidth(part) * 0.45) strike(row, [part]);
        }
    }

    // A ring around a word that others stand beside
    for (const part of drawings) {
        const { outline, strokes: isStroked, fills, curved } = part;
        if (!isStroked || fills || !curved || outline.length < 8) continue;
        const [start, end] = [outline[0], outline[outline.length - 1]];
        if (Math.hypot(start[0] - end[0], start[1] - end[1]) > Math.max(boxWidth(part), boxHeight(part)) * 0.15) continue;
        const inside = letters.filter(char => isInside([outline], false, (char.x0 + char.x1) / 2, char.y - char.size * 0.3));
        if (inside.length === 0 || inside.length > 60 || rowsOfLetters(inside).length !== 1 || boxHeight(part) > inside[0].size * 3) continue;
        if (edgeOutline(part).isAlong && !edgeOutline(part).isRound) continue;
        const { y } = inside[0];
        const beside = letters.some(char => Math.abs(char.y - y) < char.size * 0.3 && !inside.includes(char) && !isInBox(part, (char.x0 + char.x1) / 2, char.y - char.size * 0.3) &&
            Math.abs(char.x0 - part.x1) < 200);
        if (beside) report(inside);
    }
    return { left: drawings.filter(part => !used.has(part)), texts };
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
