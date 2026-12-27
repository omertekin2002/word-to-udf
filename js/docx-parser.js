/**
 * DOCX Parser Module
 * Parses Word .docx files and extracts content with formatting
 */

// Namespaces an mc:Choice may require and still be read: text lives in w:p / w:r,
// text boxes in w:txbxContent and pictures in DrawingML
const SUPPORTED_CHOICE_NAMESPACES = [
    WORD_NS,
    DRAWING_NS,
    PICTURE_NS,
    WORDML_DRAWING_NS,
    'http://schemas.microsoft.com/office/word/2010/wordml',
    'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
    'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing'
];

// Run formatting when neither styles.xml nor the run itself sets a property
const DEFAULT_RUN_FORMATTING = {
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    hidden: false,
    caps: false,
    smallCaps: false,
    fontFamily: 'Times New Roman',
    fontSize: 12
};

// The theme font slots a w:rFonts w:asciiTheme may name for Latin text, and the theme font
// (a:majorFont or a:minorFont, ECMA-376 Part 1, 20.1.4.1.24 / 20.1.4.1.25) each resolves to
const THEME_FONT_SLOTS = { majorAscii: 'major', majorHAnsi: 'major', minorAscii: 'minor', minorHAnsi: 'minor' };

// Word's fixed highlighting palette (w:highlight w:val, ST_HighlightColor, ECMA-376 Part 1, 17.18.40)
const HIGHLIGHT_COLORS = {
    yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000',
    darkBlue: '000080', darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000',
    darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF'
};

// Text effects (Font > Effects): emboss, engrave (w:imprint), outline and shadow, on/off properties of a
// w:rPr the UDF has no attribute for. Text with one on, or with an emphasis mark (w:em), is written
// as plain text and reported (textEffects).
const TEXT_EFFECT_PROPERTIES = ['emboss', 'imprint', 'outline', 'shadow'];

// On/off properties that toggle, rather than override, between the paragraph and
// character style levels (ECMA-376 Part 1, 17.7.3). Double strikethrough (w:dstrike) isn't
// one: unlike w:strike, the standard doesn't call it a toggle property (17.3.2.9), so a later
// layer simply overrides it. The text effects (TEXT_EFFECT_PROPERTIES) are toggle properties too.
const TOGGLE_PROPERTIES = ['bold', 'italic', 'strike', 'hidden', 'caps', 'smallCaps', ...TEXT_EFFECT_PROPERTIES];

// The run properties that decide only whether a run is reported, never how its text is written:
// character spacing, position, scale and fit text (characterSpacing), a character border (characterBorders),
// and the text effects and emphasis mark (textEffects)
const REPORTED_RUN_PROPERTIES = ['letterSpacing', 'baselineShift', 'textScale', 'fitText', 'characterBorder', 'emphasisMark',
    ...TEXT_EFFECT_PROPERTIES];

// Run children that hold a picture, text box, chart or shape: DrawingML w:drawing, and the
// VML w:pict and w:object (an OLE object, shown by its preview picture)
const PICTURE_ELEMENTS = ['drawing', 'pict', 'object'];

// What the drawings with objects hidden in Word had in them (see hideObjects), by their w:drawing,
// w:pict or w:object: the hidden objects' text, and whether nothing else is left in the drawing
const HIDDEN_OBJECTS = new WeakMap();

// Run children that show something, so a hidden run (w:vanish) holding one leaves content out.
// w:t counts only when it has text; a picture may also be wrapped in mc:AlternateContent.
const HIDDEN_CONTENT_ELEMENTS = ['tab', 'ptab', 'br', 'cr', 'noBreakHyphen', 'sym', 'footnoteReference', 'endnoteReference',
    ...PICTURE_ELEMENTS];

// Width and height of a picture whose size the document doesn't give, in points
const DEFAULT_IMAGE_SIZE = 100;

// Run children that show a character without a w:t
const SHOWN_WITHOUT_TEXT = ['sym', 'noBreakHyphen', 'footnoteReference', 'endnoteReference'];

// Graphics of a w:drawing that hold several shapes and pictures: a group (wpg:wgp, Insert › Shapes
// then Group) and a drawing canvas (wpc:wpc, Insert › Shapes › New Drawing Canvas)
const WORDPROCESSING_GROUP_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const WORDPROCESSING_CANVAS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';

// What pasting a group from PowerPoint or Excel leaves: a locked canvas (lc:lockedCanvas), whose
// pictures, shapes and text are plain DrawingML (a:pic, a:sp, a:txBody)
const LOCKED_CANVAS_NS = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';

// Elements of a DrawingML group or canvas that are a shape of their own (a picture is pic:pic, a:pic
// or a shape filled with one): a shape, line or text box (wps:wsp, a:sp, a:cxnSp), a chart or
// SmartArt diagram (graphicFrame) and ink (contentPart)
const GROUP_SHAPE_ELEMENTS = ['wsp', 'sp', 'cxnSp', 'graphicFrame', 'contentPart'];

// What a cNvPr inside a DrawingML group can belong to: a shape, a picture or a nested group
const GROUP_MEMBER_ELEMENTS = [...GROUP_SHAPE_ELEMENTS, 'pic', 'grpSp'];

const WORDPROCESSING_SHAPE_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const OFFICE_NS = 'urn:schemas-microsoft-com:office:office';
const DIAGRAM_NS = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const SVG_BLIP_NS = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';

// Points of a SmartArt diagram's data (dgm:pt type) that hold no words of the document's own: its
// root, its layout and the arrows between its shapes
const DIAGRAM_SKIPPED_POINTS = ['doc', 'pres', 'parTrans', 'sibTrans'];

// Font sizes, in points, a VML WordArt's style may give its text and be believed: Word stretches the
// text to the shape, so it often writes 1pt
const WORDART_FONT_SIZES = { min: 6, max: 72 };

// The longest side a picture may state, in points; a longer one is a damaged number (Word's own
// limit is 22 inches, 1584 points)
const MAX_PICTURE_SIDE = 14400;

const EMUS_PER_POINT = 12700;

// Points per pixel of a picture shown at its own size, at 96 pixels per inch
const POINTS_PER_PIXEL = 72 / 96;

// VML elements that are a shape of their own inside a v:group
const VML_SHAPE_ELEMENTS = ['shape', 'rect', 'roundrect', 'oval', 'line', 'polyline', 'curve', 'arc', 'image'];

// Points per unit of a CSS length in a VML shape's style (e.g. "width:120pt"); a number
// without a unit is in pixels, at 96 per inch
const VML_POINTS_PER_UNIT = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, px: 72 / 96 };

// Points per unit of an OOXML universal measure (ST_UniversalMeasure, e.g. "2.5cm")
const POINTS_PER_UNIT = { mm: 72 / 25.4, cm: 72 / 2.54, in: 72, pt: 1, pc: 12, pi: 12 };

// Note types (w:type) of a footnote or endnote that are Word's separator lines, not note text
const SEPARATOR_NOTE_TYPES = ['separator', 'continuationSeparator', 'continuationNotice'];

// Run children of a footnote or endnote that stand for whitespace: a tab or a line break
const NOTE_WHITESPACE_ELEMENTS = ['tab', 'ptab', 'br', 'cr'];

// Parsed run items a note paragraph keeps: page breaks and note references have no place there
const NOTE_RUN_TYPES = ['text', 'tab', 'break', 'image'];

// Font size of note text, in points, when neither the document defaults nor a style or the run gives one
const NOTE_FONT_SIZE = 10;

// Unicode text of the symbols Word writes as w:sym (Insert > Symbol, and check boxes), by
// lower-case font name and character code. Word writes w:char as hex, usually in the private
// use range F020-F0FF and sometimes as the plain 0020-00FF; both are looked up by the low byte.
// A code a table doesn't list has no equivalent and is left out (see symbolText).
const SYMBOL_FONTS = {
    // Symbol: every code in Unicode's MAPPINGS/VENDORS/ADOBE/symbol.txt (Adobe Symbol Encoding
    // to Unicode, table version 1.0, 2011-07-12), except the 29 it maps into the Corporate Use
    // Subarea (bracket, brace and integral pieces, arrow extenders and the serif and sans-serif
    // registered, copyright and trade mark signs). Where the file gives a code two values, the
    // first one listed is used, except 0x6D, written as GREEK SMALL LETTER MU rather than MICRO SIGN.
    // The angle brackets (0xE1, 0xF1) are escaped: normalizing the file would turn them into U+3008 and U+3009.
    'symbol': {
        0x20: ' ', 0x21: '!', 0x22: '∀', 0x23: '#', 0x24: '∃', 0x25: '%', 0x26: '&', 0x27: '∋',
        0x28: '(', 0x29: ')', 0x2A: '∗', 0x2B: '+', 0x2C: ',', 0x2D: '−', 0x2E: '.', 0x2F: '/',
        0x30: '0', 0x31: '1', 0x32: '2', 0x33: '3', 0x34: '4', 0x35: '5', 0x36: '6', 0x37: '7',
        0x38: '8', 0x39: '9', 0x3A: ':', 0x3B: ';', 0x3C: '<', 0x3D: '=', 0x3E: '>', 0x3F: '?',
        0x40: '≅', 0x41: 'Α', 0x42: 'Β', 0x43: 'Χ', 0x44: 'Δ', 0x45: 'Ε', 0x46: 'Φ', 0x47: 'Γ',
        0x48: 'Η', 0x49: 'Ι', 0x4A: 'ϑ', 0x4B: 'Κ', 0x4C: 'Λ', 0x4D: 'Μ', 0x4E: 'Ν', 0x4F: 'Ο',
        0x50: 'Π', 0x51: 'Θ', 0x52: 'Ρ', 0x53: 'Σ', 0x54: 'Τ', 0x55: 'Υ', 0x56: 'ς', 0x57: 'Ω',
        0x58: 'Ξ', 0x59: 'Ψ', 0x5A: 'Ζ', 0x5B: '[', 0x5C: '∴', 0x5D: ']', 0x5E: '⊥', 0x5F: '_',
        0x61: 'α', 0x62: 'β', 0x63: 'χ', 0x64: 'δ', 0x65: 'ε', 0x66: 'φ', 0x67: 'γ', 0x68: 'η',
        0x69: 'ι', 0x6A: 'ϕ', 0x6B: 'κ', 0x6C: 'λ', 0x6D: 'μ', 0x6E: 'ν', 0x6F: 'ο', 0x70: 'π',
        0x71: 'θ', 0x72: 'ρ', 0x73: 'σ', 0x74: 'τ', 0x75: 'υ', 0x76: 'ϖ', 0x77: 'ω', 0x78: 'ξ',
        0x79: 'ψ', 0x7A: 'ζ', 0x7B: '{', 0x7C: '|', 0x7D: '}', 0x7E: '∼', 0xA0: '€', 0xA1: 'ϒ',
        0xA2: '′', 0xA3: '≤', 0xA4: '⁄', 0xA5: '∞', 0xA6: 'ƒ', 0xA7: '♣', 0xA8: '♦', 0xA9: '♥',
        0xAA: '♠', 0xAB: '↔', 0xAC: '←', 0xAD: '↑', 0xAE: '→', 0xAF: '↓', 0xB0: '°', 0xB1: '±',
        0xB2: '″', 0xB3: '≥', 0xB4: '×', 0xB5: '∝', 0xB6: '∂', 0xB7: '•', 0xB8: '÷', 0xB9: '≠',
        0xBA: '≡', 0xBB: '≈', 0xBC: '…', 0xBF: '↵', 0xC0: 'ℵ', 0xC1: 'ℑ', 0xC2: 'ℜ', 0xC3: '℘',
        0xC4: '⊗', 0xC5: '⊕', 0xC6: '∅', 0xC7: '∩', 0xC8: '∪', 0xC9: '⊃', 0xCA: '⊇', 0xCB: '⊄',
        0xCC: '⊂', 0xCD: '⊆', 0xCE: '∈', 0xCF: '∉', 0xD0: '∠', 0xD1: '∇', 0xD5: '∏', 0xD6: '√',
        0xD7: '⋅', 0xD8: '¬', 0xD9: '∧', 0xDA: '∨', 0xDB: '⇔', 0xDC: '⇐', 0xDD: '⇑', 0xDE: '⇒',
        0xDF: '⇓', 0xE0: '◊', 0xE1: '\u2329', 0xE5: '∑', 0xF1: '\u232A', 0xF2: '∫', 0xF3: '⌠', 0xF5: '⌡'
    },
    // Wingdings and Wingdings 2: Unicode document L2/11-052R, "Wingdings and Webdings Symbols"
    // (Michel Suignard, 2011-02-15; linked from the README), whose glyph IDs w-1nnn (Wingdings) and w-2nnn (Wingdings 2) end in the decimal character code.
    // A glyph it unifies with an encoded character (its UCS column) maps to that character; a
    // variant maps to the character its "→" cross-reference names (marked "ref"). Only the
    // boxes, check and cross marks, bullets and arrows petitions use are listed. The glyphs the
    // document gives neither for, such as Wingdings 2's empty box (A3, w-2163 BOX 1), are unmapped.
    'wingdings': {
        0x6C: '●', // w-1108 BLACK CIRCLE 6, ref U+25CF
        0x6E: '■', // w-1110 BLACK SQUARE 6, ref U+25A0
        0x6F: '□', // w-1111 BOX 3, ref U+25A1
        0x71: '❑', // w-1113 U+2751 LOWER RIGHT SHADOWED WHITE SQUARE
        0x72: '❒', // w-1114 U+2752 UPPER RIGHT SHADOWED WHITE SQUARE
        0x75: '◆', // w-1117 BLACK DIAMOND 6, ref U+25C6
        0x76: '❖', // w-1118 U+2756 BLACK DIAMOND MINUS WHITE X
        0x77: '⬩', // w-1119 BLACK DIAMOND 4, ref U+2B29
        0x78: '☒', // w-1120 U+2612 BALLOT BOX WITH X
        0x9E: '⋅', // w-1158 BLACK CIRCLE 2, ref U+22C5
        0xA7: '▪', // w-1167 BLACK SQUARE 4, ref U+25AA
        0xA8: '□', // w-1168 BOX 2, ref U+25A1
        0xD8: '➢', // w-1216 THREE-D TOP-LIGHTED RIGHTWARDS ARROWHEAD, ref U+27A2
        0xE8: '➔', // w-1232 WIDE-HEADED RIGHTWARDS ARROW 4, ref U+2794
        0xEF: '⇦', // w-1239 U+21E6 LEFTWARDS WHITE ARROW
        0xF0: '⇨', // w-1240 U+21E8 RIGHTWARDS WHITE ARROW
        0xF1: '⇧', // w-1241 U+21E7 UPWARDS WHITE ARROW
        0xF2: '⇩', // w-1242 U+21E9 DOWNWARDS WHITE ARROW
        0xF3: '⬄', // w-1243 U+2B04 LEFT RIGHT WHITE ARROW
        0xF4: '⇳', // w-1244 U+21F3 UP DOWN WHITE ARROW
        0xF5: '⬁', // w-1245 U+2B01 NORTH WEST WHITE ARROW
        0xF6: '⬀', // w-1246 U+2B00 NORTH EAST WHITE ARROW
        0xF7: '⬃', // w-1247 U+2B03 SOUTH WEST WHITE ARROW
        0xF8: '⬂', // w-1248 U+2B02 SOUTH EAST WHITE ARROW
        0xFB: '✗', // w-1251 BALLOT X, ref U+2717
        0xFC: '✓', // w-1252 U+2713 CHECK MARK
        0xFD: '☒', // w-1253 BALLOT BOX WITH X, ref U+2612
        0xFE: '☑' // w-1254 U+2611 BALLOT BOX WITH CHECK
    },
    'wingdings 2': {
        0x4F: '✗', // w-2079 BALLOT X, see w-1251: ref U+2717
        0x50: '✓', // w-2080 U+2713 CHECK MARK
        0x51: '☒', // w-2081 BALLOT BOX WITH X, see w-1253: ref U+2612
        0x52: '☑', // w-2082 U+2611 BALLOT BOX WITH CHECK
        0x53: '☒', // w-2083 BALLOT BOX WITH LIGHT X, ref U+2612
        0x54: '☒', // w-2084 U+2612 BALLOT BOX WITH X
        0x55: '⊗' // w-2085 CIRCLED X, ref U+2297
    }
};

// Note number formats (w:footnotePr/w:numFmt, w:endnotePr/w:numFmt) the generator can write.
// Word numbers footnotes in Arabic numerals and endnotes in lower-case Roman numerals unless
// the document says otherwise.
const NOTE_FORMATS = ['decimal', 'lowerRoman', 'upperRoman', 'lowerLetter', 'upperLetter', 'chicago'];
const DEFAULT_NOTE_FORMATS = { footnote: 'decimal', endnote: 'lowerRoman' };

// Largest note start value (w:numStart) read; a larger one is treated as malformed. Word's own
// Start at box stops well below it, and it keeps a damaged value from writing a huge mark.
const MAX_NOTE_START = 32767;

// Word's default tab interval in points (720 twips), when word/settings.xml gives none (see readDefaultTabStop)
const DEFAULT_TAB_INTERVAL = 36;

// Signature of an OLE compound file: a Word 97-2003 .doc, or a password-protected .docx
// UDF TabSet alignment codes for Word's w:tab w:val (left, center, right, decimal).
// A num stop is a left stop; a bar stop draws a line and positions no text, so it isn't listed.
const TAB_ALIGNMENTS = { left: 0, start: 0, num: 0, center: 1, right: 2, end: 2, decimal: 3 };

// UDF TabSet leader codes for Word's w:tab w:leader; anything else (none, underscore, heavy) is no leader
const TAB_LEADERS = { dot: 1, middleDot: 1, hyphen: 2 };

// Word leaders that are drawn, but have no UDF code, so they become no leader
const LOST_TAB_LEADERS = ['underscore', 'heavy'];

// UDF TabSet alignment codes for a positional tab's w:alignment (ECMA-376 Part 1, 17.3.3.23)
const POSITIONAL_TAB_ALIGNMENTS = { left: 0, center: 1, right: 2 };

// What a positional tab's w:relativeTo measures its position between: the margins, or the paragraph's indents
const POSITIONAL_TAB_BASES = ['margin', 'indent'];

// Decimal places of a point that tell two tab stop positions apart (see tabStopKey)
const TAB_POSITION_PRECISION = 6;

// Line rules (w:spacing w:lineRule) lineSpacing() can't express, so their paragraphs get single spacing
const LOST_LINE_RULES = ['exact', 'atLeast'];

// Run items a header or footer paragraph keeps: page breaks and note references have no place there
const HEADER_FOOTER_RUN_TYPES = ['text', 'tab', 'break', 'image'];

// Start of the VML shape id Word gives a watermark it inserts in a header (Design › Watermark):
// a picture watermark, and a text one (a WordArt shape). The UDF's page background (<bgImage>)
// isn't written, and a watermark isn't a picture in the header's text.
const WATERMARK_SHAPE_IDS = /^(?:WordPictureWatermark|PowerPlusWaterMarkObject)/;

// Table edges a w:tblBorders sets, each under the names Word writes for it (start and end are
// the newer names of left and right)
const TABLE_EDGES = {
    top: ['top'],
    left: ['left', 'start'],
    bottom: ['bottom'],
    right: ['right', 'end'],
    insideH: ['insideH'],
    insideV: ['insideV']
};

// Table alignments (w:tblPr/w:jc w:val) that don't put the table at the left margin. left, start
// and none are the default; the UDF's <table> has no alignment (see tablePlacement)
const MOVED_TABLE_ALIGNMENTS = ['center', 'right', 'end'];

// How far a table's indent (w:tblInd, in twips) may be from 0 before it is reported (see
// tablePlacement): ⅛ in. Word 2007–2010 indent a table by -108 or -115 twips by default, only so
// that the cell text lines up with the margin.
const TABLE_INDENT_TOLERANCE = 180;

// The tallest minimum row height (w:trPr/w:trHeight with w:hRule atLeast, or none) not reported
// as rowHeights, in twips: 1 cm. A row of text already fills a smaller one.
const ROW_MIN_HEIGHT_TOLERANCE = 567;

// The cell margins Word gives a table that sets none (Word's Normal Table style), in twips, by side:
// 0.19 cm left and right, none top and bottom. A cell whose margin on a side, resolved through its
// w:tcMar, the table's w:tblCellMar and the table style chain's, differs from this by more than
// CELL_MARGIN_TOLERANCE twips (about 0.5 mm) is reported (cellLayout): the UDF has no cell padding.
const DEFAULT_CELL_MARGINS = { top: 0, left: 108, bottom: 0, right: 108 };
const CELL_MARGIN_TOLERANCE = 28;
// The sides of a cell margin (w:tcMar, w:tblCellMar), each under the names Word writes for it
// (start and end are the newer names of left and right)
const CELL_MARGIN_SIDES = { top: ['top'], left: ['left', 'start'], bottom: ['bottom'], right: ['right', 'end'] };

// The w:tblLook flags (ECMA-376 17.4.56) and the bit each has in the Word 2007 hex w:val, which
// Word still writes alongside the attributes and older files have alone
const TABLE_LOOK_BITS = {
    firstRow: 0x0020,
    lastRow: 0x0040,
    firstColumn: 0x0080,
    lastColumn: 0x0100,
    noHBand: 0x0200,
    noVBand: 0x0400
};

// The w:tblLook Word gives a table that has none (MS-OI29500 2.1.160): header row, first column,
// horizontal banding
const WORD_DEFAULT_TABLE_LOOK = 0x04A0;

// The parts of a w:tblStylePr the converter doesn't apply: one with any of them non-empty counts
// for tableStyleConditional (its w:rPr, w:pPr, w:tcPr/w:shd and w:tcPr/w:tcBorders are applied;
// any other w:tcPr child isn't)
const UNAPPLIED_CONDITIONAL_PARTS = ['tblPr'];

// The w:tcPr children of a w:tblStylePr the converter applies (see readConditionalFormats)
const APPLIED_CONDITIONAL_CELL_PARTS = ['shd', 'tcBorders'];

// The conditional formats whose region is a group of rows, and those whose region is a group of
// columns (see conditionalCellBorders); a corner cell's region is the cell itself
const ROW_REGION_FORMATS = ['firstRow', 'lastRow', 'band1Horz', 'band2Horz'];
const COLUMN_REGION_FORMATS = ['firstCol', 'lastCol', 'band1Vert', 'band2Vert'];

// The order Word layers a table style's conditional formats (w:tblStylePr w:type) in, each later
// one overriding the properties set by those before it. ECMA-376 Part 1 17.7.6.6 lists whole
// table, column banding, row banding, first and last row, first and last column, then the corner
// cells; MS-OI29500 2.1.252 says Office applies row banding, column banding, first and last
// column, first and last row, then the corner cells, which is what Word shows, so that order is
// used. A wholeTable w:tblStylePr isn't among them: Word doesn't apply it, and drops it on save
// (MS-OI29500 on 17.18.89, ST_TblStyleOverrideType); the style's direct w:rPr and w:tcPr format
// the whole table
const CONDITIONAL_FORMAT_ORDER = ['band1Horz', 'band2Horz', 'band1Vert', 'band2Vert',
    'firstCol', 'lastCol', 'firstRow', 'lastRow', 'nwCell', 'neCell', 'swCell', 'seCell'];

// Cell edges a w:tcBorders sets
const CELL_EDGES = {
    top: TABLE_EDGES.top,
    left: TABLE_EDGES.left,
    bottom: TABLE_EDGES.bottom,
    right: TABLE_EDGES.right
};

// Border values (ST_Border) that draw no line
const NO_BORDER_VALUES = ['none', 'nil'];

// Sentinel for a conditional border's w:val="nil", which suppresses an opposing lower-layer
// border on a shared edge (MS-OI29500 2.1.169), unlike w:val="none" which lets it show
const NIL_BORDER = Symbol('nil');

// Text of an equation part that needs no parentheses around it in linear form (see mathOperand):
// one run of letters or digits, or a decimal number
const SIMPLE_MATH_OPERAND = /^(?:[\p{L}\p{N}]+|\p{N}+(?:[.,]\p{N}+)+)$/u;

// Word ML elements inside an equation that show no text: run properties, and deleted or moved-away runs
const MATH_SKIPPED_WORD_ELEMENTS = ['rPr', 'del', 'moveFrom'];

const COMPOUND_FILE_SIGNATURE = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

// Name of the stream an encrypted OOXML package keeps its encryption parameters in (MS-OFFCRYPTO 2.3.4)
const ENCRYPTION_INFO_STREAM = 'EncryptionInfo';

// Compound file sector number that ends a chain, and the "no entry" directory ID (MS-CFB 2.1)
const COMPOUND_END_OF_CHAIN = 0xFFFFFFFE;
const COMPOUND_NO_STREAM = 0xFFFFFFFF;

// Relationship from the package to its main part: transitional, then Strict OOXML
const OFFICE_DOCUMENT_RELATIONSHIPS = [
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
    'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument'
];

// Relationship types from the main document part to the supporting parts read here
const PART_RELATIONSHIP_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

// WordprocessingML namespace of a document saved as Strict Open XML (ECMA-376 Part 1, Strict)
const STRICT_WORD_NS = 'http://purl.oclc.org/ooxml/wordprocessingml/main';

// Messages for the parse failures the app explains; error.code tells them apart
const PARSE_FAILURES = {
    corrupt: 'The Word document is damaged: its main document part is missing or not well-formed.',
    encrypted: 'The Word document is password-protected.',
    embeddedOnly: 'The Word document has no text of its own: its content is embedded by another program (w:altChunk).',
    legacyDoc: 'The file is a Word 97-2003 document (.doc), not a .docx.',
    strict: 'The Word document is saved as Strict Open XML, which is not supported.',
    tooLarge: 'The Word document is too large to convert: its parts decompress past the size limit.'
};

// Most bytes one part of the .docx may decompress to, and all the parts one parse reads
// together. A petition is far below both: they only stop a zip bomb, or a damaged size
// field, from running the tab out of memory.
const MAX_PART_BYTES = 100 * 1024 * 1024;
const MAX_TOTAL_BYTES = 300 * 1024 * 1024;

// Codes of the conversion findings parse() reports, in the order it lists them: content the
// conversion drops or simplifies, so the user can fix it in Word before filing
const FINDING_CODES = ['headersFooters', 'headerFooterOnEveryPage', 'comments', 'hiddenText', 'nestedTables', 'missingImage', 'unsupportedImage',
    'damagedImage', 'croppedImages', 'rotatedImages', 'pictureEffects', 'unconvertedDrawing', 'groupedDrawings', 'notesMoved', 'endnotesMoved', 'noteNumbering', 'noteTables', 'lineSpacing', 'tabStops', 'positionalTabs', 'marginIndents', 'symbols', 'tableBorders',
    'tablePlacement', 'tableStyleConditional', 'rowHeights', 'cellLayout', 'tableShading', 'verticalText', 'equations', 'embeddedContent', 'trackedChanges',
    'sectionLayout', 'paperSize', 'pageDecorations', 'pageLayout', 'subscript', 'doubleStrikethrough', 'underlineStyles', 'listMarkers', 'paragraphBorders', 'paragraphShading',
    'textFrames', 'textBoxes', 'floatingImages', 'dropCaps', 'joinedParagraphs', 'characterSpacing', 'characterBorders', 'textEffects', 'hyperlinks', 'formFields',
    'placeholderText', 'mergeFields', 'fieldResults', 'fieldNumbering', 'phoneticGuides', 'unrecognizedContent'];

// What a legacy check box form field (FORMCHECKBOX) is written as, checked and unchecked
const CHECKED_BOX = '\u2612';
const UNCHECKED_BOX = '\u2610';

// The scheme a link's address starts with (http://, https://, ftp://, ..., or mailto:), left off its
// hyperlinks example and when checking whether the link's text shows the address
const LINK_SCHEME = /^(?:[a-z][a-z0-9+.-]*:\/\/|mailto:)/i;

// Run content that adds to a link's shown text (see unshownLinkAddresses), besides the whitespace
// elements: text, symbols and non-breaking hyphens
const LINK_TEXT_ELEMENTS = ['t', 'sym', 'noBreakHyphen'];

// Switches of a HYPERLINK field instruction that take an argument (ECMA-376 Part 1, 17.16.5.25): the
// bookmark (\l), the tooltip (\o) and the target frame (\t). The others (\m, \n) take none.
const HYPERLINK_SWITCHES_WITH_ARGUMENT = ['\\l', '\\o', '\\t'];

// Field codes (the first word of a field's instruction) whose result Word recalculates, which a body
// field is reported for (fieldResults): page numbers, cross-references and sequence numbers, which the
// UYAP editor's own pagination can make wrong, tables of contents, authorities and indexes, and dates
const RECALCULATED_FIELDS = ['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION', 'PAGEREF', 'REF', 'NOTEREF', 'STYLEREF', 'SEQ',
    'TOC', 'TOA', 'INDEX', 'DATE', 'TIME'];

// Field codes whose display text, the instruction after the code and its first argument, Word shows
// when the field stores no result (see addDisplayFieldResults): a type-over prompt (MACROBUTTON
// NoMacro [Davacı adı]) and a jump to a bookmark (GOTOBUTTON _Ref1 Ek-1)
const DISPLAY_TEXT_FIELDS = ['MACROBUTTON', 'GOTOBUTTON'];

// Field codes that number paragraphs, whose number Word computes as it draws the page and doesn't
// store as a result (ECMA-376 Part 1, 17.16.5.31 LISTNUM), reported as fieldNumbering
const NUMBERING_FIELDS = ['LISTNUM', 'AUTONUM', 'AUTONUMLGL', 'AUTONUMOUT'];

// Field codes of mail merge (ECMA-376 Part 1, 17.16.5), which a merge's main document holds: Word
// shows a MERGEFIELD as «Name», or with Preview Results on as one record's data, and the others
// insert an address block, a greeting line or a record's number, or move between records. The
// converted text is a template, not the petition to file, so these are reported (mergeFields).
const MERGE_FIELDS = ['MERGEFIELD', 'ADDRESSBLOCK', 'GREETINGLINE', 'MERGEREC', 'MERGESEQ', 'NEXT', 'NEXTIF', 'SKIPIF'];

// Run content that isn't content of a field's result (see recalculatedFields): the run's properties, the
// field's code, and a phonetic guide, whose base text runs count on their own
const NON_RESULT_ELEMENTS = ['rPr', 'fldChar', 'instrText', 'delInstrText', 'ruby'];

// Vertical alignments a run can have (w:vertAlign w:val, ST_VerticalAlignRun, ECMA-376 Part 1, 17.18.96).
// Superscript is written; subscript has no UDF attribute, so it stays on the baseline and is reported.
const VERTICAL_ALIGNMENTS = ['baseline', 'superscript', 'subscript'];

// Underline styles (w:u w:val, ST_Underline, ECMA-376 Part 1, 17.18.99) other than single and none.
// The UDF has one underline, so text with any of these is written underline="true", a single
// underline, and reported (underlineStyles).
const STYLED_UNDERLINES = ['words', 'double', 'thick', 'dotted', 'dottedHeavy', 'dash', 'dashedHeavy', 'dashLong',
    'dashLongHeavy', 'dotDash', 'dashDotHeavy', 'dotDotDash', 'dashDotDotHeavy', 'wave', 'wavyHeavy', 'wavyDouble'];

// The share of the pattern color (w:color) in each shading pattern (w:shd w:val, ST_Shd, ECMA-376
// Part 1, 17.18.78) other than clear, solid and nil: Word draws the pattern as dots or lines of that
// color over the fill (w:fill), which reads as the two colors mixed at that share (see patternShade).
// The percentage patterns use their percentage (pct12, pct37, pct62 and pct87 are 12.5%, 37.5%,
// 62.5% and 87.5%); the stripe and cross patterns use one third, the share LibreOffice's Writer
// import gives them (CellColorHandler in writerfilter/dmapper).
const SHADING_PATTERN_SHARES = {
    pct5: 0.05, pct10: 0.1, pct12: 0.125, pct15: 0.15, pct20: 0.2, pct25: 0.25, pct30: 0.3, pct35: 0.35,
    pct37: 0.375, pct40: 0.4, pct45: 0.45, pct50: 0.5, pct55: 0.55, pct60: 0.6, pct62: 0.625, pct65: 0.65,
    pct70: 0.7, pct75: 0.75, pct80: 0.8, pct85: 0.85, pct87: 0.875, pct90: 0.9, pct95: 0.95,
    horzStripe: 0.333, vertStripe: 0.333, reverseDiagStripe: 0.333, diagStripe: 0.333, horzCross: 0.333,
    diagCross: 0.333, thinHorzStripe: 0.333, thinVertStripe: 0.333, thinReverseDiagStripe: 0.333,
    thinDiagStripe: 0.333, thinHorzCross: 0.333, thinDiagCross: 0.333
};

// The edges of a paragraph's border (w:pBdr, ECMA-376 Part 1, 17.3.1.24): the box's four sides,
// the line between paragraphs with the same borders, and a bar beside it
const PARAGRAPH_BORDER_EDGES = ['top', 'left', 'bottom', 'right', 'between', 'bar'];

// Drop cap styles (w:framePr w:dropCap, ST_DropCap, ECMA-376 Part 1, 17.18.20) that make a paragraph a
// drop cap: its letter shown large at the start of the paragraph after it. A frame with any other
// w:dropCap, none, or none at all, is a text frame.
const DROP_CAP_STYLES = ['drop', 'margin'];

// The space, in points, Word gives a side of a paragraph with HTML auto spacing (w:beforeAutospacing,
// w:afterAutospacing), in place of its w:before or w:after (see applyAutoSpacing). By default it is
// 14 pt on either side, the value LibreOffice's Word import uses (DomainMapper.cxx, case
// LN_CT_Spacing_beforeAutospacing: 280 twips; SwWW8ImplReader::GetParagraphAutoSpace). With the
// compatibility option w:doNotUseHTMLParagraphAutoSpacing it is a fixed 5 pt before and 10 pt after,
// as ECMA-376 Part 1 defines it (17.15.3, doNotUseHTMLParagraphAutoSpacing) (LibreOffice uses 5 pt on both sides there).
const HTML_AUTO_SPACE = { before: 14, after: 14 };
const FIXED_AUTO_SPACE = { before: 5, after: 10 };

// The smallest character spacing (w:spacing in a w:rPr), in points either way, that is reported
// (characterSpacing). Word's built-in Title style condenses its text by half a point, which stays below it.
const MIN_REPORTED_CHARACTER_SPACING = 1;

// Border line styles (w:val) that draw nothing
const INVISIBLE_BORDER_STYLES = ['nil', 'none'];

// The edges of a page border (w:pgBorders, ECMA-376 Part 1, 17.6.10)
const PAGE_BORDER_EDGES = ['top', 'left', 'bottom', 'right'];

// A section's vertical alignment of the text on its pages (w:sectPr/w:vAlign w:val, ST_VerticalJc,
// ECMA-376 Part 1, 17.18.101) other than top, the default: the UDF has none, so the text of such a
// section starts at the top of the page and is reported (pageLayout)
const MOVED_PAGE_ALIGNMENTS = ['center', 'bottom', 'both'];

// Cell text directions (w:tcPr/w:textDirection w:val, ST_TextDirection, ECMA-376 Part 1, 17.18.93) that
// run the text vertically, by their transitional names and their later (strict) ones: top to bottom
// with the lines right to left (tbRl / rl, tbRlV / rlV) or left to right (tbLrV / lrV), and bottom to
// top (btLr / lr). The horizontal ones are lrTb / tb and lrTbV / tbV. The UDF has no text direction, so such a cell's text is written
// horizontally and reported (verticalText).
const VERTICAL_TEXT_DIRECTIONS = ['tbRl', 'btLr', 'tbRlV', 'tbLrV', 'rl', 'lr', 'rlV', 'lrV'];

// Section start types (a w:sectPr's w:type, which says how that section starts after the previous
// one) that start the section on a new page. A missing w:type means nextPage. oddPage and evenPage
// are written as a plain page break and reported (sectionLayout): Word may add a blank page there.
const PAGE_SECTION_STARTS = ['nextPage', 'oddPage', 'evenPage'];
const PARITY_SECTION_STARTS = ['oddPage', 'evenPage'];

// The w:pgSz and w:pgMar attributes a section's page setup is compared on (see sectionLayoutDiffers)
const PAGE_SIZE_ATTRIBUTES = ['w:w', 'w:h'];
const PAGE_MARGIN_ATTRIBUTES = ['w:top', 'w:right', 'w:bottom', 'w:left'];

// A4 in twips, width and height (210 × 297 mm): the only paper size the UDF documents
// (<pageFormat mediaSizeName="1">), so the only one the generator writes. A final section whose page
// differs from it, either way round, by more than PAPER_SIZE_TOLERANCE twips (about 1 mm, so other
// writers' rounding of A4 still counts as A4) is reported (paperSize).
const A4_TWIPS = [11906, 16838];
const PAPER_SIZE_TOLERANCE = 57;
// Paper sizes a paperSize example names, width and height in twips, matched either way round within
// PAPER_SIZE_TOLERANCE: US Letter (8.5 × 11 in), Legal (8.5 × 14 in), A3 (297 × 420 mm),
// A5 (148 × 210 mm), JIS B5 (182 × 257 mm) and Executive (7.25 × 10.5 in)
const NAMED_PAPER_SIZES = [['Letter', 12240, 15840], ['Legal', 12240, 20160], ['A3', 16838, 23811],
    ['A5', 8391, 11906], ['B5 (JIS)', 10318, 14570], ['Executive', 10440, 15120]];

// Track Changes revision marks inside a paragraph, its runs and its paragraph mark: inserted, deleted
// and moved content (w:ins, w:del, w:moveTo, w:moveFrom, which also mark a paragraph mark in
// w:pPr/w:rPr and inserted numbering in w:numPr), and formatting, numbering and section changes
const PARAGRAPH_REVISION_ELEMENTS = ['ins', 'del', 'moveTo', 'moveFrom', 'rPrChange', 'pPrChange', 'numberingChange',
    'sectPrChange'];
// In a row's w:trPr: an inserted or deleted row, or a row formatting change
const ROW_REVISION_ELEMENTS = ['ins', 'del', 'trPrChange'];
// In a cell's w:tcPr: an inserted, deleted or merged cell, or a cell formatting change
const CELL_REVISION_ELEMENTS = ['cellIns', 'cellDel', 'cellMerge', 'tcPrChange'];
// In w:pPr/w:rPr: a deleted or moved-away paragraph mark, which Word's Accept All removes
const DELETED_MARK_ELEMENTS = ['del', 'moveFrom'];
// Inline wrappers whose runs a document with every change accepted doesn't have
const DELETED_RUN_WRAPPERS = ['del', 'moveFrom'];

// The WordprocessingML elements the converter knows at each content level, from ECMA-376 Part 1's
// content models. Any other w: element where content is written is reported (unrecognizedContent):
// the legacy date and page number blocks (w:dayLong, w:pgNum, ...), a master document's
// subdocument (w:subDoc), ink (w:contentPart), and whatever nobody has met yet.
// Range markup (EG_RangeMarkupElements): bookmarks, comment and move ranges, custom XML revision ranges
const RANGE_MARKUP_ELEMENTS = ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd',
    'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
    'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd',
    'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd', 'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd'];
// EG_RunLevelElements, allowed at block and paragraph level: proofing and permission marks, range
// markup and revisions (an equation, m:oMath, is in another namespace)
const RUN_LEVEL_ELEMENTS = ['proofErr', 'permStart', 'permEnd', ...RANGE_MARKUP_ELEMENTS, 'ins', 'del', 'moveFrom', 'moveTo'];
// Block level (EG_BlockLevelElts) in a body, cell, text box, header, footer or note, as contentChildren
// passes them on: with a cell's w:tcPr, the body's w:sectPr and a custom XML wrapper's w:customXmlPr
const BLOCK_CONTENT_ELEMENTS = ['p', 'tbl', 'sdt', 'customXml', 'altChunk', 'sectPr', 'tcPr', 'customXmlPr', ...RUN_LEVEL_ELEMENTS];
// Block-level elements that show nothing and don't separate two paragraphs, so a paragraph whose mark is hidden
// is joined across them (see parseParagraphAt): range markup such as bookmarks, and custom XML's properties
const JOIN_TRANSPARENT_ELEMENTS = [...RUN_LEVEL_ELEMENTS, 'customXmlPr'];
// Paragraph level (EG_PContent), with the paragraph's w:pPr and the properties of its wrappers
const PARAGRAPH_CONTENT_ELEMENTS = ['pPr', 'r', 'hyperlink', 'fldSimple', 'fldData', 'smartTag', 'smartTagPr', 'customXml',
    'customXmlPr', 'sdt', 'sdtPr', 'sdtEndPr', 'sdtContent', 'dir', 'bdo', ...RUN_LEVEL_ELEMENTS];
// Paragraph-level wrappers whose runs are written (see paragraphRuns): links, simple fields, smart
// tags, custom XML, content controls, text direction, and inserted or moved-here text
const PARAGRAPH_WRAPPER_ELEMENTS = ['hyperlink', 'fldSimple', 'smartTag', 'customXml', 'sdt', 'sdtContent', 'dir', 'bdo', 'ins', 'moveTo'];
// Run level (EG_RunInnerContent), with the run's w:rPr
const RUN_CONTENT_ELEMENTS = ['rPr', 't', 'delText', 'instrText', 'delInstrText', 'tab', 'ptab', 'br', 'cr', 'sym',
    'noBreakHyphen', 'softHyphen', 'fldChar', 'ruby', 'drawing', 'pict', 'object', 'footnoteReference', 'endnoteReference',
    'footnoteRef', 'endnoteRef', 'separator', 'continuationSeparator', 'annotationRef', 'commentReference',
    'lastRenderedPageBreak'];

// How many location hints a finding keeps, and how long each may be
const MAX_FINDING_EXAMPLES = 3;
const MAX_EXAMPLE_LENGTH = 40;

// How many located occurrences (an example and where it is) a finding keeps
const MAX_FINDING_OCCURRENCES = 5;

// How many levels of tables are written as tables, the body's own table included: by default a
// table in a cell of a table in a cell of a body table is the deepest. A table nested deeper is
// flattened into its cell's paragraphs and reported (nestedTables). 1 flattens every nested table.
const MAX_TABLE_DEPTH = 3;

// The most columns a Word table has. A row's skipped grid columns (w:gridBefore, w:gridAfter) are
// clamped to it when the table has no w:tblGrid, so a huge value can't make a huge row.
const MAX_TABLE_COLUMNS = 63;

// Outline levels (w:outlineLvl w:val) that make a paragraph a heading: 0 to 8 are Word's
// heading levels 1 to 9, and 9 is body text
const MAX_HEADING_OUTLINE_LEVEL = 8;

// Longest text a paragraph without an outline level may have and still count as a heading
// when it is all bold or all upper case (see isPetitionHeading)
const MAX_PETITION_HEADING_LENGTH = 80;

// Picture formats, told apart by their leading bytes rather than the part's file extension.
// UDF documents only PNG and JPEG. WebP is a RIFF file whose form type "WEBP" sits at byte 8
// (see imageFormat). EMF starts with an EMR_HEADER record (type 1) whose
// signature " EMF" sits at byte 40; WMF either starts with a placeable header or with a
// METAHEADER of type 1 or 2 and header size 9.
const IMAGE_SIGNATURES = [
    ['PNG', [0x89, 0x50, 0x4E, 0x47]],
    ['JPEG', [0xFF, 0xD8, 0xFF]],
    ['GIF', [0x47, 0x49, 0x46, 0x38]],
    ['BMP', [0x42, 0x4D]],
    ['TIFF', [0x49, 0x49, 0x2A, 0x00]],
    ['TIFF', [0x4D, 0x4D, 0x00, 0x2A]],
    ['WMF', [0xD7, 0xCD, 0xC6, 0x9A]],
    ['WMF', [0x01, 0x00, 0x09, 0x00]],
    ['WMF', [0x02, 0x00, 0x09, 0x00]]
];
const SUPPORTED_IMAGE_FORMATS = ['PNG', 'JPEG'];
// Formats UDF doesn't define but every supported browser decodes: such a picture is written as
// PNG by the canvas pass (see transformPictures), keeping its transparency, or as JPEG (CMYK_JPEG)
const CONVERTIBLE_IMAGE_FORMATS = ['GIF', 'BMP', 'WebP', 'JPEG (CMYK)'];
// A JPEG in four print colors, as logos made for print are: browsers draw it, but Java's Swing image
// loader doesn't, so the canvas pass writes it as an ordinary JPEG
const CMYK_JPEG = 'JPEG (CMYK)';

// The edges of a DrawingML picture's crop (a:srcRect, ECMA-376 Part 4, ST_Percentage), as
// either integer thousandths of a percent (r="50000") or a percentage string (r="50%"), both
// hiding the picture's right half
const CROP_EDGES = [['left', 'l'], ['top', 't'], ['right', 'r'], ['bottom', 'b']];
const CROP_UNITS = 100000;

// The crop attributes of a VML picture's v:imagedata
const VML_CROP_EDGES = [['left', 'cropleft'], ['top', 'croptop'], ['right', 'cropright'], ['bottom', 'cropbottom']];

// The MIME type a picture is decoded from in the canvas pass, by format (a PNG or JPEG is also
// written back as it), and the quality such a JPEG is written at
const CROP_MIME_TYPES = { PNG: 'image/png', JPEG: 'image/jpeg', GIF: 'image/gif', BMP: 'image/bmp', WebP: 'image/webp',
    [CMYK_JPEG]: 'image/jpeg' };
const CROPPED_JPEG_QUALITY = 0.92;

// The most pixels a canvas may have when it has to be larger than the picture (a crop padded outward,
// a turn by any angle): beyond it the picture is drawn smaller
const MAX_CANVAS_PIXELS = 40 * 1000 * 1000;

// Bytes; no PNG or JPEG is shorter
const SMALLEST_PICTURE = 57;

// The EXIF tag (TIFF IFD0) that says how a camera was held
const ORIENTATION_TAG = 0x0112;

// A DrawingML angle's units (ST_Angle, 60000ths of a degree), a full turn and a quarter turn in them
const ANGLE_UNITS = 60000;
const FULL_TURN = 360 * ANGLE_UNITS;
const QUARTER_TURN = 90 * ANGLE_UNITS;
// A hundredth of a degree: conversions between units leave turns this far off (rot="16200001"), and
// redrawing the picture for them would only blur it
const TURN_ROUNDING = ANGLE_UNITS / 100;

// A picture that isn't turned or flipped
const NO_TURN = Object.freeze({ rotation: 0, flipH: false, flipV: false });

// The cosine and sine of each quarter turn, exactly, so the canvas maps pixel to pixel
const QUARTER_TURN_COS_SIN = { 0: [1, 0], 90: [0, 1], 180: [-1, 0], 270: [0, -1] };

/**
 * The crop a DrawingML picture shows: the a:srcRect beside its a:blip, as fractions of the
 * source picture cut off each edge
 * @param {Element} blip - The picture's a:blip
 * @returns {{left: number, top: number, right: number, bottom: number}|null} null when the
 *   picture isn't cropped: no a:srcRect, or every edge 0. An edge that is missing or unreadable is 0.
 */
function pictureCrop(blip) {
    const srcRect = Array.from(blip.parentElement ? blip.parentElement.children : [])
        .find(el => el.namespaceURI === DRAWING_NS && el.localName === 'srcRect');
    if (!srcRect) return null;
    const crop = {};
    for (const [edge, attribute] of CROP_EDGES) {
        const match = /^([+-]?(?:\d+(?:\.\d+)?|\.\d+))(%?)$/.exec((srcRect.getAttribute(attribute) || '').trim());
        crop[edge] = match ? (Number(match[1]) / (match[2] ? 100 : CROP_UNITS)) || 0 : 0;
    }
    return CROP_EDGES.some(([edge]) => crop[edge] !== 0) ? crop : null;
}

/**
 * Whether a crop can be applied: it leaves something. An edge may be negative, which pads the
 * picture outward with blank space.
 * @param {{left: number, top: number, right: number, bottom: number}} crop - See pictureCrop
 * @returns {boolean}
 */
function isApplicableCrop(crop) {
    return crop.left + crop.right < 1 && crop.top + crop.bottom < 1;
}

/**
 * The a:xfrm of the shape properties that hold a DrawingML picture's a:blipFill: a pic:pic keeps
 * it in its own pic:spPr; a shape filled with a picture keeps the a:blipFill in its spPr, beside
 * the a:xfrm
 * @param {Element} blip - The picture's a:blip
 * @returns {Element|null}
 */
function pictureTransform(blip) {
    const blipFill = blip.parentElement;
    const holder = blipFill && blipFill.parentElement;
    if (!holder) return null;
    const shapeProperties = holder.localName === 'spPr' ? holder : Array.from(holder.children).find(el => el.localName === 'spPr');
    return (shapeProperties && childElement(shapeProperties, 'xfrm', DRAWING_NS)) || null;
}

/**
 * The cx and cy of a DrawingML a:ext or a:chExt, in EMUs
 * @param {Element|null} extent
 * @returns {{cx: number, cy: number}|null} null when either is missing, unreadable or not positive
 */
function drawingExtent(extent) {
    if (!extent) return null;
    const read = name => {
        const value = (extent.getAttribute(name) || '').trim();
        return /^\d+$/.test(value) ? Number(value) : NaN;
    };
    const cx = read('cx');
    const cy = read('cy');
    return cx > 0 && cy > 0 ? { cx, cy } : null;
}

/**
 * A picture's size in points, whole and at least 1, from what the document says. A stated side is
 * used when it is a positive number within MAX_PICTURE_SIDE. When either isn't, both come from the
 * picture's own shape properties, if they are usable; else a side stated as 0 is 1 point, and any
 * other takes the picture's proportions, or its own size at 96 pixels per inch.
 * @param {{width: number, height: number}} stated - Points; NaN for a missing or unreadable side
 * @param {{width: number, height: number}|null} own - The size in the picture's a:xfrm, in points
 * @param {{width: number, height: number}|null} pixels - The bitmap's size, when it is known
 * @returns {{width: number, height: number, guessed: boolean}} guessed: whether the document
 *   doesn't really give the size, so it may differ from what Word shows
 */
function pictureSize(stated, own, pixels) {
    const usable = side => Number.isFinite(side) && side > 0 && side <= MAX_PICTURE_SIDE;
    const whole = side => Math.max(1, Math.round(Math.min(side, MAX_PICTURE_SIDE)));
    if (usable(stated.width) && usable(stated.height)) {
        return { width: whole(stated.width), height: whole(stated.height), guessed: false };
    }
    if (own && usable(own.width) && usable(own.height)) {
        return { width: whole(own.width), height: whole(own.height), guessed: stated.width === 0 || stated.height === 0 };
    }
    const side = (name, other) => {
        if (usable(stated[name])) return whole(stated[name]);
        if (stated[name] === 0) return 1;
        if (!pixels) return DEFAULT_IMAGE_SIZE;
        return whole(usable(stated[other]) ? stated[other] * pixels[name] / pixels[other] : pixels[name] * POINTS_PER_PIXEL);
    };
    return { width: side('width', 'height'), height: side('height', 'width'), guessed: true };
}

/**
 * A DrawingML extent's cx and cy (wp:extent, a:ext) in points
 * @param {Element|null|undefined} extent
 * @returns {{width: number, height: number}} NaN for a side that is missing or not a number
 */
function extentPoints(extent) {
    const read = name => {
        const value = ((extent && extent.getAttribute(name)) || '').trim();
        return /^[+-]?\d+(?:\.\d+)?$/.test(value) ? Number(value) / EMUS_PER_POINT : NaN;
    };
    return { width: read('cx'), height: read('cy') };
}

/**
 * The group (wpg:wgp), drawing canvas (wpc:wpc) or locked canvas (lc:lockedCanvas) a w:drawing shows, if its graphic is one: a
 * child of its a:graphicData, or of the branch alternateContentBranch picks of an
 * mc:AlternateContent there
 * @param {Element} drawing - The w:drawing
 * @returns {Element|null}
 */
function drawingGroup(drawing) {
    const graphicData = drawing.getElementsByTagNameNS(DRAWING_NS, 'graphicData')[0];
    const payload = element => {
        if (element.namespaceURI !== MARKUP_COMPATIBILITY_NS || element.localName !== 'AlternateContent') return [element];
        const branch = alternateContentBranch(element);
        return branch ? Array.from(branch.children).flatMap(payload) : [];
    };
    return (graphicData && Array.from(graphicData.children).flatMap(payload).find(el =>
        (el.namespaceURI === WORDPROCESSING_GROUP_NS && el.localName === 'wgp') ||
        (el.namespaceURI === WORDPROCESSING_CANVAS_NS && el.localName === 'wpc') ||
        (el.namespaceURI === LOCKED_CANVAS_NS && el.localName === 'lockedCanvas'))) || null;
}

/**
 * Whether an a:blip is the picture of a picture (pic:pic, or a:pic in a locked canvas) or of a shape filled with one (its
 * spPr's a:blipFill), not a canvas's or group's background, a fill overlay effect or another
 * bitmap used in a picture's formatting
 * @param {Element} blip
 * @returns {boolean}
 */
function isPrimaryPicture(blip) {
    const blipFill = blip.parentElement;
    const holder = blipFill && blipFill.localName === 'blipFill' ? blipFill.parentElement : null;
    return Boolean(holder) && (([PICTURE_NS, DRAWING_NS].includes(holder.namespaceURI) && holder.localName === 'pic') || holder.localName === 'spPr');
}

/**
 * The outermost v:group holding a VML element below an ancestor
 * @param {Element} element
 * @param {Element} ancestor - Where to stop looking
 * @returns {Element|null} null when no v:group holds it
 */
function outermostVmlGroup(element, ancestor) {
    let group = null;
    for (let el = element.parentElement; el && el !== ancestor; el = el.parentElement) {
        if (el.namespaceURI === VML_NS && el.localName === 'group') group = el;
    }
    return group;
}

/**
 * Whether a VML element is inside a v:group below an ancestor
 * @param {Element} element
 * @param {Element} ancestor - Where to stop looking
 * @returns {boolean}
 */
function isInVmlGroup(element, ancestor) {
    return outermostVmlGroup(element, ancestor) !== null;
}

/**
 * Whether a VML shape is the background Word writes as the first shape of a drawing canvas in VML
 * (v:group editas="canvas"), which shows nothing of the document's own
 * @param {Element} shape - A child of a v:group
 * @returns {boolean}
 */
function isVmlCanvasBackground(shape) {
    const group = shape.parentElement;
    if (!group || (group.getAttribute('editas') || '').trim().toLowerCase() !== 'canvas') return false;
    const first = Array.from(group.children).find(child => child.namespaceURI === VML_NS && VML_SHAPE_ELEMENTS.includes(child.localName));
    return first === shape;
}

/**
 * The size a picture in a DrawingML group or drawing canvas is shown at: its own a:xfrm/a:ext,
 * scaled through each group holding it (its wpg:grpSpPr/a:xfrm's a:ext over a:chExt, which maps
 * the group's child coordinates onto its box in its parent's). A drawing canvas's children are
 * in EMUs already. A picture turned sideways (90 or 270 degrees), itself or by a group inside the one
 * scaling it, shows its a:ext's width along that group's vertical axis, so each side takes the other
 * axis's scale; its width and height are swapped once the turn is applied, as for a lone picture (see
 * transformPictures).
 * @param {Element} blip - The picture's a:blip
 * @param {Element} drawing - The w:drawing holding the group, where to stop looking
 * @returns {{width: number, height: number}|null} Rounded points, at least 1; null when the
 *   picture has no readable a:ext
 */
function groupedPictureSize(blip, drawing) {
    const xfrm = pictureTransform(blip);
    const own = drawingExtent(xfrm && childElement(xfrm, 'ext', DRAWING_NS));
    if (!own) return null;
    let scaleX = 1;
    let scaleY = 1;
    let turn = xfrmTurn(xfrm);
    for (const groupXfrm of groupTransforms(blip, drawing)) {
        const sideways = isSideways(turn.units);
        turn = turnWithin(turn, xfrmTurn(groupXfrm));
        const outer = drawingExtent(childElement(groupXfrm, 'ext', DRAWING_NS));
        const inner = drawingExtent(childElement(groupXfrm, 'chExt', DRAWING_NS));
        if (!outer || !inner) continue;
        const horizontal = outer.cx / inner.cx;
        const vertical = outer.cy / inner.cy;
        scaleX *= sideways ? vertical : horizontal;
        scaleY *= sideways ? horizontal : vertical;
    }
    // A side under half a point is written 1 point long, not left to the drawing's extent
    const width = Math.max(1, Math.round(own.cx * scaleX / EMUS_PER_POINT));
    const height = Math.max(1, Math.round(own.cy * scaleY / EMUS_PER_POINT));
    return width <= MAX_PICTURE_SIDE && height <= MAX_PICTURE_SIDE ? { width, height } : null;
}

/**
 * The a:xfrm of each DrawingML group holding a picture, innermost first
 * @param {Element} blip - The picture's a:blip
 * @param {Element} drawing - The w:drawing, where to stop looking
 * @returns {Array<Element>}
 */
function groupTransforms(blip, drawing) {
    const transforms = [];
    for (let el = blip.parentElement; el && el !== drawing; el = el.parentElement) {
        const properties = Array.from(el.children).find(child => child.localName === 'grpSpPr');
        const xfrm = properties && childElement(properties, 'xfrm', DRAWING_NS);
        if (xfrm) transforms.push(xfrm);
    }
    return transforms;
}

/**
 * Whether a turn puts a picture's width along the vertical axis, or nearer to it than to the
 * horizontal one
 * @param {number} units - 60000ths of a degree, 0 up to a full turn
 * @returns {boolean}
 */
function isSideways(units) {
    return Math.round(units / QUARTER_TURN) % 2 === 1;
}

/**
 * A rotation brought into one full turn
 * @param {number} units - 60000ths of a degree
 * @returns {number} 0 up to, not including, FULL_TURN
 */
function normalTurn(units) {
    return ((units % FULL_TURN) + FULL_TURN) % FULL_TURN;
}

/**
 * The rotation and flips an a:xfrm gives. An unreadable rot counts as 0.
 * @param {Element|null} xfrm
 * @returns {{units: number, flipH: boolean, flipV: boolean}} units: clockwise 60000ths of a degree
 */
function xfrmTurn(xfrm) {
    const read = name => ((xfrm && xfrm.getAttribute(name)) || '').trim();
    const isOn = name => ['1', 'true', 'on'].includes(read(name).toLowerCase());
    return { units: /^[+-]?\d+$/.test(read('rot')) ? normalTurn(Number(read('rot'))) : 0, flipH: isOn('flipH'), flipV: isOn('flipV') };
}

/**
 * How something turned and flipped looks once the group holding it is turned and flipped too, as one
 * turn: flips first, then the rotation. A group flipped along one axis mirrors what is inside it, so
 * the rotation in it runs the other way.
 * @param {{units: number, flipH: boolean, flipV: boolean}} inner - See xfrmTurn
 * @param {{units: number, flipH: boolean, flipV: boolean}} group
 * @returns {{units: number, flipH: boolean, flipV: boolean}}
 */
function turnWithin(inner, group) {
    const mirrored = group.flipH !== group.flipV;
    return {
        units: normalTurn(group.units + (mirrored ? -inner.units : inner.units)),
        flipH: inner.flipH !== group.flipH,
        flipV: inner.flipV !== group.flipV
    };
}

/**
 * A turn as queueTransform takes it. One within TURN_ROUNDING of a quarter turn is that quarter turn.
 * @param {{units: number, flipH: boolean, flipV: boolean}} turn - See xfrmTurn
 * @returns {{rotation: number, quarter: boolean, flipH: boolean, flipV: boolean}|null} rotation in
 *   degrees clockwise, 0 up to 360; quarter when it is 0, 90, 180 or 270; null when nothing is
 *   turned or flipped
 */
function shownTurn({ units: exact, flipH, flipV }) {
    const quarters = Math.round(exact / QUARTER_TURN) * QUARTER_TURN;
    const units = Math.abs(exact - quarters) <= TURN_ROUNDING ? quarters % FULL_TURN : exact;
    return units || flipH || flipV ? { rotation: units / ANGLE_UNITS, quarter: units % QUARTER_TURN === 0, flipH, flipV } : null;
}

/**
 * How a DrawingML picture is turned and mirrored: the a:xfrm of the shape properties that hold
 * its a:blipFill (pic:pic/pic:spPr/a:xfrm), whose rot is clockwise in 60000ths of a degree and
 * whose flipH and flipV mirror it within its box, together with the turns and flips of the groups
 * holding it. DrawingML flips the picture first, then turns it about its centre (ECMA-376 Part 1,
 * 20.1.7.6).
 * @param {Element} blip - The picture's a:blip
 * @param {Element} drawing - The w:drawing holding it
 * @returns {{rotation: number, quarter: boolean, flipH: boolean, flipV: boolean}|null} See shownTurn
 */
function pictureTurn(blip, drawing) {
    return shownTurn(groupTransforms(blip, drawing).reduce((turn, xfrm) => turnWithin(turn, xfrmTurn(xfrm)),
        xfrmTurn(pictureTransform(blip))));
}

/**
 * The value of a property in a VML element's style attribute
 * @param {Element|null} element
 * @param {string} name - The property's lower-case name
 * @returns {string|null} Trimmed; null when the style doesn't have it
 */
function vmlStyleValue(element, name) {
    for (const declaration of ((element && element.getAttribute('style')) || '').split(';')) {
        const colon = declaration.indexOf(':');
        if (colon >= 0 && declaration.slice(0, colon).trim().toLowerCase() === name) return declaration.slice(colon + 1).trim();
    }
    return null;
}

/**
 * The rotation (clockwise degrees, or 65536ths of one with an fd suffix) and flip (x, y or both) of
 * a VML element's style
 * @param {Element} element
 * @returns {{units: number, flipH: boolean, flipV: boolean}} See xfrmTurn; units is NaN for a
 *   rotation that can't be read
 */
function vmlStyleTurn(element) {
    const flip = (vmlStyleValue(element, 'flip') || '').toLowerCase();
    const rotation = (vmlStyleValue(element, 'rotation') || '0').toLowerCase();
    const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(fd|deg)?$/.exec(rotation);
    const degrees = match ? Number(match[1]) / (match[2] === 'fd' ? 65536 : 1) : NaN;
    return { units: normalTurn(Math.round(degrees * ANGLE_UNITS)), flipH: flip.includes('x'), flipV: flip.includes('y') };
}

/**
 * How a VML picture is turned and mirrored: its shape's style, and those of the v:groups holding it.
 * Word gives a shape the same rotation and flips in VML as in DrawingML, so they combine the same way.
 * @param {Element} shape - The v:shape (or other VML element) that owns a v:imagedata
 * @param {Element} container - The w:pict or w:object holding it, where to stop looking
 * @returns {{turn: Object|null, readable: boolean}} turn: see shownTurn
 */
function vmlTurn(shape, container) {
    let turn = vmlStyleTurn(shape);
    for (let el = shape.parentElement; el && el !== container; el = el.parentElement) {
        if (el.namespaceURI === VML_NS && el.localName === 'group') turn = turnWithin(turn, vmlStyleTurn(el));
    }
    return Number.isFinite(turn.units) ? { turn: shownTurn(turn), readable: true } : { turn: null, readable: false };
}

/**
 * The crop of a VML picture: v:imagedata's cropleft, croptop, cropright and cropbottom, each a
 * fraction of the picture, 65536ths of one with an f suffix, or a percentage
 * @param {Element} imageData - The v:imagedata
 * @returns {{crop: {left: number, top: number, right: number, bottom: number}|null, readable: boolean}}
 *   crop is null when no edge is cropped, or when one can't be read
 */
function vmlCrop(imageData) {
    const crop = {};
    for (const [edge, attribute] of VML_CROP_EDGES) {
        const value = (imageData.getAttribute(attribute) || '').trim().toLowerCase();
        const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))([f%]?)$/.exec(value || '0');
        if (!match) return { crop: null, readable: false };
        crop[edge] = (Number(match[1]) / ({ f: 65536, '%': 100 }[match[2]] || 1)) || 0;
    }
    return { crop: VML_CROP_EDGES.some(([edge]) => crop[edge] !== 0) ? crop : null, readable: true };
}

/**
 * A DrawingML percentage (ST_Percentage and its kin): 1000ths of a percent, or a number with a %
 * sign, in 1000ths of a percent
 * @param {string|null} value - The attribute's value
 * @returns {number|null} null when it is missing or unreadable
 */
function drawingPercentage(value) {
    const match = /^([+-]?(?:\d+(?:\.\d+)?|\.\d+))(%?)$/.exec((value || '').trim());
    return match ? Number(match[1]) * (match[2] ? 1000 : 1) : null;
}

// The shape-property children that frame a picture whatever their content: a 3-D scene or body
const PICTURE_FRAME_3D = ['scene3d', 'sp3d'];

// The fills that make a picture's outline (a:ln) visible
const VISIBLE_LINE_FILLS = ['solidFill', 'gradFill', 'pattFill'];

// The a:blip effects the canvas pass can apply (see pictureColor): Grayscale and Black and White
const APPLICABLE_BLIP_EFFECTS = ['grayscl', 'biLevel'];

// Black and White's threshold when its thresh is missing or unreadable: half the luminance
const DEFAULT_BILEVEL_THRESHOLD = 0.5;

/**
 * The color change of a picture's that the canvas pass applies (see canvasCropImage): Word's
 * Grayscale (a:grayscl) or Black and White (a:biLevel, split at its thresh, ECMA-376 Part 1,
 * 20.1.8.11). With both, Black and White wins, as its result is already gray.
 * @param {Element} blip - The picture's a:blip
 * @returns {{color: 'grayscale'}|{color: 'biLevel', threshold: number}|null} threshold is a
 *   fraction of full luminance, 0 to 1; null when the picture has neither
 */
function pictureColor(blip) {
    const effects = Array.from(blip.children).filter(el => el.namespaceURI === DRAWING_NS);
    const biLevel = effects.find(el => el.localName === 'biLevel');
    if (biLevel) {
        const thresh = drawingPercentage(biLevel.getAttribute('thresh'));
        const threshold = thresh === null ? DEFAULT_BILEVEL_THRESHOLD : Math.min(Math.max(thresh / 100000, 0), 1);
        return { color: 'biLevel', threshold };
    }
    return effects.some(el => el.localName === 'grayscl') ? { color: 'grayscale' } : null;
}

/**
 * Whether a DrawingML picture has a color change, transparency or frame Word shows but the UDF
 * can't keep: an effect in its a:blip (Washout, Brightness, Recolor, Set Transparent Color,
 * Transparency; Grayscale and Black and White are left out, as the canvas pass applies them (see
 * pictureColor), and so is the a:extLst holding Word 2010+ artistic effects and color
 * corrections, as Word embeds their result as the picture itself), or in the shape properties
 * that hold it (see pictureTurn) a visible outline, a shadow, glow or other effect, a shape other
 * than a rectangle (Crop to Shape) or a 3-D scene. An a:lum with neither brightness nor contrast
 * and an a:alphaModFix at full opacity change nothing.
 * @param {Element} blip - The picture's a:blip
 * @returns {boolean}
 */
function hasPictureEffects(blip) {
    const drawingChildren = element => Array.from(element ? element.children : [])
        .filter(el => el.namespaceURI === DRAWING_NS);
    const blipEffect = drawingChildren(blip).some(effect => {
        if (effect.localName === 'extLst' || APPLICABLE_BLIP_EFFECTS.includes(effect.localName)) return false;
        if (effect.localName === 'lum') {
            return ['bright', 'contrast'].some(name => (drawingPercentage(effect.getAttribute(name)) || 0) !== 0);
        }
        if (effect.localName === 'alphaModFix') {
            const amount = drawingPercentage(effect.getAttribute('amt'));
            return amount !== null && amount !== 100000;
        }
        return true;
    });
    if (blipEffect) return true;

    const blipFill = blip.parentElement;
    const holder = blipFill && blipFill.parentElement;
    if (!holder) return false;
    const shapeProperties = holder.localName === 'spPr' ? holder
        : Array.from(holder.children).find(el => el.localName === 'spPr');
    return drawingChildren(shapeProperties).some(property => {
        switch (property.localName) {
        case 'ln':
            return drawingChildren(property).some(fill => VISIBLE_LINE_FILLS.includes(fill.localName));
        case 'effectLst':
        case 'effectDag':
            return property.children.length > 0;
        case 'prstGeom':
            return (property.getAttribute('prst') || 'rect').trim() !== 'rect';
        case 'custGeom':
            return true;
        default:
            return PICTURE_FRAME_3D.includes(property.localName);
        }
    });
}

/**
 * A VML boolean attribute's value
 * @param {Element|null} element
 * @param {string} name
 * @returns {boolean|null} null when it is missing or unreadable
 */
function vmlBoolean(element, name) {
    const value = ((element && element.getAttribute(name)) || '').trim().toLowerCase();
    if (['t', 'true', 'on', '1'].includes(value)) return true;
    if (['f', 'false', 'off', '0'].includes(value)) return false;
    return null;
}

/**
 * A VML number that may be fixed point: a number, or 65536ths of one with an f suffix
 * @param {string|null} value
 * @returns {number|null} null when it is missing or unreadable
 */
function vmlFixed(value) {
    const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(f?)$/.exec((value || '').trim().toLowerCase());
    return match ? Number(match[1]) / (match[2] ? 65536 : 1) : null;
}

/**
 * The color change of a VML picture's that the canvas pass applies (see pictureColor):
 * v:imagedata in black and white (bilevel, split at half the luminance) or grayscale
 * @param {Element} imageData - The v:imagedata
 * @returns {{color: 'grayscale'}|{color: 'biLevel', threshold: number}|null}
 */
function vmlPictureColor(imageData) {
    if (vmlBoolean(imageData, 'bilevel')) return { color: 'biLevel', threshold: DEFAULT_BILEVEL_THRESHOLD };
    return vmlBoolean(imageData, 'grayscale') ? { color: 'grayscale' } : null;
}

/**
 * Whether a VML picture has a color change, transparency or frame Word shows but the UDF can't
 * keep: v:imagedata with a gain, black level or gamma other than their defaults (Word's Washout
 * and Brightness/Contrast) or a chroma key (Set Transparent Color); or its shape with an outline
 * (stroked, or a v:stroke turned on; Word's picture shape type keeps it off unless one is set)
 * or a shadow. Grayscale and black and white are left out, as the canvas pass applies them (see
 * vmlPictureColor).
 * @param {Element} imageData - The v:imagedata
 * @returns {boolean}
 */
function hasVmlPictureEffects(imageData) {
    for (const [name, identity] of [['gain', 1], ['blacklevel', 0], ['gamma', 1]]) {
        const value = vmlFixed(imageData.getAttribute(name));
        if (value !== null && value !== identity) return true;
    }
    if ((imageData.getAttribute('chromakey') || '').trim()) return true;

    const shape = imageData.parentElement;
    if (!shape) return false;
    const vmlChild = name => Array.from(shape.children).find(el => el.namespaceURI === VML_NS && el.localName === name);
    const stroke = vmlChild('stroke');
    const strokeOn = vmlBoolean(stroke, 'on');
    if (strokeOn !== null ? strokeOn : vmlBoolean(shape, 'stroked')) return true;
    return Boolean(vmlBoolean(vmlChild('shadow'), 'on'));
}

/**
 * The format a picture is embedded in after the canvas pass: a PNG or JPEG keeps its own, and a
 * GIF, BMP or WebP becomes PNG, which UDF defines, and a CMYK JPEG an ordinary one
 * @param {string} format - See imageFormat
 * @returns {string}
 */
function canvasOutputFormat(format) {
    if (format === CMYK_JPEG) return 'JPEG';
    return CONVERTIBLE_IMAGE_FORMATS.includes(format) ? 'PNG' : format;
}

/**
 * The segments of a JPEG up to its picture data: each marker with the range of its contents
 * @param {Uint8Array} bytes
 * @returns {Array<{marker: number, start: number, end: number}>} The last is the start of scan
 *   (0xDA) when the file reaches it; end may lie past the end of a file that is cut short
 */
function jpegSegments(bytes) {
    const segments = [];
    let at = 2;
    while (at + 4 <= bytes.length && bytes[at] === 0xFF) {
        const marker = bytes[at + 1];
        // Fill bytes before a marker, and markers without contents
        if (marker === 0xFF) { at++; continue; }
        if (marker === 0x01 || (marker >= 0xD0 && marker <= 0xD7)) { at += 2; continue; }
        if (marker === 0xD9) break;
        const end = at + 2 + (bytes[at + 2] << 8 | bytes[at + 3]);
        segments.push({ marker, start: at + 4, end });
        if (marker === 0xDA) break;
        at = end;
    }
    return segments;
}

/**
 * The frame header of a JPEG
 * @param {Uint8Array} bytes
 * @returns {{width: number, height: number, components: number}|null} null when it has none
 *   that can be read
 */
function jpegFrame(bytes) {
    const frame = jpegSegments(bytes).find(({ marker }) => marker >= 0xC0 && marker <= 0xCF && ![0xC4, 0xC8, 0xCC].includes(marker));
    if (!frame || frame.start + 6 > bytes.length) return null;
    const at = frame.start;
    return { height: bytes[at + 1] << 8 | bytes[at + 2], width: bytes[at + 3] << 8 | bytes[at + 4], components: bytes[at + 5] };
}

/**
 * The chunks of a PNG
 * @param {Uint8Array} bytes
 * @returns {Array<{type: string, start: number, end: number}>} start: where the chunk begins; end:
 *   after its checksum, which may lie past the end of a file that is cut short
 */
function pngChunks(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const chunks = [];
    let at = 8;
    while (at + 8 <= bytes.length) {
        const type = String.fromCharCode(...bytes.subarray(at + 4, at + 8));
        const end = at + 12 + view.getUint32(at);
        chunks.push({ type, start: at, end });
        if (type === 'IEND') break;
        at = end;
    }
    return chunks;
}

/**
 * A picture's size in pixels as its header gives it, before any EXIF turn
 * @param {Uint8Array} bytes
 * @param {string} format - See imageFormat
 * @returns {{width: number, height: number}|null} null when it can't be read, or for a format whose
 *   header isn't read
 */
function pixelSize(bytes, format) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let size = null;
    if (format === 'PNG' && bytes.length >= 24) size = { width: view.getUint32(16), height: view.getUint32(20) };
    else if (format === 'GIF' && bytes.length >= 10) size = { width: view.getUint16(6, true), height: view.getUint16(8, true) };
    else if (format === 'BMP' && bytes.length >= 26 && view.getUint32(14, true) >= 40) {
        // A negative height is a picture stored from the top down
        size = { width: view.getInt32(18, true), height: Math.abs(view.getInt32(22, true)) };
    } else if (format === 'JPEG' || format === CMYK_JPEG) size = jpegFrame(bytes);
    return size && size.width > 0 && size.height > 0 ? { width: size.width, height: size.height } : null;
}

/**
 * Whether a PNG or JPEG is cut short: it has at least one readable chunk or segment header, but
 * not its end. Bytes after the end are fine. A file too short to be a picture isn't judged.
 * @param {Uint8Array} bytes
 * @param {string} format - See imageFormat
 * @returns {boolean}
 */
function isCutShort(bytes, format) {
    if (bytes.length < SMALLEST_PICTURE) return false;
    if (format === 'PNG') {
        const chunks = pngChunks(bytes);
        const last = chunks[chunks.length - 1];
        return Boolean(last) && (last.type !== 'IEND' || !chunks.some(({ type }) => type === 'IDAT'));
    }
    if (format !== 'JPEG' && format !== CMYK_JPEG) return false;
    const segments = jpegSegments(bytes);
    const last = segments[segments.length - 1];
    if (!last) return false;
    // Before the picture data, a file that ends in a segment or right after one is cut short
    if (last.marker !== 0xDA) return last.end + 4 > bytes.length;
    // The end of image marker, from the back: only bytes a program added can follow it
    for (let at = bytes.length - 2; at >= last.start; at--) {
        if (bytes[at] === 0xFF && bytes[at + 1] === 0xD9) return false;
    }
    return true;
}

/**
 * Where the EXIF data in a range says how the camera was held, if it says other than upright
 * @param {Uint8Array} bytes
 * @param {number} start - Where its TIFF header is
 * @param {number} end
 * @returns {{at: number, littleEndian: boolean}|null} at: the tag's 16-bit value
 */
function exifOrientation(bytes, start, end) {
    if (end > bytes.length || end - start < 8) return null;
    const view = new DataView(bytes.buffer, bytes.byteOffset + start, end - start);
    const littleEndian = view.getUint16(0) === 0x4949;
    if ((!littleEndian && view.getUint16(0) !== 0x4D4D) || view.getUint16(2, littleEndian) !== 42) return null;
    const directory = view.getUint32(4, littleEndian);
    if (directory + 2 > view.byteLength) return null;
    const entries = view.getUint16(directory, littleEndian);
    for (let i = 0; i < entries; i++) {
        const at = directory + 2 + i * 12;
        if (at + 12 > view.byteLength) return null;
        if (view.getUint16(at, littleEndian) !== ORIENTATION_TAG) continue;
        return view.getUint16(at + 8, littleEndian) !== 1 ? { at: start + at + 8, littleEndian } : null;
    }
    return null;
}

/**
 * A picture's bytes without the EXIF orientation a browser would turn it by when it decodes it.
 * Word shows the pixels as they are stored: its crop, flips and turn refer to them. (The
 * imageOrientation option of createImageBitmap isn't followed by every browser.)
 * @param {Uint8Array} bytes
 * @param {string} format - See imageFormat
 * @returns {Uint8Array} The same array when there is nothing to change, else a copy
 */
function withoutOrientation(bytes, format) {
    if (format === 'PNG') {
        const exif = pngChunks(bytes).find(({ type, end }) => type === 'eXIf' && end <= bytes.length);
        if (!exif) return bytes;
        const copy = new Uint8Array(bytes.length - (exif.end - exif.start));
        copy.set(bytes.subarray(0, exif.start));
        copy.set(bytes.subarray(exif.end), exif.start);
        return copy;
    }
    // "Exif" and two zero bytes come before the TIFF header in a JPEG, and in some WebP files
    const tiffStart = start => ([0x45, 0x78, 0x69, 0x66, 0, 0].every((byte, i) => bytes[start + i] === byte) ? start + 6 : null);
    const ranges = [];
    if (format === 'JPEG' || format === CMYK_JPEG) {
        for (const { marker, start, end } of jpegSegments(bytes)) {
            if (marker === 0xE1 && tiffStart(start) !== null) ranges.push([tiffStart(start), end]);
        }
    } else if (format === 'WebP') {
        const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
        for (let at = 12; at + 8 <= bytes.length;) {
            const length = view.getUint32(at + 4, true);
            if (String.fromCharCode(...bytes.subarray(at, at + 4)) === 'EXIF') {
                ranges.push([tiffStart(at + 8) ?? at + 8, at + 8 + length]);
            }
            at += 8 + length + length % 2;
        }
    }
    let copy = null;
    for (const [start, end] of ranges) {
        const orientation = exifOrientation(bytes, start, end);
        if (!orientation) continue;
        copy = copy || bytes.slice();
        copy[orientation.at] = orientation.littleEndian ? 1 : 0;
        copy[orientation.at + 1] = orientation.littleEndian ? 0 : 1;
    }
    return copy || bytes;
}

/**
 * The upright box around a picture turned by any angle
 * @param {number} width
 * @param {number} height
 * @param {number} rotation - Degrees
 * @returns {{width: number, height: number}}
 */
function turnedBox(width, height, rotation) {
    const cos = Math.abs(Math.cos(rotation * Math.PI / 180));
    const sin = Math.abs(Math.sin(rotation * Math.PI / 180));
    return { width: width * cos + height * sin, height: width * sin + height * cos };
}

/**
 * Cut a PNG or JPEG down to its visible part, then mirror and turn it, then recolor it, with the
 * browser's canvas, in one pass, keeping its format. A GIF, BMP or WebP
 * goes through the same pass and is written as PNG (see canvasOutputFormat): an animated GIF's
 * first frame, as Word prints it, with its transparency. The crop comes first,
 * as a:srcRect is in the source picture's coordinates; then the flips, within the picture's box;
 * then the turn, clockwise about its centre, as DrawingML draws it (see pictureTurn); then the
 * color change, pixel by pixel (see recolorPixels).
 * A negative crop edge pads the picture outward, and a turn by other than a quarter turn leaves the
 * corners of the canvas empty: both are transparent, or white in a JPEG. Such a turn is drawn at the
 * picture's shown proportions, as they decide its shape, at its own resolution.
 * The picture is decoded with createImageBitmap, which the page's img-src policy doesn't apply to,
 * and without its EXIF orientation (see withoutOrientation).
 * @param {Uint8Array} bytes - The picture
 * @param {string} format - 'PNG', 'JPEG', 'JPEG (CMYK)', 'GIF', 'BMP' or 'WebP'
 * @param {{left: number, top: number, right: number, bottom: number}} crop - Fractions of the
 *   picture to cut off each edge (see pictureCrop); all 0 to keep it whole
 * @param {{rotation: number, flipH: boolean, flipV: boolean, box?: {width: number, height: number}}} [turn] -
 *   rotation in degrees clockwise; box, for other than a quarter turn, is the size the unturned
 *   picture is shown at. No turn by default
 * @param {{color: string, threshold?: number}|null} [color] - Grayscale or Black and White (see
 *   pictureColor); none by default
 * @returns {Promise<Uint8Array>} The visible part, turned and recolored, in the same format, or
 *   as PNG for a GIF, BMP or WebP
 * @throws When the picture can't be decoded or encoded, the crop leaves none of its pixels, a turn
 *   has no box it needs or the color change isn't one of those
 */
async function canvasCropImage(bytes, format, crop, turn = NO_TURN, color = null) {
    const type = CROP_MIME_TYPES[format];
    if (!type) throw new Error(`Can't crop a ${format} picture`);
    const outputType = CROP_MIME_TYPES[canvasOutputFormat(format)];
    const quarterCosSin = QUARTER_TURN_COS_SIN[turn.rotation];
    if (!quarterCosSin && !turn.box) throw new Error(`Can't turn a picture by ${turn.rotation} degrees`);
    if (color && !['grayscale', 'biLevel'].includes(color.color)) throw new Error(`Can't apply a ${color.color} color change`);
    const bitmap = await createImageBitmap(new Blob([withoutOrientation(bytes, format)], { type }));
    try {
        const x = Math.round(crop.left * bitmap.width);
        const y = Math.round(crop.top * bitmap.height);
        const width = Math.round((1 - crop.right) * bitmap.width) - x;
        const height = Math.round((1 - crop.bottom) * bitmap.height) - y;
        // The part of the picture inside the crop, which reaches past it where it pads outward
        const left = Math.max(x, 0);
        const top = Math.max(y, 0);
        const visibleWidth = Math.min(x + width, bitmap.width) - left;
        const visibleHeight = Math.min(y + height, bitmap.height) - top;
        if (width <= 0 || height <= 0 || visibleWidth <= 0 || visibleHeight <= 0) throw new Error('The crop leaves no whole pixel');
        const padded = visibleWidth !== width || visibleHeight !== height;

        // The size the picture is drawn at, unturned, and the canvas around it. A quarter or
        // three-quarter turn swaps the sides.
        let [drawnWidth, drawnHeight] = [width, height];
        let canvasSize = turn.rotation % 180 !== 0 ? { width: height, height: width } : { width, height };
        if (!quarterCosSin) {
            const density = Math.max(width / turn.box.width, height / turn.box.height);
            [drawnWidth, drawnHeight] = [turn.box.width * density, turn.box.height * density];
            canvasSize = turnedBox(drawnWidth, drawnHeight, turn.rotation);
        }
        if (padded || !quarterCosSin) {
            const shrink = Math.min(1, Math.sqrt(MAX_CANVAS_PIXELS / (canvasSize.width * canvasSize.height)));
            drawnWidth *= shrink;
            drawnHeight *= shrink;
            canvasSize = { width: canvasSize.width * shrink, height: canvasSize.height * shrink };
        }
        const canvasWidth = Math.max(1, Math.round(canvasSize.width));
        const canvasHeight = Math.max(1, Math.round(canvasSize.height));
        const angle = turn.rotation * Math.PI / 180;
        const [cos, sin] = quarterCosSin || [Math.cos(angle), Math.sin(angle)];
        const scaleX = turn.flipH ? -1 : 1;
        const scaleY = turn.flipV ? -1 : 1;
        // translate(centre) · rotate · scale(flips): the flips act on the picture first, then the turn
        const draw = context => {
            if (outputType === 'image/jpeg' && (padded || !quarterCosSin)) {
                context.fillStyle = '#ffffff';
                context.fillRect(0, 0, canvasWidth, canvasHeight);
            }
            context.imageSmoothingQuality = 'high';
            context.setTransform(cos * scaleX, sin * scaleX, -sin * scaleY, cos * scaleY, canvasWidth / 2, canvasHeight / 2);
            const across = drawnWidth / width;
            const down = drawnHeight / height;
            context.drawImage(bitmap, left, top, visibleWidth, visibleHeight, -drawnWidth / 2 + (left - x) * across,
                -drawnHeight / 2 + (top - y) * down, visibleWidth * across, visibleHeight * down);
            if (color) {
                // getImageData and putImageData ignore the transform: they address the whole canvas
                const pixels = context.getImageData(0, 0, canvasWidth, canvasHeight);
                recolorPixels(pixels.data, color);
                context.putImageData(pixels, 0, 0);
            }
        };

        let blob;
        if (typeof OffscreenCanvas === 'function') {
            const canvas = new OffscreenCanvas(canvasWidth, canvasHeight);
            draw(canvas.getContext('2d'));
            blob = await canvas.convertToBlob({ type: outputType, quality: CROPPED_JPEG_QUALITY });
        } else {
            const canvas = document.createElement('canvas');
            canvas.width = canvasWidth;
            canvas.height = canvasHeight;
            draw(canvas.getContext('2d'));
            blob = await new Promise(resolve => canvas.toBlob(resolve, outputType, CROPPED_JPEG_QUALITY));
        }
        if (!blob) throw new Error('The cropped picture could not be encoded');
        return new Uint8Array(await blob.arrayBuffer());
    } finally {
        bitmap.close();
    }
}

/**
 * Recolor RGBA pixels in place, keeping their alpha: Grayscale sets each to its luma; Black and
 * White sets each to black when its luma, as a fraction of full, is below the threshold, and to
 * white otherwise (ECMA-376 Part 1, 20.1.8.11). The luma uses the ITU-R BT.601 weights (0.299,
 * 0.587, 0.114): Word doesn't document its own, so its gray may differ slightly, never in hue.
 * @param {Uint8ClampedArray} data - Pixels as from getImageData: R, G, B, A for each
 * @param {{color: string, threshold?: number}} color - See pictureColor
 */
function recolorPixels(data, color) {
    const biLevel = color.color === 'biLevel';
    const threshold = biLevel ? color.threshold * 255 : 0;
    for (let i = 0; i < data.length; i += 4) {
        const luma = 0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2];
        const value = biLevel ? (luma < threshold ? 0 : 255) : Math.round(luma);
        data[i] = value;
        data[i + 1] = value;
        data[i + 2] = value;
    }
}

/**
 * Name of a picture's format from its leading bytes
 * @param {Uint8Array} bytes - The picture part
 * @returns {string} 'PNG', 'JPEG', 'JPEG (CMYK)', 'EMF', 'WMF', 'GIF', 'BMP', 'WebP', 'TIFF', 'SVG' or 'unknown'
 */
function imageFormat(bytes) {
    const startsWith = (signature, offset = 0) => signature.every((byte, i) => bytes[offset + i] === byte);
    if (startsWith([0x01, 0x00, 0x00, 0x00]) && startsWith([0x20, 0x45, 0x4D, 0x46], 40)) return 'EMF';
    if (startsWith([0x52, 0x49, 0x46, 0x46]) && startsWith([0x57, 0x45, 0x42, 0x50], 8)) return 'WebP';
    const match = IMAGE_SIGNATURES.find(([, signature]) => startsWith(signature));
    if (match && match[0] === 'JPEG') {
        const frame = jpegFrame(bytes);
        return frame && frame.components === 4 ? CMYK_JPEG : 'JPEG';
    }
    if (match) return match[0];
    // SVG is XML text: look for its root element near the start, past any prolog or comment
    const head = new TextDecoder('utf-8').decode(bytes.subarray(0, 1024));
    if (/^﻿?\s*</.test(head) && /<svg[\s>]/.test(head)) return 'SVG';
    return 'unknown';
}

/**
 * A short location hint from document text: whitespace collapsed, cut to MAX_EXAMPLE_LENGTH
 * @param {string} text
 * @returns {string} '' for blank text
 */
function shortExample(text) {
    const collapsed = text.replace(/\s+/g, ' ').trim();
    return collapsed.length > MAX_EXAMPLE_LENGTH ? `${collapsed.slice(0, MAX_EXAMPLE_LENGTH).trimEnd()}…` : collapsed;
}

/**
 * The address a HYPERLINK field instruction links to: its first argument that is neither a switch
 * nor a switch's argument, e.g. the address in HYPERLINK "<address>" \o "tip"
 * @param {string} instruction - The field instruction (w:instrText of a complex field, w:instr of a simple one)
 * @returns {string} '' for another field type, or a link to a bookmark only (HYPERLINK \l "name")
 */
function hyperlinkFieldAddress(instruction) {
    const match = /^\s*HYPERLINK(?=[\s"]|$)([\s\S]*)$/i.exec(instruction);
    if (!match) return '';
    const tokens = Array.from(match[1].matchAll(/"([^"]*)"|(\S+)/g), ([, quoted, bare]) => ({ quoted: quoted !== undefined, text: quoted ?? bare }));
    for (let i = 0; i < tokens.length; i++) {
        const { quoted, text } = tokens[i];
        if (!quoted && text.startsWith('\\')) {
            if (HYPERLINK_SWITCHES_WITH_ARGUMENT.includes(text.toLowerCase())) i++;
            continue;
        }
        if (text.trim() !== '') return text.trim();
    }
    return '';
}

/**
 * Whether a link's text already shows its address: it contains the address, compared ignoring case,
 * a leading scheme (see LINK_SCHEME), a leading www. and trailing slashes, so a text showing
 * www.<domain> shows the address https://www.<domain>/
 * @param {string} text - The link's shown text
 * @param {string} address - Where it links to
 * @returns {boolean}
 */
function linkShowsAddress(text, address) {
    const core = address.trim().replace(LINK_SCHEME, '').replace(/^www\./i, '').replace(/\/+$/, '').toLowerCase();
    return text.toLowerCase().includes(core);
}

/**
 * Unicode text of a symbol (w:sym), from SYMBOL_FONTS, and its symbols finding example: the
 * font and code, then an arrow and the text it became. A symbol left out has no arrow.
 * @param {Element} sym - The w:sym element
 * @param {string} [runFont] - The run's font, used when w:sym names none
 * @returns {{text: string, example: string}} text is '' for a symbol with no equivalent: an
 *   unknown font, or a code its font's table doesn't list
 */
function symbolText(sym, runFont = '') {
    const font = (sym.getAttribute('w:font') || runFont || '').trim();
    const char = (sym.getAttribute('w:char') || '').trim().toUpperCase();
    const code = /^[0-9A-F]{1,4}$/.test(char) ? parseInt(char, 16) : -1;
    const text = symbolFontCharacter(font, code);
    const label = `${font || '?'} ${char || '?'}`;
    return { text, example: shortExample(text ? `${label} → ${text}` : label) };
}

/**
 * Unicode text of a character code in a symbol font, from SYMBOL_FONTS
 * @param {string} font - The font name
 * @param {number} code - The character code: F0xx, the private use form, or 00xx, the plain one
 * @returns {string} '' when the font has no table, or its table doesn't list the code
 */
function symbolFontCharacter(font, code) {
    const table = SYMBOL_FONTS[font.trim().toLowerCase()];
    const highByte = code >> 8;
    return table && code >= 0 && (highByte === 0xF0 || highByte === 0) &&
        Object.prototype.hasOwnProperty.call(table, code & 0xFF) ? table[code & 0xFF] : '';
}

/**
 * Whether a font is one SYMBOL_FONTS has a table for, ignoring case and surrounding spaces
 * @param {string} [font]
 * @returns {boolean}
 */
function isSymbolFont(font) {
    return Boolean(font) && Object.prototype.hasOwnProperty.call(SYMBOL_FONTS, font.trim().toLowerCase());
}

/**
 * Text typed in a symbol font (w:t in a run whose ASCII font, w:ascii, is in SYMBOL_FONTS), as the
 * Unicode text Word shows, read through the font's table as w:sym is (see symbolText). Each character is drawn
 * in the font of its slot (ECMA-376 Part 1, 17.3.2.26): one in 0000-007F in the ASCII font, any
 * other in the high-ANSI font. One whose code is in 0020-00FF or F020-F0FF and whose slot's font is
 * a symbol font is drawn from it: one the table lists becomes its character, a space stays a
 * space, and any other is left out. Any other character (already Unicode, such as ☑ or ğ, or in a
 * text font) is kept as written.
 * @param {string} text - The w:t text
 * @param {{fontFamily: string, hAnsiFontFamily?: string}} formatting - The run's (see parseRunFormatting)
 * @returns {{text: string, examples: Array<string>}} examples has a symbols finding example for each
 *   character read through the table, in symbolText's form: the font and code, then an arrow and
 *   the character it became; one left out has no arrow
 */
function symbolFontText(text, formatting) {
    let converted = '';
    const examples = [];
    for (const character of text) {
        const code = character.codePointAt(0);
        const inSymbolRange = (code >= 0x20 && code <= 0xFF) || (code >= 0xF020 && code <= 0xF0FF);
        const font = code <= 0x7F ? formatting.fontFamily : formatting.hAnsiFontFamily;
        if (!inSymbolRange || !isSymbolFont(font)) {
            converted += character;
        } else if ((code & 0xFF) === 0x20) {
            converted += ' ';
        } else {
            const mapped = symbolFontCharacter(font, code);
            const label = `${font.trim()} ${code.toString(16).toUpperCase().padStart(2, '0')}`;
            converted += mapped;
            examples.push(shortExample(mapped ? `${label} → ${mapped}` : label));
        }
    }
    return { text: converted, examples };
}

/**
 * A w:t's text as Word shows it. Word writes a line break as w:br; a line feed (U+000A) typed
 * inside w:t, as templating and mail-merge tools sometimes leave, doesn't break the line in Word
 * and LibreOffice shows it as a space, so it is read as one. A literal CR LF in the file reaches
 * here as a line feed (XML normalises line ends). A carriage return (U+000D, only reachable as
 * &#13;) is left as written, a line break, as LibreOffice shows it; a tab stays a tab.
 * @param {Element} t - The w:t element
 * @returns {string}
 */
function wordText(t) {
    return (t.textContent || '').replace(/\n/g, ' ');
}

/**
 * The text a w:t shows in a run of these fonts: read through a symbol font's table when the run's
 * ASCII font is one (see symbolFontText), else as written
 * @param {string} text - The w:t text
 * @param {{fontFamily: string, hAnsiFontFamily?: string}} formatting - The run's (see parseRunFormatting)
 * @returns {string}
 */
function shownRunText(text, formatting) {
    return isSymbolFont(formatting.fontFamily) ? symbolFontText(text, formatting).text : text;
}

/**
 * The character a bullet list level draws: its level text (w:lvlText), read through its font
 * (w:lvl/w:rPr/w:rFonts) when that is a symbol font in SYMBOL_FONTS, as for w:sym. A level text
 * of one character a symbol font's table lists becomes that table's character; one in the private
 * use form (F0xx) the table doesn't list has none; any other level text is drawn as written.
 * @param {string} lvlText - The level text
 * @param {string} font - The level's font, or ''
 * @returns {string} The bullet as Unicode text, '' when it has no equivalent
 */
function bulletCharacter(lvlText, font) {
    const characters = Array.from(lvlText);
    if (!SYMBOL_FONTS[font.trim().toLowerCase()] || characters.length !== 1) return lvlText;
    const code = characters[0].codePointAt(0);
    const text = symbolFontCharacter(font, code);
    if (text) return text;
    return code >> 8 === 0xF0 ? '' : lvlText;
}

/**
 * The whole number in an element's w:val, such as w:start's
 * @param {Element|null} element
 * @returns {number|null} null without the element, or for a w:val that isn't a whole number
 */
function integerValue(element) {
    const value = element ? (element.getAttribute('w:val') || '').trim() : '';
    return /^-?\d+$/.test(value) ? Number(value) : null;
}

/**
 * The color a patterned shading (w:shd with a w:val in SHADING_PATTERN_SHARES) shows: each channel
 * of its pattern color (w:color) mixed into its fill (w:fill) at the pattern's share, as
 * fill × (1 − share) + color × share, rounded. An "auto" or missing pattern color is black and an
 * "auto" or missing fill white, as Word draws them; a pattern that comes out white from two "auto"
 * colors draws nothing.
 * @param {Element} shd - The w:shd element
 * @returns {string|null|undefined} '#RRGGBB'; null when it draws nothing; undefined for any other
 *   pattern, or a color that isn't 6 hex digits, which the caller treats as before
 */
function patternShade(shd) {
    const pattern = shd.getAttribute('w:val');
    if (!Object.prototype.hasOwnProperty.call(SHADING_PATTERN_SHARES, pattern)) return undefined;
    const share = SHADING_PATTERN_SHARES[pattern];
    const color = shd.getAttribute('w:color') || 'auto';
    const fill = shd.getAttribute('w:fill') || 'auto';
    const front = color === 'auto' ? '000000' : color;
    const back = fill === 'auto' ? 'FFFFFF' : fill;
    if (!/^[0-9A-Fa-f]{6}$/.test(front) || !/^[0-9A-Fa-f]{6}$/.test(back)) return undefined;
    let shade = '';
    for (let i = 0; i < 6; i += 2) {
        const channel = Math.round(parseInt(back.slice(i, i + 2), 16) * (1 - share) +
            parseInt(front.slice(i, i + 2), 16) * share);
        shade += channel.toString(16).padStart(2, '0');
    }
    shade = shade.toUpperCase();
    return shade === 'FFFFFF' && color === 'auto' && fill === 'auto' ? null : '#' + shade;
}

/**
 * The color a shading (w:shd, in a run's w:rPr or a paragraph's w:pPr) draws: a solid pattern is
 * drawn entirely in its pattern color (w:color), a percentage, stripe or cross pattern as its
 * pattern color mixed into its fill (see patternShade), and clear or any other pattern as its
 * background fill (w:fill)
 * @param {Element|null} shd - The w:shd element
 * @returns {string|null|undefined} '#RRGGBB'; null when it draws nothing ("nil", or an "auto" or
 *   missing color), which overrides an earlier layer; undefined without the element, or for a
 *   color that isn't 6 hex digits, which is ignored
 */
function shadingColor(shd) {
    if (!shd) return undefined;
    const shade = patternShade(shd);
    if (shade !== undefined) return shade;
    const pattern = shd.getAttribute('w:val');
    const solidColor = pattern === 'solid' ? shd.getAttribute('w:color') : '';
    const fill = solidColor && solidColor !== 'auto' ? solidColor : shd.getAttribute('w:fill');
    if (pattern === 'nil' || !fill || fill === 'auto') return null;
    if (/^[0-9A-Fa-f]{6}$/.test(fill)) return '#' + fill.toUpperCase();
    return undefined;
}

/**
 * The fill a cell shading (w:shd in a cell's or table style's w:tcPr) gives the cell: its w:fill,
 * or for a solid pattern its pattern color (w:color), which Word draws over the whole cell, unless
 * that is "auto" (as shadingColor), or for a percentage, stripe or cross pattern its pattern color
 * mixed into its fill (see patternShade)
 * @param {Element|null} shd - The w:shd element
 * @returns {string|null|undefined} '#' and the color; null when it is "auto" or missing, which
 *   overrides an earlier layer; undefined without the element
 */
function cellFill(shd) {
    if (!shd) return undefined;
    const shade = patternShade(shd);
    if (shade !== undefined) return shade;
    const solidColor = shd.getAttribute('w:val') === 'solid' ? shd.getAttribute('w:color') : '';
    const fill = solidColor && solidColor !== 'auto' ? solidColor : shd.getAttribute('w:fill');
    return fill && fill !== 'auto' ? '#' + fill : null;
}

/**
 * The fill a table-level or row-exception shading (w:tblPr/w:shd, w:tblPrEx/w:shd) draws in cell
 * spacing gaps: Word treats w:val as required (MS-OE376 2.1.148, MS-OI29500 2.1.142), so an
 * element without w:val is ignored; w:val="nil" clears any inherited table shading.
 * @param {Element|null} shd - The w:shd element
 * @returns {string|null|undefined} '#RRGGBB'; null when it clears shading; undefined without a
 *   valid element
 */
function tableShadingFill(shd) {
    if (!shd || !(shd.getAttribute('w:val') || '').trim()) return undefined;
    return shd.getAttribute('w:val') === 'nil' ? null : cellFill(shd);
}

/**
 * Whether resolved run formatting (see parseRunFormatting) has an underline the UDF can only write
 * as a single one (see STYLED_UNDERLINES)
 * @param {Object} formatting
 * @returns {boolean}
 */
function hasStyledUnderline(formatting) {
    return formatting.underline === true && STYLED_UNDERLINES.includes(formatting.underlineStyle);
}

/**
 * Whether resolved run formatting (see parseRunFormatting) has character spacing, a baseline
 * position, a scale or fit text the UDF can't write (characterSpacing): spacing of at least
 * MIN_REPORTED_CHARACTER_SPACING either way, a raised or lowered position, a scale other than 100%,
 * or text fitted to a width (w:fitText)
 * @param {Object} formatting
 * @returns {boolean}
 */
function hasCharacterSpacing(formatting) {
    return Math.abs(formatting.letterSpacing || 0) >= MIN_REPORTED_CHARACTER_SPACING ||
        (formatting.baselineShift || 0) !== 0 ||
        (formatting.textScale !== undefined && formatting.textScale !== 100) ||
        formatting.fitText === true;
}

/**
 * Whether resolved run formatting (see parseRunFormatting) has a text effect or an emphasis mark the
 * UDF can't write (textEffects, see TEXT_EFFECT_PROPERTIES)
 * @param {Object} formatting
 * @returns {boolean}
 */
function hasTextEffects(formatting) {
    return TEXT_EFFECT_PROPERTIES.some(key => formatting[key] === true) || Boolean(formatting.emphasisMark);
}

/**
 * Mark in lost what resolved run formatting (see parseRunFormatting) has that the UDF can't keep
 * (see parseRun)
 * @param {Object} formatting
 * @param {{doubleStrike: boolean, underlineStyle: boolean, characterSpacing: boolean,
 *   characterBorder: boolean, textEffects: boolean}} lost
 */
function recordLostFormatting(formatting, lost) {
    if (formatting.doubleStrike) lost.doubleStrike = true;
    if (hasStyledUnderline(formatting)) lost.underlineStyle = true;
    if (hasCharacterSpacing(formatting)) lost.characterSpacing = true;
    if (formatting.characterBorder === true) lost.characterBorder = true;
    if (hasTextEffects(formatting)) lost.textEffects = true;
}

/**
 * Whether a page of the given size is A4, either way round, within PAPER_SIZE_TOLERANCE
 * @param {number} width - In twips
 * @param {number} height - In twips
 * @param {Array<number>} [size] - The size to compare with, width and height in twips; A4 by default
 * @returns {boolean}
 */
function samePaperSize(width, height, size = A4_TWIPS) {
    const [a, b] = size;
    const near = (x, y) => Math.abs(x - y) <= PAPER_SIZE_TOLERANCE;
    return (near(width, a) && near(height, b)) || (near(width, b) && near(height, a));
}

/**
 * The paperSize example for a page that isn't A4: its name where it is one of NAMED_PAPER_SIZES,
 * then its width and height in cm, e.g. 'Letter (21.59 × 27.94 cm)'; just '14 × 20 cm' otherwise
 * @param {number} width - In twips
 * @param {number} height - In twips
 * @returns {string}
 */
function paperSizeName(width, height) {
    // Rounded to 0.01 cm: hundredths of a cm are twips × 254 / 1440, exact for whole twips
    const cm = twips => String(Math.round(twips * 254 / 1440) / 100);
    const dimensions = `${cm(width)} × ${cm(height)} cm`;
    const named = NAMED_PAPER_SIZES.find(([, w, h]) => samePaperSize(width, height, [w, h]));
    return named ? `${named[0]} (${dimensions})` : dimensions;
}

/**
 * Whether a section draws something on its pages the UDF can't (pageDecorations): a page border
 * (w:pgBorders) with an edge whose w:val isn't nil or none, or line numbers (w:lnNumType with a
 * w:countBy of 1 or more; Word numbers no lines without one)
 * @param {Element} sectPr - The section's w:sectPr
 * @returns {boolean}
 */
function hasPageDecorations(sectPr) {
    const borders = childElement(sectPr, 'pgBorders');
    if (borders && PAGE_BORDER_EDGES.some(edge => {
        const element = childElement(borders, edge);
        return element && !INVISIBLE_BORDER_STYLES.includes(element.getAttribute('w:val') || 'nil');
    })) {
        return true;
    }
    const lineNumbers = childElement(sectPr, 'lnNumType');
    return Boolean(lineNumbers) && parseInt(lineNumbers.getAttribute('w:countBy'), 10) >= 1;
}

/**
 * Whether a section aligns the text on its pages other than at the top (see MOVED_PAGE_ALIGNMENTS)
 * @param {Element} sectPr - The section's w:sectPr
 * @returns {boolean}
 */
function pageTextMoved(sectPr) {
    const vAlign = childElement(sectPr, 'vAlign');
    return Boolean(vAlign) && MOVED_PAGE_ALIGNMENTS.includes(vAlign.getAttribute('w:val'));
}

/**
 * What a hidden run (w:vanish) would show: its text, and whether it holds anything Word would
 * show, text or one of HIDDEN_CONTENT_ELEMENTS, a drawing included. Content in a field's
 * instruction (see inFieldInstruction) adds nothing. The text of a text box anchored in the run is
 * part of it: Word hides what is anchored in hidden text too.
 * @param {Element} run - The w:r element
 * @returns {{shows: boolean, text: string}}
 */
function hiddenRunContent(run) {
    // Content in a field's instruction wouldn't show either (see inFieldInstruction)
    const children = Array.from(run.children).filter(child => !inFieldInstruction(child));
    const named = name => children.filter(child => child.namespaceURI === WORD_NS && child.localName === name);
    // A legacy form field begun in the run would show its value (see formField): a check box
    // its glyph, a drop-down its entry, a text field the text of its own result runs
    const fields = named('fldChar').map(formField).filter(Boolean);
    const text = named('t').map(wordText).join('') +
        fields.map(field => field.value || '').join('') +
        children.filter(child => child.localName !== 'rPr').map(drawnText).join('');
    const shows = text !== '' || fields.length > 0 || children.some(child =>
        HIDDEN_CONTENT_ELEMENTS.includes(child.localName) ||
        (child.localName !== 'rPr' && PICTURE_ELEMENTS.some(name => child.getElementsByTagNameNS(WORD_NS, name).length > 0)));
    return { shows, text };
}

/**
 * The legacy form field (Developer > Legacy Tools) a complex field's w:fldChar begins, from its
 * w:ffData (ECMA-376 Part 1, 17.16.17). Word draws a check box and a drop-down's selected entry
 * itself, so neither is in the field's result runs; a text field's value is its result.
 * - A check box (w:checkBox) is checked when w:checked is on, else when w:default is on; with
 *   neither it is unchecked. Both are on/off values: no w:val means on.
 * - A drop-down (w:ddList) shows its w:listEntry at index w:result, else w:default, else 0;
 *   an index out of range, or no entries, shows nothing.
 * @param {Element} fldChar - A w:fldChar element
 * @returns {{code: string, value: (string|null)}|null} The field's code (FORMCHECKBOX,
 *   FORMDROPDOWN or FORMTEXT) and what Word draws for it: the box glyph, the selected entry's
 *   text, or null for a text field. null for anything but the begin of a legacy form field.
 */
function formField(fldChar) {
    if (fldChar.getAttribute('w:fldCharType') !== 'begin') return null;
    const ffData = childElement(fldChar, 'ffData');
    if (!ffData) return null;
    const on = el => !el.hasAttribute('w:val') || !['false', '0', 'off'].includes(el.getAttribute('w:val'));

    const checkBox = childElement(ffData, 'checkBox');
    if (checkBox) {
        const state = childElement(checkBox, 'checked') || childElement(checkBox, 'default');
        return { code: 'FORMCHECKBOX', value: state && on(state) ? CHECKED_BOX : UNCHECKED_BOX };
    }
    const ddList = childElement(ffData, 'ddList');
    if (ddList) {
        const entries = childElements(ddList, 'listEntry').map(entry => entry.getAttribute('w:val') || '');
        const chosen = ['result', 'default'].map(name => childElement(ddList, name)).find(el => el && el.hasAttribute('w:val'));
        const index = chosen ? Number(chosen.getAttribute('w:val').trim() || NaN) : 0;
        return { code: 'FORMDROPDOWN', value: Number.isInteger(index) && index >= 0 && index < entries.length ? entries[index] : '' };
    }
    if (childElement(ffData, 'textInput')) return { code: 'FORMTEXT', value: null };
    return null;
}

// The result text of each complex field of a parsed XML document, by its w:fldChar begin (see
// fieldResultText), worked out once per document
const FIELD_RESULTS = new WeakMap();

/**
 * The text of a complex field's result: the text between its w:fldChar separate and its matching
 * end, in document order: w:t text, and a symbol's (w:sym) Unicode text (see symbolText). A nested
 * field's result is included; deleted or moved-away runs (w:del, w:moveFrom) are left out. The field
 * may span runs and paragraphs. A field that never ends has no result.
 * All of a document's fields are worked out in one pass over it, so a document of many fields,
 * or of fields that never end, takes time in proportion to its size.
 * @param {Element} begin - The field's w:fldChar begin
 * @returns {string}
 */
function fieldResultText(begin) {
    const doc = begin.ownerDocument;
    if (!FIELD_RESULTS.has(doc)) FIELD_RESULTS.set(doc, fieldResults(doc));
    return FIELD_RESULTS.get(doc).get(begin) || '';
}

/**
 * The result text of every complex field of a document that ends (see fieldResultText)
 * @param {Document} doc - A parsed XML part
 * @returns {Map<Element, string>} By the field's w:fldChar begin
 */
function fieldResults(doc) {
    const results = new Map();
    // The fields open at this point, innermost last: their begin, whether their result has started,
    // and its text so far
    const open = [];
    const deleted = el => {
        for (let parent = el.parentElement; parent; parent = parent.parentElement) {
            if (parent.namespaceURI === WORD_NS && DELETED_RUN_WRAPPERS.includes(parent.localName)) return true;
        }
        return false;
    };
    for (const el of doc.getElementsByTagNameNS(WORD_NS, '*')) {
        const name = el.localName;
        if (name !== 'fldChar' && name !== 't' && name !== 'sym') continue;
        if (deleted(el)) continue;
        const field = open[open.length - 1];
        if (name === 'fldChar') {
            const type = el.getAttribute('w:fldCharType');
            if (type === 'begin') {
                open.push({ begin: el, inResult: false, text: '' });
            } else if (type === 'separate' && field) {
                field.inResult = true;
            } else if (type === 'end' && field) {
                open.pop();
                results.set(field.begin, field.text);
                // A nested field's result is part of the result of the field around it
                const outer = open[open.length - 1];
                if (outer && outer.inResult) outer.text += field.text;
            }
        } else if (field && field.inResult) {
            field.text += name === 't' ? wordText(el) : symbolText(el).text;
        }
    }
    return results;
}

// Whether each mc:Choice holds ink and nothing else that is converted (see isInkOnly)
const INK_CHOICES = new WeakMap();

/**
 * Whether an mc:Choice shows only digital ink (a contentPart, such as a signature drawn with a pen),
 * which isn't converted, while its mc:AlternateContent's fallback holds the picture Word stores of it
 * @param {Element} choice
 * @returns {boolean}
 */
function isInkOnly(choice) {
    if (!INK_CHOICES.has(choice)) {
        const holds = (element, namespace, names) => names.some(name => element.getElementsByTagNameNS(namespace, name).length > 0);
        const fallback = childElement(choice.parentElement, 'Fallback', MARKUP_COMPATIBILITY_NS);
        INK_CHOICES.set(choice, Boolean(fallback) && holds(choice, '*', ['contentPart']) &&
            !holds(choice, WORD_NS, ['t', 'txbxContent']) &&
            !holds(choice, '*', ['blip', 'imagedata', ...GROUP_SHAPE_ELEMENTS.filter(name => name !== 'contentPart')]) &&
            (holds(fallback, DRAWING_NS, ['blip']) || holds(fallback, VML_NS, ['imagedata'])));
    }
    return INK_CHOICES.get(choice);
}

/**
 * The one branch of mc:AlternateContent to read (see DocxParser.alternateContentBranch)
 * @param {Element} alternateContent - The mc:AlternateContent element
 * @returns {Element|null} The branch to read
 */
function alternateContentBranch(alternateContent) {
    const choices = childElements(alternateContent, 'Choice', MARKUP_COMPATIBILITY_NS);
    const supported = choices.find(choice =>
        (choice.getAttribute('Requires') || '').split(/\s+/).filter(Boolean)
            .every(prefix => SUPPORTED_CHOICE_NAMESPACES.includes(choice.lookupNamespaceURI(prefix))) && !isInkOnly(choice));

    // With no usable choice and no fallback, a choice is still better than nothing
    return supported || childElement(alternateContent, 'Fallback', MARKUP_COMPATIBILITY_NS) || choices[0] || null;
}

/**
 * Whether a field character counts for the fields of its part, as in findPartFields: not
 * in deleted or moved-away content (w:del, w:moveFrom), a phonetic guide's guide text (w:rt), or a
 * branch of mc:AlternateContent that isn't read, which would count the field twice
 * @param {Element} fldChar - A w:fldChar element
 * @returns {boolean}
 */
function fieldCharCounts(fldChar) {
    for (let el = fldChar.parentElement; el; el = el.parentElement) {
        if (el.namespaceURI === WORD_NS) {
            if (DELETED_RUN_WRAPPERS.includes(el.localName) || el.localName === 'rt') return false;
        } else if (el.namespaceURI === MARKUP_COMPATIBILITY_NS && (el.localName === 'Choice' || el.localName === 'Fallback') &&
            el.parentElement && alternateContentBranch(el.parentElement) !== el) {
            return false;
        }
    }
    return true;
}

// The run content of each parsed XML document that stands in a complex field's instruction (see
// inFieldInstruction), worked out once per document
const FIELD_INSTRUCTION_CONTENT = new WeakMap();

/**
 * Whether an element of a run (a w:t, w:sym, w:tab, w:br, picture, note reference, a nested field's
 * w:fldChar begin...) or a simple field (w:fldSimple) stands in the instruction of a complex field:
 * after any open field's w:fldChar begin and before that field's separate, or its end when it has
 * none. Word evaluates such content as part of the instruction and shows only the outer field's
 * result, as in { IF { MERGEFIELD Cinsiyet } = "E" "{ REF Bay }" "{ REF Bayan }" } or
 * { = { PAGE } - 1 }, so it isn't written, and the fields begun there aren't reported. Content in a
 * field's result (after its separate), the results of fields nested there included, isn't in an
 * instruction. Only fields that end count: a field whose end never comes (a damaged file) leaves
 * out nothing of its own instruction, so it can't swallow the rest of the part; a field nested in
 * it that ends still leaves out its own instruction. A text box is a story of its own, whose
 * fields can't end the fields around it; one anchored in an instruction is part of it. Field
 * characters that don't count (see
 * fieldCharCounts) are skipped. A run's content in other namespaces (mc:AlternateContent around a
 * picture) is in an instruction as the run's Word content is.
 * @param {Element} element - An element of a parsed part
 * @returns {boolean}
 */
function inFieldInstruction(element) {
    const doc = element.ownerDocument;
    if (!FIELD_INSTRUCTION_CONTENT.has(doc)) FIELD_INSTRUCTION_CONTENT.set(doc, fieldInstructionContent(doc));
    return FIELD_INSTRUCTION_CONTENT.get(doc).has(element);
}

/**
 * The run content and simple fields of a document that stand in the instruction of a complex field
 * that ends (see inFieldInstruction), in one pass in document order
 * @param {Document} doc - A parsed XML part
 * @returns {Set<Element>}
 */
function fieldInstructionContent(doc) {
    // A text box (w:txbxContent) is a story of its own, as in findPartFields, so a field in
    // it can't end or be ended by a field around it. Each story has the fields open at this point in
    // it, innermost last, and each field keeps the innermost open field of its story whose
    // instruction hadn't ended when it began. Fields end innermost first, so an element is in an
    // instruction of a field that ends when the innermost field whose instruction it is in ends.
    // A story also keeps the fields whose instruction its text box is anchored in, whose content it is.
    const newStory = (element, anchors) => ({ element, open: [], anchors });
    const body = newStory(null, []);
    // The text boxes holding this point, innermost last, under the main story
    const stories = [body];
    const instructionField = story => {
        const field = story.open[story.open.length - 1];
        return !field ? null : field.inResult ? field.outer : field;
    };
    // Each element met in an instruction, with the innermost field of its story whose instruction
    // it is in, and those its text box is anchored in
    const met = [];
    for (const el of doc.getElementsByTagName('*')) {
        while (stories.length > 1 && !stories[stories.length - 1].element.contains(el)) stories.pop();
        const story = stories[stories.length - 1];
        const name = el.namespaceURI === WORD_NS ? el.localName : '';
        if (name === 'txbxContent') {
            const anchor = instructionField(story);
            stories.push(newStory(el, anchor ? [anchor, ...story.anchors] : story.anchors));
            continue;
        }
        const parent = el.parentElement;
        const inRun = Boolean(parent) && parent.namespaceURI === WORD_NS && parent.localName === 'r';
        if (!(inRun || name === 'fldSimple') || name === 'rPr' || name === 'instrText' || name === 'delInstrText') continue;
        const instruction = instructionField(story);
        if (instruction || story.anchors.length > 0) met.push([el, instruction, story.anchors]);
        if (name !== 'fldChar' || !fieldCharCounts(el)) continue;
        const type = el.getAttribute('w:fldCharType');
        const field = story.open[story.open.length - 1];
        if (type === 'begin') {
            // A field begun in another's instruction is part of it (see met above)
            story.open.push({ inResult: false, ended: false, outer: instruction });
        } else if (type === 'separate' && field) {
            field.inResult = true;
        } else if (type === 'end' && field) {
            story.open.pop().ended = true;
        }
    }
    return new Set(met.filter(([, field, anchors]) => (field && field.ended) || anchors.some(anchor => anchor.ended)).map(([el]) => el));
}

/**
 * What a legacy form field adds where its begin stands, and the example its formFields finding
 * gives: its code, then an arrow and the value written when there is one, e.g. "FORMCHECKBOX → ☒".
 * A check box's glyph and a drop-down's entry are added only when the field has no result text
 * of its own: one that already holds its value (as some programs save it) shows it through its
 * result runs, which are written as any field's are. A text field adds nothing: its result is its value.
 * @param {Element} fldChar - The field's w:fldChar begin
 * @param {{code: string, value: (string|null)}} field - See formField
 * @returns {{text: string, example: string}}
 */
function formFieldContent(fldChar, field) {
    const result = fieldResultText(fldChar);
    const text = field.value !== null && result.trim() === '' ? field.value : '';
    const shown = shortExample(text || result);
    return { text, example: shown ? `${field.code} → ${shown}` : field.code };
}

/**
 * The mergeFields example of a merge field, or of a field with a merge field in its instruction
 * (see findPartFields): its code in capitals, and for a MERGEFIELD the merge field's name (quotes
 * around it left off), then → and the result shown, e.g. "MERGEFIELD AdSoyad → «AdSoyad»",
 * "IF → Sayın Bay"; with no arrow when the result is empty, e.g. "NEXT"
 * @param {string} code - The field's code, in capitals
 * @param {string} instruction - The field instruction
 * @param {string} result - The field's shown result, already a short example (see shortExample)
 * @returns {string}
 */
function mergeFieldExample(code, instruction, result) {
    const name = code === 'MERGEFIELD' ? /^\s*[A-Za-z]+\s+(?:"([^"]*)"|([^\s\\]+))/.exec(instruction) : null;
    const label = name ? `${code} ${(name[1] ?? name[2]).trim()}`.trim() : code;
    return shortExample(result ? `${label} → ${result}` : label);
}

/**
 * Where a MACROBUTTON or GOTOBUTTON field's display text is in its instruction: everything after
 * the field code and its first argument (the macro or bookmark name), without the spaces around it
 * @param {string} instruction - The field instruction (w:instrText of a complex field, w:instr of a simple one)
 * @returns {{code: string, start: number, text: string}|null} The code in capitals, where the
 *   display text starts in the instruction, and the text; null for another field, or one with no
 *   display text
 */
function displayFieldText(instruction) {
    const match = /^\s*([A-Za-z]+)\s+\S+/.exec(instruction);
    if (!match || !DISPLAY_TEXT_FIELDS.includes(match[1].toUpperCase())) return null;
    const rest = instruction.slice(match[0].length);
    const text = rest.trim();
    if (!text) return null;
    return { code: match[1].toUpperCase(), start: match[0].length + rest.length - rest.trimStart().length, text };
}

/**
 * Give each MACROBUTTON and GOTOBUTTON field of a part that stores no result the result Word shows
 * for it, its display text (see displayFieldText), so it is written, located and reported as any
 * field's result is. Word saves these fields with no result: a complex field (w:fldChar begin, its
 * w:instrText, end) with no separate, or a simple field (w:fldSimple) with no runs. A complex
 * field gets a separate and a result run, in the formatting of the w:instrText run where the display
 * text starts, just before its end; a simple field gets a result run with no formatting of its own,
 * as a run there would. A field that has a result keeps it. A field with another field nested in its
 * instruction is left as it is: its display text would hold that field's result, which isn't read
 * here, so it stays unwritten rather than written without it. Field characters that don't count
 * (see fieldCharCounts), and a field that never ends, are left as they are. A field nested in
 * another field's instruction gets its result too, which isn't shown, as no instruction content is
 * (see inFieldInstruction); so call this before anything asks inFieldInstruction about the part.
 * @param {Document} doc - A parsed XML part
 * @returns {Set<Element>} The MACROBUTTON fields given a result, by their w:fldChar begin or
 *   their w:fldSimple
 */
function addDisplayFieldResults(doc) {
    const prompts = new Set();
    const qualified = (like, name) => like.prefix ? `${like.prefix}:${name}` : name;
    const create = (like, name) => doc.createElementNS(WORD_NS, qualified(like, name));
    const resultContent = (like, text) => {
        const separate = create(like, 'fldChar');
        separate.setAttributeNS(WORD_NS, qualified(like, 'fldCharType'), 'separate');
        const t = create(like, 't');
        t.textContent = text;
        return [separate, t];
    };
    // The fields open at this point in each story, innermost last: a text box (w:txbxContent) is a
    // story of its own, as in findPartFields
    const stories = new Map();
    const story = element => {
        let box = null;
        for (let el = element.parentElement; el && !box; el = el.parentElement) {
            if (el.namespaceURI === WORD_NS && el.localName === 'txbxContent') box = el;
        }
        if (!stories.has(box)) stories.set(box, []);
        return stories.get(box);
    };
    const complete = [];
    const simple = [];
    for (const el of Array.from(doc.getElementsByTagNameNS(WORD_NS, '*'))) {
        const name = el.localName;
        // A field nested in an instruction holds part of what Word shows, which isn't read here
        const nestIn = open => {
            const outer = open[open.length - 1];
            if (outer && !outer.separated) outer.nested = true;
        };
        if (name === 'fldSimple') {
            if (!fieldCharCounts(el)) continue;
            nestIn(story(el));
            if (el.getElementsByTagNameNS(WORD_NS, 'r').length === 0) simple.push(el);
            continue;
        }
        const run = el.parentElement;
        if ((name !== 'fldChar' && name !== 'instrText') || !run || run.namespaceURI !== WORD_NS || run.localName !== 'r' ||
            !fieldCharCounts(el)) {
            continue;
        }
        const open = story(el);
        const field = open[open.length - 1];
        if (name === 'instrText') {
            if (field && !field.separated) field.parts.push(el);
            continue;
        }
        const type = el.getAttribute('w:fldCharType');
        if (type === 'begin') {
            nestIn(open);
            open.push({ begin: el, parts: [], separated: false, nested: false });
        }
        else if (type === 'separate' && field) field.separated = true;
        else if (type === 'end' && field) {
            open.pop();
            if (!field.separated && !field.nested) complete.push({ ...field, end: el });
        }
    }

    for (const { begin, parts, end } of complete) {
        const display = displayFieldText(parts.map(part => part.textContent || '').join(''));
        if (!display) continue;
        // The w:instrText where the display text starts gives its formatting
        let offset = 0;
        const startPart = parts.find(part => {
            offset += (part.textContent || '').length;
            return offset > display.start;
        });
        // A result run just before the end: the end's run is split there when it holds anything
        // before the end, so the result follows all of the instruction
        const endRun = end.parentElement;
        let before = endRun;
        const ahead = [];
        for (let node = endRun.firstElementChild; node && node !== end; node = node.nextElementSibling) ahead.push(node);
        if (ahead.some(node => !(node.namespaceURI === WORD_NS && node.localName === 'rPr'))) {
            const tail = create(endRun, 'r');
            const endRPr = childElement(endRun, 'rPr');
            if (endRPr) tail.appendChild(endRPr.cloneNode(true));
            for (let node = end; node;) {
                const next = node.nextSibling;
                tail.appendChild(node);
                node = next;
            }
            endRun.parentNode.insertBefore(tail, endRun.nextSibling);
            before = tail;
        }
        const result = create(endRun, 'r');
        const rPr = childElement(startPart.parentElement, 'rPr');
        if (rPr) result.appendChild(rPr.cloneNode(true));
        for (const node of resultContent(endRun, display.text)) result.appendChild(node);
        before.parentNode.insertBefore(result, before);
        if (display.code === 'MACROBUTTON') prompts.add(begin);
    }

    for (const fldSimple of simple) {
        const display = displayFieldText(fldSimple.getAttribute('w:instr') || '');
        if (!display) continue;
        const result = create(fldSimple, 'r');
        result.appendChild(resultContent(fldSimple, display.text)[1]);
        fldSimple.appendChild(result);
        if (display.code === 'MACROBUTTON') prompts.add(fldSimple);
    }
    return prompts;
}

/**
 * A length in a VML element's style attribute, e.g. "width:120pt"
 * @param {Element} element - A VML element
 * @param {string} name - 'width' or 'height'
 * @returns {{value: number, unit: string}|null} The number and its lower-case unit ('' for a
 *   bare number), or null when the style doesn't give the length or gives it unreadably
 */
function vmlStyleLength(element, name) {
    const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)([a-z]*)$/i.exec(vmlStyleValue(element, name) || '');
    return match ? { value: parseFloat(match[1]), unit: match[2].toLowerCase() } : null;
}

/**
 * Whether a VML shape floats: its style, or that of a v:group holding it, has position:absolute,
 * as a picture Word wraps or places behind or in front of the text has in the VML it writes
 * @param {Element} shape - The v:shape (or other VML element) that owns a v:imagedata
 * @param {Element} container - The w:pict or w:object holding it, where to stop looking
 * @returns {boolean}
 */
function isVmlAbsolute(shape, container) {
    for (let el = shape; el && el !== container; el = el.parentElement) {
        if (el.namespaceURI !== VML_NS) continue;
        if ((vmlStyleValue(el, 'position') || '').toLowerCase() === 'absolute') return true;
    }
    return false;
}

/**
 * Points of a VML length. A bare number in a shape inside a v:group is in the group's
 * coordinate system (coordsize, 1000 by default), which the group's own width or height
 * spans; elsewhere it is in pixels. An element turned sideways lies along the group's other side.
 * @param {Element} element - The VML element the length belongs to
 * @param {string} name - 'width' or 'height'
 * @param {{value: number, unit: string}} length
 * @returns {number|null} Points, or null for an unknown unit or a group whose size is unreadable
 */
function vmlLengthToPoints(element, name, { value, unit }) {
    const group = element.parentElement;
    if (!unit && group && group.namespaceURI === VML_NS && group.localName === 'group') {
        const axis = !isSideways(vmlStyleTurn(element).units) ? name : name === 'width' ? 'height' : 'width';
        const groupLength = vmlStyleLength(group, axis);
        const coordinates = (group.getAttribute('coordsize') || '').split(',').map(part => parseFloat(part));
        const span = coordinates[axis === 'width' ? 0 : 1];
        const coordinateSize = Number.isFinite(span) ? span : 1000;
        if (!groupLength || !(coordinateSize > 0)) return null;
        return vmlLengthToPoints(group, axis, { value: value * groupLength.value / coordinateSize, unit: groupLength.unit });
    }
    const key = unit || 'px';
    return Object.prototype.hasOwnProperty.call(VML_POINTS_PER_UNIT, key) ? value * VML_POINTS_PER_UNIT[key] : null;
}

/**
 * Size of a VML shape from the width and height in its style attribute, scaled through any
 * v:group holding it (see pictureSize)
 * @param {Element} shape - The v:shape (or other VML element) that owns a v:imagedata
 * @param {{width: number, height: number}|null} [pixels] - The bitmap's size, when it is known
 * @returns {{width: number, height: number, guessed: boolean}} See pictureSize. A side that is 0
 *   counts as missing, as Word writes none it doesn't mean.
 */
function vmlShapeSize(shape, pixels = null) {
    const side = name => {
        const length = vmlStyleLength(shape, name);
        const points = length && vmlLengthToPoints(shape, name, length);
        return points > 0 ? points : NaN;
    };
    return pictureSize({ width: side('width'), height: side('height') }, null, pixels);
}

/**
 * Whether a VML element is a shape filled with a picture stretched to it (v:fill type="frame"), which
 * shows it as a v:imagedata would. One in a shape that has a v:imagedata isn't.
 * @param {Element} fill - A v:fill
 * @returns {boolean}
 */
function isPictureFill(fill) {
    const shape = fill.parentElement;
    return isVmlPaint(fill) && (fill.getAttribute('type') || '').trim().toLowerCase() === 'frame' &&
        !Array.from(shape.children).some(el => el.namespaceURI === VML_NS && el.localName === 'imagedata');
}

/**
 * Whether a v:fill paints a shape with a bitmap: a picture (see isPictureFill), or a texture or
 * pattern repeated over it
 * @param {Element} fill - A v:fill
 * @returns {boolean}
 */
function isVmlPaint(fill) {
    const shape = fill.parentElement;
    return Boolean(fill.getAttributeNS(RELATIONSHIPS_NS, 'id')) && Boolean(shape) && VML_SHAPE_ELEMENTS.includes(shape.localName) &&
        vmlBoolean(fill, 'on') !== false && vmlBoolean(shape, 'filled') !== false;
}

/**
 * Whether a shape Word shows with nothing in it can be seen: it has an outline, or a fill other
 * than white. A DrawingML shape's own properties come before its style's.
 * @param {Element} shape - A wps:wsp, a:sp or a VML shape
 * @returns {boolean}
 */
function isShapeVisible(shape) {
    const isWhite = color => /^(?:#?fff(?:fff)?|white|window)$/i.test((color || '').trim().split(' ')[0]);
    if (shape.namespaceURI === VML_NS) {
        const child = name => Array.from(shape.children).find(el => el.namespaceURI === VML_NS && el.localName === name);
        const on = (attribute, element) => {
            const own = vmlBoolean(element, 'on');
            return own !== null ? own : vmlBoolean(shape, attribute) !== false;
        };
        return on('stroked', child('stroke')) || (on('filled', child('fill')) && !isWhite(shape.getAttribute('fillcolor') || 'white'));
    }
    const named = name => Array.from(shape.children).find(el => el.localName === name);
    const properties = named('spPr');
    const style = named('style');
    const paint = element => Array.from(element ? element.children : [])
        .find(el => el.namespaceURI === DRAWING_NS && (el.localName === 'noFill' || el.localName.endsWith('Fill')));
    const styled = name => {
        const reference = style && childElement(style, name, DRAWING_NS);
        return Boolean(reference) && !['', '0', '1000'].includes((reference.getAttribute('idx') || '').trim());
    };
    const line = paint(properties && childElement(properties, 'ln', DRAWING_NS));
    if (line ? line.localName !== 'noFill' : styled('lnRef')) return true;
    const fill = paint(properties);
    if (!fill) return styled('fillRef');
    if (fill.localName === 'noFill') return false;
    const color = fill.localName === 'solidFill' ? fill.children[0] : null;
    return !(color && color.children.length === 0 && (isWhite(color.getAttribute('val')) || isWhite(color.getAttribute('lastClr')) ||
        ['bg1', 'lt1'].includes(color.getAttribute('val'))));
}

/**
 * The text drawn in an element: that of its text boxes, a locked canvas's shapes and VML WordArt,
 * and of the objects hidden in it, without deleted text or the branch of mc:AlternateContent that
 * isn't read. A run's own w:t isn't in a drawing, so it adds nothing.
 * @param {Element} element - A run child
 * @returns {string} One space between paragraphs
 */
function drawnText(element) {
    const paragraphs = [];
    const walk = (el, drawn) => {
        if (el.namespaceURI === MARKUP_COMPATIBILITY_NS && el.localName === 'AlternateContent') {
            const branch = alternateContentBranch(el);
            if (branch) walk(branch, drawn);
            return;
        }
        if (el.namespaceURI === WORD_NS && DELETED_RUN_WRAPPERS.includes(el.localName)) return;
        if (HIDDEN_OBJECTS.has(el)) paragraphs.push(HIDDEN_OBJECTS.get(el).text);
        // Text already copied into a text box beside it (see addTextBox)
        const copied = ['textpath', 'txBody'].includes(el.localName) && childElement(el.parentElement, 'txbxContent');
        if (copied) return;
        if (el.localName === 'p' && (el.namespaceURI === WORD_NS || el.namespaceURI === DRAWING_NS)) paragraphs.push('');
        if (el.localName === 't' && drawn && paragraphs.length > 0) paragraphs[paragraphs.length - 1] += el.textContent || '';
        if (el.namespaceURI === VML_NS && el.localName === 'textpath' && el.getAttribute('string')) paragraphs.push(el.getAttribute('string'));
        const inside = drawn || (el.namespaceURI === WORD_NS && el.localName === 'txbxContent') ||
            (el.namespaceURI === DRAWING_NS && el.localName === 'txBody');
        for (const child of el.children) walk(child, inside);
    };
    walk(element, false);
    return paragraphs.filter(text => text.trim() !== '').join(' ');
}

/**
 * Take the objects hidden in Word (the eye in the Selection Pane) out of a part, keeping their text
 * for the hiddenText finding (see HIDDEN_OBJECTS): a drawing whose wp:docPr is hidden, a member of a
 * DrawingML group whose cNvPr is, and a VML shape or group with visibility:hidden, whatever is
 * inside it. Done before the part is parsed, so their pictures aren't decoded and their text boxes'
 * lists don't count. wp:anchor has a hidden attribute too, which Word ignores.
 * @param {Document|Element} part
 */
function hideObjects(part) {
    const isHidden = el => ['1', 'true', 'on'].includes((el.getAttribute('hidden') || '').trim().toLowerCase());
    const holder = (element, matches) => {
        let el = element;
        while (el && !matches(el)) el = el.parentElement;
        return el;
    };
    const drawingOf = element => holder(element, el => el.namespaceURI === WORD_NS && PICTURE_ELEMENTS.includes(el.localName));
    // The drawings something was taken out of, with how to tell a shape left in them: looked for once
    // each, at the end, however many objects a drawing has
    const changed = new Map();
    const hide = (object, isLeft) => {
        const drawing = object && drawingOf(object);
        if (!drawing || !part.contains(object)) return;
        const before = object !== drawing && HIDDEN_OBJECTS.get(drawing);
        const text = [before && before.text, drawnText(object)].filter(Boolean).join(' ');
        if (object === drawing) while (drawing.firstChild) drawing.firstChild.remove();
        else object.remove();
        HIDDEN_OBJECTS.set(drawing, { text, whole: false });
        changed.set(drawing, isLeft);
    };
    for (const docPr of Array.from(part.getElementsByTagNameNS(WORDML_DRAWING_NS, 'docPr'))) {
        if (isHidden(docPr)) hide(drawingOf(docPr), () => true);
    }
    for (const properties of Array.from(part.getElementsByTagNameNS('*', 'cNvPr')).filter(isHidden)) {
        const member = holder(properties, el => GROUP_MEMBER_ELEMENTS.includes(el.localName));
        const group = member && holder(member.parentElement, el => ['wgp', 'wpc', 'lockedCanvas', 'grpSp'].includes(el.localName));
        if (group) hide(member, el => el.localName === 'pic' || GROUP_SHAPE_ELEMENTS.includes(el.localName));
    }
    for (const shape of Array.from(part.getElementsByTagNameNS(VML_NS, '*'))) {
        if (shape.localName !== 'group' && !VML_SHAPE_ELEMENTS.includes(shape.localName)) continue;
        if ((vmlStyleValue(shape, 'visibility') || '').toLowerCase() !== 'hidden') continue;
        hide(shape, el => el.namespaceURI === VML_NS && VML_SHAPE_ELEMENTS.includes(el.localName));
    }
    for (const [drawing, isLeft] of changed) {
        HIDDEN_OBJECTS.get(drawing).whole = !Array.from(drawing.getElementsByTagName('*')).some(isLeft);
    }
}

/**
 * Give an element a text box (w:txbxContent) holding text Word stores elsewhere, so it is parsed,
 * written and reported like a text box's: a locked canvas's text, VML WordArt, a SmartArt diagram's
 * words and a signature line's signer
 * @param {Element} holder - What the text box is added to
 * @param {Array<{align?: ?string, runs: Array<{text: string, bold?: boolean, italic?: boolean,
 *   underline?: boolean, font?: ?string, size?: ?number}>}>} paragraphs - align is a w:jc value, size in
 *   points; a line feed in a run's text is a line break
 */
function addTextBox(holder, paragraphs) {
    const element = (name, parent, value) => {
        const el = holder.ownerDocument.createElementNS(WORD_NS, `w:${name}`);
        if (value !== undefined) el.setAttributeNS(WORD_NS, 'w:val', String(value));
        parent.appendChild(el);
        return el;
    };
    const box = element('txbxContent', holder);
    for (const { align, runs } of paragraphs) {
        const para = element('p', box);
        if (align) element('jc', element('pPr', para), align);
        for (const { text, bold, italic, underline, font, size } of runs) {
            const run = element('r', para);
            const properties = element('rPr', run);
            if (font) {
                const fonts = element('rFonts', properties);
                fonts.setAttributeNS(WORD_NS, 'w:ascii', font);
                fonts.setAttributeNS(WORD_NS, 'w:hAnsi', font);
            }
            if (bold) element('b', properties);
            if (italic) element('i', properties);
            if (underline) element('u', properties, 'single');
            if (size) element('sz', properties, Math.round(size * 2));
            text.split('\n').forEach((line, i) => {
                if (i > 0) element('br', run);
                if (!line) return;
                const t = element('t', run);
                t.setAttribute('xml:space', 'preserve');
                t.textContent = line;
            });
        }
    }
}

/**
 * The paragraphs of a DrawingML text body (a:p), as addTextBox takes them. Colors aren't kept: text
 * drawn white on its shape's fill would be invisible without it.
 * @param {Element} body - An a:txBody, or a diagram point's dgm:t
 * @param {boolean} [formatted] - Whether to keep the runs' size, font, bold, italic and underline
 * @returns {Array<Object>} Empty when it shows no text
 */
function drawingParagraphs(body, formatted = true) {
    const paragraphs = childElements(body, 'p', DRAWING_NS).map(para => {
        const properties = childElement(para, 'pPr', DRAWING_NS);
        const align = { ctr: 'center', r: 'right', just: 'both' }[properties && properties.getAttribute('algn')];
        const runs = [];
        for (const child of para.children) {
            if (child.namespaceURI !== DRAWING_NS) continue;
            if (child.localName === 'br') runs.push({ text: '\n' });
            if (child.localName !== 'r' && child.localName !== 'fld') continue;
            const t = childElement(child, 't', DRAWING_NS);
            const run = { text: (t && t.textContent || '').replace(/\r\n?|\v/g, '\n') };
            const format = formatted && childElement(child, 'rPr', DRAWING_NS);
            if (format) {
                const isOn = name => ['1', 'true', 'on'].includes((format.getAttribute(name) || '').trim().toLowerCase());
                const size = Number(format.getAttribute('sz')) / 100;
                const latin = childElement(format, 'latin', DRAWING_NS);
                const font = latin && (latin.getAttribute('typeface') || '').trim();
                run.bold = isOn('b');
                run.italic = isOn('i');
                run.underline = !['none', null].includes(format.getAttribute('u'));
                run.size = size >= 1 ? size : null;
                // A name beginning with + is the theme's
                run.font = font && !font.startsWith('+') ? font : null;
            }
            runs.push(run);
        }
        return { align, runs };
    });
    return paragraphs.some(({ runs }) => runs.some(({ text }) => text.trim() !== '')) ? paragraphs : [];
}

/**
 * Put the text of a part's locked canvases (a:sp with an a:txBody, in an lc:lockedCanvas) and VML
 * WordArt (v:textpath string) in text boxes (see addTextBox). A header's watermark isn't text of the
 * document's own, nor is a text path that is turned off or a shape type's.
 * @param {Document|Element} part
 */
function addDrawnText(part) {
    for (const canvas of part.getElementsByTagNameNS(LOCKED_CANVAS_NS, 'lockedCanvas')) {
        for (const body of Array.from(canvas.getElementsByTagNameNS(DRAWING_NS, 'txBody'))) {
            // In a graphic frame it belongs to a table or chart, which is left out
            const inFrame = isInDrawingElement(body, canvas, 'graphicFrame');
            const paragraphs = inFrame ? [] : drawingParagraphs(body);
            if (paragraphs.length > 0) addTextBox(body.parentElement, paragraphs);
        }
    }
    for (const path of Array.from(part.getElementsByTagNameNS(VML_NS, 'textpath'))) {
        const shape = path.parentElement;
        const text = (path.getAttribute('string') || '').replace(/\r\n?/g, '\n');
        if (text.trim() === '' || !shape || !VML_SHAPE_ELEMENTS.includes(shape.localName) || vmlBoolean(path, 'on') === false ||
            WATERMARK_SHAPE_IDS.test(shape.getAttribute('id') || '')) continue;
        const size = vmlStyleLength(path, 'font-size');
        const points = size && (VML_POINTS_PER_UNIT[size.unit || 'px'] || NaN) * size.value;
        const format = {
            bold: /^(?:bold|bolder|[6-9]00)$/i.test(vmlStyleValue(path, 'font-weight') || ''),
            italic: /^(?:italic|oblique)$/i.test(vmlStyleValue(path, 'font-style') || ''),
            font: (vmlStyleValue(path, 'font-family') || '').split(',')[0].replace(/["']/g, '').trim() || null,
            size: points >= WORDART_FONT_SIZES.min && points <= WORDART_FONT_SIZES.max ? points : null
        };
        addTextBox(shape, text.split('\n').map(line => ({ runs: [{ text: line, ...format }] })));
    }
}

/**
 * Whether an element is inside a DrawingML element of a name, below an ancestor
 * @param {Element} element
 * @param {Element} ancestor - Where to stop looking
 * @param {string} localName
 * @returns {boolean}
 */
function isInDrawingElement(element, ancestor, localName) {
    for (let el = element.parentElement; el && el !== ancestor; el = el.parentElement) {
        if (el.namespaceURI === DRAWING_NS && el.localName === localName) return true;
    }
    return false;
}

/**
 * The words of a SmartArt diagram, in reading order: the points of its data model, each followed by
 * those under it as their connections (dgm:cxn, parOf) order them, then any that aren't connected.
 * Layout points and placeholder text ("[Text]") are left out.
 * @param {Document} data - The diagram's data part
 * @returns {Array<Object>} Paragraphs, as addTextBox takes them
 */
function diagramParagraphs(data) {
    const points = new Map(Array.from(data.getElementsByTagNameNS(DIAGRAM_NS, 'pt')).map(point => [point.getAttribute('modelId'), point]));
    const under = new Map();
    for (const connection of data.getElementsByTagNameNS(DIAGRAM_NS, 'cxn')) {
        if ((connection.getAttribute('type') || 'parOf') !== 'parOf') continue;
        const from = connection.getAttribute('srcId');
        if (!under.has(from)) under.set(from, []);
        under.get(from).push({ id: connection.getAttribute('destId'), order: Number(connection.getAttribute('srcOrd')) || 0 });
    }
    for (const connections of under.values()) connections.sort((a, b) => a.order - b.order);

    const roots = Array.from(points.keys()).filter(id => points.get(id).getAttribute('type') === 'doc');
    const seen = new Set();
    const paragraphs = [];
    // A stack rather than recursion, whose depth the document would decide
    for (const start of [...roots, ...points.keys()]) {
        const waiting = [start];
        while (waiting.length > 0) {
            const id = waiting.pop();
            const point = points.get(id);
            if (!point || seen.has(id)) continue;
            seen.add(id);
            for (const { id: next } of [...(under.get(id) || [])].reverse()) waiting.push(next);
            const properties = childElement(point, 'prSet', DIAGRAM_NS);
            const placeholder = properties && ['1', 'true'].includes(properties.getAttribute('phldr'));
            const text = childElement(point, 't', DIAGRAM_NS);
            if (text && !placeholder && !DIAGRAM_SKIPPED_POINTS.includes(point.getAttribute('type'))) {
                paragraphs.push(...drawingParagraphs(text, false));
            }
        }
    }
    return paragraphs;
}

// The text boxes of each part that Word continues in another box (see isLinkedBox), by document
const LINKED_BOXES = new WeakMap();

/**
 * Whether a shape is a further box of a chain of linked text boxes (Shape Format › Create Link),
 * whose text is all in the chain's first box: a wps:wsp with a wps:linkedTxbx, whose first box is in
 * the same part, or a VML shape another's mso-next-textbox names
 * @param {Element} shape - A wps:wsp or VML shape
 * @returns {boolean}
 */
function isLinkedBox(shape) {
    const doc = shape.ownerDocument;
    if (!LINKED_BOXES.has(doc)) {
        LINKED_BOXES.set(doc, {
            // A first box Word didn't number can only be told by there being one
            first: new Set(Array.from(doc.getElementsByTagNameNS(WORDPROCESSING_SHAPE_NS, 'txbx')).map(box => box.getAttribute('id') || '')),
            next: new Set(Array.from(doc.getElementsByTagNameNS(VML_NS, 'textbox'))
                .map(box => (vmlStyleValue(box, 'mso-next-textbox') || '').replace(/^#/, '')).filter(Boolean))
        });
    }
    const { first, next } = LINKED_BOXES.get(doc);
    if (shape.namespaceURI === VML_NS) return next.has(shape.getAttribute('id') || '');
    const link = childElement(shape, 'linkedTxbx', WORDPROCESSING_SHAPE_NS);
    return Boolean(link) && (first.has(link.getAttribute('id') || '') || first.has(''));
}

/**
 * Whether a parsed body paragraph reads as a petition's heading though no outline level makes it
 * one: non-empty text of at most MAX_PETITION_HEADING_LENGTH characters in which every text run
 * with visible text is bold, or every letter is upper case ("AÇIKLAMALAR :", "SONUÇ VE İSTEM")
 * @param {Object} paragraph - A parsed paragraph
 * @returns {boolean}
 */
function isPetitionHeading(paragraph) {
    const text = paragraphText(paragraph).trim();
    if (text === '' || text.length > MAX_PETITION_HEADING_LENGTH) return false;
    const visibleRuns = paragraph.runs.filter(run => run.type === 'text' && run.text.trim() !== '');
    if (visibleRuns.every(run => run.bold)) return true;
    return /\p{L}/u.test(text) && !/\p{Ll}/u.test(text);
}

/**
 * Whether an Office Math on/off property is on: present, with no m:val or one that isn't off
 * @param {Element|null} property - e.g. m:degHide
 * @returns {boolean}
 */
function mathIsOn(property) {
    if (!property) return false;
    if (!property.hasAttributeNS(MATH_NS, 'val')) return true;
    return !['0', 'false', 'off'].includes(property.getAttributeNS(MATH_NS, 'val'));
}

/**
 * A character an Office Math structure's properties set, e.g. m:dPr/m:begChr
 * @param {Element} element - The structure, e.g. m:d
 * @param {string} properties - Local name of its properties element, e.g. 'dPr'
 * @param {string} name - Local name of the character property, e.g. 'begChr'
 * @param {string} fallback - The character when the property or its m:val is missing
 * @returns {string} '' when m:val is empty: no character
 */
function mathCharacter(element, properties, name, fallback) {
    const pr = childElement(element, properties, MATH_NS);
    const property = pr && childElement(pr, name, MATH_NS);
    return property && property.hasAttributeNS(MATH_NS, 'val') ? property.getAttributeNS(MATH_NS, 'val') : fallback;
}

/**
 * Whether an element is inside an equation (m:oMath) below an ancestor
 * @param {Element} element
 * @param {Element} ancestor - Where to stop looking
 * @returns {boolean}
 */
function isInEquation(element, ancestor) {
    for (let el = element.parentElement; el && el !== ancestor; el = el.parentElement) {
        if (el.namespaceURI === MATH_NS && el.localName === 'oMath') return true;
    }
    return false;
}

/**
 * Whether an element is inside a Word element of this name below an ancestor, e.g. a run inside a
 * phonetic guide's guide text (w:rt)
 * @param {Element} element
 * @param {Element} ancestor - Where to stop looking
 * @param {string} localName - The Word element's local name
 * @returns {boolean}
 */
function isInWordElement(element, ancestor, localName) {
    for (let el = element.parentElement; el && el !== ancestor; el = el.parentElement) {
        if (el.namespaceURI === WORD_NS && el.localName === localName) return true;
    }
    return false;
}

/**
 * A copy of a finding's location, so the caller can't change the one the parser keeps
 * @param {Object} location - See DocxParser.addFinding
 * @returns {Object}
 */
function copyLocation(location) {
    const copy = { ...location };
    if (location.note) copy.note = { ...location.note };
    return copy;
}

/**
 * The w:sectPr of a section break: the one in a paragraph's w:pPr, which ends a section there
 * @param {Element} para - The w:p element
 * @returns {Element|null}
 */
function sectionBreakOf(para) {
    const pPr = childElement(para, 'pPr');
    return (pPr && childElement(pPr, 'sectPr')) || null;
}

/**
 * How a section starts after the previous one: its w:type, nextPage when it has none
 * (the w:type default). A missing final w:sectPr is a section with nothing set.
 * @param {Element|null} sectPr - The section's w:sectPr
 * @returns {string} e.g. 'nextPage', 'continuous', 'oddPage'
 */
function sectionStart(sectPr) {
    const type = sectPr && childElement(sectPr, 'type');
    return (type && type.getAttribute('w:val')) || 'nextPage';
}

/**
 * Whether a section has more than one text column: w:cols with w:num above 1, or more than one w:col
 * @param {Element} sectPr - The section's w:sectPr
 * @returns {boolean}
 */
function hasColumns(sectPr) {
    const cols = childElement(sectPr, 'cols');
    if (!cols) return false;
    return parseInt(cols.getAttribute('w:num'), 10) > 1 || childElements(cols, 'col').length > 1;
}

/**
 * Whether a footnote or endnote is written with its formatted paragraphs (see parseNoteParagraphs)
 * rather than an empty note's placeholder: it has text, or a paragraph that shows content
 * @param {string} text - The note's plain text (see noteText)
 * @param {?Array<{items: Array<Object>}>} paragraphs - Its parsed paragraphs
 * @returns {boolean}
 */
function noteShows(text, paragraphs) {
    return Boolean(text) || Boolean(paragraphs && paragraphs.some(({ items }) => items.some(showsContent)));
}

/**
 * Plain text of a parsed paragraph's text runs
 * @param {Object} paragraph - A parsed paragraph
 * @returns {string}
 */
function paragraphText(paragraph) {
    return paragraph.runs.filter(run => run.type === 'text').map(run => run.text).join('');
}

/**
 * What a positional tab (w:ptab, ECMA-376 Part 1, 17.3.3.23) aligns the text after it to
 * @param {Element} ptab - The w:ptab element
 * @returns {{alignment: ?number, relativeTo: ?string, leader: number, lostLeader: boolean}} alignment as
 *   a TabSet code (see POSITIONAL_TAB_ALIGNMENTS) and relativeTo ('margin' or 'indent'), each null when
 *   missing or unknown; leader as a TabSet code (see TAB_LEADERS), lostLeader for one with no UDF code
 */
function positionalTab(ptab) {
    const alignment = ptab.getAttribute('w:alignment');
    const relativeTo = ptab.getAttribute('w:relativeTo');
    const leader = ptab.getAttribute('w:leader');
    return {
        alignment: Object.hasOwn(POSITIONAL_TAB_ALIGNMENTS, alignment) ? POSITIONAL_TAB_ALIGNMENTS[alignment] : null,
        relativeTo: POSITIONAL_TAB_BASES.includes(relativeTo) ? relativeTo : null,
        leader: Object.hasOwn(TAB_LEADERS, leader) ? TAB_LEADERS[leader] : 0,
        lostLeader: LOST_TAB_LEADERS.includes(leader)
    };
}

/**
 * Whether an element is in a table cell (w:tc), however deep
 * @param {Element} element - The element to check
 * @returns {boolean}
 */
function inTableCell(element) {
    for (let el = element.parentElement; el; el = el.parentElement) {
        if (el.namespaceURI === WORD_NS && el.localName === 'tc') return true;
    }
    return false;
}

/**
 * No list groups given out yet in a part (see DocxParser.listGroup): the group each count is in
 * now, by counter, and the lists (and lists at a level) whose first paragraph has been met
 * @returns {{current: Map<string, {id: string, running: Set<number>, outOfStep: Set<number>}>, met: Set<string>}}
 */
function emptyListGroups() {
    return { current: new Map(), met: new Set() };
}

/**
 * Whether a list paragraph's marker is reported as listMarkers for itself: the UDF list attributes
 * approximate it (see listMarkerApproximated), or its level isn't defined (the numId guess)
 * @param {Object} numbering - The paragraph's numbering
 * @returns {boolean}
 */
function listMarkerReported(numbering) {
    return listMarkerApproximated(numbering) || numbering.format === undefined;
}

/**
 * Whether a paragraph's mark is deleted or moved away (w:pPr/w:rPr/w:del or w:moveFrom), so
 * Word's Accept All joins it to the next paragraph
 * @param {Element} para - The w:p element
 * @returns {boolean}
 */
function paragraphMarkDeleted(para) {
    const pPr = childElement(para, 'pPr');
    const rPr = pPr && childElement(pPr, 'rPr');
    return Boolean(rPr) && DELETED_MARK_ELEMENTS.some(name => childElement(rPr, name));
}

/**
 * Which of a table row's cells Word shows as one through the legacy horizontal merge
 * (w:tcPr/w:hMerge): a cell with w:val="restart" and the cells right after it with w:hMerge
 * whose w:val is missing or "continue". A continuation with no restart before it, and every
 * other cell, stands alone.
 * @param {Array<Element>} tcs - The row's w:tc elements
 * @returns {Array<Array<number>>} The w:tc positions (0-based) of each cell, in order
 */
function horizontalMerges(tcs) {
    const hMerge = tc => {
        const tcPr = childElement(tc, 'tcPr');
        const merge = tcPr && childElement(tcPr, 'hMerge');
        if (!merge) return null;
        const val = merge.getAttribute('w:val');
        return !val || val === 'continue' ? 'continue' : val;
    };
    const groups = [];
    let open = false;
    tcs.forEach((tc, position) => {
        const merge = hMerge(tc);
        if (open && merge === 'continue') {
            groups[groups.length - 1].push(position);
            return;
        }
        groups.push([position]);
        open = merge === 'restart';
    });
    return groups;
}

/**
 * Whether parsed cell content shows nothing: only paragraphs, none numbered, each with no
 * items or only empty text (see showsNothing)
 * @param {Array<Object>} blocks - Parsed paragraphs and tables
 * @returns {boolean}
 */
function blocksShowNothing(blocks) {
    return blocks.every(block => block.type === 'paragraph' && !block.numbering && showsNothing(block.runs));
}

/**
 * The text a text box shows of its own, as a textBoxes example (see parseParagraphBlocks): the
 * text of its first paragraph that has some, looking into its tables' cells, or '' when it has none.
 * Blocks in skip (those of a text box nested in it, reported on their own) aren't looked at.
 * @param {Array<Object>} blocks - The text box's parsed paragraphs and tables (see parseBlocks)
 * @param {WeakSet<Object>} skip - Blocks of nested text boxes
 * @returns {{shown: boolean, text: string}} shown: whether it shows anything, text other than
 *   whitespace or a picture
 */
function textBoxContent(blocks, skip) {
    const result = { shown: false, text: '' };
    const walk = list => {
        for (const block of list) {
            if (skip.has(block)) continue;
            if (block.type === 'paragraph') {
                const text = paragraphText(block);
                if (text.trim() !== '' || block.runs.some(item => item.type === 'image' && item.data)) result.shown = true;
                if (!result.text && text.trim() !== '') result.text = text;
            } else if (block.type === 'table') {
                for (const row of block.rows) {
                    for (const cell of row.cells) walk(cell.blocks);
                }
            }
        }
    };
    walk(blocks);
    return result;
}

/**
 * Whether Accept All removes this row and its contents (w:trPr/w:del)
 */
function tableRowDeleted(trPr) {
    return Boolean(trPr && childElement(trPr, 'del'));
}

/**
 * Whether a parsed paragraph has nothing left: no items, or only whitespace text. With its mark
 * deleted too (see paragraphMarkDeleted), Word's Accept All removes it.
 * @param {Array<Object>} items - Its parsed items (see parseRun)
 * @returns {boolean}
 */
function nothingLeft(items) {
    return items.every(item => item.type === 'text' && item.text.trim() === '');
}

/**
 * Whether a parsed paragraph shows nothing at all: no items, or only empty text. Unlike
 * nothingLeft, a space counts: in a paragraph joined to the next (see parseParagraphAt) it
 * separates the words on either side.
 * @param {Array<Object>} items - Its parsed items (see parseRun)
 * @returns {boolean}
 */
function showsNothing(items) {
    return items.every(item => item.type === 'text' && item.text === '');
}

/**
 * Whether an element is inside deleted or moved-away content (w:del, w:moveFrom) of a paragraph
 * @param {Element} element - A run
 * @param {Element} ancestor - The paragraph to stop at
 * @returns {boolean}
 */
function isDeletedRun(element, ancestor) {
    for (let el = element.parentElement; el && el !== ancestor; el = el.parentElement) {
        if (el.namespaceURI === WORD_NS && DELETED_RUN_WRAPPERS.includes(el.localName)) return true;
    }
    return false;
}

/**
 * Whether a parsed run item shows something in the UDF: text other than whitespace, a picture
 * with data, or a note reference
 * @param {Object} item - See parseRun
 * @returns {boolean}
 */
function showsContent(item) {
    if (item.type === 'text') return item.text.trim() !== '';
    if (item.type === 'image') return Boolean(item.data);
    return item.type === 'footnoteRef' || item.type === 'endnoteRef';
}

/**
 * The identity of a tab stop position: stops are at the same position when their keys are
 * equal. A length converts to slightly different numbers of points depending on its unit
 * (432 twips is 21.6, 0.3in is 21.599999999999998), so positions are compared to a millionth
 * of a point. That is far finer than a twip (0.05 points), the closest two stops Word keeps.
 * @param {number} position - Points, as measureToPoints gives them
 * @returns {string}
 */
function tabStopKey(position) {
    return position.toFixed(TAB_POSITION_PRECISION);
}

/**
 * Merge layers of paragraph properties (see readParagraphProperties), outermost first: the
 * nearest layer that sets a property wins. Tab stops add to and clear the inherited ones instead
 * of replacing them, so every layer's tab operations are kept, outermost first; border edges
 * inherit one by one, not as a whole w:pBdr.
 * @param {Array<Object>} layers - Paragraph properties, outermost (inherited) first
 * @returns {Object} Only the properties set somewhere
 */
function mergeParagraphLayers(layers) {
    const paragraph = Object.assign({}, ...layers);
    const tabs = layers.flatMap(layer => layer.tabs || []);
    if (tabs.length > 0) paragraph.tabs = tabs;
    else delete paragraph.tabs;
    const borderEdges = Object.assign({}, ...layers.map(layer => layer.borderEdges));
    if (Object.keys(borderEdges).length > 0) paragraph.borderEdges = borderEdges;
    else delete paragraph.borderEdges;
    return paragraph;
}

/**
 * An Error for a parse failure the app explains to the user
 * @param {string} code - A PARSE_FAILURES key
 * @returns {Error}
 */
function parseFailure(code) {
    const error = new Error(PARSE_FAILURES[code]);
    error.code = code;
    return error;
}

/**
 * Name of the part a relationship targets, without a leading slash: an absolute target
 * from the package root, a relative one from the folder of the part the relationship
 * belongs to (ECMA-376 Part 2, 9.3)
 * @param {string} sourcePart - The part whose relationship it is ('' for the package)
 * @param {string} target - The relationship's Target
 * @returns {string}
 */
function resolvePartName(sourcePart, target) {
    const segments = target.startsWith('/') ? [] : sourcePart.split('/').slice(0, -1);
    for (const segment of target.split('/')) {
        if (segment === '..') segments.pop();
        else if (segment && segment !== '.') segments.push(segment);
    }
    return segments.join('/');
}

/**
 * Read the bytes of a parse() input
 * @param {Blob|ArrayBuffer|Uint8Array} file - A browser File, or a Buffer in the tests
 * @param {number} [length] - Read only this many leading bytes
 * @returns {Promise<Uint8Array|null>} null for an input that isn't one of those
 */
async function readBytes(file, length) {
    if (file && typeof file.arrayBuffer === 'function' && typeof file.slice === 'function') {
        const blob = length === undefined ? file : file.slice(0, length);
        return new Uint8Array(await blob.arrayBuffer());
    }
    let bytes = null;
    if (ArrayBuffer.isView(file)) {
        bytes = new Uint8Array(file.buffer, file.byteOffset, file.byteLength);
    } else if (Object.prototype.toString.call(file) === '[object ArrayBuffer]') {
        bytes = new Uint8Array(file);
    }
    return bytes && length !== undefined ? bytes.subarray(0, length) : bytes;
}

/**
 * A parse failure that a part read raises: an optional part's reader must not swallow it,
 * since it says the whole package can't be read safely
 * @param {string} code - 'tooLarge', or 'corrupt' for a part longer than its declared size
 * @returns {Error}
 */
function partReadFailure(code) {
    const error = parseFailure(code);
    error.fatal = true;
    return error;
}

/**
 * Rethrow a failure no optional part's reader may swallow (see partReadFailure)
 * @param {*} error - What a part's reader caught
 */
function rethrowFatal(error) {
    if (error && error.fatal) throw error;
}

/**
 * Uncompressed size a ZIP entry declares in its central directory record, which JSZip
 * 3.10.1 keeps on the entry's compressed data. Read defensively: it's not public API.
 * JSZip reads the 32-bit field as a signed integer, so a size of 2 GiB or more comes back
 * negative and is turned back into the unsigned value.
 * @param {JSZipObject} file - The part
 * @returns {number|null} null when the entry doesn't say
 */
function declaredSize(file) {
    const size = file && file._data && file._data.uncompressedSize;
    return Number.isInteger(size) && size >= -0x80000000 && size <= 0xFFFFFFFF ? size >>> 0 : null;
}

/**
 * Decompress a part through JSZip's stream API, stopping as soon as it produces more bytes
 * than it declares ('corrupt') or than the limit allows ('tooLarge'), so a size field that
 * lies can't make it allocate past the limit
 * @param {JSZipObject} file - The part
 * @param {number} limit - Most bytes the part may decompress to
 * @param {number|null} declared - Its declared uncompressed size, if known
 * @returns {Promise<Uint8Array>}
 */
function inflatePart(file, limit, declared) {
    return new Promise((resolve, reject) => {
        const chunks = [];
        let length = 0;
        let settled = false;
        let stream;
        const fail = error => {
            if (settled) return;
            settled = true;
            if (stream) stream.pause();
            reject(error);
        };
        try {
            stream = file.internalStream('uint8array');
        } catch (error) {
            fail(error);
            return;
        }
        stream.on('data', chunk => {
            // A paused stream still delivers what the chunk being decompressed produces
            if (settled) return;
            length += chunk.length;
            if (declared !== null && length > declared) return fail(partReadFailure('corrupt'));
            if (length > limit) return fail(partReadFailure('tooLarge'));
            chunks.push(chunk);
        }).on('error', fail).on('end', () => {
            if (settled) return;
            settled = true;
            const bytes = new Uint8Array(length);
            let offset = 0;
            for (const chunk of chunks) {
                bytes.set(chunk, offset);
                offset += chunk.length;
            }
            resolve(bytes);
        });
        stream.resume();
    });
}

/**
 * Decode an XML part's bytes as text. A package part may be UTF-8 or UTF-16 (ECMA-376
 * Part 2), told apart by its byte order mark or, without one, by how the leading "<" is encoded
 * @param {Uint8Array} bytes - The part
 * @returns {string}
 */
function decodeXmlPart(bytes) {
    let encoding = 'utf-8';
    if ((bytes[0] === 0xFF && bytes[1] === 0xFE) || (bytes[0] === 0x3C && bytes[1] === 0x00)) {
        encoding = 'utf-16le';
    } else if ((bytes[0] === 0xFE && bytes[1] === 0xFF) || (bytes[0] === 0x00 && bytes[1] === 0x3C)) {
        encoding = 'utf-16be';
    }
    return new TextDecoder(encoding).decode(bytes);
}

/**
 * Names of the streams directly in a compound file's root storage (MS-CFB). The directory
 * is read by following its sector chain through the FAT, and only the root's children are
 * visited, so a stream nested in a storage (an embedded object) or in another stream's
 * bytes (an embedded file) doesn't count.
 * @param {Uint8Array} bytes - The whole compound file
 * @returns {Set<string>} Empty for a malformed file
 */
function compoundRootStreams(bytes) {
    const names = new Set();
    if (bytes.length < 512) return names;
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const uint32 = offset => (offset + 4 <= bytes.length ? view.getUint32(offset, true) : COMPOUND_NO_STREAM);
    const sectorShift = view.getUint16(0x1E, true);
    if (sectorShift !== 9 && sectorShift !== 12) return names;
    const sectorSize = 1 << sectorShift;
    const sectorCount = Math.ceil(bytes.length / sectorSize);
    // The header fills sector -1, so sector n starts one sector further in
    const sectorOffset = sector => (sector + 1) * sectorSize;

    // FAT sector numbers: the first 109 are in the header, the rest in the DIFAT sector chain
    const fatSectorCount = Math.min(uint32(0x2C), sectorCount);
    const fatSectors = [];
    for (let i = 0; i < 109 && fatSectors.length < fatSectorCount; i++) fatSectors.push(uint32(0x4C + i * 4));
    for (let difat = uint32(0x44), hops = 0; fatSectors.length < fatSectorCount && difat < sectorCount &&
        hops < sectorCount; difat = uint32(sectorOffset(difat) + sectorSize - 4), hops++) {
        for (let i = 0; i < sectorSize / 4 - 1 && fatSectors.length < fatSectorCount; i++) {
            fatSectors.push(uint32(sectorOffset(difat) + i * 4));
        }
    }
    const perFatSector = sectorSize / 4;
    const nextSector = sector => {
        const fatSector = fatSectors[Math.floor(sector / perFatSector)];
        return fatSector === undefined ? COMPOUND_END_OF_CHAIN
            : uint32(sectorOffset(fatSector) + (sector % perFatSector) * 4);
    };

    // Directory entries are 128 bytes; entry n is the nth in the directory chain
    const entries = [];
    for (let sector = uint32(0x30), hops = 0; sector < sectorCount && hops < sectorCount;
        sector = nextSector(sector), hops++) {
        for (let offset = 0; offset < sectorSize; offset += 128) entries.push(sectorOffset(sector) + offset);
    }
    const isEntry = id => entries[id] !== undefined && entries[id] + 128 <= bytes.length;
    if (!isEntry(0) || bytes[entries[0] + 66] !== 5) return names;

    // The root's children form a tree linked by left (68) and right (72) sibling IDs
    const pending = [uint32(entries[0] + 76)];
    const seen = new Set();
    while (pending.length > 0) {
        const id = pending.pop();
        if (!isEntry(id) || seen.has(id)) continue;
        seen.add(id);
        const entry = entries[id];
        pending.push(uint32(entry + 68), uint32(entry + 72));
        // A stream (type 2) with a UTF-16LE name of nameLength bytes, terminator included
        const nameLength = view.getUint16(entry + 64, true);
        if (bytes[entry + 66] !== 2 || nameLength < 2 || nameLength > 64) continue;
        let name = '';
        for (let i = 0; i < nameLength / 2 - 1; i++) name += String.fromCharCode(view.getUint16(entry + i * 2, true));
        names.add(name);
    }
    return names;
}

class DocxParser {
    constructor() {
        this.zip = null;
        this.documentPath = 'word/document.xml';
        this.document = null;
        this.relationships = {};
        // The relationships of the header or footer part being parsed, which its pictures
        // resolve through (see embedPicture); null while the main document part is parsed
        this.partRelationships = null;
        this.images = {};
        this.imageFormats = {};
        // Their pixel sizes, where the header gives one (see pixelSize), and which are cut short
        // (see isCutShort), by part name
        this.imageSizes = {};
        this.damagedImages = new Set();
        // The cropped, turned, flipped or recolored pictures found while parsing, in document order (see
        // applyTransforms)
        this.transformedPictures = [];
        // Cuts a picture down to its crop, then flips, turns and recolors it, writing a GIF, BMP
        // or WebP as PNG: (bytes, format, crop, turn, color) => Promise<Uint8Array> (see
        // canvasCropImage). Without one, as outside a browser, such a picture is embedded as it
        // is stored and reported (croppedImages, rotatedImages, pictureEffects, unsupportedImage).
        // Tests give their own.
        this.cropImage = typeof createImageBitmap === 'function' ? canvasCropImage : null;
        this.footnotes = {};
        this.endnotes = {};
        // The [code, example] findings of each note's text, recorded when a reference to it is converted
        this.noteFindings = { footnote: {}, endnote: {} };
        // The formatted paragraphs of each note (see parseNoteParagraphs), keyed like footnotes and endnotes
        this.noteParagraphs = { footnote: {}, endnote: {} };
        this.numbering = {};
        // The counter each list (w:num) numbers with and the levels its overrides restart, by numId (see parseNumbering)
        this.listCounters = new Map();
        // Where each list paragraph's numbering was parsed: its location and whether it is in a cell
        // written empty (see assignListGroups)
        this.listPlaces = new WeakMap();
        // The ListIds given out in the whole document, and the first number a new one may take
        this.usedListIds = new Set();
        this.nextListId = 1;
        // Whether the numbering part exists but couldn't be read, so a list missing from this.numbering may exist
        this.numberingUnreadable = false;
        // The theme's Latin typefaces, which w:asciiTheme names (see parseThemeFonts)
        this.themeFonts = { major: null, minor: null };
        this.styles = this.emptyStyles();
        this.findings = {};
        // The elements reported as unrecognizedContent, so what is inside one isn't reported again
        this.unrecognizedElements = new WeakSet();
        this.inDiscardedCell = false;
        // How many tables deep the content being parsed is (see parseTable): 0 outside any table
        this.tableDepth = 0;
        // The whole-table paragraph properties of the table whose cells are being parsed (see
        // parseTable and tableParagraphLayer): {} outside any table
        this.tableParagraph = {};
        // Its whole-table run properties (see tableRunLayer): {} outside any table
        this.tableRun = {};
        // Whether a note's paragraphs are being parsed (see parseNoteParagraphs): addFinding records
        // nothing, since noteText's findings are recorded once per reference instead, and parseRun
        // leaves out note references
        this.parsingNote = false;
        // What the pictures of the note being parsed report, kept to be recorded once per reference
        // to it (see pictureFinding and queueTransform): null outside parseNoteParagraphs
        this.notePictures = null;
        // Where findings are recorded now (see addFinding), and the body's paragraph and table counts
        // and last heading so far (see parseBodyBlocks)
        this.location = { kind: 'document' };
        this.body = { paragraphs: 0, tables: 0, headings: { outline: null, petition: null } };
        // The paragraphs of each part or note a finding's place was looked up in (see nearestParagraphText)
        this.paragraphHints = new WeakMap();
        // The parsed blocks of each text box, so a text box holding another reports only its own (see parseParagraphBlocks)
        this.textBoxBlocks = new WeakSet();
        // The reported fields of each part (see partFields), whether each run parseRun parsed
        // shows, and the body's fields met so far with where they are (see reportBodyFields)
        this.fieldsByPart = new WeakMap();
        // The MACROBUTTON fields given their display text as a result (see addDisplayFieldResults)
        this.promptFields = new Set();
        this.runShown = new WeakMap();
        this.bodyFields = [];
        // The content controls showing their placeholder text met so far, with where each was first
        // met and the text shown in it (see meetPlaceholders)
        this.placeholders = new Map();
        // Each parsed paragraph's resolved paragraph style id and whether it has contextual
        // spacing (see applyContextualSpacing)
        this.contextualSpacing = new WeakMap();
        // Each parsed paragraph's sides with HTML auto spacing (see applyAutoSpacing)
        this.autoSpacing = new WeakMap();
        // Each parsed paragraph pulled into the page margin, with its marginIndents location,
        // reported once its layout is known to be written (see reportMarginIndents)
        this.marginIndentNotes = new WeakMap();
        // Each parsed paragraph holding a positional tab, with where it is, settled once the
        // paragraph is known as written, joins included (see settlePositionalTabs)
        this.positionalTabPlaces = new WeakMap();
        // The written text width in points, which positional tabs are placed by (see placePositionalTabs)
        this.textWidth = writtenTextWidth({});
        // Each parsed numbered paragraph's list: its w:numId and whether its own w:numPr sets it,
        // rather than its paragraph style (see applyAutoSpacing)
        this.listItems = new WeakMap();
        // Whether HTML auto spacing follows Word's HTML rules, which the compatibility option
        // w:doNotUseHTMLParagraphAutoSpacing turns off (see readHtmlAutoSpacing)
        this.htmlAutoSpacing = true;
        this.endnotesMoved = false;
        // How each kind of note is numbered (see parseNoteNumbering), and the kinds whose
        // unsupported number format has been reported
        this.noteNumbering = { footnote: null, endnote: null };
        this.noteNumberingReported = new Set();
        // Whether a column break (w:br w:type="column") starts a new page: when no section of the
        // document has more than one column, as Word has no next column to move to (see parseRun)
        this.columnBreaksPage = false;
        // Decompression limits, in bytes; tests lower them instead of building huge files
        this.limits = { part: MAX_PART_BYTES, total: MAX_TOTAL_BYTES };
        this.partBytes = new Map();
        this.bytesRead = 0;
    }

    /**
     * Parse a DOCX file
     * @param {File} file - The DOCX file to parse
     * @returns {Promise<Object>} Parsed document structure
     */
    async parse(file) {
        try {
            // Reset state: the app reuses one parser for every file
            this.relationships = {};
            this.partRelationships = null;
            this.images = {};
            this.imageFormats = {};
            this.imageSizes = {};
            this.damagedImages = new Set();
            this.transformedPictures = [];
            this.footnotes = {};
            this.endnotes = {};
            this.noteFindings = { footnote: {}, endnote: {} };
            this.noteParagraphs = { footnote: {}, endnote: {} };
            this.numbering = {};
            this.listCounters = new Map();
            this.listPlaces = new WeakMap();
            this.usedListIds = new Set();
            this.nextListId = 1;
            this.numberingUnreadable = false;
            this.themeFonts = { major: null, minor: null };
            this.styles = this.emptyStyles();
            this.findings = {};
            this.unrecognizedElements = new WeakSet();
            this.inDiscardedCell = false;
            this.tableDepth = 0;
            this.tableParagraph = {};
            this.tableRun = {};
            this.parsingNote = false;
            this.notePictures = null;
            this.location = { kind: 'document' };
            this.body = { paragraphs: 0, tables: 0, headings: { outline: null, petition: null } };
            this.paragraphHints = new WeakMap();
            this.textBoxBlocks = new WeakSet();
            this.fieldsByPart = new WeakMap();
            this.promptFields = new Set();
            this.runShown = new WeakMap();
            this.bodyFields = [];
            this.placeholders = new Map();
            this.contextualSpacing = new WeakMap();
            this.autoSpacing = new WeakMap();
            this.marginIndentNotes = new WeakMap();
            this.positionalTabPlaces = new WeakMap();
            this.listItems = new WeakMap();
            this.htmlAutoSpacing = true;
            this.endnotesMoved = false;
            this.noteNumbering = { footnote: null, endnote: null };
            this.noteNumberingReported = new Set();
            this.columnBreaksPage = false;
            this.embeddedChunks = 0;
            this.partBytes = new Map();
            this.bytesRead = 0;

            // A compound file is not a ZIP: name why it can't be read instead of a generic failure
            await this.rejectCompoundFile(file);

            // Load the DOCX as a ZIP
            this.zip = await JSZip.loadAsync(file);
            this.documentPath = await this.findMainDocument();

            // Parse relationships to find media files
            await this.parseRelationships();

            // Parse list definitions
            await this.parseNumbering();

            // Read the theme's fonts, which styles and runs name through w:asciiTheme
            await this.parseThemeFonts();

            // Parse style definitions
            await this.parseStyles();

            // How paragraphs with HTML auto spacing are spaced (see applyAutoSpacing)
            this.htmlAutoSpacing = await this.readHtmlAutoSpacing();

            // Parse the main document content. A malformed part parses to a parsererror
            // document instead of throwing (or, in Chromium, keeps a partial w:document with a
            // parsererror inside), and would convert to a blank UDF
            const documentFile = this.zip.file(this.documentPath);
            if (!documentFile) throw parseFailure('corrupt');
            this.document = parseXml(await this.readXmlPart(documentFile));
            const root = this.document.documentElement;
            if (!root || this.document.getElementsByTagName('parsererror').length > 0) {
                throw parseFailure('corrupt');
            }
            await this.prepareDrawings(this.document, this.relationships);
            this.addDisplayFieldResults(this.document);
            // A well-formed Strict Open XML document is not damaged, just in a namespace not read here
            if (root.namespaceURI === STRICT_WORD_NS && root.localName === 'document') {
                throw parseFailure('strict');
            }
            if (root.namespaceURI !== WORD_NS || root.localName !== 'document') {
                throw parseFailure('corrupt');
            }

            // Column breaks start a new page in a document with no multi-column section (see parseRun)
            this.columnBreaksPage = !this.bodySections().some(sectPr => sectPr && hasColumns(sectPr));

            // The page setup is written once, from the final section; its text width places
            // positional tabs wherever they are (see placePositionalTabs)
            const pageSetup = await this.parsePageSetup();
            this.textWidth = writtenTextWidth(pageSetup);

            // Parse footnotes and endnotes, after the styles their runs' hidden formatting resolves
            // through and the text width their positional tabs are placed by
            this.footnotes = await this.parseNotes('footnote');
            this.endnotes = await this.parseNotes('endnote');

            // The final section's default header and footer are converted; other header and
            // footer text, and comments, are not, and are noted
            const headersFooters = await this.parseHeadersFooters();
            await this.detectComments();

            // Whether converting moves endnotes Word places per section or renumbers;
            // each converted endnote reference then gets a finding
            this.endnotesMoved = await this.endnotesAreMoved();

            // How footnotes and endnotes are numbered; an automatic reference in a format the
            // generator can't write gets a finding
            this.noteNumbering = {
                footnote: await this.parseNoteNumbering('footnote'),
                endnote: await this.parseNoteNumbering('endnote')
            };

            // Decode the pictures the document shows, then extract document elements
            await this.extractImages();
            const elements = await this.extractElements();
            // The list groups, from the paragraphs as they are written (see assignListGroups)
            this.assignListGroups(headersFooters, elements);
            const defaultTabStop = await this.readDefaultTabStop();
            if (await this.pageLayoutLost(pageSetup)) this.addFinding('pageLayout', '', { kind: 'document' });
            this.reportBodyFields();
            this.reportPlaceholders();

            // Cut cropped pictures, the header's and footer's included, down to what they show,
            // and turn and mirror them as Word does
            await this.applyTransforms();

            // A body whose only content is embedded chunks (w:altChunk), which aren't converted,
            // would give an empty UDF
            if (this.embeddedChunks > 0 && !this.flattenToParagraphs(elements).some(paragraph =>
                paragraph.runs.some(showsContent))) {
                throw parseFailure('embeddedOnly');
            }

            return {
                elements: elements,
                header: headersFooters.header,
                footer: headersFooters.footer,
                images: this.images,
                footnotes: this.footnotes,
                endnotes: this.endnotes,
                footnoteFormat: this.noteNumbering.footnote.format,
                footnoteStart: this.noteNumbering.footnote.start,
                endnoteFormat: this.noteNumbering.endnote.format,
                endnoteStart: this.noteNumbering.endnote.start,
                pageSetup,
                defaultTabStop,
                findings: this.listFindings()
            };
        } catch (error) {
            console.error('Error parsing DOCX:', error);
            if (Object.prototype.hasOwnProperty.call(PARSE_FAILURES, error && error.code)) {
                throw parseFailure(error.code);
            }
            throw new Error('Failed to parse DOCX file. Make sure it is a valid Word document.');
        }
    }

    /**
     * Throw if the file is an OLE compound file: 'encrypted' when its root storage holds
     * an EncryptionInfo stream (a password-protected .docx), 'legacyDoc' otherwise
     * @param {Blob|ArrayBuffer|Uint8Array} file - The input given to parse()
     */
    async rejectCompoundFile(file) {
        const header = await readBytes(file, COMPOUND_FILE_SIGNATURE.length);
        if (!header || header.length < COMPOUND_FILE_SIGNATURE.length ||
            !COMPOUND_FILE_SIGNATURE.every((byte, i) => header[i] === byte)) {
            return;
        }
        throw parseFailure(compoundRootStreams(await readBytes(file)).has(ENCRYPTION_INFO_STREAM) ? 'encrypted' : 'legacyDoc');
    }

    /**
     * Path of the main document part: the target of the package's officeDocument
     * relationship in _rels/.rels, which Word usually but not always names word/document.xml
     * @returns {Promise<string>}
     */
    async findMainDocument() {
        const relsFile = this.zip.file('_rels/.rels');
        if (relsFile) {
            const relsDoc = parseXml(await this.readXmlPart(relsFile));
            for (const rel of relsDoc.getElementsByTagName('Relationship')) {
                if (!OFFICE_DOCUMENT_RELATIONSHIPS.includes(rel.getAttribute('Type'))) continue;
                // Targets in _rels/.rels are relative to the package root
                const path = resolvePartName('', rel.getAttribute('Target') || '');
                if (this.zip.file(path)) return path;
            }
        }
        return 'word/document.xml';
    }

    /**
     * Parse the main document part's relationships (see readRelationships)
     */
    async parseRelationships() {
        this.relationships = await this.readRelationships(this.documentPath);
    }

    /**
     * Read a part's relationships, each with the name of the part it targets (path), resolved
     * relative to that part, or null for an external target such as a hyperlink
     * @param {string} partPath - The part's name, e.g. word/header1.xml
     * @returns {Promise<Object<string, {target: string, type: string, path: string|null}>>} Keyed
     *   by relationship id; empty when the part has no relationships
     */
    async readRelationships(partPath) {
        const relationships = {};
        // A part's relationships live in _rels/<part name>.rels next to it
        const relsFile = this.zip.file(partPath.replace(/[^/]*$/, name => `_rels/${name}.rels`));
        if (!relsFile) return relationships;

        const relsXml = await this.readXmlPart(relsFile);
        const relsDoc = parseXml(relsXml);

        for (const rel of relsDoc.getElementsByTagName('Relationship')) {
            const id = rel.getAttribute('Id');
            const target = rel.getAttribute('Target');
            const type = rel.getAttribute('Type');
            const path = rel.getAttribute('TargetMode') === 'External' || !target
                ? null : resolvePartName(partPath, target);
            relationships[id] = { target, type, path };
        }
        return relationships;
    }

    /**
     * Name of the supporting part the main document part relates to with this
     * relationship type, or where Word puts it when the document has no such relationship
     * @param {string} type - The relationship type, after PART_RELATIONSHIP_TYPE
     * @param {string} fallback - The part's usual name
     * @returns {string}
     */
    relatedPart(type, fallback) {
        const rel = Object.values(this.relationships).find(rel => rel.type === PART_RELATIONSHIP_TYPE + type && rel.path);
        return rel ? rel.path : fallback;
    }

    /**
     * Read a part's bytes within the decompression limits: refused ('tooLarge') before
     * decompressing when its declared size passes the per-part limit or what is left of the
     * total for this parse, and stopped early when it produces more than either allows. A
     * part read again counts toward the total once.
     * @param {JSZipObject} file - The part
     * @returns {Promise<Uint8Array>}
     */
    async readPart(file) {
        const counted = this.partBytes.get(file.name) || 0;
        const limit = Math.min(this.limits.part, this.limits.total - (this.bytesRead - counted));
        const declared = declaredSize(file);
        if (declared !== null && declared > limit) throw partReadFailure('tooLarge');
        const bytes = await inflatePart(file, limit, declared);
        this.bytesRead += bytes.length - counted;
        this.partBytes.set(file.name, bytes.length);
        return bytes;
    }

    /**
     * Read an XML part as text, within the decompression limits
     * @param {JSZipObject} file - The part
     * @returns {Promise<string>}
     */
    async readXmlPart(file) {
        return decodeXmlPart(await this.readPart(file));
    }

    /**
     * Decode the images a part shows, keyed by part name: those an a:blip embeds or a VML
     * v:imagedata or picture fill shows (legacy pictures and OLE object previews; see
     * pictureSources). An image part nothing
     * shows (left over from a deleted picture, or in the mc:AlternateContent branch that
     * isn't read) is never decompressed. An image already decoded isn't read again.
     * @param {Array<Element>} [containers] - Where the pictures are: the main document by
     *   default, text-box pictures included
     * @param {Object} [relationships] - The relationships of the part the containers are in
     *   (see readRelationships)
     * @param {boolean} [skipTextBoxes] - Leave out pictures inside a text box (w:txbxContent)
     *   anchored in a container: in a header or footer, whose text boxes aren't converted, and in a
     *   note, whose text boxes' paragraphs are containers of their own (see noteShownRuns)
     */
    async extractImages(containers = [this.document], relationships = this.relationships, skipTextBoxes = false) {
        const references = containers.flatMap(container => this.pictureSources(container)
            .map(element => [element, this.pictureRelationship(element, relationships), container]));
        const embeds = new Set(references
            .filter(([element, id, container]) => id && this.isInReadBranch(element) &&
                !(skipTextBoxes && this.isInTextBox(element, container)))
            .map(([, id]) => id));
        for (const id of embeds) {
            if (!Object.prototype.hasOwnProperty.call(relationships, id)) continue;
            const { type, path } = relationships[id];
            if (type !== PART_RELATIONSHIP_TYPE + 'image' || !path || this.images[path]) continue;
            const file = this.zip.file(path);
            if (!file) continue;

            const data = await this.readPart(file);
            this.images[path] = arrayBufferToBase64(data);
            this.imageFormats[path] = imageFormat(data);
            this.imageSizes[path] = pixelSize(data, this.imageFormats[path]);
            if (isCutShort(data, this.imageFormats[path])) this.damagedImages.add(path);
        }
    }

    /**
     * The elements inside another that show a picture part: each a:blip, v:imagedata and shape filled
     * with a picture in VML (see isPictureFill)
     * @param {Element|Document} container
     * @returns {Array<Element>}
     */
    pictureSources(container) {
        return [
            ...container.getElementsByTagNameNS(DRAWING_NS, 'blip'),
            ...container.getElementsByTagNameNS(VML_NS, 'imagedata'),
            ...Array.from(container.getElementsByTagNameNS(VML_NS, 'fill')).filter(isPictureFill)
        ];
    }

    /**
     * The relationship id of the picture part an element shows: an a:blip's r:embed, or, when that
     * names no part, the SVG some programs store alone (asvg:svgBlip in its a:extLst); or a VML
     * element's r:id
     * @param {Element} element - See pictureSources
     * @param {Object} relationships - Those of the part it is in (see readRelationships)
     * @returns {string|null}
     */
    pictureRelationship(element, relationships) {
        if (element.namespaceURI === VML_NS) return element.getAttributeNS(RELATIONSHIPS_NS, 'id');
        const hasPart = id => Boolean(id) && Object.prototype.hasOwnProperty.call(relationships, id) &&
            Boolean(relationships[id].path) && Boolean(this.zip.file(relationships[id].path));
        const embed = element.getAttributeNS(RELATIONSHIPS_NS, 'embed');
        if (hasPart(embed)) return embed;
        const svg = element.getElementsByTagNameNS(SVG_BLIP_NS, 'svgBlip')[0];
        const id = svg && svg.getAttributeNS(RELATIONSHIPS_NS, 'embed');
        return hasPart(id) ? id : embed;
    }

    /**
     * Get a part's drawings ready to be read: objects hidden in Word are taken out (see hideObjects),
     * and text Word keeps outside a text box is put in one (see addDrawnText, addDiagramText and
     * addSignerText)
     * @param {Document|Element} part - The document, the notes or a header's or footer's root
     * @param {Object} relationships - The part's relationships (see readRelationships)
     */
    async prepareDrawings(part, relationships) {
        hideObjects(part);
        addDrawnText(part);
        await this.addDiagramText(part, relationships);
        await this.addSignerText(part, relationships);
    }

    /**
     * Put the words of a part's SmartArt diagrams, which are in a data part of their own, in text boxes
     * (see addTextBox). The diagram itself is still left out and reported (see parseDrawing).
     * @param {Document|Element} part
     * @param {Object} relationships - See prepareDrawings
     */
    async addDiagramText(part, relationships) {
        for (const ids of Array.from(part.getElementsByTagNameNS(DIAGRAM_NS, 'relIds'))) {
            const id = ids.getAttributeNS(RELATIONSHIPS_NS, 'dm');
            const path = id && Object.prototype.hasOwnProperty.call(relationships, id) && relationships[id].path;
            const file = path && this.zip.file(path);
            if (!file || !this.isInReadBranch(ids)) continue;
            try {
                const paragraphs = diagramParagraphs(parseXml(await this.readXmlPart(file)));
                if (paragraphs.length > 0) addTextBox(ids.parentElement, paragraphs);
            } catch (error) {
                rethrowFatal(error);
                console.warn(`Could not read ${path}:`, error);
            }
        }
    }

    /**
     * Put the suggested signer's name and title of a part's signature lines (Insert › Signature Line,
     * o:signatureline) in text boxes (see addTextBox) when their preview, which shows them, is missing
     * or in a format that may not show in UYAP: Word usually writes an EMF
     * @param {Document|Element} part
     * @param {Object} relationships - See prepareDrawings
     */
    async addSignerText(part, relationships) {
        for (const line of Array.from(part.getElementsByTagNameNS(OFFICE_NS, 'signatureline'))) {
            const signer = ['suggestedsigner', 'suggestedsigner2']
                .map(name => (line.getAttributeNS(OFFICE_NS, name) || '').trim()).filter(Boolean);
            const shape = line.parentElement;
            if (signer.length === 0 || !shape || !this.isInReadBranch(line)) continue;
            const preview = this.pictureSources(shape)[0];
            const id = preview && this.pictureRelationship(preview, relationships);
            const path = id && Object.prototype.hasOwnProperty.call(relationships, id) && relationships[id].path;
            const file = path && this.zip.file(path);
            const format = file ? imageFormat(await this.readPart(file)) : null;
            if (SUPPORTED_IMAGE_FORMATS.includes(format) || CONVERTIBLE_IMAGE_FORMATS.includes(format)) continue;
            addTextBox(shape, signer.map(text => ({ runs: [{ text }] })));
        }
    }

    /**
     * Record one occurrence of a conversion finding, where it is: at this.location unless the
     * caller gives one. Nothing is recorded while parsing a cell the generator writes empty (see
     * parseTable): its content is never converted. Nor while a note's paragraphs are parsed.
     * @param {string} code - A FINDING_CODES value
     * @param {string} [example] - A short location hint; blank and repeated ones aren't kept as examples
     * @param {Object} [location] - Where it is: { kind: 'paragraph', paragraph, heading? },
     *   { kind: 'cell', table, row, cell, heading? }, { kind: 'header' }, { kind: 'footer' } or
     *   { kind: 'document' }; a note's text adds note: { kind: 'footnote' | 'endnote' }
     */
    addFinding(code, example = '', location = this.location) {
        if (this.inDiscardedCell || this.parsingNote) return;
        const finding = this.findings[code] ||
            (this.findings[code] = { code, count: 0, examples: [], occurrences: [], places: new Set() });
        finding.count++;
        if (example && finding.examples.length < MAX_FINDING_EXAMPLES && !finding.examples.includes(example)) {
            finding.examples.push(example);
        }
        const place = JSON.stringify([example, location]);
        if (finding.occurrences.length < MAX_FINDING_OCCURRENCES && !finding.places.has(place)) {
            finding.places.add(place);
            finding.occurrences.push({ example, location: copyLocation(location) });
        }
    }

    /**
     * The findings recorded during this parse, in FINDING_CODES order
     * @returns {Array<{code: string, count: number, examples: Array<string>,
     *   occurrences: Array<{example: string, location: Object}>}>} Empty when nothing applies.
     *   occurrences lists up to MAX_FINDING_OCCURRENCES places in the order they were found,
     *   each example and location pair once (see addFinding).
     */
    listFindings() {
        return FINDING_CODES.filter(code => this.findings[code]).map(code => ({
            code,
            count: this.findings[code].count,
            examples: [...this.findings[code].examples],
            occurrences: this.findings[code].occurrences.map(({ example, location }) => ({ example, location: copyLocation(location) }))
        }));
    }

    /**
     * Whether an XML part holds any non-whitespace text (w:t, or an equation's m:t), or a
     * picture, text box, chart or shape (see PICTURE_ELEMENTS)
     * @param {string} path - Part name
     * @returns {Promise<boolean>} false for a missing or unreadable part
     */
    async partHasContent(path) {
        const file = path && this.zip.file(path);
        if (!file) return false;
        try {
            const doc = parseXml(await this.readXmlPart(file));
            return PICTURE_ELEMENTS.some(name => doc.getElementsByTagNameNS(WORD_NS, name).length > 0) ||
                [WORD_NS, MATH_NS].some(namespace => Array.from(doc.getElementsByTagNameNS(namespace, 't'))
                    .some(t => (t.textContent || '').trim() !== ''));
        } catch (error) {
            rethrowFatal(error);
            console.warn(`Could not read ${path}:`, error);
            return false;
        }
    }

    /**
     * The sections of the body, in order: the w:sectPr of each section break (a w:sectPr in a
     * body paragraph's w:pPr), then the body's own final w:sectPr, which describes the last
     * section. The last section exists without one, so it is null then.
     * @returns {Array<Element|null>} Empty without a w:body
     */
    bodySections() {
        const body = this.document.getElementsByTagNameNS(WORD_NS, 'body')[0];
        if (!body) return [];
        const breaks = Array.from(body.getElementsByTagNameNS(WORD_NS, 'sectPr')).filter(sectPr => {
            const pPr = sectPr.parentElement;
            return pPr && pPr.namespaceURI === WORD_NS && pPr.localName === 'pPr' &&
                pPr.parentElement && pPr.parentElement.namespaceURI === WORD_NS && pPr.parentElement.localName === 'p';
        });
        return [...breaks, childElements(body, 'sectPr').pop() || null];
    }

    /**
     * The header and footer references of a section
     * @param {Element|null} sectPr - The section's w:sectPr
     * @returns {Array<{kind: 'header'|'footer', type: string, path: string|null}>} type is
     *   default, first or even; path is null when the relationship is missing or external
     */
    headerFooterReferences(sectPr) {
        if (!sectPr) return [];
        return ['header', 'footer'].flatMap(kind => childElements(sectPr, `${kind}Reference`).map(reference => {
            const rel = this.relationships[reference.getAttributeNS(RELATIONSHIPS_NS, 'id')];
            return { kind, type: reference.getAttribute('w:type') || 'default', path: (rel && rel.path) || null };
        }));
    }

    /**
     * Parse the default header and footer of the document's final section, the section the
     * page setup comes from. A section without its own default header or footer uses the
     * previous section's (ECMA-376 Part 1, 17.10.5). Header and footer content that isn't
     * converted is noted once for the document (headersFooters): text or pictures in a
     * first-page, even-page or other section's header or footer, and fields, text boxes,
     * watermarks and tables in the converted ones. Pictures in the converted ones are kept.
     * A converted header or footer that Word leaves off the first page (w:titlePg) or off even
     * pages (w:evenAndOddHeaders), because the page shows an empty first-page or even-page one
     * or none, is noted once for the document too (headerFooterOnEveryPage): the UDF has a
     * single header and footer, which the UYAP editor shows on every page.
     * @returns {Promise<{header: Array<Object>|null, footer: Array<Object>|null}>} Parsed
     *   paragraphs, or null when there is no text or picture to write
     */
    async parseHeadersFooters() {
        const sections = this.bodySections();
        const converted = { header: null, footer: null };
        for (const kind of ['header', 'footer']) {
            const reference = this.inheritedHeaderFooterReference(sections, kind, 'default');
            if (reference) converted[kind] = reference.path;
        }

        const result = { header: null, footer: null };
        let lost = false;
        for (const kind of ['header', 'footer']) {
            if (!converted[kind]) continue;
            // What the part's own paragraphs report is located in it
            this.location = { kind };
            try {
                const { paragraphs, dropped } = await this.parseHeaderFooterPart(converted[kind], kind);
                result[kind] = paragraphs;
                lost = lost || dropped;
            } finally {
                this.location = { kind: 'document' };
                this.partRelationships = null;
            }
        }

        const checked = new Set();
        for (const { kind, path } of sections.flatMap(sectPr => this.headerFooterReferences(sectPr))) {
            if (lost) break;
            if (!path || path === converted[kind] || checked.has(path)) continue;
            checked.add(path);
            lost = await this.partHasContent(path);
        }

        if (lost) this.addFinding('headersFooters', '', { kind: 'document' });
        if (await this.hidesConvertedHeaderFooter(sections, converted, result)) {
            this.addFinding('headerFooterOnEveryPage', '', { kind: 'document' });
        }
        return result;
    }

    /**
     * The header or footer reference of one type that applies to the final section: its own,
     * or else the nearest earlier section's (ECMA-376 Part 1, 17.10.5)
     * @param {Array<Element|null>} sections - The body's sections, see bodySections
     * @param {'header'|'footer'} kind - Which reference
     * @param {'default'|'first'|'even'} type - The reference's w:type
     * @returns {{kind: string, type: string, path: string|null}|null} null when no section has one
     */
    inheritedHeaderFooterReference(sections, kind, type) {
        for (let i = sections.length - 1; i >= 0; i--) {
            const reference = this.headerFooterReferences(sections[i]).find(ref => ref.kind === kind && ref.type === type);
            if (reference) return reference;
        }
        return null;
    }

    /**
     * Whether Word leaves a converted header or footer off some pages, where the UDF's single
     * one is shown on every page: the final section has a different first page (w:titlePg), or
     * the settings part turns on different odd and even pages (w:evenAndOddHeaders), and the
     * first-page or even-page header or footer that applies to it, inherited like the default
     * one, is missing or has no text or picture. A first-page or even-page part with content
     * is lost content instead, reported as headersFooters.
     * @param {Array<Element|null>} sections - The body's sections, see bodySections
     * @param {{header: string|null, footer: string|null}} converted - The converted parts' names
     * @param {{header: Array<Object>|null, footer: Array<Object>|null}} result - What was converted
     * @returns {Promise<boolean>}
     */
    async hidesConvertedHeaderFooter(sections, converted, result) {
        if (!result.header && !result.footer) return false;
        const finalSection = sections[sections.length - 1];
        const titlePg = finalSection && childElement(finalSection, 'titlePg');
        const types = titlePg && this.isOn(titlePg) ? ['first'] : [];
        const settings = await this.settingsRoot();
        const evenAndOdd = settings && childElement(settings, 'evenAndOddHeaders');
        if (evenAndOdd && this.isOn(evenAndOdd)) types.push('even');

        for (const kind of ['header', 'footer']) {
            if (!result[kind]) continue;
            for (const type of types) {
                const reference = this.inheritedHeaderFooterReference(sections, kind, type);
                const path = reference && reference.path;
                if (path === converted[kind]) continue;
                if (!path || !(await this.partHasContent(path))) return true;
            }
        }
        return false;
    }

    /**
     * Parse the top-level paragraphs of a header or footer part like body paragraphs, pictures
     * included: they resolve through the part's own relationships, and only the ones it shows
     * are decoded. Fields, text boxes, watermarks and tables are left out: a field's displayed
     * result is dropped, not kept as static text.
     * @param {string} path - The part's name
     * @param {'header'|'footer'} kind - Which part it is: its root is w:hdr or w:ftr
     * @returns {Promise<{paragraphs: Array<Object>|null, dropped: boolean}>} paragraphs is null
     *   when the part is missing, unreadable or has no non-whitespace text or picture left;
     *   dropped says whether any content was left out
     */
    async parseHeaderFooterPart(path, kind) {
        const file = this.zip.file(path);
        if (!file) return { paragraphs: null, dropped: false };
        let root;
        try {
            root = parseXml(await this.readXmlPart(file)).documentElement;
        } catch (error) {
            rethrowFatal(error);
            console.warn(`Could not read ${path}:`, error);
            return { paragraphs: null, dropped: false };
        }
        if (!root || root.namespaceURI !== WORD_NS || root.localName !== (kind === 'header' ? 'hdr' : 'ftr')) {
            return { paragraphs: null, dropped: false };
        }
        const relationships = await this.readRelationships(path);
        await this.prepareDrawings(root, relationships);

        let dropped = false;
        const blocks = this.contentChildren(root);
        const hasContent = element => PICTURE_ELEMENTS.some(name => element.getElementsByTagNameNS(WORD_NS, name).length > 0) ||
            Array.from(element.getElementsByTagNameNS(WORD_NS, 't')).some(t => (t.textContent || '').trim() !== '');
        if (blocks.some(block => block.localName === 'tbl' && hasContent(block))) dropped = true;
        // Embedded content from another program (w:altChunk) isn't converted
        if (blocks.some(block => block.localName === 'altChunk')) dropped = true;
        const paragraphs = blocks.filter(block => block.localName === 'p');

        // Simple fields, with the result runs inside them, and watermarks
        const remove = elements => {
            for (const element of elements) {
                dropped = true;
                element.remove();
            }
        };
        const isWatermark = element => Array.from(element.getElementsByTagNameNS(VML_NS, '*'))
            .some(shape => WATERMARK_SHAPE_IDS.test(shape.getAttribute('id') || ''));
        for (const para of paragraphs) {
            remove(Array.from(para.getElementsByTagNameNS(WORD_NS, 'fldSimple')));
            for (const name of PICTURE_ELEMENTS) remove(Array.from(para.getElementsByTagNameNS(WORD_NS, name)).filter(isWatermark));
            // A text box's paragraphs aren't parsed (see parseParagraph); a picture beside it in
            // the same drawing still is (see parseDrawing)
            if (para.getElementsByTagNameNS(WORD_NS, 'txbxContent').length > 0) dropped = true;
        }

        // Complex fields: everything from a w:fldChar begin to its matching end, the field
        // instructions and result included, run content in document order. Text in the same
        // run before the begin or after the end is kept. A field can span paragraphs.
        let depth = 0;
        for (const para of paragraphs) {
            for (const run of this.paragraphRuns(para)) {
                for (const child of Array.from(run.children)) {
                    const isFldChar = child.namespaceURI === WORD_NS && child.localName === 'fldChar';
                    if (isFldChar) {
                        const type = child.getAttribute('w:fldCharType');
                        if (type === 'begin') depth++;
                        else if (type === 'end' && depth > 0) depth--;
                        remove([child]);
                    } else if (depth > 0 && !(child.namespaceURI === WORD_NS && child.localName === 'rPr')) {
                        remove([child]);
                    }
                }
            }
        }

        // What isn't recognised, outside the fields left out, is reported even when nothing is left to write
        const unrecognized = [...this.unrecognizedBlocks(blocks), ...paragraphs.flatMap(para =>
            this.unrecognizedInline(para, this.paragraphStyle(childElement(para, 'pPr')).run))];
        for (const example of this.unrecognizedExamples(unrecognized)) this.addFinding('unrecognizedContent', example);

        const hasText = paragraphs.some(para => this.paragraphRuns(para)
            .some(run => run.namespaceURI === MATH_NS ? this.mathText(run).trim() !== ''
                : childElements(run, 'sym').length > 0 || childElements(run, 't').some(t => (t.textContent || '').trim() !== '')));
        // The runs the paragraphs show: not deleted or moved away (see paragraphRuns), nor hidden
        const shownRuns = paragraphs.flatMap(para => {
            const styleRun = this.paragraphStyle(childElement(para, 'pPr')).run;
            return this.paragraphRuns(para)
                .filter(run => run.namespaceURI === MATH_NS || !this.parseRunFormatting(run, styleRun).hidden);
        });
        const hasPicture = shownRuns.some(run => PICTURE_ELEMENTS.some(name => Array.from(run.getElementsByTagNameNS(WORD_NS, name))
            .some(element => this.isInReadBranch(element) && !this.isInTextBox(element, run))));
        if (!hasText && !hasPicture) {
            // Nothing is left to parse, but a part emptied by unaccepted deletions still has changes to report
            for (const para of paragraphs) {
                if (this.hasRevisions(para)) this.addFinding('trackedChanges');
            }
            return { paragraphs: null, dropped };
        }

        // The pictures those runs show, through the part's own relationships: a header's r:embed
        // ids name entries of its _rels/header1.xml.rels, not of the document's
        this.partRelationships = relationships;
        await this.extractImages(shownRuns, this.partRelationships, true);

        // Every paragraph is written, as in a table cell (see paragraphIsWritten), except one
        // Word's Accept All removes (see parseParagraphBlocks). A table, which isn't converted,
        // still separates the paragraphs on either side of it for contextual spacing. A paragraph
        // whose mark is hidden is joined to the next one, as in the body (see parseParagraphAt).
        const parsed = [];
        const sequence = [];
        // A paragraph whose mark is hidden, waiting for the paragraph it is joined to, and whether
        // it holds a join already: a chain of joins is reported once, when it is written
        let carried = null;
        let joined = false;
        const write = paragraph => {
            if (joined) this.addFinding('joinedParagraphs', shortExample(paragraphText(paragraph)));
            this.reportMarginIndents(paragraph);
            this.settlePositionalTabs(paragraph);
            carried = null;
            joined = false;
            parsed.push(paragraph);
            sequence.push(paragraph);
        };
        for (const block of blocks) {
            // Bookmarks, comment ranges and other range markup show nothing and don't separate paragraphs
            if (JOIN_TRANSPARENT_ELEMENTS.includes(block.localName)) continue;
            if (block.localName !== 'p') {
                if (carried) write(carried);
                if (block.localName === 'tbl' || block.localName === 'altChunk') sequence.push(null);
                continue;
            }
            let paragraph = this.parseParagraph(block, this.paragraphRuns(block), true);
            if (paragraphMarkDeleted(block) && nothingLeft(paragraph.runs)) continue;
            paragraph.runs = paragraph.runs.filter(run => HEADER_FOOTER_RUN_TYPES.includes(run.type));
            // One that shows nothing else adds nothing
            if (carried && !showsNothing(carried.runs)) {
                paragraph = this.joinParagraphs(carried, paragraph);
                joined = true;
            }
            carried = null;
            if (this.paragraphMarkHidden(block)) carried = paragraph;
            else write(paragraph);
        }
        if (carried) write(carried);
        this.applyAutoSpacing(sequence);
        this.applyContextualSpacing(sequence);
        // A part whose only text is hidden (w:vanish), or whose pictures are all missing, shows nothing
        if (!parsed.some(paragraph => paragraph.runs.some(showsContent))) return { paragraphs: null, dropped };
        return { paragraphs: parsed, dropped };
    }

    /**
     * Note comments, which are not converted: one occurrence per comment with text in the
     * comments part (word/comments.xml)
     */
    async detectComments() {
        const commentsFile = this.zip.file(this.relatedPart('comments', 'word/comments.xml'));
        if (!commentsFile) return;
        try {
            const commentsDoc = parseXml(await this.readXmlPart(commentsFile));
            for (const comment of commentsDoc.getElementsByTagNameNS(WORD_NS, 'comment')) {
                const hasText = Array.from(comment.getElementsByTagNameNS(WORD_NS, 't'))
                    .some(t => (t.textContent || '').trim() !== '');
                if (hasText) this.addFinding('comments', '', { kind: 'document' });
            }
        } catch (error) {
            rethrowFatal(error);
            console.warn('Could not read comments:', error);
        }
    }

    /**
     * Text of the paragraph nearest to an element, as a finding's location hint: the
     * paragraph holding it, else the closest paragraph before or after it with text
     * @param {Element} element - An element of the main document part, a header or footer, or a
     *   footnote or endnote, whose paragraphs are looked in
     * @returns {string} '' when no paragraph has text
     */
    nearestParagraphText(element) {
        let para = element;
        while (para && !(para.namespaceURI === WORD_NS && para.localName === 'p')) para = para.parentElement;
        if (!para) return '';
        // The paragraphs of the part the element is in: the main document, a header or footer, or
        // the footnote or endnote holding it
        let story = para;
        while (story.parentElement && !(story.namespaceURI === WORD_NS && (story.localName === 'footnote' || story.localName === 'endnote'))) {
            story = story.parentElement;
        }
        if (!this.paragraphHints.has(story)) {
            const paragraphs = Array.from(story.getElementsByTagNameNS(WORD_NS, 'p'));
            this.paragraphHints.set(story, {
                paragraphs,
                places: new Map(paragraphs.map((paragraph, i) => [paragraph, i])),
                // The text of each paragraph read so far, and for each paragraph passed on the way to
                // one with text, where that is, before it (-1) and after it (1): with it, a document of
                // many findings and little text is still walked once
                texts: [],
                nearest: { '-1': [], 1: [] }
            });
        }
        const { paragraphs, places, texts, nearest } = this.paragraphHints.get(story);
        const textAt = i => {
            if (texts[i] === undefined) {
                texts[i] = shortExample(this.paragraphRuns(paragraphs[i])
                    .flatMap(run => this.runContent(run))
                    .filter(({ child }) => child.localName === 't' && !inFieldInstruction(child))
                    .map(({ child }) => wordText(child))
                    .join(''));
            }
            return texts[i];
        };
        const nearestText = (from, step) => {
            const passed = [];
            let i = from;
            while (i >= 0 && i < paragraphs.length && nearest[step][i] === undefined && !textAt(i)) {
                passed.push(i);
                i += step;
            }
            const found = nearest[step][i] !== undefined ? nearest[step][i] : i;
            for (const index of passed) nearest[step][index] = found;
            return found;
        };
        const index = places.get(para);
        if (index === undefined) return '';
        const before = nearestText(index, -1);
        const after = nearestText(index, 1);
        // The nearer of the two, and the one before when they are as near
        const closest = before >= 0 && (after >= paragraphs.length || index - before <= after - index) ? before : after;
        return closest < paragraphs.length ? textAt(closest) : '';
    }

    /**
     * Parse the notes of the footnotes part (word/footnotes.xml) or the endnotes part
     * (word/endnotes.xml) into plain text keyed by w:id. Word's separator notes are left out.
     * The findings of each note's text (its symbols and hidden text) and pictures go into
     * noteFindings, and its formatted paragraphs into noteParagraphs. The pictures a note shows are
     * decoded through the notes part's own relationships, as a header's are, and cropped and turned
     * as body pictures are.
     * @param {'footnote'|'endnote'} type - The note element's local name
     * @returns {Promise<Object<string, string>>}
     */
    async parseNotes(type) {
        const notes = {};
        const notesFile = this.zip.file(this.relatedPart(`${type}s`, `word/${type}s.xml`));
        if (!notesFile) return notes;

        try {
            const notesDoc = parseXml(await this.readXmlPart(notesFile));
            this.addDisplayFieldResults(notesDoc);
            // The notes' links and pictures resolve through the notes part's own relationships. Notes
            // whose relationships can't be read are still converted; their links go unreported and
            // their pictures are missingImage.
            let relationships = {};
            try {
                relationships = await this.readRelationships(notesFile.name);
            } catch (error) {
                rethrowFatal(error);
                console.warn(`Could not read the ${type}s' relationships:`, error);
            }
            await this.prepareDrawings(notesDoc, relationships);

            for (const note of notesDoc.getElementsByTagNameNS(WORD_NS, type)) {
                const id = note.getAttribute('w:id');
                // Separator and continuation separator notes are lines, not text. Word
                // gives them ids -1 and 0, and marks them with w:type.
                if (id === '0' || id === '-1' || SEPARATOR_NOTE_TYPES.includes(note.getAttribute('w:type'))) continue;

                const findings = [];
                // Prune the note's own XML before both passes. Removing the whole row also
                // keeps its text out of the plain-text fallback and finding examples.
                for (const row of Array.from(note.getElementsByTagNameNS(WORD_NS, 'tr'))) {
                    if (!note.contains(row) || !tableRowDeleted(childElement(row, 'trPr'))) continue;
                    row.remove();
                    findings.push(['trackedChanges', '']);
                }
                this.hideNoteTextBoxes(note);
                // A text box's paragraphs are among the note's own (see noteParagraphElements): its
                // pictures are decoded from its own shown runs, not from the run anchoring it.
                // Decoded first, so noteText knows which pictures a text box shows.
                await this.extractImages(this.noteShownRuns(note), relationships, true);
                notes[id] = this.noteText(note, findings, relationships);
                this.noteFindings[type][id] = findings;
                const pictures = { findings: [], transforms: [] };
                const layoutFindings = [];
                const paragraphs = this.parseNoteParagraphs(note, relationships, pictures, layoutFindings);
                this.noteParagraphs[type][id] = paragraphs;
                // The layout is lost only where the paragraphs are written: an empty note's placeholder has its own
                if (noteShows(notes[id], paragraphs)) findings.push(...layoutFindings);
                findings.push(...pictures.findings);
                await this.transformPictures(pictures.transforms, (code, example) => findings.push([code, example]));
            }
        } catch (error) {
            rethrowFatal(error);
            console.warn(`Could not parse ${type}s:`, error);
        }
        return notes;
    }

    /**
     * The innermost table holding a paragraph of a footnote or endnote in the note: null outside
     * one, or in a text box (whose paragraphs don't take the style of a table around it)
     * @param {Element} para - The w:p element
     * @param {Element} note - The w:footnote or w:endnote element holding it
     * @returns {?Element} The w:tbl element
     */
    noteTable(para, note) {
        for (let element = para.parentElement; element && element !== note; element = element.parentElement) {
            if (element.namespaceURI !== WORD_NS) continue;
            if (element.localName === 'txbxContent') return null;
            if (element.localName === 'tbl') return element;
        }
        return null;
    }

    /**
     * The table style run properties (see tableRunLayer) for a paragraph of a footnote or endnote:
     * those of the innermost table holding it in the note (see noteTable), {} outside one or in a text box
     * @param {Element} para - The w:p element
     * @param {Element} note - The w:footnote or w:endnote element holding it
     * @returns {Object}
     */
    noteTableRun(para, note) {
        const table = this.noteTable(para, note);
        return table ? this.tableRunLayer(childElement(table, 'tblPr')) : {};
    }

    /**
     * The table style paragraph properties (see tableParagraphLayer) for a paragraph of a footnote
     * or endnote: the whole-table ones of the innermost table holding it in the note (see
     * noteTable), as a flattened table's text keeps them, {} outside one or in a text box
     * @param {Element} para - The w:p element
     * @param {Element} note - The w:footnote or w:endnote element holding it
     * @returns {Object}
     */
    noteTableParagraph(para, note) {
        const table = this.noteTable(para, note);
        return table ? this.tableParagraphLayer(childElement(table, 'tblPr')) : {};
    }

    /**
     * The paragraph layout of a footnote or endnote paragraph, resolved as a body paragraph's is
     * (see parseParagraph): the document defaults, a table's whole-table paragraph properties, the
     * paragraph style chain (e.g. FootnoteText and its w:basedOn chain), then the paragraph's own
     * w:pPr. Alignment, indents, space before and after, line spacing and tab stops are kept, and a
     * hanging indent and an indent into the page margin are settled as in the body (see
     * clampMarginIndents and hangingIndent). A side with HTML auto spacing
     * keeps no space, and contextual spacing, list numbering, borders and shading are not applied.
     * @param {Element|null} pPr - The paragraph's w:pPr
     * @param {Object} style - Its paragraph style (see paragraphStyle)
     * @param {Object} table - Its table's paragraph properties (see noteTableParagraph)
     * @returns {{layout: Object, lostLineSpacing: boolean, lostTabStops: boolean, marginIndents: boolean}} layout as
     *   buildParagraphElement reads it; lostLineSpacing for an exact or at-least line height,
     *   lostTabStops for a stop the conversion loses (see hasLostTabStops) and marginIndents for an
     *   indent brought back from the page margin (see clampMarginIndents), as the body reports them
     */
    noteParagraphLayout(pPr, style, table) {
        const layers = [this.styles.defaults.paragraph, table, style.paragraph, this.readParagraphProperties(pPr)];
        const merged = Object.assign({}, ...layers);
        const layout = { alignment: merged.alignment || 'left' };
        for (const key of ['leftIndent', 'rightIndent', 'firstLineIndent', 'leftIndentTwips', 'firstLineIndentTwips']) {
            if (merged[key] !== undefined) layout[key] = merged[key];
        }
        if (merged.spaceBefore !== undefined && merged.autoBefore !== true) layout.spaceBefore = merged.spaceBefore;
        if (merged.spaceAfter !== undefined && merged.autoAfter !== true) layout.spaceAfter = merged.spaceAfter;
        layout.lineSpacing = this.lineSpacing(merged);
        const tabOperations = layers.flatMap(layer => layer.tabs || []);
        const tabStops = this.resolveTabStops(tabOperations);
        if (tabStops.length > 0) layout.tabStops = tabStops;
        const inMargin = this.clampMarginIndents(layout);
        this.hangingIndent(layout);
        return {
            layout,
            lostLineSpacing: LOST_LINE_RULES.includes(merged.lineRule),
            lostTabStops: this.hasLostTabStops(tabOperations),
            marginIndents: inMargin
        };
    }

    /**
     * The paragraphs of a footnote or endnote, those of its table cells and text boxes included,
     * in document order. One in the branch of mc:AlternateContent that isn't read isn't shown, nor
     * one in a text box anchored in deleted or moved-away content, which Accept All removes.
     * @param {Element} note - The w:footnote or w:endnote element
     * @returns {Array<Element>} w:p elements
     */
    noteParagraphElements(note) {
        return Array.from(note.getElementsByTagNameNS(WORD_NS, 'p'))
            .filter(para => this.isInReadBranch(para) && !isDeletedRun(para, note));
    }

    /**
     * Take the text boxes anchored in a note's hidden runs out of it, keeping their text for its
     * hiddenText finding (see HIDDEN_OBJECTS), as the body leaves them out (see parseParagraphBlocks)
     * @param {Element} note - The w:footnote or w:endnote element
     */
    hideNoteTextBoxes(note) {
        if (note.getElementsByTagNameNS(WORD_NS, 'txbxContent').length === 0) return;
        const tableRun = this.tableRun;
        try {
            for (const para of this.noteParagraphElements(note)) {
                // One in a text box taken out with an earlier run
                if (!note.contains(para)) continue;
                this.tableRun = this.noteTableRun(para, note);
                const styleRun = this.paragraphStyle(childElement(para, 'pPr')).run;
                for (const run of this.paragraphRuns(para)) {
                    if (run.namespaceURI !== WORD_NS || this.findTextBoxes(run).length === 0 ||
                        !this.parseRunFormatting(run, styleRun).hidden) continue;
                    for (const drawing of PICTURE_ELEMENTS.flatMap(name => Array.from(run.getElementsByTagNameNS(WORD_NS, name)))) {
                        if (!run.contains(drawing)) continue;
                        const text = drawnText(drawing);
                        while (drawing.firstChild) drawing.firstChild.remove();
                        HIDDEN_OBJECTS.set(drawing, { text, whole: true });
                    }
                }
            }
        } finally {
            this.tableRun = tableRun;
        }
    }

    /**
     * The runs a footnote or endnote shows: those of its paragraphs (see noteParagraphElements and
     * paragraphRuns) that aren't hidden, and its equations. Its pictures are decoded from these, as a
     * header's are.
     * @param {Element} note - The w:footnote or w:endnote element
     * @returns {Array<Element>} w:r and m:oMath elements
     */
    noteShownRuns(note) {
        const tableRun = this.tableRun;
        try {
            return this.noteParagraphElements(note).flatMap(para => {
                this.tableRun = this.noteTableRun(para, note);
                const styleRun = this.paragraphStyle(childElement(para, 'pPr')).run;
                return this.paragraphRuns(para)
                    .filter(run => run.namespaceURI === MATH_NS || !this.parseRunFormatting(run, styleRun).hidden);
            });
        } finally {
            this.tableRun = tableRun;
        }
    }

    /**
     * Plain text of a footnote or endnote: the text of its runs in document order, with one
     * space between paragraphs. A tab (w:tab, w:ptab) or line break (w:br, w:cr) in a run becomes a
     * space, so the words on either side of it stay apart. A symbol (w:sym) becomes its Unicode
     * text (see symbolText), and an equation (m:oMath) its linear text (see mathText). A hidden run
     * (w:vanish, resolved through the paragraph and character styles as in the body) adds nothing.
     * @param {Element} note - The w:footnote or w:endnote element
     * @param {Array<[string, string]>} [findings] - Receives a [code, example] pair for each symbol
     *   (symbols), each equation (equations), each paragraph with hidden content (hiddenText), with
     *   unaccepted changes (trackedChanges, see hasRevisions), with subscript text (subscript), with
     *   double-struck text (doubleStrikethrough), with a styled underline (underlineStyles, see
     *   hasStyledUnderline), with bordered text (characterBorders), with a text effect or emphasis
     *   mark (textEffects, see hasTextEffects), with a border (paragraphBorders, see hasParagraphBorder), with shading
     *   (paragraphShading, see hasParagraphShading), for each content control showing its placeholder
     *   text (placeholderText, see placeholderTexts),
     *   for each link whose address its text doesn't show (hyperlinks, see unshownLinkAddresses), for
     *   each text box that shows something of its own (textBoxes: its text is written inline, as
     *   note paragraphs), and for each table (noteTables: written as one paragraph per cell). Its
     *   pictures' findings come from parseNoteParagraphs.
     * @param {Object} [relationships] - The notes part's relationships (see readRelationships)
     * @returns {string}
     */
    noteText(note, findings = [], relationships = {}) {
        const tableRun = this.tableRun;
        try {
            return this.noteParagraphsText(note, findings, relationships);
        } finally {
            this.tableRun = tableRun;
        }
    }

    /**
     * What a note holds that the converter doesn't recognise (see unrecognizedInline and
     * unrecognizedBlocks), as unrecognizedContent examples in document order: in its own blocks,
     * its paragraphs, and the blocks of its table cells and text boxes. A paragraph, cell or text
     * box in deleted or moved-away content, in a phonetic guide's guide text, in the branch of
     * mc:AlternateContent that isn't read, or in an element already reported isn't looked in.
     * @param {Element} note - The w:footnote or w:endnote element
     * @returns {Array<string>}
     */
    noteUnrecognized(note) {
        const tableRun = this.tableRun;
        const excluded = element => {
            for (let el = element.parentElement; el && el !== note; el = el.parentElement) {
                if (this.unrecognizedElements.has(el)) return true;
                if (el.namespaceURI === WORD_NS && (DELETED_RUN_WRAPPERS.includes(el.localName) || el.localName === 'rt')) return true;
            }
            return !this.isInReadBranch(element);
        };
        const examples = [];
        try {
            const places = Array.from(note.getElementsByTagNameNS(WORD_NS, '*'))
                .filter(el => ['p', 'tc', 'txbxContent'].includes(el.localName));
            // Document order, so an element is reported before what is inside it is looked at
            for (const place of [note, ...places]) {
                if (place !== note && excluded(place)) continue;
                let found;
                if (place.localName === 'p') {
                    this.tableRun = this.noteTableRun(place, note);
                    found = this.unrecognizedInline(place, this.paragraphStyle(childElement(place, 'pPr')).run);
                } else {
                    found = this.unrecognizedBlocks(this.contentChildren(place));
                }
                examples.push(...this.unrecognizedExamples(found));
            }
        } finally {
            this.tableRun = tableRun;
        }
        return examples;
    }

    /**
     * The text of a note's paragraphs, recording their findings (see noteText)
     * @param {Element} note - The w:footnote or w:endnote element
     * @param {Array<[string, string]>} findings - See noteText
     * @param {Object} relationships - See noteText
     * @returns {string}
     */
    noteParagraphsText(note, findings, relationships) {
        let text = '';
        // The text each content control showing its placeholder shows, in the order they are met
        const placeholders = new Map();
        // Where the text of paragraphs joined to a paragraph starts (see parseNoteParagraphs), keyed by that paragraph
        const joinedFrom = new Map();
        // The text each paragraph shows, for the examples of its text boxes and tables
        const paragraphTexts = new Map();
        // The text boxes anchored in the runs, in document order
        const textBoxes = [];
        // The pictures shown runs show: not in a text box below the run, and decoded (see parseNotes)
        const shownPictures = new Set();
        for (const example of this.noteUnrecognized(note)) findings.push(['unrecognizedContent', example]);
        for (const para of this.noteParagraphElements(note)) {
            this.tableRun = this.noteTableRun(para, note);
            const start = text.length;
            const pPr = childElement(para, 'pPr');
            const style = this.paragraphStyle(pPr);
            const hidden = { found: false, text: '' };
            let subscript = false;
            let doubleStruck = false;
            let styledUnderline = false;
            let bordered = false;
            let effects = false;
            // Fields begun in the paragraph that number it with no stored number (see partFields)
            let numberingFields = 0;
            const meetField = element => {
                const fields = this.partFields(element.ownerDocument);
                if (fields.recalculated.has(element)) findings.push(['fieldResults', fields.recalculated.get(element)]);
                if (fields.prompts.has(element)) findings.push(['placeholderText', fields.prompts.get(element)]);
                if (fields.merge.has(element)) findings.push(['mergeFields', fields.merge.get(element)]);
                if (fields.numbering.has(element)) numberingFields++;
            };
            // Runs, and equations in place of the runs inside them. Deleted and moved-away runs
            // are left out, as in the body (see paragraphRuns). A phonetic guide's guide text (w:rt) is
            // left out, and its base text's runs (w:rubyBase) are read where the guide stands. The
            // runs of a text box anchored in the paragraph are read with the text box's own paragraphs.
            const runs = Array.from(para.getElementsByTagName('*')).filter(element =>
                ((element.namespaceURI === WORD_NS && element.localName === 'r') ||
                    (element.namespaceURI === MATH_NS && element.localName === 'oMath')) && !isInEquation(element, para) &&
                !this.isInTextBox(element, para) &&
                !isDeletedRun(element, para) && !isInWordElement(element, para, 'rt') && !isInWordElement(element, para, 'rubyBase'));
            const readRubyBase = ruby => {
                const base = childElement(ruby, 'rubyBase');
                for (const baseRun of base ? this.paragraphRuns(base) : []) readRun(baseRun);
            };
            const readRun = run => {
                if (run.namespaceURI === MATH_NS) {
                    // Its hidden runs add their text to hidden
                    const math = this.equationText(run, style.run, hidden);
                    if (math.trim() !== '') {
                        text += math;
                        findings.push(['equations', shortExample(math)]);
                        const formatting = this.parseRunFormatting(run, style.run);
                        if (formatting.doubleStrike) doubleStruck = true;
                        if (hasStyledUnderline(formatting)) styledUnderline = true;
                        if (formatting.characterBorder === true) bordered = true;
                        if (hasTextEffects(formatting)) effects = true;
                    }
                    return;
                }
                const formatting = this.parseRunFormatting(run, style.run);
                // Fields Word recalculates, type-over prompts, field numbering and phonetic guides,
                // as in the body (see parseRun and reportBodyFields)
                for (const child of run.children) {
                    if (child.namespaceURI !== WORD_NS || inFieldInstruction(child)) continue;
                    if (child.localName === 'fldChar') meetField(child);
                    const example = child.localName === 'ruby' ? this.phoneticGuideExample(child, style.run) : null;
                    if (example !== null) findings.push(['phoneticGuides', example]);
                }
                // Its text boxes' paragraphs are read on their own, as the note's paragraphs
                textBoxes.push(...this.findTextBoxes(run));
                if (formatting.hidden) {
                    const { shows, text: hiddenText } = hiddenRunContent(run);
                    if (shows) {
                        hidden.found = true;
                        hidden.text += hiddenText;
                    }
                    // A phonetic guide's base text runs show or hide by their own formatting
                    for (const ruby of childElements(run, 'ruby')) {
                        if (!inFieldInstruction(ruby)) readRubyBase(ruby);
                    }
                    return;
                }
                for (const drawing of PICTURE_ELEMENTS.flatMap(name => Array.from(run.getElementsByTagNameNS(WORD_NS, name)))) {
                    if (!this.isInTextBox(drawing, run) && this.isInReadBranch(drawing)) this.meetHiddenObject(drawing, hidden);
                }
                for (const element of this.pictureSources(run)) {
                    if (this.isInTextBox(element, run) || !this.isInReadBranch(element)) continue;
                    const relationshipId = this.pictureRelationship(element, relationships);
                    const relationship = relationshipId && Object.prototype.hasOwnProperty.call(relationships, relationshipId)
                        ? relationships[relationshipId] : null;
                    if (relationship && relationship.path && this.images[relationship.path]) shownPictures.add(element);
                }
                // The run's own text, without a phonetic guide's base text
                let own = '';
                const add = added => {
                    text += added;
                    own += added;
                };
                for (const child of run.getElementsByTagNameNS(WORD_NS, '*')) {
                    // Content in a field's instruction isn't shown, as in the body (see parseRun): the
                    // run's own content, or a text box's run content, in an instruction
                    let top = child;
                    while (top.parentNode !== run) top = top.parentNode;
                    if (inFieldInstruction(top) || inFieldInstruction(child)) continue;
                    // A text box's text is read with its own paragraphs (see noteParagraphElements)
                    if (this.isInTextBox(child, run)) continue;
                    if (child.localName === 'ruby' && child.parentNode === run) {
                        readRubyBase(child);
                        continue;
                    }
                    // A phonetic guide's text is read from its base text's own runs
                    if (isInWordElement(child, run, 'ruby')) continue;
                    if (child.localName === 't' && isSymbolFont(formatting.fontFamily)) {
                        // Text typed in a symbol font, as in the body (see parseRun)
                        const typed = symbolFontText(wordText(child), formatting);
                        add(typed.text);
                        for (const example of typed.examples) findings.push(['symbols', example]);
                    } else if (child.localName === 't') {
                        add(wordText(child));
                    } else if (child.localName === 'sym' && child.parentNode === run) {
                        const symbol = symbolText(child, formatting.fontFamily);
                        add(symbol.text);
                        findings.push(['symbols', symbol.example]);
                    } else if (NOTE_WHITESPACE_ELEMENTS.includes(child.localName) && child.parentNode === run) {
                        add(' ');
                    } else if (child.localName === 'fldChar' && child.parentNode === run) {
                        // A legacy form field: its value, as in the body (see parseRun)
                        const field = formField(child);
                        if (field) {
                            const content = formFieldContent(child, field);
                            add(content.text);
                            findings.push(['formFields', content.example]);
                        }
                    }
                }
                const shown = own.trim() !== '';
                if (formatting.vertAlign === 'subscript' && shown) subscript = true;
                if (formatting.doubleStrike && shown) doubleStruck = true;
                if (hasStyledUnderline(formatting) && shown) styledUnderline = true;
                if (formatting.characterBorder === true && shown) bordered = true;
                if (hasTextEffects(formatting) && shown) effects = true;
            };
            for (const run of runs) readRun(run);
            paragraphTexts.set(para, text.slice(start));
            if (hidden.found) findings.push(['hiddenText', shortExample(hidden.text)]);
            for (const { sdt, text: shown } of this.placeholderTexts(para)) {
                if (!placeholders.has(sdt)) placeholders.set(sdt, []);
                placeholders.get(sdt).push(shown);
            }
            for (const element of this.simpleFields(para)) meetField(element);
            for (let i = 0; i < numberingFields; i++) findings.push(['fieldNumbering', shortExample(text.slice(start).trim())]);
            for (const example of this.unshownLinkAddresses(para, this.paragraphRuns(para), style.run, relationships)) {
                findings.push(['hyperlinks', example]);
            }
            if (this.hasRevisions(para)) findings.push(['trackedChanges', shortExample(text.slice(start).trim())]);
            if (subscript) findings.push(['subscript', shortExample(text.slice(start).trim())]);
            if (doubleStruck) findings.push(['doubleStrikethrough', shortExample(text.slice(start).trim())]);
            if (styledUnderline) findings.push(['underlineStyles', shortExample(text.slice(start).trim())]);
            if (bordered) findings.push(['characterBorders', shortExample(text.slice(start).trim())]);
            if (effects) findings.push(['textEffects', shortExample(text.slice(start).trim())]);
            const own = this.readParagraphProperties(pPr);
            if (this.hasParagraphBorder(style.paragraph, own)) {
                findings.push(['paragraphBorders', shortExample(text.slice(start).trim())]);
            }
            if (this.hasParagraphShading(style.paragraph, own)) {
                findings.push(['paragraphShading', shortExample(text.slice(start).trim())]);
            }
            // A paragraph whose mark is hidden is joined to the next one, as parseNoteParagraphs
            // joins them, and so is what was joined to a paragraph Accept All removes. One that
            // shows nothing else adds nothing, and isn't reported.
            const ownText = text.slice(start).trim() !== '';
            const from = joinedFrom.has(para) ? joinedFrom.get(para) : null;
            const removed = paragraphMarkDeleted(para) && !ownText;
            const next = (removed || this.paragraphMarkHidden(para)) && this.nextBlockParagraph(para);
            if (next) {
                // A space it shows is kept (see showsNothing)
                if (from !== null || (!removed && text.length > start)) joinedFrom.set(next, from !== null ? from : start);
                continue;
            }
            if (from !== null && (ownText || !removed)) findings.push(['joinedParagraphs', shortExample(text.slice(from).trim())]);
            text += ' ';
        }
        for (const shown of placeholders.values()) {
            const example = shortExample(shown.filter(Boolean).join(' '));
            if (example) findings.push(['placeholderText', example]);
        }
        // The first text a container's paragraphs show, those of text boxes nested in it left out
        const firstText = (container, ownParagraph) => {
            const own = Array.from(container.getElementsByTagNameNS(WORD_NS, 'p')).filter(ownParagraph);
            const shown = own.map(para => paragraphTexts.get(para) || '').find(paragraphText => paragraphText.trim() !== '');
            return shown ? shortExample(shown) : '';
        };
        // A text box that shows text or a picture of its own, as in the body (see textBoxContent)
        for (const box of textBoxes) {
            const own = element => !this.isInTextBox(element, box) && this.isInReadBranch(element);
            const example = firstText(box, own);
            const picture = this.pictureSources(box)
                .some(element => own(element) && shownPictures.has(element));
            if (example || picture) findings.push(['textBoxes', example]);
        }
        // A table, which the notes section writes as one paragraph per cell; one nested in another
        // table is part of it. A table all of whose rows are deleted is gone (see parseNotes).
        for (const table of note.getElementsByTagNameNS(WORD_NS, 'tbl')) {
            if (!this.isInReadBranch(table) || isDeletedRun(table, note) || isInWordElement(table, note, 'tbl') ||
                table.getElementsByTagNameNS(WORD_NS, 'tc').length === 0) continue;
            findings.push(['noteTables', firstText(table, para => paragraphTexts.has(para))]);
        }
        return text.trim();
    }

    /**
     * The paragraphs of a footnote or endnote, each the list of the parsed items (see parseRun) it
     * shows: formatted text, tabs, line breaks and pictures, with its paragraph layout (see
     * noteParagraphLayout). Runs are parsed as in the body, through the
     * document defaults and the paragraph and character styles (e.g. FootnoteText), so hidden
     * text, All Caps, symbols and non-breaking hyphens behave as they do there. Word's note mark
     * (w:footnoteRef, w:endnoteRef) adds nothing, and leading spaces after it at the start of the
     * first paragraph are dropped; a tab after it stays so hanging layouts align to their stop.
     * Page breaks and nested note references are left out. A run whose size nothing sets is
     * NOTE_FONT_SIZE points.
     * Pictures are embedded as in the body, through the notes part's relationships (see
     * embedPicture), and what they report goes into pictures (see pictureFinding and
     * queueTransform), and the layout the conversion loses (lineSpacing, tabStops, marginIndents) into layoutFindings,
     * once per written paragraph. Other findings are left to noteText, which records them for each
     * reference to the note.
     * A paragraph joined to the next one (a hidden mark, or a mark Accept All removes) keeps its own
     * layout, with the space after of the paragraph it joins, as in the body (see joinParagraphs).
     * @param {Element} note - The w:footnote or w:endnote element
     * @param {Object} [relationships] - The notes part's relationships (see readRelationships)
     * @param {{findings: Array<[string, string]>, transforms: Array<Object>}} [pictures] - Receives the
     *   pictures' [code, example] findings and their crops and turns
     * @param {Array<[string, string]>} [layoutFindings] - Receives the [code, example] findings of the
     *   paragraphs' layout
     * @returns {Array<{items: Array<Object>, layout: Object}>} One per written paragraph, in document order
     */
    parseNoteParagraphs(note, relationships = {}, pictures = { findings: [], transforms: [] }, layoutFindings = []) {
        const paragraphs = [];
        // The written paragraphs holding a positional tab, settled once the note mark's whitespace is dropped
        const positionalParagraphs = [];
        const { parsingNote, tableRun, partRelationships, notePictures } = this;
        this.parsingNote = true;
        this.partRelationships = relationships;
        this.notePictures = pictures;
        // The items and layout of a paragraph whose mark is hidden (see paragraphMarkHidden), keyed
        // by the paragraph they are joined to: the items go in front of its own
        const carried = new Map();
        try {
            for (const para of this.noteParagraphElements(note)) {
                this.tableRun = this.noteTableRun(para, note);
                const pPr = childElement(para, 'pPr');
                const style = this.paragraphStyle(pPr);
                // The fallback size is for a run nothing sizes: a table style's size comes first
                const sized = 'fontSize' in this.styles.defaults.run || 'fontSize' in this.tableRun;
                const paragraphRun = sized ? style.run : { fontSize: NOTE_FONT_SIZE, ...style.run };
                const parsed = this.paragraphRuns(para).flatMap(run => this.parseRun(run, paragraphRun));
                // A paragraph Word's Accept All removes (see parseParagraphBlocks) is left out, and
                // what was joined to it goes on to the paragraph after it
                const removed = paragraphMarkDeleted(para) && nothingLeft(parsed);
                const own = removed ? [] : parsed.filter(item => NOTE_RUN_TYPES.includes(item.type));
                const before = carried.get(para);
                const items = [...(before ? before.items : []), ...own];
                const resolved = this.noteParagraphLayout(pPr, style, this.noteTableParagraph(para, note));
                // A note paragraph in a table or text box isn't as wide as the text (see placePositionalTabs)
                resolved.measurable = !this.noteTable(para, note) && !this.isInTextBox(para, note);
                // Joined items keep the layout of the paragraph they started in. A removed paragraph
                // carries only what was joined to it, so its own layout is never shown.
                const shape = before ? before.shape : resolved;
                const next = (removed || this.paragraphMarkHidden(para)) && this.nextBlockParagraph(para);
                if (next) {
                    if (!showsNothing(items)) carried.set(next, { items, shape });
                    continue;
                }
                if (removed && nothingLeft(items)) continue;
                // A joined paragraph has the space after of the paragraph it joins (see joinParagraphs)
                const layout = { ...shape.layout };
                if (resolved.layout.spaceAfter === undefined) delete layout.spaceAfter;
                else layout.spaceAfter = resolved.layout.spaceAfter;
                const { lostLineSpacing, lostTabStops, marginIndents, measurable } = shape;
                const example = () => shortExample(paragraphText({ runs: items }));
                if (lostLineSpacing) layoutFindings.push(['lineSpacing', example()]);
                // A paragraph holding a positional tab reports its stops once they are settled, below
                const positional = items.some(item => item.type === 'tab' && item.positional);
                if (positional) positionalParagraphs.push({ items, layout, lostTabStops, measurable });
                else if (lostTabStops) layoutFindings.push(['tabStops', example()]);
                if (marginIndents) layoutFindings.push(['marginIndents', example()]);
                paragraphs.push({ items, layout });
            }
        } finally {
            this.parsingNote = parsingNote;
            this.tableRun = tableRun;
            this.partRelationships = partRelationships;
            this.notePictures = notePictures;
        }

        // Leading spaces after the note mark; a tab stays so hanging layouts align to their stop
        const first = paragraphs.length > 0 ? paragraphs[0].items : [];
        while (first.length > 0) {
            const item = first[0];
            if (item.type === 'text' && item.text.startsWith(' ')) {
                const rest = item.text.replace(/^ +/, '');
                if (rest) first[0] = { ...item, text: rest };
                else first.shift();
            } else {
                break;
            }
        }

        // Positional tabs, placed as in the body (see settlePositionalTabs)
        for (const { items, layout, lostTabStops, measurable } of positionalParagraphs) {
            const result = this.placePositionalTabs(items, layout, measurable);
            const example = shortExample(paragraphText({ runs: items }));
            if (result && result.placed ? result.lostLeader : lostTabStops) layoutFindings.push(['tabStops', example]);
            if (result && !result.placed) layoutFindings.push(['positionalTabs', example]);
        }
        return paragraphs;
    }

    /**
     * How the automatic reference marks of footnotes or endnotes are numbered: the number format
     * (w:footnotePr/w:numFmt or w:endnotePr/w:numFmt) and the first number (w:numStart), each
     * read from the body's final w:sectPr, then from the settings part. Word's default format is
     * decimal for footnotes and lower-case Roman numerals for endnotes; a format the generator
     * can't write is decimal, and named in unsupported. The default start is 1, and so is a
     * malformed, non-positive or implausibly large (over MAX_NOTE_START) one.
     * @param {'footnote'|'endnote'} kind - The kind of note
     * @returns {Promise<{format: string, start: number, unsupported: ?string}>} format is a NOTE_FORMATS
     *   value; unsupported is the document's format when it isn't one, else null
     */
    async parseNoteNumbering(kind) {
        const value = (parent, name) => {
            const notePr = parent && childElement(parent, `${kind}Pr`);
            const property = notePr && childElement(notePr, name);
            return property && property.hasAttribute('w:val') ? property.getAttribute('w:val') : null;
        };

        const body = this.document.getElementsByTagNameNS(WORD_NS, 'body')[0];
        const finalSection = body && childElements(body, 'sectPr').pop();
        const settings = await this.settingsRoot();
        const read = name => value(finalSection, name) ?? value(settings, name);

        const format = read('numFmt');
        const supported = format === null || NOTE_FORMATS.includes(format);
        const startText = (read('numStart') || '').trim();
        const start = /^\d+$/.test(startText) ? Number(startText) : 1;
        return {
            format: format === null ? DEFAULT_NOTE_FORMATS[kind] : supported ? format : 'decimal',
            start: start >= 1 && start <= MAX_NOTE_START ? start : 1,
            unsupported: supported ? null : format
        };
    }

    /**
     * Whether the converted endnotes end up somewhere other than Word puts them, or numbered
     * differently. The generator writes every endnote at the end of the document, numbered from
     * the start. That changes a document with more than one section that places endnotes at the
     * end of each section (w:endnotePr/w:pos "sectEnd") or restarts their numbering at each
     * section (w:numRestart "eachSect"), and any document that restarts them at each page.
     * The restart is each section's own: w:numRestart is read from its w:sectPr, then from the
     * settings part. The placement is the document's: w:pos is read from the settings part
     * only, because a w:pos in a section's w:endnotePr is ignored (ECMA-376 Part 1, 17.11.22).
     * @returns {Promise<boolean>} false for Word's default: at the end of the document, numbered continuously
     */
    async endnotesAreMoved() {
        const sections = this.bodySections();
        if (sections.length === 0) return false;

        const value = (parent, name) => {
            const endnotePr = parent && childElement(parent, 'endnotePr');
            const property = endnotePr && childElement(endnotePr, name);
            return property && property.hasAttribute('w:val') ? property.getAttribute('w:val') : null;
        };
        const settings = await this.settingsRoot();
        const manySections = sections.length > 1;
        if (manySections && value(settings, 'pos') === 'sectEnd') return true;

        return sections.some(sectPr => {
            const restart = value(sectPr, 'numRestart') ?? value(settings, 'numRestart') ?? 'continuous';
            return restart === 'eachPage' || (manySections && restart === 'eachSect');
        });
    }

    /**
     * Parse list definitions from the numbering part (word/numbering.xml) into
     * this.numbering[numId][ilvl] = { format, lvlText, bullet, picture, start } (see parseLevel).
     * A list whose abstract numbering has no w:lvl of its own but a w:numStyleLink takes its levels
     * from the list style it names (see listStyleLevels). A link that can't be resolved leaves the
     * list without levels, so its paragraphs are reported as listMarkers.
     * A numbering part that can't be read sets this.numberingUnreadable: a list missing from
     * this.numbering may then exist, so its paragraphs are still written as lists (see parseParagraph).
     */
    async parseNumbering() {
        const numberingFile = this.zip.file(this.relatedPart('numbering', 'word/numbering.xml'));
        if (!numberingFile) return;

        try {
            const numberingDoc = parseXml(await this.readXmlPart(numberingFile));
            const root = numberingDoc.documentElement;
            // A malformed part parses to a parsererror document instead of throwing (or, in
            // Chromium, keeps a partial w:numbering with a parsererror inside)
            if (!root || numberingDoc.getElementsByTagName('parsererror').length > 0 ||
                root.namespaceURI !== WORD_NS || root.localName !== 'numbering') {
                throw new Error('The numbering part is not a well-formed w:numbering part');
            }

            const abstracts = {};
            for (const abstractNum of childElements(root, 'abstractNum')) {
                const levels = {};
                for (const lvl of childElements(abstractNum, 'lvl')) {
                    levels[lvl.getAttribute('w:ilvl') || '0'] = this.parseLevel(lvl);
                }
                const numStyleLink = childElement(abstractNum, 'numStyleLink');
                const id = abstractNum.getAttribute('w:abstractNumId');
                abstracts[id] = {
                    id,
                    levels,
                    numStyleLink: numStyleLink ? numStyleLink.getAttribute('w:val') : null
                };
            }

            const abstractOf = {};
            const nums = childElements(root, 'num');
            for (const num of nums) {
                const abstractNumId = childElement(num, 'abstractNumId');
                if (abstractNumId) abstractOf[num.getAttribute('w:numId')] = abstractNumId.getAttribute('w:val');
            }

            // The list styles' lists, read only when a list links to one
            const linked = Object.values(abstracts).some(a => a.numStyleLink !== null && Object.keys(a.levels).length === 0);
            const listStyles = linked ? await this.readListStyles() : new Map();

            for (const num of nums) {
                const numId = num.getAttribute('w:numId');
                let abstract = abstracts[abstractOf[numId]];
                if (abstract && Object.keys(abstract.levels).length === 0 && abstract.numStyleLink !== null) {
                    abstract = this.listStyleLevels(abstract, abstracts, abstractOf, listStyles);
                }
                const levels = { ...(abstract && abstract.levels) };

                // A level override replaces the whole abstract level, defaults included. A start
                // override (Word's Restart at or Set Numbering Value) replaces only its start value.
                // Either restarts the level's count (see listGroup).
                const restarts = new Set();
                for (const override of childElements(num, 'lvlOverride')) {
                    const ilvl = override.getAttribute('w:ilvl') || '0';
                    const lvl = childElement(override, 'lvl');
                    if (lvl) levels[ilvl] = this.parseLevel(lvl);
                    const start = integerValue(childElement(override, 'startOverride'));
                    if (start !== null && levels[ilvl]) levels[ilvl] = { ...levels[ilvl], start };
                    if (lvl || start !== null) restarts.add(Number(ilvl));
                }

                this.numbering[numId] = levels;
                // The lists of one abstract numbering count on together, as Word and LibreOffice
                // number them; a list whose levels aren't found counts on its own
                const counter = abstract && Object.keys(abstract.levels).length > 0 ? `abstract:${abstract.id}` : `list:${numId}`;
                this.listCounters.set(numId, { counter, restarts });
                // A new ListId is numbered past every list's numId, so it rarely takes one a list may want
                // (numIds past nine digits are left out, so the next number stays a safe integer)
                if (/^\d{1,9}$/.test(numId)) this.nextListId = Math.max(this.nextListId, Number(numId) + 1);
            }
        } catch (error) {
            rethrowFatal(error);
            this.numberingUnreadable = true;
            console.warn('Could not parse numbering:', error);
        }
    }

    /**
     * The abstract numbering that holds a list style's levels (ECMA-376 Part 1, 17.9.21 and 17.9.27):
     * the abstract numbering's w:numStyleLink names a numbering style, whose w:pPr/w:numPr/w:numId
     * is a list whose abstract numbering (the one with the matching w:styleLink) has the levels.
     * A chain that links again is followed a few hops, so a cycle ends.
     * @param {{levels: Object, numStyleLink: string}} abstract - The linking abstract numbering
     * @param {Object} abstracts - Abstract numberings by w:abstractNumId
     * @param {Object} abstractOf - The w:abstractNumId of each list, by w:numId
     * @param {Map<string, string>} listStyles - Each numbering style's w:numId, by style id
     * @returns {{levels: Object}|null} The abstract numbering with levels, or null if the link can't be resolved
     */
    listStyleLevels(abstract, abstracts, abstractOf, listStyles) {
        for (let hop = 0; hop < 4; hop++) {
            const numId = listStyles.get(abstract.numStyleLink);
            abstract = numId === undefined ? null : abstracts[abstractOf[numId]];
            if (!abstract) return null;
            if (Object.keys(abstract.levels).length > 0) return abstract;
            if (abstract.numStyleLink === null) return null;
        }
        return null;
    }

    /**
     * The numbering styles (w:style w:type="numbering") of the styles part, each with the list its
     * w:pPr/w:numPr/w:numId names
     * @returns {Promise<Map<string, string>>} numId by style id; empty without a readable styles part
     */
    async readListStyles() {
        const listStyles = new Map();
        const stylesFile = this.zip.file(this.relatedPart('styles', 'word/styles.xml'));
        if (!stylesFile) return listStyles;

        const root = parseXml(await this.readXmlPart(stylesFile)).documentElement;
        if (!root || root.namespaceURI !== WORD_NS || root.localName !== 'styles') return listStyles;
        for (const style of childElements(root, 'style')) {
            const id = style.getAttribute('w:styleId');
            if (style.getAttribute('w:type') !== 'numbering' || !id || listStyles.has(id)) continue;
            const { numId } = this.readNumberingProperties(childElement(style, 'pPr'));
            if (numId !== undefined) listStyles.set(id, numId);
        }
        return listStyles;
    }

    /**
     * Page setup from the body's final w:sectPr, which describes the document's last
     * section: margins and header/footer offsets in points, and the orientation. Only
     * values the document sets, as valid numbers, are returned; the generator falls
     * back to its defaults for the rest.
     * @returns {Promise<{leftMargin?: number, rightMargin?: number, topMargin?: number,
     *   bottomMargin?: number, headerOffset?: number, footerOffset?: number, landscape?: boolean}>}
     */
    async parsePageSetup() {
        const pageSetup = {};
        const body = this.document.getElementsByTagNameNS(WORD_NS, 'body')[0];
        const sectPr = body && childElements(body, 'sectPr').pop();
        if (!sectPr) return pageSetup;

        const pgMar = childElement(sectPr, 'pgMar');
        if (pgMar) {
            const measure = attribute => this.measureToPoints(pgMar.getAttribute(attribute));
            const set = (key, value) => {
                if (value !== null) pageSetup[key] = value;
            };
            // A negative top or bottom margin is fixed (text may overlap the header or
            // footer); its size is the absolute value. The other values can't be negative.
            const absolute = value => value === null ? null : Math.abs(value);
            const nonNegative = value => value !== null && value >= 0 ? value : null;
            set('topMargin', absolute(measure('w:top')));
            set('bottomMargin', absolute(measure('w:bottom')));
            set('leftMargin', nonNegative(measure('w:left')));
            set('rightMargin', nonNegative(measure('w:right')));
            set('headerOffset', nonNegative(measure('w:header')));
            set('footerOffset', nonNegative(measure('w:footer')));

            // The gutter widens the binding-side margin: the top one with w:gutterAtTop
            // in settings.xml, the right one with w:rtlGutter, the left one otherwise
            const gutter = nonNegative(measure('w:gutter'));
            if (gutter) {
                const rtlGutter = childElement(sectPr, 'rtlGutter');
                const side = await this.isGutterAtTop() ? 'topMargin'
                    : rtlGutter && this.isOn(rtlGutter) ? 'rightMargin' : 'leftMargin';
                if (side in pageSetup) pageSetup[side] += gutter;
            }
        }

        const pgSz = childElement(sectPr, 'pgSz');
        if (pgSz) {
            const width = this.measureToPoints(pgSz.getAttribute('w:w'));
            const height = this.measureToPoints(pgSz.getAttribute('w:h'));
            pageSetup.landscape = pgSz.getAttribute('w:orient') === 'landscape' ||
                (width !== null && height !== null && width > height);
        }

        return pageSetup;
    }

    /**
     * Whether the document lays its pages out in a way the UDF's single <pageFormat> can't
     * (pageLayout): a body section aligns its text vertically on the page (see pageTextMoved), or
     * the settings part turns on mirror margins (w:mirrorMargins), which swap the left and right
     * margins on even pages, and the final section's left margin (with its gutter, see
     * parsePageSetup) differs from its right one, to the twip. Mirror margins with equal margins
     * change nothing, nor do they when the page setup leaves either margin out.
     * @param {Object} pageSetup - The final section's page setup (see parsePageSetup)
     * @returns {Promise<boolean>}
     */
    async pageLayoutLost(pageSetup) {
        if (this.bodySections().some(sectPr => sectPr && pageTextMoved(sectPr))) return true;
        const { leftMargin, rightMargin } = pageSetup;
        if (leftMargin === undefined || rightMargin === undefined ||
            Math.round(leftMargin * 20) === Math.round(rightMargin * 20)) return false;
        const settings = await this.settingsRoot();
        const mirrorMargins = settings && childElement(settings, 'mirrorMargins');
        return Boolean(mirrorMargins) && this.isOn(mirrorMargins);
    }

    /**
     * Whether the settings part (word/settings.xml) puts the gutter at the top of the
     * page (w:gutterAtTop)
     * @returns {Promise<boolean>}
     */
    async isGutterAtTop() {
        const settings = await this.settingsRoot();
        const gutterAtTop = settings && childElement(settings, 'gutterAtTop');
        return gutterAtTop ? this.isOn(gutterAtTop) : false;
    }

    /**
     * Whether paragraphs with HTML auto spacing follow Word's HTML rules (see applyAutoSpacing):
     * unless the settings part's w:compat has w:doNotUseHTMLParagraphAutoSpacing
     * @returns {Promise<boolean>}
     */
    async readHtmlAutoSpacing() {
        const settings = await this.settingsRoot();
        const compat = settings && childElement(settings, 'compat');
        const option = compat && childElement(compat, 'doNotUseHTMLParagraphAutoSpacing');
        return !(option && this.isOn(option));
    }

    /**
     * The document's default tab interval (w:defaultTabStop in word/settings.xml), the distance
     * between the tab stops Word puts past a paragraph's own: twips, or a universal measure such
     * as "1.25cm". Turkish Word writes 708 (35.4 pt), English Word 720.
     * @returns {Promise<number>} Points; Word's default, 36, when the setting is missing,
     *   unreadable, or under one twip (zero or negative included), the smallest length a w:val in
     *   twips can give
     */
    async readDefaultTabStop() {
        const settings = await this.settingsRoot();
        const defaultTabStop = settings && childElement(settings, 'defaultTabStop');
        const points = defaultTabStop && this.measureToPoints(defaultTabStop.getAttribute('w:val'));
        return points >= 1 / 20 ? points : DEFAULT_TAB_INTERVAL;
    }

    /**
     * The w:settings element of the settings part (word/settings.xml)
     * @returns {Promise<Element|null>} null without a settings part, or for a malformed one
     */
    async settingsRoot() {
        const settingsFile = this.zip.file(this.relatedPart('settings', 'word/settings.xml'));
        if (!settingsFile) return null;

        const root = parseXml(await this.readXmlPart(settingsFile)).documentElement;
        return root && root.namespaceURI === WORD_NS && root.localName === 'settings' ? root : null;
    }

    /**
     * Convert an OOXML length to points: a number of twips (twentieths of a point),
     * or a universal measure with a unit such as "2.5cm"
     * @param {string|null} value - The attribute value
     * @returns {number|null} Points, or null for a missing or malformed value
     */
    measureToPoints(value) {
        const match = /^\s*(-?(?:\d+\.?\d*|\.\d+))(mm|cm|in|pt|pc|pi)?\s*$/.exec(value || '');
        if (!match) return null;
        const number = Number(match[1]);
        return match[2] ? number * POINTS_PER_UNIT[match[2]] : number / 20;
    }

    /**
     * Read the number format, level text, bullet and start value of a numbering level
     * @param {Element} lvl - The w:lvl element
     * @returns {{format?: string, lvlText?: string, bullet?: string, picture?: boolean, start?: number}}
     *   Only the values the level sets. A bullet level (numFmt bullet) also has bullet, the character
     *   its level text draws (see bulletCharacter), and picture, true for a picture bullet
     *   (w:lvlPicBulletId). start is the w:start value.
     */
    parseLevel(lvl) {
        const level = {};
        const numFmt = childElement(lvl, 'numFmt');
        if (numFmt && numFmt.hasAttribute('w:val')) level.format = numFmt.getAttribute('w:val');
        const lvlText = childElement(lvl, 'lvlText');
        if (lvlText && lvlText.hasAttribute('w:val')) level.lvlText = lvlText.getAttribute('w:val');
        if (level.format === 'bullet') {
            // The level's font: w:ascii, else w:hAnsi
            const rPr = childElement(lvl, 'rPr');
            const rFonts = rPr && childElement(rPr, 'rFonts');
            const font = rFonts ? rFonts.getAttribute('w:ascii') || rFonts.getAttribute('w:hAnsi') || '' : '';
            level.bullet = bulletCharacter(level.lvlText || '', font);
            if (childElement(lvl, 'lvlPicBulletId')) level.picture = true;
        }
        const start = integerValue(childElement(lvl, 'start'));
        if (start !== null) level.start = start;
        return level;
    }

    /**
     * Style tables for a document without styles.xml: nothing set anywhere
     */
    emptyStyles() {
        return {
            defaults: { run: {}, paragraph: {} },
            definitions: { paragraph: new Map(), character: new Map(), table: new Map() },
            defaultParagraph: null,
            defaultTable: null,
            resolved: { paragraph: new Map(), character: new Map(), table: new Map() },
            // Whether a styles part was read: without one, table borders aren't known (see tableBorders)
            loaded: false
        };
    }

    /**
     * Read the theme part's (word/theme/theme1.xml) major and minor Latin typefaces
     * (a:fontScheme a:majorFont / a:minorFont a:latin@typeface), which a w:rFonts
     * w:asciiTheme names. Without a theme part, or with a malformed one, both stay null,
     * and a w:asciiTheme that names them is ignored (see readRunProperties).
     */
    async parseThemeFonts() {
        const themeFile = this.zip.file(this.relatedPart('theme', 'word/theme/theme1.xml'));
        if (!themeFile) return;

        try {
            const root = parseXml(await this.readXmlPart(themeFile)).documentElement;
            if (!root || root.namespaceURI !== DRAWING_NS || root.localName !== 'theme') {
                throw new Error('The theme part is not a well-formed a:theme part');
            }
            const themeElements = childElement(root, 'themeElements', DRAWING_NS);
            const fontScheme = themeElements && childElement(themeElements, 'fontScheme', DRAWING_NS);
            for (const slot of ['major', 'minor']) {
                const font = fontScheme && childElement(fontScheme, `${slot}Font`, DRAWING_NS);
                const latin = font && childElement(font, 'latin', DRAWING_NS);
                const typeface = latin && (latin.getAttribute('typeface') || '').trim();
                this.themeFonts[slot] = typeface || null;
            }
        } catch (error) {
            rethrowFatal(error);
            this.themeFonts = { major: null, minor: null };
            console.warn('Could not parse the theme:', error);
        }
    }

    /**
     * Parse the styles part (word/styles.xml): the document defaults (w:docDefaults),
     * the paragraph and character styles, each with the properties it sets itself, and
     * the table styles' borders, alignment, indent, whole-table paragraph and run properties and
     * cell shading, their conditional formats (w:tblStylePr) and band sizes. w:basedOn chains are resolved
     * on first use (see resolveStyle and resolvedTableStyle).
     */
    async parseStyles() {
        const stylesFile = this.zip.file(this.relatedPart('styles', 'word/styles.xml'));
        if (!stylesFile) return;

        try {
            const root = parseXml(await this.readXmlPart(stylesFile)).documentElement;
            // A malformed part parses to a parsererror document instead of throwing
            if (root.namespaceURI !== WORD_NS || root.localName !== 'styles') {
                throw new Error('The styles part is not a well-formed w:styles part');
            }

            const docDefaults = childElement(root, 'docDefaults');
            if (docDefaults) {
                const rPrDefault = childElement(docDefaults, 'rPrDefault');
                const pPrDefault = childElement(docDefaults, 'pPrDefault');
                this.styles.defaults = {
                    run: this.readRunProperties(rPrDefault && childElement(rPrDefault, 'rPr')),
                    paragraph: this.readParagraphProperties(pPrDefault && childElement(pPrDefault, 'pPr'))
                };
            }

            for (const style of childElements(root, 'style')) {
                const type = style.getAttribute('w:type') || 'paragraph'; // An omitted w:type means paragraph (17.7.4.17)
                const definitions = this.styles.definitions[type];
                const id = style.getAttribute('w:styleId');
                if (!(type === 'paragraph' || type === 'character' || type === 'table') || !id || definitions.has(id)) continue;

                const basedOn = childElement(style, 'basedOn');
                if (type === 'table') {
                    const tblPr = childElement(style, 'tblPr');
                    const tcPr = childElement(style, 'tcPr');
                    definitions.set(id, {
                        basedOn: basedOn ? basedOn.getAttribute('w:val') : null,
                        borders: this.readBorders(tblPr && childElement(tblPr, 'tblBorders'), TABLE_EDGES),
                        cellBorders: this.readBorders(tcPr && childElement(tcPr, 'tcBorders'), CELL_EDGES),
                        placement: this.readTablePlacement(tblPr),
                        // The cell layout for the whole table, which is only reported (cellLayout): its
                        // cell margins, cell spacing and layout (w:tblLayout), and its cells' own margins
                        // and no-wrap and fit-text options (its w:tcPr)
                        cellMargins: this.readCellMargins(tblPr && childElement(tblPr, 'tblCellMar')),
                        cellSpacing: this.readCellSpacing(tblPr && childElement(tblPr, 'tblCellSpacing')),
                        tableLayout: this.readTableLayout(tblPr),
                        cellOptions: this.readCellOptions(tcPr),
                        // The paragraph properties for the whole table (its direct w:pPr)
                        paragraph: this.readParagraphProperties(childElement(style, 'pPr')),
                        // The run properties and cell shading for the whole table (its direct w:rPr
                        // and w:tcPr/w:shd); undefined shading: the style sets none
                        run: this.readRunProperties(childElement(style, 'rPr')),
                        cellFill: cellFill(tcPr && childElement(tcPr, 'shd')),
                        // The conditional formats (header row, banded rows, first column...) and
                        // how many rows and columns a band spans
                        conditional: this.readConditionalFormats(style),
                        bandSizes: this.readBandSizes(tblPr)
                    });
                    if (this.styles.defaultTable === null && this.isOn(style, 'w:default', false)) {
                        this.styles.defaultTable = id;
                    }
                    continue;
                }

                definitions.set(id, {
                    basedOn: basedOn ? basedOn.getAttribute('w:val') : null,
                    run: this.readRunProperties(childElement(style, 'rPr')),
                    paragraph: type === 'paragraph' ? this.readParagraphProperties(childElement(style, 'pPr')) : {},
                    numPr: type === 'paragraph' ? this.readNumberingProperties(childElement(style, 'pPr')) : {}
                });

                if (type === 'paragraph' && this.styles.defaultParagraph === null && this.isOn(style, 'w:default', false)) {
                    this.styles.defaultParagraph = id;
                }
            }
            this.styles.loaded = true;
        } catch (error) {
            rethrowFatal(error);
            this.styles = this.emptyStyles();
            console.warn('Could not parse styles:', error);
        }
    }

    /**
     * The properties a style gives, with its w:basedOn chain applied underneath it:
     * the nearest style in the chain that sets a property wins. A missing id, or a
     * chain that loops or names a missing style, stops the chain there.
     * @param {string} type - 'paragraph' or 'character'
     * @param {string|null} styleId - The style id (null: no style)
     * @returns {{run: Object, paragraph: Object, numPr: Object}} Only the properties set somewhere
     */
    resolveStyle(type, styleId) {
        const resolved = this.styles.resolved[type];
        if (!resolved.has(styleId)) {
            const definitions = this.styles.definitions[type];
            const chain = [];
            for (let id = styleId; definitions.has(id) && !chain.includes(definitions.get(id)); id = definitions.get(id).basedOn) {
                chain.unshift(definitions.get(id));
            }

            const paragraph = mergeParagraphLayers(chain.map(style => style.paragraph));

            resolved.set(styleId, {
                run: Object.assign({}, ...chain.map(style => style.run)),
                paragraph,
                numPr: Object.assign({}, ...chain.map(style => style.numPr))
            });
        }
        return resolved.get(styleId);
    }

    /**
     * The resolved paragraph style of a paragraph: its w:pStyle, else the default paragraph style
     * @param {Element|null} pPr - The paragraph's w:pPr
     * @returns {{run: Object, paragraph: Object}} See resolveStyle
     */
    paragraphStyle(pPr) {
        return this.resolveStyle('paragraph', this.paragraphStyleId(pPr));
    }

    /**
     * The id of a paragraph's paragraph style: its w:pStyle when styles.xml defines it, else the
     * default paragraph style's
     * @param {Element|null} pPr - The paragraph's w:pPr
     * @returns {string|null} null when there is no style at all
     */
    paragraphStyleId(pPr) {
        const pStyle = pPr && childElement(pPr, 'pStyle');
        const id = pStyle && pStyle.getAttribute('w:val');
        return this.styles.definitions.paragraph.has(id) ? id : this.styles.defaultParagraph;
    }

    /**
     * Read the character properties a w:rPr sets, from a run, a style or the document defaults
     * @param {Element|null} rPr - The w:rPr element
     * @returns {Object} Only the properties it sets; an explicit "off" is kept as false, and
     *   color "auto", highlight "none" and shading "nil" or "auto" as null, so they override an earlier layer
     */
    readRunProperties(rPr) {
        const props = {};
        if (!rPr) return props;

        const onOff = [['b', 'bold'], ['i', 'italic'], ['strike', 'strike'], ['dstrike', 'doubleStrike'],
            ['vanish', 'hidden'], ['caps', 'caps'], ['smallCaps', 'smallCaps'],
            ...TEXT_EFFECT_PROPERTIES.map(name => [name, name])];
        for (const [name, key] of onOff) {
            const el = childElement(rPr, name);
            if (el) props[key] = this.isOn(el);
        }

        // The language of the run's text (w:lang w:val, e.g. "tr-TR"), which decides how All Caps upper-cases it
        const lang = childElement(rPr, 'lang');
        if (lang && lang.getAttribute('w:val')) props.lang = lang.getAttribute('w:val');

        // The underline, and its style (w:u w:val), which resolve together: a later layer's single or
        // none replaces an inherited style (see STYLED_UNDERLINES)
        const u = childElement(rPr, 'u');
        if (u && u.hasAttribute('w:val')) {
            props.underlineStyle = u.getAttribute('w:val');
            props.underline = props.underlineStyle !== 'none';
        }

        // Superscript or subscript (w:vertAlign); an explicit baseline cancels an inherited one
        const vertAlign = childElement(rPr, 'vertAlign');
        const vertAlignVal = vertAlign && vertAlign.getAttribute('w:val');
        if (VERTICAL_ALIGNMENTS.includes(vertAlignVal)) props.vertAlign = vertAlignVal;

        // The Latin font: a theme font (w:asciiTheme) wins over w:ascii in the same w:rFonts
        // (ECMA-376 Part 1, 17.3.2.26). One the theme doesn't give falls back to w:ascii, else
        // leaves the font to the layer underneath. The high-ANSI font (w:hAnsiTheme, w:hAnsi)
        // resolves the same way; it only decides which characters a symbol font draws (see symbolFontText).
        const rFonts = childElement(rPr, 'rFonts');
        if (rFonts) {
            const font = (theme, name) => {
                const slot = THEME_FONT_SLOTS[rFonts.getAttribute(theme)];
                return (slot && this.themeFonts[slot]) || rFonts.getAttribute(name);
            };
            if (font('w:asciiTheme', 'w:ascii')) props.fontFamily = font('w:asciiTheme', 'w:ascii');
            if (font('w:hAnsiTheme', 'w:hAnsi')) props.hAnsiFontFamily = font('w:hAnsiTheme', 'w:hAnsi');
        }

        // Font size is in half-points
        const sz = childElement(rPr, 'sz');
        const halfPoints = sz ? parseInt(sz.getAttribute('w:val')) : NaN;
        if (halfPoints > 0) props.fontSize = halfPoints / 2;

        const color = childElement(rPr, 'color');
        const colorVal = color && color.getAttribute('w:val');
        if (colorVal) props.color = colorVal === 'auto' ? null : '#' + colorVal;

        // Highlighting (w:highlight): "none" is null, so it overrides an inherited highlight;
        // a value outside Word's palette is ignored
        const highlight = childElement(rPr, 'highlight');
        const highlightVal = highlight && highlight.getAttribute('w:val');
        if (highlightVal === 'none') props.highlight = null;
        else if (Object.hasOwn(HIGHLIGHT_COLORS, highlightVal)) props.highlight = '#' + HIGHLIGHT_COLORS[highlightVal];

        // Run shading (w:shd), see shadingColor
        const shading = shadingColor(childElement(rPr, 'shd'));
        if (shading !== undefined) props.shading = shading;

        // Character spacing (w:spacing, in twips), baseline position (w:position, in half-points)
        // and scale (w:w, a percentage), which the UDF can't write: they are only reported (see
        // hasCharacterSpacing). Each is kept in points or as a percentage, so a later layer's 0 or
        // 100 turns an inherited value off. An unreadable value is ignored.
        const spacing = childElement(rPr, 'spacing');
        const letterSpacing = spacing ? this.measureToPoints(spacing.getAttribute('w:val')) : null;
        if (letterSpacing !== null) props.letterSpacing = letterSpacing;
        const position = childElement(rPr, 'position');
        const positionVal = position ? position.getAttribute('w:val') || '' : '';
        const baselineShift = /^\s*-?\d+\s*$/.test(positionVal) ? Number(positionVal) / 2 : this.measureToPoints(positionVal);
        if (baselineShift !== null) props.baselineShift = baselineShift;
        const scale = childElement(rPr, 'w');
        const textScale = scale ? parseInt(scale.getAttribute('w:val'), 10) : NaN;
        if (Number.isFinite(textScale)) props.textScale = textScale;
        // Fit text (w:fitText, Home › Paragraph › Asian Layout › Fit Text): Word squeezes or spreads
        // the run's letters to fill the width its w:val gives, in twips. It is on with a width above
        // 0; a 0 or unreadable width is off, which turns an inherited one off.
        const fitText = childElement(rPr, 'fitText');
        if (fitText) {
            const width = this.measureToPoints(fitText.getAttribute('w:val'));
            props.fitText = width !== null && width > 0;
        }

        // A character border (w:bdr) and an emphasis mark (w:em), which the UDF can't write either: they
        // are only reported (characterBorders, textEffects). A border whose w:val is nil or none, and
        // the emphasis mark none, are kept as false and null, so they turn an inherited one off.
        const bdr = childElement(rPr, 'bdr');
        if (bdr) props.characterBorder = !INVISIBLE_BORDER_STYLES.includes(bdr.getAttribute('w:val') || 'nil');
        const em = childElement(rPr, 'em');
        if (em) {
            const mark = em.getAttribute('w:val');
            props.emphasisMark = mark && mark !== 'none' ? mark : null;
        }

        return props;
    }

    /**
     * Read the alignment, indents and spacing a w:pPr sets, from a paragraph, a style or the document defaults
     * @param {Element|null} pPr - The w:pPr element
     * @returns {Object} Only the properties it sets
     */
    readParagraphProperties(pPr) {
        const props = {};
        if (!pPr) return props;

        const jc = childElement(pPr, 'jc');
        if (jc) props.alignment = this.mapAlignment(jc.getAttribute('w:val'));

        const ind = childElement(pPr, 'ind');
        if (ind) {
            // ECMA-376 names the side indents both w:left/w:right and w:start/w:end; LibreOffice's
            // Word 2010–365 filter writes the newer names. When a w:ind carries both, w:left/w:right win.
            for (const [key, names] of [['leftIndent', ['w:left', 'w:start']], ['rightIndent', ['w:right', 'w:end']]]) {
                const name = names.find(attribute => ind.hasAttribute(attribute));
                if (name) {
                    props[key] = this.twipsToPoints(ind.getAttribute(name));
                    // Exact, for where the first line of a paragraph pulled into the margin starts (see clampMarginIndents)
                    if (key === 'leftIndent') props.leftIndentTwips = parseInt(ind.getAttribute(name));
                }
            }
            // A hanging indent is a negative first-line indent (see hangingIndent). It replaces an
            // inherited first-line indent, and wins over w:firstLine on the same w:ind (ECMA-376 17.3.1.12).
            if (ind.hasAttribute('w:hanging')) {
                props.firstLineIndent = -this.twipsToPoints(ind.getAttribute('w:hanging')) || 0;
                props.firstLineIndentTwips = -parseInt(ind.getAttribute('w:hanging'));
            } else if (ind.hasAttribute('w:firstLine')) {
                props.firstLineIndent = this.twipsToPoints(ind.getAttribute('w:firstLine'));
                props.firstLineIndentTwips = parseInt(ind.getAttribute('w:firstLine'));
            }
        }

        const spacing = childElement(pPr, 'spacing');
        if (spacing) {
            // Space before and after, in points to a tenth; an unreadable or negative value is ignored
            const space = attribute => {
                const points = this.measureToPoints(spacing.getAttribute(attribute));
                return points !== null && points >= 0 ? Math.round(points * 10) / 10 : null;
            };
            const before = space('w:before');
            if (before !== null) props.spaceBefore = before;
            const after = space('w:after');
            if (after !== null) props.spaceAfter = after;

            // HTML auto spacing (w:beforeAutospacing, w:afterAutospacing), which replaces the space
            // on its side (see applyAutoSpacing). Each side inherits on its own; an explicit space on
            // a side, without the flag, turns an inherited one off.
            for (const [side, value] of [['before', before], ['after', after]]) {
                const flag = `w:${side}Autospacing`;
                const key = side === 'before' ? 'autoBefore' : 'autoAfter';
                if (spacing.hasAttribute(flag)) props[key] = this.isOn(spacing, flag);
                else if (value !== null) props[key] = false;
            }

            // The line height and its rule inherit separately; lineSpacing combines them after the merge
            const line = Number(spacing.getAttribute('w:line'));
            if (spacing.hasAttribute('w:line') && Number.isFinite(line) && line > 0) props.line = line;
            if (spacing.getAttribute('w:lineRule')) props.lineRule = spacing.getAttribute('w:lineRule');
        }

        const tabs = this.readTabs(childElement(pPr, 'tabs'));
        if (tabs.length > 0) props.tabs = tabs;

        // The outline level, which makes a paragraph a heading (see MAX_HEADING_OUTLINE_LEVEL)
        const outlineLvl = childElement(pPr, 'outlineLvl');
        const outlineLevel = outlineLvl ? parseInt(outlineLvl.getAttribute('w:val'), 10) : NaN;
        if (Number.isInteger(outlineLevel)) props.outlineLevel = outlineLevel;

        // Page break before (w:pageBreakBefore), which starts a body paragraph on a new page (see bodyPageBreakBefore)
        const pageBreakBefore = childElement(pPr, 'pageBreakBefore');
        if (pageBreakBefore) props.pageBreakBefore = this.isOn(pageBreakBefore);

        // Contextual spacing (w:contextualSpacing), which drops the space between paragraphs of
        // the same style (see applyContextualSpacing)
        const contextualSpacing = childElement(pPr, 'contextualSpacing');
        if (contextualSpacing) props.contextualSpacing = this.isOn(contextualSpacing);

        // Paragraph borders (w:pBdr), which the UDF can't draw: whether each edge it sets draws a
        // line. Edges inherit one by one (see resolveStyle and hasParagraphBorder).
        const pBdr = childElement(pPr, 'pBdr');
        if (pBdr) {
            const edges = {};
            for (const edge of PARAGRAPH_BORDER_EDGES) {
                const element = childElement(pBdr, edge);
                if (element) edges[edge] = !INVISIBLE_BORDER_STYLES.includes(element.getAttribute('w:val') || 'nil');
            }
            if (Object.keys(edges).length > 0) props.borderEdges = edges;
        }

        // Paragraph shading (w:shd, see shadingColor), which the UDF can't draw: the documented
        // <paragraph> has no background color. It is only reported (see hasParagraphShading).
        const shading = shadingColor(childElement(pPr, 'shd'));
        if (shading !== undefined) props.shading = shading;

        // A frame (w:framePr), which the UDF can't position: 'dropCap' for a drop cap (see
        // DROP_CAP_STYLES), else 'frame', a text frame. A later layer's w:framePr replaces an
        // inherited one whole. See paragraphFrame.
        const framePr = childElement(pPr, 'framePr');
        if (framePr) props.frame = DROP_CAP_STYLES.includes(framePr.getAttribute('w:dropCap')) ? 'dropCap' : 'frame';

        return props;
    }

    /**
     * Read the tab stop operations of a w:tabs: each w:tab adds a stop, or with
     * w:val="clear" removes the inherited stop at its position (see resolveTabStops).
     * A bar stop is kept as { position, bar: true }, which converts to no stop, and a stop
     * whose leader has no UDF code is marked lostLeader, for lostTabStops. Stops with an
     * unreadable or negative position, or an unknown w:val, are left out.
     * @param {Element|null} tabs - The w:tabs element
     * @returns {Array<{position: number, clear?: true, bar?: true, alignment?: number, leader?: number,
     *   lostLeader?: true}>} Positions in points, not rounded: a stop is replaced or cleared
     *   only at its own position (see tabStopKey), and two stops a twip apart round to the same tenth
     */
    readTabs(tabs) {
        const operations = [];
        for (const tab of tabs ? childElements(tabs, 'tab') : []) {
            const position = this.measureToPoints(tab.getAttribute('w:pos'));
            if (position === null || !Number.isFinite(position) || position < 0) continue;

            const val = tab.getAttribute('w:val');
            if (val === 'clear') {
                operations.push({ position, clear: true });
            } else if (val === 'bar') {
                operations.push({ position, bar: true });
            } else if (Object.hasOwn(TAB_ALIGNMENTS, val)) {
                const leader = tab.getAttribute('w:leader');
                const operation = {
                    position,
                    alignment: TAB_ALIGNMENTS[val],
                    leader: Object.hasOwn(TAB_LEADERS, leader) ? TAB_LEADERS[leader] : 0
                };
                if (LOST_TAB_LEADERS.includes(leader)) operation.lostLeader = true;
                operations.push(operation);
            }
        }
        return operations;
    }

    /**
     * Apply tab stop operations in order: a stop replaces any stop at its position,
     * and a clear removes it. Bar stops replace inherited stops but position no text
     * and are not converted. Positions are compared by tabStopKey, whatever unit they were
     * written in, and rounded to a tenth of a point only in the result. Stops that are left
     * less than a tenth apart can round to the same position, which TabSet gives no meaning
     * to: only the first of them in position order, the one a tab reaches first, is kept.
     * @param {Array<Object>} operations - See readTabs, outermost layer first
     * @returns {Array<{position: number, alignment: number, leader: number}>} Sorted by position,
     *   positions in points, to a tenth, each position once
     */
    resolveTabStops(operations) {
        const stops = new Map();
        for (const { position, clear, bar, alignment, leader } of operations) {
            const key = tabStopKey(position);
            if (clear || bar) stops.delete(key);
            else stops.set(key, { position, alignment, leader });
        }

        const resolved = [];
        let lastTenths = null;
        for (const stop of [...stops.values()].sort((a, b) => a.position - b.position)) {
            const tenths = Math.round(stop.position * 10);
            if (tenths === lastTenths) continue;
            resolved.push({ ...stop, position: tenths / 10 });
            lastTenths = tenths;
        }
        return resolved;
    }

    /**
     * Whether the tab stops a paragraph ends up with include one the conversion loses: a bar
     * stop, or a stop with an underscore or heavy leader. Layers apply as in Word: a later stop
     * at the same position replaces it, and a clear removes it. Positions are compared as in
     * resolveTabStops, by tabStopKey.
     * @param {Array<Object>} operations - See readTabs, outermost layer first
     * @returns {boolean}
     */
    hasLostTabStops(operations) {
        const lost = new Set();
        for (const { position, clear, bar, lostLeader } of operations) {
            const key = tabStopKey(position);
            if (!clear && (bar || lostLeader)) lost.add(key);
            else lost.delete(key);
        }
        return lost.size > 0;
    }

    /**
     * Read the list a w:pPr puts its paragraph in, from a paragraph or a paragraph style.
     * w:numId and w:ilvl inherit separately, so each is kept only if set.
     * @param {Element|null} pPr - The w:pPr element
     * @returns {{numId?: string, level?: number}} Only the values it sets
     */
    readNumberingProperties(pPr) {
        const props = {};
        const numPr = pPr && childElement(pPr, 'numPr');
        if (!numPr) return props;

        const numId = childElement(numPr, 'numId');
        if (numId && numId.hasAttribute('w:val')) props.numId = numId.getAttribute('w:val');

        // A w:ilvl without a readable level is level 0, as before
        const ilvl = childElement(numPr, 'ilvl');
        if (ilvl) {
            const level = parseInt(ilvl.getAttribute('w:val'), 10);
            props.level = level >= 0 ? level : 0;
        }

        return props;
    }

    /**
     * The line spacing multiplier of resolved paragraph properties. w:line counts 240ths
     * of a line when the rule is auto (or absent). Exact and at-least line heights have
     * no UDF equivalent, so they give single spacing.
     * @param {{line?: number, lineRule?: string}} props
     * @returns {number} 1 for single spacing
     */
    lineSpacing({ line, lineRule = 'auto' }) {
        return lineRule === 'auto' && line ? line / 240 : 1;
    }

    /**
     * Whether an on/off property is on: absent w:val means on, "false", "0" and "off" mean off
     * @param {Element} el - The property element
     * @param {string} [attribute] - The attribute holding the value
     * @param {boolean} [ifAbsent] - The value when the attribute is absent
     * @returns {boolean}
     */
    isOn(el, attribute = 'w:val', ifAbsent = true) {
        if (!el.hasAttribute(attribute)) return ifAbsent;
        return !['false', '0', 'off'].includes(el.getAttribute(attribute));
    }

    /**
     * Extract all document elements
     * @returns {Array} Array of document elements
     */
    async extractElements() {
        const body = this.document.getElementsByTagNameNS(WORD_NS, 'body')[0];
        if (!body) return [];

        try {
            return this.parseBodyBlocks(body);
        } finally {
            this.location = { kind: 'document' };
            // A change to the final section's properties (margins, orientation, headers), which
            // are converted as they now are, belongs to the whole document
            const sectPr = childElement(body, 'sectPr');
            if (sectPr && childElement(sectPr, 'sectPrChange')) this.addFinding('trackedChanges', '', { kind: 'document' });
        }
    }

    /**
     * Parse the body's own paragraphs and tables, keeping this.location on the one being parsed,
     * so its findings say where they are. Body paragraphs and tables are numbered from 1 in
     * document order, empty paragraphs included; a cell is located by its table, its row and its
     * w:tc position in that row. Text boxes and nested tables aren't counted: their findings take
     * the location of the paragraph that anchors the text box, or of the outermost table's cell. Each
     * location names the last heading before it with an outline level, else the last petition
     * heading before it (see headingKind). Embedded content (w:altChunk), which isn't converted,
     * is numbered as a body paragraph, so its finding names where it starts.
     * @param {Element} body - The w:body element
     * @returns {Array<Object>} Parsed paragraphs and tables in document order (see parseBlocks)
     */
    parseBodyBlocks(body) {
        const elements = [];
        const headingOf = () => {
            const { outline, petition } = this.body.headings;
            const heading = outline !== null ? outline : petition;
            return heading === null ? {} : { heading };
        };

        // Each section break's w:sectPr, and the w:sectPr of the section that starts after it, whose
        // w:type says whether that section starts on a new page
        const children = this.contentChildren(body);
        const finalSection = childElements(body, 'sectPr').pop() || null;
        const breaks = children.map(child => child.localName === 'p' ? sectionBreakOf(child) : null).filter(Boolean);
        const nextSection = new Map(breaks.map((sectPr, i) => [sectPr, i + 1 < breaks.length ? breaks[i + 1] : finalSection]));
        // The body's own paragraphs, for contextual spacing; null where a table or embedded content is.
        // Page breaks and section breaks don't separate paragraphs: Word applies it across them.
        const sequence = [];

        for (let i = 0; i < children.length; i++) {
            const child = children[i];
            if (child.localName === 'p') {
                // Paragraphs joined into one (a drop cap and the paragraph after it, or a paragraph
                // with a hidden mark and the one after it, see parseParagraphAt) count as one
                // paragraph, except one whose mark is a tracked deletion, which Word shows while the
                // change is unaccepted; last is the one whose mark ends it, which holds its section break
                const locate = () => {
                    this.location = { kind: 'paragraph', paragraph: ++this.body.paragraphs, ...headingOf() };
                };
                locate();
                const { paragraph, blocks, last, props, paras, next } = this.parseParagraphAt(children, i, false, locate);
                i = next - 1;
                if (paragraph) sequence.push(paragraph);
                // Page breaks are block-level pageBreak items between the paragraphs and tables: the
                // generator writes one only when something follows it, and never two in a row. Joined
                // paragraphs start a new page when any of them does.
                if (paragraph && paras.some(para => this.bodyPageBreakBefore(para))) {
                    elements.push({ type: 'pageBreak' });
                }
                elements.push(...blocks);
                const sectPr = sectionBreakOf(last);
                if (paragraph && sectPr) {
                    const start = sectionStart(nextSection.get(sectPr));
                    if (PAGE_SECTION_STARTS.includes(start)) elements.push({ type: 'pageBreak' });
                    if (PARITY_SECTION_STARTS.includes(start) || this.sectionLayoutDiffers(sectPr, finalSection) ||
                        hasColumns(sectPr)) {
                        this.addFinding('sectionLayout', shortExample(paragraphText(paragraph)));
                    }
                }
                // A heading names the places after it, not its own. A paragraph left out isn't one.
                // Joined paragraphs are a heading when the paragraph whose properties they keep is.
                const kind = paragraph && this.headingKind(props, paragraph);
                if (kind) this.body.headings[kind] = shortExample(paragraphText(paragraph));
            } else if (child.localName === 'tbl') {
                sequence.push(null);
                const table = ++this.body.tables;
                const heading = headingOf();
                const parsed = this.parseTable(child, (row, cell) => {
                    this.location = { kind: 'cell', table, row, cell, ...heading };
                }, true);
                if (parsed) elements.push(parsed);
            } else if (child.localName === 'altChunk') {
                sequence.push(null);
                // Embedded content takes a body paragraph's place: Word shows it where its first paragraph would be
                this.location = { kind: 'paragraph', paragraph: ++this.body.paragraphs, ...headingOf() };
                this.reportEmbeddedChunk(child);
            } else if (!BLOCK_CONTENT_ELEMENTS.includes(child.localName)) {
                // Not counted as a place of its own: it is located at the paragraph or cell before it,
                // else at the first paragraph
                if (this.location.kind !== 'paragraph' && this.location.kind !== 'cell') {
                    this.location = { kind: 'paragraph', paragraph: 1, ...headingOf() };
                }
                for (const example of this.unrecognizedExamples([child])) this.addFinding('unrecognizedContent', example);
            }
        }

        // The final section's columns: the <pageFormat> is written from its page setup, but not its columns
        if (finalSection && hasColumns(finalSection)) this.addFinding('sectionLayout', '', { kind: 'document' });
        // The final section's paper size: the <pageFormat> is always written as A4
        const paperSize = this.finalPaperSize(finalSection);
        if (paperSize) this.addFinding('paperSize', paperSize, { kind: 'document' });
        // Page borders and line numbers, in any section: the UDF has neither
        if (this.bodySections().some(sectPr => sectPr && hasPageDecorations(sectPr))) this.addFinding('pageDecorations', '', { kind: 'document' });

        // The body's first paragraph starts the document
        this.applyAutoSpacing(sequence, { start: true });
        this.applyContextualSpacing(sequence);
        return elements;
    }

    /**
     * Whether a body paragraph starts on a new page (w:pageBreakBefore): its own w:pPr, else its
     * paragraph style chain, else the document defaults. An explicit off turns an inherited one off.
     * @param {Element} para - The w:p element
     * @returns {boolean}
     */
    bodyPageBreakBefore(para) {
        const pPr = childElement(para, 'pPr');
        const layers = [this.readParagraphProperties(pPr), this.paragraphStyle(pPr).paragraph, this.styles.defaults.paragraph];
        const layer = layers.find(props => props.pageBreakBefore !== undefined);
        return layer ? layer.pageBreakBefore : false;
    }

    /**
     * The final section's paper size when it isn't A4 (see samePaperSize), as its paperSize example
     * (see paperSizeName). Orientation doesn't count: landscape A4 is A4. Nothing when the section
     * has no w:pgSz, or its width or height can't be read or isn't above zero: Word's default size
     * then depends on the install, so it isn't guessed.
     * @param {Element|null} finalSection - The body's final w:sectPr
     * @returns {string|null}
     */
    finalPaperSize(finalSection) {
        const pgSz = finalSection && childElement(finalSection, 'pgSz');
        if (!pgSz) return null;
        // To the twip, as sectionLayoutDiffers reads them
        const [width, height] = PAGE_SIZE_ATTRIBUTES.map(attribute => {
            const points = this.measureToPoints(pgSz.getAttribute(attribute));
            return points === null ? null : Math.round(points * 20);
        });
        if (!(width > 0 && height > 0) || samePaperSize(width, height)) return null;
        return paperSizeName(width, height);
    }

    /**
     * Whether a section's page setup differs from the final section's, which the <pageFormat> is
     * written from: its orientation, its page width or height (w:pgSz), or its top, right, bottom
     * or left margin (w:pgMar). Values are compared as parsed, in twips, so one written in other
     * units isn't a difference. Only values both sections set are compared: one either leaves out, or that can't
     * be read, isn't a known difference. The orientation is compared when both have a w:pgSz.
     * @param {Element} sectPr - The section's w:sectPr
     * @param {Element|null} finalSection - The body's final w:sectPr
     * @returns {boolean}
     */
    sectionLayoutDiffers(sectPr, finalSection) {
        const setup = section => {
            const pgSz = section && childElement(section, 'pgSz');
            const pgMar = section && childElement(section, 'pgMar');
            // To the twip, so the same length written in other units compares equal
            const read = (el, attribute) => {
                const points = el ? this.measureToPoints(el.getAttribute(attribute)) : null;
                return points === null ? null : Math.round(points * 20);
            };
            const [width, height] = PAGE_SIZE_ATTRIBUTES.map(attribute => read(pgSz, attribute));
            const landscape = pgSz ? pgSz.getAttribute('w:orient') === 'landscape' ||
                (width !== null && height !== null && width > height) : null;
            return [landscape, width, height, ...PAGE_MARGIN_ATTRIBUTES.map(attribute => read(pgMar, attribute))];
        };
        const own = setup(sectPr);
        const final = setup(finalSection);
        return own.some((value, i) => value !== null && final[i] !== null && value !== final[i]);
    }

    /**
     * Whether a body paragraph is a heading, and of which kind: 'outline' when its outline level,
     * from its own w:pPr else its paragraph style chain, is one of Word's heading levels (built-in
     * Heading 1-9 styles set one), else 'petition' when it reads as a petition heading (see
     * isPetitionHeading). A paragraph with no text is never one.
     * @param {Element} para - The w:p element
     * @param {Object} paragraph - Its parsed paragraph
     * @returns {'outline'|'petition'|null}
     */
    headingKind(para, paragraph) {
        if (paragraphText(paragraph).trim() === '') return null;
        const pPr = childElement(para, 'pPr');
        const own = this.readParagraphProperties(pPr).outlineLevel;
        const level = own !== undefined ? own : this.paragraphStyle(pPr).paragraph.outlineLevel;
        if (level >= 0 && level <= MAX_HEADING_OUTLINE_LEVEL) return 'outline';
        return isPetitionHeading(paragraph) ? 'petition' : null;
    }

    /**
     * Children of a body, cell, row or table, looking through block-level
     * content controls (w:sdt), custom XML wrappers and one branch of mc:AlternateContent
     * @param {Element} container - The containing element
     * @returns {Array<Element>} Word ML children in document order
     */
    contentChildren(container) {
        const children = [];

        for (const child of container.children) {
            if (child.namespaceURI === MARKUP_COMPATIBILITY_NS && child.localName === 'AlternateContent') {
                const branch = this.alternateContentBranch(child);
                if (branch) children.push(...this.contentChildren(branch));
            } else if (child.namespaceURI !== WORD_NS) {
                continue;
            } else if (child.localName === 'customXml') {
                children.push(...this.contentChildren(child));
            } else if (child.localName === 'sdt') {
                const sdtContent = childElement(child, 'sdtContent');
                if (sdtContent) children.push(...this.contentChildren(sdtContent));
            } else {
                children.push(child);
            }
        }

        return children;
    }

    /**
     * Parse the block-level content (paragraphs and tables) of a body, cell or text box. Embedded
     * content (w:altChunk) is reported (see reportEmbeddedChunk), not converted.
     * @param {Element} container - The containing element
     * @param {boolean} [inCell] - Whether the content ends up in a table cell
     * @returns {Array<Object>} Parsed paragraphs and tables in document order
     */
    parseBlocks(container, inCell = false) {
        const elements = [];
        // The container's own paragraphs, for contextual spacing; null where a table or embedded content is
        const sequence = [];

        const children = this.contentChildren(container);
        for (let i = 0; i < children.length; i++) {
            const child = children[i];
            const localName = child.localName;

            if (localName === 'p') {
                // A drop cap, or a paragraph with a hidden mark, takes the paragraph after it along
                // (see parseParagraphAt)
                const { paragraph, blocks, next } = this.parseParagraphAt(children, i, inCell);
                i = next - 1;
                if (paragraph) sequence.push(paragraph);
                elements.push(...blocks);
            } else if (localName === 'tbl') {
                sequence.push(null);
                const table = this.parseTable(child);
                if (table) elements.push(table);
            } else if (localName === 'altChunk') {
                sequence.push(null);
                this.reportEmbeddedChunk(child);
            } else if (!BLOCK_CONTENT_ELEMENTS.includes(localName)) {
                for (const example of this.unrecognizedExamples([child])) this.addFinding('unrecognizedContent', example);
            }
        }

        // A cell's first and last paragraphs, and a text box's first, are at its edges
        const cell = container.localName === 'tc';
        this.applyAutoSpacing(sequence, { start: cell || container.localName === 'txbxContent', end: cell });
        this.applyContextualSpacing(sequence);
        return elements;
    }

    /**
     * Settle HTML auto spacing (w:beforeAutospacing, w:afterAutospacing, ECMA-376 Part 1, 17.3.1.33)
     * in a sequence of paragraphs (see applyContextualSpacing), before contextual spacing. ECMA-376
     * has a side with it match the spacing of an HTML paragraph with no spacing of its own, and
     * parseParagraph has given that side Word's automatic space (see HTML_AUTO_SPACE). With Word's
     * HTML rules on (see readHtmlAutoSpacing), it is then adjusted as LibreOffice's Word import
     * models Word (DomainMapper_Impl::finishParagraph and ClearPreviousParagraph): the first
     * paragraph of the document, of a table cell or of a text box has no auto space before, and the
     * last paragraph of a table cell has no auto space after, unless it is numbered. Between two
     * paragraphs, as between two HTML paragraphs, whose margins collapse, the auto spaces don't add
     * up: when the first has auto space after and the second auto space before, the second's is
     * dropped, so the gap is one auto space, unless contextual spacing will drop the first's (see
     * applyContextualSpacing), which leaves the second's as the gap. Between two items of the same
     * list, as between two HTML list items, there is no auto space at all: the first's auto space
     * after and the second's auto space before are both dropped, so a pasted numbered list keeps
     * one auto space above and below it and none between its items (DomainMapper_Impl::
     * finishParagraph, tdf#133363, pinned by testTdf133363 in sw/qa/extras/ooxmlexport). As there,
     * a paragraph numbered by its own w:numPr is in the same list as a numbered paragraph before it
     * with the same w:numId, and one numbered through its paragraph style (see parseParagraph) is
     * in the same list as any numbered paragraph before it ("even for mixed list styles"). Only
     * sides with auto spacing change: LibreOffice also drops a w:before of the second paragraph's
     * own when the first has auto space before and the same style, which isn't followed here, so
     * an explicit space stays. With the compatibility option the fixed spaces aren't adjusted.
     * @param {Array<Object|null>} sequence - Parsed paragraphs in document order, with null where
     *   a table (or other block) stands between two of them
     * @param {{start?: boolean, end?: boolean}} [edges] - Whether the sequence starts the document,
     *   a cell or a text box, and whether it ends a cell
     */
    applyAutoSpacing(sequence, { start = false, end = false } = {}) {
        if (!this.htmlAutoSpacing) return;
        const auto = paragraph => (paragraph && this.autoSpacing.get(paragraph)) || {};
        for (let i = 1; i < sequence.length; i++) {
            const previous = sequence[i - 1];
            const next = sequence[i];
            if (this.sameList(previous, next)) {
                if (auto(previous).after) previous.spaceAfter = 0;
                if (auto(next).before) next.spaceBefore = 0;
                continue;
            }
            if (!auto(previous).after || !auto(next).before) continue;
            const before = this.contextAfter(previous);
            const after = this.contextualSpacing.get(next);
            if (before.on && before.style === after.style) continue;
            next.spaceBefore = 0;
        }
        const first = sequence[0];
        if (start && auto(first).before) first.spaceBefore = 0;
        const last = sequence[sequence.length - 1];
        if (end && auto(last).after && !last.numbering) last.spaceAfter = 0;
    }

    /**
     * Whether two adjacent paragraphs are items of the same list for HTML auto spacing (see
     * applyAutoSpacing): both are numbered, and the second is numbered through its paragraph
     * style or has the first's w:numId.
     * @param {Object|null} previous - The first paragraph, or null for a table between them
     * @param {Object|null} next - The paragraph after it
     * @returns {boolean}
     */
    sameList(previous, next) {
        const first = previous && this.listItems.get(previous);
        const second = next && this.listItems.get(next);
        if (!first || !second) return false;
        return !second.direct || second.numId === first.numId;
    }

    /**
     * Apply contextual spacing (w:contextualSpacing, ECMA-376 17.3.1.9) to a sequence of
     * paragraphs: when a paragraph that has it is next to one of the same paragraph style, its
     * space on that side is dropped. Each paragraph's own setting decides only its own spacing:
     * the first of two loses its space after, the second its space before. Paragraphs are
     * adjacent when they follow each other in the sequence; a paragraph left out isn't in it (see
     * parseParagraphBlocks), and text boxes anchored in a paragraph are sequences of their own.
     * @param {Array<Object|null>} sequence - Parsed paragraphs in document order, with null where
     *   a table (or other block) stands between two of them
     */
    applyContextualSpacing(sequence) {
        for (let i = 1; i < sequence.length; i++) {
            const previous = sequence[i - 1];
            const next = sequence[i];
            const before = previous && this.contextAfter(previous);
            const after = next && this.contextualSpacing.get(next);
            if (!before || !after || before.style !== after.style) continue;
            if (before.on && previous.spaceAfter) previous.spaceAfter = 0;
            if (after.on && next.spaceBefore) next.spaceBefore = 0;
        }
    }

    /**
     * A parsed paragraph's contextual spacing (see applyContextualSpacing) on its after side: for
     * paragraphs joined into one (see joinParagraphs), the last one's, whose spacing after it keeps
     * @param {Object} paragraph - A parsed paragraph
     * @returns {{style: string|null, on: boolean}|undefined}
     */
    contextAfter(paragraph) {
        const context = this.contextualSpacing.get(paragraph);
        return context && (context.end || context);
    }

    /**
     * Parse the paragraph children[i] of a body, cell or text box, with its text boxes, joining
     * the paragraphs Word shows as one: a drop cap and the paragraph after it (see
     * parseDropCapAt), and a paragraph whose mark is hidden (see paragraphMarkHidden: a hidden
     * paragraph mark, or Word's Style Separator) and the paragraph after it, as Word displays its
     * contents as part of the following paragraph (ECMA-376 Part 1, 17.3.1.37). The joined
     * paragraph's items are the first's, then the next's, each with its own formatting; it keeps
     * the first paragraph's properties, but takes the last one's spacing after (see
     * joinParagraphs), and is reported (joinedParagraphs) with its text. Joins chain: several
     * hidden marks in a row make one paragraph, reported once. A paragraph left out between them
     * (a deleted mark with nothing left, see parseParagraphBlocks) doesn't stop the join. A
     * paragraph with a hidden mark that shows nothing else (see showsNothing) adds nothing: the
     * next paragraph is written as it is, without a note. A space it shows is kept. Nothing is joined when no paragraph follows in the container (it ends, or a
     * table or embedded content comes next), or across a section break: the paragraph is
     * written as it is.
     * @param {Array<Element>} children - The container's children (see contentChildren)
     * @param {number} i - The index of the w:p to parse
     * @param {boolean} [inCell] - Whether the content ends up in a table cell
     * @param {Function|null} [locate] - In the body, moves this.location to the next body
     *   paragraph: called for a paragraph whose mark is a tracked deletion that the join looks
     *   through or takes in, which is located as a paragraph of its own
     * @returns {{paragraph: Object|null, blocks: Array<Object>, last: Element, props: Element,
     *   paras: Array<Element>, next: number}} The paragraph and blocks (see parseParagraphBlocks),
     *   the last w:p parsed, the w:p whose properties the paragraph keeps, the w:p elements
     *   written in it, and the index of the child after the last
     */
    parseParagraphAt(children, i, inCell = false, locate = null) {
        let current = this.parseDropCapAt(children, i, inCell);
        // Whether a hidden mark joined anything shown: the chain is reported once, at its end
        let joined = false;
        // Walked one paragraph at a time, so a long chain can't run out of stack
        while (current.paragraph && !sectionBreakOf(current.last) && this.paragraphMarkHidden(current.last)) {
            // The paragraph it is joined to, and the blocks (text boxes) of the paragraphs left out on the way
            let rest = null;
            const skipped = [];
            let next = current.next;
            while (!rest && children[next]) {
                // Bookmarks, comment ranges and other range markup show nothing and don't separate paragraphs
                if (JOIN_TRANSPARENT_ELEMENTS.includes(children[next].localName)) {
                    next++;
                    continue;
                }
                if (children[next].localName !== 'p') break;
                // A paragraph whose mark is a tracked deletion is located as a body paragraph of its
                // own, joined or left out (see parseBodyBlocks); the rest stay at the first paragraph
                const location = this.location;
                if (locate && paragraphMarkDeleted(children[next])) locate();
                const parsed = this.parseDropCapAt(children, next, inCell);
                this.location = location;
                next = parsed.next;
                if (parsed.paragraph) rest = parsed;
                else skipped.push(...parsed.blocks);
                if (!rest && sectionBreakOf(parsed.last)) break;
            }
            if (!rest) {
                current = { ...current, blocks: [...current.blocks, ...skipped], next };
                break;
            }
            const shown = !showsNothing(current.paragraph.runs);
            const paragraph = shown ? this.joinParagraphs(current.paragraph, rest.paragraph) : rest.paragraph;
            if (shown) joined = true;
            current = {
                paragraph,
                blocks: [paragraph, ...current.blocks.slice(1), ...skipped, ...rest.blocks.slice(1)],
                last: rest.last,
                props: shown ? current.props : rest.props,
                paras: shown ? [...current.paras, ...rest.paras] : rest.paras,
                next
            };
        }
        if (joined) this.addFinding('joinedParagraphs', shortExample(paragraphText(current.paragraph)));
        if (current.paragraph) {
            this.reportMarginIndents(current.paragraph);
            this.settlePositionalTabs(current.paragraph);
        }
        return current;
    }

    /**
     * Report a written paragraph's marginIndents finding (see clampMarginIndents), at the place
     * recorded when it was parsed, with the text it is written with (a join's included). Only a paragraph whose layout is written
     * is reported: not one Word's Accept All removes, nor one joined to the paragraph before it,
     * whose layout the joined paragraph keeps instead (see joinParagraphs).
     * @param {Object} paragraph - The parsed paragraph as written
     */
    reportMarginIndents(paragraph) {
        const location = this.marginIndentNotes.get(paragraph);
        if (!location) return;
        this.marginIndentNotes.delete(paragraph);
        this.addFinding('marginIndents', shortExample(paragraphText(paragraph)), location);
    }

    /**
     * Settle the positional tabs of a written paragraph (see placePositionalTabs), with the text
     * it is written with (a join's included) and the layout it keeps, and report them at the place
     * recorded when it was parsed: positionalTabs when they couldn't be placed, and tabStops for a
     * stop the conversion loses, among the positional tabs' when they were placed, else among the
     * paragraph's resolved stops (see hasLostTabStops). Only a paragraph written as one reports.
     * @param {Object} paragraph - The parsed paragraph as written
     */
    settlePositionalTabs(paragraph) {
        const place = this.positionalTabPlaces.get(paragraph);
        if (!place) return;
        this.positionalTabPlaces.delete(paragraph);
        const result = this.placePositionalTabs(paragraph.runs, paragraph, place.measurable);
        if (!place.report) return;
        const example = shortExample(paragraphText(paragraph));
        if (result && result.placed ? result.lostLeader : place.lostTabStops) this.addFinding('tabStops', example, place.location);
        if (result && !result.placed) this.addFinding('positionalTabs', example, place.location);
    }

    /**
     * Place a paragraph's positional tabs (w:ptab, see positionalTab) as its tab stops. Word aligns
     * the text after a positional tab at a point it computes, ignoring the paragraph's tab stops:
     * relativeTo="margin" measures between the margins (left 0, center half the text width, right
     * the text width), relativeTo="indent" between the left indent and the text width less the right
     * indent, in points from the left margin, as every TabSet position is. The text width is the
     * written page's (see writtenTextWidth). When every tab of the paragraph is positional and each
     * line's positions strictly increase past where the line starts (the first line at the first-line
     * indent, the others at the left indent), and each line reaches the stops in order from the first
     * (no stop lies between two of its own), the stops become exactly those positions: no inherited,
     * implied or default stops, which a tab would otherwise reach first. Otherwise, and in a table cell
     * or text box, whose width isn't the text width, the stops are left as they are. The tab items lose
     * their positional field either way.
     * @param {Array<Object>} items - The paragraph's parsed items (see parseRun)
     * @param {Object} layout - The paragraph or note paragraph layout: its leftIndent, rightIndent and
     *   firstLineIndent are read, and tabStops and positionalTabStops set when placed
     * @param {boolean} measurable - Whether the paragraph's lines are as wide as the text
     * @returns {{placed: boolean, lostLeader: boolean}|null} null when it holds no positional tab;
     *   lostLeader when a placed stop's leader has no UDF code (see LOST_TAB_LEADERS)
     */
    placePositionalTabs(items, layout, measurable) {
        const tabs = items.filter(item => item.type === 'tab');
        const specs = tabs.map(item => item.positional);
        for (const item of tabs) delete item.positional;
        if (!specs.some(Boolean)) return null;
        const unplaced = { placed: false, lostLeader: false };
        if (!measurable || !specs.every(spec => spec && spec.alignment !== null && spec.relativeTo !== null)) return unplaced;

        const width = this.textWidth;
        const left = Math.max(layout.leftIndent || 0, 0);
        const right = Math.max(layout.rightIndent || 0, 0);
        // In tenths of a point, as TabSet positions are written
        const tenths = value => Math.round(value * 10);
        const position = ({ alignment, relativeTo }) => {
            const [from, to] = relativeTo === 'indent' ? [left, width - right] : [0, width];
            if (to <= from) return null;
            return tenths(alignment === 1 ? (from + to) / 2 : alignment === 2 ? to : from);
        };

        // Each line's stops, in order: a line break starts a line at the left indent
        const lines = [[]];
        let lineStart = tenths(Math.max(left + (layout.firstLineIndent || 0), 0));
        const starts = [lineStart];
        let next = 0;
        for (const item of items) {
            if (item.type === 'break' || item.type === 'pageBreak') {
                lines.push([]);
                starts.push(tenths(left));
            } else if (item.type === 'tab') {
                const spec = specs[next++];
                const at = position(spec);
                if (at === null) return unplaced;
                lines[lines.length - 1].push({ at, alignment: spec.alignment, leader: spec.leader, lostLeader: spec.lostLeader });
            }
        }

        // One stop per position, the same on every line
        const stops = new Map();
        for (const [index, line] of lines.entries()) {
            let past = starts[index];
            for (const stop of line) {
                if (stop.at <= past) return unplaced;
                past = stop.at;
                const known = stops.get(stop.at);
                if (known && (known.alignment !== stop.alignment || known.leader !== stop.leader)) return unplaced;
                if (!known) stops.set(stop.at, stop);
                else if (stop.lostLeader) known.lostLeader = true;
            }
        }
        const sorted = [...stops.values()].sort((a, b) => a.at - b.at);
        if (!lines.every(line => line.every((stop, i) => stop.at === sorted[i].at))) return unplaced;

        layout.tabStops = sorted.map(({ at, alignment, leader }) => ({ position: at / 10, alignment, leader }));
        layout.positionalTabStops = true;
        return { placed: true, lostLeader: sorted.some(stop => stop.lostLeader) };
    }

    /**
     * Join a parsed paragraph to the one after it, which Word shows as part of it (see
     * parseParagraphAt): the second's items follow the first's. The first paragraph's properties
     * stay (its numbering, alignment, indents, tab stops, line and space before: where the line
     * starts in Word); the spacing after, its HTML auto spacing and contextual spacing, and the
     * mark's font and size, which end the paragraph, are the second's.
     * @param {Object} first - The parsed paragraph whose mark is hidden; it is changed and returned
     * @param {Object} second - The parsed paragraph after it
     * @returns {Object} first
     */
    joinParagraphs(first, second) {
        first.runs.push(...second.runs);
        if (second.spaceAfter === undefined) delete first.spaceAfter;
        else first.spaceAfter = second.spaceAfter;
        first.markRun = second.markRun;
        const auto = { before: (this.autoSpacing.get(first) || {}).before === true, after: (this.autoSpacing.get(second) || {}).after === true };
        if (auto.before || auto.after) this.autoSpacing.set(first, auto);
        else this.autoSpacing.delete(first);
        this.contextualSpacing.set(first, { ...this.contextualSpacing.get(first), end: this.contextAfter(second) });
        // The second's positional tabs are settled with the first's layout (see settlePositionalTabs).
        // The first's lost stops, if it held no positional tab, were reported when it was parsed.
        const place = this.positionalTabPlaces.get(second);
        if (place && !this.positionalTabPlaces.has(first)) this.positionalTabPlaces.set(first, { ...place, lostTabStops: false });
        return first;
    }

    /**
     * Whether a paragraph's mark is hidden, so Word shows the paragraph as part of the next one
     * (ECMA-376 Part 1, 17.3.1.37): w:specVanish on the mark (Word's Style Separator, which always
     * hides it), or w:vanish resolved as a run's is (see parseRunFormatting), with the mark's own
     * w:pPr/w:rPr as the run's w:rPr, through the paragraph style chain, the document defaults
     * and a cell's table style. An explicit w:vanish w:val="0" on the mark turns an inherited one off.
     * @param {Element} para - The w:p element
     * @returns {boolean}
     */
    paragraphMarkHidden(para) {
        const pPr = childElement(para, 'pPr');
        const rPr = pPr && childElement(pPr, 'rPr');
        const specVanish = rPr && childElement(rPr, 'specVanish');
        if (specVanish && this.isOn(specVanish)) return true;
        return this.parseRunFormatting(pPr || para, this.paragraphStyle(pPr).run).hidden === true;
    }

    /**
     * The paragraph after a paragraph in its container (a header, footer, note, table cell or text
     * box), looking through content controls, custom XML and mc:AlternateContent (see
     * contentChildren) and past range markup such as bookmarks, or null when the container ends or
     * a table or other block comes next
     * @param {Element} para - The w:p element
     * @returns {Element|null}
     */
    nextBlockParagraph(para) {
        let container = para.parentElement;
        while (container && (container.namespaceURI !== WORD_NS || ['sdt', 'sdtContent', 'customXml'].includes(container.localName))) {
            container = container.parentElement;
        }
        if (!container) return null;
        const children = this.contentChildren(container);
        if (!children.includes(para)) return null;
        // Bookmarks, comment ranges and other range markup show nothing and don't separate paragraphs
        const next = children.slice(children.indexOf(para) + 1).find(child => !JOIN_TRANSPARENT_ELEMENTS.includes(child.localName));
        return next && next.localName === 'p' ? next : null;
    }

    /**
     * Parse the paragraph children[i] of a body, cell or text box, with its text boxes (see
     * parseParagraphBlocks). A drop cap (see paragraphFrame) is joined to the paragraph after it,
     * where Word shows its letter: its items go in front of that paragraph's, so the first word
     * reads whole, and its text takes the size of that paragraph's first text, so a large letter
     * doesn't raise the line. The joined paragraph keeps the second paragraph's own properties,
     * and both paragraphs' text boxes follow it. A drop cap stays a paragraph of its own when no
     * paragraph follows it in its container (the container ends, or a table or embedded content
     * comes next), when it ends a section, or when the paragraph after it has a deleted mark, which
     * may leave it out (see parseParagraphBlocks). Either way it is reported (dropCaps), with the
     * text of the paragraph it ends up in.
     * @param {Array<Element>} children - The container's children (see contentChildren)
     * @param {number} i - The index of the w:p to parse
     * @param {boolean} [inCell] - Whether the content ends up in a table cell
     * @returns {{paragraph: Object|null, blocks: Array<Object>, last: Element, props: Element,
     *   paras: Array<Element>, next: number}} See parseParagraphAt
     */
    parseDropCapAt(children, i, inCell = false) {
        const para = children[i];
        const first = this.parseParagraphBlocks(para, inCell);
        const alone = { ...first, last: para, props: para, paras: [para], next: i + 1 };
        if (!first.paragraph || this.paragraphFrame(childElement(para, 'pPr')) !== 'dropCap') return alone;

        const following = children[i + 1];
        if (!following || following.localName !== 'p' || sectionBreakOf(para) || paragraphMarkDeleted(following)) {
            this.addFinding('dropCaps', shortExample(paragraphText(first.paragraph)));
            return alone;
        }

        const second = this.parseParagraphBlocks(following, inCell);
        const paragraph = second.paragraph;
        const firstText = paragraph.runs.find(run => run.type === 'text' && run.text.trim() !== '');
        const size = firstText ? firstText.fontSize : this.parseRunFormatting(following,
            this.paragraphStyle(childElement(following, 'pPr')).run).fontSize;
        for (const run of first.paragraph.runs) {
            if (run.type === 'text') run.fontSize = size;
        }
        paragraph.runs.unshift(...first.paragraph.runs);
        this.addFinding('dropCaps', shortExample(paragraphText(paragraph)));
        return {
            paragraph,
            blocks: [paragraph, ...first.blocks.slice(1), ...second.blocks.slice(1)],
            last: following,
            props: following,
            paras: [para, following],
            next: i + 2
        };
    }

    /**
     * Whether a paragraph is in a frame (w:framePr): its own w:pPr, else its paragraph style chain,
     * a table style or the document defaults, the nearest that sets one winning
     * @param {Element|null} pPr - The paragraph's w:pPr
     * @returns {'dropCap'|'frame'|null} See readParagraphProperties; null outside a frame
     */
    paragraphFrame(pPr) {
        const layers = [this.readParagraphProperties(pPr), this.paragraphStyle(pPr).paragraph, this.tableParagraph,
            this.styles.defaults.paragraph];
        const layer = layers.find(props => props.frame !== undefined);
        return layer ? layer.frame : null;
    }

    /**
     * Parse a paragraph, then the blocks of the text boxes anchored in it, which follow it. A
     * paragraph whose mark is deleted and which has nothing left once its deleted runs are dropped
     * is left out, as Word's Accept All removes it; its text boxes are still parsed. Each text box
     * that shows something of its own (see textBoxContent) is a textBoxes finding, located where
     * the paragraph is: its text is written after the paragraph, at the left margin and full
     * width, as the UDF can't place text on the page. (A header's or footer's text boxes aren't
     * parsed, see parseHeaderFooterPart: they are headersFooters.)
     * @param {Element} para - The w:p element
     * @param {boolean} [inCell] - Whether the content ends up in a table cell
     * @returns {{paragraph: Object|null, blocks: Array<Object>}} The parsed paragraph, null when it
     *   is left out, and the blocks: the paragraph first, then the text boxes' paragraphs and tables
     */
    parseParagraphBlocks(para, inCell = false) {
        const runs = this.paragraphRuns(para);
        const styleRun = this.paragraphStyle(childElement(para, 'pPr')).run;
        const unrecognized = this.unrecognizedInline(para, styleRun);
        // The text boxes, but not those anchored in a hidden run: Word hides them with it, and their
        // text is part of the hidden text reported (see hiddenRunContent)
        const textBoxes = runs.flatMap(run => {
            const boxes = this.findTextBoxes(run);
            return boxes.length > 0 && this.parseRunFormatting(run, styleRun).hidden ? [] : boxes;
        });
        for (const example of this.unrecognizedExamples(unrecognized)) this.addFinding('unrecognizedContent', example);
        let paragraph = this.parseParagraph(para, runs, inCell);
        if (paragraphMarkDeleted(para) && nothingLeft(paragraph.runs)) paragraph = null;
        const blocks = paragraph ? [paragraph] : [];
        // A text box is a story of its own: a cell's table style doesn't reach its paragraphs
        const { tableParagraph, tableRun } = this;
        this.tableParagraph = {};
        this.tableRun = {};
        try {
            for (const textBox of textBoxes) {
                const boxBlocks = this.parseBlocks(textBox, inCell);
                const { shown, text } = textBoxContent(boxBlocks, this.textBoxBlocks);
                if (shown) this.addFinding('textBoxes', shortExample(text));
                // A box with nothing in it adds no empty line; a box nested in it is its own
                const written = shown ? boxBlocks : boxBlocks.filter(block => this.textBoxBlocks.has(block) ||
                    block.type !== 'paragraph' || block.numbering || !nothingLeft(block.runs));
                for (const block of boxBlocks) this.textBoxBlocks.add(block);
                blocks.push(...written);
            }
        } finally {
            this.tableParagraph = tableParagraph;
            this.tableRun = tableRun;
        }
        return { paragraph, blocks };
    }

    /**
     * Whether a paragraph holds Track Changes revision marks (see PARAGRAPH_REVISION_ELEMENTS):
     * in its runs, its inline wrappers or its properties. The paragraphs of a text box anchored
     * in it are left to their own parse, and only the read branch of mc:AlternateContent counts.
     * @param {Element} element - The w:p element, or an element inside it
     * @returns {boolean}
     */
    hasRevisions(element) {
        for (const child of element.children) {
            if (child.namespaceURI === MARKUP_COMPATIBILITY_NS && child.localName === 'AlternateContent') {
                const branch = this.alternateContentBranch(child);
                if (branch && this.hasRevisions(branch)) return true;
            } else if (child.namespaceURI === WORD_NS && child.localName === 'txbxContent') {
                continue;
            } else if (child.namespaceURI === WORD_NS && PARAGRAPH_REVISION_ELEMENTS.includes(child.localName)) {
                return true;
            } else if (this.hasRevisions(child)) {
                return true;
            }
        }
        return false;
    }

    /**
     * Collect the runs of a paragraph, including runs inside inline wrappers
     * (hyperlinks, insertions, content controls, smart tags, fields, ...).
     * Deleted and moved-away text is skipped. An equation (m:oMath, also each one in an
     * m:oMathPara) is collected whole in place of its runs: parseRun writes it as linear text.
     * A run holding a phonetic guide (w:ruby, Home > Phonetic Guide) is followed by the runs of the
     * guide's base text (w:rubyBase), the text Word shows, so readers of run text see it; parseRun
     * writes them where the guide stands in that run. The guide text above it (w:rt) isn't collected.
     * @param {Element} container - The paragraph or an inline wrapper
     * @param {Array<Element>} [runs] - Accumulator
     * @returns {Array<Element>} w:r and m:oMath elements in document order
     */
    paragraphRuns(container, runs = []) {
        const skipped = ['pPr', 'rPr', 'sdtPr', 'sdtEndPr', 'customXmlPr', 'smartTagPr', 'del', 'moveFrom'];

        for (const child of container.children) {
            if (child.namespaceURI === MARKUP_COMPATIBILITY_NS) {
                if (child.localName === 'AlternateContent') {
                    const branch = this.alternateContentBranch(child);
                    if (branch) this.paragraphRuns(branch, runs);
                }
            } else if (child.namespaceURI === MATH_NS && child.localName === 'oMath') {
                runs.push(child);
            } else if (child.namespaceURI !== WORD_NS) {
                // e.g. an m:oMathPara, which holds equations
                this.paragraphRuns(child, runs);
            } else if (child.localName === 'r') {
                runs.push(child);
                for (const ruby of childElements(child, 'ruby')) {
                    const base = childElement(ruby, 'rubyBase');
                    if (base) this.paragraphRuns(base, runs);
                }
            } else if (!skipped.includes(child.localName)) {
                this.paragraphRuns(child, runs);
            }
        }

        return runs;
    }

    /**
     * The w: elements of a paragraph the converter doesn't recognise (see unrecognizedExamples),
     * in document order: at paragraph level (see
     * PARAGRAPH_CONTENT_ELEMENTS) and in its runs (see RUN_CONTENT_ELEMENTS), looking through the
     * wrappers whose runs are written (see PARAGRAPH_WRAPPER_ELEMENTS) and a phonetic guide's base
     * text. Deleted and moved-away content and hidden runs (w:vanish), which Word doesn't show
     * either, aren't looked in, nor are properties, a phonetic guide's guide text (w:rt) or what a
     * picture holds: a text box's paragraphs are parsed, and looked in, on their own. Only the
     * branch of mc:AlternateContent that is read counts, in a paragraph or in a run. An element
     * that isn't recognised isn't looked into.
     * @param {Element} para - The w:p element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle),
     *   for whether a run is hidden
     * @returns {Array<Element>}
     */
    unrecognizedInline(para, paragraphRun = {}) {
        const found = [];
        // A run's w: children, looking through the branch of mc:AlternateContent that is read
        const runContent = container => Array.from(container.children).flatMap(el => {
            if (el.namespaceURI === MARKUP_COMPATIBILITY_NS && el.localName === 'AlternateContent') {
                const branch = this.alternateContentBranch(el);
                return branch ? runContent(branch) : [];
            }
            return el.namespaceURI === WORD_NS ? [el] : [];
        });
        const walk = container => {
            for (const child of container.children) {
                if (child.namespaceURI === MARKUP_COMPATIBILITY_NS && child.localName === 'AlternateContent') {
                    const branch = this.alternateContentBranch(child);
                    if (branch) walk(branch);
                } else if (child.namespaceURI !== WORD_NS) {
                    continue;
                } else if (!PARAGRAPH_CONTENT_ELEMENTS.includes(child.localName)) {
                    found.push(child);
                } else if (child.localName === 'r') {
                    const content = runContent(child);
                    const unknown = content.filter(el => !RUN_CONTENT_ELEMENTS.includes(el.localName));
                    // Whether the run is hidden is resolved only for a run that has something to report
                    if (unknown.length > 0 && !this.parseRunFormatting(child, paragraphRun).hidden) {
                        found.push(...unknown);
                    }
                    for (const ruby of content.filter(el => el.localName === 'ruby')) {
                        const base = childElement(ruby, 'rubyBase');
                        if (base) walk(base);
                    }
                } else if (PARAGRAPH_WRAPPER_ELEMENTS.includes(child.localName)) {
                    walk(child);
                }
            }
        };
        walk(para);
        return found;
    }

    /**
     * The block-level elements of a body, cell, text box, header, footer or note the converter
     * doesn't recognise (see BLOCK_CONTENT_ELEMENTS)
     * @param {Array<Element>} blocks - Its children (see contentChildren)
     * @returns {Array<Element>}
     */
    unrecognizedBlocks(blocks) {
        return blocks.filter(block => !BLOCK_CONTENT_ELEMENTS.includes(block.localName));
    }

    /**
     * The unrecognizedContent examples (`w:pgNum`) of elements found not to be recognised, leaving
     * out each one inside an element already reported (a text box in it, say), and recording them
     * @param {Array<Element>} elements - See unrecognizedInline and unrecognizedBlocks
     * @returns {Array<string>}
     */
    unrecognizedExamples(elements) {
        const inReported = element => {
            for (let el = element.parentElement; el; el = el.parentElement) {
                if (this.unrecognizedElements.has(el)) return true;
            }
            return false;
        };
        const fresh = elements.filter(element => !inReported(element));
        for (const element of fresh) this.unrecognizedElements.add(element);
        return fresh.map(element => `w:${element.localName}`);
    }

    /**
     * Pick the one branch of mc:AlternateContent to read: the first mc:Choice whose
     * required namespaces this parser understands, else mc:Fallback, which is also read when
     * the choice is only ink Word stores a picture of there (see isInkOnly). Reading both
     * would duplicate content.
     * @param {Element} alternateContent - The mc:AlternateContent element
     * @returns {Element|null} The branch to read
     */
    alternateContentBranch(alternateContent) {
        return alternateContentBranch(alternateContent);
    }

    /**
     * Whether an element is outside mc:AlternateContent, or only in branches that
     * alternateContentBranch picks to read
     * @param {Element} element - An element of a parsed part
     * @returns {boolean}
     */
    isInReadBranch(element) {
        for (let el = element.parentElement; el; el = el.parentElement) {
            if (el.namespaceURI === MARKUP_COMPATIBILITY_NS && (el.localName === 'Choice' || el.localName === 'Fallback') &&
                el.parentElement && this.alternateContentBranch(el.parentElement) !== el) {
                return false;
            }
        }
        return true;
    }

    /**
     * Find the text box contents (w:txbxContent) anchored in an element, once each.
     * Only one branch of mc:AlternateContent is read, and text boxes nested in
     * another text box are left for that text box's own parse.
     * @param {Element} element - Element to search (usually a run)
     * @param {Array<Element>} [found] - Accumulator
     * @returns {Array<Element>} w:txbxContent elements in document order
     */
    findTextBoxes(element, found = []) {
        for (const child of element.children) {
            if (child.namespaceURI === WORD_NS && child.localName === 'txbxContent') {
                found.push(child);
            } else if (child.namespaceURI === MARKUP_COMPATIBILITY_NS && child.localName === 'AlternateContent') {
                const branch = this.alternateContentBranch(child);
                if (branch) this.findTextBoxes(branch, found);
            } else {
                this.findTextBoxes(child, found);
            }
        }

        return found;
    }

    /**
     * Parse a paragraph element
     * @param {Element} para - The paragraph element
     * @param {Array<Element>} [runs] - The paragraph's runs, if already collected
     * @param {boolean} [inCell] - Whether the paragraph ends up in a table cell
     * @returns {Object} Parsed paragraph
     */
    parseParagraph(para, runs = this.paragraphRuns(para), inCell = false) {
        const paragraph = {
            type: 'paragraph',
            alignment: 'left',
            runs: [],
            numbering: null
        };

        // Alignment, indents and spacing: document defaults, in a table cell the table style's
        // paragraph properties (see tableParagraphLayer), the paragraph style chain, then the
        // paragraph's own w:pPr
        const pPr = childElement(para, 'pPr');
        const style = this.paragraphStyle(pPr);
        const own = this.readParagraphProperties(pPr);
        const table = this.tableParagraph;
        Object.assign(paragraph, this.styles.defaults.paragraph, table, style.paragraph, own);
        paragraph.lineSpacing = this.lineSpacing(paragraph);

        // A side with HTML auto spacing takes Word's automatic space in place of its w:before or
        // w:after; it is settled against the neighbouring paragraphs with contextual spacing (see
        // applyAutoSpacing)
        const auto = { before: paragraph.autoBefore === true, after: paragraph.autoAfter === true };
        const autoSpace = this.htmlAutoSpacing ? HTML_AUTO_SPACE : FIXED_AUTO_SPACE;
        if (auto.before) paragraph.spaceBefore = autoSpace.before;
        if (auto.after) paragraph.spaceAfter = autoSpace.after;
        if (auto.before || auto.after) this.autoSpacing.set(paragraph, auto);
        delete paragraph.autoBefore;
        delete paragraph.autoAfter;

        // Contextual spacing is settled against the neighbouring paragraphs once the sequence the
        // paragraph is in has been parsed (see applyContextualSpacing)
        this.contextualSpacing.set(paragraph, { style: this.paragraphStyleId(pPr), on: paragraph.contextualSpacing === true });
        delete paragraph.contextualSpacing;

        // The outline level only locates findings (see headingKind); it isn’t written. Page break
        // before is written as a page break ahead of a body paragraph (see bodyPageBreakBefore).
        // Borders and shading can't be written; they are reported below.
        delete paragraph.outlineLevel;
        delete paragraph.pageBreakBefore;
        delete paragraph.borderEdges;
        delete paragraph.shading;
        // A frame isn't positioned: a drop cap is joined to the paragraph after it (see
        // parseParagraphAt), and a text frame is written in reading order and reported below
        const frame = paragraph.frame;
        delete paragraph.frame;

        // Tab stops: each layer adds to or clears the stops of the layers under it
        delete paragraph.tabs;
        const tabOperations = [this.styles.defaults.paragraph, table, style.paragraph, own].flatMap(layer => layer.tabs || []);
        const tabStops = this.resolveTabStops(tabOperations);
        if (tabStops.length > 0) paragraph.tabStops = tabStops;

        // Numbering: the paragraph style chain, then the paragraph's own w:numPr, each value
        // on its own. numId 0 switches numbering off, and a missing w:ilvl means level 0.
        // A numId with no w:num in a readable numbering part, or with no numbering part at all,
        // names no list: Word and LibreOffice draw no marker, so the paragraph isn't a list item.
        const ownNumPr = this.readNumberingProperties(pPr);
        const { numId, level = 0 } = { ...style.numPr, ...ownNumPr };
        const list = numId !== undefined ? this.numbering[numId] : undefined;
        if (numId !== undefined && numId !== '0' && (list !== undefined || this.numberingUnreadable)) {
            paragraph.numbering = { level, numId };
            this.listItems.set(paragraph, { numId, direct: ownNumPr.numId !== undefined });
            // The list definition, if numbering.xml has one for this level
            const definition = (list || {})[level];
            if (definition) {
                // A level without w:numFmt is decimal
                paragraph.numbering.format = definition.format || 'decimal';
                paragraph.numbering.lvlText = definition.lvlText || '';
                for (const key of ['bullet', 'picture', 'start']) {
                    if (definition[key] !== undefined) paragraph.numbering[key] = definition[key];
                }
            }
        }

        const inMargin = this.clampMarginIndents(paragraph);
        this.hangingIndent(paragraph);

        // The paragraph mark's font and size, which set an empty paragraph's height: resolved as a
        // run's are, with the mark's own w:pPr/w:rPr (a w:rStyle in it included) as the run's w:rPr.
        // A symbol font is replaced as a run's is (see parseRun), so no content is written in it.
        const mark = this.parseRunFormatting(pPr || para, style.run);
        const markFont = isSymbolFont(mark.fontFamily) ? this.textFontFamily(pPr || para, style.run) : mark.fontFamily;
        paragraph.markRun = { fontFamily: markFont, fontSize: mark.fontSize };

        // Get runs (text with formatting). Hidden runs add nothing; their text is collected for the finding.
        const fieldsFrom = this.bodyFields.length;
        const hidden = { found: false, text: '' };
        const lost = { doubleStrike: false, underlineStyle: false, characterSpacing: false, characterBorder: false, textEffects: false };
        for (const run of runs) {
            paragraph.runs.push(...this.parseRun(run, style.run, hidden, lost));
        }
        if (hidden.found) this.addFinding('hiddenText', shortExample(hidden.text));

        // Content controls still showing their placeholder text, written as Word shows it (see
        // meetPlaceholders), in a paragraph that is converted: not one Word's Accept All removes
        const removed = paragraphMarkDeleted(para) && nothingLeft(paragraph.runs);
        if (!removed) this.meetPlaceholders(para);

        // Where the list paragraph is, for its list group (see assignListGroups)
        if (paragraph.numbering) {
            this.listPlaces.set(paragraph.numbering, { location: copyLocation(this.location), discarded: this.inDiscardedCell });
        }

        // Simple fields, reported once the body is parsed if Word recalculates them (see reportBodyFields);
        // complex ones are met at their begin (see parseRun)
        for (const element of this.simpleFields(para)) this.meetBodyField(element);
        this.meetParagraphFields(fieldsFrom, paragraph);

        // A column break written as a page break (see parseRun) ends the page only in the body and its
        // table cells: in a header, footer, text box or frame it stays a line break, as it was before
        const pageOfItsOwn = !frame && para.ownerDocument === this.document && !this.isInTextBox(para, null);
        for (const item of paragraph.runs) {
            if (!item.columnBreak) continue;
            if (!pageOfItsOwn) item.type = 'break';
            delete item.columnBreak;
        }

        // Links whose address the text doesn't show: the UDF has no links, so the address is lost.
        // A header's or footer's links resolve through that part's relationships.
        for (const example of this.unshownLinkAddresses(para, runs, style.run, this.partRelationships || this.relationships)) {
            this.addFinding('hyperlinks', example);
        }

        // Unaccepted changes: the paragraph is converted as if they were accepted
        if (this.hasRevisions(para)) this.addFinding('trackedChanges', shortExample(paragraphText(paragraph)));

        // Subscript text, written on the baseline (see parseRun)
        if (paragraph.runs.some(run => run.subscript && run.text.trim() !== '')) this.addFinding('subscript', shortExample(paragraphText(paragraph)));

        // Double-struck text, written with a single strikethrough (see parseRun)
        if (lost.doubleStrike) this.addFinding('doubleStrikethrough', shortExample(paragraphText(paragraph)));

        // Underline styles other than single, written as a single underline (see parseRun)
        if (lost.underlineStyle) this.addFinding('underlineStyles', shortExample(paragraphText(paragraph)));

        // Character spacing, baseline position and scale, which aren't written (see parseRun). Word
        // lowers a drop cap's letter (w:position) to sit it on the lines it spans; the dropCaps note covers it.
        if (lost.characterSpacing && frame !== 'dropCap') {
            this.addFinding('characterSpacing', shortExample(paragraphText(paragraph)));
        }

        // Character borders, text effects and emphasis marks, which aren't written (see parseRun)
        if (lost.characterBorder) this.addFinding('characterBorders', shortExample(paragraphText(paragraph)));
        if (lost.textEffects) this.addFinding('textEffects', shortExample(paragraphText(paragraph)));

        // Positional tabs are placed once the paragraph is known as written, joins included (see
        // settlePositionalTabs): only where the text width is the line's, not in a table cell or text box
        let positional = null;
        if (paragraph.runs.some(item => item.type === 'tab' && item.positional)) {
            positional = {
                location: copyLocation(this.location),
                measurable: !this.isInTextBox(para, null) && !inTableCell(para),
                report: false,
                lostTabStops: false
            };
            this.positionalTabPlaces.set(paragraph, positional);
        }

        // Line heights, tab stops, borders and shading the conversion loses, with the paragraph's text as
        // the hint. A paragraph the generator doesn't write as one has no line height, stops, borders or shading to lose.
        // Nor does a drop cap: Word sizes its paragraph to the lines it spans (an exact line height), and
        // the dropCaps note covers it, joined to the paragraph after it or not (see parseParagraphAt).
        if (frame !== 'dropCap' && paragraphIsWritten(paragraph, inCell)) {
            // A list marker the UDF list attributes approximate (see listMarkerApproximated), or a list
            // item written by the numId guess: its list's abstract numbering, list style link or level
            // isn't defined, or the numbering part couldn't be read (see parseNumbering). A number its
            // list group puts out of step is reported with the groups (see assignListGroups).
            const numbering = paragraph.numbering;
            if (numbering && listMarkerReported(numbering)) {
                this.addFinding('listMarkers', shortExample(paragraphText(paragraph)));
            }
            if (this.hasParagraphBorder(style.paragraph, own, table)) {
                this.addFinding('paragraphBorders', shortExample(paragraphText(paragraph)));
            }
            if (this.hasParagraphShading(style.paragraph, own, table)) {
                this.addFinding('paragraphShading', shortExample(paragraphText(paragraph)));
            }
            if (frame === 'frame') this.addFinding('textFrames', shortExample(paragraphText(paragraph)));
            if (LOST_LINE_RULES.includes(paragraph.lineRule)) {
                this.addFinding('lineSpacing', shortExample(paragraphText(paragraph)));
            }
            // A paragraph holding a positional tab reports its stops once they are settled (see settlePositionalTabs)
            if (positional) {
                positional.report = true;
                positional.lostTabStops = this.hasLostTabStops(tabOperations);
            } else if (this.hasLostTabStops(tabOperations)) {
                this.addFinding('tabStops', shortExample(paragraphText(paragraph)));
            }
            // Reported once the paragraph is known to keep its own layout: Accept All may remove it,
            // or a hidden mark before it join it to a paragraph whose layout is written (see reportMarginIndents)
            if (inMargin && !this.inDiscardedCell) {
                this.marginIndentNotes.set(paragraph, copyLocation(this.location));
            }
        }

        return paragraph;
    }

    /**
     * Give each list paragraph written with its marker its list group (ListId), in the order the
     * paragraphs are written: the header's, the footer's, then the body's, table cells and text
     * boxes included. Paragraphs that write no marker count nothing (a restart in them restarts
     * nothing): a level without a number (numFmt none), a body paragraph written as only its page
     * breaks, a paragraph in a cell a vertical merge writes empty, and the paragraphs a hidden
     * paragraph mark joins to the one before, whose numbering is written instead. Word's Accept All
     * removals are already left out. The header and the footer each count on their own, as
     * LibreOffice numbers them. A number the group puts out of step (see listGroup) is reported as
     * listMarkers, unless the paragraph's marker is reported already.
     * @param {{header: Array<Object>|null, footer: Array<Object>|null}} headersFooters - Their paragraphs
     * @param {Array<Object>} elements - The body's blocks
     */
    assignListGroups(headersFooters, elements) {
        const visit = (paragraph, inCell, groups) => {
            const numbering = paragraph.numbering;
            if (!numbering || numbering.format === 'none') return;
            const place = this.listPlaces.get(numbering) || { location: { kind: 'document' }, discarded: false };
            if (place.discarded || !paragraphIsWritten(paragraph, inCell)) return;
            const { listId, outOfStep } = this.listGroup(numbering, groups);
            numbering.listId = listId;
            if (outOfStep && !listMarkerReported(numbering)) {
                this.addFinding('listMarkers', shortExample(paragraphText(paragraph)), place.location);
            }
        };
        const walk = (blocks, inCell, groups) => {
            for (const block of blocks) {
                if (block.type === 'paragraph') visit(block, inCell, groups);
                if (block.type !== 'table') continue;
                for (const row of block.rows) {
                    for (const cell of row.cells) walk(cell.blocks || cell.paragraphs, true, groups);
                }
            }
        };
        for (const kind of ['header', 'footer']) {
            if (headersFooters[kind]) walk(headersFooters[kind], false, emptyListGroups());
        }
        walk(elements, false, emptyListGroups());
    }

    /**
     * The list group (ListId) of a list paragraph written with its marker. Word and LibreOffice keep
     * one count for all the lists (w:num) of an abstract numbering, so a list that uses the abstract
     * numbering of an earlier one continues its numbers. Each count is one group. A list that
     * restarts level 0 (a w:lvlOverride with w:startOverride or w:lvl) starts a new group at its
     * first paragraph, which the later paragraphs of every list of its count continue. A paragraph
     * at a level its list doesn't define (the numId guess) counts on its own, with the other such
     * paragraphs of its list. A group's id is the numId of its first paragraph, unless an earlier
     * group of the document has it; then it is a new number. So no two groups share an id, and a
     * list with its own abstract numbering keeps its numId as before.
     * A ListId is one count starting at 1, so a numbered level is out of step when its count
     * starts elsewhere: a level that starts at a number other than 1, or a restart only at a deeper
     * level while the group's count at that level is running (Word restarts it, the UDF group goes
     * on). Its paragraphs at that level are out of step until a shallower item restarts the level
     * in Word and in the UDF alike.
     * @param {{numId: string, level: number, format?: string, start?: number}} numbering - The paragraph's numbering
     * @param {{current: Map, met: Set}} groups - The groups of the part being written (see emptyListGroups)
     * @returns {{listId: string, outOfStep: boolean}}
     */
    listGroup({ numId, level, format, start }, groups) {
        const known = format !== undefined ? this.listCounters.get(numId) : undefined;
        const { counter, restarts } = known || { counter: `list:${numId}`, restarts: new Set() };
        const met = key => {
            const first = !groups.met.has(key);
            groups.met.add(key);
            return first;
        };
        const first = met(`${counter} ${numId}`);
        const firstAtLevel = met(`${counter} ${numId} ${level}`);
        let group = groups.current.get(counter);
        if (!group || (first && restarts.has(0))) {
            group = { id: this.newListId(numId), running: new Set(), outOfStep: new Set() };
            groups.current.set(counter, group);
        }

        // An item restarts the counts of the levels below it, in Word and in the UDF
        for (const set of [group.running, group.outOfStep]) {
            for (const deeper of [...set]) if (deeper > level) set.delete(deeper);
        }
        const numbered = format !== undefined && format !== 'bullet';
        if (numbered) {
            const begins = !group.running.has(level);
            const restarted = level > 0 && restarts.has(level) && firstAtLevel && !begins;
            if ((begins && start !== undefined && start !== 1) || restarted) group.outOfStep.add(level);
        }
        group.running.add(level);
        return { listId: group.id, outOfStep: numbered && group.outOfStep.has(level) };
    }

    /**
     * A ListId no group of the document has: the list's numId if it is free, else a new number
     * @param {string} numId - The w:numId of the group's first paragraph
     * @returns {string}
     */
    newListId(numId) {
        let id = numId;
        while (this.usedListIds.has(id)) id = String(this.nextListId++);
        this.usedListIds.add(id);
        return id;
    }

    /**
     * Bring a paragraph Word pulls into the page margin (a negative left or right indent, which
     * dragging the ruler's indent markers past the margin gives) back to the margin: a negative
     * side indent becomes 0. The format's indents aren't negative, and how the UYAP editor would
     * draw a negative paragraph inset is unverified. Where the left indent was negative, the first
     * line keeps its place from the margin when that is at or right of it, and starts at the margin
     * otherwise: with L the left indent and F the first-line indent, it is written at max(L + F, 0),
     * summed in twips before rounding (w:left="-567" w:firstLine="1134" starts 567 twips, 28 pt, in).
     * Tab stops are measured from the margin, so they stay where they are. Indents are whole points
     * (see twipsToPoints): a side that rounds to 0 points is written as 0 and gives no note, though
     * a left one still places the first line from its exact twips.
     * Run before hangingIndent, which then sees no negative left indent. The exact twips
     * readParagraphProperties keeps for this (leftIndentTwips, firstLineIndentTwips) are removed.
     * @param {Object} paragraph - The parsed paragraph or note layout, its indents resolved
     * @returns {boolean} Whether a side indent was moved by a whole point or more (marginIndents)
     */
    clampMarginIndents(paragraph) {
        const { leftIndentTwips, firstLineIndentTwips } = paragraph;
        delete paragraph.leftIndentTwips;
        delete paragraph.firstLineIndentTwips;
        let moved = false;
        const left = paragraph.leftIndent || 0;
        const leftTwips = Number.isFinite(leftIndentTwips) ? leftIndentTwips : left * 20;
        if (leftTwips < 0) {
            const twips = leftTwips + (Number.isFinite(firstLineIndentTwips) ? firstLineIndentTwips : (paragraph.firstLineIndent || 0) * 20);
            paragraph.firstLineIndent = Math.max(this.twipsToPoints(twips), 0);
            paragraph.leftIndent = 0;
            // One that rounds to 0 points moved nothing worth a note
            moved = left < 0;
        }
        const right = paragraph.rightIndent || 0;
        if (right < 0) {
            paragraph.rightIndent = 0;
            moved = true;
        }
        return moved;
    }

    /**
     * Settle a paragraph's hanging indent (a negative firstLineIndent, see readParagraphProperties).
     * A list paragraph keeps no first-line indent, as before: its ListLevel drives the editor's
     * list indentation, and how that combines with a negative FirstLineIndent is unverified.
     * Any other paragraph keeps it, clamped so that the first line starts no further left than
     * the margin, and gets the tab stop Word implies at the left indent: a left stop without a
     * leader, unless one of its own stops lies past the first line's start and up to the left indent.
     * List paragraphs are those with numbering whose level is a list (format other than none).
     * @param {Object} paragraph - The parsed paragraph, with its numbering and tabStops resolved
     */
    hangingIndent(paragraph) {
        if (!(paragraph.firstLineIndent < 0)) return;
        const numbering = paragraph.numbering;
        if (numbering && numbering.format !== 'none') {
            paragraph.firstLineIndent = 0;
            return;
        }

        const leftIndent = Math.max(paragraph.leftIndent || 0, 0);
        paragraph.firstLineIndent = Math.max(paragraph.firstLineIndent, -leftIndent) || 0;
        if (paragraph.firstLineIndent === 0) return;

        // Indents are whole points (see twipsToPoints), so a stop is compared at the point it rounds to:
        // the w:pos="2268" stop of a w:left="2268" paragraph (113.4 against 113) is at the left indent
        const firstLineStart = leftIndent + paragraph.firstLineIndent;
        const stops = paragraph.tabStops || [];
        const between = stop => Math.round(stop.position) > firstLineStart && Math.round(stop.position) <= leftIndent;
        if (stops.some(between)) return;
        // implied: the generator's default stops (UdfGenerator.withDefaultTabStops) treat it as Word's stop
        // at the unrounded left indent
        paragraph.tabStops = [...stops, { position: leftIndent, alignment: 0, leader: 0, implied: true }]
            .sort((a, b) => a.position - b.position);
    }

    /**
     * The links a paragraph shows whose address its text doesn't show (see linkShowsAddress), as
     * hyperlinks examples: a w:hyperlink whose r:id names an external relationship of the part it is
     * in, and a HYPERLINK field, complex (w:fldChar begin, its w:instrText, separate, the result, end)
     * or simple (w:fldSimple), a field nested in another field's result included. A link's text is
     * what its runs show, symbols included (see symbolText): hidden runs and content in a field's
     * instruction (see inFieldInstruction) add nothing, and deleted and moved-away runs aren't among the
     * runs (see paragraphRuns). Internal links (w:anchor only, HYPERLINK \l), links with no text and a
     * w:hyperlink whose relationship is missing aren't listed. Only reads: nothing is recorded.
     * @param {Element} para - The w:p element
     * @param {Array<Element>} runs - Its runs (see paragraphRuns)
     * @param {Object} styleRun - Run properties from the paragraph's style (see resolveStyle)
     * @param {Object} relationships - The relationships of the part the paragraph is in (see readRelationships)
     * @returns {Array<string>} One example per link, in the order the links start: the link's text,
     *   then → and its address without the scheme, e.g. Yargıtay kararı → example.org/karar
     */
    unshownLinkAddresses(para, runs, styleRun, relationships) {
        const links = [];
        const newLink = address => {
            const link = { address, text: '' };
            links.push(link);
            return link;
        };
        // The link of each w:hyperlink and w:fldSimple met, null for one that isn't an external link
        const wrapperLinks = new Map();
        const wrapperLink = element => {
            if (!wrapperLinks.has(element)) {
                let address = '';
                if (element.localName === 'hyperlink') {
                    const id = element.getAttributeNS(RELATIONSHIPS_NS, 'id');
                    const relationship = id && Object.prototype.hasOwnProperty.call(relationships, id) ? relationships[id] : null;
                    // An external target has no part name (see readRelationships)
                    if (relationship && relationship.target && relationship.path === null) address = relationship.target.trim();
                } else {
                    address = hyperlinkFieldAddress(element.getAttribute('w:instr') || '');
                }
                wrapperLinks.set(element, address ? newLink(address) : null);
            }
            return wrapperLinks.get(element);
        };
        // The complex fields open at this point, outermost first
        const fields = [];

        // Each run's links and formatting
        const runLinks = new Map();
        const linksOf = run => {
            if (!runLinks.has(run)) {
                // The links of the w:hyperlink and w:fldSimple elements around the run, outermost first
                const around = [];
                for (let element = run.parentElement; element && element !== para; element = element.parentElement) {
                    if (element.namespaceURI === WORD_NS && (element.localName === 'hyperlink' || element.localName === 'fldSimple')) {
                        around.unshift(element);
                    }
                }
                const formatting = this.parseRunFormatting(run, styleRun);
                runLinks.set(run, { wrappers: around.map(wrapperLink).filter(Boolean), hidden: formatting.hidden, formatting });
            }
            return runLinks.get(run);
        };

        for (const outerRun of runs) {
            // A phonetic guide's base text is read where the guide stands (see runContent)
            for (const { run, child } of this.runContent(outerRun)) {
                const { wrappers, hidden, formatting } = linksOf(run);
                const field = fields[fields.length - 1];
                if (child.localName === 'fldChar') {
                    const type = child.getAttribute('w:fldCharType');
                    if (type === 'begin') {
                        fields.push({ instruction: '', inResult: false, link: null });
                    } else if (type === 'separate' && field && !field.inResult) {
                        field.inResult = true;
                        const address = hyperlinkFieldAddress(field.instruction);
                        if (address) field.link = newLink(address);
                    } else if (type === 'end') {
                        fields.pop();
                    }
                } else if (child.localName === 'instrText') {
                    if (field && !field.inResult) field.instruction += child.textContent || '';
                } else if (!hidden && (LINK_TEXT_ELEMENTS.includes(child.localName) || NOTE_WHITESPACE_ELEMENTS.includes(child.localName)) &&
                    !inFieldInstruction(child)) {
                    // The text parseRun writes: a symbol as its Unicode text, a non-breaking hyphen as a hyphen
                    const text = child.localName === 't' ? shownRunText(wordText(child), formatting)
                        : child.localName === 'sym' ? symbolText(child, formatting.fontFamily).text
                            : child.localName === 'noBreakHyphen' ? '-' : ' ';
                    for (const link of wrappers) link.text += text;
                    // A field's result shows the results of the fields nested in it
                    for (const open of fields) {
                        if (open.link) open.link.text += text;
                    }
                }
            }
        }

        return links
            .filter(({ text, address }) => text.trim() !== '' && !linkShowsAddress(text, address))
            .map(({ text, address }) => shortExample(`${text.trim()} → ${address.replace(LINK_SCHEME, '')}`));
    }

    /**
     * The content of a run in reading order, with the run each element is in: the run's own child
     * elements, with a phonetic guide (w:ruby) replaced by the content of its base text's runs
     * (w:rubyBase), where Word shows it. A run inside a phonetic guide's base text has none of its
     * own: it is read where the guide stands. Only Word elements are listed; an equation has none.
     * @param {Element} run - A run (see paragraphRuns)
     * @param {boolean} [inRuby] - Whether the run is read where its phonetic guide stands
     * @returns {Array<{run: Element, child: Element}>}
     */
    runContent(run, inRuby = false) {
        if (run.namespaceURI !== WORD_NS || (!inRuby && isInWordElement(run, null, 'rubyBase'))) return [];
        return childElements(run).flatMap(child => {
            if (child.localName !== 'ruby') return [{ run, child }];
            const base = childElement(child, 'rubyBase');
            return (base ? this.paragraphRuns(base) : []).flatMap(baseRun => this.runContent(baseRun, true));
        });
    }

    /**
     * The phoneticGuides example of a phonetic guide (w:ruby, Home > Phonetic Guide): its base text
     * (w:rubyBase), which is written where the guide stands (see paragraphRuns), then an arrow and
     * its guide text (w:rt), which isn't written, e.g. "漢 → かん". The base text is what its runs
     * show: hidden runs add nothing, and deleted and moved-away runs aren't among them.
     * @param {Element} ruby - The w:ruby element
     * @param {Object} paragraphRun - Run properties from the paragraph's style (see resolveStyle)
     * @returns {string|null} null when the base text shows nothing, as the guide isn't shown either
     */
    phoneticGuideExample(ruby, paragraphRun) {
        const text = (container, shownOnly) => (container ? this.paragraphRuns(container) : [])
            .filter(run => run.namespaceURI === WORD_NS)
            .map(run => {
                const formatting = this.parseRunFormatting(run, paragraphRun);
                if (shownOnly && formatting.hidden) return '';
                return Array.from(run.children).map(child => child.namespaceURI !== WORD_NS ? ''
                    : child.localName === 't' ? shownRunText(wordText(child), formatting)
                        : child.localName === 'sym' ? symbolText(child, formatting.fontFamily).text
                            : child.localName === 'noBreakHyphen' ? '-' : '').join('');
            })
            .join('');
        const base = text(childElement(ruby, 'rubyBase'), true).trim();
        if (base === '') return null;
        const guide = text(childElement(ruby, 'rt'), false).trim();
        return guide ? `${shortExample(base)} → ${shortExample(guide)}` : shortExample(base);
    }

    /**
     * The simple fields (w:fldSimple) of a paragraph, in document order, without those in a text box
     * anchored in it
     * @param {Element} para - The w:p element
     * @returns {Array<Element>}
     */
    simpleFields(para) {
        return Array.from(para.getElementsByTagNameNS(WORD_NS, 'fldSimple')).filter(element => !isInWordElement(element, para, 'p'));
    }

    /**
     * The content controls (w:sdt) still showing their placeholder text (w:sdtPr/w:showingPlcHdr, not
     * switched off) that a paragraph is in or holds, each with the text it shows in this paragraph:
     * the block ones around it (around paragraphs, a table, a row or a cell), the whole paragraph's
     * text, outermost first; then the inline ones in it, the text of their runs. A run's visibility
     * resolves as parseRun's does, through the paragraph's style and the table formatting now in force
     * (this.tableRun), so call it while the paragraph is parsed. Controls in a text box anchored in the
     * paragraph, deleted or moved away, or in a branch of mc:AlternateContent that isn't read are left
     * out: a text box's paragraphs give their own.
     * @param {Element} para - The w:p element
     * @returns {Array<{sdt: Element, text: string}>} text is trimmed, and may be empty
     */
    placeholderTexts(para) {
        const showing = sdt => {
            const flag = childElement(childElement(sdt, 'sdtPr') || sdt, 'showingPlcHdr');
            return Boolean(flag) && this.isOn(flag);
        };
        const styleRun = this.paragraphStyle(childElement(para, 'pPr')).run;
        // What a run writes, in order: its text, symbols, tabs and phonetic guides' base text where they
        // stand, or an equation's linear text; a hidden run writes only the base text of its guides that show
        const runText = run => {
            if (run.namespaceURI === MATH_NS) return this.equationText(run, styleRun);
            const formatting = this.parseRunFormatting(run, styleRun);
            return Array.from(run.children).map(child => child.namespaceURI !== WORD_NS ? ''
                : child.localName === 'ruby' ? rubyText(child)
                    : formatting.hidden ? ''
                        : child.localName === 't' ? shownRunText(wordText(child), formatting)
                            : child.localName === 'sym' ? symbolText(child, formatting.fontFamily).text
                                : child.localName === 'noBreakHyphen' ? '-'
                                    : child.localName === 'tab' || child.localName === 'ptab' ? ' ' : '').join('');
        };
        const rubyText = ruby => {
            const base = childElement(ruby, 'rubyBase');
            return base ? this.paragraphRuns(base).filter(run => !isInWordElement(run, base, 'rubyBase'))
                .map(runText).join('') : '';
        };
        // A phonetic guide's base text runs are read where the guide stands (see paragraphRuns)
        const shownText = container => this.paragraphRuns(container)
            .filter(run => !isInWordElement(run, container, 'rubyBase'))
            .map(runText)
            .join('')
            .trim();

        const found = [];
        // Block controls around the paragraph; a text box is a story of its own
        let paragraphText = null;
        for (let el = para.parentElement; el; el = el.parentElement) {
            if (el.namespaceURI !== WORD_NS) continue;
            if (el.localName === 'txbxContent') break;
            if (el.localName === 'sdt' && showing(el)) {
                if (paragraphText === null) paragraphText = shownText(para);
                found.unshift({ sdt: el, text: paragraphText });
            }
        }
        for (const sdt of para.getElementsByTagNameNS(WORD_NS, 'sdt')) {
            if (!showing(sdt) || isInWordElement(sdt, para, 'txbxContent') ||
                DELETED_RUN_WRAPPERS.some(name => isInWordElement(sdt, para, name)) || !this.isInReadBranch(sdt)) {
                continue;
            }
            const content = childElement(sdt, 'sdtContent');
            found.push({ sdt, text: content ? shownText(content) : '' });
        }
        return found;
    }

    /**
     * Note the content controls showing their placeholder text in a paragraph being parsed in the
     * body, a table cell, a text box or the converted header or footer (see placeholderTexts), for
     * reportPlaceholders: where each was first met (this.location), so a control spanning paragraphs,
     * a table, a row or a cell is located at its first paragraph that is converted, and the text it
     * shows. Nothing is noted in a cell the generator writes empty, nor in a note's paragraphs, whose
     * findings noteText records.
     * @param {Element} para - The w:p element
     */
    meetPlaceholders(para) {
        if (this.inDiscardedCell || this.parsingNote) return;
        for (const { sdt, text } of this.placeholderTexts(para)) {
            if (!this.placeholders.has(sdt)) this.placeholders.set(sdt, { location: copyLocation(this.location), texts: [] });
            if (text) this.placeholders.get(sdt).texts.push(text);
        }
    }

    /**
     * Report each content control met showing its placeholder text (placeholderText, see
     * meetPlaceholders) once, where it was first met, with the text it shows as the example. The
     * placeholder is written as Word shows it; only the note is added. A control whose converted
     * paragraphs show none of its text isn't reported.
     */
    reportPlaceholders() {
        for (const { location, texts } of this.placeholders.values()) {
            const example = shortExample(texts.join(' '));
            if (example) this.addFinding('placeholderText', example, location);
        }
        this.placeholders = new Map();
    }

    /**
     * Note a field met in the body, a table cell or a text box, where it is (this.location), for
     * reportBodyFields. Nothing is noted in a cell the generator writes empty, nor in a note's
     * paragraphs, whose findings noteText records.
     * @param {Element} element - The field's w:fldChar begin, or its w:fldSimple
     */
    meetBodyField(element) {
        if (this.inDiscardedCell || this.parsingNote || element.ownerDocument !== this.document) return;
        this.bodyFields.push({ element, location: copyLocation(this.location) });
    }

    /**
     * Report the body's fields where each was met (see partFields): those Word recalculates
     * (fieldResults), MACROBUTTON type-over prompts (placeholderText), mail-merge fields (mergeFields) and field numbering with no
     * stored number (fieldNumbering, with the text of the paragraph the field begins in as the
     * example, see meetParagraphFields). It waits for the whole body to be parsed, so whether a
     * field's result shows is decided by its runs as they were parsed, through the table style of
     * the cell holding them.
     */
    reportBodyFields() {
        const { recalculated, prompts, numbering, merge } = this.partFields(this.document);
        for (const { element, location, paragraphText: text = '' } of this.bodyFields) {
            if (recalculated.has(element)) this.addFinding('fieldResults', recalculated.get(element), location);
            if (prompts.has(element)) this.addFinding('placeholderText', prompts.get(element), location);
            if (merge.has(element)) this.addFinding('mergeFields', merge.get(element), location);
            if (numbering.has(element)) this.addFinding('fieldNumbering', text, location);
        }
        this.bodyFields = [];
    }

    /**
     * Give the body fields met in a paragraph just parsed (see meetBodyField), from the first one met
     * in it, the paragraph's text as the example a fieldNumbering finding takes. A text box anchored
     * in the paragraph is parsed after it, so its fields get their own paragraph's text.
     * @param {number} from - How many body fields had been met when the paragraph's parse began
     * @param {Object} paragraph - The parsed paragraph
     */
    meetParagraphFields(from, paragraph) {
        const fields = this.bodyFields.slice(from);
        if (fields.length === 0) return;
        const text = shortExample(paragraphText(paragraph));
        for (const field of fields) field.paragraphText = text;
    }

    /**
     * The fields of a part that Word recalculates and that are written as the result it last showed,
     * frozen (fieldResults): a complex field (w:fldChar begin, its instruction in one or more
     * w:instrText, separate, the result, end) or a simple one (w:fldSimple, its instruction in w:instr
     * and its result in its runs) whose instruction's first word, in any case, is one of
     * RECALCULATED_FIELDS. Not reported: a field whose result has content but none shown (all hidden
     * or deleted), a field nested in another reported field, which that field's note covers, and a
     * field nested in another field's instruction, which Word doesn't show (see inFieldInstruction);
     * content in an instruction is in no field's result.
     * Fields that are deleted or moved away, in a branch of mc:AlternateContent that isn't read, or
     * in a phonetic guide's guide text (w:rt) aren't fields here. A field that never ends is
     * reported as far as it goes.
     * All of a part's fields are worked out in one pass over it, the first time one is asked for: for
     * the main document once the body is parsed (see reportBodyFields), for a notes part as its notes are.
     * @param {Document} doc - A parsed XML part
     * @returns {Map<Element, string>} The example of each reported field, by its w:fldChar begin or
     *   its w:fldSimple: its code in capitals, then → and its shown result, e.g. "PAGE → 1",
     *   "DATE → 01.12.2026"; just the code when the result is empty
     */
    recalculatedFields(doc) {
        return this.partFields(doc).recalculated;
    }

    /**
     * Give a part's MACROBUTTON and GOTOBUTTON fields that store no result their display text as
     * one (see addDisplayFieldResults), noting the MACROBUTTON ones for placeholderText (see partFields)
     * @param {Document} doc - A parsed XML part, before anything else reads its fields
     */
    addDisplayFieldResults(doc) {
        for (const element of addDisplayFieldResults(doc)) this.promptFields.add(element);
    }

    /**
     * The reported fields of a part, worked out in one pass over it the first time one is asked for
     * (see findPartFields):
     * - recalculated: the fields Word recalculates (fieldResults, see recalculatedFields);
     * - prompts: the MACROBUTTON type-over prompts written as their display text (placeholderText,
     *   see addDisplayFieldResults), each with its shown text as the example; one whose text doesn't
     *   show (hidden) isn't one;
     * - numbering: the LISTNUM, AUTONUM, AUTONUMLGL and AUTONUMOUT fields (NUMBERING_FIELDS) with no
     *   shown result, whose numbers aren't in the file (fieldNumbering). One that shows a result keeps
     *   writing it, unreported, and one whose code is hidden hides its number too.
     * - merge: the mail-merge fields (MERGE_FIELDS), and the fields with one nested in their
     *   instruction, such as an IF choosing by a MERGEFIELD, which a merge's main document holds and
     *   whose result is a field name in «» or one previewed record's data (mergeFields), each with its
     *   example (see mergeFieldExample). Not reported, as in recalculated: one whose result has content
     *   but none shown, and one nested in another reported merge field's result.
     * Fields nested in another field's instruction aren't among any of them, nor are fields that are
     * deleted or moved away or in a branch of mc:AlternateContent that isn't read.
     * @param {Document} doc - A parsed XML part
     * @returns {{recalculated: Map<Element, string>, prompts: Map<Element, string>, numbering: Set<Element>,
     *   merge: Map<Element, string>}}
     *   By the field's w:fldChar begin or its w:fldSimple
     */
    partFields(doc) {
        if (!this.fieldsByPart.has(doc)) this.fieldsByPart.set(doc, this.findPartFields(doc));
        return this.fieldsByPart.get(doc);
    }

    /**
     * Work out the reported fields of a part (see partFields)
     * @param {Document} doc - A parsed XML part
     * @returns {{recalculated: Map<Element, string>, prompts: Map<Element, string>, numbering: Set<Element>,
     *   merge: Map<Element, string>}}
     */
    findPartFields(doc) {
        // Every field, in the order it begins, so a field comes before the fields nested in it
        const fields = [];
        // The fields open at this point in each story, innermost last: a text box (w:txbxContent) is a
        // story of its own, so a field in a text box anchored in another field's result isn't nested in it
        const stories = new Map();
        const openIn = story => {
            if (!stories.has(story)) stories.set(story, []);
            return stories.get(story);
        };
        const begin = (open, element, instruction, simple) => {
            // A field begun in another field's instruction isn't shown (see inFieldInstruction)
            const parent = open[open.length - 1] || null;
            const field = { element, instruction, simple, inResult: simple, parent, inParentInstruction: Boolean(parent) && !parent.inResult,
                text: '', content: false, shown: false, inInstruction: inFieldInstruction(element) };
            fields.push(field);
            open.push(field);
        };
        // Where an element is: where 'ignored' for one in a branch of mc:AlternateContent that isn't read
        // or in a guide text (w:rt), else 'deleted' for one in deleted or moved-away content, else 'kept';
        // and its story, the innermost text box holding it, or null
        const place = element => {
            let deleted = false;
            let story = null;
            for (let el = element.parentElement; el; el = el.parentElement) {
                if (el.namespaceURI === WORD_NS) {
                    if (DELETED_RUN_WRAPPERS.includes(el.localName)) deleted = true;
                    else if (el.localName === 'rt') return { where: 'ignored', story };
                    else if (el.localName === 'txbxContent' && story === null) story = el;
                } else if (el.namespaceURI === MARKUP_COMPATIBILITY_NS && (el.localName === 'Choice' || el.localName === 'Fallback') &&
                    el.parentElement && this.alternateContentBranch(el.parentElement) !== el) {
                    return { where: 'ignored', story };
                }
            }
            return { where: deleted ? 'deleted' : 'kept', story };
        };
        // Whether a result run is hidden: as parseRun found it, else resolved through its paragraph's style
        // and the whole-table run properties of the innermost table holding it, as a note's runs are (see noteTableRun)
        const runFormatting = new Map();
        const formattingOf = run => {
            if (!runFormatting.has(run)) {
                let para = run.parentElement;
                while (para && !(para.namespaceURI === WORD_NS && para.localName === 'p')) para = para.parentElement;
                let table = {};
                for (let el = para && para.parentElement; el; el = el.parentElement) {
                    if (el.namespaceURI !== WORD_NS) continue;
                    if (el.localName === 'txbxContent') break;
                    if (el.localName === 'tbl') {
                        table = this.tableRunLayer(childElement(el, 'tblPr'));
                        break;
                    }
                }
                const tableRun = this.tableRun;
                this.tableRun = table;
                try {
                    const styleRun = para ? this.paragraphStyle(childElement(para, 'pPr')).run : {};
                    runFormatting.set(run, this.parseRunFormatting(run, styleRun));
                } finally {
                    this.tableRun = tableRun;
                }
            }
            return runFormatting.get(run);
        };
        const hidden = run => this.runShown.has(run) ? !this.runShown.get(run) : formattingOf(run).hidden === true;

        for (const el of doc.getElementsByTagNameNS(WORD_NS, '*')) {
            // Simple fields, paragraphs, and a run's field characters, instructions and other content
            const run = el.parentElement;
            const inRun = Boolean(run) && run.namespaceURI === WORD_NS && run.localName === 'r';
            const name = el.localName;
            if (!(name === 'fldSimple' || name === 'p' ||
                (inRun && (name === 'fldChar' || name === 'instrText' || !NON_RESULT_ELEMENTS.includes(name))))) {
                continue;
            }
            const { where, story } = place(el);
            if (where === 'ignored') continue;
            const open = openIn(story);
            // A simple field ends with its element
            for (let i = open.length - 1; i >= 0; i--) {
                if (open[i].simple && !open[i].element.contains(el)) open.splice(i, 1);
            }
            const field = open[open.length - 1];
            if (el.localName === 'fldSimple') {
                if (where === 'kept') begin(open, el, el.getAttribute('w:instr') || '', true);
            } else if (el.localName === 'p') {
                // A result spanning paragraphs, such as a table of contents, keeps its lines apart
                for (const outer of open) {
                    if (outer.inResult) outer.text += ' ';
                }
            } else if (el.localName === 'fldChar') {
                if (where === 'deleted') continue;
                const type = el.getAttribute('w:fldCharType');
                if (type === 'begin') {
                    begin(open, el, '', false);
                } else if (type === 'separate' && field && !field.simple) {
                    field.inResult = true;
                } else if (type === 'end') {
                    // It ends the innermost complex field
                    for (let i = open.length - 1; i >= 0; i--) {
                        if (!open[i].simple) {
                            open.splice(i, 1);
                            break;
                        }
                    }
                }
            } else if (el.localName === 'instrText') {
                if (where === 'kept' && field && !field.simple && !field.inResult) field.instruction += el.textContent || '';
            } else if (open.some(outer => outer.inResult) && !inFieldInstruction(el)) {
                // Result content of every open field whose result it is in, a nested field's result
                // included; content in a field's instruction is in no result. Content in no field's
                // result counts for none, so its run's formatting isn't worked out
                const shown = where === 'kept' && !hidden(run);
                const text = !shown ? '' : el.localName === 't' ? shownRunText(wordText(el), formattingOf(run))
                    : el.localName === 'sym' ? symbolText(el, formattingOf(run).fontFamily).text
                        : el.localName === 'noBreakHyphen' ? '-' : NOTE_WHITESPACE_ELEMENTS.includes(el.localName) ? ' ' : '';
                for (const outer of open) {
                    if (!outer.inResult) continue;
                    outer.content = true;
                    if (shown) outer.shown = true;
                    outer.text += text;
                }
            }
        }

        const reported = new Map();
        const prompts = new Map();
        const numbering = new Set();
        const merge = new Map();
        // A formula's code is its = sign, as in { = { MERGEFIELD Tutar } * 1,18 }
        const codeOf = field => {
            const match = /^\s*(=|[A-Za-z]+)/.exec(field.instruction);
            return match ? match[1].toUpperCase() : '';
        };
        // The fields with a merge field in their instruction, at any depth, such as the IF of
        // { IF { MERGEFIELD Cinsiyet } = "E" "Sayın Bay" "Sayın Bayan" }, which shows one record's
        // choice. Only the instruction of a field that ends counts (see inFieldInstruction), so a
        // field that never ends (a damaged file) isn't reported for what a field in it shows. A text
        // box is a story of its own, so a merge field in a text box anchored in an instruction
        // doesn't make that field one; such a text box isn't written (see fieldInstructionContent).
        const mergeInInstruction = new Set();
        for (const field of fields) {
            if (!MERGE_FIELDS.includes(codeOf(field))) continue;
            for (let inner = field; inner.parent; inner = inner.parent) {
                if (inner.inParentInstruction && inner.inInstruction) mergeInInstruction.add(inner.parent);
            }
        }
        for (const field of fields) {
            const code = codeOf(field);
            if (field.inInstruction) continue;
            const result = shortExample(field.text);
            if (this.promptFields.has(field.element) && result) prompts.set(field.element, result);
            // A field whose code is hidden hides its number too: nothing is lost
            if (NUMBERING_FIELDS.includes(code) && !result && (field.simple || !hidden(field.element.parentElement))) {
                numbering.add(field.element);
            }
            if ((MERGE_FIELDS.includes(code) || mergeInInstruction.has(field)) && !(field.content && !field.shown)) {
                let nested = false;
                for (let outer = field.parent; outer && !nested; outer = outer.parent) nested = merge.has(outer.element);
                if (!nested) merge.set(field.element, mergeFieldExample(code, field.instruction, result));
            }
            if (!RECALCULATED_FIELDS.includes(code) || (field.content && !field.shown)) continue;
            let nested = false;
            for (let outer = field.parent; outer && !nested; outer = outer.parent) nested = reported.has(outer.element);
            if (nested) continue;
            reported.set(field.element, result ? `${code} → ${result}` : code);
        }
        return { recalculated: reported, prompts, numbering, merge };
    }

    /**
     * Whether a paragraph draws a border line (w:pBdr), which the UDF can't write: an edge whose
     * line style isn't nil or none, from the document defaults, the table style (in a cell), the
     * paragraph style chain or the paragraph's own w:pPr. Each edge inherits on its own, so an edge
     * set to none hides only that edge.
     * @param {Object} styleParagraph - The paragraph style's paragraph properties (see resolveStyle)
     * @param {Object} own - The paragraph's own properties (see readParagraphProperties)
     * @param {Object} [table] - The table style's paragraph properties (see tableParagraphLayer)
     * @returns {boolean}
     */
    hasParagraphBorder(styleParagraph, own, table = {}) {
        const edges = {
            ...this.styles.defaults.paragraph.borderEdges, ...table.borderEdges, ...styleParagraph.borderEdges, ...own.borderEdges
        };
        return Object.values(edges).some(Boolean);
    }

    /**
     * Whether a paragraph is shaded (w:shd in w:pPr), which the UDF can't write: the nearest of the
     * paragraph's own w:pPr, the paragraph style chain, the table style (in a cell) and the document
     * defaults that sets a shading draws a color (see shadingColor), so a later w:val="nil" or "auto"
     * fill clears an inherited one
     * @param {Object} styleParagraph - The paragraph style's paragraph properties (see resolveStyle)
     * @param {Object} own - The paragraph's own properties (see readParagraphProperties)
     * @param {Object} [table] - The table style's paragraph properties (see tableParagraphLayer)
     * @returns {boolean}
     */
    hasParagraphShading(styleParagraph, own, table = {}) {
        return Boolean({ ...this.styles.defaults.paragraph, ...table, ...styleParagraph, ...own }.shading);
    }

    /**
     * Parse a run element (text with formatting)
     * @param {Element} run - The run element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @param {{found: boolean, text: string}} [hidden] - Set when the run is hidden (w:vanish) and
     *   holds content: found becomes true and the run's text is appended to text
     * @param {{doubleStrike: boolean, underlineStyle: boolean, characterSpacing: boolean,
     *   characterBorder: boolean, textEffects: boolean}} [lost] - Formatting the UDF can't keep, set
     *   when the run shows text other than whitespace (see recordLostFormatting): doubleStrike becomes
     *   true when it is double-struck (w:dstrike), underlineStyle when its underline isn't single (see
     *   hasStyledUnderline), characterSpacing when it has spacing, a position or a scale (see
     *   hasCharacterSpacing), characterBorder when it has a border (w:bdr) that draws a line, and
     *   textEffects when it has a text effect or an emphasis mark (see hasTextEffects)
     * @returns {Array<Object>} Parsed items in document order (text, tab, break, pageBreak, image,
     *   footnoteRef, endnoteRef). Empty for a hidden run: Word neither shows nor prints it. Text of
     *   a superscript run has superscript: true; text of a subscript run has subscript: true and is
     *   written on the baseline, as the UDF has no subscript. Text of a double-struck run (w:dstrike)
     *   has strike: true, as the UDF has no double strikethrough. A styled underline (w:u other than
     *   single) is written as underline: true, as the UDF has one underline. A phonetic guide's base
     *   text runs (w:rubyBase) are parsed where the guide (w:ruby) stands in the run holding it, each
     *   with its own formatting, so they add nothing when parsed on their own (see paragraphRuns).
     * @param {boolean} [inRuby] - Whether the run is parsed where its phonetic guide stands
     */
    parseRun(run, paragraphRun = {}, hidden = null, lost = null, inRuby = false) {
        if (!inRuby && isInWordElement(run, null, 'rubyBase')) return [];
        if (run.namespaceURI === MATH_NS) return this.parseEquation(run, paragraphRun, hidden, lost);
        const items = [];
        // The items of a phonetic guide's base text runs, parsed where the guide stands
        const rubyItems = ruby => {
            const base = childElement(ruby, 'rubyBase');
            return (base ? this.paragraphRuns(base) : []).flatMap(baseRun => this.parseRun(baseRun, paragraphRun, hidden, lost, true));
        };
        const resolved = this.parseRunFormatting(run, paragraphRun);
        // hidden, caps, smallCaps and lang decide how the run's text is written, vertAlign whether
        // it is superscript or subscript, doubleStrike whether it is struck and underlineStyle only
        // whether it is reported, and so do the REPORTED_RUN_PROPERTIES (see hasCharacterSpacing,
        // hasTextEffects); they aren't text attributes
        const { hidden: isHidden, caps, smallCaps, lang, vertAlign, doubleStrike, underlineStyle, hAnsiFontFamily, ...formatting } = resolved;
        for (const key of REPORTED_RUN_PROPERTIES) delete formatting[key];
        if (vertAlign === 'superscript') formatting.superscript = true;
        else if (vertAlign === 'subscript') formatting.subscript = true;
        if (doubleStrike) formatting.strike = true;

        // Whether a field's result shows is decided by its runs as parsed here (see recalculatedFields)
        this.runShown.set(run, !isHidden);
        // A field Word recalculates is written as its last result and reported where it begins, once the
        // body is parsed (see reportBodyFields), and a phonetic guide where it stands, whether or not this
        // run is hidden: what they show is in other runs
        for (const child of run.children) {
            if (child.namespaceURI !== WORD_NS || inFieldInstruction(child)) continue;
            if (child.localName === 'fldChar' && child.getAttribute('w:fldCharType') === 'begin') this.meetBodyField(child);
            if (child.localName !== 'ruby') continue;
            const example = this.phoneticGuideExample(child, paragraphRun);
            if (example !== null) this.addFinding('phoneticGuides', example);
        }

        if (isHidden) {
            const { shows, text } = hiddenRunContent(run);
            if (hidden && shows) {
                hidden.found = true;
                hidden.text += text;
            }
            // A phonetic guide's base text runs show or hide by their own formatting
            return childElements(run, 'ruby').filter(ruby => !inFieldInstruction(ruby)).flatMap(rubyItems);
        }

        // All Caps and Small Caps show the text in capitals (the UDF has no small capitals). Word
        // upper-cases by the run's language, so Turkish text, or text with no language set, keeps
        // its dotted capital İ.
        const turkish = !lang || lang.toLowerCase().startsWith('tr');
        const shown = text => !(caps || smallCaps) ? text
            : turkish ? text.toLocaleUpperCase('tr-TR') : text.toUpperCase();
        // asIs keeps the text as it is: a symbol is a fixed glyph, which All Caps doesn't change. Text
        // joins the run's own text item before it, not a phonetic guide's base text item.
        let ownText = null;
        let showsText = false;
        const addText = (text, asIs = false) => {
            if (!text) return;
            const written = asIs ? text : shown(text);
            if (written.trim() !== '') showsText = true;
            if (ownText && items[items.length - 1] === ownText) {
                ownText.text += written;
            } else {
                ownText = { ...formatting, text: written };
                items.push(ownText);
            }
        };

        // A run in a symbol font shows its text and symbols as Unicode characters (see
        // symbolFontText), which the symbol font has no glyphs for: they are written in the font the run
        // would have without it
        const symbolFont = isSymbolFont(resolved.fontFamily);
        if (symbolFont) formatting.fontFamily = this.textFontFamily(run, paragraphRun);

        // A line break is as high as the run's font and size; a page break carries them too, for
        // where it is written as a line break (in a table cell, or a column break outside the body)
        const font = { fontFamily: formatting.fontFamily, fontSize: formatting.fontSize };

        for (const child of run.children) {
            const localName = child.localName;
            // Content in a field's instruction, such as the fields nested in an IF field's
            // instruction, isn't shown: Word shows only the outer field's result
            if (inFieldInstruction(child)) continue;

            if (localName === 't' && symbolFont) {
                // Reported as a symbol (w:sym) is; a symbol is a fixed glyph, which All Caps doesn't change
                const typed = symbolFontText(wordText(child), resolved);
                for (const example of typed.examples) this.addFinding('symbols', example);
                addText(typed.text, true);
            } else if (localName === 't') {
                addText(wordText(child));
            } else if (localName === 'noBreakHyphen') {
                // A plain hyphen: whether the UYAP editor's fonts show U+2011 is unknown
                addText('-');
            } else if (localName === 'sym') {
                // Reported even when it maps: the UYAP editor's fonts may draw it differently
                const symbol = symbolText(child, resolved.fontFamily);
                this.addFinding('symbols', symbol.example);
                addText(symbol.text, true);
            } else if (localName === 'tab') {
                items.push({ type: 'tab' });
            } else if (localName === 'ptab') {
                // A positional tab (w:ptab) aligns the text after it at a point Word computes from the
                // margins or indents, ignoring the paragraph's tab stops. It is written as a tab, and
                // its paragraph's stops are settled once the paragraph is (see placePositionalTabs).
                items.push({ type: 'tab', positional: positionalTab(child) });
            } else if (localName === 'br') {
                // A column break starts a new page when no section has more than one column (see
                // columnBreaksPage), marked so parseParagraph can keep it a line break where the
                // paragraph has no page of its own to end; in a note it stays a line break
                const breakType = child.getAttribute('w:type');
                if (breakType === 'page') items.push({ type: 'pageBreak', ...font });
                else if (breakType === 'column' && this.columnBreaksPage && !this.parsingNote) items.push({ type: 'pageBreak', columnBreak: true, ...font });
                else items.push({ type: 'break', ...font });
            } else if (localName === 'cr') {
                items.push({ type: 'break', ...font });
            } else if (localName === 'ruby') {
                // A phonetic guide: its base text where it stands; the guide text isn't written
                items.push(...rubyItems(child));
            } else if (localName === 'fldChar') {
                // A legacy form field is written as its current value and reported: it is no
                // longer fillable (see formFieldContent). A check box is a fixed glyph, which All
                // Caps doesn't change; a text field's value is its result runs, written as they are.
                const field = formField(child);
                if (field) {
                    const { text, example } = formFieldContent(child, field);
                    addText(text, field.code === 'FORMCHECKBOX');
                    this.addFinding('formFields', example);
                }
            } else if (this.parsingNote && (localName === 'footnoteReference' || localName === 'endnoteReference')) {
                // In a note, nested note references are left out (see parseNoteParagraphs)
                continue;
            } else if (localName === 'footnoteReference' || localName === 'endnoteReference') {
                const kind = localName === 'footnoteReference' ? 'footnote' : 'endnote';
                const notes = kind === 'footnote' ? this.footnotes : this.endnotes;
                const id = child.getAttribute('w:id');
                // A note with no text is still a note; a reference to a missing one adds nothing
                if (id && Object.prototype.hasOwnProperty.call(notes, id)) {
                    // The formatted paragraphs go with a note that has text or a picture; an empty one
                    // keeps its placeholder
                    const parsedNote = this.noteParagraphs[kind][id];
                    const paragraphs = noteShows(notes[id], parsedNote) ? parsedNote : null;
                    const item = {
                        type: `${kind}Ref`,
                        id: id,
                        content: notes[id] || `[Empty ${kind}]`,
                        paragraphs: paragraphs || null
                    };
                    // A custom mark (Insert Footnote › Custom mark) is the run after the
                    // reference: Word shows no number for it and doesn't count it
                    const customMark = this.isOn(child, 'w:customMarkFollows', false);
                    if (customMark) item.customMark = true;
                    items.push(item);
                    // An automatic number in a format the generator can't write is written as
                    // decimal, which is a setting of the whole document: reported once per kind
                    const numbering = this.noteNumbering[kind];
                    if (!customMark && numbering && numbering.unsupported && !this.inDiscardedCell &&
                        !this.noteNumberingReported.has(kind)) {
                        this.noteNumberingReported.add(kind);
                        this.addFinding('noteNumbering', numbering.unsupported, { kind: 'document' });
                    }
                    // Located at the reference, and marked as being in the note's text
                    const inNote = { ...this.location, note: { kind } };
                    // Footnotes always leave their page; endnotes only when Word places or numbers
                    // them per section, which is a setting of the whole document
                    if (kind === 'footnote') this.addFinding('notesMoved', shortExample(notes[id]), inNote);
                    else if (this.endnotesMoved) this.addFinding('endnotesMoved', shortExample(notes[id]), { kind: 'document' });
                    // The note's text is written once per reference, and its findings with it
                    for (const [code, example] of this.noteFindings[kind][id] || []) this.addFinding(code, example, inNote);
                }
            } else if (localName !== 'rPr') {
                items.push(...this.parsePictures(child, hidden));
            }
        }

        if (lost && showsText) recordLostFormatting(resolved, lost);
        return items;
    }

    /**
     * Parse an equation (m:oMath) into a text item of its linear text (see mathText), reported as
     * an equations finding. The text takes the paragraph's run formatting, as a run without its
     * own w:rPr would; All Caps doesn't change it, as x and X are different variables. Its hidden
     * runs are left out (see mathText). Each equation after the first in an m:oMathPara starts a
     * new line, as Word shows it.
     * @param {Element} oMath - The m:oMath element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @param {{found: boolean, text: string}} [hidden] - See parseRun; set by the equation's hidden runs
     * @param {Object} [lost] - See parseRun; set by the equation's double strikethrough, styled
     *   underline, character spacing, border and text effects
     * @returns {Array<Object>} The text and any pictures; empty for an equation with neither, or one
     *   all hidden
     */
    parseEquation(oMath, paragraphRun = {}, hidden = null, lost = null) {
        const drawings = [];
        const text = this.equationText(oMath, paragraphRun, hidden, drawings);
        // Linear text can't hold a picture: it follows the equation's
        const pictures = drawings.flatMap(drawing => this.parsePictures(drawing, hidden));
        if (text.trim() === '') return pictures;
        const resolved = this.parseRunFormatting(oMath, paragraphRun);
        // hidden, caps, smallCaps, lang and vertAlign don't apply to the equation's text as a whole;
        // double strikethrough is written as a strikethrough and a styled underline as an underline, as for a
        // run; character spacing, position, scale, borders and text effects are only reported, as for a run
        const { hidden: isHidden, caps, smallCaps, lang, vertAlign, doubleStrike, underlineStyle, hAnsiFontFamily, ...formatting } = resolved;
        for (const key of REPORTED_RUN_PROPERTIES) delete formatting[key];
        if (doubleStrike) formatting.strike = true;
        if (lost) recordLostFormatting(resolved, lost);

        this.addFinding('equations', shortExample(text));
        const items = [];
        const parent = oMath.parentElement;
        if (parent && parent.namespaceURI === MATH_NS && parent.localName === 'oMathPara' &&
            childElements(parent, 'oMath', MATH_NS)[0] !== oMath) {
            items.push({ type: 'break', fontFamily: formatting.fontFamily, fontSize: formatting.fontSize });
        }
        items.push({ ...formatting, text }, ...pictures);
        return items;
    }

    /**
     * Linear text of an equation (see mathText). An equation whose runs with text are all hidden
     * has none: the operators and brackets of its structures (a fraction's /, a script's ^) would
     * be all that is left.
     * @param {Element} oMath - The m:oMath element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @param {{found: boolean, text: string}} [hidden] - Set when a hidden run has text, which is appended
     * @param {Array<Element>} [drawings] - Receives the drawings its shown runs hold (see mathText)
     * @returns {string}
     */
    equationText(oMath, paragraphRun = {}, hidden = null, drawings = []) {
        const hiddenRuns = { found: false, text: '' };
        const visible = { found: false };
        const text = this.mathText(oMath, { paragraphRun, hidden: hiddenRuns, visible, drawings });
        if (hiddenRuns.found && hidden) {
            hidden.found = true;
            hidden.text += hiddenRuns.text;
        }
        return hiddenRuns.found && !visible.found ? '' : text;
    }

    /**
     * Linear text of an Office Math element, close to Word's own linear format: a fraction
     * (m:f) is num/den, scripts are base^sup, base_sub and base_sub^sup, a radical (m:rad)
     * √(x) or d√(x) with a degree that isn't hidden, a delimiter (m:d) its parts between its
     * begin and end characters, joined by its separator, an n-ary operator (m:nary) the
     * operator, its limits as _sub and ^sup, a space and its body, and a function (m:func) its
     * name, a space and its argument. A fraction without a bar is binom(n, k), and a matrix
     * (m:m) keeps its rows and cells as matrix([a, b], [c, d]). A fraction part, base, script,
     * degree or limit is wrapped in parentheses unless it is simple (see mathOperand).
     * Other structures (accents, bars, boxes, equation arrays, limits, ...) are read in document order.
     * A hidden run (m:r or w:r whose w:rPr, character style or paragraph style resolves w:vanish
     * on, see parseRunFormatting) adds nothing.
     * @param {Element} element - An m:oMath, or an element inside one
     * @param {{paragraphRun?: Object, hidden?: {found: boolean, text: string}|null,
     *   visible?: {found: boolean}|null, drawings?: Array<Element>|null}} [context] - paragraphRun: run properties from the paragraph's
     *   style; hidden: set when a hidden run has text, which is appended to hidden.text; visible:
     *   set when a run that isn't hidden has text other than whitespace; drawings: receives each
     *   w:drawing, w:pict and w:object of a run that isn't hidden, which adds no text
     * @returns {string}
     */
    mathText(element, context = {}) {
        const ns = element.namespaceURI;
        const name = element.localName;
        const children = el => this.mathChildrenText(el, context);
        if (ns === MARKUP_COMPATIBILITY_NS) {
            const branch = name === 'AlternateContent' ? this.alternateContentBranch(element) : null;
            return branch ? children(branch) : '';
        }
        if ((ns === MATH_NS || ns === WORD_NS) && name === 'r') {
            const isHidden = this.parseRunFormatting(element, context.paragraphRun || {}).hidden;
            const text = this.mathChildrenText(element, { ...context, hidden: null, visible: null, drawings: isHidden ? null : context.drawings });
            if (isHidden) {
                if (context.hidden && text !== '') {
                    context.hidden.found = true;
                    context.hidden.text += text;
                }
                return '';
            }
            if (context.visible && text.trim() !== '') context.visible.found = true;
            return text;
        }
        if (ns === WORD_NS) {
            if (name === 't') return wordText(element);
            if (name === 'sym') return symbolText(element).text;
            if (MATH_SKIPPED_WORD_ELEMENTS.includes(name)) return '';
            if (PICTURE_ELEMENTS.includes(name)) {
                if (context.drawings) context.drawings.push(element);
                return '';
            }
            return children(element);
        }
        if (ns !== MATH_NS) return children(element);
        // Properties (m:rPr, m:fPr, m:ctrlPr, ...) show no text
        if (name.endsWith('Pr')) return '';

        const part = partName => {
            const el = childElement(element, partName, MATH_NS);
            return el ? children(el) : '';
        };
        const operand = partName => this.mathOperand(childElement(element, partName, MATH_NS), context);
        const hidden = (properties, flag) => {
            const pr = childElement(element, properties, MATH_NS);
            return mathIsOn(pr && childElement(pr, flag, MATH_NS));
        };

        switch (name) {
            case 't':
                return element.textContent || '';
            case 'f': {
                const properties = childElement(element, 'fPr', MATH_NS);
                const type = properties && childElement(properties, 'type', MATH_NS);
                if (type && type.getAttributeNS(MATH_NS, 'val') === 'noBar') {
                    return `binom(${part('num')}, ${part('den')})`;
                }
                return `${operand('num')}/${operand('den')}`;
            }
            case 'sSup':
                return `${operand('e')}^${operand('sup')}`;
            case 'sSub':
                return `${operand('e')}_${operand('sub')}`;
            case 'sSubSup':
                return `${operand('e')}_${operand('sub')}^${operand('sup')}`;
            case 'rad': {
                const degree = hidden('radPr', 'degHide') ? '' : operand('deg');
                return `${degree}√(${part('e')})`;
            }
            case 'd': {
                const begin = mathCharacter(element, 'dPr', 'begChr', '(');
                const end = mathCharacter(element, 'dPr', 'endChr', ')');
                const separator = mathCharacter(element, 'dPr', 'sepChr', '|');
                const parts = childElements(element, 'e', MATH_NS).map(children);
                return `${begin}${parts.join(separator)}${end}`;
            }
            case 'nary': {
                const sub = hidden('naryPr', 'subHide') ? '' : operand('sub');
                const sup = hidden('naryPr', 'supHide') ? '' : operand('sup');
                const body = part('e');
                return `${mathCharacter(element, 'naryPr', 'chr', '∫')}${sub ? `_${sub}` : ''}${sup ? `^${sup}` : ''}` +
                    (body ? ` ${body}` : '');
            }
            case 'func':
                return `${part('fName')} ${part('e')}`;
            case 'm': {
                // Rows and cells can sit in the selected branch of mc:AlternateContent.
                const matrixParts = (parent, name) => Array.from(parent.children).flatMap(child => {
                    if (child.namespaceURI === MATH_NS && child.localName === name) return [child];
                    if (child.namespaceURI !== MARKUP_COMPATIBILITY_NS || child.localName !== 'AlternateContent') return [];
                    const branch = this.alternateContentBranch(child);
                    return branch ? matrixParts(branch, name) : [];
                });
                const rows = matrixParts(element, 'mr').map(row =>
                    `[${matrixParts(row, 'e').map(children).join(', ')}]`);
                return `matrix(${rows.join(', ')})`;
            }
            default:
                return children(element);
        }
    }

    /**
     * Linear text of an element's children, in document order (see mathText)
     * @param {Element} element
     * @param {Object} [context] - See mathText
     * @returns {string}
     */
    mathChildrenText(element, context = {}) {
        return Array.from(element.children).map(child => this.mathText(child, context)).join('');
    }

    /**
     * Linear text of a fraction part, base, script, degree or limit, wrapped in parentheses
     * unless it is empty, a single run of letters or digits or a decimal number (A/365, but
     * (a+b)/2 and x^(n+1)), or already one delimiter (m:d) with both a begin and an end character
     * @param {Element|null} part - e.g. m:num, m:sup
     * @param {Object} [context] - See mathText
     * @returns {string} '' for a missing part
     */
    mathOperand(part, context = {}) {
        if (!part) return '';
        const text = this.mathChildrenText(part, context);
        if (text === '' || SIMPLE_MATH_OPERAND.test(text)) return text;
        const shown = Array.from(part.children).filter(child => !(child.namespaceURI === MATH_NS && child.localName.endsWith('Pr')));
        const bracketed = d => d.namespaceURI === MATH_NS && d.localName === 'd' &&
            mathCharacter(d, 'dPr', 'begChr', '(') !== '' && mathCharacter(d, 'dPr', 'endChr', ')') !== '';
        if (shown.length === 1 && bracketed(shown[0])) return text;
        return `(${text})`;
    }

    /**
     * Report embedded content from another program (w:altChunk: HTML, RTF, MHT or another
     * .docx), which isn't converted, as an embeddedContent finding at this.location. The example
     * is the file name of the part it embeds.
     * @param {Element} altChunk - The w:altChunk element
     */
    reportEmbeddedChunk(altChunk) {
        this.embeddedChunks++;
        const id = altChunk.getAttributeNS(RELATIONSHIPS_NS, 'id');
        const relationship = id && Object.prototype.hasOwnProperty.call(this.relationships, id) ? this.relationships[id] : null;
        const target = relationship ? (relationship.path || relationship.target || '') : '';
        this.addFinding('embeddedContent', shortExample(target.split('/').pop()));
    }

    /**
     * Parse a run child that may show a picture: w:drawing, a VML w:pict or w:object, or
     * mc:AlternateContent, of which only the branch alternateContentBranch picks is read, so
     * a picture written both as DrawingML and as a VML fallback appears once
     * @param {Element} element - A run child
     * @param {{found: boolean, text: string}|null} [hidden] - See parseRun; set by objects hidden in Word
     * @returns {Array<Object>} Parsed images (see parseDrawing), in document order
     */
    parsePictures(element, hidden = null) {
        if (element.namespaceURI === MARKUP_COMPATIBILITY_NS && element.localName === 'AlternateContent') {
            const branch = this.alternateContentBranch(element);
            return branch ? Array.from(branch.children).flatMap(child => this.parsePictures(child, hidden)) : [];
        }
        if (element.namespaceURI === WORD_NS && PICTURE_ELEMENTS.includes(element.localName) && this.meetHiddenObject(element, hidden)) return [];
        if (element.namespaceURI === WORD_NS && element.localName === 'drawing') {
            return this.parseDrawing(element);
        }
        if (element.namespaceURI === WORD_NS && (element.localName === 'pict' || element.localName === 'object')) {
            return this.parseVmlPicture(element, hidden);
        }
        // Any other element: a drawing somewhere inside it
        const drawing = element.getElementsByTagNameNS(WORD_NS, 'drawing')[0];
        return drawing ? this.parsePictures(drawing, hidden) : [];
    }

    /**
     * Note the objects hidden in Word a drawing had (see hideObjects) as its paragraph's hidden content
     * @param {Element} drawing - A w:drawing, w:pict or w:object
     * @param {{found: boolean, text: string}|null} hidden - See parseRun
     * @returns {boolean} Whether the drawing shows nothing else
     */
    meetHiddenObject(drawing, hidden) {
        const objects = HIDDEN_OBJECTS.get(drawing);
        if (!objects) return false;
        if (hidden) {
            hidden.found = true;
            hidden.text += (hidden.text && objects.text ? ' ' : '') + objects.text;
        }
        return objects.whole;
    }

    /**
     * Resolve a run's character formatting in Word's order (ECMA-376 17.7.2): built-in defaults,
     * document defaults, in a table cell the table style's run properties (see tableRunLayer),
     * the paragraph style chain, the character style chain (w:rStyle), then the run's own w:rPr.
     * Later layers override earlier ones, so a paragraph style that sets a property wins over the
     * table style, the default paragraph style (Normal) included (as for paragraph properties,
     * see tableParagraphLayer). The on/off properties in TOGGLE_PROPERTIES (bold, italic,
     * strike, hidden, caps, small caps and the text effects) set by the style levels (table, paragraph and
     * character) toggle instead (17.7.3): each style level that turns one on flips it, so on in
     * two of them is off, and off in a style leaves the value unchanged (unless the document
     * defaults turn it on). Direct formatting always sets them outright.
     * @param {Element} run - The run element, or a paragraph's w:pPr, whose w:rPr formats its mark
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @returns {Object} Text item template (without text)
     */
    parseRunFormatting(run, paragraphRun = {}) {
        const rPr = childElement(run, 'rPr');
        const rStyle = rPr && childElement(rPr, 'rStyle');
        const defaults = this.styles.defaults.run;
        const tableRun = this.tableRun;
        const characterRun = rStyle ? this.resolveStyle('character', rStyle.getAttribute('w:val')).run : {};
        const direct = this.readRunProperties(rPr);
        const formatting = {
            type: 'text',
            ...DEFAULT_RUN_FORMATTING,
            ...defaults,
            ...tableRun,
            ...paragraphRun,
            ...characterRun,
            ...direct
        };

        const styleLevels = [tableRun, paragraphRun, characterRun];
        for (const key of TOGGLE_PROPERTIES) {
            if (key in direct) continue;
            if (defaults[key] === true) {
                // On in the document defaults: a style level that leaves it unset counts as on, and
                // Word shows it on when an even number of levels turn it off (MS-OI29500, 17.7.3)
                formatting[key] = styleLevels.filter(level => level[key] === false).length % 2 === 0;
            } else {
                // 17.7.3: each style level that turns it on toggles it
                formatting[key] = styleLevels.filter(level => level[key] === true).length % 2 === 1;
            }
        }
        if (!formatting.color) delete formatting.color;
        // Word draws highlighting over shading, so the highlight wins; each resolves on its own first
        const background = formatting.highlight || formatting.shading;
        delete formatting.highlight;
        delete formatting.shading;
        if (background) formatting.background = background;

        return formatting;
    }

    /**
     * The font a run in a symbol font (see isSymbolFont) would have without it, which its text is
     * written in once read through the font's table (see parseRun): the font of the last layer of
     * parseRunFormatting's that sets one other than a symbol font, so the paragraph style chain or
     * the document defaults, as for a w:sym whose run sets no font
     * @param {Element} run - The run element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @returns {string}
     */
    textFontFamily(run, paragraphRun = {}) {
        const rPr = childElement(run, 'rPr');
        const rStyle = rPr && childElement(rPr, 'rStyle');
        const characterRun = rStyle ? this.resolveStyle('character', rStyle.getAttribute('w:val')).run : {};
        const layers = [DEFAULT_RUN_FORMATTING, this.styles.defaults.run, this.tableRun, paragraphRun, characterRun,
            this.readRunProperties(rPr)];
        const fonts = layers.map(layer => layer && layer.fontFamily).filter(font => font && !isSymbolFont(font));
        return fonts.length ? fonts[fonts.length - 1] : DEFAULT_RUN_FORMATTING.fontFamily;
    }

    /**
     * Parse a drawing element: the picture it shows, or, for a group or drawing canvas (see
     * drawingGroup), every picture it holds, in document order, each at its own size (see
     * groupedPictureSize), as the UDF can't place pictures beside or over each other. Pictures
     * inside a text box belong to the text box's own paragraphs, which are parsed separately;
     * one in an mc:AlternateContent branch that isn't read isn't shown (or extracted).
     * A group or canvas with more than one picture, or with a shape that shows neither a
     * picture nor a text box (a line, rectangle, arrow or chart), which is left out, is
     * reported once as groupedDrawings. A floating drawing (wp:anchor) is reported once as
     * floatingImages, a group's pictures together.
     * @param {Element} drawing - The drawing element
     * @returns {Array<Object>} Parsed images; one with no data when the drawing shows no picture
     */
    parseDrawing(drawing) {
        const extent = extentPoints(drawing.getElementsByTagNameNS(WORDML_DRAWING_NS, 'extent')[0]);
        const blips = Array.from(drawing.getElementsByTagNameNS(DRAWING_NS, 'blip'))
            .filter(blip => !this.isInTextBox(blip, drawing) && this.isInReadBranch(blip));
        const group = drawingGroup(drawing);
        const shapes = this.drawingShapes(drawing);
        const leftOut = shapes.some(shape => this.isLeftOut(shape));
        if (blips.length === 0) {
            const boxes = this.findTextBoxes(drawing);
            const isDiagram = drawing.getElementsByTagNameNS(DIAGRAM_NS, 'relIds').length > 0;
            if (isDiagram || (boxes.length === 0 && shapes.length === 0)) {
                // A chart or SmartArt diagram; a diagram's words are kept (see addDiagramText)
                this.pictureFinding('unconvertedDrawing', this.nearestParagraphText(drawing));
            } else if (leftOut) {
                // Shapes with no picture and no text to keep; a text box grouped with them is kept
                this.pictureFinding(boxes.some(box => this.textBoxShows(box)) ? 'groupedDrawings' : 'unconvertedDrawing',
                    this.nearestParagraphText(drawing));
            }
            return [{ type: 'image', ...pictureSize(extent, null, null), data: null }]
                .map(({ guessed, ...image }) => image);
        }

        // A lone picture (or a shape filled with one) is sized from wp:extent, its whole box. A
        // group's background or a fill overlay effect isn't a picture of its own. Several pictures
        // are written as a group's are, whatever holds them.
        const primary = blips.filter(isPrimaryPicture);
        const grouped = group || primary.length > 1 ? primary : [];
        const pictures = grouped.length > 0 ? grouped : [blips[0]];
        let embedded = false;
        const images = pictures.map(blip => {
            const image = { type: 'image', width: 0, height: 0, data: null };
            const xfrm = pictureTransform(blip);
            const path = this.embedPicture(image, blip, drawing, pixels => {
                const own = grouped.length > 0 && groupedPictureSize(blip, drawing);
                return own ? { ...own, guessed: false }
                    : pictureSize(extent, extentPoints(xfrm && childElement(xfrm, 'ext', DRAWING_NS)), pixels);
            });
            if (path) embedded = true;
            const crop = path ? this.visibleCrop(pictureCrop(blip), path) : null;
            const turn = path ? pictureTurn(blip, drawing) : null;
            // Grayscale and Black and White are applied with the crop and turn; other color
            // changes, transparency and frames are only reported
            const color = path ? pictureColor(blip) : null;
            const effects = Boolean(path) && hasPictureEffects(blip);
            if (crop || turn || color || effects || this.needsConversion(path)) {
                this.queueTransform(image, path, { crop, turn, color, effects }, drawing);
            }
            return image;
        });
        // A picture Word floats (wp:anchor: wrapped, behind or in front of the text) is
        // written inline where it is anchored, as the UDF can't position it
        if (embedded && childElement(drawing, 'anchor', WORDML_DRAWING_NS)) {
            this.pictureFinding('floatingImages', this.nearestParagraphText(drawing));
        }
        if (grouped.length > 1 || (group && leftOut)) {
            this.pictureFinding('groupedDrawings', this.nearestParagraphText(drawing));
        }
        return images;
    }

    /**
     * A picture's crop, unless it is only a rounding error: every edge less than half a pixel of the
     * picture, which would cut or pad nothing
     * @param {{left: number, top: number, right: number, bottom: number}|null} crop - See pictureCrop
     * @param {string} path - The picture's part name
     * @returns {Object|null}
     */
    visibleCrop(crop, path) {
        const size = crop && this.imageSizes[path];
        if (!size) return crop;
        const cuts = (first, last, pixels) => Math.round(first * pixels) !== 0 || Math.round((1 - last) * pixels) !== pixels;
        return cuts(crop.left, crop.right, size.width) || cuts(crop.top, crop.bottom, size.height) ? crop : null;
    }

    /**
     * The shapes of a w:drawing (see GROUP_SHAPE_ELEMENTS), in a group or alone. Those inside a text
     * box, or in an mc:AlternateContent branch that isn't read, don't count.
     * @param {Element} drawing - The w:drawing
     * @returns {Array<Element>}
     */
    drawingShapes(drawing) {
        return Array.from(drawing.getElementsByTagName('*')).filter(el => GROUP_SHAPE_ELEMENTS.includes(el.localName) &&
            !this.isInTextBox(el, drawing) && this.isInReadBranch(el));
    }

    /**
     * Whether a DrawingML or VML shape shows neither a picture nor text, so the UDF has nothing of it.
     * One with an empty text box, such as a tick box drawn beside a word, counts only when it can be
     * seen, and a further box of a chain of linked text boxes doesn't: its text is in the first.
     * @param {Element} shape
     * @returns {boolean}
     */
    isLeftOut(shape) {
        if (this.pictureSources(shape).some(source => this.isInReadBranch(source))) return false;
        if (['graphicFrame', 'contentPart'].includes(shape.localName)) return true;
        const boxes = this.findTextBoxes(shape);
        if (boxes.some(box => this.textBoxShows(box)) || isLinkedBox(shape)) return false;
        return boxes.length === 0 || isShapeVisible(shape);
    }

    /**
     * Whether a text box has text, a note reference or a picture that shows, its nested text boxes'
     * included: not hidden, deleted or only whitespace. A table shows even when its cells are empty.
     * @param {Element} box - A w:txbxContent
     * @returns {boolean}
     */
    textBoxShows(box) {
        if (Array.from(box.getElementsByTagNameNS(WORD_NS, 'tbl')).some(table => this.isInReadBranch(table))) return true;
        const tableRun = this.tableRun;
        this.tableRun = {};
        try {
            return Array.from(box.getElementsByTagNameNS(WORD_NS, 'p')).some(para => {
                if (!this.isInReadBranch(para)) return false;
                const styleRun = this.paragraphStyle(childElement(para, 'pPr')).run;
                return this.paragraphRuns(para).some(run => {
                    if (run.namespaceURI === MATH_NS) return this.mathText(run).trim() !== '';
                    const { shows, text } = hiddenRunContent(run);
                    // Whitespace alone shows nothing, and neither does a tab or a line break
                    return shows && (text.trim() !== '' || SHOWN_WITHOUT_TEXT.some(name => childElements(run, name).length > 0) ||
                        PICTURE_ELEMENTS.some(name => run.getElementsByTagNameNS(WORD_NS, name).length > 0)) &&
                        !this.parseRunFormatting(run, styleRun).hidden;
                });
            });
        } finally {
            this.tableRun = tableRun;
        }
    }

    /**
     * Parse a VML picture (w:pict) or OLE object (w:object): the v:imagedata, or picture fill (see
     * isPictureFill), of each shape outside a text box is embedded, in document order, sized by its
     * shape's style through any v:group holding it (see vmlShapeSize). An OLE object is shown by its
     * first preview picture, as in Word; one written with a DrawingML w:drawing instead is parsed as a
     * drawing. A v:group with more than one picture, or with a shape that is left out (see isLeftOut;
     * a v:line, say), is reported once as groupedDrawings; a shape left out beside a picture without a
     * group as unconvertedDrawing; a floating picture once as floatingImages, as for a DrawingML group.
     * @param {Element} element - The w:pict or w:object element
     * @param {{found: boolean, text: string}|null} [hidden] - See parsePictures
     * @returns {Array<Object>} Parsed images (see parseDrawing); none when it shows no picture
     */
    parseVmlPicture(element, hidden = null) {
        const shown = this.pictureSources(element).filter(el => el.namespaceURI === VML_NS &&
            el.getAttributeNS(RELATIONSHIPS_NS, 'id') && !this.isInTextBox(el, element) && this.isInReadBranch(el));
        // Pictures and picture fills are found apart: put them back in document order
        const sources = shown.sort((a, b) => (a.compareDocumentPosition(b) & 4 ? -1 : 1));
        const grouped = sources.some(el => isInVmlGroup(el, element));
        const shapes = Array.from(element.getElementsByTagNameNS(VML_NS, '*')).filter(el => VML_SHAPE_ELEMENTS.includes(el.localName) &&
            !isVmlCanvasBackground(el) && !this.isInTextBox(el, element) && this.isInReadBranch(el));
        const leftOut = shapes.filter(shape => this.isLeftOut(shape));
        if (sources.length > 0) {
            // One picture a shape; an OLE object's further shapes are alternatives to its preview
            const own = [...new Map([...sources].reverse().map(source => [source.parentElement, source])).values()].reverse();
            const pictures = grouped || element.localName !== 'object' ? own : [own[0]];
            let floating = false;
            const images = pictures.map(picture => {
                const shape = picture.parentElement;
                const image = { type: 'image', width: 0, height: 0, data: null };
                const path = this.embedPicture(image, picture, element, pixels => vmlShapeSize(shape, pixels));
                // An absolutely positioned shape floats like a wp:anchor picture (see parseDrawing). In
                // a v:group, Word positions every shape absolutely within the group, so only the
                // outermost group's own style says whether the picture floats.
                if (path && isVmlAbsolute(outermostVmlGroup(picture, element) || shape, element)) floating = true;
                // Its crop, turn, grayscale and black and white are applied, as for a DrawingML
                // picture; a crop or turn that can't be read, another color change or a frame is reported
                const cropped = vmlCrop(picture);
                const turned = vmlTurn(shape, element);
                const transform = {
                    crop: path ? this.visibleCrop(cropped.crop, path) : null,
                    turn: path ? turned.turn : null,
                    color: path ? vmlPictureColor(picture) : null,
                    cropReported: Boolean(path) && !cropped.readable,
                    turnReported: Boolean(path) && !turned.readable,
                    effects: Boolean(path) && hasVmlPictureEffects(picture)
                };
                if (Object.values(transform).some(Boolean) || this.needsConversion(path)) {
                    this.queueTransform(image, path, transform, element);
                }
                return image;
            });
            if (floating) this.pictureFinding('floatingImages', this.nearestParagraphText(element));
            if (grouped && (pictures.length > 1 || leftOut.some(shape => isInVmlGroup(shape, element)))) {
                this.pictureFinding('groupedDrawings', this.nearestParagraphText(element));
            }
            if ((element.localName === 'pict' && leftOut.some(shape => !isInVmlGroup(shape, element) &&
                !WATERMARK_SHAPE_IDS.test(shape.getAttribute('id') || ''))) || this.hasTexture(shapes)) {
                this.pictureFinding('unconvertedDrawing', this.nearestParagraphText(element));
            }
            return images;
        }

        const drawing = Array.from(element.getElementsByTagNameNS(WORD_NS, 'drawing'))
            .find(el => !this.isInTextBox(el, element) && this.isInReadBranch(el));
        if (drawing) return this.parsePictures(drawing, hidden);

        // A shape, line or object with no picture; a text box's paragraphs are kept on their own
        const boxes = this.findTextBoxes(element);
        if (boxes.length === 0 ? !shapes.some(isLinkedBox) : leftOut.length > 0 || this.hasTexture(shapes)) {
            const grouping = leftOut.length > 0 && boxes.some(box => this.textBoxShows(box));
            this.pictureFinding(grouping ? 'groupedDrawings' : 'unconvertedDrawing', this.nearestParagraphText(element));
        }
        return [];
    }

    /**
     * Whether a VML shape that isn't left out is painted with a texture or pattern from a picture part
     * (a v:fill that is repeated rather than shown as a picture, see isPictureFill), which is only
     * reported: it is a background, not a picture of the document's own
     * @param {Array<Element>} shapes - The shapes of a w:pict or w:object
     * @returns {boolean}
     */
    hasTexture(shapes) {
        return shapes.some(shape => Array.from(shape.children).some(el => el.namespaceURI === VML_NS && el.localName === 'fill' &&
            isVmlPaint(el) && !isPictureFill(el)));
    }

    /**
     * Record a finding of a picture (see parseDrawing, parseVmlPicture and embedPicture) where it
     * is: in a note, it is kept in notePictures, to be recorded for each reference to the note
     * (see parseNotes), as the note's text findings are
     * @param {string} code - A FINDING_CODES value
     * @param {string} [example] - See addFinding
     */
    pictureFinding(code, example = '') {
        if (this.parsingNote) {
            if (this.notePictures) this.notePictures.findings.push([code, example]);
            return;
        }
        this.addFinding(code, example);
    }

    /**
     * Set a parsed image's data from the picture a relationship points at. A GIF, BMP or WebP
     * is left to the canvas pass, which writes it as PNG (see needsConversion and
     * transformPictures); another picture that isn't PNG or JPEG is embedded as-is, though UDF
     * documents only those, and reported as unsupportedImage. One with no relationship or media
     * part is reported as missingImage and keeps no data, so the generator skips it. One whose data is
     * cut short, or whose size the document doesn't give, is embedded and reported as damagedImage.
     * @param {Object} image - The parsed image, given the size sizeOf gives
     * @param {Element} source - The element that shows it (see pictureSources)
     * @param {Element} element - The picture's element, for the location hint
     * @param {function({width: number, height: number}|null): {width: number, height: number, guessed: boolean}} sizeOf -
     *   The picture's size, from its bitmap's when that is known (see pictureSize)
     * @returns {string|null} The embedded picture's part name; null when it is missing
     */
    embedPicture(image, source, element, sizeOf) {
        // A header's, footer's or note's pictures resolve through that part's relationships
        const relationships = this.partRelationships || this.relationships;
        const relationshipId = this.pictureRelationship(source, relationships);
        const relationship = relationshipId && Object.prototype.hasOwnProperty.call(relationships, relationshipId)
            ? relationships[relationshipId] : null;
        const path = relationship && relationship.path;
        const { width, height, guessed } = sizeOf((path && this.imageSizes[path]) || null);
        Object.assign(image, { width, height });
        if (path && this.images[path]) {
            image.data = this.images[path];
            const format = this.imageFormats[path];
            if (guessed || this.damagedImages.has(path)) this.pictureFinding('damagedImage', this.nearestParagraphText(element));
            if (!SUPPORTED_IMAGE_FORMATS.includes(format) && !CONVERTIBLE_IMAGE_FORMATS.includes(format)) {
                this.pictureFinding('unsupportedImage', format);
            }
            return path;
        }
        this.pictureFinding('missingImage', this.nearestParagraphText(element));
        return null;
    }

    /**
     * Whether an embedded picture is in a format the canvas pass writes as PNG (GIF, BMP, WebP), or a
     * CMYK JPEG, which it writes as an ordinary one
     * @param {string|null} path - Its part name, as embedPicture gives it
     * @returns {boolean}
     */
    needsConversion(path) {
        return Boolean(path) && CONVERTIBLE_IMAGE_FORMATS.includes(this.imageFormats[path]);
    }

    /**
     * Remember a picture to convert to PNG (a GIF, BMP or WebP), or a cropped, turned, flipped,
     * recolored or framed picture (see pictureColor and
     * hasPictureEffects), and where it is, for applyTransforms. A
     * picture whose content isn't converted (in a cell written empty) is left out, as its
     * findings are. One in a note goes into notePictures, which parseNotes transforms.
     * @param {Object} image - The parsed image, already holding the whole picture's data
     * @param {string} path - Its part name
     * @param {Object} transform
     * @param {{left: number, top: number, right: number, bottom: number}|null} [transform.crop] -
     *   See pictureCrop
     * @param {{rotation: number, quarter: boolean, flipH: boolean, flipV: boolean}|null} [transform.turn] -
     *   See pictureTurn
     * @param {{color: string, threshold?: number}|null} [transform.color] - Grayscale or Black
     *   and White, which are applied (see pictureColor and vmlPictureColor)
     * @param {boolean} [transform.cropReported] - A crop that is only reported (a VML picture's)
     * @param {boolean} [transform.turnReported] - A rotation or flip that is only reported (a VML
     *   picture's)
     * @param {boolean} [transform.effects] - Other color changes, transparency or a frame, which
     *   are only reported (see hasPictureEffects and hasVmlPictureEffects)
     * @param {Element} element - The picture's element, for the location hint
     */
    queueTransform(image, path, { crop = null, turn = null, color = null, cropReported = false, turnReported = false, effects = false }, element) {
        if (this.inDiscardedCell) return;
        if (this.parsingNote && !this.notePictures) return;
        (this.parsingNote ? this.notePictures.transforms : this.transformedPictures).push({
            image, path,
            // What can be applied: a crop that leaves something, and any turn. One by other than a
            // quarter turn is drawn at the size the picture is shown at.
            crop: crop && isApplicableCrop(crop) ? crop : null,
            turn: turn && { rotation: turn.rotation, flipH: turn.flipH, flipV: turn.flipV,
                ...(turn.quarter ? {} : { box: { width: image.width, height: image.height } }) },
            color,
            cropped: Boolean(crop) || cropReported,
            turned: Boolean(turn) || turnReported,
            effects,
            example: this.nearestParagraphText(element),
            location: copyLocation(this.location)
        });
    }

    /**
     * Replace each cropped, turned, flipped or grayed picture's data with what Word shows, in its
     * own format, or as PNG for a GIF, BMP or WebP, which UDF doesn't define (one with nothing
     * else to apply is only converted): only its visible part, so what the user cut away in Word
     * isn't filed, mirrored and turned in quarter turns, so a page scanned sideways and turned
     * upright in Word is filed upright, and in Grayscale or Black and White when Word shows it so.
     * Each drawing is transformed on its own, since two can show one picture with different crops,
     * turns and colors, but one transform is applied once. A picture turned sideways (90 or 270
     * degrees) is written with its width and height swapped, as wp:extent holds the unturned
     * shape's size.
     * What can't be applied leaves the picture embedded as it is stored, at its extent, and is
     * reported where the picture is: croppedImages for a crop, rotatedImages for a rotation or
     * flip. That is when the cropper fails or there is none; for a picture that isn't PNG, JPEG,
     * GIF, BMP or WebP; for a crop that pads outward or leaves nothing (the turn is still
     * applied); for a rotation other than a quarter turn (the crop is still applied); and for a
     * VML picture's crop, rotation or flip. Grayscale and Black and White are reported as
     * pictureEffects when they can't be applied (no cropper, a failing one, a picture that isn't
     * PNG, JPEG, GIF, BMP or WebP); a picture's other color changes, transparency and frame are
     * never applied, and are always reported, as pictureEffects, once per picture. A GIF, BMP or
     * WebP that can't be converted (no cropper, a failing one) is embedded as stored and reported
     * as unsupportedImage, with its format. A failing cropper never fails the conversion.
     */
    async applyTransforms() {
        const pictures = this.transformedPictures;
        this.transformedPictures = [];
        await this.transformPictures(pictures, (code, example, location) => this.addFinding(code, example, location));
    }

    /**
     * Transform pictures queued by queueTransform (see applyTransforms)
     * @param {Array<Object>} pictures - The queued pictures
     * @param {function(string, string, Object): void} report - Records a croppedImages,
     *   rotatedImages, pictureEffects or unsupportedImage finding: its code, example and the
     *   picture's location
     */
    async transformPictures(pictures, report) {
        const transformed = new Map();
        for (const { image, path, crop, turn, color = null, cropped, turned, effects, example, location } of pictures) {
            const format = this.imageFormats[path];
            const convert = CONVERTIBLE_IMAGE_FORMATS.includes(format);
            let data = null;
            if ((crop || turn || color || convert) && this.cropImage && (convert || SUPPORTED_IMAGE_FORMATS.includes(format))) {
                const key = JSON.stringify([path, crop, turn, color]);
                if (!transformed.has(key)) transformed.set(key, this.transformPicture(path, format, crop, turn, color));
                data = await transformed.get(key);
            }
            if (data) {
                image.data = data;
                if (turn && turn.box) Object.assign(image, this.turnedSize(turn));
                else if (turn && turn.rotation % 180 !== 0) [image.width, image.height] = [image.height, image.width];
            }
            if (convert && !data) report('unsupportedImage', format, location);
            if (cropped && !(data && crop)) report('croppedImages', example, location);
            if (turned && !(data && turn)) report('rotatedImages', example, location);
            if (effects || (color && !data)) report('pictureEffects', example, location);
        }
    }

    /**
     * The size of a picture drawn turned by other than a quarter turn: the box around it. A picture
     * that fits the text's width is kept within it, as a scan straightened by a degree or two would
     * otherwise reach past it by its empty corners.
     * @param {{rotation: number, box: {width: number, height: number}}} turn - See queueTransform
     * @returns {{width: number, height: number}}
     */
    turnedSize({ rotation, box }) {
        const { width, height } = turnedBox(box.width, box.height, rotation);
        const scale = box.width <= this.textWidth ? Math.min(1, this.textWidth / width) : 1;
        return { width: Math.max(1, Math.round(width * scale)), height: Math.max(1, Math.round(height * scale)) };
    }

    /**
     * One picture as Word shows it, base64-encoded, in its own format or as PNG for a GIF, BMP
     * or WebP (see canvasOutputFormat)
     * @param {string} path - The picture's part name
     * @param {string} format - 'PNG', 'JPEG', 'GIF', 'BMP' or 'WebP'
     * @param {{left: number, top: number, right: number, bottom: number}|null} crop - See
     *   pictureCrop; null to keep the whole picture
     * @param {{rotation: number, flipH: boolean, flipV: boolean}|null} turn - A quarter turn and
     *   flips; null for none
     * @param {{color: string, threshold?: number}|null} [color] - Grayscale or Black and White
     *   (see pictureColor); null for none
     * @returns {Promise<string|null>} null when the cropper fails or doesn't give back the
     *   expected format
     */
    async transformPicture(path, format, crop, turn, color = null) {
        try {
            // Already read once, so this doesn't count against the decompression limits again
            const bytes = await this.readPart(this.zip.file(path));
            const result = await this.cropImage(bytes, format, { ...(crop || { left: 0, top: 0, right: 0, bottom: 0 }) },
                { ...(turn || NO_TURN) }, color ? { ...color } : null);
            const visible = new Uint8Array(result || []);
            if (visible.length === 0 || imageFormat(visible) !== canvasOutputFormat(format)) return null;
            return arrayBufferToBase64(visible);
        } catch (error) {
            console.warn('Could not crop, turn, recolor or convert a picture; embedding it as stored:', error);
            return null;
        }
    }

    /**
     * Whether an element sits inside a text box (w:txbxContent) below an ancestor
     * @param {Element} element - The element to check
     * @param {Element} ancestor - Where to stop looking
     * @returns {boolean}
     */
    isInTextBox(element, ancestor) {
        for (let el = element.parentElement; el && el !== ancestor; el = el.parentElement) {
            if (el.namespaceURI === WORD_NS && el.localName === 'txbxContent') return true;
        }
        return false;
    }

    /**
     * Parse a table element, at this.tableDepth + 1 levels of tables deep. A table within
     * MAX_TABLE_DEPTH levels, nested in a cell or not, is written as a table: the generator
     * writes a cell that continues the vertical merge above it empty, so nothing in such a cell
     * is recorded as a finding. A table nested deeper is flattened into its cell's paragraphs
     * instead (see parseCellBlocks), those cells included, and its borders aren't written.
     * @param {Element} tbl - The table element
     * @param {function(number, number): void} [enterCell] - Called with a cell's 1-based row and
     *   w:tc position in that row before its content is parsed (see parseBodyBlocks)
     * @param {boolean} [bodyLevel] - Whether the table is a table of the document body (not
     *   nested in a cell or in a text box), the only kind whose header rows Word repeats
     * @returns {Object} Parsed table; each cell has its content as blocks (paragraphs and
     *   written nested tables, in document order) and as paragraphs (see flattenToParagraphs).
     *   A row Word repeats at the top of each page has header: true (see repeatedHeaderRows).
     */
    parseTable(tbl, enterCell = null, bodyLevel = false) {
        const depth = this.tableDepth + 1;
        const flattened = depth > MAX_TABLE_DEPTH;
        const table = {
            type: 'table',
            rows: [],
            columnWidths: [],
            border: 'borderCell'
        };

        // Get table grid (column widths)
        const tblGrid = childElement(tbl, 'tblGrid');
        if (tblGrid) {
            const gridCols = childElements(tblGrid, 'gridCol');
            for (const col of gridCols) {
                const w = col.getAttribute('w:w');
                table.columnWidths.push(this.twipsToPoints(w || '0'));
            }
        }

        const tblPr = childElement(tbl, 'tblPr');
        const edges = this.tableBorders(tblPr);
        // Where the table's first cell is: a nested table's findings are located at its outer cell
        const startLocation = this.location;

        // Get rows and cells (only this table's own, not those of nested tables). The cells'
        // properties come first: they decide which cells continue a vertical merge. A row marked
        // deleted is left out, as Word's Accept All removes it, before borders and merges are
        // resolved; rows keep Word's numbers (deleted rows counted) for locating findings. Cells
        // joined by a legacy horizontal merge (w:hMerge) are one cell (see horizontalMerges).
        // cellElements: per row, per cell, its w:tc elements (several when joined by w:hMerge);
        // cellPositions: their 0-based w:tc positions in the row, for locating findings
        const cellElements = [];
        const cellPositions = [];
        const rowNumbers = [];
        const changedRows = [];
        // Whether each kept row has a height the converted row doesn't keep (see rowHeightLost)
        const tallRows = [];
        // Whether each kept row repeats as a header row (w:trPr/w:tblHeader)
        const headerRows = [];
        // Each kept row's w:trPr, for its cell spacing (see cellLayoutLost)
        const rowProperties = [];
        // Each kept row's table property exceptions (w:tblPrEx, ECMA-376 17.4.61): the table
        // properties that row has in place of its table's, as Word writes when two tables with
        // different borders are joined or rows are pasted from another table
        const rowExceptions = [];
        // The numbers of the deleted rows before each kept row, and after the last one
        const deletedRows = [[]];
        let rowNumber = 0;
        for (const tr of this.contentChildren(tbl)) {
            if (tr.localName !== 'tr') continue;
            rowNumber++;
            const trPr = childElement(tr, 'trPr');
            if (tableRowDeleted(trPr)) {
                deletedRows[deletedRows.length - 1].push(rowNumber);
                continue;
            }
            const tcs = this.contentChildren(tr).filter(tc => tc.localName === 'tc');
            const groups = horizontalMerges(tcs);
            cellElements.push(groups.map(group => group.map(position => tcs[position])));
            cellPositions.push(groups);
            rowNumbers.push(rowNumber);
            const tblPrEx = childElement(tr, 'tblPrEx');
            // A tracked change to the row's exceptions (w:tblPrExChange) is reported like one to its
            // w:trPr; its old values aren't read
            changedRows.push((Boolean(trPr) && ROW_REVISION_ELEMENTS.some(name => childElement(trPr, name))) ||
                (Boolean(tblPrEx) && Boolean(childElement(tblPrEx, 'tblPrExChange'))));
            tallRows.push(this.rowHeightLost(trPr));
            rowProperties.push(trPr);
            rowExceptions.push(tblPrEx);
            const tblHeader = trPr && childElement(trPr, 'tblHeader');
            headerRows.push(Boolean(tblHeader) && this.isOn(tblHeader));
            deletedRows.push([]);
            const cells = cellElements[cellElements.length - 1].map(group => this.parseTableCell(group));
            table.rows.push({ type: 'row', cells, ...this.rowGridSkips(trPr, cells, table.columnWidths.length) });
        }
        // A deleted row is reported at its first cell, in document order with the kept rows' findings
        const reportDeleted = rows => rows.forEach(number => {
            if (enterCell) enterCell(number, 1);
            this.addFinding('trackedChanges');
        });
        // Every row deleted: Word's Accept All removes the table
        if (rowNumber > 0 && table.rows.length === 0) {
            reportDeleted(deletedRows[0]);
            return null;
        }

        // Each cell's table style formatting, conditional formats included: its shading where the
        // cell sets none of its own, and the run properties its paragraphs take
        const formats = this.tableCellFormats(tblPr, table, headerRows);
        if (bodyLevel) {
            const repeated = this.repeatedHeaderRows(tblPr, headerRows);
            for (let i = 0; i < repeated; i++) table.rows[i].header = true;
        }
        table.rows.forEach((row, i) => row.cells.forEach((cell, j) => {
            const tcPr = childElement(cellElements[i][j][0], 'tcPr');
            if (cellFill(tcPr && childElement(tcPr, 'shd')) === undefined) cell.bgColor = formats[i][j].fill;
        }));

        // Each row's edges: the table's, with its own exceptions' w:tblBorders over them
        this.resolveCellBorders(table, rowExceptions.map(tblPrEx => this.rowBorders(edges, tblPrEx)), cellElements, formats);
        if (!table.rows.some(row => row.cells.some(cell => Object.values(cell.borders).some(Boolean)))) {
            table.border = 'borderNone';
        }

        const merges = verticalMerges(table);
        this.tableDepth = depth;
        // The cells' paragraphs and runs take this table's style (per cell, with the conditional
        // formats that apply to it); a nested table's cells take its own, and the outer table's
        // comes back after it
        const outerParagraph = this.tableParagraph;
        const outerRun = this.tableRun;
        const wholeTableParagraph = this.tableParagraphLayer(tblPr);
        this.tableParagraph = wholeTableParagraph;
        const wholeTableRun = this.tableRunLayer(tblPr);
        this.tableRun = wholeTableRun;
        const firstText = paragraphs => paragraphs.map(paragraphText).find(text => text.trim() !== '') || '';
        try {
            table.rows.forEach((row, i) => {
                reportDeleted(deletedRows[i]);
                row.cells.forEach((cell, j) => {
                    const discarded = !flattened && merges[i][j].joinsAbove;
                    // A cell of a nested table may be in a cell written empty: that stays so
                    const wasDiscarded = this.inDiscardedCell;
                    if (discarded) this.inDiscardedCell = true;
                    // A flattened table's cells and their shading aren't written, so its text keeps
                    // only the whole-table layer, as a table in a note does (see noteTableRun)
                    this.tableRun = flattened ? wholeTableRun : formats[i][j].run;
                    this.tableParagraph = flattened ? wholeTableParagraph : formats[i][j].paragraph;
                    try {
                        // Each w:tc's content, located at its own position. A cell joined by
                        // w:hMerge keeps a continuation's content after the first's, as Word's
                        // Merge Cells does, unless it shows nothing (Word writes them empty).
                        cell.blocks = [];
                        cellElements[i][j].forEach((tc, k) => {
                            if (enterCell) enterCell(rowNumbers[i], cellPositions[i][j][k] + 1);
                            const blocks = this.parseCellBlocks(tc);
                            const paragraphs = this.flattenToParagraphs(blocks);
                            if (k === 0 || !blocksShowNothing(blocks)) cell.blocks.push(...blocks);
                            // An inserted, deleted or merged cell, or a cell formatting change
                            const tcPr = childElement(tc, 'tcPr');
                            if (tcPr && CELL_REVISION_ELEMENTS.some(name => childElement(tcPr, name))) {
                                this.addFinding('trackedChanges', shortExample(firstText(paragraphs)));
                            }
                        });
                        cell.paragraphs = this.flattenToParagraphs(cell.blocks);
                        // The cell's own notes are located at its first w:tc
                        if (enterCell && cellElements[i][j].length > 1) enterCell(rowNumbers[i], cellPositions[i][j][0] + 1);
                        // Vertical text, written horizontally. A cell a vertical merge empties writes no text.
                        const tcPr = childElement(cellElements[i][j][0], 'tcPr');
                        const direction = tcPr && childElement(tcPr, 'textDirection');
                        if (!discarded && direction && VERTICAL_TEXT_DIRECTIONS.includes(direction.getAttribute('w:val')) &&
                            firstText(cell.paragraphs).trim() !== '') {
                            this.addFinding('verticalText', shortExample(firstText(cell.paragraphs)));
                        }
                    } finally {
                        this.inDiscardedCell = wasDiscarded;
                    }
                    // A flattened table's borders aren't written
                    if (!flattened && table.border !== 'borderNone') this.checkCellBorders(cell, merges[i][j], discarded);
                });
                // A row with an exact or tall minimum height, written at the height of its contents,
                // located at its first cell
                if (!flattened && tallRows[i]) {
                    if (enterCell) enterCell(rowNumbers[i], 1);
                    this.addFinding('rowHeights', shortExample(firstText(row.cells.flatMap(cell => cell.paragraphs))));
                }
                // The exceptions the row's cells can't be written with, located at its first cell
                if (!flattened) {
                    const written = row.cells.filter((cell, j) => !merges[i][j].joinsAbove);
                    for (const code of this.rowExceptionsLost(tblPr, rowExceptions[i], rowProperties[i], cellElements[i].flat())) {
                        if (enterCell) enterCell(rowNumbers[i], 1);
                        this.addFinding(code, shortExample(firstText(written.flatMap(cell => cell.paragraphs))));
                    }
                }
                // An inserted row, or a row formatting change, located at its first cell
                if (changedRows[i]) {
                    if (enterCell) enterCell(rowNumbers[i], 1);
                    this.addFinding('trackedChanges', shortExample(firstText(row.cells.flatMap(cell => cell.paragraphs))));
                }
            });
            reportDeleted(deletedRows[table.rows.length]);
            // Table-level notes are located at the table's first cell, with the first text of the
            // cells the generator writes
            const shown = table.rows.flatMap((row, i) => row.cells.filter((cell, j) => !merges[i][j].joinsAbove));
            const tableNote = code => {
                const location = enterCell ? (enterCell(1, 1), this.location) : startLocation;
                this.addFinding(code, shortExample(firstText(shown.flatMap(cell => cell.paragraphs))), location);
            };
            // A table written as a table that Word doesn't draw at the left margin, inline: the
            // <table> has no alignment, indent or position
            if (!flattened && this.tableMoved(tblPr)) tableNote('tablePlacement');
            // Its table style's header-row, first- or last-column or banded-row formatting that the
            // cells aren't written with: table properties and cell properties other than shading
            // and borders
            if (!flattened && this.tableStyleConditional(tblPr, formats)) tableNote('tableStyleConditional');
            // Cell margins, cell spacing, no-wrap or fit-text cells: the UDF's cells have none of them
            if (!flattened && this.cellLayoutLost(tblPr, rowProperties, cellElements.flat(2))) tableNote('cellLayout');
            // Table-level shading (w:tblPr/w:shd), which Word draws only in the cell spacing gaps
            // (MS-OE376 2.1.148): reported when a row whose exceptions don't override shading has
            // nonzero effective cell spacing
            const tableFill = tableShadingFill(tblPr && childElement(tblPr, 'shd'));
            if (!flattened && tableFill && table.rows.some((row, i) => {
                const tblPrEx = rowExceptions[i];
                return tableShadingFill(tblPrEx && childElement(tblPrEx, 'shd')) === undefined &&
                    this.rowCellSpacing(tblPr, tblPrEx, rowProperties[i]) > 0;
            })) tableNote('tableShading');
        } finally {
            this.tableDepth = depth - 1;
            this.tableParagraph = outerParagraph;
            this.tableRun = outerRun;
        }

        return table;
    }

    /**
     * How many rows Word repeats at the top of each page a table runs onto (Repeat as header row,
     * w:trPr/w:tblHeader): the kept rows (rows deleted as tracked changes are already left out)
     * from the first onwards while each has w:tblHeader on; a w:tblHeader row after a row without
     * one is an ordinary row. A floating table (w:tblpPr, text wrapping Around) repeats none, as
     * Word doesn't repeat its header rows.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {boolean[]} headerRows - Whether each kept row has w:tblHeader on
     * @returns {number}
     */
    repeatedHeaderRows(tblPr, headerRows) {
        if (tblPr && childElement(tblPr, 'tblpPr')) return 0;
        let count = 0;
        while (count < headerRows.length && headerRows[count]) count++;
        return count;
    }

    /**
     * Record a tableBorders finding for a cell whose border attributes can't describe its lines:
     * a line style with no documented equivalent was approximated as solid, or its edges draw
     * different lines and the heaviest was written for the whole cell (see cellBorderChoice)
     * @param {Object} cell - Parsed cell, with its borders and paragraphs
     * @param {{joinsAbove: boolean, joinsBelow: boolean}} merge - The cell's vertical merge
     * @param {boolean} discarded - Whether the generator writes the cell empty (it continues a merge)
     */
    checkCellBorders(cell, merge, discarded) {
        const { approximated, mixed } = cellBorderChoice(cell, merge);
        if (!approximated && !mixed) return;
        const text = discarded ? '' : cell.paragraphs.map(paragraphText).find(t => t.trim() !== '');
        this.addFinding('tableBorders', shortExample(text || ''));
    }

    /**
     * Read which edges a w:tblBorders or w:tcBorders sets, and the line each draws
     * @param {Element|null} borders - The w:tblBorders or w:tcBorders element
     * @param {Object<string,Array<string>>} edgeNames - Edge -> the element names that set it
     * @param {boolean} [keepNil=false] - Preserve w:val="nil" as NIL_BORDER (for conditional
     *   borders, so resolveCellBorders can distinguish nil from none on a shared edge)
     * @returns {Object<string,Object|symbol|null>} Only the edges it sets (an element without
     *   w:val sets none): null for no line (none, or nil unless keepNil), NIL_BORDER for nil
     *   when keepNil, else the line (see readBorderLine)
     */
    readBorders(borders, edgeNames, keepNil = false) {
        const set = {};
        if (!borders) return set;
        for (const [edge, names] of Object.entries(edgeNames)) {
            for (const name of names) {
                const border = childElement(borders, name);
                if (border && border.hasAttribute('w:val')) {
                    set[edge] = keepNil && border.getAttribute('w:val') === 'nil'
                        ? NIL_BORDER : this.readBorderLine(border);
                }
            }
        }
        return set;
    }

    /**
     * The line a border element (w:top, w:insideH...) draws
     * @param {Element} border - A border element with a w:val
     * @returns {{val: string, size: number, color: string}|null} null when w:val draws no line.
     *   size: w:sz in eighths of a point, 4 (½ pt) when missing or not a positive whole number.
     *   color: w:color as RRGGBB (upper case), or 'auto' when it is auto, missing or not a
     *   hex color. w:themeColor is not resolved.
     */
    readBorderLine(border) {
        const val = border.getAttribute('w:val');
        if (NO_BORDER_VALUES.includes(val)) return null;
        const sz = (border.getAttribute('w:sz') || '').trim();
        const size = /^\d+$/.test(sz) && Number(sz) > 0 ? Number(sz) : DEFAULT_BORDER_LINE.size;
        const color = (border.getAttribute('w:color') || '').trim();
        return { val, size, color: /^[0-9A-Fa-f]{6}$/.test(color) ? color.toUpperCase() : 'auto' };
    }

    /**
     * A table's style (w:tblStyle, else the default table style) with its w:basedOn chain applied
     * underneath it: the nearest style that sets each border edge, cell border edge, alignment,
     * indent, cell margin side, cell spacing, table layout, cell option (see readCellOptions), paragraph property, run property and the cell shading wins (tab stops and paragraph
     * border edges merge as in resolveStyle). Each conditional format (w:tblStylePr) resolves the
     * same way per type: the nearest style that sets each of its run properties, paragraph
     * properties, border edges, and its shading, wins; it has unapplied parts when any style in
     * the chain gives that type some. The band
     * sizes are the nearest style's that sets them.
     * Resolved once per style.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {{borders: Object<string,?Object>, cells: Object<string,?Object>,
     *   placement: {jc?: string, ind?: {w: number, type: string}}, cellMargins: Object<string,number>,
     *   cellSpacing: number|undefined, tableLayout: string|undefined,
     *   cellOptions: {margins: Object<string,number>, noWrap?: boolean, fitText?: boolean}, paragraph: Object, run: Object,
     *   cellFill: string|null|undefined, conditional: Object<string,Object>,
     *   bandSizes: {row?: number, col?: number}}|null} Only what the chain sets (see readBorders,
     *   readTablePlacement, readCellMargins, readTableWidth, readTableLayout, readCellOptions, readParagraphProperties, readRunProperties, cellFill,
     *   readConditionalFormats and readBandSizes); null without a styles part
     */
    resolvedTableStyle(tblPr) {
        if (!this.styles.loaded) return null;
        const tblStyle = tblPr && childElement(tblPr, 'tblStyle');
        const id = tblStyle && tblStyle.getAttribute('w:val');
        const definitions = this.styles.definitions.table;
        const styleId = definitions.has(id) ? id : this.styles.defaultTable;
        const resolved = this.styles.resolved.table;
        if (!resolved.has(styleId)) {
            const chain = [];
            for (let sid = styleId; definitions.has(sid) && !chain.includes(definitions.get(sid)); sid = definitions.get(sid).basedOn) {
                chain.unshift(definitions.get(sid));
            }
            resolved.set(styleId, {
                borders: Object.assign({}, ...chain.map(style => style.borders)),
                cells: Object.assign({}, ...chain.map(style => style.cellBorders)),
                placement: Object.assign({}, ...chain.map(style => style.placement)),
                cellMargins: Object.assign({}, ...chain.map(style => style.cellMargins)),
                cellSpacing: chain.reduce((spacing, style) => style.cellSpacing ?? spacing, undefined),
                tableLayout: chain.reduce((layout, style) => style.tableLayout ?? layout, undefined),
                cellOptions: {
                    margins: Object.assign({}, ...chain.map(style => style.cellOptions.margins)),
                    ...Object.fromEntries(['noWrap', 'fitText'].map(key =>
                        [key, chain.reduce((on, style) => style.cellOptions[key] ?? on, undefined)]))
                },
                paragraph: mergeParagraphLayers(chain.map(style => style.paragraph)),
                run: Object.assign({}, ...chain.map(style => style.run)),
                cellFill: chain.reduce((fill, style) => style.cellFill === undefined ? fill : style.cellFill, undefined),
                conditional: Object.fromEntries([...new Set(chain.flatMap(style => Object.keys(style.conditional)))]
                    .map(type => {
                        const formats = chain.map(style => style.conditional[type]).filter(Boolean);
                        return [type, {
                            run: Object.assign({}, ...formats.map(format => format.run)),
                            paragraph: mergeParagraphLayers(formats.map(format => format.paragraph)),
                            cellFill: formats.reduce((fill, format) => format.cellFill === undefined ? fill : format.cellFill, undefined),
                            borders: Object.assign({}, ...formats.map(format => format.borders)),
                            unapplied: formats.some(format => format.unapplied)
                        }];
                    })),
                bandSizes: Object.assign({}, ...chain.map(style => style.bandSizes))
            });
        }
        return resolved.get(styleId);
    }

    /**
     * The paragraph properties a table's style gives the paragraphs in its cells: its table style
     * (w:tblStyle, else the default table style) and that style's w:basedOn chain (see
     * resolvedTableStyle). In the style hierarchy (ECMA-376 17.7.2) they come after the document
     * defaults and before the paragraph style chain, so a paragraph style that sets a property
     * wins, the default paragraph style (Normal) included: no documented Word behavior (MS-OI29500)
     * says otherwise. A table cell's paragraphs also take the conditional formats' paragraph
     * properties (w:tblStylePr/w:pPr) that apply to it (see tableCellFormats); this whole-table
     * layer is what a flattened table's text keeps.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {Object} Only what the chain sets (see readParagraphProperties); {} without a styles part
     */
    tableParagraphLayer(tblPr) {
        const style = this.resolvedTableStyle(tblPr);
        return style ? style.paragraph : {};
    }

    /**
     * The run properties a table's style gives the runs in its cells: its table style's w:rPr,
     * resolved like its paragraph properties (see tableParagraphLayer). They come after the
     * document defaults and before the paragraph style chain (ECMA-376 17.7.2), and its toggle
     * properties toggle with the paragraph and character styles' (see parseRunFormatting).
     * A table cell's runs also take the conditional formats that apply to it (see
     * tableCellFormats); this whole-table layer is what a table's text written as text keeps
     * (see noteTableRun).
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {Object} Only what the chain sets (see readRunProperties); {} without a styles part
     */
    tableRunLayer(tblPr) {
        const style = this.resolvedTableStyle(tblPr);
        return style ? style.run : {};
    }

    /**
     * The table style formatting of each cell of a parsed table: its style's whole-table run
     * properties and cell shading (through its w:basedOn chain, see resolvedTableStyle), then the
     * conditional formats (w:tblStylePr) that apply to the cell, layered in CONDITIONAL_FORMAT_ORDER.
     * Which apply comes from the table's w:tblLook (see tableLook): firstRow for the first kept row
     * (deleted rows are already left out) and the header rows (w:tblHeader) right after it, as
     * Word styles a multi-row header; lastRow for the last kept row; firstCol and lastCol for the
     * first and last cell of each row; band1Horz and band2Horz alternate over the rows outside an
     * enabled first and last row, w:tblStyleRowBandSize rows per band, when horizontal banding is
     * on, band1Vert and band2Vert the same over the grid columns a cell starts at (after the row's
     * w:gridBefore and the w:gridSpan of the cells before it; w:tblStyleColBandSize); nwCell,
     * neCell, swCell and seCell where both their row and column apply. A band size of 0 turns that
     * banding off.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Object} table - The parsed table
     * @param {boolean[]} [headerRows] - Whether each of its rows repeats as a header row
     * The conditional formats' paragraph properties layer over the style's whole-table ones the
     * same way, and their borders give the cell's edges by region (see conditionalCellBorders).
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Object} table - The parsed table
     * @param {boolean[]} [headerRows] - Whether each of its rows repeats as a header row
     * @returns {Array<Array<{run: Object, paragraph: Object, fill: string|null,
     *   borders: Object<string,?Object>, types: string[]}>>} Per row, per cell: run, the table
     *   style run layer of its paragraphs (see parseRunFormatting); paragraph, the table style
     *   paragraph layer of its paragraphs (see parseParagraph); fill, its shading where it sets
     *   none of its own ('#' and the fill, null for none); borders, the cell edges its conditional
     *   formats set (see conditionalCellBorders); types, the conditional formats the style defines
     *   that apply to it
     */
    tableCellFormats(tblPr, table, headerRows = []) {
        const style = this.resolvedTableStyle(tblPr);
        if (!style) return table.rows.map(row => row.cells.map(() => ({ run: {}, paragraph: {}, fill: null, borders: {}, borderLayers: {}, types: [] })));
        const look = this.tableLook(tblPr);
        const sizes = Object.assign({ row: 1, col: 1 }, style.bandSizes, this.readBandSizes(tblPr));
        // Which band an index past the header falls in: 1 or 2, 0 with banding off
        const band = (index, size) => size > 0 ? Math.floor(index / size) % 2 + 1 : 0;
        const lastRowIndex = table.rows.length - 1;
        // The rows firstRow covers: the first, and the header rows that follow it
        let headers = 1;
        while (headers < table.rows.length && headerRows[headers - 1] && headerRows[headers]) headers++;
        // Which band instance an index past the header falls in (see conditionalCellBorders)
        const bandIndex = (index, size) => Math.floor(index / size);
        const cells = table.rows.map((row, i) => {
            let column = row.gridBefore || 0;
            return row.cells.map((cell, j) => {
                const start = column;
                column += Math.max(1, cell.colspan || 1);
                const firstRow = look.firstRow && i < headers;
                const lastRow = look.lastRow && i === lastRowIndex;
                const firstCol = look.firstColumn && j === 0;
                const lastCol = look.lastColumn && j === row.cells.length - 1;
                const rowBand = look.noHBand || firstRow || lastRow ? 0 : band(i - (look.firstRow ? headers : 0), sizes.row);
                const colBand = look.noVBand || firstCol || lastCol ? 0 : band(start - (look.firstColumn ? 1 : 0), sizes.col);
                const applies = {
                    band1Horz: rowBand === 1,
                    band2Horz: rowBand === 2,
                    band1Vert: colBand === 1,
                    band2Vert: colBand === 2,
                    firstCol, lastCol, firstRow, lastRow,
                    nwCell: firstRow && firstCol,
                    neCell: firstRow && lastCol,
                    swCell: lastRow && firstCol,
                    seCell: lastRow && lastCol
                };
                const types = CONDITIONAL_FORMAT_ORDER.filter(type => applies[type] && style.conditional[type]);
                const formats = types.map(type => style.conditional[type]);
                // The region of each format that applies: the cells with the same key share it
                const rowBandKey = rowBand ? bandIndex(i - (look.firstRow ? headers : 0), sizes.row) : null;
                const colBandKey = colBand ? bandIndex(start - (look.firstColumn ? 1 : 0), sizes.col) : null;
                const regions = Object.fromEntries(types.map(type => [type,
                    type === 'band1Horz' || type === 'band2Horz' ? rowBandKey
                        : type === 'band1Vert' || type === 'band2Vert' ? colBandKey
                            : ROW_REGION_FORMATS.includes(type) || COLUMN_REGION_FORMATS.includes(type) ? 0
                                : `${i},${j}`]));
                return {
                    run: Object.assign({}, style.run, ...formats.map(format => format.run)),
                    paragraph: mergeParagraphLayers([style.paragraph, ...formats.map(format => format.paragraph)]),
                    fill: formats.reduce((fill, format) => format.cellFill === undefined ? fill : format.cellFill, style.cellFill) || null,
                    types,
                    regions,
                    span: [start, column]
                };
            });
        });
        cells.forEach((row, i) => row.forEach((cell, j) => {
            Object.assign(cell, this.conditionalCellBorders(style, cells, i, j));
        }));
        // The regions and grid spans only serve the borders
        cells.forEach(row => row.forEach(cell => {
            delete cell.regions;
            delete cell.span;
        }));
        return cells;
    }

    /**
     * The edges of a table cell that the borders (w:tcPr/w:tcBorders) of its table style's
     * conditional formats set, layered in CONDITIONAL_FORMAT_ORDER, a later format winning edge by
     * edge. A format's top, left, bottom and right are the outer edges of the region it covers,
     * and its insideH and insideV the edges between the cells inside it (ECMA-376 17.4.39 on
     * w:tblBorders, which w:tcBorders in a w:tblStylePr follows for its region): a cell's edge is
     * inside the region when the cells across its whole edge are covered by the same format and
     * the same band; when only part of a wide cell's horizontal edge is covered, neither insideH
     * nor the outer edge is set on the wide cell, leaving the partial edge on the narrower covered
     * cells as in resolveCellBorders.
     * A header row (firstRow, with the header rows after it), a last row and a row band are
     * regions of whole rows: the cell to the left or right of one of its cells is in it, and a
     * cell above or below is when it overlaps its grid columns and is covered too. A first or last
     * column and a column band are regions down the whole table, of the cells covered. A corner
     * cell is a region of its own, so all its edges are outer edges.
     * @param {Object} style - The resolved table style (see resolvedTableStyle)
     * @param {Array<Array<{types: string[], regions: Object<string,*>, span: number[]}>>} cells -
     *   Each cell's formats, the region of each (a key the cells of one region share) and its grid
     *   columns [start, end)
     * @param {number} i - The cell's row
     * @param {number} j - The cell's index in its row
     * @returns {{borders: Object<string,Object|symbol|null>, borderLayers: Object<string,number>}}
     *   Only the cell edges (top, left, bottom, right) a format sets: null for none, NIL_BORDER
     *   for nil, else the line (see readBorderLine), with each edge's conditional format rank
     */
    conditionalCellBorders(style, cells, i, j) {
        const cell = cells[i][j];
        const covers = (other, type) => Boolean(other) && type in other.regions && other.regions[type] === cell.regions[type];
        const [start, end] = cell.span;
        const horizontal = (row, type) => {
            let covered = 0;
            for (const other of cells[row] || []) {
                if (other.span[0] < end && start < other.span[1] && covers(other, type)) {
                    covered += Math.min(other.span[1], end) - Math.max(other.span[0], start);
                }
            }
            return covered === end - start ? 'inside' : covered === 0 ? 'outside' : null;
        };
        const borders = {};
        const borderLayers = {};
        for (const type of cell.types) {
            const layer = CONDITIONAL_FORMAT_ORDER.indexOf(type) + 1;
            const set = style.conditional[type].borders;
            const sides = {
                top: horizontal(i - 1, type),
                bottom: horizontal(i + 1, type),
                left: covers(cells[i][j - 1], type) ? 'inside' : 'outside',
                right: covers(cells[i][j + 1], type) ? 'inside' : 'outside'
            };
            for (const edge of Object.keys(CELL_EDGES)) {
                if (!sides[edge]) continue;
                const name = sides[edge] === 'inside' ? (edge === 'top' || edge === 'bottom' ? 'insideH' : 'insideV') : edge;
                if (name in set) {
                    borders[edge] = set[name];
                    borderLayers[edge] = layer;
                }
            }
        }
        return { borders, borderLayers };
    }

    /**
     * Read the alignment (w:jc) and indent (w:tblInd) a table's or table style's w:tblPr sets
     * @param {Element|null} tblPr - The w:tblPr
     * @returns {{jc?: string, ind?: {w: number, type: string}}} Only what it sets: jc is the
     *   w:jc w:val; ind is the w:tblInd width in twips (0 when missing or not a whole number) and
     *   its w:type (dxa when missing)
     */
    readTablePlacement(tblPr) {
        const placement = {};
        const jc = tblPr && childElement(tblPr, 'jc');
        if (jc && jc.hasAttribute('w:val')) placement.jc = jc.getAttribute('w:val');
        const ind = tblPr && childElement(tblPr, 'tblInd');
        if (ind) {
            const w = (ind.getAttribute('w:w') || '').trim();
            placement.ind = { w: /^-?\d+$/.test(w) ? Number(w) : 0, type: ind.getAttribute('w:type') || 'dxa' };
        }
        return placement;
    }

    /**
     * Whether Word draws a table somewhere other than at the left margin, inline with the text
     * (see tablePlacement): its alignment, resolved through its table style chain to its own
     * w:tblPr (see resolvedTableStyle), is center, right or end; its indent, resolved the same
     * way, is a dxa width more than TABLE_INDENT_TOLERANCE from 0 (nil is 0; pct and auto aren't
     * read); or it floats (w:tblpPr)
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {boolean}
     */
    tableMoved(tblPr) {
        if (tblPr && childElement(tblPr, 'tblpPr')) return true;
        const style = this.resolvedTableStyle(tblPr);
        const { jc, ind } = Object.assign({}, style && style.placement, this.readTablePlacement(tblPr));
        if (MOVED_TABLE_ALIGNMENTS.includes(jc)) return true;
        return Boolean(ind) && ind.type === 'dxa' && Math.abs(ind.w) > TABLE_INDENT_TOLERANCE;
    }

    /**
     * The conditional formats (w:tblStylePr) a table style defines, by w:type (the first of each
     * type): the run properties of its w:rPr, the paragraph properties of its w:pPr, the shading
     * of its w:tcPr/w:shd, the borders of its w:tcPr/w:tcBorders (all six edges: insideH and
     * insideV are the edges between the cells of the region it covers, see conditionalCellBorders),
     * and whether it sets anything the converter doesn't apply (a non-empty w:tblPr, or a w:tcPr
     * child other than w:shd and w:tcBorders, such as w:vAlign or w:tcMar). One that sets nothing
     * is left out.
     * @param {Element} style - The w:style
     * @returns {Object<string,{run: Object, paragraph: Object, cellFill: string|null|undefined,
     *   borders: Object<string,?Object>, unapplied: boolean}>} run: see readRunProperties;
     *   paragraph: see readParagraphProperties; cellFill: see cellFill; borders: see readBorders
     */
    readConditionalFormats(style) {
        const formats = {};
        for (const tblStylePr of childElements(style, 'tblStylePr')) {
            const type = tblStylePr.getAttribute('w:type');
            if (!type || type in formats) continue;
            const rPr = childElement(tblStylePr, 'rPr');
            const pPr = childElement(tblStylePr, 'pPr');
            const tcPr = childElement(tblStylePr, 'tcPr');
            const format = {
                run: this.readRunProperties(rPr),
                paragraph: this.readParagraphProperties(pPr),
                cellFill: cellFill(tcPr && childElement(tcPr, 'shd')),
                borders: this.readBorders(tcPr && childElement(tcPr, 'tcBorders'), TABLE_EDGES, true),
                unapplied: UNAPPLIED_CONDITIONAL_PARTS.some(name => {
                    const part = childElement(tblStylePr, name);
                    return Boolean(part) && part.firstElementChild !== null;
                }) || (Boolean(tcPr) && childElements(tcPr).some(child => !APPLIED_CONDITIONAL_CELL_PARTS.includes(child.localName)))
            };
            if ((rPr && rPr.firstElementChild) || (pPr && pPr.firstElementChild) || format.cellFill !== undefined ||
                Object.keys(format.borders).length > 0 || format.unapplied) formats[type] = format;
        }
        return formats;
    }

    /**
     * How many rows and columns a table style's or table's bands span (w:tblStyleRowBandSize,
     * w:tblStyleColBandSize in its w:tblPr)
     * @param {Element|null} tblPr - The w:tblPr
     * @returns {{row?: number, col?: number}} Only what it sets as a whole number of 0 or more
     */
    readBandSizes(tblPr) {
        const sizes = {};
        for (const [key, name] of [['row', 'tblStyleRowBandSize'], ['col', 'tblStyleColBandSize']]) {
            const el = tblPr && childElement(tblPr, name);
            const val = el && (el.getAttribute('w:val') || '').trim();
            if (val && /^\d+$/.test(val)) sizes[key] = Number(val);
        }
        return sizes;
    }

    /**
     * Which of a table style's conditional formats a table turns on (its w:tblLook, ECMA-376
     * 17.4.56): each flag's attribute (w:firstRow, w:lastRow, w:firstColumn, w:lastColumn,
     * w:noHBand, w:noVBand) when present, else its bit in the hex w:val (see TABLE_LOOK_BITS),
     * else off. A table with no w:tblLook, or one that gives neither, has Word's default look
     * 04A0 (MS-OI29500 2.1.160): header row, first column and horizontal banding on.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {Object<string,boolean>} Each TABLE_LOOK_BITS flag
     */
    tableLook(tblPr) {
        const look = tblPr && childElement(tblPr, 'tblLook');
        const val = look && (look.getAttribute('w:val') || '').trim();
        const bits = val && /^[0-9A-Fa-f]{1,4}$/.test(val) ? parseInt(val, 16) : null;
        const flags = Object.keys(TABLE_LOOK_BITS);
        if (!look || (bits === null && !flags.some(flag => look.hasAttribute(`w:${flag}`)))) {
            return Object.fromEntries(flags.map(flag => [flag, (WORD_DEFAULT_TABLE_LOOK & TABLE_LOOK_BITS[flag]) !== 0]));
        }
        return Object.fromEntries(flags.map(flag => [flag, look.hasAttribute(`w:${flag}`)
            ? this.isOn(look, `w:${flag}`)
            : bits !== null && (bits & TABLE_LOOK_BITS[flag]) !== 0]));
    }

    /**
     * Whether a conditional format (w:tblStylePr) of a table's style that applies to one of its
     * cells (see tableCellFormats) sets something the cells aren't written with: table
     * properties, or cell properties other than shading and borders, such as w:vAlign or w:tcMar
     * (see readConditionalFormats). Its run and paragraph properties, shading and borders are
     * applied.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Array<Array<{types: string[]}>>} formats - Its cells' formats (see tableCellFormats)
     * @returns {boolean}
     */
    tableStyleConditional(tblPr, formats) {
        const style = this.resolvedTableStyle(tblPr);
        return Boolean(style) && formats.some(row => row.some(cell => cell.types.some(type => style.conditional[type].unapplied)));
    }

    /**
     * The line each of a table's six edges draws: its table style (w:tblStyle, else the default
     * table style) with its w:basedOn chain, then the table's own w:tblBorders. The nearest
     * layer that sets an edge wins, and an edge nothing sets has no line. Without a styles
     * part the style layer is unknown, so every edge has Word's default line (single, ½ pt,
     * auto) unless the table sets it.
     * The style's cell borders (its w:tcPr/w:tcBorders, through the same chain) are returned
     * apart: they apply to every cell, over the table's edges. Conditional borders
     * (w:tblStylePr/w:tcPr/w:tcBorders) apply over both, per cell (see conditionalCellBorders).
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {{top: ?Object, left: ?Object, bottom: ?Object, right: ?Object, insideH: ?Object,
     *   insideV: ?Object, cells: Object<string,?Object>}} Each edge's line (see readBorderLine), or
     *   null for none. cells: only the cell edges the style sets
     */
    tableBorders(tblPr) {
        let base;
        let cells = {};
        const style = this.resolvedTableStyle(tblPr);
        if (style) {
            ({ borders: base, cells } = style);
        } else {
            base = Object.fromEntries(Object.keys(TABLE_EDGES).map(edge => [edge, DEFAULT_BORDER_LINE]));
        }

        const own = this.readBorders(tblPr && childElement(tblPr, 'tblBorders'), TABLE_EDGES);
        const edges = Object.assign({}, base, own);
        for (const edge of Object.keys(TABLE_EDGES)) edges[edge] = edges[edge] || null;
        edges.cells = cells;
        return edges;
    }

    /**
     * The line each of a row's six table edges draws: its table's (see tableBorders), with the
     * edges its table property exceptions' w:tblBorders (w:tr/w:tblPrEx, ECMA-376 17.4.61) set over
     * them, edge by edge, as a table's own w:tblBorders sets them over its style's
     * @param {Object} edges - The table's edges (see tableBorders)
     * @param {Element|null} tblPrEx - The row's w:tblPrEx
     * @returns {Object} The row's edges, the table's own object when the row sets none
     */
    rowBorders(edges, tblPrEx) {
        const own = this.readBorders(tblPrEx && childElement(tblPrEx, 'tblBorders'), TABLE_EDGES);
        return Object.keys(own).length === 0 ? edges : Object.assign({}, edges, own);
    }

    /**
     * Effective cell spacing for a table row, in twips: the row's own w:trPr/w:tblCellSpacing,
     * else its exceptions' w:tblPrEx/w:tblCellSpacing, else the table's w:tblPr/w:tblCellSpacing,
     * else its table style chain's, else 0.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Element|null} tblPrEx - The row's w:tblPrEx
     * @param {Element|null} trPr - The row's w:trPr
     * @returns {number}
     */
    rowCellSpacing(tblPr, tblPrEx, trPr) {
        const style = this.resolvedTableStyle(tblPr);
        const tableSpacing = this.readCellSpacing(tblPr && childElement(tblPr, 'tblCellSpacing')) ??
            (style ? style.cellSpacing : undefined) ?? 0;
        return this.readCellSpacing(trPr && childElement(trPr, 'tblCellSpacing')) ??
            this.readCellSpacing(tblPrEx && childElement(tblPrEx, 'tblCellSpacing')) ??
            tableSpacing;
    }

    /**
     * The notes for a row's table property exceptions (w:tr/w:tblPrEx) that the UDF can't keep,
     * in order (its borders are applied, see rowBorders; its w:tblW, w:tblLayout and w:tblLook
     * aren't reported: the widths come from the grid, and the look only drives conditional
     * formatting, see tableStyleConditional):
     * - tablePlacement: its w:jc or w:tblInd moves the row from where its table is. The table's
     *   alignment and indent resolve as in tableMoved; the row's are those with its own over them.
     *   Center differs from right or end, and either from left (start, both or none). Indents
     *   are compared only between left-aligned rows, as dxa widths (nil is 0; pct and auto aren't
     *   read) more than TABLE_INDENT_TOLERANCE apart.
     * - cellLayout: its w:tblCellSpacing differs from the table's (its own, else its style
     *   chain's, else 0), unless the row's w:trPr sets its own; or its w:tblCellMar gives a cell
     *   of the row a margin on some side more than CELL_MARGIN_TOLERANCE from the one it has
     *   without the exception (resolved as in cellLayoutLost).
     * - tableShading: its w:shd has a fill (see tableShadingFill) and the row has nonzero
     *   effective cell spacing, where Word draws row shading (MS-OI29500 2.1.142).
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Element|null} tblPrEx - The row's w:tblPrEx
     * @param {Element|null} trPr - The row's w:trPr
     * @param {Array<Element>} tcs - The row's w:tc elements
     * @returns {string[]} Finding codes
     */
    rowExceptionsLost(tblPr, tblPrEx, trPr, tcs) {
        if (!tblPrEx) return [];
        const codes = [];
        const style = this.resolvedTableStyle(tblPr);

        const own = this.readTablePlacement(tblPrEx);
        if (own.jc !== undefined || own.ind !== undefined) {
            const tablePlacement = Object.assign({}, style && style.placement, this.readTablePlacement(tblPr));
            const rowPlacement = Object.assign({}, tablePlacement, own);
            const side = ({ jc }) => jc === 'center' ? 'center' : MOVED_TABLE_ALIGNMENTS.includes(jc) ? 'right' : 'left';
            const indent = ({ ind }) => !ind ? 0 : ind.type === 'dxa' ? ind.w : ind.type === 'nil' ? 0 : undefined;
            const [tableIndent, rowIndent] = [indent(tablePlacement), indent(rowPlacement)];
            if (side(rowPlacement) !== side(tablePlacement) || (side(rowPlacement) === 'left' &&
                tableIndent !== undefined && rowIndent !== undefined && Math.abs(rowIndent - tableIndent) > TABLE_INDENT_TOLERANCE)) {
                codes.push('tablePlacement');
            }
        }

        const tableSpacing = this.readCellSpacing(tblPr && childElement(tblPr, 'tblCellSpacing')) ??
            (style ? style.cellSpacing : undefined) ?? 0;
        const trSpacing = this.readCellSpacing(trPr && childElement(trPr, 'tblCellSpacing'));
        const spacing = this.readCellSpacing(childElement(tblPrEx, 'tblCellSpacing'));
        const spacingLost = spacing !== undefined && spacing !== tableSpacing && trSpacing === undefined;
        const margins = this.readCellMargins(childElement(tblPrEx, 'tblCellMar'));
        const styleCells = style ? style.cellOptions : { margins: {} };
        const tableMargins = Object.assign({}, DEFAULT_CELL_MARGINS, style && style.cellMargins,
            this.readCellMargins(tblPr && childElement(tblPr, 'tblCellMar')));
        const marginsLost = Object.keys(margins).length > 0 && tcs.some(tc => {
            const cellMargins = this.readCellOptions(childElement(tc, 'tcPr')).margins;
            const without = Object.assign({}, tableMargins, styleCells.margins, cellMargins);
            const withException = Object.assign({}, tableMargins, margins, styleCells.margins, cellMargins);
            return Object.keys(DEFAULT_CELL_MARGINS).some(side => Math.abs(withException[side] - without[side]) > CELL_MARGIN_TOLERANCE);
        });
        if (spacingLost || marginsLost) codes.push('cellLayout');

        if ((trSpacing ?? spacing ?? tableSpacing) > 0 && tableShadingFill(childElement(tblPrEx, 'shd'))) {
            codes.push('tableShading');
        }
        return codes;
    }

    /**
     * The margins a w:tcMar or w:tblCellMar sets, in twips, by side (see CELL_MARGIN_SIDES): each
     * side's width as readTableWidth reads it. A side it leaves out, or whose width can't be read, isn't set.
     * @param {Element|null} margins - The w:tcMar or w:tblCellMar
     * @returns {Object<string,number>} Only the sides it sets
     */
    readCellMargins(margins) {
        const set = {};
        if (!margins) return set;
        for (const [side, names] of Object.entries(CELL_MARGIN_SIDES)) {
            for (const name of names) {
                const width = this.readTableWidth(childElement(margins, name));
                if (width !== undefined) set[side] = width;
            }
        }
        return set;
    }

    /**
     * A cell spacing measurement (w:tblCellSpacing, ST_TblWidth), in twips: as readTableWidth,
     * except explicit w:type="auto" or "pct" resolve to 0 instead of inheriting an outer layer
     * (MS-OI29500 2.1.153).
     * @param {Element|null} el - The w:tblCellSpacing element
     * @returns {number|undefined}
     */
    readCellSpacing(el) {
        if (!el) return undefined;
        const type = el.getAttribute('w:type') || 'dxa';
        if (type === 'auto' || type === 'pct') return 0;
        return this.readTableWidth(el);
    }

    /**
     * A table measurement (ST_TblWidth: a cell margin, w:tblCellSpacing), in twips: its w:w when
     * its w:type is dxa or missing, 0 when its w:type is nil. A pct or auto width, and a w:w that
     * can't be read, give nothing.
     * @param {Element|null} el - The element, with w:w and w:type
     * @returns {number|undefined}
     */
    readTableWidth(el) {
        if (!el) return undefined;
        const type = el.getAttribute('w:type') || 'dxa';
        if (type === 'nil') return 0;
        if (type !== 'dxa') return undefined;
        const points = this.measureToPoints(el.getAttribute('w:w'));
        return points === null ? undefined : Math.round(points * 20);
    }

    /**
     * A table's layout algorithm (w:tblLayout w:type): fixed or autofit
     * @param {Element|null} tblPr - The w:tblPr of a table or table style
     * @returns {string|undefined} Nothing when it sets none
     */
    readTableLayout(tblPr) {
        const layout = tblPr && childElement(tblPr, 'tblLayout');
        const type = layout && layout.getAttribute('w:type');
        return type === 'fixed' || type === 'autofit' ? type : undefined;
    }

    /**
     * The cell layout a w:tcPr sets that is only reported (cellLayout): its margins (w:tcMar, see
     * readCellMargins), and whether Don't wrap text (w:noWrap) and Fit text (w:tcFitText) are on
     * @param {Element|null} tcPr - The w:tcPr of a cell or a table style
     * @returns {{margins: Object<string,number>, noWrap?: boolean, fitText?: boolean}} noWrap and
     *   fitText only when it sets them
     */
    readCellOptions(tcPr) {
        const options = { margins: this.readCellMargins(tcPr && childElement(tcPr, 'tcMar')) };
        for (const [key, name] of [['noWrap', 'noWrap'], ['fitText', 'tcFitText']]) {
            const flag = tcPr && childElement(tcPr, name);
            if (flag) options[key] = this.isOn(flag);
        }
        return options;
    }

    /**
     * Whether a table's cells are laid out in a way the UDF's cells can't be (see cellLayout):
     * - a cell's margin on a side differs from Word's default (DEFAULT_CELL_MARGINS) by more than
     *   CELL_MARGIN_TOLERANCE twips. Each side resolves through the table style chain's
     *   w:tblCellMar (see resolvedTableStyle), then the table's own, then the style chain's cell
     *   margins (its w:tcPr/w:tcMar), then the cell's own w:tcMar, the nearest that sets it
     *   winning, so a cell's own margin at the default overrides the table's;
     * - a row has cell spacing above 0: its own w:trPr/w:tblCellSpacing, else the table's, else
     *   its table style chain's;
     * - a cell has Fit text (w:tcFitText) on, or Don't wrap text (w:noWrap) in a table whose
     *   layout (w:tblLayout, the table's own, else its style chain's) isn't fixed: Word applies
     *   no-wrap only when it fits the columns to their contents. Each is the cell's own, else its
     *   table style chain's (w:tcPr).
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Array<Element|null>} rowProperties - Its kept rows' w:trPr
     * @param {Array<Element>} cells - Its kept rows' w:tc elements
     * @returns {boolean}
     */
    cellLayoutLost(tblPr, rowProperties, cells) {
        const style = this.resolvedTableStyle(tblPr);
        const tableSpacing = this.readCellSpacing(tblPr && childElement(tblPr, 'tblCellSpacing')) ??
            (style ? style.cellSpacing : undefined) ?? 0;
        if (rowProperties.some(trPr => (this.readCellSpacing(trPr && childElement(trPr, 'tblCellSpacing')) ?? tableSpacing) > 0)) {
            return true;
        }
        const fixed = (this.readTableLayout(tblPr) ?? (style ? style.tableLayout : undefined)) === 'fixed';
        const styleCells = style ? style.cellOptions : { margins: {} };
        const tableMargins = Object.assign({}, DEFAULT_CELL_MARGINS, style && style.cellMargins,
            this.readCellMargins(tblPr && childElement(tblPr, 'tblCellMar')), styleCells.margins);
        return cells.some(tc => {
            const own = this.readCellOptions(childElement(tc, 'tcPr'));
            const margins = Object.assign({}, tableMargins, own.margins);
            if (Object.keys(DEFAULT_CELL_MARGINS).some(side => Math.abs(margins[side] - DEFAULT_CELL_MARGINS[side]) > CELL_MARGIN_TOLERANCE)) {
                return true;
            }
            const on = key => own[key] ?? styleCells[key] ?? false;
            return on('fitText') || (!fixed && on('noWrap'));
        });
    }

    /**
     * Whether a table row has a height the converted row doesn't keep (see rowHeights): its
     * w:trPr/w:trHeight has w:hRule exact and a w:val more than 0, or w:hRule atLeast (the default
     * when there is none) and a w:val more than ROW_MIN_HEIGHT_TOLERANCE twips. auto, and a
     * missing, 0 or malformed w:val, are not. The UDF's <row> is written without a height.
     * @param {Element|null} trPr - The row's w:trPr
     * @returns {boolean}
     */
    rowHeightLost(trPr) {
        const trHeight = trPr && childElement(trPr, 'trHeight');
        if (!trHeight) return false;
        const points = this.measureToPoints(trHeight.getAttribute('w:val'));
        if (points === null || !(points > 0)) return false;
        const rule = trHeight.getAttribute('w:hRule') || 'atLeast';
        if (rule === 'exact') return true;
        return rule === 'atLeast' && points * 20 > ROW_MIN_HEIGHT_TOLERANCE;
    }

    /**
     * The grid columns a table row leaves out before its first cell (w:trPr/w:gridBefore) and
     * after its last (w:gridAfter), 0 when not set. They are clamped so the row never claims
     * more columns than the table grid has (MAX_TABLE_COLUMNS without a grid): gridBefore to the
     * columns its cells leave free, then gridAfter to what is left after both.
     * @param {Element|null} trPr - The row's w:trPr
     * @param {Array<Object>} cells - The row's parsed cells (their colspan is read)
     * @param {number} gridColumns - The table grid's number of columns, 0 without a grid
     * @returns {{gridBefore: number, gridAfter: number}}
     */
    rowGridSkips(trPr, cells, gridColumns) {
        const read = name => {
            const el = trPr && childElement(trPr, name);
            const value = el ? parseInt(el.getAttribute('w:val'), 10) : 0;
            return value > 0 ? value : 0;
        };
        const columns = gridColumns > 0 ? gridColumns : MAX_TABLE_COLUMNS;
        const used = cells.reduce((sum, cell) => sum + Math.max(1, cell.colspan || 1), 0);
        const gridBefore = Math.min(read('gridBefore'), Math.max(0, columns - used));
        const gridAfter = Math.min(read('gridAfter'), Math.max(0, columns - used - gridBefore));
        return { gridBefore, gridAfter };
    }

    /**
     * Give each cell of a parsed table the line each of its four edges draws, as cell.borders
     * (null for no line).
     * A cell's outer edges come from the table's top, bottom, left and right edges and the
     * edges between cells from insideH and insideV; an edge the table style's cell borders
     * set overrides that, an edge its conditional formats set overrides those (see
     * conditionalCellBorders), and an edge the cell's own w:tcBorders sets overrides all. An edge two
     * cells share then has a line when either cell's edge does, and the heavier of their lines
     * is set on both (see heavierBorderLine). Cells above and below each other share an edge
     * where their grid columns (w:gridSpan included) overlap; such a line is set on a cell only
     * when it runs along that cell's whole edge, so it doesn't reach past a narrower cell along
     * a wider one. A row's cells start after the grid columns it leaves out (row.gridBefore).
     * @param {Object} table - Parsed table, its rows' cells without borders yet
     * @param {Array<Object<string,?Object>>} rowEdges - Each row's table edges: the table's (see
     *   tableBorders), with the row's exceptions over them (see rowBorders). A row's cells take
     *   their edges from their own row's, so where a row with borders meets one without, the
     *   shared edge resolves like any two cells' edges.
     * @param {Array<Array<Array<Element>>>} cellElements - The w:tc elements of each cell, row by
     *   row: one, or several joined by w:hMerge, whose first gives the cell's edges but its right
     *   one, which comes from its last
     * @param {Array<Array<{borders: Object<string,?Object>}>>} [formats] - Each cell's table style
     *   formats (see tableCellFormats): the edges its conditional formats set
     */
    resolveCellBorders(table, rowEdges, cellElements, formats = []) {
        const { rows } = table;
        const columns = rows.map(row => {
            let column = row.gridBefore || 0;
            return row.cells.map(cell => {
                const start = column;
                column += Math.max(1, cell.colspan || 1);
                return [start, column];
            });
        });

        const edgeNames = Object.keys(CELL_EDGES);
        // Each shared edge is decided from the cells' own resolved edges (before propagation),
        // tracking each edge's cascade layer (0: table/style cell borders, 1..N: conditional
        // format order, Infinity: cell w:tcBorders) and whether a conditional w:val="nil" cleared it
        const own = rows.map((row, i) => row.cells.map((cell, j) => {
            const tcBorders = tc => {
                const tcPr = childElement(tc, 'tcPr');
                return this.readBorders(tcPr && childElement(tcPr, 'tcBorders'), CELL_EDGES);
            };
            const tcs = cellElements[i][j];
            const edges = rowEdges[i];
            const format = formats[i] && formats[i][j];
            const conditional = format ? format.borders : {};
            const conditionalLayers = (format && format.borderLayers) || {};
            const direct = tcBorders(tcs[0]);
            if (tcs.length > 1) {
                delete direct.right;
                const last = tcBorders(tcs[tcs.length - 1]);
                if ('right' in last) direct.right = last.right;
            }
            const raw = Object.assign({
                top: i === 0 ? edges.top : edges.insideH,
                right: j === row.cells.length - 1 ? edges.right : edges.insideV,
                bottom: i === rows.length - 1 ? edges.bottom : edges.insideH,
                left: j === 0 ? edges.left : edges.insideV
            }, edges.cells, conditional, direct);
            cell.borders = {};
            const cellOwn = {};
            for (const edge of edgeNames) {
                const nil = !(edge in direct) && raw[edge] === NIL_BORDER;
                const line = nil ? null : raw[edge];
                const layer = edge in direct ? Infinity : (edge in conditional ? (conditionalLayers[edge] || 1) : 0);
                cell.borders[edge] = line;
                cellOwn[edge] = { line, nil, layer };
            }
            return cellOwn;
        }));

        // A conditional w:val="nil" suppresses a shared edge when it wins the cascade over the
        // opposing cell's border (MS-OI29500 2.1.169); otherwise the heavier drawn line wins
        const resolveShared = (a, b) => {
            if ((a.nil && a.layer > b.layer) || (b.nil && b.layer > a.layer)) return { suppressed: true, line: null };
            const line = heavierBorderLine(a.line, b.line);
            return line ? { suppressed: false, line } : null;
        };

        rows.forEach((row, i) => row.cells.forEach((cell, j) => {
            const right = row.cells[j + 1];
            const vertical = right && resolveShared(own[i][j].right, own[i][j + 1].left);
            if (vertical) {
                cell.borders.right = right.borders.left = vertical.line;
            }
            if (i + 1 === rows.length) return;
            const [start, end] = columns[i][j];
            rows[i + 1].cells.forEach((below, k) => {
                const [belowStart, belowEnd] = columns[i + 1][k];
                const horizontal = belowStart < end && start < belowEnd &&
                    resolveShared(own[i][j].bottom, own[i + 1][k].top);
                if (!horizontal) return;
                if (horizontal.suppressed) {
                    // Clear both sides so a spanning cell doesn't draw over the suppressed segment;
                    // adjacent non-suppressed narrower cells keep their own edge
                    cell.borders.bottom = null;
                    below.borders.top = null;
                } else {
                    if (belowStart <= start && end <= belowEnd) cell.borders.bottom = horizontal.line;
                    if (start <= belowStart && belowEnd <= end) below.borders.top = horizontal.line;
                }
            });
        }));
    }

    /**
     * Parse a table cell's properties. Its content, and the table style's shading where the cell
     * sets none (see tableCellFormats), are added by parseTable. A cell joined by a horizontal
     * merge (see horizontalMerges) takes its first w:tc's properties, and spans the grid columns
     * of all of them (w:gridSpan included).
     * @param {Array<Element>} tcs - The cell's w:tc elements: one, or several joined by w:hMerge
     * @returns {Object} Parsed cell, without content
     */
    parseTableCell([tc, ...joined]) {
        const cell = {
            type: 'cell',
            blocks: [],
            paragraphs: [],
            colspan: 1,
            rowspan: 1,
            vAlign: 'top',
            bgColor: null
        };

        // Get cell properties
        const tcPr = childElement(tc, 'tcPr');
        if (tcPr) {
            // Grid span (colspan)
            const gridSpan = childElement(tcPr, 'gridSpan');
            if (gridSpan) {
                cell.colspan = parseInt(gridSpan.getAttribute('w:val') || '1');
            }

            // Vertical merge
            const vMerge = childElement(tcPr, 'vMerge');
            if (vMerge) {
                const val = vMerge.getAttribute('w:val');
                if (!val || val === 'continue') {
                    cell.vMergeContinue = true;
                } else if (val === 'restart') {
                    cell.vMergeStart = true;
                }
            }

            // Vertical alignment
            const vAlign = childElement(tcPr, 'vAlign');
            if (vAlign) {
                cell.vAlign = vAlign.getAttribute('w:val') || 'top';
            }

            // Background color: the cell's own shading wins over its table style's (see parseTable);
            // an "auto" or missing fill is none
            const fill = cellFill(childElement(tcPr, 'shd'));
            if (fill !== undefined) cell.bgColor = fill;
        }

        if (joined.length > 0) {
            cell.colspan = [tc, ...joined].reduce((sum, el) => sum + Math.max(1, this.parseTableCell([el]).colspan || 1), 0);
        }

        return cell;
    }

    /**
     * Parse the content of a cell of the table being parsed (at this.tableDepth): its paragraphs
     * and the tables nested in it, in document order. A nested table past MAX_TABLE_DEPTH is
     * flattened into the cell's paragraphs in reading order, and reported.
     * @param {Element} tc - The table cell element
     * @returns {Array<Object>} Parsed paragraphs and tables
     */
    parseCellBlocks(tc) {
        const blocks = [];
        for (const block of this.parseBlocks(tc, true)) {
            if (block.type !== 'table' || this.tableDepth < MAX_TABLE_DEPTH) {
                blocks.push(block);
                continue;
            }
            const paragraphs = this.flattenToParagraphs([block]);
            const firstText = paragraphs.map(paragraphText).find(text => text.trim() !== '');
            this.addFinding('nestedTables', shortExample(firstText || ''));
            blocks.push(...paragraphs);
        }
        return blocks;
    }

    /**
     * Flatten parsed blocks to paragraphs, reading tables row by row, cell by cell
     * @param {Array<Object>} blocks - Parsed paragraphs and tables
     * @returns {Array<Object>} Paragraphs in reading order
     */
    flattenToParagraphs(blocks) {
        const paragraphs = [];

        for (const block of blocks) {
            if (block.type === 'paragraph') {
                paragraphs.push(block);
            } else if (block.type === 'table') {
                for (const row of block.rows) {
                    for (const cell of row.cells) {
                        // Cell paragraphs are already flattened, nested tables included
                        paragraphs.push(...cell.paragraphs);
                    }
                }
            }
        }

        return paragraphs;
    }

    /**
     * Map Word alignment value to UDF alignment
     * @param {string} val - Word alignment value
     * @returns {string} Alignment value
     */
    mapAlignment(val) {
        const alignments = {
            'left': 'left',
            'start': 'left',
            'center': 'center',
            'right': 'right',
            'end': 'right',
            'both': 'justify',
            'distribute': 'justify'
        };
        return alignments[val] || 'left';
    }

    /**
     * Convert twips to points
     * @param {string|number} twips - Value in twips
     * @returns {number} Value in points
     */
    twipsToPoints(twips) {
        return Math.round(parseInt(twips) / 20);
    }
}
