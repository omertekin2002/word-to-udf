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

// Namespace of Word's extended symbols (w16se:symEx), the mc:Choice of an emoji typed in a run
const EXTENDED_SYMBOL_NS = 'http://schemas.microsoft.com/office/word/2015/wordml/symex';

// Namespace of the character properties Word 2010 added (w14:textFill, w14:glow...)
const WORDML_2010_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

// Run formatting when neither styles.xml nor the run itself sets a property. The size is for a
// document without styles; with them it is STYLED_FONT_SIZE (see builtInFontSize)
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

// The size of text, in points, when a document has a styles part and nothing in it sets one: Word's own default
const STYLED_FONT_SIZE = 10;

// The run properties Word uses for complex-script text (Arabic, Hebrew) in place of those of the same
// run for other text: w:bCs, w:iCs, w:szCs and the w:cs font of w:rFonts (see parseRunFormatting)
const COMPLEX_SCRIPT_PROPERTIES = { boldCs: 'bold', italicCs: 'italic', fontSizeCs: 'fontSize', fontFamilyCs: 'fontFamily' };

// The ids a content control's w:storeItemID gives the document's own properties, by their parts
const PROPERTY_STORES = {
    'docProps/core.xml': '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}',
    'docProps/app.xml': '{6668398D-A668-4E3E-A5EB-62B293D839F1}'
};

// How small raised text (w:position) is, of the size of the text beside it, to be a superscript
const RAISED_TEXT_SIZE = 0.85;

// Letters of the complex scripts Word formats that way: Hebrew, Arabic and their presentation forms
const COMPLEX_SCRIPT_LETTER = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/;

// The theme font slots a w:rFonts w:asciiTheme may name for Latin text, and the theme font
// (a:majorFont or a:minorFont, ECMA-376 Part 1, 20.1.4.1.24 / 20.1.4.1.25) each resolves to
const THEME_FONT_SLOTS = { majorAscii: 'major', majorHAnsi: 'major', minorAscii: 'minor', minorHAnsi: 'minor' };

// Word's fixed highlighting palette (w:highlight w:val, ST_HighlightColor, ECMA-376 Part 1, 17.18.40)
const HIGHLIGHT_COLORS = {
    yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000',
    darkBlue: '000080', darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000',
    darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF'
};

// The preset colors of drawings (a:prstClr, ST_PresetColorVal, ECMA-376 Part 1, 20.1.10.47) that Word writes itself
const PRESET_COLORS = {
    black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080',
    silver: 'C0C0C0', navy: '000080', maroon: '800000', olive: '808000', purple: '800080', teal: '008080', lime: '00FF00',
    aqua: '00FFFF', cyan: '00FFFF', fuchsia: 'FF00FF', magenta: 'FF00FF', orange: 'FFA500'
};

// Text effects (Font > Effects): emboss, engrave (w:imprint), outline and shadow, on/off properties of a
// w:rPr the UDF has no attribute for. Text with one on, or with an emphasis mark (w:em), is written
// as plain text and reported (textEffects).
const TEXT_EFFECT_PROPERTIES = ['emboss', 'imprint', 'outline', 'shadow'];

// The text effects Word 2010 added (w14: elements of a w:rPr), by the property each sets: true when it
// draws something (see readWord2010Effects). Unlike the older ones, a later layer simply overrides them.
const WORD_2010_EFFECTS = { textOutline: 'w14Outline', shadow: 'w14Shadow', glow: 'w14Glow', reflection: 'w14Reflection', props3d: 'w14Bevel' };

// On/off properties that toggle, rather than override, between a character style and the
// styles under it (ECMA-376 Part 1, 17.7.3). Double strikethrough (w:dstrike) isn't
// one: unlike w:strike, the standard doesn't call it a toggle property (17.3.2.9), so a later
// layer simply overrides it. The text effects (TEXT_EFFECT_PROPERTIES) are toggle properties too.
const TOGGLE_PROPERTIES = ['bold', 'italic', 'boldCs', 'italicCs', 'strike', 'hidden', 'caps', 'smallCaps', ...TEXT_EFFECT_PROPERTIES];

// The w:uri of the compatibility options Word added to w:compat as w:compatSetting ([MS-DOCX] 2.3)
const WORD_COMPATIBILITY_URI = 'http://schemas.microsoft.com/office/word';

// The styles whose own properties Word ignores: a document always has them, and they set nothing (MS-OI29500,
// 17.7.4.17)
const EMPTY_STYLES = ['NoList', 'DefaultParagraphFont', 'TableNormal'];

// The run properties that decide only whether a run is reported, never how its text is written:
// character spacing, position, scale and fit text (characterSpacing), a character border (characterBorders),
// and the text effects and emphasis mark (textEffects)
const REPORTED_RUN_PROPERTIES = ['letterSpacing', 'baselineShift', 'textScale', 'fitText', 'characterBorder', 'emphasisMark',
    ...TEXT_EFFECT_PROPERTIES, ...Object.values(WORD_2010_EFFECTS), 'w14Fill'];

// From how transparent a text fill (w14:textFill) is, as a share, its letters can't be made out
const UNSEEN_TRANSPARENCY = 0.9;

// The indents a parsed paragraph has: points to a tenth, and the exact twips clampMarginIndents reads
const INDENT_PROPERTIES = ['leftIndent', 'rightIndent', 'firstLineIndent', 'leftIndentTwips', 'firstLineIndentTwips'];

// The paragraph measures Word also keeps in lines or characters (w:beforeLines, w:leftChars...), by the
// property that says a layer sets them so: they hold against a later layer's plain ones (see layParagraphLayers)
const UNIT_MEASURES = {
    linesBefore: ['spaceBefore'],
    linesAfter: ['spaceAfter'],
    charsLeft: ['leftIndent', 'leftIndentTwips'],
    charsRight: ['rightIndent'],
    charsFirst: ['firstLineIndent', 'firstLineIndentTwips']
};

// The font sizes and the alignment of the default paragraph style that give way to a table style's (see
// defaultStyleYields), in points
const YIELDING_FONT_SIZES = [11, 12];

// From where on in the written line, as a share of it, a position of a wider page's or column's layout has
// that layout scaled (see scaleWideLayout): a list's hanging indent or a short label's column fits either
// one, and as the letters aren't scaled, would no longer hold its text
const KEPT_LAYOUT = 1 / 3;
// How far scaling has to move something for it, in points: less, on a page a few millimetres wider such as
// Letter paper, changes little to see, and only what is past the edge is scaled
const LEAST_LAYOUT_SHIFT = 20;

// The least room the indents leave for a line, in points: less would break words letter by letter
const LEAST_LINE = 60;

// How much smaller than its own size a picture is made for its paragraph's indents, as a share, where the
// paragraph has text too; beyond that the indents give way
const LEAST_PICTURE_SHARE = 0.75;

// The least a column keeps when another is widened for its picture (see widenPictureColumns), in points
const LEAST_COLUMN = 36;

// How far a picture may reach past its room without being made smaller, in points: only rounding
const PICTURE_ROUNDING = 1;

// A picture made smaller by less than this share looks the same, and isn't reported (shrunkImages)
const SHOWN_SHRINKING = 0.05;

// The largest number a Word list level starts at (MS-DOC, LVLF iStartAt)
const MAX_LIST_NUMBER = 32767;

// How wide a list marker's character is, on average, in letter sizes: only for a marker aligned to end
// (or be centered) where the first line starts
const MARKER_CHARACTER_WIDTH = 0.5;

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

// Text that shows nothing to read: white space and the characters without a width
const BLANK_TEXT = /^[\s\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u206F]*$/;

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

// The color names a VML fillcolor may use, in place of #RRGGBB
const VML_COLORS = {
    black: '000000', silver: 'C0C0C0', gray: '808080', white: 'FFFFFF', maroon: '800000', red: 'FF0000', purple: '800080',
    fuchsia: 'FF00FF', green: '008000', lime: '00FF00', olive: '808000', yellow: 'FFFF00', navy: '000080', blue: '0000FF',
    teal: '008080', aqua: '00FFFF', window: 'FFFFFF', windowtext: '000000'
};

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
const NOTE_RUN_TYPES = ['text', 'tab', 'break', 'image', 'noteMark'];

// Font size of note text, in points, when neither the document defaults nor a style or the run gives one
const NOTE_FONT_SIZE = 10;

// Unicode text of the symbols Word writes as w:sym (Insert > Symbol, and check boxes), by
// lower-case font name and character code. Word writes w:char as hex, usually in the private
// use range F020-F0FF and sometimes as the plain 0020-00FF; both are looked up by the low byte.
// A code a table doesn't list has no equivalent and is left out (see symbolText).
const SYMBOL_FONTS = {
    // Symbol: every code in Unicode's MAPPINGS/VENDORS/ADOBE/symbol.txt (Adobe Symbol Encoding
    // to Unicode, table version 1.0, 2011-07-12), except the bracket, brace and integral pieces and
    // the arrow extenders it maps into the Corporate Use Subarea. The serif and sans-serif registered,
    // copyright and trade mark signs, mapped there too, are the characters themselves. Where the file gives a code two values, the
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
        0xCC: '⊂', 0xCD: '⊆', 0xCE: '∈', 0xCF: '∉', 0xD0: '∠', 0xD1: '∇', 0xD2: '®', 0xD3: '©', 0xD4: '™', 0xD5: '∏', 0xD6: '√',
        0xD7: '⋅', 0xD8: '¬', 0xD9: '∧', 0xDA: '∨', 0xDB: '⇔', 0xDC: '⇐', 0xDD: '⇑', 0xDE: '⇒',
        0xDF: '⇓', 0xE0: '◊', 0xE1: '\u2329', 0xE2: '®', 0xE3: '©', 0xE4: '™', 0xE5: '∑', 0xF1: '\u232A', 0xF2: '∫', 0xF3: '⌠', 0xF5: '⌡'
    },
    // Wingdings and Wingdings 2: Unicode document L2/11-052R, "Wingdings and Webdings Symbols"
    // (Michel Suignard, 2011-02-15; linked from the README), whose glyph IDs w-1nnn (Wingdings) and w-2nnn (Wingdings 2) end in the decimal character code.
    // A glyph it unifies with an encoded character (its UCS column) maps to that character; a
    // variant maps to the character its "→" cross-reference names (marked "ref"). One the document
    // describes as another size or weight of such a glyph (w-2163 BOX 1 is a smaller w-1168 BOX 2)
    // maps to the same character, and one it only names maps to the character Unicode has since encoded
    // under that name or, for the plain arrows, to the ordinary arrow that way, which text fonts have.
    // The full moon of w-2129 is a plain ring, and what LibreOffice saves a list's ○ as: it maps to that, as a font
    // may draw the moon in color. Leaf and quilt ornaments, crosses and asterisks drawn in several weights, and the Windows logo are unmapped.
    'wingdings': {
        0x21: '✎', // w-1033 U+270E LOWER RIGHT PENCIL
        0x22: '✂', // w-1034 U+2702 BLACK SCISSORS
        0x23: '✁', // w-1035 U+2701 UPPER BLADE SCISSORS
        0x24: '👓', // w-1036 U+1F453 EYEGLASSES
        0x25: '🔔', // w-1037 U+1F514 BELL
        0x26: '📖', // w-1038 U+1F4D6 OPEN BOOK
        0x27: '🕯', // w-1039 U+1F56F CANDLE
        0x28: '☎', // w-1040 U+260E BLACK TELEPHONE
        0x29: '✆', // w-1041 U+2706 TELEPHONE LOCATION SIGN
        0x2A: '✉', // w-1042 U+2709 ENVELOPE
        0x2B: '✉', // w-1043 U+2709 ENVELOPE
        0x2C: '📪', // w-1044 U+1F4EA CLOSED MAILBOX WITH LOWERED FLAG
        0x2D: '📫', // w-1045 U+1F4EB CLOSED MAILBOX WITH RAISED FLAG
        0x2E: '📬', // w-1046 U+1F4EC OPEN MAILBOX WITH RAISED FLAG
        0x2F: '📭', // w-1047 U+1F4ED OPEN MAILBOX WITH LOWERED FLAG
        0x30: '📁', // w-1048 U+1F4C1 FILE FOLDER
        0x31: '📂', // w-1049 U+1F4C2 OPEN FILE FOLDER
        0x32: '📄', // w-1050 U+1F4C4 PAGE FACING UP
        0x33: '📃', // w-1051 U+1F4C3 PAGE WITH CURL
        0x34: '🗐', // w-1052 U+1F5D0 PAGES
        0x35: '🗄', // w-1053 U+1F5C4 FILE CABINET
        0x36: '⌛', // w-1054 U+231B HOURGLASS
        0x37: '⌨', // w-1055 U+2328 KEYBOARD
        0x38: '🖰', // w-1056 U+1F5B0 TWO BUTTON MOUSE
        0x39: '🖲', // w-1057 U+1F5B2 TRACKBALL
        0x3A: '💻', // w-1058 U+1F4BB PERSONAL COMPUTER
        0x3B: '🖴', // w-1059 U+1F5B4 HARD DISK
        0x3C: '💾', // w-1060 U+1F4BE FLOPPY DISK
        0x3D: '💾', // w-1061 U+1F4BE FLOPPY DISK
        0x3E: '✇', // w-1062 U+2707 TAPE DRIVE
        0x3F: '✍', // w-1063 U+270D WRITING HAND
        0x40: '🖎', // w-1064 U+1F58E LEFT WRITING HAND
        0x41: '✌', // w-1065 U+270C VICTORY HAND
        0x42: '👌', // w-1066 U+1F44C OK HAND SIGN
        0x43: '👍', // w-1067 U+1F44D THUMBS UP SIGN
        0x44: '👎', // w-1068 U+1F44E THUMBS DOWN SIGN
        0x45: '☜', // w-1069 U+261C WHITE LEFT POINTING INDEX
        0x46: '☞', // w-1070 U+261E WHITE RIGHT POINTING INDEX
        0x47: '☝', // w-1071 U+261D WHITE UP POINTING INDEX
        0x48: '☟', // w-1072 U+261F WHITE DOWN POINTING INDEX
        0x49: '✋', // w-1073 U+270B RAISED HAND
        0x4A: '☺', // w-1074 U+263A WHITE SMILING FACE
        0x4B: '😐', // w-1075 U+1F610 NEUTRAL FACE
        0x4C: '☹', // w-1076 U+2639 WHITE FROWNING FACE
        0x4D: '💣', // w-1077 U+1F4A3 BOMB
        0x4E: '☠', // w-1078 U+2620 SKULL AND CROSSBONES
        0x4F: '⚐', // w-1079 U+2690 WHITE FLAG
        0x50: '🚩', // w-1080 U+1F6A9 TRIANGULAR FLAG ON POST
        0x51: '✈', // w-1081 U+2708 AIRPLANE
        0x52: '☼', // w-1082 U+263C WHITE SUN WITH RAYS
        0x53: '💧', // w-1083 U+1F4A7 DROPLET
        0x54: '❄', // w-1084 U+2744 SNOWFLAKE
        0x55: '✞', // w-1085 U+271E SHADOWED WHITE LATIN CROSS
        0x56: '✞', // w-1086 U+271E SHADOWED WHITE LATIN CROSS
        0x57: '🕈', // w-1087 U+1F548 CELTIC CROSS
        0x58: '✠', // w-1088 U+2720 MALTESE CROSS
        0x59: '✡', // w-1089 U+2721 STAR OF DAVID
        0x5A: '☪', // w-1090 U+262A STAR AND CRESCENT
        0x5B: '☯', // w-1091 U+262F YIN YANG
        0x5C: 'ॐ', // w-1092 U+0950 DEVANAGARI OM
        0x5D: '☸', // w-1093 U+2638 WHEEL OF DHARMA
        0x5E: '♈', // w-1094 U+2648 ARIES
        0x5F: '♉', // w-1095 U+2649 TAURUS
        0x60: '♊', // w-1096 U+264A GEMINI
        0x61: '♋', // w-1097 U+264B CANCER
        0x62: '♌', // w-1098 U+264C LEO
        0x63: '♍', // w-1099 U+264D VIRGO
        0x64: '♎', // w-1100 U+264E LIBRA
        0x65: '♏', // w-1101 U+264F SCORPIUS
        0x66: '♐', // w-1102 U+2650 SAGITTARIUS
        0x67: '♑', // w-1103 U+2651 CAPRICORN
        0x68: '♒', // w-1104 U+2652 AQUARIUS
        0x69: '♓', // w-1105 U+2653 PISCES
        0x6A: '&', // w-1106 U+0026 AMPERSAND
        0x6B: '&', // w-1107 U+0026 AMPERSAND
        0x6C: '●', // w-1108 BLACK CIRCLE 6, ref U+25CF
        0x6D: '❍', // w-1109 U+274D SHADOWED WHITE CIRCLE
        0x6E: '■', // w-1110 BLACK SQUARE 6, ref U+25A0
        0x6F: '□', // w-1111 BOX 3, ref U+25A1
        0x70: '□', // w-1112 U+25A1 WHITE SQUARE
        0x71: '❑', // w-1113 U+2751 LOWER RIGHT SHADOWED WHITE SQUARE
        0x72: '❒', // w-1114 U+2752 UPPER RIGHT SHADOWED WHITE SQUARE
        0x73: '⬧', // w-1115 U+2B27 BLACK MEDIUM LOZENGE
        0x74: '⧫', // w-1116 U+29EB BLACK LOZENGE
        0x75: '◆', // w-1117 BLACK DIAMOND 6, ref U+25C6
        0x76: '❖', // w-1118 U+2756 BLACK DIAMOND MINUS WHITE X
        0x77: '⬩', // w-1119 BLACK DIAMOND 4, ref U+2B29
        0x78: '☒', // w-1120 U+2612 BALLOT BOX WITH X
        0x79: '⍓', // w-1121 U+2353 APL FUNCTIONAL SYMBOL QUAD UP CARET
        0x7A: '⌘', // w-1122 U+2318 PLACE OF INTEREST SIGN
        0x7B: '❀', // w-1123 U+2740 WHITE FLORETTE
        0x7C: '❁', // w-1124 U+2741 EIGHT PETALLED OUTLINED BLACK FLORETTE
        0x7D: '❝', // w-1125 U+275D HEAVY DOUBLE TURNED COMMA QUOTATION MARK ORNAMENT
        0x7E: '❞', // w-1126 U+275E HEAVY DOUBLE COMMA QUOTATION MARK ORNAMENT
        0x80: '⓪', // w-1128 U+24EA CIRCLED DIGIT ZERO
        0x81: '①', // w-1129 U+2460 CIRCLED DIGIT ONE
        0x82: '②', // w-1130 U+2461 CIRCLED DIGIT TWO
        0x83: '③', // w-1131 U+2462 CIRCLED DIGIT THREE
        0x84: '④', // w-1132 U+2463 CIRCLED DIGIT FOUR
        0x85: '⑤', // w-1133 U+2464 CIRCLED DIGIT FIVE
        0x86: '⑥', // w-1134 U+2465 CIRCLED DIGIT SIX
        0x87: '⑦', // w-1135 U+2466 CIRCLED DIGIT SEVEN
        0x88: '⑧', // w-1136 U+2467 CIRCLED DIGIT EIGHT
        0x89: '⑨', // w-1137 U+2468 CIRCLED DIGIT NINE
        0x8A: '⑩', // w-1138 U+2469 CIRCLED NUMBER TEN
        0x8B: '⓿', // w-1139 U+24FF NEGATIVE CIRCLED DIGIT ZERO
        0x8C: '❶', // w-1140 U+2776 DINGBAT NEGATIVE CIRCLED DIGIT ONE
        0x8D: '❷', // w-1141 U+2777 DINGBAT NEGATIVE CIRCLED DIGIT TWO
        0x8E: '❸', // w-1142 U+2778 DINGBAT NEGATIVE CIRCLED DIGIT THREE
        0x8F: '❹', // w-1143 U+2779 DINGBAT NEGATIVE CIRCLED DIGIT FOUR
        0x90: '❺', // w-1144 U+277A DINGBAT NEGATIVE CIRCLED DIGIT FIVE
        0x91: '❻', // w-1145 U+277B DINGBAT NEGATIVE CIRCLED DIGIT SIX
        0x92: '❼', // w-1146 U+277C DINGBAT NEGATIVE CIRCLED DIGIT SEVEN
        0x93: '❽', // w-1147 U+277D DINGBAT NEGATIVE CIRCLED DIGIT EIGHT
        0x94: '❾', // w-1148 U+277E DINGBAT NEGATIVE CIRCLED DIGIT NINE
        0x95: '❿', // w-1149 U+277F DINGBAT NEGATIVE CIRCLED NUMBER TEN
        0x9E: '⋅', // w-1158 BLACK CIRCLE 2, ref U+22C5
        0x9F: '•', // w-1159 U+2022 BULLET
        0xA0: '⬝', // w-1160 U+2B1D BLACK VERY SMALL SQUARE
        0xA1: '○', // w-1161 U+25CB WHITE CIRCLE
        0xA2: '○', // w-1162 U+25CB WHITE CIRCLE
        0xA3: '○', // w-1163 U+25CB WHITE CIRCLE
        0xA4: '◉', // w-1164 U+25C9 FISHEYE
        0xA5: '◎', // w-1165 U+25CE BULLSEYE
        0xA6: '❍', // w-1166 U+274D SHADOWED WHITE CIRCLE
        0xA7: '▪', // w-1167 BLACK SQUARE 4, ref U+25AA
        0xA8: '□', // w-1168 BOX 2, ref U+25A1
        0xAA: '✦', // w-1170 U+2726 BLACK FOUR POINTED STAR
        0xAB: '★', // w-1171 U+2605 BLACK STAR
        0xAC: '✶', // w-1172 U+2736 SIX POINTED BLACK STAR
        0xAD: '✸', // w-1173 U+2738 HEAVY EIGHT POINTED RECTILINEAR BLACK STAR
        0xAE: '✹', // w-1174 U+2739 TWELVE POINTED BLACK STAR
        0xAF: '✵', // w-1175 U+2735 EIGHT POINTED PINWHEEL STAR
        0xB0: '⌖', // w-1176 U+2316 POSITION INDICATOR
        0xB1: '⌖', // w-1177 U+2316 POSITION INDICATOR
        0xB2: '✧', // w-1178 U+2727 WHITE FOUR POINTED STAR
        0xB3: '⌑', // w-1179 U+2311 SQUARE LOZENGE
        0xB4: '⍰', // w-1180 U+2370 APL FUNCTIONAL SYMBOL QUAD QUESTION
        0xB5: '✪', // w-1181 U+272A CIRCLED WHITE STAR
        0xB6: '✰', // w-1182 U+2730 SHADOWED WHITE STAR
        0xB7: '🕐', // w-1183 U+1F550 CLOCK FACE ONE OCLOCK
        0xB8: '🕑', // w-1184 U+1F551 CLOCK FACE TWO OCLOCK
        0xB9: '🕒', // w-1185 U+1F552 CLOCK FACE THREE OCLOCK
        0xBA: '🕓', // w-1186 U+1F553 CLOCK FACE FOUR OCLOCK
        0xBB: '🕔', // w-1187 U+1F554 CLOCK FACE FIVE OCLOCK
        0xBC: '🕕', // w-1188 U+1F555 CLOCK FACE SIX OCLOCK
        0xBD: '🕖', // w-1189 U+1F556 CLOCK FACE SEVEN OCLOCK
        0xBE: '🕗', // w-1190 U+1F557 CLOCK FACE EIGHT OCLOCK
        0xBF: '🕘', // w-1191 U+1F558 CLOCK FACE NINE OCLOCK
        0xC0: '🕙', // w-1192 U+1F559 CLOCK FACE TEN OCLOCK
        0xC1: '🕚', // w-1193 U+1F55A CLOCK FACE ELEVEN OCLOCK
        0xC2: '🕛', // w-1194 U+1F55B CLOCK FACE TWELVE OCLOCK
        0xC3: '⮨', // w-1195 U+2BA8 BLACK CURVED DOWNWARDS AND LEFTWARDS ARROW
        0xC4: '⮩', // w-1196 U+2BA9 BLACK CURVED DOWNWARDS AND RIGHTWARDS ARROW
        0xC5: '⮪', // w-1197 U+2BAA BLACK CURVED UPWARDS AND LEFTWARDS ARROW
        0xC6: '⮫', // w-1198 U+2BAB BLACK CURVED UPWARDS AND RIGHTWARDS ARROW
        0xC7: '⮬', // w-1199 U+2BAC BLACK CURVED LEFTWARDS AND UPWARDS ARROW
        0xC8: '⮭', // w-1200 U+2BAD BLACK CURVED RIGHTWARDS AND UPWARDS ARROW
        0xC9: '⮮', // w-1201 U+2BAE BLACK CURVED LEFTWARDS AND DOWNWARDS ARROW
        0xCA: '⮯', // w-1202 U+2BAF BLACK CURVED RIGHTWARDS AND DOWNWARDS ARROW
        0xD5: '⌫', // w-1213 U+232B ERASE TO THE LEFT
        0xD6: '⌦', // w-1214 U+2326 ERASE TO THE RIGHT
        0xD7: '◄', // w-1215 U+25C4 BLACK LEFT-POINTING POINTER
        0xD8: '➢', // w-1216 THREE-D TOP-LIGHTED RIGHTWARDS ARROWHEAD, ref U+27A2
        0xD9: '▲', // w-1217 U+25B2 BLACK UP-POINTING TRIANGLE
        0xDA: '▼', // w-1218 U+25BC BLACK DOWN-POINTING TRIANGLE
        0xDB: '←', // w-1219 U+2190 LEFTWARDS ARROW
        0xDC: '➲', // w-1220 U+27B2 CIRCLED HEAVY WHITE RIGHTWARDS ARROW
        0xDD: '↑', // w-1221 U+2191 UPWARDS ARROW
        0xDE: '↓', // w-1222 U+2193 DOWNWARDS ARROW
        0xDF: '←', // w-1223 U+2190 LEFTWARDS ARROW
        0xE0: '→', // w-1224 U+2192 RIGHTWARDS ARROW
        0xE1: '↑', // w-1225 U+2191 UPWARDS ARROW
        0xE2: '↓', // w-1226 U+2193 DOWNWARDS ARROW
        0xE3: '↖', // w-1227 U+2196 NORTH WEST ARROW
        0xE4: '↗', // w-1228 U+2197 NORTH EAST ARROW
        0xE5: '↙', // w-1229 U+2199 SOUTH WEST ARROW
        0xE6: '↘', // w-1230 U+2198 SOUTH EAST ARROW
        0xE7: '←', // w-1231 U+2190 LEFTWARDS ARROW
        0xE8: '➔', // w-1232 WIDE-HEADED RIGHTWARDS ARROW 4, ref U+2794
        0xE9: '↑', // w-1233 U+2191 UPWARDS ARROW
        0xEA: '↓', // w-1234 U+2193 DOWNWARDS ARROW
        0xEB: '↖', // w-1235 U+2196 NORTH WEST ARROW
        0xEC: '↗', // w-1236 U+2197 NORTH EAST ARROW
        0xED: '↙', // w-1237 U+2199 SOUTH WEST ARROW
        0xEE: '↘', // w-1238 U+2198 SOUTH EAST ARROW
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
        0xF9: '▭', // w-1249 U+25AD WHITE RECTANGLE
        0xFA: '◽', // w-1250 U+25FD WHITE MEDIUM SMALL SQUARE
        0xFB: '✗', // w-1251 BALLOT X, ref U+2717
        0xFC: '✓', // w-1252 U+2713 CHECK MARK
        0xFD: '☒', // w-1253 BALLOT BOX WITH X, ref U+2612
        0xFE: '☑' // w-1254 U+2611 BALLOT BOX WITH CHECK
    },
    'wingdings 2': {
        0x21: '✎', // w-2033 U+270E LOWER RIGHT PENCIL
        0x22: '✑', // w-2034 U+2711 WHITE NIB
        0x23: '🖌', // w-2035 U+1F58C LOWER LEFT PAINTBRUSH
        0x24: '🖍', // w-2036 U+1F58D LOWER LEFT CRAYON
        0x25: '✄', // w-2037 U+2704 WHITE SCISSORS
        0x26: '✂', // w-2038 U+2702 BLACK SCISSORS
        0x27: '☏', // w-2039 U+260F WHITE TELEPHONE
        0x28: '🕽', // w-2040 U+1F57D RIGHT HAND TELEPHONE RECEIVER
        0x29: '🗅', // w-2041 U+1F5C5 EMPTY NOTE
        0x2A: '🗆', // w-2042 U+1F5C6 EMPTY NOTE PAGE
        0x2B: '🗇', // w-2043 U+1F5C7 EMPTY NOTE PAD
        0x2C: '🗈', // w-2044 U+1F5C8 NOTE
        0x2D: '🗉', // w-2045 U+1F5C9 NOTE PAGE
        0x2E: '🗊', // w-2046 U+1F5CA NOTE PAD
        0x2F: '🗋', // w-2047 U+1F5CB EMPTY DOCUMENT
        0x30: '🗌', // w-2048 U+1F5CC EMPTY PAGE
        0x31: '🗍', // w-2049 U+1F5CD EMPTY PAGES
        0x32: '📋', // w-2050 U+1F4CB CLIPBOARD
        0x33: '🗑', // w-2051 U+1F5D1 WASTEBASKET
        0x34: '🗔', // w-2052 U+1F5D4 DESKTOP WINDOW
        0x35: '🖵', // w-2053 U+1F5B5 SCREEN
        0x36: '🖨', // w-2054 U+1F5A8 PRINTER
        0x37: '📠', // w-2055 U+1F4E0 FAX MACHINE
        0x38: '💿', // w-2056 U+1F4BF OPTICAL DISC
        0x39: '🖭', // w-2057 U+1F5AD TAPE CARTRIDGE
        0x3A: '🖯', // w-2058 U+1F5AF ONE BUTTON MOUSE
        0x3B: '🖱', // w-2059 U+1F5B1 THREE BUTTON MOUSE
        0x3C: '🖒', // w-2060 U+1F592 REVERSED THUMBS UP SIGN
        0x3D: '🖓', // w-2061 U+1F593 REVERSED THUMBS DOWN SIGN
        0x3E: '☜', // w-2062 U+261C WHITE LEFT POINTING INDEX
        0x3F: '☞', // w-2063 U+261E WHITE RIGHT POINTING INDEX
        0x40: '🖜', // w-2064 U+1F59C BLACK LEFT POINTING BACKHAND INDEX
        0x41: '🖝', // w-2065 U+1F59D BLACK RIGHT POINTING BACKHAND INDEX
        0x42: '👈', // w-2066 U+1F448 WHITE LEFT POINTING BACKHAND INDEX
        0x43: '👉', // w-2067 U+1F449 WHITE RIGHT POINTING BACKHAND INDEX
        0x44: '👈', // w-2068 U+1F448 WHITE LEFT POINTING BACKHAND INDEX
        0x45: '👉', // w-2069 U+1F449 WHITE RIGHT POINTING BACKHAND INDEX
        0x46: '☝', // w-2070 U+261D WHITE UP POINTING INDEX
        0x47: '☟', // w-2071 U+261F WHITE DOWN POINTING INDEX
        0x48: '🖠', // w-2072 U+1F5A0 SIDEWAYS BLACK UP POINTING INDEX
        0x49: '🖡', // w-2073 U+1F5A1 SIDEWAYS BLACK DOWN POINTING INDEX
        0x4A: '👆', // w-2074 U+1F446 WHITE UP POINTING BACKHAND INDEX
        0x4B: '👇', // w-2075 U+1F447 WHITE DOWN POINTING BACKHAND INDEX
        0x4C: '👆', // w-2076 U+1F446 WHITE UP POINTING BACKHAND INDEX
        0x4D: '👇', // w-2077 U+1F447 WHITE DOWN POINTING BACKHAND INDEX
        0x4E: '✋', // w-2078 U+270B RAISED HAND
        0x4F: '✗', // w-2079 BALLOT X, see w-1251: ref U+2717
        0x50: '✓', // w-2080 U+2713 CHECK MARK
        0x51: '☒', // w-2081 BALLOT BOX WITH X, see w-1253: ref U+2612
        0x52: '☑', // w-2082 U+2611 BALLOT BOX WITH CHECK
        0x53: '☒', // w-2083 BALLOT BOX WITH LIGHT X, ref U+2612
        0x54: '☒', // w-2084 U+2612 BALLOT BOX WITH X
        0x55: '⊗', // w-2085 CIRCLED X, ref U+2297
        0x56: '⊗', // w-2086 U+2297 CIRCLED TIMES
        0x57: '⦸', // w-2087 U+29B8 CIRCLED REVERSE SOLIDUS
        0x58: '⦸', // w-2088 U+29B8 CIRCLED REVERSE SOLIDUS
        0x59: '&', // w-2089 U+0026 AMPERSAND
        0x5A: '&', // w-2090 U+0026 AMPERSAND
        0x5B: '&', // w-2091 U+0026 AMPERSAND
        0x5C: '&', // w-2092 U+0026 AMPERSAND
        0x5D: '‽', // w-2093 U+203D INTERROBANG
        0x5E: '‽', // w-2094 U+203D INTERROBANG
        0x5F: '‽', // w-2095 U+203D INTERROBANG
        0x60: '‽', // w-2096 U+203D INTERROBANG
        0x69: '⓪', // w-2105 U+24EA CIRCLED DIGIT ZERO
        0x6A: '①', // w-2106 U+2460 CIRCLED DIGIT ONE
        0x6B: '②', // w-2107 U+2461 CIRCLED DIGIT TWO
        0x6C: '③', // w-2108 U+2462 CIRCLED DIGIT THREE
        0x6D: '④', // w-2109 U+2463 CIRCLED DIGIT FOUR
        0x6E: '⑤', // w-2110 U+2464 CIRCLED DIGIT FIVE
        0x6F: '⑥', // w-2111 U+2465 CIRCLED DIGIT SIX
        0x70: '⑦', // w-2112 U+2466 CIRCLED DIGIT SEVEN
        0x71: '⑧', // w-2113 U+2467 CIRCLED DIGIT EIGHT
        0x72: '⑨', // w-2114 U+2468 CIRCLED DIGIT NINE
        0x73: '⑩', // w-2115 U+2469 CIRCLED NUMBER TEN
        0x74: '⓿', // w-2116 U+24FF NEGATIVE CIRCLED DIGIT ZERO
        0x75: '❶', // w-2117 U+2776 DINGBAT NEGATIVE CIRCLED DIGIT ONE
        0x76: '❷', // w-2118 U+2777 DINGBAT NEGATIVE CIRCLED DIGIT TWO
        0x77: '❸', // w-2119 U+2778 DINGBAT NEGATIVE CIRCLED DIGIT THREE
        0x78: '❹', // w-2120 U+2779 DINGBAT NEGATIVE CIRCLED DIGIT FOUR
        0x79: '❺', // w-2121 U+277A DINGBAT NEGATIVE CIRCLED DIGIT FIVE
        0x7A: '❻', // w-2122 U+277B DINGBAT NEGATIVE CIRCLED DIGIT SIX
        0x7B: '❼', // w-2123 U+277C DINGBAT NEGATIVE CIRCLED DIGIT SEVEN
        0x7C: '❽', // w-2124 U+277D DINGBAT NEGATIVE CIRCLED DIGIT EIGHT
        0x7D: '❾', // w-2125 U+277E DINGBAT NEGATIVE CIRCLED DIGIT NINE
        0x7E: '❿', // w-2126 U+277F DINGBAT NEGATIVE CIRCLED NUMBER TEN
        0x80: '☉', // w-2128 U+2609 SUN
        0x81: '○', // w-2129 U+25CB WHITE CIRCLE, for U+1F315 FULL MOON SYMBOL
        0x82: '☽', // w-2130 U+263D FIRST QUARTER MOON
        0x83: '☾', // w-2131 U+263E LAST QUARTER MOON
        0x84: '¶', // w-2132 U+00B6 PILCROW SIGN
        0x85: '✝', // w-2133 U+271D LATIN CROSS
        0x86: '✝', // w-2134 U+271D LATIN CROSS
        0x87: '🕜', // w-2135 U+1F55C CLOCK FACE ONE-THIRTY
        0x88: '🕝', // w-2136 U+1F55D CLOCK FACE TWO-THIRTY
        0x89: '🕞', // w-2137 U+1F55E CLOCK FACE THREE-THIRTY
        0x8A: '🕟', // w-2138 U+1F55F CLOCK FACE FOUR-THIRTY
        0x8B: '🕠', // w-2139 U+1F560 CLOCK FACE FIVE-THIRTY
        0x8C: '🕡', // w-2140 U+1F561 CLOCK FACE SIX-THIRTY
        0x8D: '🕢', // w-2141 U+1F562 CLOCK FACE SEVEN-THIRTY
        0x8E: '🕣', // w-2142 U+1F563 CLOCK FACE EIGHT-THIRTY
        0x8F: '🕤', // w-2143 U+1F564 CLOCK FACE NINE-THIRTY
        0x90: '🕥', // w-2144 U+1F565 CLOCK FACE TEN-THIRTY
        0x91: '🕦', // w-2145 U+1F566 CLOCK FACE ELEVEN-THIRTY
        0x92: '🕧', // w-2146 U+1F567 CLOCK FACE TWELVE-THIRTY
        0x95: '⋅', // w-2149 U+22C5 DOT OPERATOR
        0x96: '•', // w-2150 U+2022 BULLET
        0x97: '●', // w-2151 U+25CF BLACK CIRCLE
        0x98: '●', // w-2152 U+25CF BLACK CIRCLE
        0x99: '○', // w-2153 U+25CB WHITE CIRCLE
        0x9A: '○', // w-2154 U+25CB WHITE CIRCLE
        0x9B: '○', // w-2155 U+25CB WHITE CIRCLE
        0x9C: '○', // w-2156 U+25CB WHITE CIRCLE
        0x9D: '⊙', // w-2157 U+2299 CIRCLED DOT OPERATOR
        0x9E: '◉', // w-2158 U+25C9 FISHEYE
        0x9F: '▪', // w-2159 U+25AA BLACK SMALL SQUARE
        0xA0: '▪', // w-2160 U+25AA BLACK SMALL SQUARE
        0xA1: '■', // w-2161 U+25A0 BLACK SQUARE
        0xA2: '■', // w-2162 U+25A0 BLACK SQUARE
        0xA3: '□', // w-2163 U+25A1 WHITE SQUARE
        0xA4: '□', // w-2164 U+25A1 WHITE SQUARE
        0xA5: '□', // w-2165 U+25A1 WHITE SQUARE
        0xA6: '□', // w-2166 U+25A1 WHITE SQUARE
        0xAB: '⬩', // w-2171 U+2B29 BLACK SMALL DIAMOND
        0xAC: '⬩', // w-2172 U+2B29 BLACK SMALL DIAMOND
        0xAD: '⬩', // w-2173 U+2B29 BLACK SMALL DIAMOND
        0xAE: '◆', // w-2174 U+25C6 BLACK DIAMOND
        0xAF: '◇', // w-2175 U+25C7 WHITE DIAMOND
        0xB4: '⬧', // w-2180 U+2B27 BLACK MEDIUM LOZENGE
        0xB5: '⬧', // w-2181 U+2B27 BLACK MEDIUM LOZENGE
        0xB6: '⬧', // w-2182 U+2B27 BLACK MEDIUM LOZENGE
        0xB7: '⧫', // w-2183 U+29EB BLACK LOZENGE
        0xB8: '◊', // w-2184 U+25CA LOZENGE
        0xBA: '◖', // w-2186 U+25D6 LEFT HALF BLACK CIRCLE
        0xBB: '◗', // w-2187 U+25D7 RIGHT HALF BLACK CIRCLE
        0xBE: '■', // w-2190 U+25A0 BLACK SQUARE
        0xBF: '◆', // w-2191 U+25C6 BLACK DIAMOND
        0xC0: '⬟', // w-2192 U+2B1F BLACK PENTAGON
        0xC2: '⬣', // w-2194 U+2B23 HORIZONTAL BLACK HEXAGON
        0xC3: '⬢', // w-2195 U+2B22 BLACK HEXAGON
        0xE7: '✦', // w-2231 U+2726 BLACK FOUR POINTED STAR
        0xE8: '✦', // w-2232 U+2726 BLACK FOUR POINTED STAR
        0xE9: '★', // w-2233 U+2605 BLACK STAR
        0xEA: '★', // w-2234 U+2605 BLACK STAR
        0xEB: '✶', // w-2235 U+2736 SIX POINTED BLACK STAR
        0xEC: '✶', // w-2236 U+2736 SIX POINTED BLACK STAR
        0xED: '✸', // w-2237 U+2738 HEAVY EIGHT POINTED RECTILINEAR BLACK STAR
        0xEE: '✸', // w-2238 U+2738 HEAVY EIGHT POINTED RECTILINEAR BLACK STAR
        0xEF: '✹', // w-2239 U+2739 TWELVE POINTED BLACK STAR
        0xF0: '✹', // w-2240 U+2739 TWELVE POINTED BLACK STAR
        0xF3: '✯', // w-2243 U+272F PINWHEEL STAR
        0xF6: '✦', // w-2246 U+2726 BLACK FOUR POINTED STAR
        0xF8: '※', // w-2248 U+203B REFERENCE MARK
        0xF9: '⁂' // w-2249 U+2042 ASTERISM
    }
};

// Fonts without a table above whose characters in 0020-00FF are pictures or parts of symbols, not the
// letters of those codes: a w:sym in one of them has no equivalent (see plainSymbolCharacter)
const PICTORIAL_FONTS = ['webdings', 'wingdings 3', 'mt extra', 'mt symbol', 'zapfdingbats', 'zapf dingbats', 'itc zapf dingbats',
    'monotype sorts', 'marlett', 'bookshelf symbol 7', 'ms outlook', 'ms reference specialty', 'euclid symbol', 'euclid extra',
    'opensymbol', 'starsymbol'];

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

// UDF TabSet leader codes for Word's w:tab w:leader; anything else (none) is no leader. An underscore and a
// heavy line have no code of their own: as a dashed line, a signature or fill-in line still shows.
const TAB_LEADERS = { dot: 1, middleDot: 1, hyphen: 2, underscore: 2, heavy: 2 };

// Word leaders that have no UDF code of their own, so their look changes (see TAB_LEADERS)
const LOST_TAB_LEADERS = ['underscore', 'heavy'];

// UDF TabSet alignment codes for a positional tab's w:alignment (ECMA-376 Part 1, 17.3.3.23)
const POSITIONAL_TAB_ALIGNMENTS = { left: 0, center: 1, right: 2 };

// What a positional tab's w:relativeTo measures its position between: the margins, or the paragraph's indents
const POSITIONAL_TAB_BASES = ['margin', 'indent'];

// Decimal places of a point that tell two tab stop positions apart (see tabStopKey)
const TAB_POSITION_PRECISION = 6;

// Line rules (w:spacing w:lineRule) that give a line's height in points. The UDF only has a multiple of
// single spacing, so the height is worked out from the paragraph's font (see fixedLineHeight).
const FIXED_LINE_RULES = ['exact', 'atLeast'];

// The height of a single-spaced line as a share of the font size, by font: its ascent, descent and line
// gap. Times New Roman's and Arial's for any other.
const SINGLE_LINE_SHARES = {
    calibri: 1.22, candara: 1.22, constantia: 1.22, corbel: 1.22, consolas: 1.17, cambria: 1.17, 'courier new': 1.13,
    georgia: 1.14, 'segoe ui': 1.33, tahoma: 1.21, 'trebuchet ms': 1.16, verdana: 1.22
};
const USUAL_SINGLE_LINE_SHARE = 1.15;

// How far, as a share, a line may be from the height its paragraph is set to and still look the same
const LINE_HEIGHT_TOLERANCE = 0.03;

// How much higher than its exactly spaced line a picture is for Word to cut off a part that matters: as a
// share of the line's height, and in points
const CUT_PICTURE_SHARE = 1.25;
const CUT_PICTURE_HEIGHT = 3;

// Run items a header or footer paragraph keeps: page breaks (see headerFooterItems) and note references have no place there
const HEADER_FOOTER_RUN_TYPES = ['text', 'tab', 'break', 'image'];

// Points kept free between a right-aligned table column's text and the column after it, when a header's
// table is written as lines (see sharedLines): about Word's own cell margin
const CELL_TEXT_GAP = 5;

// How large a header's or footer's picture behind the text is to be the page's background (see
// pageBackdrop), as shares of the page: both its sides, or its height alone, as in the header's text it
// would leave the body no room
const BACKDROP_SIDES = 0.5;
const BACKDROP_HEIGHT = 1 / 3;

// Start of the VML shape id Word gives a watermark it inserts in a header (Design › Watermark):
// a picture watermark, and a text one (a WordArt shape). Neither is a picture or text of the header's
// own: both are the page's background (see pageBackdrop and drawTextWatermark).
const WATERMARK_SHAPE_IDS = /^(?:WordPictureWatermark|PowerPlusWaterMarkObject)/;

// A text watermark drawn as a picture: pixels a point, and its color where the file gives none that can be
// read (Word's own default, silver)
const WATERMARK_DENSITY = 2;
const WATERMARK_COLOR = '#C0C0C0';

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

// A table's columns narrower than the left and right margins of a cell (see DEFAULT_CELL_MARGINS),
// in points, have no room for a letter: a grid of such columns is a placeholder, as docx.js writes
// (100 twips each), and a single one is the sliver a table drawn or resized by hand leaves. A sliver
// that holds text of its own is widened to MIN_TEXT_COLUMN.
const NO_ROOM_COLUMN = 10.8;
const MIN_TEXT_COLUMN = 14.4;

// The share of the width it could take below which a table counts as narrow (see tableWidth)
const NARROW_TABLE_SHARE = 0.9;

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
// for tableStyleConditional (its w:rPr, w:pPr, and w:shd, w:tcBorders and w:vAlign in its w:tcPr are
// applied; any other w:tcPr child isn't)
const UNAPPLIED_CONDITIONAL_PARTS = ['tblPr'];

// The w:tcPr children of a w:tblStylePr the converter applies (see readConditionalFormats)
const APPLIED_CONDITIONAL_CELL_PARTS = ['shd', 'tcBorders', 'vAlign'];

// The diagonal lines of a cell (w:tcBorders), which the UDF can't draw (see hasDiagonalLine)
const DIAGONAL_EDGES = { tl2br: ['tl2br'], tr2bl: ['tr2bl'] };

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

// Where a structure of an equation (a fraction, a script, a root...) begins and ends in its linear text while
// that is put together, and where a line of an equation array ends (see settleMathText): noncharacters,
// which no text holds
const MATH_START = '\uFFFE';
const MATH_END = '\uFFFF';
const MATH_LINE = '\uFDD0';
// A manual line break in an equation (w:br)
const MATH_BREAK = '\uFDD1';
// The text of an equation's run that looks unlike the paragraph (see runLook): the first mark, the number of its
// look in digits of base 16 from the third on, its text, and the second mark
const MATH_LOOK = '\uFDD2';
const MATH_LOOK_END = '\uFDD3';
const MATH_LOOK_DIGIT = 0xFDE0;
const MATH_LOOK_MARKS = /[\uFDD2\uFDD3\uFDE0-\uFDEF]/g;
// A number or word beside a structure, which would run into it: 3 and 1/2, 10^2 and 3, x_1 and y
const MATH_JOINT = /([\p{L}\p{N}\p{M})]?)([\uFFFE\uFFFF\uFDD2\uFDD3\uFDE0-\uFDEF]+)(?=([\p{L}\p{N}(√]?))/gu;

// The result runs given to EQ fields (see addDisplayFieldResults) that draw a fraction, script or root
const EQUATION_FIELD_RUNS = new WeakSet();

// Word ML elements inside an equation that show no text: run properties, and deleted or moved-away runs
const MATH_SKIPPED_WORD_ELEMENTS = ['rPr', 'del', 'moveFrom'];

const COMPOUND_FILE_SIGNATURE = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

// Name of the stream an encrypted OOXML package keeps its encryption parameters in (MS-OFFCRYPTO 2.3.4)
const ENCRYPTION_INFO_STREAM = 'EncryptionInfo';

// Compound file sector number that ends a chain, and the "no entry" directory ID (MS-CFB 2.1)
const COMPOUND_END_OF_CHAIN = 0xFFFFFFFE;
const COMPOUND_NO_STREAM = 0xFFFFFFFF;

// Start of the relationship types read here, from the package to its main part and from the main
// document part to the supporting ones
const PART_RELATIONSHIP_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

// A namespace or relationship type of a document saved as Strict Open XML (ECMA-376 Part 1, Strict),
// and where every one of them starts (see transitionalName)
const STRICT_NAME = /^http:\/\/purl\.oclc\.org\/ooxml\/(wordprocessingml|drawingml|officeDocument)\//;
const STRICT_NAME_START = 'http://purl.oclc.org/ooxml/';

// The markup of an XML text, piece by piece: comments, CDATA sections, processing instructions and tags.
// One of the first three that is never closed runs to the end, so the end is searched for only once.
const XML_MARKUP = /<!--[\s\S]*?(?:-->|$)|<!\[CDATA\[[\s\S]*?(?:\]\]>|$)|<\?[\s\S]*?(?:\?>|$)|<(?:[^"'<>]|"[^"]*"|'[^']*')*>/g;

// What makes an XML text malformed though its structure is whole: an "&" that starts no reference, and
// characters XML doesn't allow, written as they are or as a reference. CDATA sections are matched to be skipped.
const XML_TEXT_FAULTS = /<!\[CDATA\[[\s\S]*?(?:\]\]>|$)|&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-f]+);)|&#(?:\d+|x[0-9a-f]+);|[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/gi;

// Messages for the parse failures the app explains; error.code tells them apart
const PARSE_FAILURES = {
    corrupt: 'The Word document is damaged: its main document part is missing or not well-formed.',
    encrypted: 'The Word document is password-protected.',
    embeddedOnly: 'The Word document has no text of its own: its content is embedded by another program (w:altChunk).',
    legacyDoc: 'The file is a Word 97-2003 document (.doc), not a .docx.',
    tooLarge: 'The Word document is too large to convert: its parts decompress past the size limit.'
};

// Most bytes one part of the .docx may decompress to, and all the parts one parse reads
// together. A petition is far below both: they only stop a zip bomb, or a damaged size
// field, from running the tab out of memory.
const MAX_PART_BYTES = 100 * 1024 * 1024;
const MAX_TOTAL_BYTES = 300 * 1024 * 1024;

// Codes of the conversion findings parse() reports, in the order it lists them: content the
// conversion drops or simplifies, so the user can fix it in Word before filing
const FINDING_CODES = ['damagedParts', 'headersFooters', 'pageNumbers', 'headerFooterOnEveryPage', 'comments', 'hiddenText', 'coveredText', 'clippedText', 'sameColorText', 'doubtfulText', 'tinyText', 'nestedTables', 'missingImage', 'unsupportedImage',
    'damagedImage', 'croppedImages', 'rotatedImages', 'pictureEffects', 'unconvertedDrawing', 'groupedDrawings', 'shrunkImages', 'notesMoved', 'endnotesMoved', 'noteNumbering', 'noteRestarts', 'noteTables', 'lineSpacing', 'tabStops', 'positionalTabs', 'marginIndents', 'rightToLeft', 'symbols', 'tableBorders',
    'tablePlacement', 'tableWidth', 'tableStyleConditional', 'rowHeights', 'rowPageBreaks', 'cellLayout', 'tableShading', 'verticalText', 'equations', 'embeddedContent', 'trackedChanges',
    'sectionLayout', 'paperSize', 'pageDecorations', 'pageLayout', 'subscript', 'doubleStrikethrough', 'underlineStyles', 'listMarkers', 'listNumbersAsText', 'listMarkerFormatting', 'paragraphBorders', 'paragraphShading', 'paragraphBoxes',
    'textFrames', 'textBoxes', 'floatingImages', 'dropCaps', 'joinedParagraphs', 'characterSpacing', 'characterBorders', 'textEffects', 'hyperlinks', 'formFields',
    'placeholderText', 'mergeFields', 'fieldResults', 'fieldNumbering', 'emptyFields', 'boundControls', 'underlinedTabs', 'phoneticGuides', 'unrecognizedContent'];

// Those whose examples name a file format, a paper size or a part of the file, not the document's words: they are never
// cut short because a hidden text happens to have the same word or number
const NAMING_CODES = ['damagedParts', 'unsupportedImage', 'paperSize'];

// What a legacy check box form field (FORMCHECKBOX) is written as, checked and unchecked
const CHECKED_BOX = '\u2612';
const UNCHECKED_BOX = '\u2610';

// The scheme a link's address starts with (http://, https://, ftp://, ..., or mailto:), left off its
// hyperlinks example and when checking whether the link's text shows the address
const LINK_SCHEME = /^(?:[a-z][a-z0-9+.-]*:\/\/|mailto:)/i;

// Run content that adds to a link's shown text (see unshownLinkAddresses), besides the whitespace
// elements: text, symbols and non-breaking hyphens
const LINK_TEXT_ELEMENTS = ['t', 'sym', 'symEx', 'noBreakHyphen'];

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

// Fields Word draws from their code and saves with no result, or an empty one: an EQ formula and a
// SYMBOL character (see drawnFieldContent)
const DRAWN_FIELDS = ['EQ', 'SYMBOL'];

// Fields that show nothing in Word when they store no result, so nothing is missing: marks for an index, a
// table of contents or authorities, fields that only set or ask for a value or move the text after
// them, links and form fields (reported on their own), and IF, whose choice may be empty
const SILENT_FIELDS = ['XE', 'TC', 'TA', 'RD', 'SET', 'ASK', 'ADVANCE', 'PRIVATE', 'PRINT', 'DATA', 'COMPARE', 'IF', 'HYPERLINK',
    'BIDIOUTLINE', 'FORMTEXT', 'FORMCHECKBOX', 'FORMDROPDOWN', 'MACROBUTTON', 'GOTOBUTTON', 'EMBED', 'SHAPE', 'ADDIN'];

// Fields that only give a bookmark a value: Word stores it as their result but never shows it, only
// the REF fields that name the bookmark do
const UNSHOWN_RESULT_FIELDS = ['SET', 'ASK'];

// Fields that show the number of a page or section, or how many there are, which differ from page to
// page: in a header or footer, written once for every page, their results are left out (see dropPageFields)
const PAGE_FIELDS = ['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION'];

// The switches of a PAGE field that leave its number in digits: none, and those that only keep its formatting or put it between dashes
const PLAIN_PAGE_FIELD = /^\s*PAGE(?:\s*\\\*\s*(?:MERGEFORMAT|CHARFORMAT|Arabic|ArabicDash))*\s*$/i;

// Words that only introduce a page number or count, in small letters: "Sayfa 1 / 3", "Page 1 of 3",
// "Toplam 3 sayfanın 1. sayfası". Any character of PAGE_LABEL_OTHER beside them, a digit say, is text of its own.
const PAGE_WORDS = ['sayfa', 'sayfanın', 'sayfadan', 'sayfası', 'sahife', 'no', 'nu', 'numarası', 's', 'sf', 'sh', 'syf', 'toplam', 'bölüm',
    'page', 'pages', 'p', 'pg', 'pp', 'of'];
const PAGE_LABEL_OTHER = /[^\p{L}\s\u00AD\u200B./\\|:,;()[\]{}<>\-\u2010-\u2015~*•·«»=]/u;

// What introduces a page number (PAGE_FIELD_MARK) that shares its line with other text, in small letters: "| Sayfa 1 / 3",
// "Sayfa No: 1", "- 1/3", with the separator on either side; "no" or "s" alone may belong to a file number or an address.
// Text may only follow behind a separator: "Sayfa 1 ekidir" is a sentence, and a typed total belongs to the text.
const PAGE_FIELD_MARK = '\uE000';
const PAGE_NUMBER_WORDS = new RegExp('(?<before>^|\\s*[|,;\\-\u2010-\u2015\u00B7\u2022]\\s*|\\s+/\\s+|\\s+|(?<=[(\\[]))' +
    '(?<word>(?:toplam\\s+)?(?:sayfa|sahife|sf|syf|page|pg)\\.?(?:\\s*(?:no|nu|numarası)\\.?)?\\s*:?\\s*)?' +
    `${PAGE_FIELD_MARK}(?<total>\\s*(?:/|of)\\s*(?:toplam\\s+)?${PAGE_FIELD_MARK})?` +
    '(?<after>\\s*$|\\s*[|\\-\u2010-\u2015\u00B7\u2022](?:\\s+|$)|(?=[)\\]]))', 'u');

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

// The longest text, in letters, of a bordered or shaded paragraph written as a table row (see
// writeParagraphBoxes): the editor may not break a row across pages, and this is under half a page
const MAX_BOX_TEXT = 1500;

// The largest height, in points, such a paragraph may have by its line breaks, letter size and pictures
// (see paragraphHeight): about half a page too
const MAX_BOX_HEIGHT = 400;

// The narrowest indent, in points, that is left out of a paragraph's box as a table column of its own;
// a smaller one stays inside the box
const MIN_BOX_INDENT = 18;

// The font size of the empty paragraph that keeps a space beside such a table where no paragraph of the
// document can hold it (see boxSpacer): small, as its own line is part of the space
const SPACER_SIZE = 2;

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

// A section's w:textDirection values that turn its text, by their older and newer names
const TURNED_TEXT_DIRECTIONS = ['tbRl', 'btLr', 'tbRlV', 'tbLrV', 'rl', 'lr', 'rlV', 'lrV'];

// The w:docGrid types that set lines on a grid, a single line's height as a share of its font size, and how
// much further apart than that the grid's lines are when the text looks clearly looser (see onLineGrid)
const LINE_GRIDS = ['lines', 'linesAndChars', 'snapToChars'];
const SINGLE_LINE_HEIGHT = 1.15;
const WIDE_GRID = 1.25;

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

// About how many letters fill a page: with it the sections of a document are weighed against each other, and
// a section that starts in the middle of a page is taken to reach the next one or not (see readSections)
const PAGE_TEXT = 2500;
// The page a picture is weighed against: the text area of an A4 page, in square points
const PAGE_AREA = 450 * 700;

// The page margins and header and footer distances of a document that leaves them out, in points: an
// inch and half an inch, as LibreOffice shows such a document
const MISSING_MARGIN = 72;
const MISSING_OFFSET = 36;

// Points kept free after a first page's header written in the body (see letterheadOf), whose end Word shows as the header's
const LETTERHEAD_GAP = 12;

// The w:pgSz and w:pgMar attributes a section's page setup is compared on (see sectionLayoutDiffers)
const PAGE_SIZE_ATTRIBUTES = ['w:w', 'w:h'];
const PAGE_MARGIN_ATTRIBUTES = ['w:top', 'w:right', 'w:bottom', 'w:left'];
// How far two sections' margins may differ, in twips, and still be the same (0.5 pt): 2.5 cm is written
// as 1417 or 1418, and nobody sees the difference
const PAGE_MARGIN_TOLERANCE = 10;

// A4 in twips, width and height (210 × 297 mm): the only paper size the UDF documents
// (<pageFormat mediaSizeName="1">), so the only one the generator writes. A document whose main section's page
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
// In a table and in a row, as contentChildren passes them on
const TABLE_CONTENT_ELEMENTS = ['tr', 'tblPr', 'tblGrid', 'customXmlPr', ...RUN_LEVEL_ELEMENTS];
const ROW_CONTENT_ELEMENTS = ['tc', 'trPr', 'tblPrEx', 'customXmlPr', ...RUN_LEVEL_ELEMENTS];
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

// The elements that hold block-level content, or rows or cells: what stands in one of them, or in a wrapper in one,
// isn't in a paragraph (see blockContainer)
const BLOCK_CONTAINER_ELEMENTS = ['body', 'tbl', 'tr', 'tc', 'txbxContent', 'hdr', 'ftr', 'footnote', 'endnote'];
// The Track Changes wrappers, and which of them hold what Accept All removes
const REVISION_WRAPPERS = ['ins', 'del', 'moveTo', 'moveFrom'];

// What settling a part's block-level revisions (see settleBlockRevisions) leaves to be told of them:
// how many paragraphs Word still shows on their own were joined to a paragraph, by that paragraph
const JOINED_BY_ACCEPT = new WeakMap();
// The 1-based positions of the cells taken out of a row, by its w:tr, and the position Word gives each cell left in it
const REMOVED_CELLS = new WeakMap();
const CELL_POSITIONS = new WeakMap();
// The name, as Word stores it, of the element of another namespace a w:unrecognized stands for (see markForeignBlocks)
const FOREIGN_NAMES = new WeakMap();

// How many location hints a finding keeps, and how long each may be
const MAX_FINDING_EXAMPLES = 3;
const MAX_EXAMPLE_LENGTH = 40;

// How many located occurrences (an example and where it is) a finding keeps
const MAX_FINDING_OCCURRENCES = 5;

// How many levels of tables are written as tables, the body's own table included: by default a
// table in a cell of a table in a cell of a body table is the deepest. A table nested deeper is
// flattened into its cell's paragraphs and reported (nestedTables). 1 flattens every nested table.
const MAX_TABLE_DEPTH = 3;

// The most columns a Word table has. A cell's w:gridSpan is clamped to it, and a row's skipped grid
// columns (w:gridBefore, w:gridAfter) when the table has no w:tblGrid, so a huge value can't make a
// huge row.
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

// The edges of a DrawingML picture's crop (a:srcRect) and of a picture fill's offsets (a:fillRect), ECMA-376 Part 4, ST_Percentage, as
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

// The optional chunks of a PNG that decide how its picture looks (see withoutMetadata): transparency,
// color space, significant bits, background and density
const PNG_PICTURE_CHUNKS = ['tRNS', 'iCCP', 'sRGB', 'gAMA', 'cHRM', 'cICP', 'mDCV', 'cLLI', 'cLLi', 'sBIT', 'bKGD', 'pHYs'];
// The application segments of a JPEG that do, by marker, and how their contents start: density, color
// profile and Adobe's color transform. Others hold EXIF, XMP, Photoshop's or a camera maker's data.
const JPEG_PICTURE_SEGMENTS = { 0xE0: 'JFIF\0', 0xE2: 'ICC_PROFILE\0', 0xEE: 'Adobe' };
// A JFIF segment without a thumbnail, whose two sizes are its last bytes; density unknown
const PLAIN_JFIF = [0xFF, 0xE0, 0, 16, 0x4A, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0];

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
 * The edges of an a:srcRect or a:fillRect, as fractions; one that is missing or unreadable is 0
 * @param {Element|undefined} rect
 * @returns {{left: number, top: number, right: number, bottom: number}}
 */
function relativeRect(rect) {
    const edges = {};
    for (const [edge, attribute] of CROP_EDGES) {
        const match = /^([+-]?(?:\d+(?:\.\d+)?|\.\d+))(%?)$/.exec(((rect && rect.getAttribute(attribute)) || '').trim());
        edges[edge] = match ? (Number(match[1]) / (match[2] ? 100 : CROP_UNITS)) || 0 : 0;
    }
    return edges;
}

/**
 * The crop a DrawingML picture shows, as fractions of the source picture cut off each edge: the
 * a:srcRect beside its a:blip, and what of that a stretched picture fill with negative offsets (a:fillRect in
 * a:stretch) puts outside its shape, which cuts it off. A positive offset only leaves room beside the picture.
 * @param {Element} blip - The picture's a:blip
 * @returns {{left: number, top: number, right: number, bottom: number}|null} null when the
 *   picture isn't cropped: no a:srcRect or offset, or every edge 0
 */
function pictureCrop(blip) {
    const beside = name => Array.from(blip.parentElement ? blip.parentElement.children : [])
        .find(el => el.namespaceURI === DRAWING_NS && el.localName === name);
    const crop = relativeRect(beside('srcRect'));
    const stretch = beside('stretch');
    const offsets = relativeRect((stretch && childElement(stretch, 'fillRect', DRAWING_NS)) || undefined);
    for (const [first, last] of [['left', 'right'], ['top', 'bottom']]) {
        // The part of the source that is stretched, and how many times the shape's size it is drawn at
        const source = 1 - crop[first] - crop[last];
        const drawn = 1 - offsets[first] - offsets[last];
        if (!(source > 0 && drawn > 0)) continue;
        for (const edge of [first, last]) {
            if (offsets[edge] < 0) crop[edge] += source * -offsets[edge] / drawn;
        }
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
 * @param {Array<string>} [applied] - The a:blip children the canvas pass applies
 * @returns {boolean}
 */
function hasPictureEffects(blip, applied = APPLICABLE_BLIP_EFFECTS) {
    const drawingChildren = element => Array.from(element ? element.children : [])
        .filter(el => el.namespaceURI === DRAWING_NS);
    const blipEffect = drawingChildren(blip).some(effect => {
        if (effect.localName === 'extLst' || applied.includes(effect.localName)) return false;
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
 * How a picture behind the text is faded: Word's Washout, Brightness and Contrast (a:lum) and
 * Transparency (a:alphaModFix, over the white page), as one change of every color value
 * @param {Element} blip - The picture's a:blip
 * @returns {{color: 'linear', gain: number, offset: number}|null} See recolorPixels; null for none
 */
function pictureFade(blip) {
    let [gain, offset] = [1, 0];
    for (const effect of Array.from(blip.children).filter(el => el.namespaceURI === DRAWING_NS)) {
        const share = name => (drawingPercentage(effect.getAttribute(name)) || 0) / 100000;
        if (effect.localName === 'lum') {
            // Word writes the same settings in VML as a gain and a black level of half the brightness
            const contrast = share('contrast');
            const own = contrast <= 0 ? 1 + contrast : 1 / Math.max(1 - contrast, 0.01);
            [gain, offset] = [gain * own, (offset - 0.5) * own + 0.5 + share('bright') / 2];
        } else if (effect.localName === 'alphaModFix' && effect.hasAttribute('amt')) {
            const amount = Math.min(Math.max(share('amt'), 0), 1);
            [gain, offset] = [gain * amount, offset * amount + 1 - amount];
        }
    }
    return linearColor(gain, offset);
}

/**
 * The same for a VML picture: the gain and black level of its v:imagedata
 * @param {Element} imageData
 * @returns {{color: 'linear', gain: number, offset: number}|null}
 */
function vmlPictureFade(imageData) {
    const read = (name, identity) => {
        const value = vmlFixed(imageData.getAttribute(name));
        return value === null ? identity : value;
    };
    const gain = read('gain', 1);
    return linearColor(gain, 0.5 - gain / 2 + read('blacklevel', 0));
}

/** A change of color values from 0 to 1 to value * gain + offset; null when it changes nothing to speak of */
function linearColor(gain, offset) {
    return Math.abs(gain - 1) < 0.005 && Math.abs(offset) < 0.005 ? null : { color: 'linear', gain, offset };
}

/** Whether a wp:anchor's drawing lies behind the text (behindDoc) */
function liesBehindText(anchor) {
    return ['1', 'true', 'on'].includes((anchor.getAttribute('behindDoc') || '').trim().toLowerCase());
}

/** Whether text wraps around a floating VML shape (w10:wrap with a type) */
function isVmlWrapped(shape) {
    return Array.from(shape.children).some(el => el.localName === 'wrap' && !['', 'none'].includes((el.getAttribute('type') || '').trim().toLowerCase()));
}

/**
 * Where a floating DrawingML picture stands on its page (wp:positionH and wp:positionV)
 * @param {Element} anchor - The wp:anchor
 * @param {{width: number, height: number}} size - The picture's, in points
 * @param {Object} page - See DocxParser.page
 * @returns {{left: number, top: number}} Points
 */
function drawingPagePosition(anchor, size, page) {
    const place = (name, side) => {
        const position = childElement(anchor, name, WORDML_DRAWING_NS);
        // A position in percent has the same one in EMUs beside it, in an mc:Fallback
        const read = child => {
            const el = position && position.getElementsByTagNameNS(WORDML_DRAWING_NS, child)[0];
            return el ? el.textContent.trim() : '';
        };
        const offset = Number(read('posOffset') || 0) / EMUS_PER_POINT;
        return placeOnPage(page, side, size, (position && position.getAttribute('relativeFrom')) || '', read('align'), offset || 0);
    };
    return { left: place('positionH', 'width'), top: place('positionV', 'height') };
}

/**
 * The same for a VML shape, from its style
 * @param {Element} shape
 * @param {{width: number, height: number}} size
 * @param {Object} page
 * @returns {{left: number, top: number}}
 */
function vmlPagePosition(shape, size, page) {
    const place = (axis, side, edge) => {
        const style = name => (vmlStyleValue(shape, name) || '').toLowerCase();
        const lengths = [edge, `margin-${edge}`].map(name => {
            const length = vmlStyleLength(shape, name);
            return (length && vmlLengthToPoints(shape, side, length)) || 0;
        });
        return placeOnPage(page, side, size, style(`mso-position-${axis}-relative`), style(`mso-position-${axis}`), lengths[0] + lengths[1]);
    };
    return { left: place('horizontal', 'width', 'left'), top: place('vertical', 'height', 'top') };
}

/**
 * Where something stands along one side of the page, in points from its left or top edge
 * @param {Object} page - See DocxParser.page
 * @param {'width'|'height'} side - Which way
 * @param {{width: number, height: number}} size - The thing's own
 * @param {string} relativeTo - What it is placed by: Word's names in DrawingML or VML
 * @param {string} align - Where in that it stands, '' for an offset
 * @param {number} offset - From the start of that
 * @returns {number}
 */
function placeOnPage(page, side, size, relativeTo, align, offset) {
    const across = side === 'width';
    const [before, after] = across ? [page.left, page.right] : [page.top, page.bottom];
    const areas = {
        page: [0, page[side]],
        leftMargin: [0, before], insideMargin: [0, before], topMargin: [0, before], 'left-margin-area': [0, before], 'top-margin-area': [0, before],
        rightMargin: [page[side] - after, page[side]], outsideMargin: [page[side] - after, page[side]], bottomMargin: [page[side] - after, page[side]],
        'right-margin-area': [page[side] - after, page[side]], 'bottom-margin-area': [page[side] - after, page[side]],
        margin: [before, page[side] - after]
    };
    // By a column or character, a page's text starts at its margin; by a line, a header's at its own offset
    const [start, end] = Object.prototype.hasOwnProperty.call(areas, relativeTo) ? areas[relativeTo]
        : [across ? before : page.header, page[side] - after];
    const free = end - start - size[side];
    if (['center', 'centre'].includes(align)) return start + free / 2;
    if (['right', 'bottom', 'outside'].includes(align)) return start + free;
    if (['left', 'top', 'inside'].includes(align)) return start;
    return start + offset;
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
 * Whether a VML shape is filled or stroked: what its v:fill or v:stroke says, else its own attribute, else its
 * v:shapetype's. A shape is, unless one of them turns it off.
 * @param {Element} shape
 * @param {Element|null} paint - Its v:fill or v:stroke
 * @param {'filled'|'stroked'} name
 * @returns {boolean}
 */
function vmlSetting(shape, paint, name) {
    const id = (shape.getAttribute('type') || '').replace(/^#/, '');
    const type = id && Array.from(shape.ownerDocument.getElementsByTagNameNS(VML_NS, 'shapetype')).find(el => el.getAttribute('id') === id);
    const settings = [vmlBoolean(paint, 'on'), vmlBoolean(shape, name), type ? vmlBoolean(type, name) : null];
    return settings.find(value => value !== null) !== false;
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
 * A VML color: a name, #RGB or #RRGGBB, with the theme color Word notes after it in brackets left off
 * @param {string|null} value
 * @returns {string} '#RRGGBB', or '' for none or one that can't be read
 */
function vmlColor(value) {
    const name = (value || '').replace(/\[.*$/, '').trim().toLowerCase();
    const hex = /^#[0-9a-f]{3}$/.test(name) ? name.slice(1).replace(/./g, '$&$&') : /^#[0-9a-f]{6}$/.test(name) ? name.slice(1) : VML_COLORS[name];
    return hex ? `#${hex.toUpperCase()}` : '';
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
 * @param {Array<string>} [applied] - The attributes the canvas pass applies (see vmlPictureFade)
 * @returns {boolean}
 */
function hasVmlPictureEffects(imageData, applied = []) {
    for (const [name, identity] of [['gain', 1], ['blacklevel', 0], ['gamma', 1]]) {
        if (applied.includes(name)) continue;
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
 * A PNG's or JPEG's bytes without what the picture doesn't show: where and by whom a photo was
 * taken, comments, thumbnails, editing data, further pictures and anything after its end. It isn't
 * encoded again: what decides its pixels, colors and density is copied as it is.
 * @param {Uint8Array} bytes
 * @param {string} format - See imageFormat
 * @returns {Uint8Array} The same array when there is nothing to leave out, when it can't be read as
 *   far as its picture data, or for another format; else a copy
 */
function withoutMetadata(bytes, format) {
    const parts = format === 'PNG' ? pngPictureParts(bytes) : format === 'JPEG' || format === CMYK_JPEG ? jpegPictureParts(bytes) : null;
    const length = parts ? parts.reduce((sum, part) => sum + part.length, 0) : bytes.length;
    return length === bytes.length ? bytes : joinedBytes(parts);
}

/**
 * How a picture's EXIF data says the camera was held, as its tag gives it: 1 for upright, or when it doesn't say
 * @param {Uint8Array} bytes
 * @param {string} format - See imageFormat
 * @returns {number}
 */
function orientationOf(bytes, format) {
    const isExif = ({ start }) => [0x45, 0x78, 0x69, 0x66, 0, 0].every((byte, i) => bytes[start + i] === byte);
    const ranges = format === 'PNG' ? pngChunks(bytes).filter(({ type }) => type === 'eXIf').map(({ start, end }) => [start + 8, end - 4])
        : jpegSegments(bytes).filter(segment => segment.marker === 0xE1 && isExif(segment)).map(({ start, end }) => [start + 6, end]);
    for (const [start, end] of ranges) {
        const found = exifOrientation(bytes, start, end);
        if (found) return found.littleEndian ? bytes[found.at] : bytes[found.at + 1];
    }
    return 1;
}

/**
 * A PNG's or JPEG's bytes without its metadata (see withoutMetadata) but with its EXIF orientation, alone in
 * EXIF data of its own: for a picture that has to look as it did in a program that may turn it by that
 * @param {Uint8Array} bytes
 * @param {string} format - See imageFormat
 * @returns {Uint8Array} The same array when there is nothing to leave out
 */
function withoutPrivateMetadata(bytes, format) {
    const cleaned = withoutMetadata(bytes, format);
    if (cleaned === bytes) return bytes;
    const orientation = orientationOf(bytes, format);
    if (orientation < 2 || orientation > 8) return cleaned;
    // A big-endian TIFF header and a directory of one entry, the tag as one 16-bit number
    const exif = [0x4D, 0x4D, 0, 42, 0, 0, 0, 8, 0, 1, ORIENTATION_TAG >> 8, ORIENTATION_TAG & 0xFF, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, 0, 0, 0, 0];
    let [at, added] = [2, [0xFF, 0xE1, 0, exif.length + 8, 0x45, 0x78, 0x69, 0x66, 0, 0, ...exif]];
    if (format === 'PNG') {
        const checked = [0x65, 0x58, 0x49, 0x66, ...exif];
        const sum = crc32(checked);
        at = pngChunks(cleaned).find(({ type }) => type === 'IDAT').start;
        added = [0, 0, 0, exif.length, ...checked, sum >>> 24, sum >>> 16 & 0xFF, sum >>> 8 & 0xFF, sum & 0xFF];
    } else if (cleaned[2] === 0xFF && cleaned[3] === 0xE0) {
        // A JFIF segment comes first
        at = 4 + (cleaned[4] << 8 | cleaned[5]);
    }
    // One that held nothing else stays the very same
    const whole = joinedBytes([cleaned.subarray(0, at), Uint8Array.from(added), cleaned.subarray(at)]);
    return whole.length === bytes.length && whole.every((byte, i) => byte === bytes[i]) ? bytes : whole;
}

/** The checksum of a PNG chunk's type and data (CRC-32) */
function crc32(bytes) {
    let sum = -1;
    for (const byte of bytes) {
        sum ^= byte;
        for (let bit = 0; bit < 8; bit++) sum = sum >>> 1 ^ (sum & 1 ? 0xEDB88320 : 0);
    }
    return ~sum >>> 0;
}

/**
 * The parts of a PNG that make up its picture: its signature, its critical chunks (a capital first
 * letter) and those in PNG_PICTURE_CHUNKS. An animation's further frames, which Word doesn't show, aren't.
 * @param {Uint8Array} bytes
 * @returns {Array<Uint8Array>|null} null when it has no picture data
 */
function pngPictureParts(bytes) {
    const chunks = pngChunks(bytes);
    if (!chunks.some(({ type }) => type === 'IDAT')) return null;
    return [bytes.subarray(0, 8), ...chunks.filter(({ type }) => /^[A-Z]/.test(type) || PNG_PICTURE_CHUNKS.includes(type))
        .map(({ start, end }) => bytes.subarray(start, end))];
}

/**
 * The parts of a JPEG that make up its picture: every segment and scan up to its end, but comments
 * and the application segments other than JPEG_PICTURE_SEGMENTS. Markers are looked for as decoders
 * do, so one inside a segment, such as the end of an EXIF thumbnail, isn't taken for the picture's.
 * A JFIF segment's own thumbnail goes too. EXIF data also says that the colors are stored as YCbCr:
 * where nothing else does, a JFIF segment, which says the same, takes its place, as some decoders
 * (Java's) otherwise guess, and may show such a photo in false colors.
 * @param {Uint8Array} bytes
 * @returns {Array<Uint8Array>|null} null when it can't be read as far as its picture data
 */
function jpegPictureParts(bytes) {
    const startsWith = (at, text) => Array.from(text).every((letter, i) => bytes[at + i] === letter.charCodeAt(0));
    const parts = [bytes.subarray(0, 2)];
    let [at, scanned, inScan, hasExif, saysColors] = [2, false, false, false, false];
    while (true) {
        let next = bytes.indexOf(0xFF, at);
        // In a scan, 0xFF 0x00 is data; elsewhere 0xFF repeated is filling
        while (next >= 0 && next + 1 < bytes.length && [0x00, 0xFF].includes(bytes[next + 1])) next = bytes.indexOf(0xFF, next + 1);
        const found = next >= 0 && next + 1 < bytes.length;
        if (inScan) parts.push(bytes.subarray(at, found ? next : bytes.length));
        // A picture cut short: what there is of it stays
        if (!found) break;
        const marker = bytes[next + 1];
        const standalone = marker === 0x01 || (marker >= 0xD0 && marker <= 0xD9);
        const end = standalone ? next + 2 : next + 2 + (bytes[next + 2] << 8 | bytes[next + 3]);
        if (!standalone && (end < next + 4 || end > bytes.length)) {
            if (scanned) parts.push(bytes.subarray(next));
            break;
        }
        const name = JPEG_PICTURE_SEGMENTS[marker];
        const application = marker >= 0xE0 && marker <= 0xEF;
        if (application ? name && startsWith(next + 4, name) : marker !== 0xFE) {
            if (marker === 0xE0 && end > next + PLAIN_JFIF.length) {
                parts.push(Uint8Array.from(PLAIN_JFIF.slice(0, 4)), bytes.subarray(next + 4, next + 16), new Uint8Array(2));
            } else parts.push(bytes.subarray(next, end));
            if (marker === 0xE0 || marker === 0xEE) saysColors = true;
        } else if (marker === 0xE1 && startsWith(next + 4, 'Exif\0')) hasExif = true;
        // Components named R, G and B are stored as such, whatever the EXIF data says
        if (hasExif && !saysColors && marker >= 0xC0 && marker <= 0xC2 && bytes[next + 9] === 3 &&
            !['R', 'G', 'B'].every((letter, i) => bytes[next + 10 + 3 * i] === letter.charCodeAt(0))) {
            parts.splice(1, 0, Uint8Array.from(PLAIN_JFIF));
            saysColors = true;
        }
        at = end;
        if (marker === 0xD9) break;
        if (marker === 0xDA) scanned = inScan = true;
        else if (!standalone) inScan = false;
    }
    return scanned ? parts : null;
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
 * @param {{color: string, threshold?: number, gain?: number, offset?: number}|null} [color] - Grayscale or
 *   Black and White (see pictureColor), or a fade (see pictureFade); none by default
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
    if (color && !['grayscale', 'biLevel', 'linear'].includes(color.color)) throw new Error(`Can't apply a ${color.color} color change`);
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

        return await canvasPicture(canvasWidth, canvasHeight, outputType, draw);
    } finally {
        bitmap.close();
    }
}

/**
 * Draw on a new canvas and encode it
 * @param {number} width - Pixels
 * @param {number} height
 * @param {string} type - 'image/png' or 'image/jpeg'
 * @param {function(CanvasRenderingContext2D): void} draw
 * @returns {Promise<Uint8Array>}
 */
async function canvasPicture(width, height, type, draw) {
    let blob;
    if (typeof OffscreenCanvas === 'function') {
        const canvas = new OffscreenCanvas(width, height);
        draw(canvas.getContext('2d'));
        blob = await canvas.convertToBlob({ type, quality: CROPPED_JPEG_QUALITY });
    } else {
        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        draw(canvas.getContext('2d'));
        blob = await new Promise(resolve => canvas.toBlob(resolve, type, CROPPED_JPEG_QUALITY));
    }
    if (!blob) throw new Error('The picture could not be encoded');
    return new Uint8Array(await blob.arrayBuffer());
}

/**
 * Draw a line of WordArt text stretched to its box, as Word shows a text watermark: on white, as an editor
 * that didn't read a picture's transparency would show black behind the page's text
 * @param {{text: string, width: number, height: number, rotation: number, flipH: boolean, flipV: boolean,
 *   canvas: {width: number, height: number}, centre: {x: number, y: number}, font: string, bold: boolean,
 *   italic: boolean, color: string, opacity: number}} drawing - Lengths in points; centre is the box's on the canvas
 * @returns {Promise<Uint8Array>} A PNG
 */
async function canvasDrawText({ text, width, height, rotation, flipH, flipV, canvas, centre, font, bold, italic, color, opacity }) {
    const scale = Math.min(WATERMARK_DENSITY, Math.sqrt(MAX_CANVAS_PIXELS / (canvas.width * canvas.height)));
    const size = [canvas.width, canvas.height].map(side => Math.max(1, Math.round(side * scale)));
    return canvasPicture(...size, 'image/png', context => {
        context.fillStyle = '#ffffff';
        context.fillRect(0, 0, ...size);
        context.scale(scale, scale);
        context.translate(centre.x, centre.y);
        context.rotate(rotation * Math.PI / 180);
        context.scale(flipH ? -1 : 1, flipV ? -1 : 1);
        context.font = `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}100px "${font.replace(/["\\]/g, '')}", sans-serif`;
        const line = context.measureText(text);
        const [up, down] = [line.fontBoundingBoxAscent || 90, line.fontBoundingBoxDescent || 20];
        context.scale(width / line.width, height / (up + down));
        context.globalAlpha = opacity;
        context.fillStyle = color;
        context.fillText(text, -line.width / 2, (up - down) / 2);
    });
}

/**
 * Recolor RGBA pixels in place, keeping their alpha: Grayscale sets each to its luma; Black and
 * White sets each to black when its luma, as a fraction of full, is below the threshold, and to
 * white otherwise (ECMA-376 Part 1, 20.1.8.11). The luma uses the ITU-R BT.601 weights (0.299,
 * 0.587, 0.114): Word doesn't document its own, so its gray may differ slightly, never in hue. A fade
 * (linear) sets every value to itself times gain plus offset, as shares of full.
 * @param {Uint8ClampedArray} data - Pixels as from getImageData: R, G, B, A for each
 * @param {{color: string, threshold?: number, gain?: number, offset?: number}} color - See pictureColor
 */
function recolorPixels(data, color) {
    if (color.color === 'linear') {
        const faded = Uint8ClampedArray.from({ length: 256 }, (_, value) => value * color.gain + color.offset * 255);
        for (let i = 0; i < data.length; i++) if (i % 4 !== 3) data[i] = faded[data[i]];
        return;
    }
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
 * @returns {{text: string, example: string, font: string}} text is '' for a symbol with no equivalent
 *   (see symbolFontCharacter and plainSymbolCharacter); font is the font to write it in when that is
 *   the symbol's own, a text font, else ''
 */
function symbolText(sym, runFont = '') {
    const font = (sym.getAttribute('w:font') || runFont || '').trim();
    const char = (sym.getAttribute('w:char') || '').trim().toUpperCase();
    const code = /^[0-9A-F]{1,4}$/.test(char) ? parseInt(char, 16) : -1;
    const text = symbolFontCharacter(font, code) || plainSymbolCharacter(font, code);
    const label = `${font || '?'} ${char || '?'}`;
    return { text, example: shortExample(text ? `${label} → ${text}` : label), font: isPictorialFont(font) ? '' : font };
}

/**
 * The character of an extended symbol (w16se:symEx): its w16se:char is a Unicode code in hex
 * @param {Element} symEx
 * @returns {string} '' for an unreadable code
 */
function extendedSymbolText(symEx) {
    const char = (symEx.getAttributeNS(EXTENDED_SYMBOL_NS, 'char') || '').trim();
    const code = /^[0-9A-Fa-f]{1,6}$/.test(char) ? parseInt(char, 16) : 0;
    return isWritableCode(code) ? String.fromCodePoint(code) : '';
}

/**
 * Whether a character code taken from a symbol or field is one the UDF can hold and a reader can see: not a
 * control character, half of a surrogate pair or U+FFFE and U+FFFF, which XML doesn't allow
 * @param {number} code - NaN for an unreadable one
 * @returns {boolean}
 */
function isWritableCode(code) {
    return code >= 0x20 && code <= 0x10FFFF && !(code >= 0xD800 && code <= 0xDFFF) && code !== 0xFFFE && code !== 0xFFFF;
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
 * The character of a w:sym whose code is already Unicode: any code from 0100 up outside the private
 * use area, and in a text font, such as Times New Roman, one in 0020-00FF too. In a symbol font
 * (see PICTORIAL_FONTS) the low codes stand for other glyphs: Webdings 0061 isn't an "a".
 * @param {string} font - The font name
 * @param {number} code - The character code
 * @returns {string} '' for a code that isn't a character of its own
 */
function plainSymbolCharacter(font, code) {
    const low = code >= 0x20 && code <= 0xFF && !(code >= 0x7F && code <= 0x9F);
    const isText = low ? font !== '' && !isPictorialFont(font)
        : code >= 0x100 && !(code >= 0xD800 && code <= 0xF8FF) && code < 0xFFFE;
    return isText ? String.fromCharCode(code) : '';
}

/**
 * Whether a font draws pictures or symbols where a text font has letters: one of SYMBOL_FONTS or
 * PICTORIAL_FONTS, ignoring case and surrounding spaces
 * @param {string} font
 * @returns {boolean}
 */
function isPictorialFont(font) {
    return isSymbolFont(font) || PICTORIAL_FONTS.includes(font.trim().toLowerCase());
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
 * &#13;), with or without a line feed after it, is a line break, as LibreOffice shows it, and is
 * read as the one character a line break is written as. One left at the end of a line, as a program
 * leaves that splits CR LF text at its line feeds, belongs to that line's own end (see endsLine),
 * and adds no second one. A tab stays a tab.
 * Without xml:space="preserve" the white space at both ends isn't shown, in Word or LibreOffice,
 * and is left out: it is mostly the indentation of XML a program wrote line by line. A
 * non-breaking space isn't white space here.
 * @param {Element} t - The w:t element
 * @returns {string}
 */
function wordText(t) {
    let text = t.textContent || '';
    if (/\r\n?$/.test(text) && endsLine(t)) text = text.replace(/\r\n?$/, '');
    if (/^[ \t\r\n]|[ \t\r\n]$/.test(text) && !preservesSpace(t)) {
        text = text.replace(/^[ \t\r\n]+/, '');
        let end = text.length;
        while (end > 0 && ' \t\r\n'.includes(text[end - 1])) end--;
        text = text.slice(0, end);
    }
    return text.replace(/\r\n?|\n/g, end => end === '\n' ? ' ' : '\n');
}

/**
 * Whether the line a w:t stands in ends right after it: a line break (w:br, w:cr) follows, in its
 * run or the next one, or nothing more of the paragraph does
 * @param {Element} t - The w:t element
 * @returns {boolean}
 */
function endsLine(t) {
    const isRun = el => el.namespaceURI === WORD_NS && el.localName === 'r';
    const firstShown = run => Array.from(run.children).find(child => child.localName !== 'rPr');
    const isMarkup = el => el.namespaceURI === WORD_NS && (['proofErr', ...RANGE_MARKUP_ELEMENTS].includes(el.localName) ||
        (isRun(el) && !firstShown(el)));
    for (let el = t; el && !(el.namespaceURI === WORD_NS && el.localName === 'p'); el = el.parentElement) {
        let next = el.nextElementSibling;
        while (next && isMarkup(next)) next = next.nextElementSibling;
        if (next && isRun(next)) next = firstShown(next);
        if (next) return next.namespaceURI === WORD_NS && (next.localName === 'br' || next.localName === 'cr');
    }
    return true;
}

/**
 * Whether the white space at the ends of an element's text counts: the nearest xml:space, on the
 * element or around it, as some programs set it once for the whole part, is preserve
 * @param {Element} element
 * @returns {boolean}
 */
function preservesSpace(element) {
    for (let el = element; el; el = el.parentElement) {
        if (el.hasAttribute('xml:space')) return el.getAttribute('xml:space') === 'preserve';
    }
    return false;
}

/**
 * A text the format has no line breaks in (an equation's, a drop-down's entry), on one line
 * @param {string} text
 * @returns {string}
 */
function oneLine(text) {
    return text.replace(/\r\n?|\n/g, ' ');
}

/**
 * The pieces a text in Small Caps is written in: its small letters as capitals, marked small, and
 * its capitals, digits, marks and spaces as they are
 * @param {string} text
 * @param {function(string): string} upperCase - Upper-cases a text by the run's language
 * @returns {Array<{text: string, small: boolean}>}
 */
function smallCapsPieces(text, upperCase) {
    const pieces = [];
    for (const part of text.split(/(\p{Ll}+)/u)) {
        if (part !== '') pieces.push(/^\p{Ll}/u.test(part) ? { text: upperCase(part), small: true } : { text: part, small: false });
    }
    return pieces;
}

/**
 * The size of Small Caps' small letters: four fifths of the text's, in half points, as Word draws them
 * @param {number} fontSize
 * @returns {number}
 */
function smallCapsSize(fontSize) {
    return Math.max(1, Math.round(fontSize * 0.8 * 2) / 2);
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
 * Whether an on/off value (ST_OnOff) turns its property off: false, 0 or off, also with capitals,
 * as Python writes False
 * @param {string} value
 * @returns {boolean}
 */
function isOffValue(value) {
    return ['false', '0', 'off'].includes(value.trim().toLowerCase());
}

/**
 * A color attribute's value (ST_HexColor): six hex digits, also after a "#", as some programs write
 * @param {string|null} value - w:color's w:val, or a w:fill or w:color
 * @returns {string|null|undefined} '#RRGGBB'; null for "auto"; undefined without a value, or for one that isn't
 *   a color (a name, three digits), which is ignored rather than guessed at
 */
function hexColor(value) {
    const digits = (value || '').trim().replace(/^#/, '');
    if (digits.toLowerCase() === 'auto') return null;
    return /^[0-9A-Fa-f]{6}$/.test(digits) ? '#' + digits.toUpperCase() : undefined;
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
    const color = hexColor(shd.getAttribute('w:color') || 'auto');
    const fill = hexColor(shd.getAttribute('w:fill') || 'auto');
    if (color === undefined || fill === undefined) return undefined;
    const front = color || '#000000';
    const back = fill || '#FFFFFF';
    let shade = '';
    for (let i = 1; i < 7; i += 2) {
        const channel = Math.round(parseInt(back.slice(i, i + 2), 16) * (1 - share) +
            parseInt(front.slice(i, i + 2), 16) * share);
        shade += channel.toString(16).padStart(2, '0');
    }
    shade = shade.toUpperCase();
    return shade === 'FFFFFF' && !color && !fill ? null : '#' + shade;
}

/**
 * A color made lighter or darker in its luminance, as Office does for theme colors: the
 * luminance (HSL, 0 to 1) times scale, plus offset
 * @param {string} hex - 6 hex digits
 * @param {number} scale
 * @param {number} [offset]
 * @returns {string} 6 hex digits
 */
function withLuminance(hex, scale, offset = 0) {
    const channels = [0, 2, 4].map(at => parseInt(hex.slice(at, at + 2), 16) / 255);
    const [high, low] = [Math.max(...channels), Math.min(...channels)];
    const from = (high + low) / 2;
    const to = Math.min(1, Math.max(0, from * scale + offset));
    // Hue and saturation stay: each channel keeps its place in the range of colors at the new luminance
    const reach = luminance => 1 - Math.abs(2 * luminance - 1);
    const spread = reach(from) > 0 ? reach(to) / reach(from) : 0;
    return channels.map(channel => Math.round(Math.min(1, Math.max(0, to + (channel - from) * spread)) * 255)
        .toString(16).padStart(2, '0')).join('').toUpperCase();
}

/**
 * The color a shading (w:shd, in a run's w:rPr or a paragraph's w:pPr) draws: a solid pattern is
 * drawn entirely in its pattern color (w:color), a percentage, stripe or cross pattern as its
 * pattern color mixed into its fill (see patternShade), and clear or any other pattern as its
 * background fill (w:fill)
 * @param {Element|null} shd - The w:shd element
 * @returns {string|null|undefined} '#RRGGBB'; null when it draws nothing ("nil", or an "auto" or
 *   missing fill), which overrides an earlier layer; undefined without the element, or for a
 *   color that isn't 6 hex digits, which is ignored
 */
function shadingColor(shd) {
    if (!shd) return undefined;
    const shade = patternShade(shd);
    if (shade !== undefined) return shade;
    return shd.getAttribute('w:val') === 'nil' ? null : solidOrFill(shd);
}

/**
 * The color a shading that isn't a pattern draws: a solid one its pattern color (w:color), black for an
 * "auto" or missing one as in a percentage pattern, and any other its background fill (w:fill). A solid
 * pattern hides its fill, and Word's Solid (100%) in the Automatic color is a black bar.
 * @param {Element} shd - The w:shd element
 * @returns {string|null|undefined} '#RRGGBB'; null for an "auto" or missing fill; undefined for a color
 *   that can't be read (see hexColor)
 */
function solidOrFill(shd) {
    if (shd.getAttribute('w:val') !== 'solid') return hexColor(shd.getAttribute('w:fill') || 'auto');
    const color = hexColor(shd.getAttribute('w:color') || 'auto');
    return color === null ? '#000000' : color;
}

/** Whether a table's grid has more than one column, all equally wide, as programs write one without laying the table out */
function equalColumns(grid) {
    return grid.length > 1 && grid.every(width => Math.abs(width - grid[0]) <= 0.1);
}

/**
 * The fill a cell shading (w:shd in a cell's or table style's w:tcPr) gives the cell: its w:fill,
 * or for a solid pattern its pattern color (w:color), which Word draws over the whole cell (see
 * solidOrFill), or for a percentage, stripe or cross pattern its pattern color
 * mixed into its fill (see patternShade)
 * @param {Element|null} shd - The w:shd element
 * @returns {string|null|undefined} '#RRGGBB'; null when it is "auto" or missing, which
 *   overrides an earlier layer; undefined without the element, for a color that can't be read, or for
 *   "nil", which Word reads as no shading set (MS-OI29500, 17.18.78)
 */
function cellFill(shd) {
    if (!shd || shd.getAttribute('w:val') === 'nil') return undefined;
    const shade = patternShade(shd);
    if (shade !== undefined) return shade;
    return solidOrFill(shd);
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
 * An attribute of a Word 2010 effect as a number, 0 when it is missing or unreadable
 * @param {Element} element
 * @param {string} name - Its local name
 * @returns {number}
 */
function effectNumber(element, name) {
    return Number(element.getAttributeNS(WORDML_2010_NS, name)) || 0;
}

/**
 * The Word 2010 effects a w:rPr sets (its w14: elements, [MS-DOCX] 2.6.1). Word also writes ones that
 * draw nothing, such as an outline with no fill or a bevel with no height, which turn an inherited one off.
 * @param {Element} rPr
 * @returns {Object} Per WORD_2010_EFFECTS property it sets, whether it draws something
 */
function readWord2010Effects(rPr) {
    const child = (element, name) => childElement(element, name, WORDML_2010_NS);
    const draws = {
        textOutline: el => el.children.length > 0 && fillTransparency(el) < UNSEEN_TRANSPARENCY,
        // A fully transparent shadow or one scaled to nothing isn't seen
        shadow: el => effectNumber(el, 'sx') !== 0 && effectNumber(el, 'sy') !== 0 &&
            !Array.from(el.getElementsByTagNameNS(WORDML_2010_NS, 'alpha')).some(alpha => effectNumber(alpha, 'val') >= 100000),
        glow: el => effectNumber(el, 'rad') > 0,
        reflection: el => effectNumber(el, 'stA') > 0 && effectNumber(el, 'sx') !== 0 && effectNumber(el, 'sy') !== 0,
        props3d: el => effectNumber(el, 'extrusionH') > 0 || effectNumber(el, 'contourW') > 0 ||
            ['bevelT', 'bevelB'].some(name => child(el, name) && effectNumber(child(el, name), 'w') > 0)
    };
    const props = {};
    for (const [name, key] of Object.entries(WORD_2010_EFFECTS)) {
        const element = child(rPr, name);
        if (element) props[key] = draws[name](element);
    }
    return props;
}

/**
 * How transparent a Word 2010 text fill or outline (w14:textFill, w14:textOutline) is at its least transparent
 * @param {Element} element
 * @returns {number} 0 (opaque) to 1: no fill at all, or colors with a w14:alpha of 100000
 */
function fillTransparency(element) {
    if (childElement(element, 'noFill', WORDML_2010_NS)) return 1;
    // Unlike DrawingML's, this alpha is the transparency, not the opacity
    const shares = ['srgbClr', 'sysClr', 'schemeClr', 'prstClr'].flatMap(name => Array.from(element.getElementsByTagNameNS(WORDML_2010_NS, name)))
        .map(color => {
            const alpha = childElement(color, 'alpha', WORDML_2010_NS);
            return alpha ? Math.min(1, Math.max(0, effectNumber(alpha, 'val') / 100000)) : 0;
        });
    return shares.length > 0 ? Math.min(...shares) : 0;
}

/**
 * Settle the text fill of merged run properties (see readRunProperties) into the text's color. Letters
 * too transparent to make out, with no outline drawn around them, are unseen: they get the color of what
 * is behind them once that is known (see hideUnseenText), and white until then.
 * @param {Object} formatting - Changed in place
 */
function settleTextFill(formatting) {
    const { textFill, fillTransparency: transparency } = formatting;
    delete formatting.textFill;
    delete formatting.fillTransparency;
    // An outline a later layer turned off
    if (!formatting.w14Outline) delete formatting.outlineColor;
    if (textFill) formatting.color = textFill;
    if (transparency === undefined) return;
    delete formatting.unseen;
    if (transparency < UNSEEN_TRANSPARENCY || formatting.w14Outline || formatting.outline) return;
    formatting.color = '#FFFFFF';
    formatting.unseen = true;
    // Reported as unseen, not as an effect, whose note would quote it
    formatting.w14Fill = false;
}

/**
 * Give text that Word squeezes until its letters can't be told apart the size of text too small to be seen, which it
 * is written in: scaled to a hundredth of its width, fitted into a hair's breadth, or with its letters on top of each other
 * @param {Object} formatting - Merged run properties, changed in place
 * @param {number} letters - How many letters and digits the run has: a condensed line of dots is still a line
 */
function settleSqueezedText(formatting, letters) {
    const { fontSize, textScale, letterSpacing = 0, fitWidth, fitText } = formatting;
    delete formatting.fitWidth;
    if (!(fontSize > UNSEEN_TEXT_SIZE) || letters === 0) return;
    const scale = textScale > 0 ? textScale / 100 : 1;
    const isTiny = fontSize * scale <= UNSEEN_TEXT_SIZE || (fitText && fitWidth / letters <= UNSEEN_TEXT_SIZE / 2);
    // Two letters may be one struck through or over another
    const isPile = letters > 2 && letterSpacing <= -fontSize * scale * PILED_LETTERS;
    if (isTiny || isPile) formatting.fontSize = UNSEEN_TEXT_SIZE;
}

/**
 * Whether resolved run formatting (see parseRunFormatting) has a text effect or an emphasis mark the
 * UDF can't write (textEffects, see TEXT_EFFECT_PROPERTIES)
 * @param {Object} formatting
 * @returns {boolean}
 */
function hasTextEffects(formatting) {
    return [...TEXT_EFFECT_PROPERTIES, ...Object.values(WORD_2010_EFFECTS), 'w14Fill'].some(key => formatting[key] === true) ||
        Boolean(formatting.emphasisMark);
}

/**
 * Whether resolved run formatting raises its text above the baseline by w:position alone
 * @param {Object} formatting
 * @returns {boolean}
 */
function isRaised(formatting) {
    return formatting.baselineShift > 0 && !['superscript', 'subscript'].includes(formatting.vertAlign);
}

/**
 * Write a paragraph's raised small text as the superscript it is: text raised by w:position whose size is
 * at most RAISED_TEXT_SIZE of the text beside it, as LibreOffice and others save a superscript, gets
 * that text's size, as a w:vertAlign superscript has. Raised text of its neighbours' size, or in a
 * paragraph raised as a whole, stays on the baseline.
 * @param {Array<Object>} items - The paragraph's parsed items; their raised mark is taken off
 * @returns {boolean} Whether raised text other than whitespace is left on the baseline
 */
function settleRaisedText(items) {
    if (!items.some(item => item.raised)) return false;
    const texts = items.filter(item => item.type === 'text' && item.text.trim() !== '');
    // The text on the baseline after each text, then the one before it, which counts first
    const after = new Array(texts.length);
    for (let i = texts.length - 1, next = null; i >= 0; i--) {
        after[i] = next;
        if (!texts[i].raised && !texts[i].superscript) next = texts[i];
    }
    let before = null;
    let left = false;
    texts.forEach((item, i) => {
        if (!item.raised) {
            if (!item.superscript) before = item;
            return;
        }
        const beside = before || after[i];
        if (beside && item.fontSize <= beside.fontSize * RAISED_TEXT_SIZE) {
            item.superscript = true;
            item.fontSize = beside.fontSize;
        } else {
            left = true;
        }
    });
    for (const item of items) delete item.raised;
    return left;
}

/**
 * The text a content control shows for the value its data store holds: a list control's entry for
 * the value, a date written in the control's format, any other value as it is
 * @param {Element} kind - The control's w:text, w:date, w:dropDownList or w:comboBox
 * @param {string} value - The stored value
 * @returns {string|null} null when the control can't show it: a drop-down without that entry, or a
 *   date or date format that can't be read
 */
function controlText(kind, value) {
    if (value.trim() === '' || kind.localName === 'text') return value;
    if (kind.localName !== 'date') {
        const entry = childElements(kind, 'listItem').find(item => (item.getAttribute('w:value') ?? item.getAttribute('w:displayText')) === value);
        if (entry) return entry.getAttribute('w:displayText') || value;
        return kind.localName === 'comboBox' ? value : null;
    }
    const format = childElement(kind, 'dateFormat');
    const pattern = format ? format.getAttribute('w:val') || '' : '';
    const match = /^(\d{4})-(\d\d)-(\d\d)(?:T[\d:.]+(?:Z|[+-]\d\d:\d\d)?)?$/.exec(value.trim());
    if (!match || !pattern) return null;
    const [year, month, day] = match.slice(1).map(Number);
    const lid = childElement(kind, 'lid');
    const date = new Date(Date.UTC(year, month - 1, day));
    const language = (lid && lid.getAttribute('w:val')) || 'tr-TR';
    const name = options => {
        const settings = { ...options, timeZone: 'UTC', calendar: 'gregory' };
        try {
            return date.toLocaleDateString(language, settings);
        } catch {
            // A language tag the browser can't read
            return date.toLocaleDateString('tr-TR', settings);
        }
    };
    const two = number => String(number).padStart(2, '0');
    let readable = true;
    const text = pattern.replace(/'([^']*)'|d+|M+|y+|[A-Za-zğüşıöçĞÜŞİÖÇ]+/g, (token, quoted) => {
        if (quoted !== undefined) return quoted;
        switch (token) {
            case 'd': return String(day);
            case 'dd': return two(day);
            case 'ddd': return name({ weekday: 'short' });
            case 'dddd': return name({ weekday: 'long' });
            case 'M': return String(month);
            case 'MM': return two(month);
            case 'MMM': return name({ month: 'short' });
            case 'MMMM': return name({ month: 'long' });
            case 'yy': return two(year % 100);
            case 'yyyy': return String(year);
            default: readable = false;
        }
        return token;
    });
    return readable && date.getUTCDate() === day ? text : null;
}

/**
 * Note on a paragraph's colored text the color Word draws behind it and the UDF doesn't: the
 * generator keeps light text readable with it (see UdfGenerator.buildContentAttrs)
 * @param {Array<Object>} items - The paragraph's parsed items
 * @param {string|null|undefined} backdrop - '#RRGGBB'; '' for one that isn't known; nothing without one
 */
function markBackdrop(items, backdrop) {
    if (backdrop === null || backdrop === undefined) return;
    for (const item of items) {
        if (['text', 'tab', 'footnoteRef', 'endnoteRef', 'noteMark'].includes(item.type) && item.color && !item.background) item.backdrop = backdrop;
    }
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
    // Raised text may still be written as a superscript, and is reported when it isn't (see settleRaisedText)
    if (hasCharacterSpacing(isRaised(formatting) ? { ...formatting, baselineShift: 0 } : formatting)) lost.characterSpacing = true;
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
 * Whether a section's text runs down or up the page instead of across it (w:textDirection)
 * @param {Element} sectPr - The section's w:sectPr
 * @returns {boolean}
 */
function pageTextTurned(sectPr) {
    const direction = childElement(sectPr, 'textDirection');
    return Boolean(direction) && TURNED_TEXT_DIRECTIONS.includes((direction.getAttribute('w:val') || '').trim());
}

/**
 * Whether a document's page has a color other than white, or a picture, behind its text (Design › Page Color)
 * @param {Element} root - The w:document
 * @returns {boolean}
 */
function hasPageColor(root) {
    const background = childElement(root, 'background');
    if (!background) return false;
    const color = (background.getAttribute('w:color') || 'auto').trim().toLowerCase();
    return !['auto', 'ffffff'].includes(color) ||
        Array.from(background.getElementsByTagName('*')).some(el => el.hasAttributeNS(RELATIONSHIPS_NS, 'id') || el.hasAttributeNS(RELATIONSHIPS_NS, 'embed'));
}

/**
 * What a hidden run (w:vanish) would show: its text, and whether it holds anything Word would
 * show, text or one of HIDDEN_CONTENT_ELEMENTS, a drawing included. Content in a field's
 * instruction (see inFieldInstruction) adds nothing. The text of a text box anchored in the run is
 * part of it: Word hides what is anchored in hidden text too.
 * @param {Element} run - The w:r element
 * @returns {{shows: boolean, readable: boolean, text: string}} readable: whether that is more than blanks,
 *   tabs and breaks, which nobody misses when they are left out
 */
function hiddenRunContent(run) {
    // Content in a field's instruction wouldn't show either (see inFieldInstruction)
    const children = readChildren(run).filter(child => !inFieldInstruction(child));
    const named = name => children.filter(child => child.namespaceURI === WORD_NS && child.localName === name);
    // A legacy form field begun in the run would show its value (see formField): a check box
    // its glyph, a drop-down its entry, a text field the text of its own result runs
    const fields = named('fldChar').map(formField).filter(Boolean);
    const text = named('t').map(wordText).join('') +
        fields.map(field => field.value || '').join('') +
        children.filter(child => child.localName !== 'rPr').map(drawnText).join('');
    const readable = !BLANK_TEXT.test(text) || fields.length > 0 || children.some(child =>
        SHOWN_WITHOUT_TEXT.includes(child.localName) || PICTURE_ELEMENTS.includes(child.localName) || isExtendedSymbol(child) ||
        (child.localName !== 'rPr' && PICTURE_ELEMENTS.some(name => child.getElementsByTagNameNS(WORD_NS, name).length > 0)));
    const shows = readable || text !== '' || children.some(child => HIDDEN_CONTENT_ELEMENTS.includes(child.localName));
    return { shows, readable, text };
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
    const on = el => !el.hasAttribute('w:val') || !isOffValue(el.getAttribute('w:val'));

    const checkBox = childElement(ffData, 'checkBox');
    if (checkBox) {
        const state = childElement(checkBox, 'checked') || childElement(checkBox, 'default');
        return { code: 'FORMCHECKBOX', value: state && on(state) ? CHECKED_BOX : UNCHECKED_BOX };
    }
    const ddList = childElement(ffData, 'ddList');
    if (ddList) {
        const entries = childElements(ddList, 'listEntry').map(entry => oneLine(entry.getAttribute('w:val') || ''));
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
 * An element's children, each mc:AlternateContent among them replaced by those of the branch that is
 * read (see alternateContentBranch), however deep. Word wraps an emoji or symbol of a run this way
 * (w16se:symEx, with the character as w:t in the mc:Fallback), and its w:rFonts in the run's w:rPr.
 * @param {Element} element - A run (w:r) or run properties (w:rPr)
 * @returns {Array<Element>} In document order
 */
function readChildren(element) {
    const children = Array.from(element.children);
    const wrapped = child => child.namespaceURI === MARKUP_COMPATIBILITY_NS && child.localName === 'AlternateContent';
    if (!children.some(wrapped)) return children;
    return children.flatMap(child => {
        if (!wrapped(child)) return [child];
        const branch = alternateContentBranch(child);
        return branch ? readChildren(branch) : [];
    });
}

/**
 * The run (w:r) an element is content of, directly or through mc:AlternateContent (see readChildren)
 * @param {Element} element
 * @returns {Element|null}
 */
function runHolding(element) {
    let parent = element.parentElement;
    while (parent && parent.namespaceURI === MARKUP_COMPATIBILITY_NS) parent = parent.parentElement;
    return parent && parent.namespaceURI === WORD_NS && parent.localName === 'r' ? parent : null;
}

/**
 * Whether an element is an extended symbol (w16se:symEx), which holds one Unicode character by its code
 * @param {Element} element
 * @returns {boolean}
 */
function isExtendedSymbol(element) {
    return element.namespaceURI === EXTENDED_SYMBOL_NS && element.localName === 'symEx';
}

/**
 * The text a run's child element shows: a w:t's (see shownRunText), a symbol's (w:sym, see
 * symbolText, or w16se:symEx) and a non-breaking hyphen's; '' for any other
 * @param {Element} child - See readChildren
 * @param {{fontFamily: string, hAnsiFontFamily?: string}} formatting - The run's (see parseRunFormatting)
 * @returns {string}
 */
function runChildText(child, formatting) {
    if (isExtendedSymbol(child)) return extendedSymbolText(child);
    if (child.namespaceURI !== WORD_NS) return '';
    if (child.localName === 't') return shownRunText(wordText(child), formatting);
    if (child.localName === 'sym') return symbolText(child, formatting.fontFamily).text;
    return child.localName === 'noBreakHyphen' ? '-' : '';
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
 * instruction, except in a SET or ASK field, complex or simple, which shows nothing (see
 * UNSHOWN_RESULT_FIELDS): all of it is. Only fields that end count: a field whose end never comes (a damaged file) leaves
 * out nothing of its own instruction, so it can't swallow the rest of the part; a field nested in
 * it that ends still leaves out its own instruction. A text box is a story of its own, whose
 * fields can't end the fields around it; one anchored in an instruction is part of it. Field
 * characters that don't count (see
 * fieldCharCounts) are skipped. A run's content in other namespaces (mc:AlternateContent around a
 * picture) is in an instruction as the run's Word content is, and so is an equation (m:oMath).
 * @param {Element} element - An element of a parsed part
 * @returns {boolean}
 */
function inFieldInstruction(element) {
    const doc = element.ownerDocument;
    if (!FIELD_INSTRUCTION_CONTENT.has(doc)) FIELD_INSTRUCTION_CONTENT.set(doc, fieldInstructionContent(doc));
    return FIELD_INSTRUCTION_CONTENT.get(doc).has(element);
}

/**
 * Whether a paragraph's mark stands in the instruction of a complex field that ends: Word hides the
 * whole field code, the marks between its paragraphs included, so what stands before the field and its
 * result are one paragraph
 * @param {Element} para - The w:p element
 * @returns {boolean}
 */
function markInFieldInstruction(para) {
    return inFieldInstruction(para);
}

/**
 * The run content and simple fields of a document that stand in the instruction of a complex field
 * that ends (see inFieldInstruction), and the paragraphs whose mark does (see markInFieldInstruction),
 * in one pass in document order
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
    const newStory = (element, anchors) => ({ element, open: [], anchors, paragraphs: [] });
    const marks = [];
    const body = newStory(null, []);
    // The text boxes holding this point, innermost last, under the main story
    const stories = [body];
    const instructionField = story => {
        const field = story.open[story.open.length - 1];
        return !field ? null : field.inResult ? field.outer : field;
    };
    // Each element met in an instruction, with the innermost field of its story whose instruction
    // it is in, whether it is in that field's result, and those its text box is anchored in
    const met = [];
    const isSeparated = field => Boolean(field && field.separated);
    // The simple fields whose result isn't shown
    const unshown = [];
    // The complex fields that ended, with their story's paragraphs
    const endedFields = [];
    // A SET or ASK field in a field that never ends may have taken that field's end for its own missing
    // one (a damaged file), and what is between them is that field's result: it hides only its instruction, and
    // its result is hidden only by an instruction it stands in itself. Fields end innermost first, so one of
    // those around it never ends when the outermost doesn't.
    const hides = (field, inResult) => {
        while (field && inResult && field.outermost && !field.outermost.ended) [field, inResult] = [field.outer, field.inOuterResult];
        return Boolean(field && field.ended);
    };
    for (const el of doc.getElementsByTagName('*')) {
        while (stories.length > 1 && !stories[stories.length - 1].element.contains(el)) stories.pop();
        const story = stories[stories.length - 1];
        const name = el.namespaceURI === WORD_NS ? el.localName : '';
        if (name === 'txbxContent') {
            const anchor = instructionField(story);
            stories.push(newStory(el, anchor ? [anchor, ...story.anchors] : story.anchors));
            continue;
        }
        if (name === 'p') story.paragraphs.push(el);
        const inRun = Boolean(runHolding(el));
        const isMath = el.namespaceURI === MATH_NS && el.localName === 'oMath';
        if (!(inRun || isMath || name === 'fldSimple') || name === 'rPr' || name === 'delInstrText') continue;
        const field = story.open[story.open.length - 1];
        if (name === 'instrText') {
            if (field && !field.separated && fieldCharCounts(el)) field.code += el.textContent || '';
            continue;
        }
        const instruction = instructionField(story);
        if (instruction || story.anchors.length > 0) met.push([el, instruction, isSeparated(instruction), story.anchors]);
        if (name === 'fldSimple' && UNSHOWN_RESULT_FIELDS.includes(fieldCode(el.getAttribute('w:instr') || ''))) unshown.push(el);
        if (name !== 'fldChar' || !fieldCharCounts(el)) continue;
        const type = el.getAttribute('w:fldCharType');
        if (type === 'begin') {
            // A field begun in another's instruction is part of it (see met above)
            story.open.push({ code: '', separated: false, inResult: false, ended: false, outer: instruction, inOuterResult: isSeparated(instruction),
                outermost: story.open[0], from: story.paragraphs.length - 1, to: -1 });
        } else if (type === 'separate' && field) {
            // A second separate belongs to a field around this one, whose own end is missing (a
            // damaged file): what follows is that field's result
            field.inResult = field.separated || !UNSHOWN_RESULT_FIELDS.includes(fieldCode(field.code));
            field.separated = true;
            field.to = story.paragraphs.length - 1;
        } else if (type === 'end' && field) {
            story.open.pop().ended = true;
            field.last = story.paragraphs.length - 1;
            // The marks of a field nested in an instruction are the outer field's
            if (!field.outer) endedFields.push([field, story.paragraphs]);
        }
    }
    for (const [field, paragraphs] of endedFields) {
        const to = field.inResult || (field.separated && !hides(field, true)) ? field.to : field.last;
        marks.push(...paragraphs.slice(Math.max(field.from, 0), to));
    }
    const content = new Set([...marks, ...met.filter(([, field, inResult, anchors]) =>
        hides(field, inResult) || anchors.some(anchor => anchor.ended)).map(([el]) => el)]);
    for (const field of unshown) for (const el of field.getElementsByTagName('*')) content.add(el);
    return content;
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
 * The character a SYMBOL field draws ({ SYMBOL 254 \f "Wingdings" }): its code, decimal or 0x hex, in
 * the font its \f names, at the size its \s gives. The code is Unicode with \u, a glyph of a symbol
 * font (as w:sym's w:char), and else one of the Windows Turkish code page.
 * @param {string} instruction
 * @returns {{text?: string, sym?: {font: string, char: string}, font: string, size: number}|null} null for an unreadable code
 */
function symbolFieldContent(instruction) {
    const match = /^\s*SYMBOL\s+"?(0x[0-9A-Fa-f]+|\d+)"?/i.exec(instruction);
    const code = match ? Number(match[1]) : NaN;
    if (!isWritableCode(code)) return null;
    const named = /\\f\s*(?:"([^"]*)"|([^\s\\]+))/i.exec(instruction);
    const font = named ? (named[1] ?? named[2]).trim() : '';
    const sized = /\\s\s*"?(\d+(?:[.,]\d+)?)/i.exec(instruction);
    const size = sized ? Number(sized[1].replace(',', '.')) : 0;
    if (font && isPictorialFont(font) && (code <= 0xFF || (code >= 0xF000 && code <= 0xF0FF))) {
        return { sym: { font, char: (0xF000 | (code & 0xFF)).toString(16).toUpperCase() }, font: '', size };
    }
    const unicode = /\\u/i.test(instruction) || code > 0xFF;
    const text = unicode ? String.fromCodePoint(code) : new TextDecoder('windows-1254').decode(new Uint8Array([code]));
    // A code the code page leaves empty decodes to a control character
    return /[\u007F-\u009F]/.test(text) ? null : { text, font, size };
}

/**
 * The linear text of an EQ field's formula, in the form an equation's has (see DocxParser.mathText):
 * \f(a;b) is a/b, \r(n;x) n√(x), \s\up(x) ^x and \s\do(x) _x, \b(x) the text in its brackets,
 * \a a matrix, \i an integral, sum or product with its limits, \l a list, and \o and \x the text
 * they overstrike or box. The parts are separated by ";" or, in a formula without one, by ",". A
 * character after "\" that isn't a letter is that character.
 * @param {string} instruction - The field instruction
 * @returns {string} '' for another field, or one with no text
 */
function equationFieldText(instruction) {
    const code = /^\s*EQ\b/i.exec(instruction);
    if (!code) return '';
    const formula = instruction.slice(code[0].length).replace(/\\\*\s*(?:MERGEFORMAT|CHARFORMAT)\b/gi, '').trim();
    const separator = /(?:^|[^\\]);/.test(formula) ? ';' : ',';
    const operand = text => (text === '' || SIMPLE_MATH_OPERAND.test(text) ? text : `(${text})`);
    let at = 0;
    const skipSpaces = () => {
        while (formula[at] === ' ') at++;
    };
    // The parts in the brackets that follow, or null when none do
    const readParts = depth => {
        skipSpaces();
        if (formula[at] !== '(') return null;
        at++;
        const parts = [];
        for (;;) {
            parts.push(readText(depth + 1).trim());
            if (formula[at++] !== separator) return parts;
        }
    };
    // The options before the brackets: \up8, \ac, \co3 and, naming a bracket or operator, \lc\{
    const readOptions = () => {
        const options = {};
        for (;;) {
            skipSpaces();
            const match = /^\\(lc|rc|bc|fc|vc)\s*\\(.)|^\\([a-z]+)\s*(-?\d*)/i.exec(formula.slice(at, at + 40));
            if (!match) return options;
            at += match[0].length;
            options[(match[1] || match[3]).toLowerCase()] = match[1] ? match[2] : match[4];
        }
    };
    const draw = (name, depth) => {
        const start = at;
        const options = readOptions();
        const parts = readParts(depth);
        if (parts === null) {
            at = start;
            return '';
        }
        const [first = '', second = '', third = ''] = parts;
        switch (name) {
            case 'f': return parts.length > 1 ? `${operand(first)}/${operand(second)}` : first;
            case 'r': return parts.length > 1 ? `${operand(first)}√(${second})` : `√(${first})`;
            case 's': {
                const script = 'do' in options ? '_' : 'up' in options ? '^' : '';
                const own = script ? script + operand(parts.join(' ')) : parts.join(' ');
                // A subscript may follow its superscript in the same \s
                skipSpaces();
                return /^\\(?:up|do|ai|di)\b|^\\(?:up|do|ai|di)\d/i.test(formula.slice(at, at + 12)) ? own + draw('s', depth) : own;
            }
            case 'b': {
                const pairs = { '(': ')', '[': ']', '{': '}', '<': '>' };
                const both = options.bc;
                const left = both || options.lc || ('rc' in options ? '' : '(');
                const right = both ? pairs[both] || both : options.rc || ('lc' in options ? '' : ')');
                return left + first + right;
            }
            case 'a': {
                const columns = Math.max(1, Number(options.co) || 1);
                if (columns === 1) return parts.join('; ');
                const rows = [];
                for (let i = 0; i < parts.length; i += columns) rows.push(`[${parts.slice(i, i + columns).join(', ')}]`);
                return `matrix(${rows.join(', ')})`;
            }
            case 'i': {
                const sign = options.fc || options.vc || ('su' in options ? '∑' : 'pr' in options ? '∏' : '∫');
                return `${sign}${first ? `_${operand(first)}` : ''}${second ? `^${operand(second)}` : ''}${third ? ` ${third}` : ''}`;
            }
            case 'l': return parts.join(separator);
            case 'd': return first || (/^\d+$/.test(options.fo || '') ? ' ' : '');
            case 'o': {
                // A number in a circle, as Word's Enclose Characters writes it
                const ring = parts.length === 2 && /^[○◯]$/.test(first) ? second : '';
                if (/^(?:[1-9]|1\d|20)$/.test(ring)) return String.fromCharCode(0x245F + Number(ring));
                return ring ? `(${ring})` : parts.filter(part => !/^[○◯□△◇]$/.test(part)).join('');
            }
            default: return parts.join(' ');
        }
    };
    const readText = depth => {
        let text = '';
        // The brackets open here that belong to the text itself: a separator in them, as in (100,50), is text
        let own = 0;
        while (at < formula.length) {
            const character = formula[at];
            if (depth > 0 && own === 0 && (character === ')' || character === separator)) break;
            at++;
            if (depth > 0 && (character === '(' || character === ')')) {
                own += character === '(' ? 1 : -1;
                text += character;
            } else if (character !== '\\') {
                text += character;
            } else {
                const name = /^[a-z]/i.exec(formula.slice(at, at + 1));
                if (name && depth < 50) {
                    at++;
                    text += draw(name[0].toLowerCase(), depth);
                } else {
                    text += formula[at] || '';
                    at++;
                }
            }
        }
        return text;
    };
    return readText(0).trim();
}

/**
 * What Word draws for a field that stores no result: a MACROBUTTON's or GOTOBUTTON's display text
 * (see displayFieldText), an EQ formula's linear text (see equationFieldText) or a SYMBOL's
 * character (see symbolFieldContent)
 * @param {string} instruction - The field instruction
 * @returns {{code: string, start: number, text?: string, sym?: Object, font?: string, size?: number}|null}
 *   start is where in the instruction the run is whose formatting it takes; null for any other field
 */
function drawnFieldContent(instruction) {
    const code = fieldCode(instruction);
    const start = Math.max(0, instruction.search(/\S/));
    if (code === 'EQ') {
        const text = equationFieldText(instruction);
        return text ? { code, start, text } : null;
    }
    if (code === 'SYMBOL') {
        const content = symbolFieldContent(instruction);
        return content && { code, start, ...content };
    }
    return displayFieldText(instruction);
}

/**
 * A field's code: the first word of its instruction, in capitals. A formula's is its = sign, as in
 * { = { MERGEFIELD Tutar } * 1,18 }.
 * @param {string} instruction
 * @returns {string} '' when it has none
 */
function fieldCode(instruction) {
    const match = /^\s*(=|[A-Za-z]+)/.exec(instruction);
    return match ? match[1].toUpperCase() : '';
}

/**
 * Give each MACROBUTTON, GOTOBUTTON, EQ and SYMBOL field of a part that stores no result the result
 * Word shows for it (see drawnFieldContent), so it is written, located and reported as any
 * field's result is. An EQ or SYMBOL whose stored result is empty gets it too. Word saves these fields with no result: a complex field (w:fldChar begin, its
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
 * @returns {Map<Element, string>} The code of each field given a result, by its w:fldChar begin or
 *   its w:fldSimple
 */
function addDisplayFieldResults(doc) {
    const drawn = new Map();
    const qualified = (like, name) => like.prefix ? `${like.prefix}:${name}` : name;
    const create = (like, name) => doc.createElementNS(WORD_NS, qualified(like, name));
    const createWith = (like, name, attributes) => {
        const element = create(like, name);
        for (const [key, value] of Object.entries(attributes)) element.setAttributeNS(WORD_NS, `w:${key}`, value);
        return element;
    };
    // The run holding what a field draws, in the formatting of a run of its instruction
    const resultRun = (like, display, rPr = null) => {
        const run = create(like, 'r');
        const own = rPr ? rPr.cloneNode(true) : create(like, 'rPr');
        const set = (name, attributes) => {
            const old = childElement(own, name);
            if (old) old.remove();
            own.appendChild(createWith(like, name, attributes));
        };
        if (display.font) set('rFonts', { ascii: display.font, hAnsi: display.font });
        if (display.size > 0) set('sz', { val: String(Math.round(display.size * 2)) });
        if (own.children.length > 0) run.appendChild(own);
        if (display.sym) {
            run.appendChild(createWith(like, 'sym', display.sym));
        } else {
            const t = create(like, 't');
            t.setAttribute('xml:space', 'preserve');
            t.textContent = display.text;
            run.appendChild(t);
            if (display.code === 'EQ' && /[/^_√]/.test(display.text)) EQUATION_FIELD_RUNS.add(run);
        }
        return run;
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
        if (name === 'rPr' || name === 'r' || name === 'p' || !runHolding(el) || !fieldCharCounts(el)) continue;
        const open = story(el);
        if (name !== 'fldChar' && name !== 'instrText') {
            for (const outer of open) if (outer.separated) outer.filled = true;
            continue;
        }
        const field = open[open.length - 1];
        if (name === 'instrText') {
            if (field && !field.separated) field.parts.push(el);
            continue;
        }
        const type = el.getAttribute('w:fldCharType');
        if (type === 'begin') {
            nestIn(open);
            open.push({ begin: el, parts: [], separated: false, nested: false, filled: false });
        }
        else if (type === 'separate' && field) field.separated = true;
        else if (type === 'end' && field) {
            open.pop();
            if (!field.filled && !field.nested) complete.push({ ...field, end: el });
        }
    }

    for (const { begin, parts, end, separated } of complete) {
        const display = drawnFieldContent(parts.map(part => part.textContent || '').join(''));
        if (!display || (separated && !DRAWN_FIELDS.includes(display.code))) continue;
        // The w:instrText where the display text, or the field code, starts gives its formatting
        let offset = 0;
        const startPart = parts.find(part => {
            offset += (part.textContent || '').length;
            return offset > display.start;
        });
        // A result run just before the end: the end's run is split there when it holds anything
        // before the end, so the result follows all of the instruction
        const endRun = runHolding(end);
        // An end wrapped in mc:AlternateContent can't be split off its run
        if (end.parentElement !== endRun) continue;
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
        if (!separated) {
            const separateRun = create(endRun, 'r');
            separateRun.appendChild(createWith(endRun, 'fldChar', { fldCharType: 'separate' }));
            before.parentNode.insertBefore(separateRun, before);
        }
        before.parentNode.insertBefore(resultRun(endRun, display, childElement(runHolding(startPart), 'rPr')), before);
        drawn.set(begin, display.code);
    }

    for (const fldSimple of simple) {
        const display = drawnFieldContent(fldSimple.getAttribute('w:instr') || '');
        if (!display) continue;
        fldSimple.appendChild(resultRun(fldSimple, display));
        drawn.set(fldSimple, display.code);
    }
    return drawn;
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
        if (el.localName === 't' && drawn && paragraphs.length > 0) {
            paragraphs[paragraphs.length - 1] += el.namespaceURI === WORD_NS ? wordText(el) : el.textContent || '';
        }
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
 *   underline?: boolean, font?: ?string, size?: ?number, color?: string, unfilled?: boolean}>}>} paragraphs - align
 *   is a w:jc value, size in points, color '#RRGGBB'; unfilled is text drawn with no color; a line feed in a run's
 *   text is a line break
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
        for (const { text, bold, italic, underline, font, size, color, unfilled } of runs) {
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
            if (color) element('color', properties, color.replace('#', ''));
            if (size) element('sz', properties, Math.round(size * 2));
            if (unfilled) {
                const fill = holder.ownerDocument.createElementNS(WORDML_2010_NS, 'w14:textFill');
                fill.appendChild(holder.ownerDocument.createElementNS(WORDML_2010_NS, 'w14:noFill'));
                properties.appendChild(fill);
            }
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
 * What VML WordArt's letters are drawn in: its shape's fill, where they have no outline, shadow or depth in another color
 * @param {Element} shape
 * @returns {{color?: string, unfilled?: boolean}} unfilled: nothing of them can be seen; empty for letters of more than
 *   one color, or one that can't be read, which are written in the text's
 */
function wordArtColor(shape) {
    const fill = childElement(shape, 'fill', VML_NS);
    const stroke = childElement(shape, 'stroke', VML_NS);
    if (vmlBoolean(childElement(shape, 'shadow', VML_NS), 'on') || vmlBoolean(childElement(shape, 'extrusion', OFFICE_NS), 'on')) return {};
    const shows = (element, name) => {
        const opacity = vmlFixed(element ? element.getAttribute('opacity') : null);
        return vmlSetting(shape, element, name) && !(opacity !== null && 1 - opacity >= UNSEEN_TRANSPARENCY);
    };
    const colorOf = (element, name, usual) => vmlColor((element && element.getAttribute('color')) || shape.getAttribute(name) || usual);
    const outlined = shows(stroke, 'stroked');
    if (!shows(fill, 'filled')) return outlined ? {} : { unfilled: true };
    if (fill && !['', 'solid'].includes((fill.getAttribute('type') || '').trim().toLowerCase())) return {};
    const color = colorOf(fill, 'fillcolor', 'white');
    return !color || (outlined && colorOf(stroke, 'strokecolor', 'black') !== color) ? {} : { color };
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
            size: points >= WORDART_FONT_SIZES.min && points <= WORDART_FONT_SIZES.max ? points : null,
            ...wordArtColor(shape)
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
 * The shape whose text box holds an element
 * @param {Element} textBox - The w:txbxContent element
 * @returns {Element|null} A wps:wsp or VML shape
 */
function textBoxShape(textBox) {
    let shape = textBox.parentElement;
    while (shape && shape.localName !== 'wsp' && !(shape.namespaceURI === VML_NS && shape.localName !== 'textbox')) shape = shape.parentElement;
    return shape;
}

/**
 * Whether what doesn't fit in a text box goes on in another one (see isLinkedBox)
 * @param {Element} shape - A wps:wsp or VML shape
 * @returns {boolean}
 */
function continuesInAnotherBox(shape) {
    if (shape.namespaceURI === VML_NS) {
        const box = childElement(shape, 'textbox', VML_NS);
        return Boolean(box && vmlStyleValue(box, 'mso-next-textbox'));
    }
    const box = childElement(shape, 'txbx', WORDPROCESSING_SHAPE_NS);
    const id = (box && box.getAttribute('id')) || '';
    return Array.from(shape.ownerDocument.getElementsByTagNameNS(WORDPROCESSING_SHAPE_NS, 'linkedTxbx'))
        .some(link => (link.getAttribute('id') || '') === id);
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
    return !isOffValue(property.getAttributeNS(MATH_NS, 'val'));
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
 * The height of a single-spaced line as a share of its font size (see SINGLE_LINE_SHARES)
 * @param {?string} fontFamily
 * @returns {number}
 */
function singleLineShare(fontFamily) {
    const name = String(fontFamily || '').toLowerCase();
    return Object.hasOwn(SINGLE_LINE_SHARES, name) ? SINGLE_LINE_SHARES[name] : USUAL_SINGLE_LINE_SHARE;
}

/**
 * How an exact or at-least line height is written: as the multiple of single spacing that gives the
 * line of the paragraph's largest text that height. An exact height below single spacing can't be:
 * those lines are single-spaced, but an empty line, which has nothing to cut off, gets letters
 * small enough for it. A paragraph with a picture is single-spaced, as a multiple would count the picture's height.
 * @param {{line: number, lineRule: string}} height - line in twentieths of a point
 * @param {Array<Object>} items - The paragraph's parsed items
 * @param {{fontFamily: ?string, fontSize: ?number}} mark - Its mark's font, which an empty line has
 * @param {boolean} [numbered] - Whether it shows a list marker, so it isn't empty
 * @returns {{spacing: number, changed: boolean, emptySize: ?number}} spacing: 1 for single; changed:
 *   the height isn't that of the text itself, so the lines are only about as in Word; emptySize:
 *   the largest font size an empty line may have
 */
function fixedLineHeight({ line, lineRule }, items, mark, numbered = false) {
    const points = line / 20;
    const heightOf = ({ fontFamily, fontSize }) => (fontSize || 12) * singleLineShare(fontFamily);
    const empty = !numbered && nothingLeft(items) && !items.some(item => item.underline || item.strike || item.background);
    const letters = items.filter(item => item.type === 'tab' || item.type === 'break' || (item.type === 'text' && item.text !== ''));
    const heights = letters.length > 0 ? letters.map(heightOf) : [heightOf(mark || {})];
    const largest = heights.reduce((most, height) => Math.max(most, height), 0);
    const spacing = Math.max(1, points / largest);
    if (empty) {
        const tooHigh = lineRule === 'exact' && points < largest;
        return { spacing, changed: false, emptySize: tooHigh ? Math.max(1, Math.round(points / singleLineShare((letters[0] || mark || {}).fontFamily))) : null };
    }
    const words = letters.filter(item => item.type === 'text' && item.text.trim() !== '');
    const smallest = (words.length > 0 ? words.map(heightOf) : heights).reduce((least, height) => Math.min(least, height), Infinity);
    const picture = items.some(item => item.type === 'image');
    const taller = points > smallest * (1 + LINE_HEIGHT_TOLERANCE);
    const changed = lineRule === 'exact' ? picture || taller || points < largest * (1 - LINE_HEIGHT_TOLERANCE) : taller;
    return { spacing: picture ? 1 : spacing, changed, emptySize: null };
}

/**
 * Whether Word cuts off a part of a picture on an exactly spaced line: such a line is no higher than it
 * is told, and shows only the lowest strip of a higher picture in it
 * @param {{line: number, lineRule: string}} height - line in twentieths of a point
 * @param {Array<Object>} items - The paragraph's parsed items
 * @param {WeakSet} floating - Pictures that aren't on the line
 * @returns {boolean}
 */
function cutsPicture({ line, lineRule }, items, floating) {
    const points = line / 20;
    return lineRule === 'exact' && items.some(item => item.type === 'image' && item.data && !floating.has(item) &&
        item.height > points * CUT_PICTURE_SHARE && item.height - points >= CUT_PICTURE_HEIGHT);
}

/**
 * The indents a paragraph is given, in points, before those past the margin are brought back (see clampMarginIndents)
 * @param {Object} layout - Merged paragraph properties
 * @returns {{leftIndent: number, rightIndent: number, firstLineIndent: number}}
 */
function givenIndents({ leftIndent, rightIndent, firstLineIndent, leftIndentTwips, firstLineIndentTwips }) {
    const points = (twips, rounded) => (Number.isFinite(twips) ? twips / 20 : rounded || 0);
    return { leftIndent: points(leftIndentTwips, leftIndent), rightIndent: rightIndent || 0, firstLineIndent: points(firstLineIndentTwips, firstLineIndent) };
}

/**
 * Whether an exactly spaced line is too low for the words on it to be read
 * @param {{line: number, lineRule: string}} height - line in twentieths of a point
 * @param {Array<Object>} items - The paragraph's parsed items
 * @returns {boolean}
 */
function cutsWords({ line, lineRule }, items) {
    return lineRule === 'exact' && items.some(item => item.type === 'text' && item.fontSize > UNSEEN_TEXT_SIZE && HAS_WORDS.test(item.text) &&
        line / 20 < item.fontSize * LEAST_LINE_SHARE);
}

/**
 * About how high a paragraph's text is, taking a letter as half as wide as its size
 * @param {Object} paragraph - A parsed paragraph, its line spacing settled
 * @param {number} width - Its lines' width in points
 * @returns {number} Points
 */
function paragraphHeight(paragraph, width) {
    // The height of one line after another, each line's letters and largest text
    let height = 0;
    let letters = 0;
    let line = 0;
    const endLine = () => {
        height += Math.max(1, Math.ceil(letters / width)) * line * (paragraph.lineSpacing || 1);
        letters = 0;
        line = 0;
    };
    for (const item of paragraph.runs) {
        if (item.type === 'image') {
            height += item.height || 0;
            continue;
        }
        const size = item.fontSize || 12;
        line = Math.max(line, size * singleLineShare(item.fontFamily));
        if (item.type === 'break') endLine();
        else if (item.type === 'text') letters += item.text.length * size / 2;
    }
    endLine();
    return height;
}

// Drawings in front of the text (see DocxParser.reportCovers). A shape with less than this share of opacity lets the
// text under it be read; a smaller box, or one less of whose width lies on a line, hides no word (points)
const COVER_OPACITY = 0.9;
const MIN_COVER_WIDTH = 6;
const MIN_COVER_HEIGHT = 4;
// How far off the place of a line is taken to be: a few points, and a share of its distance from where it is known
const LAYOUT_SLACK = 3;
const LAYOUT_DRIFT = 0.05;
// The least room beside a drawing that Word sets a line of text in: an inch
const MIN_WRAPPED_LINE = 72;
// The part of a line under its baseline, and the height of its small letters over it, as shares of the font size
const DESCENT = 0.22;
const SMALL_LETTERS = 0.5;
// The share of that height a row has to show, from the top, for its line to be read (see reportClippedText)
const READABLE_SHARE = 1 / 3;
const MAX_LAYOUT_DRIFT = 40;
// How near a page's edge, in points, words have to be to be past it: printers leave that strip white, and widths are estimated
const EDGE_SLACK = 6;
// The space between a table cell's edge and its text, Word's default
const CELL_TEXT_INSET = 5.4;
// And between a text box's edges and its text
const TEXT_BOX_INSETS = { side: 7.2, top: 3.6 };
// Preset shapes that are a line, an arrow, or open in the middle, so their fill doesn't cover the box they stand in
const OPEN_SHAPES = /^(?:line|arc|frame|halfFrame|donut|noSmoking|blockArc)$|connector|brac(?:e|ket)|arrow/i;

const HAS_WORDS = /[\p{L}\p{N}]/u;
// Text of this size or less, in points, can't be seen: the PDF conversion's limit (see MIN_TEXT_SIZE in pdf-parser.js)
const UNSEEN_TEXT_SIZE = 1;
// How far each letter is moved back over the one before it, as a share of its size, for them to be one blot
const PILED_LETTERS = 0.4;
// The least height of an exactly spaced line, as a share of its letters' size, that shows half of its small letters:
// a fifth of the line is below the baseline
const LEAST_LINE_SHARE = 0.31;

// How far apart two colors' red, green or blue may be, and their contrast (see contrastRatio), for text in the one
// to disappear on the other
const SAME_COLOR_STEP = 24;
const SAME_COLOR_CONTRAST = 1.1;
// The contrast on white, or next to it, up to which a color of any hue is lost to the eye: a pale yellow
const PALE_COLOR_CONTRAST = 1.04;

/**
 * Whether text in a color can't be seen on a background: they are the same, or as good as
 * @param {string} color - '#RRGGBB'
 * @param {string} background
 * @returns {boolean} false for one that can't be read
 */
function blendsIn(color, background) {
    const contrast = contrastRatio(color, background);
    if (!(contrast <= SAME_COLOR_CONTRAST)) return false;
    if (contrast <= PALE_COLOR_CONTRAST && contrastRatio(background, '#FFFFFF') <= SAME_COLOR_CONTRAST) return true;
    // Red and green of one brightness have no contrast, but are told apart
    return isNearColor(color, background);
}

/** Whether two colors ('#RRGGBB') have about as much red, green and blue */
function isNearColor(color, other) {
    const channels = hex => [0, 2, 4].map(at => parseInt(hex.replace('#', '').slice(at, at + 2), 16));
    const values = channels(other);
    return channels(color).every((value, i) => Math.abs(value - values[i]) <= SAME_COLOR_STEP);
}

/** Whether text in a color can't be seen on a gradient or pattern: it is lost in one of its colors, and near the others */
function blendsInAll(color, colors) {
    return colors.every(other => blendsIn(color, other)) ||
        (colors.some(other => blendsIn(color, other)) && colors.every(other => isNearColor(color, other)));
}

/**
 * The color of a gradient that hardly changes, or is pale all over: text filled with it is as good as in one color
 * @param {Array<string|null>} stops - 6 hex digits each, null for one that can't be read
 * @returns {string|null} '#RRGGBB', the darkest one
 */
function plainGradient(stops) {
    if (stops.length === 0 || !stops.every(Boolean)) return null;
    const colors = stops.map(stop => `#${stop}`);
    const [darkest] = [...colors].sort((a, b) => contrastRatio(b, '#FFFFFF') - contrastRatio(a, '#FFFFFF'));
    return colors.every(color => isNearColor(color, darkest)) || blendsIn(darkest, '#FFFFFF') ? darkest : null;
}

// The parsed items a reader of the document can't see, or may not be able to: no finding may quote them (see UnseenWords)
const UNSEEN_ITEMS = new WeakSet();

/**
 * Keep the text that can't be seen on what Word draws behind it as it is: its color stays, and a paragraph's shading or
 * text box's fill that isn't written goes behind the letters. Text in no color of its own is black or white, whichever shows.
 * Transparent text (see settleTextFill) takes the color of what is behind it, white on white where that isn't known.
 * Letters that would be lost but for the outline around them take its color.
 * @param {Array<Object>} items - Parsed items
 * @param {string} written - The fill they are written on, '' for one that isn't known
 * @returns {Array<Object>} The items that can't be seen
 */
function hideUnseenText(items, written) {
    const found = [];
    for (const item of items) {
        // Blanks matter only where a line under them, as transparent as the text, would show
        if (item.type !== 'text' || !item.color || (item.text.trim() === '' && !item.unseen)) continue;
        const drawn = item.background || (item.backdrop === undefined ? written : item.backdrop);
        if (item.unseen) item.color = drawn || '#FFFFFF';
        else if (!drawn || !blendsIn(item.color, drawn)) continue;
        else if (item.outlineColor && !blendsIn(item.outlineColor, drawn)) {
            // Only its outline shows, as of Word's white WordArt letters, and the UDF has none
            item.color = item.outlineColor;
            continue;
        }
        if (!item.background && !(drawn && written && blendsIn(item.color, written))) item.background = drawn || item.color;
        // Dots or dashes in white only make room, which settleSight doesn't report
        found.push(item);
    }
    return found;
}

/**
 * Give the text of a text box whose fill was not one plain color (see markBackdrop) what it stands on, once that is known.
 * Where a gradient or pattern has more than one color, that is one of them if the text is unseen, or readable, on all.
 * @param {Array<Object>} items - Parsed items
 * @param {Array<string>|null} colors - '#RRGGBB'; none for something that can't be told, null for what they are written on
 */
function settleBackdrop(items, colors) {
    for (const item of items) {
        if (item.backdrop !== '') continue;
        if (!colors) {
            delete item.backdrop;
        } else if (colors.length > 0 && (item.unseen || blendsInAll(item.color, colors))) {
            item.backdrop = colors.find(color => blendsIn(item.color, color)) || colors[0];
        } else if (colors.length > 0) {
            const nearest = colors.reduce((a, b) => (contrastRatio(item.color, b) < contrastRatio(item.color, a) ? b : a));
            if (contrastRatio(item.color, nearest) >= MIN_CONTRAST) item.backdrop = nearest;
        }
    }
}

/** Whether a shape's fill (see DocxParser.shapeFill) can be told from the white page */
function showsOnPage(fill) {
    return Boolean(fill) && !(fill.length > 0 && fill.every(color => color.toUpperCase() === '#FFFFFF'));
}

/**
 * The text of a paragraph that a finding may quote: without what can't be seen (see settleSight)
 * @param {Array<Object>} items - Its parsed items
 * @returns {string}
 */
function quotableText(items) {
    return paragraphText({ runs: items.filter(item => !UNSEEN_ITEMS.has(item)) });
}

/**
 * The words that may be unseen in Word but are written so that they can be read, as what they stand on can't be told:
 * light text, which is written without its color (see readableRun in udf-generator.js), and any on its text box's picture
 * @param {Array<Object>} items - Parsed items
 * @param {string} written - The fill they are written on, '' for one that isn't known
 * @param {boolean} [onPicture] - Whether their text box is filled with a picture
 * @returns {Array<Object>} Their items
 */
function doubtfulText(items, written, onPicture = false) {
    return items.filter(item => item.type === 'text' && item.color && item.backdrop === '' && !item.background && !item.unseen && HAS_WORDS.test(item.text) &&
        (onPicture || contrastRatio(item.color, written || '#FFFFFF') < MIN_CONTRAST));
}

/**
 * The words of a paragraph that are too small to be seen. They are written in their size, so they stay unreadable.
 * @param {Array<Object>} items - Parsed items
 * @returns {Array<Object>} Their items
 */
function tinyText(items) {
    return items.filter(item => item.type === 'text' && item.fontSize <= UNSEEN_TEXT_SIZE && HAS_WORDS.test(item.text));
}

/**
 * Keep the words of some paragraphs that a reader can't see, or may not, out of every finding (see UNSEEN_ITEMS)
 * @param {Array<Object>} paragraphs - Parsed
 */
function hideFromNotes(paragraphs) {
    for (const { marker, runs } of paragraphs) for (const item of [...(marker || []), ...runs]) UNSEEN_ITEMS.add(item);
}

/**
 * Whether a list item's marker is hidden and has words, not only a number, such as 'MADDE' in 'MADDE 1'
 * @param {{run: {hidden: boolean}}} place - See listPlaces
 * @param {{lvlText?: string, format?: string}} numbering
 * @returns {boolean}
 */
function hidesMarkerWords({ run }, { lvlText = '', format }) {
    return run.hidden && format !== 'bullet' && /\p{L}{2}/u.test(lvlText);
}

/**
 * Decide which words of a paragraph a reader of the document can see: the one place that does, for the text and the list
 * markers of the body, table cells, text boxes, headers, footers and notes, equations, fields and symbols included. Each
 * is an item here, with its color, what is behind it and its size, however the document gives them. (Text that is formatted as
 * hidden or deleted never becomes an item; what is covered or cut off by its place on the page, see reportClippedText
 * and reportCovers.) What can't be seen is written so that it stays unseen, or as doubtful, and is never quoted.
 * @param {Array<Object>} items - Parsed items, some changed in place (see hideUnseenText)
 * @param {string} written - The fill they are written on, '' for one that isn't known
 * @param {WeakSet} onPictures - The items in text boxes filled with a picture
 * @returns {Array<string>} The findings to make, once each
 */
function settleSight(items, written, onPictures) {
    const findings = [];
    const note = (code, unseen) => {
        for (const item of unseen) UNSEEN_ITEMS.add(item);
        if (unseen.some(({ text }) => HAS_WORDS.test(text))) findings.push(code);
    };
    note('sameColorText', hideUnseenText(items, written));
    note('doubtfulText', doubtfulText(items, written, items.some(item => onPictures.has(item))));
    note('tinyText', tinyText(items));
    return findings;
}

/**
 * About where a paragraph's words stand, line by line. There are no fonts to measure with, so it is only as good
 * as estimatedWidth.
 * @param {Object} paragraph - A parsed paragraph, its line spacing settled
 * @param {number} left - Where its column starts
 * @param {number} width - How wide its column is, in points
 * @param {number} tabInterval - Points between the default tab stops
 * @param {WeakSet} floating - Pictures that take no room in Word
 * @param {function({least: number, most: number}): number} [measure] - The width to count with, by default the middle one
 * @returns {Array<{height: number, size: number, spans: Array<[number, number]>, pictures: Array<[number, number]>, ends: string}>}
 *   size: of its largest letters; spans, pictures: from where to where words and pictures are; ends: 'pageBreak' for a
 *   line a page break ends
 */
function paragraphLines(paragraph, left, width, tabInterval, floating, measure = ({ least, most }) => (least + most) / 2) {
    const start = left + (paragraph.leftIndent || 0);
    const end = Math.max(start + MIN_TEXT_COLUMN, left + width - (paragraph.rightIndent || 0));
    const markRun = paragraph.markRun || {};
    const lines = [];
    let x = start + (paragraph.firstLineIndent || 0);
    let line = null;
    const begin = () => {
        line = { height: 0, size: 0, spans: [], pictures: [], ends: '', tabbed: false };
    };
    const finish = ends => {
        if (line.height === 0) line.height = (markRun.fontSize || 12) * singleLineShare(markRun.fontFamily);
        // Exactly spaced lines are as high as Word is told, whatever is in them
        if (paragraph.lineRule === 'exact' && paragraph.line > 0) line.height = paragraph.line / 20;
        else line.height *= Math.max(1, paragraph.lineSpacing || 1);
        line.ends = ends;
        const free = Math.max(0, end - x);
        const shift = line.tabbed ? 0 : paragraph.alignment === 'right' ? free : paragraph.alignment === 'center' ? free / 2 : 0;
        for (const span of [...line.spans, ...line.pictures]) {
            span[0] += shift;
            span[1] += shift;
        }
        lines.push(line);
        begin();
        x = start;
    };
    const widthOf = item => measure(estimatedWidth(item));
    begin();
    const items = [...(paragraph.marker || []), ...paragraph.runs];
    items.forEach((item, i) => {
        if (item.type === 'break' || item.type === 'pageBreak') {
            finish(item.type);
            return;
        }
        if (item.type === 'tab') {
            line.tabbed = true;
            const stop = (paragraph.tabStops || []).find(({ position }) => left + position > x + 0.5);
            if (!stop) {
                x = left + (Math.floor((x - left) / tabInterval + 0.01) + 1) * tabInterval;
                return;
            }
            // The text after a right-aligned or centered stop ends there, or stands around it
            let after = 0;
            for (let k = i + 1; k < items.length && !['tab', 'break', 'pageBreak'].includes(items[k].type); k++) after += widthOf(items[k]);
            const share = stop.alignment === TAB_ALIGNMENTS.center ? 0.5 : [TAB_ALIGNMENTS.right, TAB_ALIGNMENTS.decimal].includes(stop.alignment) ? 1 : 0;
            x = Math.max(x, left + stop.position - after * share);
            return;
        }
        if (item.type === 'image') {
            if (floating.has(item) || !item.data) return;
            line.height = Math.max(line.height, item.height || 0);
            line.pictures.push([x, x + (item.width || 0)]);
            x += item.width || 0;
            return;
        }
        if (item.type !== 'text' || item.text === '') return;
        const size = item.fontSize || 12;
        const height = size * singleLineShare(item.fontFamily);
        const shown = HAS_WORDS.test(item.text);
        let rest = widthOf(item);
        const lead = rest * (item.text.length - item.text.trimStart().length) / item.text.length;
        const trail = rest * (item.text.length - item.text.trimEnd().length) / item.text.length;
        let from = x + lead;
        for (;;) {
            line.height = Math.max(line.height, height);
            line.size = Math.max(line.size, size);
            // The blanks a line wraps at don't start the next one
            const wraps = rest - trail > end - x && end - x < rest;
            const to = wraps ? end : x + rest - trail;
            if (shown && to > from) line.spans.push([from, to]);
            if (!wraps) break;
            rest -= Math.max(end - x, 1);
            x = end;
            finish('');
            from = x;
        }
        x += rest;
    });
    finish('');
    return lines;
}

/** Whether a floating drawing (see DocxParser.meetFloating) is in a header or footer */
function isInMargin({ location }) {
    return ['header', 'footer'].includes(location.kind);
}

/** Whether a DrawingML color or fill is as good as opaque: no a:alpha in it lets the text under it be read */
function isOpaqueFill(fill) {
    return Array.from(fill.getElementsByTagNameNS(DRAWING_NS, 'alpha')).every(alpha => {
        const share = drawingPercentage(alpha.getAttribute('val'));
        return share === null || share >= COVER_OPACITY * 100000;
    });
}

/**
 * What a DrawingML shape or picture hides the text under it with
 * @param {Element} member - A wps:wsp, a:sp, connector, pic:pic or a:pic
 * @returns {{blip: Element|null}|null} blip: the picture it shows, whose own transparency counts; null when the text shows through
 */
function drawingPaint(member) {
    const named = (element, name) => (element ? Array.from(element.children).find(el => el.localName === name) : undefined);
    const pictureOf = blip => {
        const alpha = blip && childElement(blip, 'alphaModFix', DRAWING_NS);
        const share = alpha ? drawingPercentage(alpha.getAttribute('amt')) : null;
        const clear = !blip || (share !== null && share < COVER_OPACITY * 100000) || childElement(blip, 'clrChange', DRAWING_NS);
        return clear ? null : { blip };
    };
    if (member.localName === 'pic') return pictureOf(named(named(member, 'blipFill'), 'blip'));
    const properties = named(member, 'spPr');
    const geometry = properties && childElement(properties, 'prstGeom', DRAWING_NS);
    if (member.localName === 'cxnSp' || (geometry && OPEN_SHAPES.test(geometry.getAttribute('prst') || ''))) return null;
    const fillOf = element => Array.from(element ? element.children : []).find(el => el.namespaceURI === DRAWING_NS && /Fill$/.test(el.localName));
    let fill = fillOf(properties);
    for (let el = member.parentElement; fill && fill.localName === 'grpFill' && el; el = el.parentElement) {
        const group = named(el, 'grpSpPr');
        if (group) fill = fillOf(group);
    }
    if (!fill) {
        const reference = named(named(member, 'style'), 'fillRef');
        return reference && !['', '0', '1000'].includes((reference.getAttribute('idx') || '').trim()) && isOpaqueFill(reference) ? { blip: null } : null;
    }
    if (fill.localName === 'blipFill') return pictureOf(named(fill, 'blip'));
    return !['noFill', 'grpFill'].includes(fill.localName) && isOpaqueFill(fill) ? { blip: null } : null;
}

/**
 * The weight of a straight DrawingML line's opaque stroke, which drawn thick over a text hides it as a box does
 * @param {Element} member - See drawingPaint
 * @returns {number} Points; 0 for another shape
 */
function lineWeight(member) {
    const properties = Array.from(member.children).find(el => el.localName === 'spPr');
    const geometry = properties && childElement(properties, 'prstGeom', DRAWING_NS);
    const line = properties && childElement(properties, 'ln', DRAWING_NS);
    if (!line || !geometry || !['line', 'straightConnector1'].includes(geometry.getAttribute('prst')) || childElement(line, 'noFill', DRAWING_NS)) return 0;
    return isOpaqueFill(line) ? (Number(line.getAttribute('w')) || 0) / EMUS_PER_POINT : 0;
}

/**
 * The same for a VML shape (see drawingPaint). A shape's v:shapetype may turn its fill off.
 * @param {Element} shape
 * @returns {{blip: Element|null}|null}
 */
function vmlPaint(shape) {
    const child = name => childElement(shape, name, VML_NS);
    if (['line', 'polyline', 'curve', 'arc'].includes(shape.localName) || child('textpath')) return null;
    const fill = child('fill');
    const picture = child('imagedata') || (fill && isPictureFill(fill) ? fill : null);
    if (picture) return picture.getAttribute('chromakey') ? null : { blip: picture };
    if (!vmlSetting(shape, fill, 'filled')) return null;
    const opacity = vmlFixed(fill ? fill.getAttribute('opacity') : shape.getAttribute('opacity'));
    return opacity !== null && opacity < COVER_OPACITY ? null : { blip: null };
}

/**
 * Where a member of a drawing stands in it
 * @param {Element} member - See drawingPaint
 * @param {Element} drawing - The w:drawing
 * @param {{width: number, height: number}} size - The drawing's, in points
 * @returns {{left: number, top: number, width: number, height: number}} Points from its top left corner
 */
function drawingMemberBox(member, drawing, size) {
    const properties = Array.from(member.children).find(el => el.localName === 'spPr');
    const xfrm = properties && childElement(properties, 'xfrm', DRAWING_NS);
    const read = (element, name, attribute) => {
        const child = element && childElement(element, name, DRAWING_NS);
        return (child && Number(child.getAttribute(attribute))) || 0;
    };
    const group = drawingGroup(drawing);
    let box = { left: 0, top: 0, ...size };
    if (group && drawingExtent(xfrm && childElement(xfrm, 'ext', DRAWING_NS))) {
        box = { left: read(xfrm, 'off', 'x'), top: read(xfrm, 'off', 'y'), width: read(xfrm, 'ext', 'cx'), height: read(xfrm, 'ext', 'cy') };
        for (let el = member.parentElement; el && el !== drawing; el = el.parentElement) {
            const holder = Array.from(el.children).find(child => child.localName === 'grpSpPr');
            const outer = holder && childElement(holder, 'xfrm', DRAWING_NS);
            if (!outer) continue;
            const [across, down] = ['cx', 'cy'].map(side => read(outer, 'ext', side) / (read(outer, 'chExt', side) || Infinity) || 1);
            // The outermost group's own place is the drawing's
            box = {
                left: (box.left - read(outer, 'chOff', 'x')) * across + (el === group ? 0 : read(outer, 'off', 'x')),
                top: (box.top - read(outer, 'chOff', 'y')) * down + (el === group ? 0 : read(outer, 'off', 'y')),
                width: box.width * across, height: box.height * down
            };
        }
        for (const side of Object.keys(box)) box[side] /= EMUS_PER_POINT;
    }
    if (isSideways(xfrmTurn(xfrm).units)) {
        box = { left: box.left + (box.width - box.height) / 2, top: box.top + (box.height - box.width) / 2, width: box.height, height: box.width };
    }
    const weight = lineWeight(member);
    if (weight > Math.min(box.width, box.height)) {
        const [across, down] = box.width < box.height ? [weight, 0] : [0, weight];
        box = { left: box.left - across / 2, top: box.top - down / 2, width: box.width + across, height: box.height + down };
    }
    return box;
}

/**
 * Where a VML shape stands in the outermost v:group holding it
 * @param {Element} shape
 * @param {Element} outermost - That group, or the shape itself without one
 * @returns {{left: number, top: number, width: number, height: number}} Points from its top left corner
 */
function vmlMemberBox(shape, outermost) {
    const { width, height } = vmlShapeSize(shape);
    const box = { left: 0, top: 0, width, height };
    for (let el = shape; el !== outermost; el = el.parentElement) {
        const origin = (el.parentElement.getAttribute('coordorigin') || '').split(',').map(part => parseFloat(part) || 0);
        [['left', 'width'], ['top', 'height']].forEach(([edge, side], i) => {
            const length = vmlStyleLength(el, edge) || { value: 0, unit: '' };
            box[edge] += vmlLengthToPoints(el, side, { ...length, value: length.value - (origin[i] || 0) }) || 0;
        });
    }
    if (isSideways(vmlStyleTurn(shape).units || 0)) {
        return { left: box.left + (width - height) / 2, top: box.top + (height - width) / 2, width: height, height: width };
    }
    return box;
}

/** The checksum of a PNG chunk's type and data */
function pngChecksum(bytes) {
    let sum = 0xFFFFFFFF;
    for (const byte of bytes) {
        sum ^= byte;
        for (let bit = 0; bit < 8; bit++) sum = sum & 1 ? sum >>> 1 ^ 0xEDB88320 : sum >>> 1;
    }
    return ~sum >>> 0;
}

/** What a PNG row's filter predicts a byte from: those left of it, above it and above left of it */
function pngPrediction(filter, left, above, corner) {
    if (filter === 1) return left;
    if (filter === 2) return above;
    if (filter === 3) return (left + above) >> 1;
    if (filter !== 4) return 0;
    const [a, b, c] = [Math.abs(above - corner), Math.abs(left - corner), Math.abs(left + above - 2 * corner)];
    return a <= b && a <= c ? left : b <= c ? above : corner;
}

// The passes of an interlaced PNG: its first column and row, and the steps between them
const PNG_PASSES = [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]];

/**
 * The pixels of a PNG that may be transparent
 * @param {Uint8Array} bytes
 * @returns {Promise<{data: Uint8Array, step: number, passes: Array<{start: number, width: number, height: number, stride: number}>,
 *   alphaAt: function(number, number): number, indexAt: Function|null}|{alphaAt: null}|null>} data: its rows, each after
 *   its filter's number, with the filters undone; step: the bytes from one pixel to the next; passes: where the rows are; alphaAt:
 *   the opacity, 0 to 255, of a pixel by its row's start in data and its column, null when no pixel can be transparent; indexAt: its
 *   color's place in the palette, if it has one. null for a picture that can't be read, or has one color made transparent
 */
async function pngPixels(bytes) {
    if (bytes.length < 29) return null;
    const chunks = pngChunks(bytes);
    const { width, height } = pixelSize(bytes, 'PNG') || { width: 0, height: 0 };
    const [depth, colorType, interlaced] = [bytes[24], bytes[25], bytes[28] === 1];
    const alphas = chunks.find(({ type }) => type === 'tRNS');
    // Color type 4 is gray with alpha, 6 color with alpha, 3 a palette, whose entries tRNS makes transparent
    if (![4, 6].includes(colorType) && !alphas) return { alphaAt: null };
    const channels = { 3: 1, 4: 2, 6: 4 }[colorType];
    if (!channels || width === 0 || height === 0 || !(colorType === 3 ? [1, 2, 4, 8] : [8, 16]).includes(depth)) return null;
    const step = Math.max(1, channels * depth / 8);
    const passes = [];
    let length = 0;
    for (const [left, top, across, down] of interlaced ? PNG_PASSES : [[0, 0, 1, 1]]) {
        const size = { width: Math.ceil((width - left) / across), height: Math.ceil((height - top) / down) };
        if (size.width <= 0 || size.height <= 0) continue;
        const stride = Math.ceil(size.width * channels * depth / 8) + 1;
        passes.push({ ...size, stride, start: length });
        length += stride * size.height;
    }
    const parts = chunks.filter(({ type }) => type === 'IDAT').map(({ start, end }) => bytes.subarray(start + 8, end - 4));
    const data = await inflatePdfStream(joinedBytes(parts));
    if (data.length < length) return null;

    for (const { start, height: rows, stride } of passes) {
        for (let y = 0; y < rows; y++) {
            const row = start + y * stride + 1;
            const filter = data[row - 1];
            if (filter === 0) continue;
            for (let x = 0; x < stride - 1; x++) {
                const left = x >= step ? data[row + x - step] : 0;
                const above = y > 0 ? data[row + x - stride] : 0;
                data[row + x] += pngPrediction(filter, left, above, x >= step && y > 0 ? data[row + x - step - stride] : 0);
            }
        }
    }
    if (colorType !== 3) {
        // The alpha comes last in a pixel, its high byte first; the lowest opacity there is isn't none
        const at = step - depth / 8;
        return { data: data.subarray(0, length), step, passes, indexAt: null,
            alphaAt: (row, x) => data[row + x * step + at] || (depth === 16 && data[row + x * step + at + 1] ? 1 : 0) };
    }
    const palette = bytes.subarray(alphas.start + 8, alphas.end - 4);
    const indexAt = (row, x) => data[row + (x * depth >> 3)] >> (8 - depth - x * depth % 8) & (1 << depth) - 1;
    return { data: data.subarray(0, length), step, passes, indexAt,
        alphaAt: (row, x) => { const index = indexAt(row, x); return index < palette.length ? palette[index] : 255; } };
}

/** Call a function with each pixel's row's start and its column (see pngPixels) */
function forEachPixel({ passes }, look) {
    for (const { start, width, height, stride } of passes) {
        for (let y = 0; y < height; y++) {
            for (let x = 0; x < width; x++) look(start + y * stride + 1, x);
        }
    }
}

/**
 * A PNG without the colors of its fully transparent pixels: some image editors keep what was erased there, and
 * it can be read again without the transparency. Everything else of the picture stays exactly as it was.
 * @param {Uint8Array} bytes
 * @returns {Promise<Uint8Array>} The same array when those pixels have one color, or the picture can't be read; else a copy
 */
async function withoutErasedPixels(bytes) {
    const picture = typeof CompressionStream === 'undefined' ? null : await pngPixels(bytes);
    if (!picture || !picture.alphaAt) return bytes;
    const { data, step, passes, alphaAt, indexAt } = picture;
    const depth = bytes[24];
    const colorAt = (row, x) => {
        if (indexAt) return indexAt(row, x);
        let color = 0;
        for (let i = 0; i < step; i++) color = color * 256 + data[row + x * step + i];
        return color;
    };
    let first = null;
    let differ = false;
    forEachPixel(picture, (row, x) => {
        if (differ || alphaAt(row, x) !== 0) return;
        const color = colorAt(row, x);
        if (first === null) first = color;
        else if (color !== first) differ = true;
    });
    if (!differ) return bytes;

    forEachPixel(picture, (row, x) => {
        if (alphaAt(row, x) !== 0) return;
        if (!indexAt) data.fill(0, row + x * step, row + (x + 1) * step);
        else {
            // One of the palette's transparent colors stands for them all
            const at = row + (x * depth >> 3);
            const shift = 8 - depth - x * depth % 8;
            data[at] = data[at] & ~((1 << depth) - 1 << shift) | first << shift;
        }
    });
    // Each row filtered as it was, from the last byte back, as a filter looks at the bytes before
    for (const { start, height, stride } of passes) {
        for (let y = height - 1; y >= 0; y--) {
            const row = start + y * stride + 1;
            const filter = data[row - 1];
            if (filter === 0) continue;
            for (let x = stride - 2; x >= 0; x--) {
                const left = x >= step ? data[row + x - step] : 0;
                const above = y > 0 ? data[row + x - stride] : 0;
                data[row + x] -= pngPrediction(filter, left, above, x >= step && y > 0 ? data[row + x - step - stride] : 0);
            }
        }
    }
    const packed = await deflateBytes(data);
    const chunk = new Uint8Array(packed.length + 12);
    const view = new DataView(chunk.buffer);
    view.setUint32(0, packed.length);
    chunk.set([0x49, 0x44, 0x41, 0x54], 4);
    chunk.set(packed, 8);
    view.setUint32(packed.length + 8, pngChecksum(chunk.subarray(4, packed.length + 8)));
    const chunks = pngChunks(bytes);
    const at = chunks.findIndex(({ type }) => type === 'IDAT');
    const others = chunks.filter(({ type }) => type !== 'IDAT').map(({ start, end }) => bytes.subarray(start, end));
    return joinedBytes([bytes.subarray(0, 8), ...others.slice(0, at), chunk, ...others.slice(at)]);
}

/** Bytes packed as zlib does, which a PNG's picture data is */
async function deflateBytes(bytes) {
    const { readable, writable } = new CompressionStream('deflate');
    const writer = writable.getWriter();
    writer.write(bytes).catch(() => {});
    writer.close().catch(() => {});
    const reader = readable.getReader();
    const parts = [];
    for (let { done, value } = await reader.read(); !done; { done, value } = await reader.read()) parts.push(value);
    return joinedBytes(parts);
}

/** Several byte arrays as one */
function joinedBytes(parts) {
    const whole = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
    parts.reduce((at, part) => (whole.set(part, at), at + part.length), 0);
    return whole;
}

/**
 * Whether a picture hides what is under it: a JPEG, BMP or TIFF does, and a PNG that has no transparency or hardly uses it
 * @param {Uint8Array} bytes
 * @param {string|null} format - See imageFormat
 * @returns {Promise<boolean>} false for one that can't be told
 */
async function isOpaquePicture(bytes, format) {
    if (format !== 'PNG') return ['JPEG', CMYK_JPEG, 'BMP', 'TIFF'].includes(format);
    const picture = await pngPixels(bytes);
    if (!picture) return false;
    if (!picture.alphaAt) return true;
    const { width, height } = pixelSize(bytes, format);
    let clear = 0;
    forEachPixel(picture, (row, x) => {
        if (picture.alphaAt(row, x) < COVER_OPACITY * 255) clear++;
    });
    return clear <= width * height * (1 - COVER_OPACITY);
}

/**
 * What a paragraph's space before adds to the space after of the paragraph before it, when the larger
 * of the two counts (see DocxParser.collapseSpacing)
 * @param {number} before - Points to a tenth, as after is
 * @param {number} after
 * @returns {number}
 */
function spaceOver(before, after) {
    return Math.max(0, Math.round((before - after) * 10) / 10);
}

/**
 * A length in points to a tenth, as tab stop positions are written, so an indent and a stop of the
 * same twips are written at the same place
 * @param {number} twips
 * @returns {number}
 */
function twipsToTenths(twips) {
    return Math.round(twips / 20 * 10) / 10 || 0;
}

/**
 * The indents and tab stops of a w:pPr's parsed properties (see DocxParser.readParagraphProperties):
 * what a numbering level's w:pPr gives its paragraphs
 * @param {Object} properties
 * @returns {{indents: Object, tabs: Array<Object>}} indents: only the ones it sets
 */
function levelLayout(properties) {
    const indents = {};
    for (const key of INDENT_PROPERTIES) if (properties[key] !== undefined) indents[key] = properties[key];
    // A stop at 0 holds nothing: LibreOffice writes one for a level without an indent
    return { indents, tabs: (properties.tabs || []).filter(stop => stop.position > 0) };
}

/**
 * Take the fields that show a page number or count out of a header or footer: those in PAGE_FIELDS, and
 * any with one of them in its code, such as { IF { PAGE } = 1 "" "Devam" }. A complex field's content, its code
 * and result, goes; its w:fldChar begin stays as a mark of where it stood (w:fldCharType
 * "pageField", see parseRun), and a w:fldSimple becomes a run holding such a mark; the mark of a page number in
 * digits (PLAIN_PAGE_FIELD) says so, as the UDF can show that one. A page field that
 * never ends (a damaged file) loses only its code and a number right after it, not the text that follows.
 * @param {Document} doc - The part's document; it is changed
 * @returns {boolean} Whether there was one
 */
function dropPageFields(doc) {
    // The complex fields open at this point in each story, innermost last (see findPartFields)
    const stories = new Map();
    const openIn = element => {
        let box = null;
        for (let el = element.parentElement; el && !box; el = el.parentElement) {
            if (el.namespaceURI === WORD_NS && el.localName === 'txbxContent') box = el;
        }
        if (!stories.has(box)) stories.set(box, []);
        return stories.get(box);
    };
    const complete = [];
    const simple = [];
    const isPageField = field => PAGE_FIELDS.includes(fieldCode(field.instruction)) || field.pageInCode;
    for (const el of Array.from(doc.getElementsByTagNameNS(WORD_NS, '*'))) {
        const isSimple = el.localName === 'fldSimple';
        if (!isSimple && (!runHolding(el) || el.localName === 'rPr') || !fieldCharCounts(el)) continue;
        const open = openIn(el);
        const outer = open[open.length - 1];
        if (isSimple) {
            if (!PAGE_FIELDS.includes(fieldCode(el.getAttribute('w:instr') || ''))) continue;
            simple.push(el);
            if (outer && !outer.separated) outer.pageInCode = true;
            continue;
        }
        for (const field of open) field.content.push(el);
        if (el.localName === 'instrText' && outer && !outer.separated) outer.instruction += el.textContent || '';
        if (el.localName !== 'fldChar') continue;
        const type = el.getAttribute('w:fldCharType');
        if (type === 'begin') open.push({ begin: el, instruction: '', separated: false, pageInCode: false, content: [] });
        else if (type === 'separate' && outer) outer.separated = true;
        else if (type === 'end' && outer) {
            open.pop();
            if (!isPageField(outer)) continue;
            complete.push(outer);
            const parent = open[open.length - 1];
            if (parent && !parent.separated) parent.pageInCode = true;
        }
    }
    for (const field of [...stories.values()].flat().filter(isPageField)) {
        const result = field.content.find(el => el.localName === 't');
        const number = result && /^\s*\d+\s*$/.test(result.textContent || '') ? [result] : [];
        complete.push({ ...field, content: [...field.content.filter(el => ['instrText', 'fldChar'].includes(el.localName)), ...number] });
    }

    const isNumber = (instruction, pageInCode) => !pageInCode && PLAIN_PAGE_FIELD.test(instruction);
    for (const { begin, content, instruction = '', pageInCode } of complete) {
        begin.setAttribute('w:fldCharType', 'pageField');
        if (isNumber(instruction, pageInCode)) begin.setAttribute('pageNumber', 'true');
        for (const el of content) el.remove();
    }
    for (const el of simple) {
        const qualified = name => el.prefix ? `${el.prefix}:${name}` : name;
        const run = doc.createElementNS(WORD_NS, qualified('r'));
        const mark = doc.createElementNS(WORD_NS, qualified('fldChar'));
        mark.setAttributeNS(WORD_NS, 'w:fldCharType', 'pageField');
        if (isNumber(el.getAttribute('w:instr') || '')) mark.setAttribute('pageNumber', 'true');
        const shown = childElement(el, 'r');
        const properties = shown && childElement(shown, 'rPr');
        if (properties) run.appendChild(properties);
        run.appendChild(mark);
        el.replaceWith(run);
    }
    return complete.length > 0 || simple.length > 0;
}

/**
 * Take the marks of dropped page fields (see dropPageFields) out of a paragraph's items, with the words around them
 * that say nothing without the number: "Sayfa  / ", "- -". Between two tabs or line breaks such a
 * text goes when all of it is page words (PAGE_WORDS) and separators; of a text with anything else,
 * such as an office's name, only the words right at the number go (see dropPageLabel).
 * @param {Array<Object>} items - The paragraph's parsed items; it is changed
 * @returns {boolean} Whether a mark was taken out and the paragraph shows nothing now
 */
function dropPageLabels(items) {
    if (!items.some(item => item.type === 'pageField')) return false;
    const kept = [];
    let segment = [];
    const settle = () => {
        const isText = item => item.type === 'text';
        const text = segment.filter(isText).map(item => item.text).join(' ').toLocaleLowerCase('tr-TR');
        // Word's own page number footers space the word out: "1 | S a y f a"
        const words = text.match(/\p{L}+/gu) || [];
        const spaced = words.length > 1 && words.every(word => word.length === 1) ? [words.join('')] : words;
        const label = segment.some(item => item.type === 'pageField') && !PAGE_LABEL_OTHER.test(text) &&
            spaced.every(word => PAGE_WORDS.includes(word));
        if (!label) segment = dropPageLabel(segment);
        append(kept, segment.filter(item => item.type !== 'pageField' && !(label && isText(item))));
        segment = [];
    };
    for (const item of items) {
        if (!['tab', 'break', 'pageBreak'].includes(item.type)) {
            segment.push(item);
            continue;
        }
        settle();
        kept.push(item);
    }
    settle();
    items.splice(0, items.length, ...kept);
    return !items.some(item => showsContent(item) || (item.type === 'tab' && item.underline));
}

/**
 * Take the words that introduce a page number out of a text that says more: "Örnek Hukuk Bürosu | Sayfa 1 / 3" keeps
 * the office's name (see PAGE_NUMBER_WORDS). Words that aren't clearly the number's own stay.
 * @param {Array<Object>} segment - Parsed items without tabs and line breaks
 * @returns {Array<Object>} The items, shortened copies in place of the texts that held such words
 */
function dropPageLabel(segment) {
    // One character for a page field, and one that is no word for a picture or note
    const pieces = segment.map(item => item.type === 'text' ? item.text : item.type === 'pageField' ? PAGE_FIELD_MARK : '\uFFFC');
    const text = pieces.join('');
    const small = text.toLocaleLowerCase('tr-TR');
    const found = small.length === text.length ? PAGE_NUMBER_WORDS.exec(small) : null;
    if (!found) return segment;
    const { before, word, total, after } = found.groups;
    const start = found.index;
    const end = start + found[0].length;
    if (!word && !total) return segment;
    // "Ek sayfa 1": without a separator, only a word that starts with a capital is a label of its own;
    // a number and its total ("1 / 3") without a word can't be anything else
    const separated = start === 0 || before.trim() !== '' || /[([]$/.test(small.slice(0, start));
    if (!separated && word && !(/^\p{Lu}/u.test(text.slice(start + before.length)) && !/(?:^|\s)ek$/.test(small.slice(0, start)))) return segment;

    // Between two texts one separator stays, the one behind the number
    let [from, to] = [start, end];
    const bracketed = /[([]$/.test(text.slice(0, from)) && /^[)\]]/.test(text.slice(to));
    if (bracketed) {
        from = text.slice(0, from - 1).trimEnd().length;
        to++;
    } else if (/[([]$/.test(text.slice(0, from)) || /^[)\]]/.test(text.slice(to))) return segment;
    else if (from > 0 && to < text.length) to -= after.length;
    let at = 0;
    return segment.map((item, i) => {
        const [first, last] = [at, at += pieces[i].length];
        if (item.type !== 'text' || last <= from || first >= to) return item;
        return { ...item, text: item.text.slice(0, Math.max(from - first, 0)) + item.text.slice(Math.max(to - first, 0)) };
    }).filter((item, i) => item.type !== 'text' || item.text !== '' || segment[i].text === '');
}

/**
 * The items of a header or footer paragraph as they are written: those of HEADER_FOOTER_RUN_TYPES, with a
 * page break between two texts, which would join their words, as a line break
 * @param {Array<Object>} items - Parsed items
 * @returns {Array<Object>}
 */
function headerFooterItems(items) {
    return textBreaks(items).filter(item => HEADER_FOOTER_RUN_TYPES.includes(item.type));
}

/**
 * The items of a paragraph on a page it can't end, as in a header or a text box: a page break between
 * two texts, which would join their words, is a line break, and any other is left out
 * @param {Array<Object>} items - Parsed items
 * @returns {Array<Object>}
 */
function textBreaks(items) {
    return items.map((item, i) => item.type === 'pageBreak' && items.slice(0, i).some(showsContent) && items.slice(i + 1).some(showsContent)
        ? { ...item, type: 'break' } : item).filter(item => item.type !== 'pageBreak');
}

/**
 * Set the cells of a table row side by side on lines with tab stops (see DocxParser.tableLines): the first line of each
 * cell on one line, then the second of each. A cell set to the bottom or middle of its row starts lower.
 * @param {Array<{left: number, right: number, paragraphs: Array<Object>, vAlign: string}>} cells - The
 *   cells that show something, each with its edges in points
 * @param {number} room - The width the table stands in, in points
 * @returns {Array<Object>|null} Parsed paragraphs; null when a cell's text can't be set that way
 */
function sharedLines(cells, room) {
    const columns = [];
    for (const { left, right, paragraphs, vAlign } of cells) {
        const lines = [];
        for (const paragraph of paragraphs) {
            if (paragraph.numbering || paragraph.runs.some(item => item.type === 'tab')) return null;
            const indent = Math.max((paragraph.leftIndent || 0) + (paragraph.firstLineIndent || 0), 0);
            let line = { paragraph, indent, items: [] };
            lines.push(line);
            for (const item of paragraph.runs) {
                if (item.type === 'break') lines.push(line = { paragraph, indent: Math.max(paragraph.leftIndent || 0, 0), items: [] });
                else line.items.push(item);
            }
        }
        const fits = ({ items, indent }) => indent + items.reduce((sum, item) => sum + estimatedWidth(item).least, 0) <= right - left;
        if (!lines.every(fits)) return null;
        columns.push({ left, right, vAlign, lines });
    }

    const count = Math.max(...columns.map(({ lines }) => lines.length));
    return Array.from({ length: count }, (_, i) => {
        const items = [];
        const stops = [];
        const paragraphs = [];
        for (const { left, right, vAlign, lines } of columns) {
            // A picture beside text stays at the top: lower down it would push the text above it apart
            const picture = lines.some(line => line.items.some(item => item.type === 'image'));
            const down = picture ? 0 : vAlign === 'bottom' ? count - lines.length : vAlign === 'center' ? Math.floor((count - lines.length) / 2) : 0;
            const line = lines[i - down];
            if (!line || line.items.length === 0) continue;
            const { paragraph } = line;
            const alignment = { center: 1, right: 2 }[paragraph.alignment] || 0;
            const edge = Math.min(right, room) - (right < room ? CELL_TEXT_GAP : 0) - Math.max(paragraph.rightIndent || 0, 0);
            const position = Math.round((alignment === 1 ? (left + line.indent + edge) / 2 : alignment === 2 ? edge : left + line.indent) * 10) / 10;
            if (position > 0) {
                stops.push({ position, alignment, leader: 0 });
                const { fontFamily, fontSize } = line.items[0].type === 'text' ? line.items[0] : paragraph.markRun || {};
                items.push({ type: 'tab', fontFamily, fontSize });
            }
            append(items, line.items);
            paragraphs.push(paragraph);
        }
        const [first = columns[0].lines[0].paragraph] = paragraphs;
        const { tabStops, ...layout } = first;
        return { ...layout, alignment: 'left', leftIndent: 0, rightIndent: 0, firstLineIndent: 0, runs: items,
            ...(stops.length > 0 ? { tabStops: stops, positionalTabStops: true } : {}) };
    });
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
 * What a note's paragraph shows, with each page break in it a line break, as in a table cell: a note
 * has no page of its own to end. One before or after everything the paragraph shows adds nothing.
 * @param {Array<Object>} items - The paragraph's parsed items
 * @returns {Array<Object>}
 */
function breakNotePages(items) {
    if (!items.some(item => item.type === 'pageBreak')) return items;
    const first = items.findIndex(showsContent);
    const last = items.findLastIndex(showsContent);
    return items.flatMap((item, i) => {
        if (item.type !== 'pageBreak') return [item];
        return first !== -1 && i > first && i < last ? [{ ...item, type: 'break' }] : [];
    });
}

/**
 * Take the mark a note starts with, Word's automatic number (w:footnoteRef, w:endnoteRef), out of
 * its first paragraph's items, with the spaces before and after it. A mark anywhere else stays where it stands.
 * @param {Array<Object>} items - The first written paragraph's items, changed in place
 * @returns {?Object} The mark's item, with its run formatting; null when the note doesn't start with one
 */
function takeLeadingMark(items) {
    const trim = () => {
        while (items.length > 0 && items[0].type === 'text' && items[0].text.startsWith(' ')) {
            const rest = items[0].text.replace(/^ +/, '');
            if (rest) items[0] = { ...items[0], text: rest };
            else items.shift();
        }
    };
    trim();
    if (items.length === 0 || items[0].type !== 'noteMark') return null;
    const mark = items.shift();
    trim();
    return mark;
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
 * The file name of the part an embedded chunk names, as an embeddedContent example
 * @param {Element} altChunk - The w:altChunk element
 * @param {Object} relationships - Those of the part it is in (see readRelationships)
 * @returns {string} Empty when it names none
 */
function embeddedChunkName(altChunk, relationships) {
    const id = altChunk.getAttributeNS(RELATIONSHIPS_NS, 'id');
    const relationship = id && Object.prototype.hasOwnProperty.call(relationships, id) ? relationships[id] : null;
    const target = relationship ? (relationship.path || relationship.target || '') : '';
    return shortExample(target.split('/').pop());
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
 * No list items counted yet in a part (see DocxParser.countListItem): the count of each level, by
 * counter, and the lists whose first item at a level has been met
 * @returns {{counters: Map<string, Map<number, number>>, met: Set<string>}}
 */
function emptyListCounts() {
    return { counters: new Map(), met: new Set() };
}

/**
 * The number a list that counts by itself gives its next item at a level, one more than the one
 * before it there, or 1 after a shallower item
 * @param {Map<number, number>} counts - The count of each level running
 * @param {number} level
 * @param {boolean} [take] - Whether the item is added to the counts
 * @returns {number}
 */
function advanceCounts(counts, level, take = false) {
    const number = (counts.get(level) || 0) + 1;
    if (take) {
        for (const other of [...counts.keys()]) if (other > level) counts.delete(other);
        counts.set(level, number);
    }
    return number;
}

/**
 * The number format a level's number shows in: decimal in the level text of a w:isLgl level,
 * the level's own number included, except for a level without a number (MS-OI29500, 17.9.4) and one
 * written 01, 02 (MS-DOC, LVLF fLegal)
 * @param {{format: string}} definition - The level the number is of (see parseLevel)
 * @param {boolean} [legal] - Whether the level whose text it is in is a w:isLgl level
 * @returns {string} A w:numFmt w:val
 */
function shownNumberFormat({ format }, legal = false) {
    return legal && !['none', 'bullet', 'decimalZero'].includes(format) ? 'decimal' : format;
}

/**
 * A number a list level counts from or to, in the range Word reads (0 to 32767)
 * @param {number} value - A whole number
 * @returns {number}
 */
function listNumberInRange(value) {
    return Math.min(Math.max(value, 0), MAX_LIST_NUMBER);
}

/**
 * The content of a numbering level (w:lvl), with the branch of each mc:AlternateContent to read in its
 * place. Word writes a custom number format (such as 001, 002, 003) as a w:numFmt w:val="custom"
 * in a branch, beside a plain one for applications that don't know it: the custom one is read.
 * @param {Element} parent - The w:lvl, or another element holding a w:numFmt
 * @returns {Array<Element>}
 */
function levelContent(parent) {
    return Array.from(parent.children).flatMap(child => {
        if (child.namespaceURI !== MARKUP_COMPATIBILITY_NS || child.localName !== 'AlternateContent') return [child];
        const custom = childElements(child, 'Choice', MARKUP_COMPATIBILITY_NS).find(choice => {
            const numFmt = childElement(choice, 'numFmt');
            return numFmt && numFmt.getAttribute('w:val') === 'custom';
        });
        const branch = custom || alternateContentBranch(child);
        return branch ? Array.from(branch.children) : [];
    });
}

/**
 * The space an equation's structures need where they meet a letter, a number or each other, so that
 * neither runs into the other (3 1/2, not 31/2), as Word's own linear format leaves one
 * @param {string} before - The character before the joint, '' or anything else for none that matters
 * @param {string} after - The character after it
 * @param {boolean} ends - Whether a structure ends at the joint
 * @param {boolean} starts - Whether one starts there
 * @returns {string} ' ' or ''
 */
function mathJoint(before, after, ends, starts) {
    if (!/[\p{L}\p{N}\p{M})]/u.test(before) || (before === ')' && !ends)) return '';
    if (/[\p{L}\p{N}]/u.test(after)) return ends || starts ? ' ' : '';
    return (after === '√' && starts) || (after === '(' && starts && ends) ? ' ' : '';
}

/**
 * Take the marks of structures out of a piece of an equation's linear text, leaving a space where one is
 * needed (see mathJoint). The marks of its runs' looks stay (see mathPieces).
 * @param {string} text - See DocxParser.mathText
 * @param {string} line - What ends a line of an equation array in it; a manual line break is a space
 *   where that isn't a line feed
 * @returns {string}
 */
function settleMathText(text, line = '; ') {
    return text.replace(MATH_JOINT, (match, before, marks, after) =>
        before + mathJoint(before, after || '', marks.includes(MATH_END), marks.includes(MATH_START)) +
            marks.replace(/[\uFFFE\uFFFF]/g, ''))
        .replaceAll(MATH_LINE, line).replaceAll(MATH_BREAK, line === '\n' ? line : ' ');
}

/**
 * What decides whether a run's text can be seen, and in what
 * @param {Object} formatting - Resolved run formatting (see parseRunFormatting)
 * @returns {{color?: string, background?: string, unseen?: boolean, outlineColor?: string, fontSize: number}}
 */
function runLook({ color, background, unseen, outlineColor, fontSize }) {
    return { ...(color && { color }), ...(background && { background }), ...(unseen && { unseen }), ...(outlineColor && { outlineColor }), fontSize };
}

/**
 * Put marks around the words of an equation's run, so that its look is found again in the linear text
 * @param {string} text
 * @param {number} index - The number of its look
 * @returns {string}
 */
function markLook(text, index) {
    const start = text.length - text.trimStart().length;
    const end = text.trimEnd().length;
    const digits = Array.from(index.toString(16), digit => String.fromCharCode(MATH_LOOK_DIGIT + parseInt(digit, 16))).join('');
    return text.slice(0, start) + MATH_LOOK + digits + text.slice(start, end) + MATH_LOOK_END + text.slice(end);
}

/**
 * Cut an equation's settled linear text (see settleMathText) at the marks of its runs' looks
 * @param {string} text
 * @param {{list: Array<Object>, plain: boolean}} looks - See DocxParser.mathText
 * @returns {Array<{text: string, look: Object|null}>} look: of a run that looks unlike the paragraph; the
 *   operators have it too where all the words do
 */
function mathPieces(text, { list, plain }) {
    const alike = !plain && list.length > 0 && list.every(look => JSON.stringify(look) === JSON.stringify(list[0]));
    if (list.length === 0 || alike) return [{ text: text.replace(MATH_LOOK_MARKS, ''), look: alike ? list[0] : null }];
    const pieces = [];
    let look = null;
    for (const [, start, digits, end, words] of text.matchAll(/(\uFDD2)([\uFDE0-\uFDEF]*)|(\uFDD3)|([^\uFDD2\uFDD3]+)/g)) {
        if (start) look = list[parseInt(Array.from(digits, digit => (digit.charCodeAt(0) - MATH_LOOK_DIGIT).toString(16)).join(''), 16)] || null;
        else if (end) look = null;
        else pieces.push({ text: words, look });
    }
    return pieces;
}

/**
 * Keep a paragraph's equations apart from the text and the equations beside them, as the pieces of one equation
 * are (see mathJoint): 'Oran: 3' and 1/2 read 'Oran: 3 1/2'
 * @param {Array<Object>} items - The paragraph's parsed items; those of an equation carry mathEdges, which is taken off
 */
function separateEquations(items) {
    items.forEach((item, i) => {
        const next = items[i + 1];
        if (!next || item.type !== 'text' || next.type !== 'text' || !(item.mathEdges || next.mathEdges)) return;
        const ends = Boolean(item.mathEdges && item.mathEdges.ends);
        const starts = Boolean(next.mathEdges && next.mathEdges.starts);
        const space = mathJoint(Array.from(item.text.slice(-2)).pop() || '', Array.from(next.text.slice(0, 2))[0] || '', ends, starts);
        if (item.mathEdges) item.text += space;
        else next.text = space + next.text;
    });
    for (const item of items) delete item.mathEdges;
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
 * Whether a note is one of Word's separator lines, not text: its w:type says so, or it has none and
 * holds the line and nothing else. The ids -1 and 0 Word gives them say nothing: other programs number
 * their own notes from 0.
 * @param {Element} note - A w:footnote or w:endnote
 * @returns {boolean}
 */
function isSeparatorNote(note) {
    if (note.hasAttribute('w:type')) return SEPARATOR_NOTE_TYPES.includes(note.getAttribute('w:type'));
    return ['separator', 'continuationSeparator'].some(name => note.getElementsByTagNameNS(WORD_NS, name).length > 0) && !holdsContent(note);
}

/**
 * Children of a body, cell, row or table, looking through block-level content controls (w:sdt),
 * custom XML wrappers and one branch of mc:AlternateContent
 * @param {Element} container - The containing element
 * @returns {Array<Element>} WordprocessingML children in document order
 */
function blockChildren(container) {
    const children = [];
    for (const child of container.children) {
        if (child.namespaceURI === MARKUP_COMPATIBILITY_NS && child.localName === 'AlternateContent') {
            const branch = alternateContentBranch(child);
            if (branch) append(children, blockChildren(branch));
        } else if (child.namespaceURI !== WORD_NS) {
            continue;
        } else if (child.localName === 'customXml') {
            append(children, blockChildren(child));
        } else if (child.localName === 'sdt') {
            const sdtContent = childElement(child, 'sdtContent');
            if (sdtContent) append(children, blockChildren(sdtContent));
        } else {
            children.push(child);
        }
    }
    return children;
}

/**
 * The container an element stands in at block level (see BLOCK_CONTAINER_ELEMENTS), looking out
 * through content controls, custom XML, revisions and mc:AlternateContent
 * @param {Element} element
 * @returns {?Element} null for one in a paragraph, a run, an equation or properties, or in no container
 */
function blockContainer(element) {
    for (let el = element.parentElement; el; el = el.parentElement) {
        if (el.namespaceURI === MARKUP_COMPATIBILITY_NS) continue;
        if (el.namespaceURI !== WORD_NS) return null;
        if (BLOCK_CONTAINER_ELEMENTS.includes(el.localName)) return el;
        if (!['sdt', 'sdtContent', 'customXml', ...REVISION_WRAPPERS].includes(el.localName)) return null;
    }
    return null;
}

/**
 * The first child of an element with this name, made and put before its other children when it has none
 * @param {Element} parent - A w: element
 * @param {string} name - A w: local name
 * @returns {Element}
 */
function ensureChild(parent, name) {
    const existing = childElement(parent, name);
    if (existing) return existing;
    const child = parent.ownerDocument.createElementNS(WORD_NS, `w:${name}`);
    parent.insertBefore(child, parent.firstChild);
    return child;
}

/**
 * Bring a part's Track Changes at block level to what Accept All leaves, and its other block-level leftovers
 * to a form the converter reads, before anything is read from it:
 * - an equation outside any paragraph gets a paragraph of its own;
 * - content of another namespace that holds text or a picture is marked to be reported;
 * - block-level w:ins, w:del, w:moveTo and w:moveFrom, which some programs write around whole
 *   paragraphs, tables, rows and cells, become the marks Word itself writes on those;
 * - cells marked deleted are taken out of their tables;
 * - paragraphs whose mark is deleted are joined to the next one.
 * What it takes out or joins is kept for the findings (see JOINED_BY_ACCEPT and REMOVED_CELLS).
 * @param {Document|Element} part - The document, the notes, or a header's or footer's root
 */
function settleBlockRevisions(part) {
    wrapBlockEquations(part);
    markForeignBlocks(part);
    unwrapBlockRevisions(part);
    removeDeletedCells(part);
    joinDeletedMarks(part);
}

/**
 * Put each equation (m:oMathPara, m:oMath) that stands between paragraphs in a paragraph of its own
 * @param {Document|Element} part
 */
function wrapBlockEquations(part) {
    for (const name of ['oMathPara', 'oMath']) {
        for (const math of Array.from(part.getElementsByTagNameNS(MATH_NS, name))) {
            const container = blockContainer(math);
            if (!container || container.localName === 'tbl' || container.localName === 'tr') continue;
            const para = math.ownerDocument.createElementNS(WORD_NS, 'w:p');
            math.replaceWith(para);
            para.appendChild(math);
        }
    }
}

/**
 * Whether an element holds text or a picture of Word's: text, an equation's included, or a
 * drawing, VML picture or object
 * @param {Element} element
 * @returns {boolean}
 */
function holdsContent(element) {
    return [WORD_NS, MATH_NS].some(ns => Array.from(element.getElementsByTagNameNS(ns, 't')).some(t => (t.textContent || '').trim() !== '')) ||
        PICTURE_ELEMENTS.some(name => element.getElementsByTagNameNS(WORD_NS, name).length > 0);
}

/**
 * Put a w:unrecognized in the place of each block-level element of a namespace the converter doesn't
 * know that holds text or a picture, so it is reported as any element it doesn't recognise is (see
 * unrecognizedBlocks). One that holds neither, such as an extension's settings, shows nothing.
 * @param {Document|Element} part
 */
function markForeignBlocks(part) {
    const containers = [...BLOCK_CONTAINER_ELEMENTS, 'sdtContent', 'customXml', ...REVISION_WRAPPERS]
        .flatMap(name => Array.from(part.getElementsByTagNameNS(WORD_NS, name)));
    if (part.namespaceURI === WORD_NS) containers.push(part);
    for (const container of containers) {
        if (!BLOCK_CONTAINER_ELEMENTS.includes(container.localName) && !blockContainer(container)) continue;
        for (const child of Array.from(container.children)) {
            if ([WORD_NS, MARKUP_COMPATIBILITY_NS].includes(child.namespaceURI) || !holdsContent(child)) continue;
            const stand = child.ownerDocument.createElementNS(WORD_NS, 'w:unrecognized');
            FOREIGN_NAMES.set(stand, child.nodeName);
            child.replaceWith(stand);
            while (child.firstChild) stand.appendChild(child.firstChild);
        }
    }
}

/**
 * Mark block-level content as inserted or deleted, as Word does: on the mark and the runs of a paragraph, on
 * a table's rows, on a row or on a cell. Bare content that a deletion holds is taken out.
 * @param {Element} element
 * @param {boolean} deleted
 */
function markBlockRevision(element, deleted) {
    const { localName: name, ownerDocument: doc } = element;
    const mark = (parent, inserted, removed) => parent.appendChild(doc.createElementNS(WORD_NS, `w:${deleted ? removed : inserted}`));
    if (element.namespaceURI === WORD_NS && name === 'p') {
        mark(ensureChild(ensureChild(element, 'pPr'), 'rPr'), 'ins', 'del');
        if (!deleted) return;
        const content = Array.from(element.childNodes).filter(node => !(node.namespaceURI === WORD_NS && node.localName === 'pPr'));
        const runs = element.appendChild(doc.createElementNS(WORD_NS, 'w:del'));
        for (const node of content) runs.appendChild(node);
    } else if (element.namespaceURI === WORD_NS && name === 'tr') {
        mark(ensureChild(element, 'trPr'), 'ins', 'del');
    } else if (element.namespaceURI === WORD_NS && name === 'tc') {
        mark(ensureChild(element, 'tcPr'), 'cellIns', 'cellDel');
    } else if (element.namespaceURI === MARKUP_COMPATIBILITY_NS ||
        ['tbl', 'sdt', 'sdtContent', 'customXml', ...REVISION_WRAPPERS].includes(name)) {
        for (const child of Array.from(element.children)) {
            if (!child.localName.endsWith('Pr') && child.localName !== 'tblGrid') markBlockRevision(child, deleted);
        }
    } else if (deleted && (name === 'altChunk' || !BLOCK_CONTENT_ELEMENTS.includes(name))) {
        element.remove();
    }
}

/**
 * Take the block-level w:ins, w:del, w:moveTo and w:moveFrom away from around what they hold, which gets the mark
 * Word writes instead (see markBlockRevision), so it is read, dropped and reported as any change is
 * @param {Document|Element} part
 */
function unwrapBlockRevisions(part) {
    const wrappers = REVISION_WRAPPERS.flatMap(name => Array.from(part.getElementsByTagNameNS(WORD_NS, name)))
        .filter(wrapper => wrapper.children.length > 0 && blockContainer(wrapper));
    for (const wrapper of wrappers) {
        const deleted = DELETED_RUN_WRAPPERS.includes(wrapper.localName);
        for (const child of Array.from(wrapper.children)) markBlockRevision(child, deleted);
    }
    for (const wrapper of wrappers) wrapper.replaceWith(...wrapper.childNodes);
}

/**
 * Take the cells marked deleted (w:tcPr/w:cellDel) out of a part's tables. The next cell of a
 * merge that began in one begins it instead; a grid column only deleted cells were in goes too; and a row
 * with no cell left is marked deleted. Rows deleted whole are left as they are.
 * @param {Document|Element} part
 */
function removeDeletedCells(part) {
    const cellPr = (tc, name) => {
        const tcPr = childElement(tc, 'tcPr');
        return tcPr && childElement(tcPr, name);
    };
    const count = (parent, name) => {
        const value = parent && childElement(parent, name);
        return Math.max((value && parseInt(value.getAttribute('w:val'), 10)) || 0, 0);
    };
    const tables = new Set();
    for (const mark of part.getElementsByTagNameNS(WORD_NS, 'cellDel')) {
        let tbl = mark.parentElement;
        while (tbl && !(tbl.namespaceURI === WORD_NS && tbl.localName === 'tbl')) tbl = tbl.parentElement;
        if (tbl) tables.add(tbl);
    }
    for (const tbl of tables) {
        const rows = blockChildren(tbl).filter(tr => tr.localName === 'tr' && !tableRowDeleted(childElement(tr, 'trPr'))).map(tr => {
            const trPr = childElement(tr, 'trPr');
            let column = Math.min(count(trPr, 'gridBefore'), MAX_TABLE_COLUMNS);
            const cells = blockChildren(tr).filter(tc => tc.localName === 'tc').map((tc, i) => {
                const start = column;
                column = Math.min(column + Math.max(count(childElement(tc, 'tcPr'), 'gridSpan'), 1), start + MAX_TABLE_COLUMNS);
                return { tc, position: i + 1, start, end: column, deleted: Boolean(cellPr(tc, 'cellDel')) };
            });
            return { tr, trPr, cells, end: column };
        });

        // The columns deleted cells were in and no cell left is
        const gone = new Set();
        const kept = new Set();
        for (const { cells } of rows) {
            for (const cell of cells) for (let c = cell.start; c < cell.end; c++) (cell.deleted ? gone : kept).add(c);
        }
        for (const c of kept) gone.delete(c);
        const grid = childElement(tbl, 'tblGrid');
        if (grid) childElements(grid, 'gridCol').forEach((col, c) => { if (gone.has(c)) col.remove(); });

        // The columns where a vertical merge began in a deleted cell and nothing has continued it yet
        const begun = new Set();
        for (const { tr, trPr, cells, end } of rows) {
            let joined = false;
            for (const { tc, start, deleted } of cells) {
                const vMerge = cellPr(tc, 'vMerge');
                const hMerge = cellPr(tc, 'hMerge');
                const begins = merge => merge && merge.getAttribute('w:val') === 'restart';
                if (vMerge && !begins(vMerge) && begun.has(start) && !deleted) vMerge.setAttributeNS(WORD_NS, 'w:val', 'restart');
                if (hMerge && !begins(hMerge) && joined && !deleted) hMerge.setAttributeNS(WORD_NS, 'w:val', 'restart');
                if (deleted && begins(vMerge)) begun.add(start);
                else if (!deleted || !vMerge) begun.delete(start);
                joined = deleted && Boolean(hMerge) && (begins(hMerge) || joined);
            }
            const removed = cells.filter(cell => cell.deleted);
            if (removed.length === 0 && gone.size === 0) continue;
            if (removed.length > 0 && removed.length === cells.length) {
                ensureChild(tr, 'trPr').appendChild(tr.ownerDocument.createElementNS(WORD_NS, 'w:del'));
                continue;
            }
            for (const [name, from, to] of [['gridBefore', 0, count(trPr, 'gridBefore')], ['gridAfter', end, end + count(trPr, 'gridAfter')]]) {
                const skipped = [...gone].filter(c => c >= from && c < to).length;
                if (skipped > 0) childElement(trPr, name).setAttributeNS(WORD_NS, 'w:val', String(to - from - skipped));
            }
            if (removed.length === 0) continue;
            REMOVED_CELLS.set(tr, removed.map(cell => cell.position));
            for (const { tc, position, deleted } of cells) {
                if (deleted) tc.remove();
                else CELL_POSITIONS.set(tc, position);
            }
        }
    }
}

/**
 * Whether a paragraph whose mark is deleted has something left of its own for the next one to take:
 * text, or anything else a run shows, that isn't deleted, in a text box or set to hidden
 * @param {Element} para - The w:p element
 * @returns {boolean}
 */
function keepsContent(para) {
    const own = element => {
        for (let el = element.parentElement; el && el !== para; el = el.parentElement) {
            if (el.namespaceURI === WORD_NS && (el.localName === 'txbxContent' || DELETED_RUN_WRAPPERS.includes(el.localName))) return false;
        }
        return true;
    };
    if (Array.from(para.getElementsByTagNameNS(MATH_NS, 'oMath')).some(own)) return true;
    return Array.from(para.getElementsByTagNameNS(WORD_NS, 'r')).some(run => {
        const rPr = childElement(run, 'rPr');
        const vanish = rPr && childElement(rPr, 'vanish');
        if ((vanish && !isOffValue(vanish.getAttribute('w:val') || 'on')) || !own(run)) return false;
        return readChildren(run).some(child => {
            if (child.namespaceURI !== WORD_NS) return isExtendedSymbol(child);
            if (child.localName === 't') return wordText(child).trim() !== '';
            // The text boxes of a drawing are written on their own; a picture grouped with one, or filling it, is not
            if (PICTURE_ELEMENTS.includes(child.localName)) {
                return child.getElementsByTagNameNS(WORD_NS, 'txbxContent').length === 0 ||
                    [...child.getElementsByTagNameNS(DRAWING_NS, 'blip'), ...child.getElementsByTagNameNS(VML_NS, 'imagedata')].some(own);
            }
            return child.localName === 'ruby' || HIDDEN_CONTENT_ELEMENTS.includes(child.localName);
        });
    });
}

/**
 * Join each paragraph whose mark is deleted or moved away (see paragraphMarkDeleted) and that keeps
 * something to the paragraph after it, as Accept All does: the paragraph properties are in the mark,
 * so the joined paragraph has those of the last one, whose mark is left. The section break of a deleted
 * mark goes with it. A paragraph that keeps nothing is left where it is, to be left out and
 * reported as one (see parseParagraphBlocks). Nothing is joined across a table or the end of a
 * cell or content control, nor out of a frame.
 * @param {Document|Element} part
 */
function joinDeletedMarks(part) {
    const marked = new Set();
    for (const name of DELETED_MARK_ELEMENTS) {
        for (const mark of part.getElementsByTagNameNS(WORD_NS, name)) {
            const rPr = mark.parentElement;
            const pPr = rPr && rPr.localName === 'rPr' ? rPr.parentElement : null;
            const para = pPr && pPr.localName === 'pPr' ? pPr.parentElement : null;
            if (para && para.localName === 'p' && paragraphMarkDeleted(para)) marked.add(para);
        }
    }
    if (marked.size === 0) return;
    dropDeletedSections(part, marked);

    const framed = para => Boolean(childElement(childElement(para, 'pPr'), 'framePr'));
    const nextParagraph = para => {
        for (let next = para.nextElementSibling; next; next = next.nextElementSibling) {
            if (next.namespaceURI === MARKUP_COMPATIBILITY_NS) return null;
            if (next.namespaceURI !== WORD_NS || JOIN_TRANSPARENT_ELEMENTS.includes(next.localName)) continue;
            return next.localName === 'p' ? next : null;
        }
        return null;
    };
    const taken = new Set();
    for (const first of Array.from(part.getElementsByTagNameNS(WORD_NS, 'p'))) {
        if (!marked.has(first) || taken.has(first) || framed(first) || !keepsContent(first)) continue;
        const joined = [];
        let last = first;
        while (marked.has(last) && !framed(last)) {
            const next = nextParagraph(last);
            if (!next) break;
            joined.push(last);
            taken.add(last);
            last = next;
        }
        if (joined.length === 0) continue;
        const content = first.ownerDocument.createDocumentFragment();
        for (const para of joined) {
            for (const node of Array.from(para.childNodes)) {
                if (!(node.namespaceURI === WORD_NS && node.localName === 'pPr')) content.appendChild(node);
            }
            para.remove();
        }
        const pPr = childElement(last, 'pPr');
        last.insertBefore(content, pPr ? pPr.nextSibling : last.firstChild);
        JOINED_BY_ACCEPT.set(last, joined.length);
        // One joined to a paragraph that can't be joined on itself is written with it
        taken.add(last);
    }
}

/**
 * Take the section breaks out of the paragraphs whose mark is deleted. What they end becomes part of
 * the next section, which keeps showing the headers and footers it had from them.
 * @param {Document|Element} part
 * @param {Set<Element>} marked - The paragraphs whose mark is deleted
 */
function dropDeletedSections(part, marked) {
    const body = part.getElementsByTagNameNS(WORD_NS, 'body')[0];
    if (!body) return;
    // Not the old properties a w:sectPrChange keeps
    const sections = Array.from(body.getElementsByTagNameNS(WORD_NS, 'sectPr')).filter(({ parentElement: parent }) => parent === body || parent.localName === 'pPr');
    const reference = element => `${element.localName} ${element.getAttribute('w:type') || 'default'}`;
    const references = sectPr => Array.from(sectPr.children)
        .filter(child => child.namespaceURI === WORD_NS && ['headerReference', 'footerReference'].includes(child.localName));
    sections.forEach((sectPr, i) => {
        if (sectPr.parentElement === body || !marked.has(sectPr.parentElement.parentElement)) return;
        sectPr.remove();
        // The last section exists without a w:sectPr of its own
        if (i + 1 === sections.length) sections.push(body.appendChild(body.ownerDocument.createElementNS(WORD_NS, 'w:sectPr')));
        const next = sections[i + 1];
        const own = new Set(references(next).map(reference));
        for (const element of references(sectPr).reverse()) {
            if (!own.has(reference(element))) next.insertBefore(element, next.firstChild);
        }
    });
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
 * Whether a cell's text sits in Word where the UDF can't put it: in the middle or at the bottom of
 * cells merged over several rows, which are written as one cell a row, the first holding the text
 * @param {Object} cell - Parsed cell, with its content
 * @param {{joinsAbove: boolean, joinsBelow: boolean}} merge - The cell's vertical merge (see verticalMerges)
 * @returns {boolean}
 */
function mergedAlignmentLost(cell, merge) {
    return merge.joinsBelow && !merge.joinsAbove && ['center', 'bottom'].includes(cell.vAlign) && !blocksShowNothing(cell.blocks);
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
 * The index of the first of a container's children, from one on, that is a block of its own: bookmarks,
 * comment ranges and other range markup show nothing and don't separate paragraphs
 * @param {Array<Element>} children - See DocxParser.contentChildren
 * @param {number} from
 * @returns {number} The number of children when there is none
 */
function nextBlockIndex(children, from) {
    let i = from;
    while (i < children.length && JOIN_TRANSPARENT_ELEMENTS.includes(children[i].localName)) i++;
    return i;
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
 * Whether Word's Accept All removes a parsed paragraph: its mark is deleted and nothing is left in it.
 * What stands for a drawing holding text boxes doesn't count, as the boxes are written on their own.
 * @param {Element} para - The w:p element
 * @param {Array<Object>} items - Its parsed items (see parseRun)
 * @returns {boolean}
 */
function removedByAccept(para, items) {
    return paragraphMarkDeleted(para) && nothingLeft(items.filter(item => !item.holdsBoxes));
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
 * Scale a paragraph's indents and tab stops, which are measured on a page or in a column of another width.
 * Where its first line starts is rounded as a stop's position is, so that a line starting at a stop still does,
 * and a hanging indent's stop stays at the left indent. Stops of positional tabs are already the written page's.
 * @param {Object} layout - Its indents and tab stops, changed in place
 * @param {number} factor
 */
function scaleLayout(layout, factor) {
    const scaled = points => Math.round(points * factor * 10) / 10;
    const start = scaled((layout.leftIndent || 0) + (layout.firstLineIndent || 0));
    for (const key of ['leftIndent', 'rightIndent']) if (layout[key]) layout[key] = scaled(layout[key]);
    if (layout.firstLineIndent) layout.firstLineIndent = Math.round((start - (layout.leftIndent || 0)) * 10) / 10 || 0;
    if (layout.cutHang) layout.cutHang = scaled(layout.cutHang);
    if (layout.tabStops && !layout.positionalTabStops) {
        layout.tabStops = layout.tabStops.map(stop => ({ ...stop, position: scaled(stop.position) }));
    }
}

/**
 * How far from either edge of the text a paragraph's layout says something stands: its indents, where its
 * first line starts, and the last stop its tabs can lead to
 * @param {Object} paragraph - A parsed paragraph
 * @returns {number} Points
 */
function layoutReach({ leftIndent = 0, rightIndent = 0, firstLineIndent = 0, tabStops = [], positionalTabStops, runs }) {
    const stops = !positionalTabStops && runs.some(item => item.type === 'tab') ? tabStops.map(({ position }) => position) : [];
    return Math.max(leftIndent, leftIndent + firstLineIndent, rightIndent, ...stops);
}

/**
 * Which paragraphs' layouts are scaled when they are written in a narrower column than their own (see
 * DocxParser.scaleWideLayout)
 * @param {Array<Object>} all - The paragraphs
 * @param {number|null} own - How wide the text is they were laid out in, in points
 * @param {number} paperEdge - Where its paper ends
 * @param {number} written - How wide it is written
 * @returns {Array<Object>}
 */
function layoutsToScale(all, own, paperEdge, written) {
    if (!(own > written + 1 && written > 0)) return [];
    const paragraphs = all.filter(({ leftIndent = 0, firstLineIndent = 0 }) => leftIndent + Math.max(0, firstLineIndent) < paperEdge);
    const standsFar = reach => reach > written * KEPT_LAYOUT && reach * (1 - written / own) > LEAST_LAYOUT_SHIFT;
    const together = paragraphs.some(paragraph => standsFar(layoutReach(paragraph)));
    return paragraphs.filter(paragraph => together || layoutReach(paragraph) > written);
}

/**
 * Whether a written paragraph has a line that can be seen, and so could break in another place: text, a
 * picture or another object, a list marker, or a line drawn by blanks or tabs
 * @param {Array<Object>} items - Its items (see parseRun)
 * @param {{tabStops?: Array<Object>, numbering?: Object}} layout - Its tab stops and its list numbering
 * @returns {boolean}
 */
function showsLines(items, { tabStops = [], numbering }) {
    if (numbering && listMarkerShown(numbering)) return true;
    return items.some(item => {
        if (item.type === 'text') return item.text.trim() !== '' || Boolean(item.text && (item.underline || item.strike || item.background));
        if (item.type === 'tab') return isDrawnTab(item) || tabStops.some(({ leader }) => leader !== 0);
        return item.type !== 'break' && item.type !== 'pageBreak';
    });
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
 * Lay paragraph properties over each other, outermost first: the nearest layer that sets one wins. A space
 * or indent a layer gives in lines or characters (see UNIT_MEASURES) holds against the plain ones of the layers
 * after it, until one gives it in lines or characters again (MS-OI29500, 17.3.1.12 and 17.3.1.33). A 0 in lines or
 * characters only takes the held one away, so the plain ones count again: Word writes w:firstLineChars="0" alone on
 * a list item whose style has a first-line indent in characters, and the numbering level's hanging indent shows.
 * @param {Array<Object>} layers - Paragraph properties, outermost (inherited) first
 * @returns {Object} Only the properties set somewhere; with plainMeasures, the plain values under those that hold,
 *   for layers laid over these
 */
function layParagraphLayers(layers) {
    const plain = {};
    const held = {};
    for (const layer of layers) {
        Object.assign(plain, layer, layer.plainMeasures);
        for (const [unit, keys] of Object.entries(UNIT_MEASURES)) {
            for (const key of keys) {
                if (layer[unit] && layer[key] !== undefined) held[key] = layer[key];
                else if (layer[unit] === false) delete held[key];
            }
        }
    }
    delete plain.plainMeasures;
    if (Object.keys(held).length === 0) return plain;
    const plainMeasures = {};
    for (const key of Object.keys(held)) plainMeasures[key] = plain[key];
    return { ...plain, ...held, plainMeasures };
}

/**
 * Merge layers of paragraph properties (see readParagraphProperties), outermost first: the
 * nearest layer that sets a property wins (see layParagraphLayers). Tab stops add to and clear the inherited ones instead
 * of replacing them, so every layer's tab operations are kept, outermost first; border edges
 * inherit one by one, not as a whole w:pBdr.
 * @param {Array<Object>} layers - Paragraph properties, outermost (inherited) first
 * @returns {Object} Only the properties set somewhere
 */
function mergeParagraphLayers(layers) {
    const paragraph = layParagraphLayers(layers);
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
    const path = target.replace(/\\/g, '/');
    const segments = path.startsWith('/') ? [] : sourcePart.split(/[/\\]/).slice(0, -1);
    for (const segment of path.split('/')) {
        if (segment === '..') segments.pop();
        else if (segment && segment !== '.') segments.push(segment);
    }
    return segments.join('/');
}

/**
 * The form of a part name two equivalent names share: part names that differ only in the case of
 * ASCII letters name one part (ECMA-376 Part 2), and some programs percent-encode a name on one
 * side only, or store it with backslashes. Only A-Z are folded, so a Turkish locale's I changes nothing.
 * @param {string} name
 * @returns {string}
 */
function foldPartName(name) {
    let folded = name.replace(/\\/g, '/').replace(/^\/+/, '');
    try {
        folded = decodeURIComponent(folded);
    } catch {
        // A "%" that encodes nothing is part of the name
    }
    return folded.replace(/[A-Z]/g, letter => letter.toLowerCase());
}

/**
 * The transitional form of a namespace or relationship type: the names of Strict Open XML
 * (http://purl.oclc.org/ooxml/wordprocessingml/main) differ from the ones read here only in how
 * they start. Any other name is returned as it is.
 * @param {string} name
 * @returns {string}
 */
function transitionalName(name) {
    return name.replace(STRICT_NAME, 'http://schemas.openxmlformats.org/$1/2006/');
}

/**
 * An XML text with the namespaces it declares in their transitional form (see transitionalName), so
 * a Strict document is read as any other. Only namespace declarations change: the same words in the
 * document's text, or in another attribute, stay.
 * @param {string} xml
 * @returns {string}
 */
function transitionalNamespaces(xml) {
    if (!xml.includes(STRICT_NAME_START)) return xml;
    return xml.replace(XML_MARKUP, markup => /^<[!?]/.test(markup) || !markup.includes(STRICT_NAME_START) ? markup
        : markup.replace(/([^\s"'=<>]+)(\s*=\s*)("[^"]*"|'[^']*')/g, (attribute, name, equals, value) =>
            !/^xmlns(?::|$)/.test(name) ? attribute
                : name + equals + value[0] + transitionalName(value.slice(1, -1).trim()) + value[0]));
}

/**
 * Give every WordprocessingML attribute of a parsed part the prefix w, which attributes are read by.
 * A prefix is the writer's choice (Python's ElementTree writes ns0:), and may be declared anywhere in
 * the part. An attribute named w: that belongs to another namespace gets another prefix, so it isn't
 * read as Word's. Elements are read by namespace and stay as they are. A part that binds w, and only w, to
 * WordprocessingML, as Word writes, isn't walked.
 * @param {Document} doc - The parsed part, which is changed
 * @param {string} xml - Its text
 */
function normalizeWordAttributes(doc, xml) {
    let usual = true;
    for (const [, prefix, double, single] of xml.matchAll(/\sxmlns:([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
        if ((prefix === 'w') !== ((double ?? single) === WORD_NS)) usual = false;
    }
    if (usual) return;
    for (const element of doc.getElementsByTagName('*')) {
        for (const attribute of Array.from(element.attributes)) {
            const { namespaceURI, prefix, localName, value } = attribute;
            if ((prefix === 'w') === (namespaceURI === WORD_NS)) continue;
            // Removed first: setting it under a new name alone would keep the old one
            element.removeAttributeNode(attribute);
            element.setAttributeNS(namespaceURI, `${namespaceURI === WORD_NS ? 'w' : 'not-w'}:${localName}`, value);
        }
    }
}

/**
 * Whether a parsed XML text wasn't well-formed: it parses to a parsererror document instead of
 * throwing (or, in Chromium, keeps a partial document with a parsererror inside)
 * @param {Document} doc
 * @returns {boolean}
 */
function isMalformed(doc) {
    return !doc.documentElement || doc.getElementsByTagName('parsererror').length > 0;
}

/**
 * An XML text without the faults in XML_TEXT_FAULTS: a bare "&" becomes the character it stands
 * for, and what XML doesn't allow is left out
 * @param {string} xml
 * @returns {string}
 */
function withoutTextFaults(xml) {
    return xml.replace(XML_TEXT_FAULTS, fault => {
        if (fault.startsWith('<')) return fault;
        if (fault === '&') return '&amp;';
        const code = /^&#x/i.test(fault) ? parseInt(fault.slice(3), 16) : /^&#/.test(fault) ? parseInt(fault.slice(2), 10) : 0;
        const allowed = code === 9 || code === 10 || code === 13 || (code >= 0x20 && code <= 0xD7FF) ||
            (code >= 0xE000 && code <= 0xFFFD) || (code >= 0x10000 && code <= 0x10FFFF);
        return allowed ? fault : '';
    });
}

/**
 * The start of an XML text up to where its structure breaks (a tag that is cut off, or closes
 * another element than the open one), with the elements open there closed
 * @param {string} xml
 * @param {boolean} whole - End after the last child of the root that is whole: half a style is no style
 * @returns {string}
 */
function wellNestedStart(xml, whole) {
    const open = [];
    let end = 0;
    let wholeEnd = 0;
    for (const { 0: markup, index } of xml.matchAll(XML_MARKUP)) {
        // A "<" that starts no markup, or a comment, CDATA section or instruction that is never closed
        if (xml.slice(end, index).includes('<')) break;
        const close = /^<(?:(!--)|(!\[CDATA\[)|\?)/.exec(markup);
        if (close && !markup.endsWith(close[1] ? '-->' : close[2] ? ']]>' : '?>')) break;
        if (markup.startsWith('</')) {
            if (open[open.length - 1] !== markup.slice(2, -1).trim()) break;
            open.pop();
        } else if (/^<[^!?]/.test(markup) && !markup.endsWith('/>')) {
            open.push(/^<([^\s>]*)/.exec(markup)[1]);
        }
        end = index + markup.length;
        if (open.length === 1) wholeEnd = end;
        // The root is closed: whatever follows isn't part of the document
        if (open.length === 0 && /^<[^!?]/.test(markup)) break;
    }
    if (whole && open.length > 0) return `${xml.slice(0, wholeEnd)}</${open[0]}>`;
    const text = open.length > 0 ? /^[^<]*/.exec(xml.slice(end))[0] : '';
    return xml.slice(0, end) + text + open.reverse().map(name => `</${name}>`).join('');
}

/**
 * What can be read of an XML text that isn't well-formed: all of it when only characters in its text
 * are at fault, else what comes before the place where its structure breaks
 * @param {string} xml
 * @param {'start'|'children'|'none'} partial - What to keep of a broken structure: everything before
 *   the break, for text; the root's whole children, for definitions; or nothing
 * @returns {Document|null} null when nothing can be read
 */
function repairedXml(xml, partial) {
    const text = withoutTextFaults(xml);
    const whole = parseXml(text);
    if (!isMalformed(whole)) return whole;
    if (partial === 'none') return null;
    const start = parseXml(wellNestedStart(text, partial === 'children'));
    if (!isMalformed(start)) return start;
    if (partial === 'children') return null;
    // Chromium keeps what comes before any other fault, with its message inside
    const doc = parseXml(text);
    for (const message of Array.from(doc.getElementsByTagName('parsererror'))) message.remove();
    return doc.documentElement && doc.documentElement.namespaceURI ? doc : null;
}

/**
 * Add items to the end of an array, however many there are: push(...items) passes each as an
 * argument, and more than about a hundred thousand overflow the stack
 * @param {Array} array
 * @param {Array} items
 */
function append(array, items) {
    for (const item of items) array.push(item);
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
 * Part 2), told apart by its byte order mark or, without one, by how the leading "<" is encoded.
 * A part that isn't valid UTF-8 is read in the encoding its XML declaration names, such as
 * windows-1254, which some programs write; one that is valid UTF-8 is UTF-8, whatever it declares.
 * @param {Uint8Array} bytes - The part
 * @returns {{text: string, damaged: boolean}} damaged: some bytes stand for no character, and are U+FFFD
 */
function decodeXml(bytes) {
    let encoding = 'utf-8';
    if ((bytes[0] === 0xFF && bytes[1] === 0xFE) || (bytes[0] === 0x3C && bytes[1] === 0x00)) {
        encoding = 'utf-16le';
    } else if ((bytes[0] === 0xFE && bytes[1] === 0xFF) || (bytes[0] === 0x00 && bytes[1] === 0x3C)) {
        encoding = 'utf-16be';
    }
    const strictly = label => {
        try {
            return new TextDecoder(label, { fatal: true }).decode(bytes);
        } catch {
            // Bytes the encoding doesn't have, or an encoding the browser doesn't know
            return null;
        }
    };
    let text = strictly(encoding);
    if (text === null && encoding === 'utf-8') {
        const start = new TextDecoder('latin1').decode(bytes.subarray(0, 200));
        const declared = /^\s*<\?xml\s[^>]*?\sencoding\s*=\s*["']([\w.:-]+)["']/.exec(start);
        if (declared && !/^utf-?(?:8|16)/i.test(declared[1])) text = strictly(declared[1]);
    }
    return text === null ? { text: new TextDecoder(encoding).decode(bytes), damaged: true } : { text, damaged: false };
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
        // The package's parts by folded name (see partFile), made when a name isn't found as it is
        this.partIndex = null;
        // The names of the parts reported as damaged or missing (see reportDamagedPart), and of the
        // pictures that couldn't be decompressed
        this.damagedParts = new Set();
        this.unreadableImages = new Set();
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
        // Draws a text watermark as a PNG: (drawing) => Promise<Uint8Array> (see canvasDrawText). Without
        // one, as outside a browser, the watermark is left out and reported (headersFooters).
        this.drawText = typeof createImageBitmap === 'function' ? canvasDrawText : null;
        // The watermarks drawn, by what they show (see drawTextWatermark)
        this.watermarks = new Map();
        this.footnotes = {};
        this.endnotes = {};
        // The [code, example] findings of each note's text, recorded when a reference to it is converted
        this.noteFindings = { footnote: {}, endnote: {} };
        // The formatted paragraphs of each note (see parseNoteParagraphs), keyed like footnotes and endnotes
        this.noteParagraphs = { footnote: {}, endnote: {} };
        this.numbering = {};
        // The counter each list (w:num) numbers with and the levels its overrides restart, by numId (see parseNumbering)
        this.listCounters = new Map();
        // Where each list paragraph's numbering was parsed: its location, whether it is in a cell
        // written empty, and its layout, marker formatting and level if the marker is written as text
        // (see assignListGroups)
        this.listPlaces = new WeakMap();
        // The ListIds given out in the whole document, and the first number a new one may take
        this.usedListIds = new Set();
        this.nextListId = 1;
        // Whether the numbering part exists but couldn't be read, so a list missing from this.numbering may exist
        this.numberingUnreadable = false;
        // The theme's Latin typefaces, which w:asciiTheme names (see parseTheme)
        this.themeFonts = { major: null, minor: null, majorCs: null, minorCs: null };
        // The theme's colors by the names text, fills and drawings give them (see readThemeColors)
        this.themeColors = {};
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
        // The width a table can take where the content being parsed is, in points: the text width, or
        // in a cell the cell's. known: whether the document gives it (see parse)
        this.tableSpace = { width: writtenTextWidth({}), known: false };
        // The fill of the nearest filled cell or text box around the content being parsed; null without one
        this.backgroundFill = null;
        // The formatting a table style gives the cells of the tables in notes (see noteCellFormat)
        this.noteCellFormats = new WeakMap();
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
        // The parsed blocks of each text box, so a text box holding another reports only its own (see
        // parseParagraphBlocks) and their lists count apart from the body's (see assignListGroups)
        this.textBoxBlocks = new WeakSet();
        // The w:txbxContent each of those is in, the outermost one, and the w:br each page break was read
        // from: which of the two comes first tells the box's page (see putBoxesBeforeBreaks)
        this.boxOfBlock = new WeakMap();
        // The text boxes, table cells and frames of a fixed height, with their own blocks and where they are (see reportClippedText)
        this.fixedBoxes = [];
        // The paragraphs with a picture an exact line height cuts off, with where they are (see cutsPicture)
        this.cutPictures = [];
        // The blocks with words that are cut off or off the page, with where they are (see reportClippedText)
        this.outOfSight = [];
        // The paragraphs in frames of an exact height to report as textFrames, by paragraph and in document order, each
        // with its frame, and the last such frame of each container's children (see meetExactFrame)
        this.exactFrames = new Map();
        this.openFrames = new WeakMap();
        // The text boxes, with their own blocks, the paragraph they are anchored in and where they are (see settleBoxText)
        this.textBoxNotes = [];
        // The parsed items on a picture that fills their text box
        this.onPictures = new WeakSet();
        // The words no finding may quote
        this.unseenWords = new UnseenWords();
        // The table rows to report as rowHeights, each with its cells among fixedBoxes (see reportRowHeights)
        this.tallRows = [];
        // The paragraphs of text boxes and frames that hold only page breaks (see parseParagraphBlocks)
        this.onlyBreaks = new WeakSet();
        this.pageBreakElements = new WeakMap();
        // The reported fields of each part (see partFields), whether each run parseRun parsed
        // shows, and the body's fields met so far with where they are (see reportBodyFields)
        this.fieldsByPart = new WeakMap();
        // The MACROBUTTON fields given their display text as a result (see addDisplayFieldResults)
        this.drawnFields = new Map();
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
        // The borders and shading of each body paragraph that may be written as a table, by paragraph
        // and in document order (see writeParagraphBoxes)
        this.paragraphBoxes = new WeakMap();
        this.bodyBoxes = [];
        // Each parsed paragraph holding a positional tab, with where it is, settled once the
        // paragraph is known as written, joins included (see settlePositionalTabs)
        this.positionalTabPlaces = new WeakMap();
        // Whether a header or footer part is being parsed, and its paragraphs that showed only a page
        // number, which aren't written (see parseHeaderFooterPart)
        this.inHeaderFooter = false;
        // Whether that part's tables are written as lines: not a first page's header, which opens the body (see letterheadOf)
        this.tablesAsLines = false;
        // The first page number of the header or footer being parsed, with its formatting (see parseHeaderFooterPart)
        this.pageNumber = null;
        this.pageNumberParagraphs = new WeakSet();
        // The exact or at-least line height of each parsed paragraph that has one, until it is settled (see settleLineHeight)
        this.lineHeights = new WeakMap();
        // The written text width in points, which positional tabs are placed by (see placePositionalTabs)
        this.textWidth = writtenTextWidth({});
        this.textHeight = writtenTextHeight({ topMargin: MISSING_MARGIN, bottomMargin: MISSING_MARGIN });
        // Points between the default tab stops (see readDefaultTabStop)
        this.tabInterval = DEFAULT_TAB_INTERVAL;
        // How far from the left edge of the text the written page's paper ends
        this.paperEdge = this.textWidth + MISSING_MARGIN;
        // Each parsed numbered paragraph's list: its w:numId and whether its own w:numPr sets it,
        // rather than its paragraph style (see applyAutoSpacing)
        this.listItems = new WeakMap();
        // Resolved styles' run and paragraph properties of which one gives way to a table style's (see defaultStyleYields)
        this.yieldingStyles = new WeakSet();
        // The compatibility options the document turns on (see readCompatibility)
        this.compatibility = new Set();
        // Whether HTML auto spacing follows Word's HTML rules, which the compatibility option
        // w:doNotUseHTMLParagraphAutoSpacing turns off
        this.htmlAutoSpacing = true;
        // Where a displayed equation with no m:jc of its own goes (see displayEquationAlignment)
        this.displayMathAlignment = 'centerGroup';
        this.endnotesMoved = false;
        // How each kind of note is numbered (see parseNoteNumbering), and the kinds whose
        // unsupported number format has been reported
        this.noteNumbering = { footnote: null, endnote: null };
        // The section the body is being read in, for its notes' numbers (see sectionNoteNumbering), the settings
        // part they are read from after it, and the automatic footnotes met so far (see meetFootnoteNumber)
        this.noteSection = null;
        this.noteSettings = null;
        this.footnotesMet = { count: 0, section: 0 };
        this.noteRestartsReported = false;
        this.noteNumberingReported = new Set();
        // The body's sections (see readSections), the index of the one the page setup is taken from,
        // and the paragraphs of each first page's own header by the section it opens (see letterheadOf)
        this.sections = [];
        this.mainSection = 0;
        this.letterheads = new Map();
        // The pictures of the header or footer being parsed that are the page's background (see pageBackdrop)
        this.backdrops = null;
        // The main section's page in points: its size, margins and the header's distance from the edge
        this.page = null;
        // And each section's (see readSectionPages)
        this.sectionPages = [];
        this.pageColorShown = false; // See showsPageColor
        // The floating drawings met (see meetFloating), the pictures of them, which take no room in Word, and where
        // each parsed paragraph is (see addFinding)
        this.floating = [];
        this.floatingImages = new WeakSet();
        this.paragraphPlaces = new WeakMap();
        // How much the layout of a paragraph of a wider page was scaled (see scaleWideLayout)
        this.layoutFactors = new WeakMap();
        // The parsed tables whose layout is fixed (see widenPictureColumns)
        this.fixedTables = new WeakSet();
        // The floating tables and text frames, which stand elsewhere than in the flow of the text
        this.placedApart = new WeakSet();
        // The shaded paragraphs, each with its color
        this.shadings = new WeakMap();
        // Whether a header or footer that isn't written draws something
        this.unreadBackdrops = false;
        // Whether a column break (w:br w:type="column") starts a new page: in a section with one
        // column, as Word has no next column to move to (see parseRun)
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
            this.partIndex = null;
            this.damagedParts = new Set();
            this.unreadableImages = new Set();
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
            this.themeFonts = { major: null, minor: null, majorCs: null, minorCs: null };
            this.themeColors = {};
            this.styles = this.emptyStyles();
            this.findings = {};
            this.unrecognizedElements = new WeakSet();
            this.inDiscardedCell = false;
            this.tableDepth = 0;
            this.tableParagraph = {};
            this.tableRun = {};
            // The fill of the text box being parsed (see textBoxFill), undefined outside one
            this.boxFill = undefined;
            this.backgroundFill = null;
            this.refreshedControls = new Map();
            this.tableSpace = { width: writtenTextWidth({}), known: false };
            this.parsingNote = false;
            this.notePictures = null;
            this.location = { kind: 'document' };
            this.body = { paragraphs: 0, tables: 0, headings: { outline: null, petition: null } };
            this.paragraphHints = new WeakMap();
            this.textBoxBlocks = new WeakSet();
            this.boxOfBlock = new WeakMap();
            this.fixedBoxes = [];
            this.cutPictures = [];
            this.outOfSight = [];
            this.exactFrames = new Map();
            this.openFrames = new WeakMap();
            this.textBoxNotes = [];
            this.onPictures = new WeakSet();
            this.unseenWords = new UnseenWords();
            this.tallRows = [];
            this.onlyBreaks = new WeakSet();
            this.pageBreakElements = new WeakMap();
            this.fieldsByPart = new WeakMap();
            this.drawnFields = new Map();
            this.runShown = new WeakMap();
            this.bodyFields = [];
            this.placeholders = new Map();
            this.contextualSpacing = new WeakMap();
            this.autoSpacing = new WeakMap();
            this.marginIndentNotes = new WeakMap();
            this.paragraphBoxes = new WeakMap();
            this.bodyBoxes = [];
            this.positionalTabPlaces = new WeakMap();
            this.inHeaderFooter = false;
            this.tablesAsLines = false;
            this.pageNumberParagraphs = new WeakSet();
            this.watermarks = new Map();
            this.pageNumber = null;
            this.lineHeights = new WeakMap();
            this.listItems = new WeakMap();
            this.yieldingStyles = new WeakSet();
            this.compatibility = new Set();
            this.htmlAutoSpacing = true;
            this.displayMathAlignment = 'centerGroup';
            this.endnotesMoved = false;
            this.noteNumbering = { footnote: null, endnote: null };
            this.noteSection = null;
            this.noteSettings = null;
            this.footnotesMet = { count: 0, section: 0 };
            this.noteRestartsReported = false;
            this.noteNumberingReported = new Set();
            this.sections = [];
            this.mainSection = 0;
            this.letterheads = new Map();
            this.backdrops = null;
            this.page = null;
            this.sectionPages = [];
            this.floating = [];
            this.floatingImages = new WeakSet();
            this.paragraphPlaces = new WeakMap();
            this.layoutFactors = new WeakMap();
            this.fixedTables = new WeakSet();
            this.placedApart = new WeakSet();
            this.shadings = new WeakMap();
            this.unreadBackdrops = false;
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

            // Read the theme's fonts and colors, which list levels, styles and runs name (w:asciiTheme, w:themeColor)
            await this.parseTheme();

            // Parse list definitions
            await this.parseNumbering();

            // Parse style definitions
            await this.parseStyles();

            // The options for older layouts, one of which says how HTML auto spacing is spaced (see applyAutoSpacing)
            this.compatibility = await this.readCompatibility();
            this.htmlAutoSpacing = !this.compatibility.has('doNotUseHTMLParagraphAutoSpacing');

            // Parse the main document content. A malformed one isn't read in part, as the other parts are
            // (see readXmlDocument): what a petition would be missing couldn't be told
            const documentFile = this.partFile(this.documentPath);
            this.document = documentFile && await this.readXmlDocument(documentFile, { repair: false });
            const root = this.document && this.document.documentElement;
            if (!root || root.namespaceURI !== WORD_NS || root.localName !== 'document') {
                throw parseFailure('corrupt');
            }
            settleBlockRevisions(this.document);
            const settings = await this.settingsRoot();
            const mathPr = settings && childElement(settings, 'mathPr', MATH_NS);
            if (mathPr) this.displayMathAlignment = mathCharacter(settings, 'mathPr', 'defJc', this.displayMathAlignment);
            await this.prepareDrawings(this.document, this.relationships);
            this.addDisplayFieldResults(this.document);
            await this.refreshBoundControls(this.document);

            // The UDF has one page setup, one header and one footer: the page setup is that of the
            // section most of the document is in; its text width places positional tabs wherever they are
            // (see placePositionalTabs)
            this.sections = this.readSections();
            this.mainSection = this.findMainSection();
            const { sectPr } = this.sections[this.mainSection] || {};
            const pageSetup = await this.parsePageSetup(sectPr);
            this.textWidth = writtenTextWidth(pageSetup);
            this.textHeight = writtenTextHeight(pageSetup);
            this.paperEdge = this.textWidth + pageSetup.rightMargin;
            for (const section of this.sections) Object.assign(section, await this.sectionLines(section.sectPr));
            this.page = this.pageGeometry(sectPr, pageSetup);
            this.sectionPages = this.readSectionPages();
            const pgMar = sectPr && childElement(sectPr, 'pgMar');
            const known = ['w:left', 'w:right'].every(side => pgMar && this.measureToPoints(pgMar.getAttribute(side)) !== null);
            this.tableSpace = { width: this.textWidth, known };

            // Before anything is parsed: white shading shows on a colored page (see shadingShows)
            this.pageColorShown = await this.showsPageColor();

            // Parse footnotes and endnotes, after the styles their runs' hidden formatting resolves
            // through and the text width their positional tabs are placed by
            this.footnotes = await this.parseNotes('footnote');
            this.endnotes = await this.parseNotes('endnote');

            // One default header and footer and the first pages' own headers are converted; other
            // header and footer text, and comments, are not, and are noted
            const headersFooters = await this.parseHeadersFooters();
            for (const blocks of [headersFooters.header, headersFooters.footer]) {
                this.scaleMarginLayout(blocks || [], this.sections[this.mainSection]);
            }
            await this.detectComments();

            // Whether converting moves endnotes Word places per section or renumbers;
            // each converted endnote reference then gets a finding
            this.endnotesMoved = await this.endnotesAreMoved();

            // How footnotes and endnotes are numbered; an automatic reference in a format the
            // generator can't write gets a finding
            this.noteSettings = settings;
            const finalSection = this.bodySections().pop() || null;
            this.noteNumbering = {
                footnote: this.parseNoteNumbering('footnote', finalSection, settings),
                endnote: this.parseNoteNumbering('endnote', finalSection, settings)
            };

            // Decode the pictures the document shows, then extract document elements
            await this.extractImages();
            const defaultTabStop = await this.readDefaultTabStop();
            this.tabInterval = defaultTabStop > 1 ? defaultTabStop : DEFAULT_TAB_INTERVAL;
            const elements = await this.extractElements();
            // The list groups, from the paragraphs as they are written (see assignListGroups)
            this.assignListGroups([headersFooters.header, headersFooters.footer, ...this.letterheads.values()], elements);
            if (await this.pageLayoutLost(pageSetup)) this.addFinding('pageLayout', '', { kind: 'document' });
            this.reportBodyFields();
            this.reportPlaceholders();
            try {
                this.reportClippedText(defaultTabStop);
                const stories = this.pageStories(elements, headersFooters, pageSetup, defaultTabStop);
                await this.reportCovers(stories);
                this.settleBoxText(stories);
            } catch (error) {
                // An estimate for a note must not cost the document
                rethrowFatal(error);
                console.warn('Could not tell what the drawings hide:', error);
            }
            this.reportRowHeights();
            this.reportExactFrames();

            // Cut cropped pictures, the header's and footer's included, down to what they show,
            // and turn and mirror them as Word does
            await this.applyTransforms();
            for (const blocks of [headersFooters.header, headersFooters.footer, elements]) this.fitToPage(blocks || [], this.textWidth);
            const pageBackground = this.finishBackground(headersFooters.background);
            // What text stands on over a picture isn't known
            for (const [blocks, around] of [[headersFooters.header, { kind: 'header' }], [headersFooters.footer, { kind: 'footer' }], [elements]]) {
                this.keepUnseenText(blocks || [], pageBackground ? '' : '#FFFFFF', around);
            }
            this.meetWords([...(headersFooters.header || []), ...(headersFooters.footer || []), ...elements]);
            this.reportTextBoxes();

            // A body whose only content is embedded chunks (w:altChunk), which aren't converted,
            // would give an empty UDF
            const letterheads = new Set([...this.letterheads.values()].flat());
            if (this.embeddedChunks > 0 && !this.flattenToParagraphs(elements.filter(block => !letterheads.has(block))).some(paragraph =>
                paragraph.runs.some(showsContent))) {
                throw parseFailure('embeddedOnly');
            }

            return {
                elements: this.putBoxesBeforeBreaks(elements),
                header: headersFooters.header,
                footer: headersFooters.footer,
                pageNumber: headersFooters.pageNumber,
                pageBackground,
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
        for (const { type, path } of Object.values(await this.readRelationships(''))) {
            const file = type === PART_RELATIONSHIP_TYPE + 'officeDocument' && this.partFile(path);
            if (file) return file.name;
        }
        const usual = this.partFile('word/document.xml');
        return usual ? usual.name : 'word/document.xml';
    }

    /**
     * The package's part with this name, or with an equivalent one when no part has exactly this name
     * (see foldPartName). Two parts whose names are equivalent are told apart only by the exact name.
     * @param {string|null} name
     * @returns {JSZipObject|null}
     */
    partFile(name) {
        if (!name) return null;
        const exact = this.zip.file(name);
        if (exact) return exact;
        if (!this.partIndex) {
            this.partIndex = new Map();
            for (const file of Object.values(this.zip.files)) {
                if (file.dir) continue;
                const folded = foldPartName(file.name);
                this.partIndex.set(folded, this.partIndex.has(folded) ? null : file);
            }
        }
        return this.partIndex.get(foldPartName(name)) || null;
    }

    /**
     * Report a part that is missing, though the document refers to it, or that couldn't be read whole
     * (damagedParts), once per part and where it is met: at this.location
     * @param {string} name - The part's name; its file name is the finding's example
     */
    reportDamagedPart(name) {
        if (this.damagedParts.has(name)) return;
        this.damagedParts.add(name);
        this.addFinding('damagedParts', name.split(/[/\\]/).pop());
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
     * @param {string} partPath - The part's name, e.g. word/header1.xml, or '' for the package itself
     * @returns {Promise<Object<string, {target: string, type: string, path: string|null}>>} Keyed
     *   by relationship id; empty when the part has no relationships
     */
    async readRelationships(partPath) {
        const relationships = {};
        // A part's relationships live in _rels/<part name>.rels next to it
        const relsFile = this.partFile(partPath.replace(/[^/\\]*$/, name => `_rels/${name}.rels`));
        const relsDoc = relsFile && await this.readXmlDocument(relsFile);
        if (!relsDoc) return relationships;

        for (const rel of relsDoc.getElementsByTagNameNS('*', 'Relationship')) {
            const id = rel.getAttribute('Id');
            const target = rel.getAttribute('Target');
            const type = transitionalName(rel.getAttribute('Type') || '');
            let path = rel.getAttribute('TargetMode') === 'External' || !target
                ? null : resolvePartName(partPath, target);
            // The name the package stores the part under, which what is read of it is keyed by
            const file = this.partFile(path);
            if (file) path = file.name;
            relationships[id] = { target, type, path };
        }
        return relationships;
    }

    /**
     * The supporting part the main document part relates to with this relationship type, or the
     * one where Word puts it when the document has no such relationship, or one to a missing part
     * @param {string} type - The relationship type, after PART_RELATIONSHIP_TYPE
     * @param {string} fallback - The part's usual name
     * @param {boolean} [reported] - Report a part the document relates to but doesn't hold
     * @returns {JSZipObject|null}
     */
    relatedPart(type, fallback, reported = true) {
        const rel = Object.values(this.relationships).find(rel => rel.type === PART_RELATIONSHIP_TYPE + type && rel.path);
        const file = (rel && this.partFile(rel.path)) || this.partFile(fallback);
        if (rel && !file && reported) this.reportDamagedPart(rel.path);
        return file;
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
        const count = length => {
            this.bytesRead += length - counted;
            this.partBytes.set(file.name, length);
        };
        try {
            const bytes = await inflatePart(file, limit, declared);
            count(bytes.length);
            return bytes;
        } catch (error) {
            // Damaged data was decompressed too, up to the damage: at most what it declares
            count(Math.max(counted, declared || 0));
            throw error;
        }
    }

    /**
     * Read and parse an XML part, within the decompression limits, in the form the rest of the parser
     * reads: transitional namespaces (see transitionalNamespaces), Word's attributes named w: (see
     * normalizeWordAttributes) and theme colors settled (see settleThemeColors). A damaged part, whose data can't be decompressed, whose bytes aren't
     * text or whose XML isn't well-formed, is read as far as it can be (see repairedXml), and reported.
     * @param {JSZipObject} file - The part
     * @param {{repair?: boolean, partial?: string}} [options] - repair false: XML that isn't
     *   well-formed gives null, unreported. partial: see repairedXml
     * @returns {Promise<Document|null>} null when nothing of the part can be read
     */
    async readXmlDocument(file, { repair = true, partial = 'start' } = {}) {
        let part;
        try {
            part = decodeXml(await this.readPart(file));
        } catch (error) {
            rethrowFatal(error);
            console.warn(`Could not read ${file.name}:`, error);
            if (repair) this.reportDamagedPart(file.name);
            return null;
        }
        const xml = transitionalNamespaces(part.text);
        let doc = parseXml(xml);
        if (isMalformed(doc)) {
            if (!repair) return null;
            console.warn(`${file.name} is not well-formed XML`);
            part.damaged = true;
            doc = repairedXml(xml, partial);
        }
        if (part.damaged) this.reportDamagedPart(file.name);
        if (doc) {
            normalizeWordAttributes(doc, xml);
            this.settleThemeColors(doc, xml);
        }
        return doc;
    }

    /**
     * The root element of an XML part (see readXmlDocument)
     * @param {JSZipObject|null} file - The part
     * @param {string} localName - The root its kind of part has, e.g. 'styles'
     * @param {{namespace?: string, partial?: string}} [options] - The root's namespace, and what to
     *   keep of a damaged part (see repairedXml): the definitions that are whole by default
     * @returns {Promise<Element|null>} null without the part, or for one that can't be read or has
     *   another root, which is reported
     */
    async readPartRoot(file, localName, { namespace = WORD_NS, partial = 'children' } = {}) {
        const doc = file && await this.readXmlDocument(file, { partial });
        if (!doc) return null;
        const root = doc.documentElement;
        if (root.namespaceURI === namespace && root.localName === localName) return root;
        console.warn(`${file.name} is not a ${localName} part`);
        this.reportDamagedPart(file.name);
        return null;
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
            if (type !== PART_RELATIONSHIP_TYPE + 'image' || !path || this.images[path] || this.unreadableImages.has(path)) continue;
            const file = this.partFile(path);
            if (!file) continue;

            let data;
            try {
                data = await this.readPart(file);
            } catch (error) {
                // One damaged picture is left out, and reported where it stands (see embedPicture)
                rethrowFatal(error);
                console.warn(`Could not read ${path}:`, error);
                this.unreadableImages.add(path);
                continue;
            }
            this.imageFormats[path] = imageFormat(data);
            let shown = withoutMetadata(data, this.imageFormats[path]);
            if (this.imageFormats[path] === 'PNG') {
                try {
                    shown = await withoutErasedPixels(shown);
                } catch (error) {
                    // A picture that can't be read that far is embedded as it is
                    rethrowFatal(error);
                    console.warn(`Could not look through ${path}:`, error);
                }
            }
            this.images[path] = arrayBufferToBase64(shown);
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
            Boolean(relationships[id].path) && Boolean(this.partFile(relationships[id].path));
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
            const file = this.partFile(path);
            if (!file || !this.isInReadBranch(ids)) continue;
            const data = await this.readXmlDocument(file);
            const paragraphs = data ? diagramParagraphs(data) : [];
            if (paragraphs.length > 0) addTextBox(ids.parentElement, paragraphs);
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
            const file = this.partFile(path);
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
     *   each example and location pair once (see addFinding). Neither they nor the headings that locate them quote
     *   what a reader of the document can't see (see UnseenWords).
     */
    listFindings() {
        const quote = example => this.unseenWords.quote(example);
        const quoteOf = code => (NAMING_CODES.includes(code) ? example => example : quote);
        // Two that differed in unseen words only
        const onlyOnce = occurrences => {
            const met = new Set();
            return occurrences.filter(occurrence => !met.has(JSON.stringify(occurrence)) && met.add(JSON.stringify(occurrence)));
        };
        const place = location => {
            const copy = copyLocation(location);
            if (copy.heading) copy.heading = quote(copy.heading);
            return copy;
        };
        return FINDING_CODES.filter(code => this.findings[code]).map(code => ({
            code,
            count: this.findings[code].count,
            examples: [...new Set(this.findings[code].examples.map(quoteOf(code)))].filter(Boolean),
            occurrences: onlyOnce(this.findings[code].occurrences.map(({ example, location }) => ({ example: quoteOf(code)(example), location: place(location) })))
        }));
    }

    /**
     * What a header or footer part shows, to compare parts by: its text without whitespace, the part
     * names of its pictures and a mark for any other drawing, symbol, form field or page number.
     * Hidden and deleted content and a field's code don't count.
     * @param {string|null} path - Part name
     * @returns {Promise<{content: string, text: string}>} content is '' for a part that shows nothing, is
     *   missing or can't be read; text is its text as a note names it
     */
    async partContent(path) {
        const nothing = { content: '', text: '' };
        const file = path && this.partFile(path);
        const doc = file && await this.readXmlDocument(file);
        if (!doc) return nothing;
        const relationships = await this.readRelationships(file.name);
        this.addDisplayFieldResults(doc);
        inFieldInstruction(doc.documentElement);
        dropPageFields(doc);
        const layers = new Map();
        const hidden = run => {
            let para = run.parentElement;
            while (para && !(para.namespaceURI === WORD_NS && para.localName === 'p')) para = para.parentElement;
            if (!layers.has(para)) layers.set(para, para ? this.paragraphStyle(childElement(para, 'pPr')).run : {});
            return this.parseRunFormatting(run, layers.get(para)).hidden;
        };
        const shown = [];
        for (const el of doc.getElementsByTagName('*')) {
            const isMath = el.namespaceURI === MATH_NS && el.localName === 't';
            const isPicture = el.namespaceURI === WORD_NS && PICTURE_ELEMENTS.includes(el.localName);
            const isRun = el.namespaceURI === WORD_NS && ['t', 'sym', 'fldChar'].includes(el.localName);
            if (!(isMath || isPicture || isRun) || inFieldInstruction(el) || !fieldCharCounts(el)) continue;
            const run = isMath ? null : runHolding(el);
            if (run && hidden(run)) continue;
            if (isMath || el.localName === 't') shown.push(el.textContent || '');
            else if (isPicture) {
                const pictures = this.pictureSources(el).map(source => relationships[this.pictureRelationship(source, relationships)]);
                const words = Array.from(el.getElementsByTagNameNS(VML_NS, 'textpath'), path => path.getAttribute('string') || '');
                shown.push(`\uFFFC${[...pictures.map(picture => (picture && picture.path) || ''), ...words].join('|')}\uFFFC`);
            } else if (el.localName === 'sym') shown.push(`\uFFFC${el.getAttribute('w:char')}\uFFFC`);
            else if (el.getAttribute('w:fldCharType') === 'pageField') shown.push('\uFFFC#\uFFFC');
            else if (formField(el)) shown.push(`\uFFFC${formFieldContent(el, formField(el)).text}\uFFFC`);
        }
        return {
            content: shown.join('').replace(/\s+/g, ''),
            text: shown.map(piece => (piece.startsWith('\uFFFC') ? ' ' : piece)).join('').replace(/\s+/g, ' ').trim()
        };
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
     * The body's sections as the page setup, headers and footers are chosen by: how much of the document
     * each holds, and whether its own header can be seen
     * @returns {Array<{sectPr: Element|null, weight: number, startsPage: boolean, reachesPage: boolean}>} In
     *   order; the last one's sectPr is the body's own, null without one. weight is about the letters it
     *   shows, a picture counting as those that would fill its area; startsPage says whether it starts on a new page, and
     *   reachesPage whether a page starts in it at all: Word shows a page the header and footer of the
     *   section it starts in, so those of a short section inside a page are never seen.
     */
    readSections() {
        const body = this.document.getElementsByTagNameNS(WORD_NS, 'body')[0];
        if (!body) return [];
        const weightOf = block => {
            let weight = 0;
            for (const t of block.getElementsByTagNameNS(WORD_NS, 't')) {
                const letters = (t.textContent || '').trim().length;
                if (letters > 0 && fieldCharCounts(t)) weight += letters;
            }
            for (const extent of block.getElementsByTagNameNS(WORDML_DRAWING_NS, 'extent')) {
                if (!fieldCharCounts(extent)) continue;
                const { width, height } = extentPoints(extent);
                if (width > 0 && height > 0) weight += Math.min(width * height / PAGE_AREA, 1) * PAGE_TEXT;
            }
            return weight;
        };
        const sections = [];
        let weight = 0;
        const end = sectPr => {
            sections.push({ sectPr, weight });
            weight = 0;
        };
        for (const child of this.contentChildren(body)) {
            if (child.localName === 'p' || child.localName === 'tbl') weight += weightOf(child);
            const sectPr = child.localName === 'p' && sectionBreakOf(child);
            // A break in an emptied paragraph goes with its deleted mark, as Word's Accept All removes both
            if (sectPr && !(paragraphMarkDeleted(child) && weightOf(child) === 0)) end(sectPr);
        }
        end(childElements(body, 'sectPr').pop() || null);

        // How full the page is where the section starts
        let filled = 0;
        sections.forEach((section, i) => {
            section.startsPage = i === 0 || this.sectionStartsPage(sections[i - 1].sectPr, section.sectPr);
            if (section.startsPage) filled = 0;
            section.reachesPage = section.startsPage || filled + section.weight > PAGE_TEXT;
            filled = (filled + section.weight) % PAGE_TEXT;
        });
        return sections;
    }

    /**
     * Whether a section starts on a new page after the one before it: by its w:type, or because Word can't go on on
     * the same page, as with another page orientation, or a next-column start after a single column
     * @param {Element|null} previous - The w:sectPr of the section before it
     * @param {Element|null} sectPr - Its own
     * @returns {boolean}
     */
    sectionStartsPage(previous, sectPr) {
        const start = sectionStart(sectPr);
        if (PAGE_SECTION_STARTS.includes(start)) return true;
        if (start === 'nextColumn' && !(previous && hasColumns(previous))) return true;
        const [before, after] = [previous, sectPr].map(section => this.isLandscape(section && childElement(section, 'pgSz')));
        return before !== null && after !== null && before !== after;
    }

    /**
     * Whether a page is wider than high, whatever its w:orient says, which Word only passes to the printer
     * @param {Element|null} pgSz - A section's w:pgSz
     * @returns {boolean|null} By w:orient when the width or height can't be read; null without a w:pgSz
     */
    isLandscape(pgSz) {
        if (!pgSz) return null;
        const [width, height] = PAGE_SIZE_ATTRIBUTES.map(attribute => this.measureToPoints(pgSz.getAttribute(attribute)));
        return width > 0 && height > 0 ? width > height : pgSz.getAttribute('w:orient') === 'landscape';
    }

    /**
     * The section the document's one page setup is taken from: of the page setups its sections have, the one most of
     * its text is laid out in (see sectionLayoutDiffers), and there the section with the most text; the
     * first of equal ones. A short annex on landscape paper so doesn't turn the petition before it.
     * @returns {number} Its index in this.sections
     */
    findMainSection() {
        const layouts = [];
        this.sections.forEach((section, index) => {
            let layout = layouts.find(({ first }) => !this.sectionLayoutDiffers(section.sectPr, first.sectPr));
            if (!layout) layouts.push(layout = { first: section, weight: 0, main: index });
            layout.weight += section.weight;
            if (section.weight > this.sections[layout.main].weight) layout.main = index;
        });
        const heaviest = layouts.reduce((best, layout) => (!best || layout.weight > best.weight ? layout : best), null);
        return heaviest ? heaviest.main : 0;
    }

    /**
     * The headers and footers Word shows: each section's default ones, its first-page ones when it
     * has a different first page (w:titlePg), and its even-page ones when the settings part turns on different
     * odd and even pages (w:evenAndOddHeaders). A section without a reference of its own uses the nearest earlier
     * section's (ECMA-376 Part 1, 17.10.5).
     * @returns {Promise<Array<{section: number, kind: 'header'|'footer', type: string, path: string|null}>>}
     *   path is null when none applies, or its relationship is missing
     */
    async shownHeadersFooters() {
        const settings = await this.settingsRoot();
        const evenAndOdd = settings && childElement(settings, 'evenAndOddHeaders');
        const even = Boolean(evenAndOdd) && this.isOn(evenAndOdd);
        const inherited = new Map();
        const shown = [];
        this.sections.forEach(({ sectPr }, section) => {
            for (const { kind, type, path } of this.headerFooterReferences(sectPr)) inherited.set(`${kind} ${type}`, path);
            const titlePg = sectPr && childElement(sectPr, 'titlePg');
            const types = ['default', ...(titlePg && this.isOn(titlePg) ? ['first'] : []), ...(even ? ['even'] : [])];
            for (const kind of ['header', 'footer']) {
                for (const type of types) shown.push({ section, kind, type, path: inherited.get(`${kind} ${type}`) || null });
            }
        });
        return shown;
    }

    /**
     * Parse the headers and footers the document shows (see shownHeadersFooters). The UDF has one header and
     * one footer, which the UYAP editor shows on every page: the default ones of the main section
     * (see findMainSection), or when those show nothing, of the section with the most text whose do. A
     * first page's own header is written at the start of that page's text instead (see letterheadOf), and its
     * footer as the footer when there is no other. What is left out is noted once for the document
     * (headersFooters): another first-page, even-page or section's header or footer that says something
     * else, watermarks that can't be drawn and the layout of tables. So is a header or footer written on pages where Word
     * shows none (headerFooterOnEveryPage). The footer's page number, else the header's, becomes the UDF's own
     * (pageNumbers), when the document's pages are numbered as the UYAP editor numbers them (see numbersPagesPlainly).
     * @returns {Promise<{header: Array<Object>|null, footer: Array<Object>|null, pageNumber: Object|null, background: Object|null}>}
     *   Parsed paragraphs, or null when there is no text or picture to write, the page number's formatting, or null
     *   without one, and the page's background (see chooseBackground)
     */
    async parseHeadersFooters() {
        const shown = await this.shownHeadersFooters();
        const missing = new Set();
        for (const { kind, path } of this.sections.flatMap(({ sectPr }) => this.headerFooterReferences(sectPr))) {
            // A reference to no part at all
            if (!path && !missing.has(kind) && shown.some(part => part.kind === kind && part.type === 'default' && part.section === this.mainSection && !part.path)) {
                this.addFinding('damagedParts', '', { kind });
                missing.add(kind);
            } else if (path && !this.partFile(path) && !missing.has(path)) {
                this.reportDamagedPart(path);
                missing.add(path);
            }
        }
        const contents = new Map();
        for (const { path } of shown) {
            if (path && !contents.has(path)) contents.set(path, await this.partContent(path));
        }
        const contentOf = part => (part.path && contents.get(part.path).content) || '';

        const result = { header: null, footer: null, pageNumber: null, background: null };
        const plainNumbers = this.numbersPagesPlainly();
        const numbers = {};
        const backdrops = [];
        const firstBackdrops = [];
        const lostText = [];
        let lost = false;
        let everywhere = false;
        const parsed = new Map();
        const parse = async ({ kind, path }, everyPage) => {
            if (!parsed.has(path)) parsed.set(path, await this.parseLocatedPart(path, kind));
            const { paragraphs, dropped, backdrops: own, pageFields, pageNumber } = parsed.get(path);
            const number = everyPage && plainNumbers ? pageNumber : null;
            lost = lost || dropped || (pageFields && !number);
            append(backdrops, own);
            return { paragraphs, number, shows: Boolean(paragraphs) || own.length > 0 };
        };

        const { sectPr: firstSection } = this.sections[0] || {};
        for (const kind of ['header', 'footer']) {
            const parts = shown.filter(part => part.kind === kind && contentOf(part) !== '');
            const byWeight = (a, b) => (this.sections[b.section].reachesPage - this.sections[a.section].reachesPage) ||
                ((b.section === this.mainSection) - (a.section === this.mainSection)) ||
                (this.sections[b.section].weight - this.sections[a.section].weight);
            // Of those that show nothing, or only a page number, just the main section's is read, for its notes
            const says = part => /[^#\uFFFC]/.test(contentOf(part));
            const defaults = shown.filter(part => part.kind === kind && part.type === 'default' && this.partFile(part.path || '') &&
                (says(part) || part.section === this.mainSection)).sort(byWeight);
            let written = null;
            for (const part of defaults) {
                const { paragraphs, number, shows } = await parse(part, true);
                // One with a page number only leaves room for another section's text, which then shows on its pages too
                if (shows && numbers[kind]) everywhere = true;
                numbers[kind] = numbers[kind] || number;
                if (shows || number) written = contentOf(part);
                if (shows) {
                    result[kind] = paragraphs;
                    break;
                }
            }

            // The first pages' own: a header opens its page's text; a footer has no place there
            const placed = new Set();
            for (const part of parts.filter(({ type }) => type === 'first')) {
                if (contentOf(part) === written || !this.sections[part.section].startsPage) continue;
                if (kind === 'header') {
                    const { paragraphs, dropped, backdrops: own, pageFields } = await this.letterheadOf(part);
                    lost = lost || dropped || pageFields;
                    append(firstBackdrops, own);
                    placed.add(part);
                    if (paragraphs) {
                        this.letterheads.set(part.section, paragraphs);
                        // The page shows the written header as well
                        if (written !== null) everywhere = true;
                    }
                } else if (written === null && firstSection && part.section === 0) {
                    const { paragraphs, shows } = await parse(part, false);
                    if (shows) {
                        result.footer = paragraphs;
                        written = contentOf(part);
                        everywhere = true;
                    }
                }
            }

            // One that was read and gave nothing to write has notes of its own, on a missing picture say
            for (const part of parts) {
                if (placed.has(part) || contentOf(part) === written || parsed.has(part.path)) continue;
                lost = true;
                if (contentOf(part).replaceAll('\uFFFC#\uFFFC', '').includes('\uFFFC')) this.unreadBackdrops = true;
                if (part.type === 'first' && kind === 'footer') lostText.push(contents.get(part.path).text);
            }
            if (written !== null && shown.some(part => part.kind === kind && contentOf(part) === '' && this.sections[part.section].reachesPage)) everywhere = true;
        }

        result.pageNumber = numbers.footer || numbers.header || null;

        // The UDF has one background, on every page: the largest, a first page's own only without another
        const choice = this.chooseBackground(backdrops, firstBackdrops);
        result.background = choice.background;
        lost = lost || choice.lost;
        everywhere = everywhere || choice.everywhere;

        if (lost) this.addFinding('headersFooters', shortExample(lostText[0] || ''), { kind: 'document' });
        if (result.pageNumber) this.addFinding('pageNumbers', '', { kind: 'document' });
        if (everywhere) this.addFinding('headerFooterOnEveryPage', '', { kind: 'document' });
        return result;
    }

    /**
     * Whether Word numbers the pages as the UYAP editor does, 1, 2, 3 to the end: no section starts its own count
     * at another number, or counts in letters or by chapter (w:pgNumType). A number the editor drew otherwise would be a wrong one.
     * @returns {boolean}
     */
    numbersPagesPlainly() {
        return this.sections.every(({ sectPr }, i) => {
            const type = sectPr && childElement(sectPr, 'pgNumType');
            if (!type) return true;
            const start = type.getAttribute('w:start');
            return (!start || (i === 0 && Number(start) === 1)) && !type.getAttribute('w:chapStyle') &&
                ['', 'decimal', 'numberInDash'].includes(type.getAttribute('w:fmt') || '');
        });
    }

    /**
     * Parse a header or footer part with what it reports located in it
     * @param {string} path - The part's name
     * @param {'header'|'footer'} kind - Which part it is
     * @param {boolean} [inBody] - See parseHeaderFooterPart
     * @returns {Promise<Object>} See parseHeaderFooterPart
     */
    async parseLocatedPart(path, kind, inBody = false) {
        this.location = { kind };
        try {
            return await this.parseHeaderFooterPart(path, kind, inBody);
        } finally {
            this.location = { kind: 'document' };
        }
    }

    /**
     * The header of a section's first page, such as a letterhead, as the paragraphs and tables that open the section's text
     * (see parseBodyBlocks): the UDF's <header> would show it on every page
     * @param {{path: string}} part - See shownHeadersFooters
     * @returns {Promise<Object>} See parseHeaderFooterPart
     */
    async letterheadOf({ path }) {
        const letterhead = await this.parseLocatedPart(path, 'header', true);
        const last = letterhead.paragraphs && letterhead.paragraphs[letterhead.paragraphs.length - 1];
        // After a table, the empty paragraph Word needs there keeps the body's text apart
        if (last && last.type !== 'table') last.spaceAfter = Math.max(last.spaceAfter || 0, LETTERHEAD_GAP);
        return letterhead;
    }

    /**
     * The main section's page, for placing pictures on it
     * @param {Element|null} sectPr - The main section's w:sectPr
     * @param {Object} setup - Its page setup (see parsePageSetup)
     * @returns {{width: number, height: number, left: number, right: number, top: number, bottom: number, header: number}}
     *   Points; A4 for a size that isn't set or can't be read
     */
    pageGeometry(sectPr, setup) {
        const pgSz = sectPr && childElement(sectPr, 'pgSz');
        const read = PAGE_SIZE_ATTRIBUTES.map(name => pgSz && this.measureToPoints(pgSz.getAttribute(name)));
        const standard = A4_TWIPS.map(twips => twips / 20);
        const [width, height] = read.every(value => value > 0) ? read : setup.landscape ? standard.reverse() : standard;
        return { width, height, left: setup.leftMargin, right: setup.rightMargin, top: setup.topMargin, bottom: setup.bottomMargin, header: setup.headerOffset };
    }

    /**
     * Where a header's or footer's picture stands on the page, if it is a background of the page rather than
     * part of the header's text: Word's picture watermark, or a floating picture no text wraps around that
     * is as large as most of the page or too tall for a header (see BACKDROP_SIDES). Word draws a header's
     * pictures behind the body's text and gives them no room; a smaller one, such as a logo, stays in the header's text.
     * @param {Object} image - The parsed image, with its size
     * @param {{rotation: number}|null} turn - See pictureTurn
     * @param {boolean} behind - Whether it floats with no text around it
     * @param {boolean} watermark - Whether it is a picture watermark of Word's
     * @param {function({width: number, height: number}, Object): {left: number, top: number}} placeOf - Its place on the page
     * @returns {{left: number, top: number, width: number, height: number}|null} Points from the page's top left corner
     */
    pageBackdrop(image, turn, behind, watermark, placeOf) {
        if (!this.backdrops || !(behind || watermark) || !(image.width > 0 && image.height > 0)) return null;
        const { width, height } = turnedBox(image.width, image.height, turn ? turn.rotation : 0);
        const { page } = this;
        const covers = width >= page.width * BACKDROP_SIDES && height >= page.height * BACKDROP_SIDES;
        if (!watermark && !covers && height < page.height * BACKDROP_HEIGHT) return null;
        // Word places the box of the unturned picture and turns it about its centre
        const { left, top } = placeOf(image, page);
        return { left: left + (image.width - width) / 2, top: top + (image.height - height) / 2, width, height };
    }

    /**
     * What a background shows on the page when it reaches past its edges, as a crop of the picture; null when it
     * hardly does, or is turned or can't be cropped here
     * @param {{left: number, top: number, width: number, height: number}} place - See pageBackdrop
     * @param {Object|null} crop - The picture's own crop, which this one is within
     * @param {Object|null} turn - See pictureTurn
     * @returns {{left: number, top: number, right: number, bottom: number}|null}
     */
    pageCrop({ left, top, width, height }, crop, turn) {
        if (turn || !this.cropImage) return null;
        const over = {
            left: Math.max(-left, 0) / width, right: Math.max(left + width - this.page.width, 0) / width,
            top: Math.max(-top, 0) / height, bottom: Math.max(top + height - this.page.height, 0) / height
        };
        if (Math.max(...Object.values(over)) < 0.01 || over.left + over.right >= 1 || over.top + over.bottom >= 1) return null;
        const own = crop || { left: 0, top: 0, right: 0, bottom: 0 };
        const [across, down] = [1 - own.left - own.right, 1 - own.top - own.bottom];
        return { left: own.left + over.left * across, right: own.right + over.right * across,
            top: own.top + over.top * down, bottom: own.bottom + over.bottom * down };
    }

    /**
     * Keep a header's or footer's picture as a background of the page (see chooseBackground) instead of in its text
     * @param {Object} image - The parsed image
     * @param {string} path - Its part name
     * @param {{left: number, top: number, width: number, height: number}} place - See pageBackdrop
     * @param {boolean} faded - Whether Word shows it faded, without which the text over it is hard to read
     */
    keepBackdrop(image, path, place, faded) {
        if (this.inDiscardedCell) return;
        this.backdrops.push({ image, path, place, faded, stored: image.data });
    }

    /**
     * Word's text watermark (Design › Watermark: TASLAK, GİZLİDİR) as a picture for the page's background, as the UDF
     * has none of text. It is drawn on white in its color as faded as Word shows it, turned, and only where it is on the page.
     * @param {Element} shape - The WordArt shape
     * @param {Element} container - The w:pict holding it
     * @returns {Promise<Object|null>} See keepBackdrop; null when it has no text or size, or can't be drawn here
     */
    async drawTextWatermark(shape, container) {
        const path = childElement(shape, 'textpath', VML_NS);
        const text = ((path && path.getAttribute('string')) || '').trim();
        const { width, height, guessed } = vmlShapeSize(shape);
        if (!this.drawText || text === '' || guessed || !(width > 0 && height > 0)) return null;
        const { rotation = 0, flipH = false, flipV = false } = vmlTurn(shape, container).turn || {};
        const box = turnedBox(width, height, rotation);
        const at = vmlPagePosition(shape, { width, height }, this.page);
        const centre = { x: at.left + width / 2, y: at.top + height / 2 };
        const left = Math.max(centre.x - box.width / 2, 0);
        const top = Math.max(centre.y - box.height / 2, 0);
        const place = {
            left, top, width: Math.min(centre.x + box.width / 2, this.page.width) - left,
            height: Math.min(centre.y + box.height / 2, this.page.height) - top
        };
        if (!(place.width > 0 && place.height > 0)) return null;

        const fill = childElement(shape, 'fill', VML_NS);
        const opacity = vmlFixed(fill && fill.getAttribute('opacity'));
        const drawing = {
            text, width, height, rotation, flipH, flipV,
            canvas: { width: place.width, height: place.height },
            centre: { x: centre.x - left, y: centre.y - top },
            font: (vmlStyleValue(path, 'font-family') || '').split(',')[0].replace(/["']/g, '').trim() || DEFAULT_RUN_FORMATTING.fontFamily,
            bold: /^(?:bold|bolder|[6-9]00)$/i.test(vmlStyleValue(path, 'font-weight') || ''),
            italic: /^(?:italic|oblique)$/i.test(vmlStyleValue(path, 'font-style') || ''),
            color: vmlColor((fill && fill.getAttribute('color')) || shape.getAttribute('fillcolor')) || WATERMARK_COLOR,
            opacity: opacity === null ? 1 : Math.min(Math.max(opacity, 0), 1)
        };
        // The headers of a document mostly share one watermark
        const key = `watermark ${JSON.stringify(drawing)}`;
        if (!this.watermarks.has(key)) this.watermarks.set(key, this.drawText(drawing).then(bytes => {
            const picture = new Uint8Array(bytes || []);
            return imageFormat(picture) === 'PNG' ? arrayBufferToBase64(picture) : null;
        }).catch(error => {
            console.warn('Could not draw a text watermark; leaving it out:', error);
            return null;
        }));
        const data = await this.watermarks.get(key);
        if (!data) return null;
        this.imageFormats[key] = 'PNG';
        return { image: { type: 'image', width: place.width, height: place.height, data }, path: key, place, faded: false, stored: data };
    }

    /**
     * The picture that becomes the page's background (<bgImage>): the largest a PNG or JPEG can be written of,
     * faded as Word shows it. The UDF shows it on every page.
     * @param {Array<Object>} backdrops - Those of the header and footer that are written (see keepBackdrop)
     * @param {Array<Object>} firstBackdrops - Those of first pages' own headers
     * @returns {{background: Object|null, lost: boolean, everywhere: boolean}} lost says whether another is
     *   left out, and everywhere whether it is only a first page's
     */
    chooseBackground(backdrops, firstBackdrops) {
        const usable = ({ path, faded }) => this.cropImage ? canvasOutputFormat(this.imageFormats[path]) in CROP_MIME_TYPES
            : !faded && SUPPORTED_IMAGE_FORMATS.includes(this.imageFormats[path]);
        const largest = list => list.filter(usable).reduce((best, other) =>
            best && best.place.width * best.place.height >= other.place.width * other.place.height ? best : other, null);
        const own = largest(backdrops);
        const background = own || largest(firstBackdrops);
        const same = other => background && other.path === background.path && other.faded === background.faded &&
            Object.keys(other.place).every(key => Math.abs(other.place[key] - background.place[key]) < 1);
        return { background, lost: [...backdrops, ...firstBackdrops].some(other => !same(other)), everywhere: Boolean(background) && !own };
    }

    /**
     * The page's background as it is written, once its picture is cropped, turned and faded (see
     * applyTransforms). One that couldn't be faded or converted is left out, and noted.
     * @param {Object|null} background - See chooseBackground
     * @returns {{data: string, left: number, top: number, right: number, bottom: number}|null} The picture in
     *   base64 and the points left free at each side of the page, as shares of the document's own page
     */
    finishBackground(background) {
        if (!background) return null;
        const { image, path, place, faded, stored } = background;
        if ((faded || !SUPPORTED_IMAGE_FORMATS.includes(this.imageFormats[path])) && image.data === stored) {
            if (!this.findings.headersFooters) this.addFinding('headersFooters', '', { kind: 'document' });
            return null;
        }
        const free = (value, side) => Math.min(Math.max(value / this.page[side], 0), 1);
        return {
            data: image.data,
            left: free(place.left, 'width'), right: free(this.page.width - place.left - place.width, 'width'),
            top: free(place.top, 'height'), bottom: free(this.page.height - place.top - place.height, 'height')
        };
    }

    /**
     * Parse a header or footer part like body content, pictures, fields and text boxes included: they
     * resolve through the part's own relationships, and only the pictures it shows are decoded.
     * The UDF's <header> and <footer> hold paragraphs, so a table is written as lines with tab
     * stops at its columns (see tableLines) and a text box's paragraphs follow the one it is anchored
     * in. Fields that show a page count or number would be wrong on every page but one, so they are left out, with
     * the words that only introduce them (see dropPageLabels); the first page number is returned beside the text. A
     * watermark, or picture that is the page's background (see pageBackdrop), isn't in the paragraphs.
     * @param {string} path - The part's name
     * @param {'header'|'footer'} kind - Which part it is: its root is w:hdr or w:ftr
     * @param {boolean} [inBody] - Whether it is written in the body, where a table stays one
     * @returns {Promise<{paragraphs: Array<Object>|null, dropped: boolean, backdrops: Array<Object>, pageFields: boolean,
     *   pageNumber: Object|null}>} paragraphs is
     *   null when the part is missing, unreadable or shows no text or picture; dropped says whether any
     *   content or a table's layout was left out; backdrops are its backgrounds of the page (see keepBackdrop);
     *   pageFields says whether it has page numbers or counts, and pageNumber is its first number in digits, with its formatting
     */
    async parseHeaderFooterPart(path, kind, inBody = false) {
        const file = this.partFile(path);
        if (!file) this.reportDamagedPart(path);
        const root = await this.readPartRoot(file, kind === 'header' ? 'hdr' : 'ftr', { partial: 'start' });
        if (!root) return { paragraphs: null, dropped: false, backdrops: [], pageFields: false, pageNumber: null };
        const relationships = await this.readRelationships(file.name);
        settleBlockRevisions(root);
        await this.prepareDrawings(root, relationships);
        this.addDisplayFieldResults(root.ownerDocument);
        await this.refreshBoundControls(root.ownerDocument);
        // What stands in a field's code, before page fields are taken out (see markInFieldInstruction)
        inFieldInstruction(root);
        // Embedded content from another program (w:altChunk) isn't converted
        const pageFields = dropPageFields(root.ownerDocument);
        let dropped = root.getElementsByTagNameNS(WORD_NS, 'altChunk').length > 0;
        const backdrops = [];

        const watermarkShape = element => Array.from(element.getElementsByTagNameNS(VML_NS, '*'))
            .find(shape => WATERMARK_SHAPE_IDS.test(shape.getAttribute('id') || ''));
        for (const name of PICTURE_ELEMENTS) {
            for (const element of Array.from(root.getElementsByTagNameNS(WORD_NS, name))) {
                const shape = watermarkShape(element);
                if (!shape || element.getElementsByTagNameNS(VML_NS, 'imagedata').length > 0) continue;
                if (this.isInReadBranch(element) && fieldCharCounts(element)) {
                    const drawn = await this.drawTextWatermark(shape, element);
                    if (drawn) backdrops.push(drawn);
                    else dropped = true;
                }
                element.remove();
            }
        }

        // The pictures shown by runs that aren't deleted or moved away (see paragraphRuns), nor hidden,
        // through the part's own relationships: a header's r:embed ids name entries of its
        // _rels/header1.xml.rels, not of the document's. A text box's paragraphs are among them.
        const shownRuns = Array.from(root.getElementsByTagNameNS(WORD_NS, 'p')).filter(para => this.isInReadBranch(para)).flatMap(para => {
            const styleRun = this.paragraphStyle(childElement(para, 'pPr')).run;
            return this.paragraphRuns(para)
                .filter(run => run.namespaceURI === MATH_NS || !this.parseRunFormatting(run, styleRun).hidden);
        });
        // What isn't recognised beside the paragraphs is reported even when nothing is left to write
        const unrecognized = this.unrecognizedBlocks(this.contentChildren(root));
        for (const example of this.unrecognizedExamples(unrecognized)) this.addFinding('unrecognizedContent', example);
        for (const block of unrecognized) block.remove();

        this.partRelationships = relationships;
        this.inHeaderFooter = true;
        this.tablesAsLines = !inBody;
        this.backdrops = backdrops;
        this.pageNumber = null;
        try {
            await this.extractImages(shownRuns, relationships, true);
            const blocks = this.parseBlocks(root, true);
            if (!inBody && blocks.some(block => block.type === 'table' && !blocksShowNothing(this.flattenToParagraphs([block])))) dropped = true;
            const paragraphs = this.headerFooterParagraphs(blocks);
            // A part whose only text is hidden (w:vanish), or whose pictures are all missing, shows nothing
            return { paragraphs: this.flattenToParagraphs(paragraphs).some(paragraph => paragraph.runs.some(showsContent)) ? paragraphs : null, dropped, backdrops,
                pageFields, pageNumber: this.pageNumber };
        } finally {
            this.inHeaderFooter = false;
            this.tablesAsLines = false;
            this.backdrops = null;
            this.partRelationships = null;
        }
    }

    /**
     * The paragraphs a header's or footer's parsed blocks are written as: every paragraph, as in a table
     * cell (see paragraphIsWritten), but one that held only a page number or anchors a text box, and each table as
     * lines (see tableLines). The empty paragraph Word needs after a table that ends the part isn't kept.
     * A part written in the body keeps both (see tablesAsLines).
     * @param {Array<Object>} blocks - Parsed paragraphs and tables
     * @returns {Array<Object>} Paragraphs, and tables where they stay
     */
    headerFooterParagraphs(blocks) {
        const written = blocks.filter((block, i) => {
            if (block.type === 'table') return true;
            if (this.pageNumberParagraphs.has(block)) return false;
            // The text of a text box takes the line of an empty paragraph that only anchors it
            if (blocks[i + 1] && this.textBoxBlocks.has(blocks[i + 1]) && !this.textBoxBlocks.has(block) && !block.numbering &&
                showsNothing(block.runs.filter(item => item.type !== 'image' || item.data))) return false;
            const previous = blocks[i - 1];
            if (this.tablesAsLines && i === blocks.length - 1 && previous && previous.type === 'table' && !block.numbering && showsNothing(block.runs)) return false;
            block.runs = headerFooterItems(block.runs);
            return true;
        });
        // Before a table becomes lines, whose spaces are its own cells'
        this.collapseSpacing(written);
        return written.flatMap(block => {
            if (block.type !== 'table') return [block];
            if (this.tablesAsLines) return this.tableLines(block, this.textWidth);
            for (const paragraph of this.flattenToParagraphs([block])) paragraph.runs = headerFooterItems(paragraph.runs);
            return [block];
        });
    }

    /**
     * Write a table as paragraphs, for a place where the UDF holds no table: a header or footer. Cells side by side share
     * a line, each at its column: a tab leads to a stop at the column's left edge, middle or right edge,
     * by the cell's alignment. A row with text in one cell only, or with a cell whose
     * text can't be set on one line that way (it would run into the next column, is a list
     * item or has tabs of its own), gives its cells' paragraphs one after another, each indented to its column.
     * A cell that continues a merge from the row above, whose text Word hides, and an empty one add
     * nothing. A continuation with no merge above it is an ordinary cell (see verticalMerges).
     * @param {Object} table - The parsed table
     * @param {number} room - The width it stands in, in points
     * @returns {Array<Object>} Parsed paragraphs
     */
    tableLines(table, room) {
        const total = table.columnWidths.reduce((sum, width) => sum + width, 0);
        const { jc, ind } = table.placement || {};
        const free = Math.max(room - total, 0);
        const start = ['right', 'end'].includes(jc) ? free : jc === 'center' ? free / 2
            : ind && ind.type === 'dxa' ? Math.min(Math.max(ind.w / 20, 0), free) : 0;
        const lines = [];
        const merges = verticalMerges(table);
        for (const [i, row] of table.rows.entries()) {
            let column = row.gridBefore || 0;
            const cells = [];
            for (const [j, cell] of row.cells.entries()) {
                const left = Math.min(start + table.columnWidths.slice(0, column).reduce((sum, width) => sum + width, 0), room);
                const right = Math.min(left + table.columnWidths.slice(column, column += cell.colspan).reduce((sum, width) => sum + width, 0), room);
                if (merges[i][j].joinsAbove) continue;
                const paragraphs = this.headerFooterCell(cell, right - left);
                if (paragraphs.some(paragraph => paragraph.runs.some(showsContent))) cells.push({ left, right, paragraphs, vAlign: cell.vAlign });
            }
            const sideBySide = cells.length > 1 ? sharedLines(cells, room) : null;
            append(lines, sideBySide || cells.flatMap(({ left, right, paragraphs }) => paragraphs.map(paragraph => {
                if (left >= 1) {
                    paragraph.leftIndent = (paragraph.leftIndent || 0) + Math.round(left);
                    if (paragraph.tabStops) paragraph.tabStops = paragraph.tabStops.map(stop => ({ ...stop, position: stop.position + left }));
                }
                if (room - right >= 1) paragraph.rightIndent = (paragraph.rightIndent || 0) + Math.round(room - right);
                return paragraph;
            })));
        }
        return lines;
    }

    /**
     * The paragraphs of a header's or footer's table cell, without the empty ones at its ends
     * @param {Object} cell - A parsed cell
     * @param {number} width - Its width in points
     * @returns {Array<Object>}
     */
    headerFooterCell(cell, width) {
        const paragraphs = cell.blocks.flatMap(block => {
            if (block.type === 'table') return this.tableLines(block, width);
            if (this.pageNumberParagraphs.has(block)) return [];
            block.runs = headerFooterItems(block.runs);
            // The cell's fill isn't written: its light text has to stay readable without it
            markBackdrop(block.runs, cell.bgColor);
            return [block];
        });
        const empty = paragraph => paragraph && !paragraph.numbering && nothingLeft(paragraph.runs);
        while (empty(paragraphs[0])) paragraphs.shift();
        while (empty(paragraphs[paragraphs.length - 1])) paragraphs.pop();
        return paragraphs;
    }

    /**
     * Note comments, which are not converted: one occurrence per comment with text in the
     * comments part (word/comments.xml)
     */
    async detectComments() {
        const commentsFile = this.relatedPart('comments', 'word/comments.xml', false);
        const commentsDoc = commentsFile && await this.readXmlDocument(commentsFile);
        if (!commentsDoc) return;
        for (const comment of commentsDoc.getElementsByTagNameNS(WORD_NS, 'comment')) {
            const hasText = Array.from(comment.getElementsByTagNameNS(WORD_NS, 't'))
                .some(t => (t.textContent || '').trim() !== '');
            if (hasText) this.addFinding('comments', '', { kind: 'document' });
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
     * as body pictures are. A missing part is reported at the references to its notes (see parseRun).
     * @param {'footnote'|'endnote'} type - The note element's local name
     * @returns {Promise<Object<string, string>>}
     */
    async parseNotes(type) {
        const notes = {};
        const notesFile = this.relatedPart(`${type}s`, `word/${type}s.xml`, false);
        const notesDoc = notesFile && await this.readXmlDocument(notesFile);
        if (!notesDoc) return notes;

        try {
            settleBlockRevisions(notesDoc);
            this.addDisplayFieldResults(notesDoc);
            await this.refreshBoundControls(notesDoc);
            // The notes' links and pictures resolve through the notes part's own relationships. Notes
            // whose relationships can't be read are still converted; their links go unreported and
            // their pictures are missingImage.
            const relationships = await this.readRelationships(notesFile.name);
            await this.prepareDrawings(notesDoc, relationships);

            for (const note of notesDoc.getElementsByTagNameNS(WORD_NS, type)) {
                const id = note.getAttribute('w:id');
                if (isSeparatorNote(note)) continue;

                const findings = [];
                // Prune the note's own XML before both passes. Removing the whole row also
                // keeps its text out of the plain-text fallback and finding examples.
                for (const row of Array.from(note.getElementsByTagNameNS(WORD_NS, 'tr'))) {
                    if (!note.contains(row) || !tableRowDeleted(childElement(row, 'trPr'))) continue;
                    row.remove();
                    findings.push(['trackedChanges', '']);
                }
                for (const row of note.getElementsByTagNameNS(WORD_NS, 'tr')) {
                    findings.push(...(REMOVED_CELLS.get(row) || []).map(() => ['trackedChanges', '']));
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
                for (const { items } of paragraphs) {
                    findings.push(...settleSight(items, '#FFFFFF', this.onPictures).map(code => [code, '']));
                }
                // The layout is lost only where the paragraphs are written: an empty note's placeholder has its own
                if (noteShows(notes[id], paragraphs)) findings.push(...layoutFindings);
                findings.push(...pictures.findings);
                await this.transformPictures(pictures.transforms, (code, example) => findings.push([code, example]));
                // A note's text is written after the document's, as wide as its lines
                for (const { items, layout } of paragraphs) {
                    this.fitParagraph(layout, items, this.textWidth, LEAST_LINE, () => findings.push(['shrunkImages', shortExample(paragraphText({ runs: items }))]));
                }
            }
            this.assignNoteMarkers(type);
        } catch (error) {
            rethrowFatal(error);
            console.warn(`Could not parse ${type}s:`, error);
            this.reportDamagedPart(notesFile.name);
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
     * The table style run properties for a paragraph of a footnote or endnote: those of its cell in the
     * innermost table holding it in the note (see noteCellFormat), {} outside one or in a text box
     * @param {Element} para - The w:p element
     * @param {Element} note - The w:footnote or w:endnote element holding it
     * @returns {Object}
     */
    noteTableRun(para, note) {
        const format = this.noteCellFormat(para, note);
        return format ? format.run : {};
    }

    /**
     * The table style formatting of the cell a paragraph of a footnote or endnote is in (see tableCellFormats)
     * @param {Element} para - The w:p element, or a w:tc
     * @param {Element} note - The w:footnote or w:endnote element holding it
     * @returns {Object|null} null outside a table (see noteTable)
     */
    noteCellFormat(para, note) {
        const table = this.noteTable(para, note);
        if (!table) return null;
        if (!this.noteCellFormats.has(table)) {
            const formats = new Map();
            this.noteCellFormats.set(table, formats);
            const elements = this.contentChildren(table).filter(tr => tr.localName === 'tr').map(tr => this.contentChildren(tr).filter(tc => tc.localName === 'tc'));
            const rows = elements.map(cells => ({ cells: cells.map(tc => {
                const gridSpan = childElement(childElement(tc, 'tcPr') || tc, 'gridSpan');
                return { colspan: Math.min(Math.max(1, (gridSpan && parseInt(gridSpan.getAttribute('w:val'), 10)) || 1), MAX_TABLE_COLUMNS) };
            }) }));
            this.tableCellFormats(childElement(table, 'tblPr'), { rows }).forEach((row, i) => row.forEach((format, j) => formats.set(elements[i][j], format)));
        }
        const formats = this.noteCellFormats.get(table);
        for (let el = para; el && el !== table; el = el.parentElement) if (formats.has(el)) return formats.get(el);
        return null;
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
     * keeps no space, and contextual spacing, borders and shading are not applied. A list item's
     * indents and tab stops are settled with its marker (see assignNoteMarkers).
     * @param {Element|null} pPr - The paragraph's w:pPr
     * @param {Object} style - Its paragraph style (see paragraphStyle)
     * @param {Object} table - Its table's paragraph properties (see noteTableParagraph)
     * @param {?Object} list - The list it is an item of (see listItem)
     * @param {Object} styleRun - The run properties its runs start from, for its list marker
     * @returns {{layout: Object, lineHeight: ?Object, lostTabStops: boolean, marginIndents: boolean, rightToLeft: boolean}} layout as
     *   buildParagraphElement reads it; lineHeight an exact or at-least line height (see fixedLineHeight),
     *   lostTabStops for a stop the conversion loses (see hasLostTabStops) and marginIndents for an
     *   indent brought back from the page margin (see clampMarginIndents), as the body reports them, and
     *   rightToLeft for a right-to-left paragraph
     */
    noteParagraphLayout(para, style, table, list, styleRun) {
        const pPr = childElement(para, 'pPr');
        const layers = this.paragraphLayers(table, style, list, this.readParagraphProperties(pPr));
        const merged = layParagraphLayers(layers);
        const rightToLeft = this.mirrorRightToLeft(merged);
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
        const stands = { ...givenIndents(layout), alignment: layout.alignment, framePlace: merged.framePlace };
        const inMargin = this.clampMarginIndents(layout);
        this.hangingIndent(layout);
        return {
            layout,
            stands,
            place: list && { layout: this.textMarkerLayout(layers), run: this.markerRun(pPr || para, styleRun, list.definition), definition: list.definition },
            lineHeight: merged.line > 0 && FIXED_LINE_RULES.includes(merged.lineRule) ? { line: merged.line, lineRule: merged.lineRule } : null,
            lostTabStops: this.hasLostTabStops(tabOperations),
            marginIndents: inMargin,
            rightToLeft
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
     *   (paragraphShading, see shadingShows), for each content control showing its placeholder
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
        // Those joined only over a field's code, which isn't reported (see markInFieldInstruction)
        const quietJoins = new Set();
        // The text each paragraph shows, for the examples of its text boxes and tables
        const paragraphTexts = new Map();
        // The text boxes anchored in the runs, in document order
        const textBoxes = [];
        // The pictures shown runs show: not in a text box below the run, and decoded (see parseNotes)
        const shownPictures = new Set();
        for (const example of this.noteUnrecognized(note)) findings.push(['unrecognizedContent', example]);
        for (const altChunk of note.getElementsByTagNameNS(WORD_NS, 'altChunk')) {
            if (this.isInReadBranch(altChunk) && !isDeletedRun(altChunk, note)) findings.push(['embeddedContent', embeddedChunkName(altChunk, relationships)]);
        }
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
                if (fields.equations.has(element)) findings.push(['equations', fields.equations.get(element)]);
                if (fields.empty.has(element)) findings.push(['emptyFields', fields.empty.get(element)]);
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
                    if (inFieldInstruction(run)) return;
                    // Its hidden runs add their text to hidden
                    const edges = {};
                    const pieces = this.equationPieces(run, style.run, hidden, [], edges);
                    const math = pieces.map(piece => piece.text).join('').replaceAll('\n', ' ');
                    if (math.trim() !== '') {
                        text += mathJoint(text.slice(-1), math[0], false, edges.starts) + math;
                        const formatting = this.parseRunFormatting(run, style.run);
                        findings.push(['equations', shortExample(math)]);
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
                const children = readChildren(run);
                for (const child of children) {
                    if (child.namespaceURI !== WORD_NS || inFieldInstruction(child)) continue;
                    if (child.localName === 'fldChar') meetField(child);
                    const example = child.localName === 'ruby' ? this.phoneticGuideExample(child, style.run) : null;
                    if (example !== null) findings.push(['phoneticGuides', example]);
                }
                // Its text boxes' paragraphs are read on their own, as the note's paragraphs
                textBoxes.push(...this.findTextBoxes(run));
                if (formatting.hidden) {
                    const { readable, text: hiddenText } = hiddenRunContent(run);
                    if (readable) hidden.found = true;
                    hidden.text += hiddenText;
                    // A phonetic guide's base text runs show or hide by their own formatting
                    for (const child of children) {
                        if (child.localName === 'ruby' && !inFieldInstruction(child)) readRubyBase(child);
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
                for (const child of children) {
                    // Content in a field's instruction isn't shown, as in the body (see parseRun)
                    if (inFieldInstruction(child)) continue;
                    if (isExtendedSymbol(child)) add(extendedSymbolText(child));
                    if (child.namespaceURI !== WORD_NS) continue;
                    if (child.localName === 'ruby') {
                        // A phonetic guide's text is read from its base text's own runs
                        readRubyBase(child);
                    } else if (child.localName === 't' && isSymbolFont(formatting.fontFamily)) {
                        // Text typed in a symbol font, as in the body (see parseRun)
                        const typed = symbolFontText(wordText(child), formatting);
                        add(typed.text);
                        for (const example of typed.examples) findings.push(['symbols', example]);
                    } else if (child.localName === 't') {
                        add(wordText(child));
                    } else if (child.localName === 'sym') {
                        const symbol = symbolText(child, formatting.fontFamily);
                        add(symbol.text);
                        findings.push(['symbols', symbol.example]);
                    } else if (NOTE_WHITESPACE_ELEMENTS.includes(child.localName)) {
                        add(' ');
                    } else if (child.localName === 'fldChar') {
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
            if (hidden.found) {
                this.unseenWords.read([{ text: hidden.text, isSeen: false }]);
                findings.push(['hiddenText', '']);
            }
            for (const { sdt, text: shown } of this.placeholderTexts(para)) {
                if (!placeholders.has(sdt)) placeholders.set(sdt, []);
                placeholders.get(sdt).push(shown);
            }
            for (const element of this.simpleFields(para)) meetField(element);
            for (const example of this.refreshedIn(para)) findings.push(['boundControls', example]);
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
            if (this.shadingShows(this.paragraphShading(style.paragraph, own), this.noteFillAround(para, note))) {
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
                if ((from === null || quietJoins.has(para)) && markInFieldInstruction(para)) quietJoins.add(next);
                continue;
            }
            if (from !== null && !quietJoins.has(para) && (ownText || !removed)) findings.push(['joinedParagraphs', shortExample(text.slice(from).trim())]);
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
     * (w:footnoteRef, w:endnoteRef) at the start of the note goes into the first paragraph's mark, and
     * leading spaces after it are dropped; a tab after it stays so hanging layouts align to their stop.
     * Anywhere else the mark is a noteMark item, the note's number where Word draws it.
     * A page break is a line break (see breakNotePages), and nested note references are left out. A run whose size nothing sets is
     * NOTE_FONT_SIZE points.
     * Pictures are embedded as in the body, through the notes part's relationships (see
     * embedPicture), and what they report goes into pictures (see pictureFinding and
     * queueTransform), and the layout the conversion loses or approximates (lineSpacing, tabStops, marginIndents, rightToLeft) into layoutFindings,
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
     * @returns {Array<{items: Array<Object>, layout: Object, mark?: Object, numbering?: Object, place?: Object}>} One per
     *   written paragraph, in document order; a list item's with its numbering and what its marker
     *   needs (see listItem and listPlaces), for assignNoteMarkers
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
        // Words cut off by their line or the edge of the page
        const hideItems = items => {
            for (const item of items) UNSEEN_ITEMS.add(item);
            layoutFindings.push(['clippedText', '']);
        };
        // The paragraphs in each text box and table cell of a fixed height
        const rooms = new Map();
        // The paragraph written last
        let last = null;
        try {
            for (const para of this.noteParagraphElements(note)) {
                this.tableRun = this.noteTableRun(para, note);
                const pPr = childElement(para, 'pPr');
                const style = this.paragraphStyle(pPr);
                // The fallback size is for a run nothing sizes: a table style's size comes first
                const sized = 'fontSize' in this.styles.defaults.run || 'fontSize' in this.tableRun;
                const paragraphRun = sized ? style.run : { fontSize: NOTE_FONT_SIZE, ...style.run };
                const parsed = this.paragraphRuns(para).flatMap(run => this.parseRun(run, paragraphRun));
                separateEquations(parsed);
                settleRaisedText(parsed);
                const backdrop = this.paragraphShading(style.paragraph, this.readParagraphProperties(pPr),
                    this.noteTableParagraph(para, note)) || this.noteFillAround(para, note) || this.boxFillAround(para, note);
                markBackdrop(parsed, backdrop);
                const behind = backdrop === '' ? this.noteBoxColors(para, note, parsed) : [];
                settleBackdrop(parsed, behind);
                // A paragraph Word's Accept All removes (see parseParagraphBlocks) is left out, and
                // what was joined to it goes on to the paragraph after it
                const removed = removedByAccept(para, parsed.filter(item => item.type !== 'noteMark'));
                const own = removed ? [] : breakNotePages(parsed).filter(item => NOTE_RUN_TYPES.includes(item.type));
                const before = carried.get(para);
                const items = [...(before ? before.items : []), ...own];
                const list = this.listItem(pPr, style);
                const resolved = this.noteParagraphLayout(para, style, this.noteTableParagraph(para, note), list, paragraphRun);
                resolved.numbering = list && list.numbering;
                const display = !list && this.displayEquationAlignment(this.paragraphRuns(para), style.run);
                if (display) resolved.layout.alignment = display;
                if (list) {
                    if (this.paragraphMarkHidden(para) && !own.some(showsContent) && !this.nextBlockParagraph(para)) resolved.place.run.hidden = true;
                    markBackdrop([resolved.place.run.item], backdrop);
                    settleBackdrop([resolved.place.run.item], behind);
                }
                // A note paragraph in a table or text box isn't as wide as the text (see placePositionalTabs)
                resolved.measurable = !this.noteTable(para, note) && !this.isInTextBox(para, note);
                resolved.away = this.standsOffPage(resolved.stands, items, para, false);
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
                const { lineHeight, lostTabStops, marginIndents, rightToLeft, measurable, numbering, place, away } = shape;
                const example = () => shortExample(paragraphText({ runs: items }));
                if (lineHeight) {
                    const { spacing, changed } = fixedLineHeight(lineHeight, items, { fontSize: NOTE_FONT_SIZE }, Boolean(numbering));
                    layout.lineSpacing = spacing;
                    if (changed) layoutFindings.push(['lineSpacing', example()]);
                    if (cutsWords(lineHeight, items)) hideItems(items);
                    else if (cutsPicture(lineHeight, items, this.floatingImages)) layoutFindings.push(['clippedText', '']);
                }
                if (away) hideItems(items);
                // A paragraph holding a positional tab reports its stops once they are settled, below
                const positional = items.some(item => item.type === 'tab' && item.positional);
                if (positional) positionalParagraphs.push({ items, layout, lostTabStops, measurable });
                else if (lostTabStops) layoutFindings.push(['tabStops', example()]);
                if (marginIndents && showsLines(items, { ...layout, numbering })) layoutFindings.push(['marginIndents', example()]);
                if (rightToLeft && example()) layoutFindings.push(['rightToLeft', example()]);
                if (items.some(isDrawnTab)) layoutFindings.push(['underlinedTabs', example()]);
                // Between two paragraphs of the note the larger space counts, as in the body (see collapseSpacing)
                const above = this.htmlAutoSpacing && last && this.nextBlockParagraph(last.para) === para ? last.layout.spaceAfter : 0;
                if (above && layout.spaceBefore) layout.spaceBefore = spaceOver(layout.spaceBefore, above);
                last = { para, layout };
                paragraphs.push(numbering ? { items, layout, numbering, place } : { items, layout });
                const holder = this.noteRoomAround(para, note);
                if (holder) rooms.set(holder, [...(rooms.get(holder) || []), { type: 'paragraph', ...layout, runs: items }]);
            }
        } finally {
            this.parsingNote = parsingNote;
            this.tableRun = tableRun;
            this.partRelationships = partRelationships;
            this.notePictures = notePictures;
        }

        for (const [holder, blocks] of rooms) {
            const cutsLines = holder.localName === 'tc';
            const room = cutsLines ? { width: this.textWidth, height: this.rowHeight(childElement(holder.parentElement, 'trPr')) } : this.textBoxRoom(holder);
            if (room && this.hidesLines({ room, blocks, cutsLines }, this.tabInterval)) hideItems(blocks.flatMap(({ runs }) => runs));
        }

        const mark = paragraphs.length > 0 ? takeLeadingMark(paragraphs[0].items) : null;
        if (mark) paragraphs[0].mark = mark;

        // Positional tabs, placed as in the body (see settlePositionalTabs)
        for (const { items, layout, lostTabStops, measurable } of positionalParagraphs) {
            const result = this.placePositionalTabs(items, layout, measurable);
            const example = shortExample(paragraphText({ runs: items }));
            if (result && result.placed ? result.lostLeader : lostTabStops) layoutFindings.push(['tabStops', example]);
            if (result && !result.placed) layoutFindings.push(['positionalTabs', example]);
        }
        // A list item's is settled with its marker (see assignNoteMarkers)
        for (const { items, layout, numbering, mark: number } of paragraphs) {
            if (numbering) delete layout.cutHang;
            else this.settleLabelStop(layout, number ? [number, ...items] : items);
        }
        return paragraphs;
    }

    /**
     * How the automatic reference marks of a section's footnotes or endnotes are numbered: the number
     * format (w:footnotePr/w:numFmt or w:endnotePr/w:numFmt), the first number (w:numStart) and
     * where the numbers start again (w:numRestart), each read from the section's w:sectPr, then from the settings part. Word's default format is
     * decimal for footnotes and lower-case Roman numerals for endnotes; a format the generator
     * can't write is decimal, and named in unsupported. The default start is 1, and so is a
     * malformed, non-positive or implausibly large (over MAX_NOTE_START) one.
     * @param {'footnote'|'endnote'} kind - The kind of note
     * @param {?Element} sectPr - The section's w:sectPr
     * @param {?Element} settings - The settings part's root (see settingsRoot)
     * @returns {{format: string, start: number, unsupported: ?string, eachSection: boolean, eachPage: boolean, ownStart: boolean}}
     *   format is a NOTE_FORMATS value; unsupported is the document's format when it isn't one, else
     *   null; ownStart: the section itself gives its first number
     */
    parseNoteNumbering(kind, sectPr, settings) {
        const value = (parent, name) => {
            const notePr = parent && childElement(parent, `${kind}Pr`);
            // Word wraps a custom number format in mc:AlternateContent, as a list level's (see levelContent)
            const property = notePr && levelContent(notePr).find(child => child.namespaceURI === WORD_NS && child.localName === name);
            return property && property.hasAttribute('w:val') ? property.getAttribute('w:val') : null;
        };

        const read = name => value(sectPr, name) ?? value(settings, name);

        const format = read('numFmt');
        const supported = format === null || NOTE_FORMATS.includes(format);
        const startText = (read('numStart') || '').trim();
        const start = /^\d+$/.test(startText) ? Number(startText) : 1;
        return {
            format: format === null ? DEFAULT_NOTE_FORMATS[kind] : supported ? format : 'decimal',
            start: start >= 1 && start <= MAX_NOTE_START ? start : 1,
            unsupported: supported ? null : format,
            eachSection: read('numRestart') === 'eachSect',
            eachPage: read('numRestart') === 'eachPage',
            ownStart: value(sectPr, 'numStart') !== null
        };
    }

    /**
     * How the notes referred to in the section being parsed are numbered (see parseNoteNumbering)
     * @param {'footnote'|'endnote'} kind - The kind of note
     * @returns {?Object} null before the body is parsed
     */
    sectionNoteNumbering(kind) {
        const section = this.noteSection;
        if (!section) return this.noteNumbering[kind];
        if (!section[kind]) section[kind] = this.parseNoteNumbering(kind, section.sectPr, this.noteSettings);
        return section[kind];
    }

    /**
     * Report, once, that Word may show other footnote numbers than the ones written (noteRestarts):
     * numbers that start again on each page, which only a page layout can tell, from the second such footnote
     * on; or a later section that names a first number while its numbering goes on from the section before
     * @param {?Object} numbering - The numbering of the automatic footnote met (see sectionNoteNumbering)
     */
    meetFootnoteNumber(numbering) {
        if (!numbering || !this.noteSection || this.noteRestartsReported) return;
        const { index } = this.noteSection;
        const met = this.footnotesMet;
        const later = met.count > 0 && index !== met.section;
        if ((met.count > 0 && numbering.eachPage) || (later && numbering.ownStart && !numbering.eachSection)) {
            this.noteRestartsReported = true;
            this.addFinding('noteRestarts', '', { kind: 'document' });
        }
        met.count++;
        met.section = index;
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
     * this.numbering[numId][ilvl], as parseLevel reads them.
     * A list whose abstract numbering has no w:lvl of its own but a w:numStyleLink takes its levels
     * from the list style it names (see listStyleLevels). A link that can't be resolved leaves the
     * list without levels, so its paragraphs are reported as listMarkers.
     * A numbering part that can't be read, or only in part, sets this.numberingUnreadable: a list missing from
     * this.numbering may then exist, so its paragraphs are still written as lists (see parseParagraph).
     */
    async parseNumbering() {
        const numberingFile = this.relatedPart('numbering', 'word/numbering.xml');
        if (!numberingFile) return;

        // Lists number on from each other, so a part that breaks off isn't read in part
        const root = await this.readPartRoot(numberingFile, 'numbering', { partial: 'none' });
        this.numberingUnreadable = this.damagedParts.has(numberingFile.name);
        if (!root) return;
        try {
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

                // A level override replaces the abstract level's look, defaults included, but not how
                // it counts: Word ignores w:start and w:lvlRestart in it (MS-OI29500, 17.9.25 note b and
                // 17.9.10 note b). A start override (Word's Restart at or Set Numbering Value)
                // restarts the count at its value (see countListItem).
                const restarts = new Set();
                for (const override of childElements(num, 'lvlOverride')) {
                    const ilvl = override.getAttribute('w:ilvl') || '0';
                    const lvl = childElement(override, 'lvl');
                    if (lvl) {
                        const { start, restart } = levels[ilvl] || this.parseLevel(lvl);
                        levels[ilvl] = { ...this.parseLevel(lvl), start, restart };
                    }
                    const start = integerValue(childElement(override, 'startOverride'));
                    if (start === null) continue;
                    if (levels[ilvl]) levels[ilvl] = { ...levels[ilvl], start: listNumberInRange(start) };
                    restarts.add(Number(ilvl));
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
        const root = await this.readPartRoot(this.relatedPart('styles', 'word/styles.xml'), 'styles');
        if (!root) return listStyles;
        for (const style of childElements(root, 'style')) {
            const id = style.getAttribute('w:styleId');
            if (style.getAttribute('w:type') !== 'numbering' || !id || listStyles.has(id)) continue;
            const { numId } = this.readNumberingProperties(childElement(style, 'pPr'));
            if (numId !== undefined) listStyles.set(id, numId);
        }
        return listStyles;
    }

    /**
     * Page setup from a section's w:sectPr: margins and header/footer offsets in points, and the
     * orientation. A margin or offset it doesn't set, or that isn't a valid number, is the one Word
     * and LibreOffice give such a document (see MISSING_MARGIN); 0 stays 0.
     * @param {Element|null} [sectPr] - The section the page setup is taken from (see findMainSection)
     * @returns {Promise<{leftMargin: number, rightMargin: number, topMargin: number,
     *   bottomMargin: number, headerOffset: number, footerOffset: number, landscape?: boolean}>}
     */
    async parsePageSetup(sectPr = null) {
        const pageSetup = {
            topMargin: MISSING_MARGIN, bottomMargin: MISSING_MARGIN, leftMargin: MISSING_MARGIN, rightMargin: MISSING_MARGIN,
            headerOffset: MISSING_OFFSET, footerOffset: MISSING_OFFSET
        };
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
                pageSetup[side] += gutter;
            }
        }

        const pgSz = childElement(sectPr, 'pgSz');
        if (pgSz) pageSetup.landscape = this.isLandscape(pgSz);

        return pageSetup;
    }

    /**
     * Whether the document lays its pages out in a way the UDF's single <pageFormat> can't
     * (pageLayout): a body section aligns its text vertically on the page (see pageTextMoved), or
     * the settings part turns on mirror margins (w:mirrorMargins), which swap the left and right
     * margins on even pages, and the written page setup's left margin (with its gutter, see
     * parsePageSetup) differs from its right one, to the twip. Mirror margins with equal margins
     * change nothing. So does a section whose text is turned (see pageTextTurned) or set on a grid of
     * lines much further apart than its own (see onLineGrid).
     * @param {Object} pageSetup - The written page setup (see parsePageSetup)
     * @returns {Promise<boolean>}
     */
    async pageLayoutLost(pageSetup) {
        if (this.bodySections().some(sectPr => sectPr && (pageTextMoved(sectPr) || pageTextTurned(sectPr) || this.onLineGrid(sectPr)))) return true;
        const { leftMargin, rightMargin } = pageSetup;
        if (Math.round(leftMargin * 20) === Math.round(rightMargin * 20)) return false;
        const settings = await this.settingsRoot();
        const mirrorMargins = settings && childElement(settings, 'mirrorMargins');
        return Boolean(mirrorMargins) && this.isOn(mirrorMargins);
    }

    /**
     * Whether a section's lines stand on a grid (w:docGrid with a type) whose lines are clearly further apart than
     * those of the document's normal text, which Word then spaces by the grid. The line pitch Word writes
     * without a type does nothing.
     * @param {Element} sectPr - The section's w:sectPr
     * @returns {boolean}
     */
    onLineGrid(sectPr) {
        const grid = childElement(sectPr, 'docGrid');
        if (!grid || !LINE_GRIDS.includes(grid.getAttribute('w:type'))) return false;
        const pitch = Number(grid.getAttribute('w:linePitch')) / 20;
        const { fontSize } = { ...DEFAULT_RUN_FORMATTING, ...this.styles.defaults.run, ...this.paragraphStyle(null).run };
        return pitch > fontSize * SINGLE_LINE_HEIGHT * WIDE_GRID;
    }

    /**
     * Whether the document shows a page color or a picture behind every page on screen (see hasPageColor): only with the
     * setting Word turns on for it (w:displayBackgroundShape)
     * @returns {Promise<boolean>}
     */
    async showsPageColor() {
        if (!hasPageColor(this.document.documentElement)) return false;
        const settings = await this.settingsRoot();
        const shown = settings && childElement(settings, 'displayBackgroundShape');
        return Boolean(shown) && this.isOn(shown);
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
     * The compatibility options the settings part turns on: the elements of its w:compat, such as
     * w:doNotUseHTMLParagraphAutoSpacing, by name, and Word's later ones, its w:compatSetting elements, by w:name
     * @returns {Promise<Set<string>>}
     */
    async readCompatibility() {
        const settings = await this.settingsRoot();
        const compat = settings && childElement(settings, 'compat');
        const options = new Set();
        for (const option of compat ? childElements(compat) : []) {
            if (option.localName !== 'compatSetting') {
                if (this.isOn(option)) options.add(option.localName);
            } else if (option.getAttribute('w:uri') === WORD_COMPATIBILITY_URI && this.isOn(option, 'w:val', false)) {
                options.add(option.getAttribute('w:name'));
            }
        }
        return options;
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
     * @returns {Promise<Element|null>} null without a settings part, or for one that can't be read
     */
    async settingsRoot() {
        return this.readPartRoot(this.relatedPart('settings', 'word/settings.xml'), 'settings');
    }

    /**
     * Convert an OOXML length to points: a number of twips (twentieths of a point),
     * or a universal measure with a unit such as "2.5cm"
     * @param {string|null} value - The attribute value
     * @returns {number|null} Points, or null for a missing or malformed value
     */
    measureToPoints(value) {
        const match = /^\s*([+-]?(?:\d+\.?\d*|\.\d+))(mm|cm|in|pt|pc|pi)?\s*$/.exec(value || '');
        if (!match) return null;
        const number = Number(match[1]);
        return match[2] ? number * POINTS_PER_UNIT[match[2]] : number / 20;
    }

    /**
     * Convert an OOXML length to twips (see measureToPoints)
     * @param {string|null} value - The attribute value
     * @returns {number|null} Twips, a fraction of one included only as the value gives it; null for a
     *   missing or malformed value
     */
    measureToTwips(value) {
        const points = this.measureToPoints(value);
        // Without the noise of the division: 1134 twips stay 1134
        return points === null ? null : Math.round(points * 20 * 1000) / 1000;
    }

    /**
     * Convert a size in half-points (w:sz, w:position) to points: a plain number counts
     * half-points, and one with a unit such as "14pt" is a length
     * @param {string|null} value - The attribute value
     * @returns {number|null} Points, or null for a missing or malformed value
     */
    halfPointsToPoints(value) {
        const points = this.measureToPoints(value);
        return points === null || /[a-z]/.test(value) ? points : points * 10;
    }

    /**
     * Read a numbering level: what its marker shows, how it counts, and how its marker and paragraphs look
     * @param {Element} lvl - The w:lvl element
     * @returns {{format: string, lvlText: string, start: number, restart?: number, pattern?: string,
     *   bullet?: string, picture?: boolean, legal?: boolean, suffix: string, justify: ?string, run: Object,
     *   layout: {indents: Object, tabs: Array<Object>}}} format is decimal without a w:numFmt, start 0
     *   without a w:start (ECMA-376 Part 1, 17.9.25) and restart the w:lvlRestart value. pattern is a custom
     *   format's w:format. A bullet level (numFmt bullet) also has bullet, the character
     *   its level text draws (see bulletCharacter), and picture, true for a picture bullet
     *   (w:lvlPicBulletId). legal: w:isLgl, all its numbers are decimal. suffix is what follows the
     *   marker (w:suff: tab, space or nothing), justify its w:lvlJc, run the marker's run
     *   properties and layout the level's indents and tab stops.
     */
    parseLevel(lvl) {
        const content = levelContent(lvl).filter(child => child.namespaceURI === WORD_NS);
        const property = name => content.find(child => child.localName === name) || null;
        const value = name => {
            const element = property(name);
            return element && element.hasAttribute('w:val') ? element.getAttribute('w:val') : null;
        };
        const level = {
            format: value('numFmt') || 'decimal',
            lvlText: value('lvlText') || '',
            start: listNumberInRange(integerValue(property('start')) ?? 0),
            suffix: value('suff') || 'tab',
            justify: value('lvlJc'),
            // The paragraph style whose paragraphs are at this level (see listItem)
            style: value('pStyle'),
            run: this.readRunProperties(property('rPr')),
            runStyle: (property('rPr') && childElement(property('rPr'), 'rStyle') || { getAttribute: () => null }).getAttribute('w:val'),
            layout: levelLayout(this.readParagraphProperties(property('pPr')))
        };
        if (level.format === 'custom') level.pattern = property('numFmt').getAttribute('w:format') || '';
        if (level.format === 'bullet') {
            // The level's font: w:ascii, else w:hAnsi
            const rFonts = property('rPr') && childElement(property('rPr'), 'rFonts');
            const font = rFonts ? rFonts.getAttribute('w:ascii') || rFonts.getAttribute('w:hAnsi') || '' : '';
            level.bullet = bulletCharacter(level.lvlText, font);
            if (property('lvlPicBulletId')) level.picture = true;
        }
        if (property('isLgl') && this.isOn(property('isLgl'))) level.legal = true;
        const restart = integerValue(property('lvlRestart'));
        if (restart !== null) level.restart = restart;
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
            loaded: false,
            // Whether it was damaged, so only its whole styles were read
            damaged: false
        };
    }

    /**
     * Read the theme part's (word/theme/theme1.xml) major and minor Latin typefaces
     * (a:fontScheme a:majorFont / a:minorFont a:latin@typeface), which a w:rFonts
     * w:asciiTheme names, their complex-script ones (a:cs, else the a:font for Arabic or Hebrew), which
     * w:cstheme names, and its colors (see readThemeColors). Without a theme part, or with one that can't
     * be read, all stay unset, and an attribute that names them is ignored (see readRunProperties).
     */
    async parseTheme() {
        const root = await this.readPartRoot(this.relatedPart('theme', 'word/theme/theme1.xml'), 'theme', { namespace: DRAWING_NS });
        const themeElements = root && childElement(root, 'themeElements', DRAWING_NS);
        const fontScheme = themeElements && childElement(themeElements, 'fontScheme', DRAWING_NS);
        for (const slot of ['major', 'minor']) {
            const font = fontScheme && childElement(fontScheme, `${slot}Font`, DRAWING_NS);
            const latin = font && childElement(font, 'latin', DRAWING_NS);
            const typeface = latin && (latin.getAttribute('typeface') || '').trim();
            this.themeFonts[slot] = typeface || null;
            const complex = font && [childElement(font, 'cs', DRAWING_NS),
                ...Array.from(font.children).filter(el => ['Arab', 'Hebr'].includes(el.getAttribute('script')))]
                .map(el => el && (el.getAttribute('typeface') || '').trim()).find(Boolean);
            this.themeFonts[`${slot}Cs`] = complex || null;
        }
        this.themeColors = await this.readThemeColors(themeElements && childElement(themeElements, 'clrScheme', DRAWING_NS));
    }

    /**
     * The theme's colors by the names a w:themeColor or w:themeFill and an a:schemeClr give them.
     * text1, background1 and the like (tx1, bg1 in DrawingML) name the color the settings part maps
     * them to (w:clrSchemeMapping), by default the dark one for text and the light one for backgrounds.
     * @param {Element|null} clrScheme - The theme's a:clrScheme
     * @returns {Promise<Object<string, string>>} 6 hex digits by name
     */
    async readThemeColors(clrScheme) {
        const colors = {};
        for (const el of clrScheme ? clrScheme.children : []) {
            const own = childElement(el, 'srgbClr', DRAWING_NS);
            const system = childElement(el, 'sysClr', DRAWING_NS);
            const hex = own ? own.getAttribute('val') : system ? system.getAttribute('lastClr') : '';
            if (/^[0-9A-Fa-f]{6}$/.test(hex || '')) colors[el.localName] = hex.toUpperCase();
        }
        if (Object.keys(colors).length === 0) return colors;

        const names = { dark1: 'dk1', light1: 'lt1', dark2: 'dk2', light2: 'lt2', hyperlink: 'hlink', followedHyperlink: 'folHlink' };
        const mapped = { t1: 'dark1', bg1: 'light1', t2: 'dark2', bg2: 'light2' };
        const settings = await this.settingsRoot().catch(rethrowFatal);
        const mapping = settings && childElement(settings, 'clrSchemeMapping');
        const nameOf = key => (mapping && mapping.getAttribute(`w:${key}`)) || mapped[key];
        const colorOf = name => colors[names[name] || name];
        const byName = { ...colors };
        for (const name of Object.keys(names)) byName[name] = colorOf(name);
        for (const [key, ...aliases] of [['t1', 'text1', 'tx1'], ['bg1', 'background1'], ['t2', 'text2', 'tx2'], ['bg2', 'background2']]) {
            for (const alias of [key, ...aliases]) byName[alias] = colorOf(nameOf(key));
        }
        return byName;
    }

    /**
     * Settle the theme colors of a parsed WordprocessingML part: a color or fill
     * with no value of its own, or "auto", but a theme color (w:themeColor, w:themeFill) gets that
     * color, with its tint or shade. Word writes the color itself beside the theme color, and then
     * that one is used. Text in the theme's text color stays automatic, so it stays readable on a dark fill.
     * @param {Document} doc - The parsed part, which is changed
     * @param {string} xml - Its text
     */
    settleThemeColors(doc, xml) {
        if (!/:theme(?:Color|Fill)\s*=/.test(xml) || Object.keys(this.themeColors).length === 0) return;
        const settle = (element, attribute, prefix) => {
            const name = element.getAttribute(`w:${prefix}`);
            const own = (element.getAttribute(attribute) || '').trim();
            if (!name || (own !== '' && own !== 'auto')) return;
            const [tint, shade] = ['Tint', 'Shade'].map(kind =>
                parseInt(element.getAttribute(`w:theme${prefix === 'themeFill' ? 'Fill' : ''}${kind}`) || '', 16));
            const plain = !Number.isFinite(tint) && !Number.isFinite(shade);
            const color = this.themeColors[name];
            if (!color || (element.localName === 'color' && plain && ['text1', 'dark1'].includes(name))) return;
            // Word ignores the shade beside a tint (MS-OI29500, 17.3.2.6)
            element.setAttributeNS(WORD_NS, attribute, Number.isFinite(tint) ? withLuminance(color, tint / 255, 1 - tint / 255)
                : Number.isFinite(shade) ? withLuminance(color, shade / 255) : color);
        };
        for (const element of doc.getElementsByTagNameNS(WORD_NS, '*')) {
            if (element.hasAttribute('w:themeColor')) settle(element, element.localName === 'color' ? 'w:val' : 'w:color', 'themeColor');
            if (element.hasAttribute('w:themeFill')) settle(element, 'w:fill', 'themeFill');
        }
    }

    /**
     * The size of text nothing gives a size, in points: Word's own default in a document with a styles
     * part; without one, or with a damaged one, which may have lost its size, that of DEFAULT_RUN_FORMATTING
     * @returns {number}
     */
    builtInFontSize() {
        return this.styles.loaded && !this.styles.damaged ? STYLED_FONT_SIZE : DEFAULT_RUN_FORMATTING.fontSize;
    }

    /**
     * Parse the styles part (word/styles.xml): the document defaults (w:docDefaults),
     * the paragraph and character styles, each with the properties it sets itself, and
     * the table styles' borders, alignment, indent, whole-table paragraph and run properties and
     * cell shading, their conditional formats (w:tblStylePr) and band sizes. w:basedOn chains are resolved
     * on first use (see resolveStyle and resolvedTableStyle).
     */
    async parseStyles() {
        const stylesFile = this.relatedPart('styles', 'word/styles.xml');
        const root = await this.readPartRoot(stylesFile, 'styles');
        if (!root) return;
        this.styles.damaged = this.damagedParts.has(stylesFile.name);

        try {
            const docDefaults = childElement(root, 'docDefaults');
            if (docDefaults) {
                const rPrDefault = childElement(docDefaults, 'rPrDefault');
                const pPrDefault = childElement(docDefaults, 'pPrDefault');
                this.styles.defaults = {
                    run: this.readRunProperties(rPrDefault && childElement(rPrDefault, 'rPr')),
                    paragraph: this.readParagraphProperties(pPrDefault && childElement(pPrDefault, 'pPr'))
                };
            }

            // The last style marked as its type's default is the default (ECMA-376 Part 1, 17.7.4.17). With
            // no paragraph style marked, it is the one named Normal, which other programs may leave unmarked.
            let normalStyle = null;
            for (const element of childElements(root, 'style')) {
                const type = element.getAttribute('w:type') || 'paragraph'; // An omitted w:type means paragraph (17.7.4.17)
                const definitions = this.styles.definitions[type];
                const id = element.getAttribute('w:styleId');
                const style = EMPTY_STYLES.includes(id) ? element.cloneNode(false) : element;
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
                        // Its cells' vertical alignment and diagonal lines
                        vAlign: this.readCellVerticalAlign(tcPr),
                        diagonals: this.readBorders(tcPr && childElement(tcPr, 'tcBorders'), DIAGONAL_EDGES),
                        // The conditional formats (header row, banded rows, first column...) and
                        // how many rows and columns a band spans
                        conditional: this.readConditionalFormats(style),
                        bandSizes: this.readBandSizes(tblPr)
                    });
                    if (this.isOn(style, 'w:default', false)) this.styles.defaultTable = id;
                    continue;
                }

                definitions.set(id, {
                    basedOn: basedOn ? basedOn.getAttribute('w:val') : null,
                    run: this.readRunProperties(childElement(style, 'rPr')),
                    paragraph: type === 'paragraph' ? this.readParagraphProperties(childElement(style, 'pPr')) : {},
                    numPr: type === 'paragraph' ? this.readNumberingProperties(childElement(style, 'pPr')) : {}
                });

                if (type !== 'paragraph') continue;
                const name = childElement(style, 'name');
                if (name && (name.getAttribute('w:val') || '').trim().toLowerCase() === 'normal') normalStyle = id;
                if (this.isOn(style, 'w:default', false)) this.styles.defaultParagraph = id;
            }
            if (this.styles.defaultParagraph === null) this.styles.defaultParagraph = normalStyle;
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
     * @returns {{run: Object, paragraph: Object, numPr: Object, numberedBy: ?string, ownLevel: boolean, aroundNumbering: ?{under: Object, over: Object}}}
     *   Only the properties set somewhere. numberedBy: the style of the chain whose w:numPr names the list; ownLevel:
     *   whether a style based on that one sets the level. aroundNumbering, for a style that numbers its paragraphs, is
     *   its paragraph properties split where the numbering level's go: over those of the styles below
     *   the one whose w:numPr names the list, under that style's own.
     */
    resolveStyle(type, styleId) {
        const resolved = this.styles.resolved[type];
        if (!resolved.has(styleId)) {
            const definitions = this.styles.definitions[type];
            const chain = [];
            const ids = [];
            for (let id = styleId; definitions.has(id) && !chain.includes(definitions.get(id)); id = definitions.get(id).basedOn) {
                chain.unshift(definitions.get(id));
                ids.unshift(id);
            }

            const paragraph = mergeParagraphLayers(chain.map(style => style.paragraph));
            const numbered = chain.findLastIndex(style => style.numPr && style.numPr.numId !== undefined);

            const run = Object.assign({}, ...chain.map(style => style.run));
            if (type === 'paragraph') this.defaultStyleYields(chain, run, paragraph);

            resolved.set(styleId, {
                run,
                paragraph,
                numPr: Object.assign({}, ...chain.map(style => style.numPr)),
                numberedBy: numbered < 0 ? null : ids[numbered],
                ownLevel: chain.slice(numbered + 1).some(style => style.numPr && style.numPr.level !== undefined),
                aroundNumbering: numbered < 0 ? null : {
                    under: mergeParagraphLayers(chain.slice(0, numbered).map(style => style.paragraph)),
                    over: mergeParagraphLayers(chain.slice(numbered).map(style => style.paragraph))
                }
            });
        }
        return resolved.get(styleId);
    }

    /**
     * Note what a resolved paragraph style has from the default paragraph style itself that doesn't override
     * a table style's in its cells: a font size of 11 or 12 pt and left alignment, unless the document has the
     * compatibility option overrideTableStyleFontSizeAndJustification, as Word 2010 and later write ([MS-DOCX] 2.3.1)
     * @param {Array<Object>} chain - The style's definitions, outermost first
     * @param {Object} run - Its resolved run properties
     * @param {Object} paragraph - Its resolved paragraph properties
     */
    defaultStyleYields(chain, run, paragraph) {
        if (this.compatibility.has('overrideTableStyleFontSizeAndJustification')) return;
        const base = this.styles.definitions.paragraph.get(this.styles.defaultParagraph);
        const setBy = (part, key) => chain.findLast(style => key in style[part]);
        if (YIELDING_FONT_SIZES.includes(run.fontSize) && setBy('run', 'fontSize') === base) this.yieldingStyles.add(run);
        if (paragraph.alignment === 'left' && setBy('paragraph', 'alignment') === base) this.yieldingStyles.add(paragraph);
    }

    /**
     * The layers of a paragraph's properties, outermost first: the document defaults, in a table cell the table
     * style's, the paragraph style chain's with a list level's among them, and its own
     * @param {Object} table - The table style's (see tableParagraphLayer)
     * @param {Object} style - The paragraph's style (see resolveStyle)
     * @param {?Object} list - The list it is an item of (see listItem)
     * @param {Object} own - Its own w:pPr's properties
     * @returns {Array<Object>}
     */
    paragraphLayers(table, style, list, own) {
        let layers = list ? list.layers : [style.paragraph];
        if (table.alignment !== undefined && this.yieldingStyles.has(style.paragraph)) {
            layers = layers.map(({ alignment, ...others }) => others);
        }
        return [this.styles.defaults.paragraph, table, ...layers, own];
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

        // The first property of each name, those in the read branch of an mc:AlternateContent included
        const elements = new Map();
        for (const el of readChildren(rPr)) {
            if (el.namespaceURI === WORD_NS && !elements.has(el.localName)) elements.set(el.localName, el);
        }
        const property = name => elements.get(name) || null;

        const onOff = [['b', 'bold'], ['i', 'italic'], ['bCs', 'boldCs'], ['iCs', 'italicCs'], ['rtl', 'rightToLeft'], ['cs', 'complexScript'],
            ['strike', 'strike'], ['dstrike', 'doubleStrike'],
            ['vanish', 'hidden'], ['caps', 'caps'], ['smallCaps', 'smallCaps'],
            ...TEXT_EFFECT_PROPERTIES.map(name => [name, name])];
        for (const [name, key] of onOff) {
            const el = property(name);
            if (el) props[key] = this.isOn(el);
        }

        // The language of the run's text (w:lang w:val, e.g. "tr-TR"), which decides how All Caps upper-cases it
        const lang = property('lang');
        if (lang && lang.getAttribute('w:val')) props.lang = lang.getAttribute('w:val');

        // The underline, and its style (w:u w:val), which resolve together: a later layer's single or
        // none replaces an inherited style (see STYLED_UNDERLINES)
        const u = property('u');
        if (u && u.hasAttribute('w:val')) {
            props.underlineStyle = u.getAttribute('w:val');
            props.underline = props.underlineStyle !== 'none';
        }

        // Superscript or subscript (w:vertAlign); an explicit baseline cancels an inherited one
        const vertAlign = property('vertAlign');
        const vertAlignVal = vertAlign && vertAlign.getAttribute('w:val');
        if (VERTICAL_ALIGNMENTS.includes(vertAlignVal)) props.vertAlign = vertAlignVal;

        // The Latin font: a theme font (w:asciiTheme) wins over w:ascii in the same w:rFonts
        // (ECMA-376 Part 1, 17.3.2.26). One the theme doesn't give falls back to w:ascii, else
        // leaves the font to the layer underneath. The high-ANSI font (w:hAnsiTheme, w:hAnsi)
        // resolves the same way; it only decides which characters a symbol font draws (see symbolFontText).
        const rFonts = property('rFonts');
        if (rFonts) {
            const font = (theme, name) => {
                const slot = THEME_FONT_SLOTS[rFonts.getAttribute(theme)];
                return (slot && this.themeFonts[slot]) || rFonts.getAttribute(name);
            };
            if (font('w:asciiTheme', 'w:ascii')) props.fontFamily = font('w:asciiTheme', 'w:ascii');
            if (font('w:hAnsiTheme', 'w:hAnsi')) props.hAnsiFontFamily = font('w:hAnsiTheme', 'w:hAnsi');
            // The complex-script font (w:cstheme, w:cs), see COMPLEX_SCRIPT_PROPERTIES
            const complexSlot = { majorBidi: 'majorCs', minorBidi: 'minorCs' }[rFonts.getAttribute('w:cstheme')];
            const complexFont = (complexSlot && this.themeFonts[complexSlot]) || rFonts.getAttribute('w:cs');
            if (complexFont) props.fontFamilyCs = complexFont;
        }

        // Font size is in half-points, or a length with a unit; to a tenth of a point
        for (const [name, key] of [['sz', 'fontSize'], ['szCs', 'fontSizeCs']]) {
            const sz = property(name);
            const fontSize = sz ? Math.round(this.halfPointsToPoints(sz.getAttribute('w:val')) * 10) / 10 : 0;
            if (fontSize > 0) props[key] = fontSize;
        }

        const color = property('color');
        const colorVal = hexColor(color && color.getAttribute('w:val'));
        if (colorVal !== undefined) props.color = colorVal;

        // Word 2010's text fill (w14:textFill), drawn over w:color: a plain color becomes the text's;
        // a gradient, no fill at all or a partly transparent one is reported as an effect, and one too
        // transparent to see is kept unseen (see settleTextFill). A theme color that can't be read leaves w:color.
        const textFill = childElement(rPr, 'textFill', WORDML_2010_NS);
        if (textFill) {
            const solid = childElement(textFill, 'solidFill', WORDML_2010_NS);
            const fillColor = solid && this.drawingColor(solid, WORDML_2010_NS);
            props.textFill = fillColor ? `#${fillColor}` : plainGradient(Array.from(textFill.getElementsByTagNameNS(WORDML_2010_NS, 'gs'),
                stop => this.drawingColor(stop, WORDML_2010_NS)));
            props.fillTransparency = fillTransparency(textFill);
            props.w14Fill = !solid || props.fillTransparency > 0;
        }
        Object.assign(props, readWord2010Effects(rPr));
        if (props.w14Outline) {
            const line = childElement(childElement(rPr, 'textOutline', WORDML_2010_NS), 'solidFill', WORDML_2010_NS);
            const lineColor = line && this.drawingColor(line, WORDML_2010_NS);
            props.outlineColor = lineColor ? `#${lineColor}` : '#000000';
        }

        // Highlighting (w:highlight): "none" is null, so it overrides an inherited highlight;
        // a value outside Word's palette is ignored
        const highlight = property('highlight');
        const highlightVal = highlight && highlight.getAttribute('w:val');
        if (highlightVal === 'none') props.highlight = null;
        else if (Object.hasOwn(HIGHLIGHT_COLORS, highlightVal)) props.highlight = '#' + HIGHLIGHT_COLORS[highlightVal];

        // Run shading (w:shd), see shadingColor
        const shading = shadingColor(property('shd'));
        if (shading !== undefined) props.shading = shading;

        // Character spacing (w:spacing, in twips), baseline position (w:position, in half-points)
        // and scale (w:w, a percentage), which the UDF can't write: they are only reported (see
        // hasCharacterSpacing). Each is kept in points or as a percentage, so a later layer's 0 or
        // 100 turns an inherited value off. An unreadable value is ignored.
        const spacing = property('spacing');
        const letterSpacing = spacing ? this.measureToPoints(spacing.getAttribute('w:val')) : null;
        if (letterSpacing !== null) props.letterSpacing = letterSpacing;
        const position = property('position');
        const baselineShift = position ? this.halfPointsToPoints(position.getAttribute('w:val')) : null;
        if (baselineShift !== null) props.baselineShift = baselineShift;
        const scale = property('w');
        const textScale = scale ? parseInt(scale.getAttribute('w:val'), 10) : NaN;
        if (Number.isFinite(textScale)) props.textScale = textScale;
        // Fit text (w:fitText, Home › Paragraph › Asian Layout › Fit Text): Word squeezes or spreads
        // the run's letters to fill the width its w:val gives, in twips. It is on with a width above
        // 0; a 0 or unreadable width is off, which turns an inherited one off.
        const fitText = property('fitText');
        if (fitText) {
            const width = this.measureToPoints(fitText.getAttribute('w:val'));
            props.fitText = width !== null && width > 0;
            props.fitWidth = width;
        }

        // A character border (w:bdr) and an emphasis mark (w:em), which the UDF can't write either: they
        // are only reported (characterBorders, textEffects). A border whose w:val is nil or none, and
        // the emphasis mark none, are kept as false and null, so they turn an inherited one off.
        const bdr = property('bdr');
        if (bdr) props.characterBorder = !INVISIBLE_BORDER_STYLES.includes(bdr.getAttribute('w:val') || 'nil');
        const em = property('em');
        if (em) {
            const mark = em.getAttribute('w:val');
            props.emphasisMark = mark && mark !== 'none' ? mark : null;
        }

        return props;
    }

    /**
     * The color of a DrawingML fill (a:solidFill), or of the same in Word 2010's text fill: its
     * a:srgbClr, a:sysClr, a common a:prstClr or, through the theme, a:schemeClr, with its luminance changes (a:lumMod,
     * a:lumOff, a:shade, a:tint)
     * @param {Element} fill - The element holding the color
     * @param {string} [namespace]
     * @returns {string|null} 6 hex digits, or null for a color that can't be read
     */
    drawingColor(fill, namespace = DRAWING_NS) {
        const color = Array.from(fill.children).find(el => el.namespaceURI === namespace &&
            ['srgbClr', 'sysClr', 'schemeClr', 'prstClr'].includes(el.localName));
        if (!color) return null;
        const attribute = (el, name) => el.getAttribute(name) || el.getAttributeNS(namespace, name) || '';
        const value = attribute(color, 'val');
        let hex = color.localName === 'srgbClr' ? value
            : color.localName === 'sysClr' ? attribute(color, 'lastClr')
                : color.localName === 'prstClr' ? PRESET_COLORS[value] || '' : this.themeColors[value] || '';
        if (!/^[0-9A-Fa-f]{6}$/.test(hex)) return null;
        for (const change of Array.from(color.children).filter(el => el.namespaceURI === namespace)) {
            const share = Number(attribute(change, 'val')) / 100000;
            if (!Number.isFinite(share)) continue;
            if (change.localName === 'lumMod' || change.localName === 'shade') hex = withLuminance(hex, share);
            else if (change.localName === 'lumOff') hex = withLuminance(hex, 1, share);
            else if (change.localName === 'tint') hex = withLuminance(hex, share, 1 - share);
        }
        return hex.toUpperCase();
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
            // One that can't be read isn't set.
            for (const [key, names] of [['leftIndent', ['w:left', 'w:start']], ['rightIndent', ['w:right', 'w:end']]]) {
                const name = names.find(attribute => ind.hasAttribute(attribute));
                const twips = name ? this.measureToTwips(ind.getAttribute(name)) : null;
                if (twips !== null) {
                    props[key] = twipsToTenths(twips);
                    // Exact, for where the first line starts (see clampMarginIndents)
                    if (key === 'leftIndent') props.leftIndentTwips = twips;
                }
            }
            // A hanging indent is a negative first-line indent (see hangingIndent). It replaces an
            // inherited first-line indent, and wins over w:firstLine on the same w:ind (ECMA-376 17.3.1.12).
            const hanging = this.measureToTwips(ind.getAttribute('w:hanging'));
            const firstLine = this.measureToTwips(ind.getAttribute('w:firstLine'));
            if (hanging !== null) {
                props.firstLineIndent = twipsToTenths(-hanging);
                props.firstLineIndentTwips = -hanging;
            } else if (firstLine !== null) {
                props.firstLineIndent = twipsToTenths(firstLine);
                props.firstLineIndentTwips = firstLine;
            }
            // An indent in characters (w:leftChars...), whose length Word writes beside it, holds against
            // later plain ones (see UNIT_MEASURES). Without that length it isn't read, so it holds nothing.
            for (const [unit, names] of Object.entries({ charsLeft: ['w:leftChars', 'w:startChars'],
                charsRight: ['w:rightChars', 'w:endChars'], charsFirst: ['w:hangingChars', 'w:firstLineChars'] })) {
                const counts = names.map(name => parseInt(ind.getAttribute(name), 10)).filter(Number.isFinite);
                if (counts.length === 0) continue;
                const nonzero = counts.some(count => count !== 0);
                if (!nonzero || props[UNIT_MEASURES[unit][0]] !== undefined) props[unit] = nonzero;
            }
        }

        const spacing = childElement(pPr, 'spacing');
        if (spacing) {
            // Space before and after, in points to a tenth; an unreadable or negative value is ignored
            const space = attribute => {
                const points = this.measureToPoints(spacing.getAttribute(attribute));
                return points !== null && points >= 0 ? Math.round(points * 10) / 10 : null;
            };
            // HTML auto spacing (w:beforeAutospacing, w:afterAutospacing), which replaces the space
            // on its side (see applyAutoSpacing). Each flag inherits on its own: only an explicit off turns an
            // inherited one off, not a plain space beside it (ECMA-376 Part 1, 17.3.1.33).
            // A space in hundredths of a line (w:beforeLines, w:afterLines) holds against later plain ones
            // (see UNIT_MEASURES); Word writes its length beside it, else a line is 12 pt.
            for (const [side, key, unit, auto] of [['before', 'spaceBefore', 'linesBefore', 'autoBefore'],
                ['after', 'spaceAfter', 'linesAfter', 'autoAfter']]) {
                const flag = `w:${side}Autospacing`;
                if (spacing.hasAttribute(flag)) props[auto] = this.isOn(spacing, flag);
                const lines = parseInt(spacing.getAttribute(`w:${side}Lines`), 10);
                if (Number.isFinite(lines)) props[unit] = lines > 0;
                const value = space(`w:${side}`) ?? (lines > 0 ? Math.round(lines * 1.2) / 10 : null);
                if (value !== null) props[key] = value;
            }

            // A line height without a rule is a multiple of lines, whatever rule is inherited (ECMA-376
            // Part 1, 17.3.1.33); lineSpacing combines the two after the merge.
            // A line height with a unit is a length, whose twips are the 240ths of a line w:line counts
            const line = this.measureToTwips(spacing.getAttribute('w:line'));
            if (line > 0) Object.assign(props, { line, lineRule: 'auto' });
            if (spacing.getAttribute('w:lineRule')) props.lineRule = spacing.getAttribute('w:lineRule');
        }

        const tabs = this.readTabs(childElement(pPr, 'tabs'));
        if (tabs.length > 0) props.tabs = tabs;

        // A right-to-left paragraph (w:bidi, see mirrorRightToLeft)
        const bidi = childElement(pPr, 'bidi');
        if (bidi) props.rightToLeft = this.isOn(bidi);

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

        // Paragraph borders (w:pBdr): the line each edge it sets draws, null for none. Edges inherit
        // one by one (see resolveStyle and paragraphBorderEdges).
        const pBdr = childElement(pPr, 'pBdr');
        if (pBdr) {
            const edges = {};
            for (const edge of PARAGRAPH_BORDER_EDGES) {
                const element = childElement(pBdr, edge);
                if (element) edges[edge] = element.getAttribute('w:val') ? this.readBorderLine(element) : null;
            }
            if (Object.keys(edges).length > 0) props.borderEdges = edges;
        }

        // Paragraph shading (w:shd, see shadingColor), which the UDF can't draw: the documented
        // <paragraph> has no background color. It is only reported (see shadingShows).
        const shading = shadingColor(childElement(pPr, 'shd'));
        if (shading !== undefined) props.shading = shading;

        // A frame (w:framePr), which the UDF can't position: 'dropCap' for a drop cap (see
        // DROP_CAP_STYLES), else 'frame', a text frame. A later layer's w:framePr replaces an
        // inherited one whole. See paragraphFrame.
        const framePr = childElement(pPr, 'framePr');
        if (framePr) {
            props.frame = DROP_CAP_STYLES.includes(framePr.getAttribute('w:dropCap')) ? 'dropCap' : 'frame';
            const [width, height, x, y] = ['w:w', 'w:h', 'w:x', 'w:y'].map(name => this.measureToPoints(framePr.getAttribute(name)));
            // Where it stands on the page, to tell whether that is past its edge (see standsOffPage)
            props.framePlace = { x: x || 0, y: y || 0, width, across: framePr.getAttribute('w:hAnchor') || 'text', down: framePr.getAttribute('w:vAnchor') || 'text' };
            // Paragraphs with the same attributes are in one frame (see meetExactFrame)
            props.exactFrame = framePr.getAttribute('w:hRule') === 'exact' && height > 0
                ? { width, height, key: JSON.stringify(Array.from(framePr.attributes, ({ name, value }) => [name, value]).sort()) } : null;
        }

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
     * of a line when the rule is auto (or absent). Exact and at-least line heights depend on
     * the paragraph's text (see fixedLineHeight): until that is known they are single.
     * @param {{line?: number, lineRule?: string}} props
     * @returns {number} 1 for single spacing
     */
    lineSpacing({ line, lineRule = 'auto' }) {
        return lineRule === 'auto' && line ? line / 240 : 1;
    }

    /**
     * Whether an on/off property is on: absent w:val means on, "false", "0" and "off" mean off
     * (see isOffValue)
     * @param {Element} el - The property element
     * @param {string} [attribute] - The attribute holding the value
     * @param {boolean} [ifAbsent] - The value when the attribute is absent
     * @returns {boolean}
     */
    isOn(el, attribute = 'w:val', ifAbsent = true) {
        if (!el.hasAttribute(attribute)) return ifAbsent;
        return !isOffValue(el.getAttribute(attribute));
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

        const children = this.contentChildren(body);
        // The section being parsed, and its w:sectPr and the main section's, whose page setup is written
        let section = 0;
        const sectPrOf = index => (this.sections[index] || {}).sectPr || null;
        const main = sectPrOf(this.mainSection);
        // A first page's own header opens the section's text, after the page break before it (see letterheadOf)
        const openSection = () => {
            const letterhead = this.letterheads.get(section);
            if (letterhead && !opened.has(section)) append(elements, letterhead);
            opened.add(section);
        };
        const opened = new Set();
        // The blocks of each section, for its layout (see scaleSection)
        const sectionStarts = [0];
        this.columnBreaksPage = !(sectPrOf(0) && hasColumns(sectPrOf(0)));
        // Whether a section's layout can't be kept beside the one page setup
        const layoutLost = sectPr => Boolean(sectPr) && (this.sectionLayoutDiffers(sectPr, main) || hasColumns(sectPr));
        // The last section's first paragraph or table, which a note on its layout names
        let lastStart = null;
        const startSection = text => {
            if (section !== this.sections.length - 1 || (lastStart && lastStart.text !== '')) return;
            lastStart = { text, location: lastStart ? lastStart.location : copyLocation(this.location) };
        };
        // The body's own paragraphs, for contextual spacing; null where a table or embedded content is.
        // Page breaks and section breaks don't separate paragraphs: Word applies it across them.
        const sequence = [];
        this.noteSection = { index: 0, sectPr: sectPrOf(0) };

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
                // The paragraphs joined to one of these over a deleted mark, which Word still counts, and the
                // frames with only a page break passed over on the way (see parseParagraphBlocks)
                children.slice(i, next).forEach((child, k) => {
                    this.body.paragraphs += (JOINED_BY_ACCEPT.get(child) || 0) + (k > 0 && this.onlyBreaks.has(child) ? 1 : 0);
                });
                i = next - 1;
                if (paragraph) sequence.push(paragraph);
                // Page breaks are block-level pageBreak items between the paragraphs and tables: the
                // generator writes one only when something follows it, and never two in a row. Joined
                // paragraphs start a new page when any of them does.
                if (paragraph && paras.some(para => this.bodyPageBreakBefore(para))) {
                    elements.push({ type: 'pageBreak' });
                }
                openSection();
                append(elements, blocks);
                if (paragraph && !sectionBreakOf(last) && children.slice(next).some(({ localName }) => ['p', 'tbl'].includes(localName))) append(elements, this.markAfterPageBreak(paragraph));
                if (paragraph) startSection(shortExample(paragraphText(paragraph)));
                const sectPr = sectionBreakOf(last);
                const ended = sectPr ? this.sections.findIndex((other, index) => index >= section && other.sectPr === sectPr) : -1;
                if (ended !== -1) {
                    while (section <= ended) sectionStarts[++section] = elements.length;
                    const next = this.sections[section];
                    this.noteSection = { index: section, sectPr: next.sectPr };
                    if (next.startsPage) elements.push({ type: 'pageBreak' });
                    if (paragraph && (PARITY_SECTION_STARTS.includes(sectionStart(next.sectPr)) || layoutLost(sectPr))) {
                        this.addFinding('sectionLayout', shortExample(paragraphText(paragraph)));
                    }
                    this.columnBreaksPage = !(next.sectPr && hasColumns(next.sectPr));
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
                // As before a paragraph with Page break before, when the table's first one has it
                if (parsed && parsed.startsPage) elements.push({ type: 'pageBreak' });
                openSection();
                if (parsed) elements.push(parsed);
                startSection('');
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

        openSection();
        this.columnBreaksPage = false;
        sectionStarts.forEach((start, index) => this.scaleSection(elements.slice(start, sectionStarts[index + 1]), index));

        // The last section's layout, as the others' is reported where they end. A document in columns
        // throughout, or one section, has no place of its own to name.
        const last = sectPrOf(this.sections.length - 1);
        if (layoutLost(last)) {
            const { text, location } = this.sectionLayoutDiffers(last, main) && lastStart ? lastStart : { text: '', location: { kind: 'document' } };
            this.addFinding('sectionLayout', text, location);
        }
        // The main section's paper size: the <pageFormat> is always written as A4
        const paperSize = this.paperSizeLost(main);
        if (paperSize) this.addFinding('paperSize', paperSize, { kind: 'document' });
        // Page borders and line numbers, in any section, and a page color: the UDF has none of them. A picture
        // Word shows behind the pages on screen but by default doesn't print isn't written as the UDF's background.
        if (this.bodySections().some(sectPr => sectPr && hasPageDecorations(sectPr)) || this.pageColorShown) this.addFinding('pageDecorations', '', { kind: 'document' });

        // The body's first paragraph starts the document
        this.applyAutoSpacing(sequence, { start: true });
        this.applyContextualSpacing(sequence);
        // A letterhead's spaces are settled (see headerFooterParagraphs), and Word keeps it apart from the text
        const letterheads = new Set([...this.letterheads.values()].flat());
        this.collapseSpacing(elements.filter(element => !letterheads.has(element)));
        return this.writeParagraphBoxes(elements);
    }

    /**
     * The empty line a paragraph that ends with a page break has on the next page, where Word puts its mark
     * with the compatibility option w:splitPgBreakAndParaMark
     * @param {Object} paragraph - The parsed paragraph
     * @returns {Array<Object>} One paragraph without text, or none
     */
    markAfterPageBreak(paragraph) {
        const { runs } = paragraph;
        if (!this.compatibility.has('splitPgBreakAndParaMark') || paragraph.numbering ||
            runs.length === 0 || runs[runs.length - 1].type !== 'pageBreak') return [];
        const { spaceBefore, ...layout } = paragraph;
        const mark = { ...layout, runs: [] };
        // The space after the paragraph is that of its last line
        if (!holdsOnlyPageBreaks(paragraph)) delete paragraph.spaceAfter;
        return [mark];
    }

    /**
     * How wide a section's own page has room for text, where that is known and one column wide, and how far from
     * the left edge of the text its paper ends
     * @param {Element|null} sectPr - The section's w:sectPr
     * @returns {Promise<{textWidth: number|null, paperEdge: number}>} Points
     */
    async sectionLines(sectPr) {
        const pgSz = sectPr && childElement(sectPr, 'pgSz');
        const width = pgSz && this.measureToPoints(pgSz.getAttribute('w:w'));
        if (!(width > 0) || hasColumns(sectPr)) return { textWidth: null, paperEdge: Infinity };
        const { leftMargin, rightMargin } = await this.parsePageSetup(sectPr);
        return { textWidth: width - leftMargin - rightMargin, paperEdge: width - leftMargin };
    }

    /**
     * Bring the layout of a section whose text is wider than the written page's, such as an annex on
     * landscape paper, to that width: its paragraphs' indents and tab stops are measured on its own page, where a
     * signature block or a right-aligned stop can stand past the written one's edge. Tables are
     * scaled where they are written, and a text box's text isn't laid out on the page.
     * @param {Array<Object>} blocks - The section's blocks
     * @param {number} index - Its index in this.sections
     */
    scaleSection(blocks, index) {
        const section = this.sections[index];
        const letterhead = this.letterheads.get(index) || [];
        this.scaleMarginLayout(letterhead, section);
        const own = new Set(letterhead);
        this.scaleWideLayout(blocks.filter(block => block.type === 'paragraph' && !own.has(block) && !this.textBoxBlocks.has(block)),
            section, this.textWidth);
    }

    /**
     * Do the same for a header or footer, each paragraph on its own: those that were a table are
     * already laid out on the written page (see tableLines)
     * @param {Array<Object>} blocks - Its paragraphs
     * @param {{textWidth: number|null, paperEdge: number}|undefined} section - The section whose page it is laid out on
     */
    scaleMarginLayout(blocks, section) {
        for (const block of blocks) {
            if (block.type === 'paragraph' && layoutReach(block) > this.textWidth + 1) this.scaleWideLayout([block], section, this.textWidth);
        }
    }

    /**
     * Scale the indents and tab stops of paragraphs that are written in a narrower column than their own, by
     * the ratio of the two, so that everything keeps its share of the line. They are scaled
     * together, to stay in line with each other. Where none stands far from where it would be scaled to, all but those
     * past the edge fit as they are.
     * One that starts past the edge of its own paper stays there: scaled, text nobody saw would come into view.
     * @param {Array<Object>} all - The paragraphs
     * @param {{textWidth: number|null, paperEdge?: number}|undefined} lines - How wide the text is they were laid
     *   out in, and where its paper ends, in points
     * @param {number} written - How wide it is written
     */
    scaleWideLayout(all, { textWidth: own, paperEdge = Infinity } = {}, written) {
        for (const paragraph of layoutsToScale(all, own, paperEdge, written)) {
            scaleLayout(paragraph, written / own);
            this.layoutFactors.set(paragraph, written / own);
            // A list marker written as text brings its own layout later (see placeTextMarker)
            const place = paragraph.numbering && this.listPlaces.get(paragraph.numbering);
            if (place) scaleLayout(place.layout, written / own);
        }
    }

    /**
     * Whether a body paragraph, or one in a cell of a body table, starts on a new page
     * (w:pageBreakBefore): its own w:pPr, else its paragraph style chain, else its cell's table
     * style, else the document defaults. An explicit off turns an inherited one off.
     * @param {Element} para - The w:p element
     * @param {Object} [table] - The table style paragraph layer of its cell (see tableCellFormats)
     * @returns {boolean}
     */
    bodyPageBreakBefore(para, table = {}) {
        const pPr = childElement(para, 'pPr');
        const layers = [this.readParagraphProperties(pPr), this.paragraphStyle(pPr).paragraph, table, this.styles.defaults.paragraph];
        const layer = layers.find(props => props.pageBreakBefore !== undefined);
        return layer ? layer.pageBreakBefore : false;
    }

    /**
     * A section's paper size when it isn't A4 (see samePaperSize), as its paperSize example
     * (see paperSizeName). Orientation doesn't count: landscape A4 is A4. Nothing when the section
     * has no w:pgSz, or its width or height can't be read or isn't above zero: Word's default size
     * then depends on the install, so it isn't guessed.
     * @param {Element|null} sectPr - The section's w:sectPr
     * @returns {string|null}
     */
    paperSizeLost(sectPr) {
        const pgSz = sectPr && childElement(sectPr, 'pgSz');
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
     * Whether two sections' page setups differ: their orientation, their page width or height (w:pgSz), or their top, right, bottom
     * or left margin (w:pgMar). Values are compared as parsed, in twips, so one written in other
     * units isn't a difference, and neither is one within PAPER_SIZE_TOLERANCE or PAGE_MARGIN_TOLERANCE. Only values both sections set are compared: one either leaves out, or that can't
     * be read, isn't a known difference. The orientation is compared when both have a w:pgSz.
     * @param {Element|null} sectPr - A section's w:sectPr
     * @param {Element|null} other - The other section's
     * @returns {boolean}
     */
    sectionLayoutDiffers(sectPr, other) {
        const setup = section => {
            const pgSz = section && childElement(section, 'pgSz');
            const pgMar = section && childElement(section, 'pgMar');
            // To the twip, so the same length written in other units compares equal
            const read = (el, attribute) => {
                const points = el ? this.measureToPoints(el.getAttribute(attribute)) : null;
                return points === null ? null : Math.round(points * 20);
            };
            return {
                landscape: this.isLandscape(pgSz),
                size: PAGE_SIZE_ATTRIBUTES.map(attribute => read(pgSz, attribute)),
                margins: PAGE_MARGIN_ATTRIBUTES.map(attribute => read(pgMar, attribute))
            };
        };
        const own = setup(sectPr);
        const others = setup(other);
        const differ = (values, others, tolerance) => values.some((value, i) =>
            value !== null && others[i] !== null && Math.abs(value - others[i]) > tolerance);
        return (own.landscape !== null && others.landscape !== null && own.landscape !== others.landscape) ||
            differ(own.size, others.size, PAPER_SIZE_TOLERANCE) || differ(own.margins, others.margins, PAGE_MARGIN_TOLERANCE);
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
        return blockChildren(container);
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
                append(elements, blocks);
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
        this.applyContextualSpacing(sequence, inCell);
        // A header's or footer's own paragraphs aren't all written: their spaces are settled after (see headerFooterParagraphs)
        if (!['hdr', 'ftr'].includes(container.localName)) this.collapseSpacing(elements, inCell);
        return elements;
    }

    /**
     * Settle HTML auto spacing (w:beforeAutospacing, w:afterAutospacing, ECMA-376 Part 1, 17.3.1.33)
     * in a sequence of paragraphs (see applyContextualSpacing), before contextual spacing. ECMA-376
     * has a side with it match the spacing of an HTML paragraph with no spacing of its own, and
     * parseParagraph has given that side Word's automatic space (see HTML_AUTO_SPACE). With Word's
     * HTML rules on (see readCompatibility), it is then adjusted as LibreOffice's Word import
     * models Word (DomainMapper_Impl::finishParagraph and ClearPreviousParagraph): the first
     * paragraph of the document, of a table cell or of a text box has no auto space before, and the
     * last paragraph of a table cell has no auto space after, unless it is numbered. Between two
     * paragraphs the larger space counts, automatic or not (see collapseSpacing). Between two items of the same
     * list, as between two HTML list items, there is no auto space at all: the first's auto space
     * after and the second's auto space before are both dropped, so a pasted numbered list keeps
     * one auto space above and below it and none between its items (DomainMapper_Impl::
     * finishParagraph, tdf#133363, pinned by testTdf133363 in sw/qa/extras/ooxmlexport). As there,
     * a paragraph numbered by its own w:numPr is in the same list as a numbered paragraph before it
     * with the same w:numId, and one numbered through its paragraph style (see parseParagraph) is
     * in the same list as any numbered paragraph before it ("even for mixed list styles"). Only
     * sides with auto spacing change. With the compatibility option the fixed spaces aren't adjusted.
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
            if (!this.sameList(previous, next)) continue;
            if (auto(previous).after) previous.spaceAfter = 0;
            if (auto(next).before) next.spaceBefore = 0;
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
     * @param {boolean} [inCell] - Whether they are in a table cell, where the compatibility option
     *   w:allowSpaceOfSameStyleInTable keeps their space
     */
    applyContextualSpacing(sequence, inCell = false) {
        if (inCell && this.compatibility.has('allowSpaceOfSameStyleInTable')) return;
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
     * Leave the larger of two adjacent paragraphs' spaces between them: like the margins of HTML
     * paragraphs, Word doesn't add the first's space after and the second's space before up, unless
     * the document has the compatibility option that turns its HTML rules off (see
     * readCompatibility). The UDF's spaces do add up, so the second paragraph's space before is
     * written as what it has over the first's space after. Run once auto and contextual spacing are
     * settled. Paragraphs are adjacent when nothing is written between them: not a table, a text
     * box's text or a page break.
     * @param {Array<Object>} blocks - The blocks as they are written, in document order
     * @param {boolean} [inCell] - Whether they end up in a table cell, where a page break is a line break
     */
    collapseSpacing(blocks, inCell = false) {
        if (!this.htmlAutoSpacing) return;
        for (let i = 1; i < blocks.length; i++) {
            const previous = blocks[i - 1];
            const next = blocks[i];
            if (previous.type !== 'paragraph' || next.type !== 'paragraph' || !previous.spaceAfter || !next.spaceBefore) continue;
            if (this.textBoxBlocks.has(previous) || this.textBoxBlocks.has(next)) continue;
            const last = previous.runs[previous.runs.length - 1];
            if (!inCell && [last, next.runs[0]].some(item => item && item.type === 'pageBreak')) continue;
            next.spaceBefore = spaceOver(next.spaceBefore, previous.spaceAfter);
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
                next = nextBlockIndex(children, next);
                if (!children[next] || children[next].localName !== 'p') break;
                // A paragraph whose mark is a tracked deletion is located as a body paragraph of its
                // own, joined or left out (see parseBodyBlocks); the rest stay at the first paragraph
                const location = this.location;
                if (locate && (paragraphMarkDeleted(children[next]) || JOINED_BY_ACCEPT.has(children[next]))) locate();
                const parsed = this.parseDropCapAt(children, next, inCell);
                this.location = location;
                next = parsed.next;
                if (parsed.paragraph) rest = parsed;
                else append(skipped, parsed.blocks);
                if (!rest && sectionBreakOf(parsed.last)) break;
            }
            if (!rest) {
                current = { ...current, blocks: [...current.blocks, ...skipped], next };
                break;
            }
            const shown = !showsNothing(current.paragraph.runs);
            const paragraph = shown ? this.joinParagraphs(current.paragraph, rest.paragraph) : rest.paragraph;
            if (!shown) this.moveFloating(current.paragraph, rest.paragraph);
            // Word shows a line a field's code runs over as one line, so there's nothing to report
            if (shown && !markInFieldInstruction(current.last)) joined = true;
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
            // A list item's is settled with its marker (see placeTextMarker)
            if (current.paragraph.numbering) delete current.paragraph.cutHang;
            else this.settleLabelStop(current.paragraph, current.paragraph.runs);
            this.settleLineHeight(current.paragraph);
            this.meetExactFrame(current, children, i);
        }
        return current;
    }

    /**
     * Put a paragraph in a frame of an exact height among the text reportClippedText looks at. Word
     * draws consecutive paragraphs with the same frame properties in one frame.
     * @param {{paragraph: Object, next: number}} parsed - See parseParagraphAt
     * @param {Array<Element>} children - Its container's children
     * @param {number} i - The index of its w:p
     */
    meetExactFrame({ paragraph, next }, children, i) {
        const frame = this.exactFrames.get(paragraph);
        if (!frame) return;
        const open = this.openFrames.get(children);
        if (open && open.key === frame.key && nextBlockIndex(children, open.next) === i) {
            frame.box = open.box;
            frame.box.blocks.push(paragraph);
        } else {
            const room = { width: frame.width > 0 ? frame.width : this.textWidth, height: frame.height };
            frame.box = { room, blocks: [paragraph], location: frame.location, cutsLines: true, clipped: null };
            this.fixedBoxes.push(frame.box);
        }
        this.openFrames.set(children, { key: frame.key, next, box: frame.box });
    }

    /**
     * Report a written paragraph's marginIndents finding (see clampMarginIndents), at the place
     * recorded when it was parsed, with the text it is written with (a join's included). Only a paragraph whose layout is written
     * is reported: not one Word's Accept All removes, nor one joined to the paragraph before it,
     * whose layout the joined paragraph keeps instead (see joinParagraphs).
     * @param {Object} paragraph - The parsed paragraph as written
     */
    reportMarginIndents(paragraph) {
        const note = this.marginIndentNotes.get(paragraph);
        if (!note) return;
        this.marginIndentNotes.delete(paragraph);
        // An empty line reaches nowhere, unless its borders or shading are drawn there or a page number is on it
        if (!note.boxed && !this.pageNumberParagraphs.has(paragraph) && !showsLines(paragraph.runs, paragraph)) return;
        // In a header's or footer's table, written as lines, it only reaches into the cell's own margin
        if (this.tablesAsLines && this.tableDepth > 0) return;
        this.addFinding('marginIndents', shortExample(paragraphText(paragraph)), note.location);
    }

    /**
     * Settle the exact or at-least line height of a written paragraph (see fixedLineHeight), with the
     * text it is written with (a join's or a drop cap's included), and report it (lineSpacing) at the
     * place recorded when it was parsed, unless its text has that height anyway
     * @param {Object} paragraph - The parsed paragraph as written
     */
    settleLineHeight(paragraph) {
        const height = this.lineHeights.get(paragraph);
        if (!height) return;
        this.lineHeights.delete(paragraph);
        const numbered = Boolean(paragraph.numbering && listMarkerShown(paragraph.numbering));
        const { spacing, changed, emptySize } = fixedLineHeight(height, paragraph.runs, paragraph.markRun, numbered);
        paragraph.lineSpacing = spacing;
        if (emptySize) {
            const fitted = size => Math.min(size || 12, emptySize);
            paragraph.markRun = { ...paragraph.markRun, fontSize: fitted(paragraph.markRun.fontSize) };
            for (const run of paragraph.runs) run.fontSize = fitted(run.fontSize);
        }
        if (changed && height.report) this.addFinding('lineSpacing', shortExample(paragraphText(paragraph)), height.location);
        if (!height.report || this.inDiscardedCell) return;
        if (cutsWords(height, paragraph.runs)) this.outOfSight.push({ blocks: [paragraph], location: height.location });
        else if (cutsPicture(height, paragraph.runs, this.floatingImages)) this.cutPictures.push({ paragraph, location: height.location });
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
        append(first.runs, second.runs);
        if (second.spaceAfter === undefined) delete first.spaceAfter;
        else first.spaceAfter = second.spaceAfter;
        first.markRun = second.markRun;
        const auto = { before: (this.autoSpacing.get(first) || {}).before === true, after: (this.autoSpacing.get(second) || {}).after === true };
        if (auto.before || auto.after) this.autoSpacing.set(first, auto);
        else this.autoSpacing.delete(first);
        this.contextualSpacing.set(first, { ...this.contextualSpacing.get(first), end: this.contextAfter(second) });
        // The second's positional tabs are settled with the first's layout (see settlePositionalTabs).
        // The first's lost stops, if it held no positional tab, were reported when it was parsed.
        this.moveFloating(second, first);
        const place = this.positionalTabPlaces.get(second);
        if (place && !this.positionalTabPlaces.has(first)) this.positionalTabPlaces.set(first, { ...place, lostTabStops: false });
        return first;
    }

    /**
     * Whether a paragraph's mark is hidden, so Word shows the paragraph as part of the next one
     * (ECMA-376 Part 1, 17.3.1.37): w:vanish resolved as a run's is (see parseRunFormatting), with the mark's own
     * w:pPr/w:rPr as the run's w:rPr, through the paragraph style chain, the document defaults
     * and a cell's table style. An explicit w:vanish w:val="0" on the mark turns an inherited one off.
     * Word's Style Separator sets w:specVanish beside w:vanish, and Word ignores it alone (MS-OI29500,
     * 17.3.2.36). A mark in a field's code is hidden with it (see markInFieldInstruction).
     * @param {Element} para - The w:p element
     * @returns {boolean}
     */
    paragraphMarkHidden(para) {
        const pPr = childElement(para, 'pPr');
        if (markInFieldInstruction(para)) return true;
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
        const next = children[nextBlockIndex(children, children.indexOf(para) + 1)];
        return next && next.localName === 'p' ? next : null;
    }

    /**
     * Parse the paragraph children[i] of a body, cell or text box, with its text boxes (see
     * parseParagraphBlocks). A drop cap (see paragraphFrame) is joined to the paragraph after it,
     * where Word shows its letter: its items go in front of that paragraph's, so the first word
     * reads whole, and its text takes the size of that paragraph's first text, so a large letter
     * doesn't raise the line. The joined paragraph keeps the second paragraph's own properties,
     * and both paragraphs' text boxes follow it. A drop cap stays a paragraph of its own when no
     * paragraph follows it in its container, past bookmarks and other range markup (the container
     * ends, or a table or embedded content comes next), when it ends a section, or when the paragraph after it has a deleted mark, which
     * may leave it out (see parseParagraphBlocks). A paragraph that is left out, a frame with only a page break in
     * it, is passed over. Either way it is reported (dropCaps), with the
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

        // The text boxes of the paragraphs left out on the way (see parseParagraphBlocks), and the last of them
        const skipped = [];
        let last = para;
        let next = i;
        let following;
        let second;
        do {
            const index = nextBlockIndex(children, next + 1);
            following = children[index];
            if (!following || following.localName !== 'p' || sectionBreakOf(last) || paragraphMarkDeleted(following)) {
                this.addFinding('dropCaps', shortExample(paragraphText(first.paragraph)));
                return { ...alone, blocks: [...first.blocks, ...skipped], last, next: next + 1 };
            }
            second = this.parseParagraphBlocks(following, inCell);
            if (!second.paragraph) append(skipped, second.blocks);
            last = following;
            next = index;
        } while (!second.paragraph);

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
            blocks: [paragraph, ...first.blocks.slice(1), ...skipped, ...second.blocks.slice(1)],
            last: following,
            props: following,
            paras: [para, following],
            next: next + 1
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
     * is left out, as Word's Accept All removes it, and so is one in a text box or frame with nothing but page
     * breaks, which end no page there; its text boxes are still parsed. Each text box
     * that shows something of its own (see textBoxContent) is a textBoxes finding, located where
     * the paragraph is: its text is written after the paragraph, at the left margin and full
     * width, as the UDF can't place text on the page (see reportTextBoxes); a page break in the paragraph after its anchor
     * is put behind it later (see putBoxesBeforeBreaks). (A header's or footer's text boxes aren't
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
        if (this.onlyBreaks.has(paragraph)) this.onlyBreaks.add(para);
        if (removedByAccept(para, paragraph.runs) || this.onlyBreaks.has(paragraph)) paragraph = null;
        const blocks = paragraph ? [paragraph] : [];
        // A text box is a story of its own: a cell's table style doesn't reach its paragraphs
        const { tableParagraph, tableRun, boxFill, backgroundFill } = this;
        const quiet = this.inDiscardedCell || this.parsingNote;
        this.tableParagraph = {};
        this.tableRun = {};
        try {
            for (const textBox of textBoxes) {
                this.boxFill = this.textBoxFill(textBox);
                this.backgroundFill = this.boxFill || backgroundFill;
                const boxBlocks = this.parseBlocks(textBox, inCell);
                const { shown } = textBoxContent(boxBlocks, this.textBoxBlocks);
                if (!quiet && (shown || !this.boxFill)) {
                    this.textBoxNotes.push({ textBox, shown, paragraph, around: boxFill, blocks: boxBlocks.filter(block => !this.textBoxBlocks.has(block)),
                        location: copyLocation(this.location) });
                }
                const own = boxBlocks.filter(block => !this.textBoxBlocks.has(block));
                const room = shown && !this.inDiscardedCell && this.textBoxRoom(textBox);
                if (shown && !quiet && this.isBoxOffPage(textBox)) this.outOfSight.push({ blocks: own, location: copyLocation(this.location) });
                else if (room) {
                    this.fixedBoxes.push({ room, location: copyLocation(this.location), blocks: own });
                }
                // A box with nothing in it adds no empty line; a box nested in it is its own
                const written = shown ? boxBlocks : boxBlocks.filter(block => this.textBoxBlocks.has(block) ||
                    block.type !== 'paragraph' || block.numbering || !nothingLeft(block.runs));
                for (const block of boxBlocks) {
                    this.textBoxBlocks.add(block);
                    this.boxOfBlock.set(block, textBox);
                }
                append(blocks, written);
            }
        } finally {
            this.tableParagraph = tableParagraph;
            this.tableRun = tableRun;
            this.boxFill = boxFill;
            this.backgroundFill = backgroundFill;
        }
        return { paragraph, blocks };
    }

    /**
     * Put the text boxes of a body paragraph that are anchored before a page break in it ahead of that
     * break: Word shows a box on its anchor's page, a cover page's text, say. The paragraph is cut
     * there as the generator cuts it at a page break: what follows is no list item or first line of its own.
     * This comes last, as everything before it takes the paragraph for one, as Word does.
     * @param {Array<Object>} elements - The body's blocks, text boxes after the paragraph they are anchored in
     * @returns {Array<Object>}
     */
    putBoxesBeforeBreaks(elements) {
        const placed = [];
        for (let i = 0; i < elements.length; i++) {
            const paragraph = elements[i];
            placed.push(paragraph);
            if (paragraph.type !== 'paragraph' || !paragraph.runs.some(item => item.type === 'pageBreak')) continue;

            const boxes = new Map();
            const { runs } = paragraph;
            for (; i + 1 < elements.length && this.boxOfBlock.has(elements[i + 1]); i++) {
                const box = this.boxOfBlock.get(elements[i + 1]);
                const cut = runs.findIndex(item => item.type === 'pageBreak' && this.pageBreakElements.has(item) &&
                    (box.compareDocumentPosition(this.pageBreakElements.get(item)) & 4) !== 0);
                boxes.set(cut, [...(boxes.get(cut) || []), elements[i + 1]]);
            }
            const after = boxes.get(-1) || [];
            boxes.delete(-1);
            if (boxes.size === 0) {
                append(placed, after);
                continue;
            }

            placed.pop();
            const shows = items => items.some(item => item.type !== 'pageBreak' && (item.type !== 'image' || Boolean(item.data)));
            const cuts = [0, ...[...boxes.keys()].sort((a, b) => a - b), runs.length];
            const parts = cuts.slice(1).map((end, k) => runs.slice(cuts[k], end));
            // The list number, the first line's indent and the space above go with the first part that shows something
            const first = shows(runs) ? parts.findIndex(shows) : parts.length - 1;
            for (const [k, items] of parts.entries()) {
                if (k > 0) append(placed, boxes.get(cuts[k]));
                if (!shows(items) && !items.some(item => item.type === 'pageBreak')) continue;
                const { marker, ...rest } = paragraph;
                placed.push(k === first ? { ...paragraph, runs: items } : { ...rest, runs: items, numbering: null, firstLineIndent: 0, spaceBefore: 0 });
            }
            append(placed, after);
        }
        return placed;
    }

    /**
     * Whether a paragraph holds Track Changes revision marks (see PARAGRAPH_REVISION_ELEMENTS):
     * in its runs, its inline wrappers or its properties. The paragraphs of a text box anchored
     * in it are left to their own parse, and only the read branch of mc:AlternateContent counts.
     * @param {Element} element - The w:p element, or an element inside it
     * @returns {boolean}
     */
    hasRevisions(element) {
        if (JOINED_BY_ACCEPT.has(element)) return true;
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
                for (const ruby of readChildren(child).filter(el => el.namespaceURI === WORD_NS && el.localName === 'ruby')) {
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
                    const content = readChildren(child).filter(el => el.namespaceURI === WORD_NS);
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
        return fresh.map(element => FOREIGN_NAMES.get(element) || `w:${element.localName}`);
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
        // paragraph's own w:pPr, with a list item's level's indents among them (see listItem)
        const pPr = childElement(para, 'pPr');
        const style = this.paragraphStyle(pPr);
        const own = this.readParagraphProperties(pPr);
        const table = this.tableParagraph;
        const list = this.listItem(pPr, style);
        const layers = this.paragraphLayers(table, style, list, own);
        Object.assign(paragraph, layParagraphLayers(layers));
        for (const key of [...Object.keys(UNIT_MEASURES), 'plainMeasures']) delete paragraph[key];
        const rightToLeft = this.mirrorRightToLeft(paragraph);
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
        // before is written as a page break ahead of a body paragraph or table (see bodyPageBreakBefore).
        // Borders and shading are written as a table around a body paragraph, or reported (see writeParagraphBoxes).
        delete paragraph.outlineLevel;
        delete paragraph.pageBreakBefore;
        delete paragraph.borderEdges;
        const shading = paragraph.shading;
        delete paragraph.shading;
        // A frame isn't positioned: a drop cap is joined to the paragraph after it (see
        // parseParagraphAt), and a text frame is written in reading order and reported below
        const { frame, exactFrame } = paragraph;
        delete paragraph.frame;
        delete paragraph.exactFrame;

        // Tab stops: each layer adds to or clears the stops of the layers under it
        delete paragraph.tabs;
        const tabOperations = layers.flatMap(layer => layer.tabs || []);
        const tabStops = this.resolveTabStops(tabOperations);
        if (tabStops.length > 0) paragraph.tabStops = tabStops;

        if (list) {
            paragraph.numbering = list.numbering;
            this.listItems.set(paragraph, { numId: list.numbering.numId, direct: list.direct });
        }

        const display = !list && this.displayEquationAlignment(runs, style.run);
        if (display) paragraph.alignment = display;

        const stands = { ...givenIndents(paragraph), alignment: paragraph.alignment, framePlace: paragraph.framePlace };
        delete paragraph.framePlace;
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
        this.paragraphPlaces.set(paragraph, this.inDiscardedCell ? null : copyLocation(this.location));
        this.meetFloating(paragraph, runs, style.run);
        if (hidden.found) this.reportHidden(hidden.text);
        if (!this.pageNumber && !this.inDiscardedCell) this.pageNumber = paragraph.runs.find(item => item.type === 'pageField' && item.isNumber) || null;
        if (dropPageLabels(paragraph.runs) && !paragraph.numbering) {
            this.pageNumberParagraphs.add(paragraph);
            // The formatting of words that aren't written isn't lost
            for (const name of Object.keys(lost)) lost[name] = false;
        }
        separateEquations(paragraph.runs);
        // Space before a line that follows a page break, which the compatibility option w:suppressSpBfAfterPgBrk drops
        if (!inCell && paragraph.runs[0]?.type === 'pageBreak' && this.compatibility.has('suppressSpBfAfterPgBrk')) paragraph.spaceBefore = 0;

        // Small raised text is a superscript; any other is reported with the character spacing. Text over a dark paragraph or text box shading keeps that color.
        if (settleRaisedText(paragraph.runs)) lost.characterSpacing = true;
        if (shading) this.shadings.set(paragraph, shading);
        markBackdrop(paragraph.runs, shading || this.boxFill);

        // Content controls still showing their placeholder text, written as Word shows it (see
        // meetPlaceholders), in a paragraph that is converted: not one Word's Accept All removes
        const removed = removedByAccept(para, paragraph.runs);
        if (!removed) this.meetPlaceholders(para);
        if (!removed) for (const example of this.refreshedIn(para)) this.addFinding('boundControls', example);

        // An empty paragraph that only ends a section isn't numbered or counted: Word's own section
        // breaks after a list are in one (LibreOffice's tdf#97417)
        if (paragraph.numbering && sectionBreakOf(para) && (nothingLeft(paragraph.runs) || holdsOnlyPageBreaks(paragraph))) {
            paragraph.numbering = null;
        }
        // Where the list paragraph is, and what its marker needs if it is written as text (see assignListGroups)
        if (paragraph.numbering) {
            const marker = this.markerRun(pPr || para, style.run, list.definition);
            // Of an item that is hidden whole, with nothing after it to join, no marker is left either
            if (mark.hidden && !paragraph.runs.some(showsContent) && !this.nextBlockParagraph(para)) marker.hidden = true;
            markBackdrop([marker.item], shading || this.boxFill);
            this.listPlaces.set(paragraph.numbering, {
                location: copyLocation(this.location),
                discarded: this.inDiscardedCell,
                layout: this.textMarkerLayout(layers),
                run: marker,
                definition: list.definition
            });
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
        // Nor does a page break in a text box or frame of the body: between two texts it is a line break, as in
        // a header. (In a table cell the generator writes every page break as one, a note's are settled with it.)
        let onlyBreaks = false;
        if (!pageOfItsOwn && !inCell && !this.parsingNote && para.ownerDocument === this.document) {
            onlyBreaks = holdsOnlyPageBreaks(paragraph) && !paragraph.numbering;
            paragraph.runs = textBreaks(paragraph.runs);
            if (onlyBreaks) this.onlyBreaks.add(paragraph);
        }

        const isOwnColumn = !inTableCell(para) && !this.isInTextBox(para, null);
        if (!removed && !this.inDiscardedCell && !this.parsingNote && frame !== 'dropCap' && this.standsOffPage(stands, paragraph.runs, para, isOwnColumn)) {
            this.outOfSight.push({ blocks: [paragraph], location: copyLocation(this.location) });
        }

        // Links whose address the text doesn't show: the UDF has no links, so the address is lost.
        // A header's or footer's links resolve through that part's relationships.
        for (const example of this.unshownLinkAddresses(para, runs, style.run, this.partRelationships || this.relationships)) {
            this.addFinding('hyperlinks', example);
        }

        // Unaccepted changes: the paragraph is converted as if they were accepted
        if (this.hasRevisions(para)) this.addFinding('trackedChanges', shortExample(paragraphText(paragraph)));

        // Subscript text, written on the baseline (see parseRun)
        if (paragraph.runs.some(run => run.type === 'text' && run.subscript && run.text.trim() !== '')) this.addFinding('subscript', shortExample(paragraphText(paragraph)));

        // Double-struck text, written with a single strikethrough (see parseRun)
        if (lost.doubleStrike) this.addFinding('doubleStrikethrough', shortExample(paragraphText(paragraph)));

        // Underline styles other than single, written as a single underline (see parseRun)
        if (lost.underlineStyle) this.addFinding('underlineStyles', shortExample(paragraphText(paragraph)));

        // Character spacing, baseline position and scale, which aren't written (see parseRun). Word
        // lowers a drop cap's letter (w:position) to sit it on the lines it spans; the dropCaps note covers it.
        if (lost.characterSpacing && frame !== 'dropCap') {
            this.addFinding('characterSpacing', shortExample(paragraphText(paragraph)));
        }

        // Underlined, struck and highlighted tabs, which the generator draws with spaces (see UDFGenerator.drawnRuns)
        if (paragraph.runs.some(isDrawnTab)) this.addFinding('underlinedTabs', shortExample(paragraphText(paragraph)));

        // Character borders, text effects and emphasis marks, which aren't written (see parseRun)
        if (lost.characterBorder) this.addFinding('characterBorders', shortExample(paragraphText(paragraph)));
        if (lost.textEffects) this.addFinding('textEffects', shortExample(paragraphText(paragraph)));

        // Positional tabs are placed once the paragraph is known as written, joins included (see
        // settlePositionalTabs): only where the text width is the line's, not in a table cell or text box
        let positional = null;
        let lineHeight = null;
        if (paragraph.line > 0 && FIXED_LINE_RULES.includes(paragraph.lineRule) && frame !== 'dropCap') {
            lineHeight = { line: paragraph.line, lineRule: paragraph.lineRule, location: copyLocation(this.location), report: false };
            this.lineHeights.set(paragraph, lineHeight);
        }
        if (paragraph.runs.some(item => item.type === 'tab' && item.positional)) {
            positional = {
                location: copyLocation(this.location),
                measurable: !this.isInTextBox(para, null) && !inTableCell(para),
                report: false,
                lostTabStops: false
            };
            this.positionalTabPlaces.set(paragraph, positional);
        }

        // Tab stops, borders and shading the conversion loses, and line heights it approximates, with the paragraph's text as
        // the hint. A paragraph the generator doesn't write as one has no line height, stops, borders or shading to lose.
        // Nor does a drop cap: Word sizes its paragraph to the lines it spans (an exact line height), and
        // the dropCaps note covers it, joined to the paragraph after it or not (see parseParagraphAt).
        if (frame !== 'dropCap' && !onlyBreaks && paragraphIsWritten(paragraph, inCell)) {
            const edges = this.paragraphBorderEdges(style.paragraph, own, table);
            // Not a paragraph Word's Accept All removes, which isn't written
            if (!removed && (Object.values(edges).some(Boolean) || shading)) {
                const box = { edges, shading: shading || null, shadingShows: this.shadingShows(shading), example: shortExample(paragraphText(paragraph)), location: copyLocation(this.location), written: false };
                // Only a paragraph of the body itself can have a table around it
                if (pageOfItsOwn && !inTableCell(para) && !paragraph.numbering && !this.parsingNote) {
                    this.paragraphBoxes.set(paragraph, box);
                    this.bodyBoxes.push(box);
                } else {
                    this.reportLostBox(box);
                }
            }
            if (frame) this.placedApart.add(paragraph);
            if (frame === 'frame' && !this.pageNumberParagraphs.has(paragraph)) {
                const example = shortExample(paragraphText(paragraph));
                if (!exactFrame || removed || this.inDiscardedCell || this.isInTextBox(para, null)) this.addFinding('textFrames', example);
                // Not quoted if the frame hides a part of its text (see reportClippedText)
                else this.exactFrames.set(paragraph, { ...exactFrame, example, location: copyLocation(this.location), box: null });
            }
            if (rightToLeft && paragraphText(paragraph).trim() !== '') this.addFinding('rightToLeft', shortExample(paragraphText(paragraph)));
            // Reported once the paragraph's text is known, a join's included (see settleLineHeight), if it is written
            if (lineHeight) lineHeight.report = !this.pageNumberParagraphs.has(paragraph);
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
                this.marginIndentNotes.set(paragraph, { location: copyLocation(this.location), boxed: Object.values(edges).some(Boolean) || this.shadingShows(shading) });
            }
        }

        return paragraph;
    }

    /**
     * The list a paragraph is an item of, from its own w:numPr over its paragraph style chain's, each
     * value on its own. numId 0 switches numbering off, and a missing w:ilvl means level 0, except for a style
     * a level names (w:lvl/w:pStyle), whose level that is.
     * A numId with no w:num in a readable numbering part, or with no numbering part at all,
     * names no list: Word and LibreOffice draw no marker, so the paragraph isn't a list item.
     * @param {Element|null} pPr - The paragraph's w:pPr
     * @param {Object} style - Its paragraph style (see resolveStyle)
     * @returns {?{numbering: Object, direct: boolean, definition: ?Object, layers: Array<Object>}} numbering
     *   as the paragraph keeps it: level, numId and, if the list defines the level (definition, see
     *   parseLevel), its format (decimal for every number of a w:isLgl level but one written 01),
     *   lvlText, start, bullet and picture. direct: numbered by its own w:numId. layers: the style's paragraph
     *   properties, with the level's indents and tab stops where Word applies them: over the
     *   style's when the paragraph has its own w:numPr, else just under those of the style that names the list.
     */
    listItem(pPr, style) {
        const own = this.readNumberingProperties(pPr);
        const { numId, level: setLevel = 0 } = { ...style.numPr, ...own };
        const list = numId !== undefined ? this.numbering[numId] : undefined;
        // The level that names the style a list comes from is that style's, over the style's own w:ilvl
        // (ECMA-376 Part 1, 17.3.1.19 and 17.9.23)
        const linked = own.numId === undefined && own.level === undefined && !style.ownLevel && list
            ? Object.keys(list).find(key => list[key].style !== null && list[key].style === style.numberedBy) : undefined;
        const level = linked === undefined ? setLevel : Number(linked);
        if (numId === undefined || numId === '0' || (list === undefined && !this.numberingUnreadable)) return null;

        const numbering = { level, numId };
        const definition = (list || {})[level];
        const item = { numbering, direct: own.numId !== undefined, definition: definition || null, layers: [style.paragraph] };
        if (!definition) return item;
        numbering.format = shownNumberFormat(definition, definition.legal);
        numbering.lvlText = definition.lvlText;
        numbering.start = definition.start;
        for (const key of ['bullet', 'picture']) if (definition[key] !== undefined) numbering[key] = definition[key];
        const layer = { ...definition.layout.indents, tabs: definition.layout.tabs };
        const direct = own.numId !== undefined || own.level !== undefined;
        item.layers = direct || !style.aroundNumbering
            ? [style.paragraph, layer]
            : [style.aroundNumbering.under, layer, style.aroundNumbering.over];
        return item;
    }

    /**
     * The indents and tab stops of a list item whose marker is written as text, before its hanging
     * indent is settled (see placeTextMarker)
     * @param {Array<Object>} layers - Its paragraph properties, outermost first, its level's among them
     * @returns {{leftIndent?: number, rightIndent?: number, firstLineIndent?: number, tabStops: Array<Object>}}
     */
    textMarkerLayout(layers) {
        const merged = layParagraphLayers(layers);
        this.mirrorRightToLeft(merged);
        const layout = levelLayout(merged).indents;
        this.clampMarginIndents(layout);
        layout.tabStops = this.resolveTabStops(layers.flatMap(layer => layer.tabs || []));
        return layout;
    }

    /**
     * The text item (without its text) of a list marker written as text: Word gives the marker the
     * paragraph mark's formatting, with the level's own (w:lvl/w:rPr) over it. One in a symbol
     * font is written in the mark's font, as a run's text is (see parseRun).
     * @param {Element} markElement - The paragraph's w:pPr, or the w:p without one
     * @param {Object} styleRun - Run properties from the paragraph's style (see resolveStyle)
     * @param {?Object} definition - The level (see parseLevel)
     * @returns {{item: Object, caps: boolean, hidden: boolean, lang: string}} caps: the marker shows in
     *   capitals; hidden: the level hides it; lang: the language of its number words
     */
    markerRun(markElement, styleRun, definition) {
        const named = definition && definition.runStyle ? this.resolveStyle('character', definition.runStyle).run : {};
        const levelRun = definition ? { ...named, ...definition.run } : {};
        const mark = this.parseRunFormatting(markElement, styleRun);
        const { hidden, caps, smallCaps, lang, vertAlign, doubleStrike, underlineStyle, hAnsiFontFamily, shading, highlight, ...item } =
            { ...mark, ...levelRun };
        // Word 2010's text fill is drawn over the color (see readRunProperties)
        settleTextFill(item);
        settleSqueezedText(item, definition ? definition.lvlText.length : 0);
        for (const key of [...REPORTED_RUN_PROPERTIES, ...Object.keys(COMPLEX_SCRIPT_PROPERTIES), 'rightToLeft', 'complexScript']) delete item[key];
        if (highlight || shading) item.background = highlight || shading;
        if (!item.color) delete item.color;
        if (doubleStrike) item.strike = true;
        if (vertAlign === 'superscript') item.superscript = true;
        // Word doesn't underline a bullet
        if (definition && definition.format === 'bullet') item.underline = false;
        if (isSymbolFont(item.fontFamily)) {
            item.fontFamily = isSymbolFont(mark.fontFamily) ? this.textFontFamily(markElement, styleRun) : mark.fontFamily;
        }
        return { item, caps: Boolean(caps || smallCaps), hidden: levelRun.hidden === true, lang: lang || '' };
    }

    /**
     * Decide how each list paragraph's marker is written, in the order the paragraphs are written:
     * the header's, the footer's, then the body's, table cells and text boxes included. The header,
     * the footer, the body and the text boxes together each count on their own, as LibreOffice numbers
     * them; Word too counts only the items of the story a paragraph is in (MS-DOC, 2.4.6.4).
     *
     * The markers Word shows are worked out first (see countListItem). A UDF list (ListId)
     * counts by itself, from 1 at each level and again from 1 under each shallower item, so the items
     * are then divided into groups (see groupListItems), and a group whose every marker the UDF
     * draws exactly keeps its list attributes. In any other group every marker is written as text
     * (see placeTextMarker), so automatic and written numbers never mix in one list, and reported as
     * listNumbersAsText. A marker that is neither (a picture bullet, a symbol without a character, a number
     * format that isn't known, a level its list doesn't define) is approximated and reported as listMarkers.
     *
     * Paragraphs that aren't written with a marker count nothing: a paragraph in a cell a vertical
     * merge writes empty, and those a hidden paragraph mark joins to the one before, whose numbering is
     * written instead. Word's Accept All removals are already left out.
     * @param {{header: Array<Object>|null, footer: Array<Object>|null}} headersFooters - Their paragraphs
     * @param {Array<Object>} elements - The body's blocks
     */
    assignListGroups(headersFooters, elements) {
        const letterheads = new Set([...this.letterheads.values()].flat());
        const collect = (blocks, inCell, items, inBox = false) => {
            for (const block of blocks) {
                const inTextBox = inBox || this.textBoxBlocks.has(block);
                if (block.type === 'paragraph' && block.numbering) {
                    const place = this.listPlaces.get(block.numbering);
                    if (place && !place.discarded && paragraphIsWritten(block, inCell)) {
                        items.push({ paragraph: block, numbering: block.numbering, place, inTextBox });
                    }
                }
                if (block.type !== 'table') continue;
                for (const row of block.rows) {
                    for (const cell of row.cells) collect(cell.blocks || cell.paragraphs, true, items, inTextBox);
                }
            }
            return items;
        };
        for (const blocks of [...headersFooters, elements.filter(block => !letterheads.has(block))]) {
            if (!blocks) continue;
            const items = collect(blocks, false, []);
            this.groupListItems(items.filter(item => !item.inTextBox));
            this.groupListItems(items.filter(item => item.inTextBox));
            for (const item of items) this.writeListMarker(item);
        }
    }

    /**
     * Write the markers of the lists in footnotes or endnotes as text: a note's paragraphs are
     * moved to the end of a page or the document, and start with the note's own number. The notes
     * count apart from the body, in the order they are referred to; what the markers report goes with the
     * note's other findings, once per reference.
     * @param {'footnote'|'endnote'} type - The kind of note
     */
    assignNoteMarkers(type) {
        const counts = emptyListCounts();
        const notes = this.noteParagraphs[type];
        const written = new Set();
        for (const reference of this.document.getElementsByTagNameNS(WORD_NS, `${type}Reference`)) {
            const id = reference.getAttribute('w:id');
            if (written.has(id) || !Object.hasOwn(notes, id) || isDeletedRun(reference, this.document) || !this.isInReadBranch(reference)) continue;
            written.add(id);
            for (const paragraph of notes[id]) {
                const { numbering, place, items, layout } = paragraph;
                if (!numbering) continue;
                const marker = this.countListItem(numbering, place, counts);
                // A level that shows nothing still counts and sets the layout, but has no marker to write
                paragraph.marker = this.placeTextMarker(layout, marker, place, paragraph.mark ? [paragraph.mark, ...items] : items) || [];
                // Cut off with its paragraph
                if (UNSEEN_ITEMS.has(items.find(item => item.type === 'text'))) for (const item of paragraph.marker) UNSEEN_ITEMS.add(item);
                if (hidesMarkerWords(place, numbering)) {
                    this.unseenWords.read([{ text: numbering.lvlText, isSeen: false }]);
                    this.noteFindings[type][id].push(['hiddenText', '']);
                }
                this.noteFindings[type][id].push(...settleSight(paragraph.marker, '#FFFFFF', this.onPictures).map(code => [code, '']));
                const text = paragraphText({ runs: items });
                if (marker.lost) this.noteFindings[type][id].push(['listMarkers', shortExample(text)]);
                else if (marker.text) this.noteFindings[type][id].push(['listNumbersAsText', shortExample(`${marker.text} ${text}`)]);
            }
        }
    }

    /**
     * Count a list paragraph as Word does, and give the marker it shows. Word keeps
     * one count for all the lists (w:num) of an abstract numbering, so a list that uses the abstract
     * numbering of an earlier one continues its numbers; a paragraph at a level its list doesn't
     * define counts on its own, with the other such paragraphs of its list. An item's number is one more than the one before
     * it at its level, or the level's start where that count begins: for the level's first item, after a
     * shallower item (w:lvlRestart narrows which; 0 is none, MS-OI29500, 17.9.10), and at
     * the first item at a level its list restarts (w:startOverride). Items without a number
     * (numFmt none), bullets and empty paragraphs count too (MS-DOC, 2.4.6.4).
     * @param {Object} numbering - The paragraph's numbering
     * @param {Object} place - See listPlaces
     * @param {{counters: Map, met: Set}} counts - The counts of the part being written (see emptyListCounts)
     * @returns {{counter: string, value: number, begins: boolean, restarted: boolean, text: string, lost: boolean}}
     *   begins: the count at its level starts here; restarted: because its list restarts it; text is
     *   '' when Word shows no marker; lost: Word shows one that can't be written exactly
     */
    countListItem(numbering, place, counts) {
        const { numId, level, format } = numbering;
        const known = format !== undefined ? this.listCounters.get(numId) : undefined;
        const { counter, restarts } = known || { counter: `list:${numId}`, restarts: new Set() };
        const levels = known ? this.numbering[numId] : {};
        if (!counts.counters.has(counter)) counts.counters.set(counter, new Map());
        const running = counts.counters.get(counter);

        const first = `${counter} ${numId} ${level}`;
        const restarted = restarts.has(level) && !counts.met.has(first);
        counts.met.add(first);
        const start = levels[level] ? levels[level].start : 1;
        const begins = restarted || !running.has(level);
        const value = begins ? start : running.get(level) + 1;
        running.set(level, value);
        for (const deeper of [...running.keys()]) {
            if (deeper <= level) continue;
            const restart = levels[deeper] ? levels[deeper].restart : undefined;
            if (level < (restart === undefined ? deeper : restart)) running.delete(deeper);
        }

        const marker = { counter, value, begins, restarted, text: '', lost: format === undefined };
        if (format === undefined) marker.text = `${value}.`;
        else if (listMarkerShown(numbering) && !place.run.hidden) Object.assign(marker, this.listMarkerText(numbering, running, place.run));
        return marker;
    }

    /**
     * The marker Word shows for an item of a defined level: its level text, each %n
     * in it replaced by the number of level n, in that level's format. A level that has no
     * item yet is shown at its start value. A bullet's level text is literal (MS-OI29500, 17.9.17).
     * @param {Object} numbering - The paragraph's numbering
     * @param {Map<number, number>} running - The count of each level, this item's included
     * @param {{caps: boolean, lang: string}} run - See markerRun
     * @returns {{text: string, lost: boolean}}
     */
    listMarkerText({ numId, level, format, lvlText, bullet, picture }, running, { caps, lang }) {
        if (format === 'bullet') {
            // A private use character has no meaning outside its own font
            const drawn = !picture && bullet.trim() !== '' && !/[\uE000-\uF8FF]/.test(bullet);
            return { text: drawn ? bullet : BULLET_TYPES.BULLET_TYPE_ELLIPSE[0], lost: !drawn };
        }
        const levels = this.numbering[numId];
        let lost = false;
        const text = lvlText.replace(/%([1-9])/g, (_, number) => {
            const definition = levels[number - 1] || { format: 'decimal', start: 1 };
            const value = running.has(number - 1) ? running.get(number - 1) : definition.start;
            const shown = listNumberText(value, shownNumberFormat(definition, levels[level].legal), definition.pattern, lang);
            if (!shown.exact) lost = true;
            return shown.text;
        });
        if (!caps) return { text, lost };
        return { text: !lang || lang.toLowerCase().startsWith('tr') ? text.toLocaleUpperCase('tr-TR') : text.toUpperCase(), lost };
    }

    /**
     * Divide a part's list items into the groups the UDF counts (ListId), adding to each item its marker
     * (see countListItem) and its group. The items of one Word count (its lists are one list to the
     * reader) make one group, until the count starts at level 0 again (Restart at), or a count
     * starts at 1 that the group would go on with, as under an unnumbered heading, which the UDF doesn't see:
     * a new ListId then starts at 1 too, unless a shallower numbered item of the group is still counting.
     * Whether a bulleted item starts the numbers below it again in the editor is unverified, so both
     * readings are counted (counts: it does; numbers: it doesn't) and a number has to be right in each.
     * An item without a marker is in no group, nor is a level without a number (numFmt none), whose
     * text is always written as text. exact says whether the UDF draws every marker of a group as Word
     * does: its number, and its form (see listNumberType and bulletType). Letters past z are
     * doubled in Word (aa, bb), which isn't known of the editor, so they aren't exact, and nor are small
     * letters and Roman numerals that All Caps or Small Caps shows in capitals.
     * @param {Array<{paragraph: Object, numbering: Object, place: Object}>} items - In the order written
     */
    groupListItems(items) {
        const counts = emptyListCounts();
        const groups = new Map();
        for (const item of items) {
            const { numbering, place } = item;
            const { level, format, numId } = numbering;
            const marker = this.countListItem(numbering, place, counts);
            item.marker = marker;
            if (marker.text === '' || format === 'none') continue;

            const numbered = format !== 'bullet';
            let group = groups.get(marker.counter);
            const reachesOne = group && advanceCounts(group.counts, level) === 1 && advanceCounts(group.numbers, level) === 1;
            const again = numbered && marker.begins && marker.value === 1 && group && !reachesOne && ![...group.numbers.keys()].some(other => other < level);
            if (!group || again || (marker.restarted && level === 0)) {
                group = { numId, counts: new Map(), numbers: new Map(), exact: true };
                groups.set(marker.counter, group);
            }
            item.group = group;
            const number = advanceCounts(group.counts, level, true);
            if (!numbered) {
                // A bullet that can't be drawn either way keeps its list
                if (!marker.lost && bulletType(numbering.bullet) === null) group.exact = false;
                continue;
            }
            const drawn = advanceCounts(group.numbers, level, true) === marker.value && number === marker.value;
            const letters = format === 'lowerLetter' || format === 'upperLetter';
            const capitals = place.run.caps && (format === 'lowerLetter' || format === 'lowerRoman');
            // A number format that isn't known is written as decimal
            const type = listNumberType(marker.lost ? { ...numbering, format: 'decimal' } : numbering);
            if (!drawn || (format !== undefined && type === null) || (letters && number > LETTER_COUNT) || capitals) group.exact = false;
        }
    }

    /**
     * Write a list item's marker as groupListItems decided, and report it
     * @param {{paragraph: Object, numbering: Object, place: Object, marker: Object, group: ?Object}} item
     */
    writeListMarker({ paragraph, numbering, place, marker, group }) {
        const text = paragraphText(paragraph);
        const automatic = group && group.exact;
        if (hidesMarkerWords(place, numbering)) this.reportHidden(numbering.lvlText, place.location);
        if (automatic) {
            if (group.id === undefined) group.id = this.newListId(group.numId);
            numbering.listId = group.id;
        } else {
            numbering.asText = true;
            paragraph.marker = this.placeTextMarker(paragraph, marker, place, paragraph.runs);
        }
        if (marker.lost) this.addFinding('listMarkers', shortExample(text), place.location);
        else if (!automatic && marker.text) {
            this.addFinding('listNumbersAsText', shortExample(`${marker.text} ${text}`), place.location);
        } else if (automatic && this.markerFormattingLost(paragraph, numbering, place)) {
            this.addFinding('listMarkerFormatting', shortExample(`${marker.text} ${text}`), place.location);
        }
    }

    /**
     * Whether Word draws an automatic list item's marker in formatting its text doesn't start with, such
     * as a bold red number before plain text. The UDF has no attribute for a marker's formatting. It
     * is lost when the marker has formatting the text lacks, or the level turns off formatting the
     * text has or sets a size at least a point away from the text's. A marker that is only plain before formatted text, because its paragraph mark is, isn't
     * counted: Word leaves the mark plain whenever just the words are formatted. Of a bullet only the color and the
     * background count: its weight and size barely show, and Word sets them on its own.
     * @param {Object} paragraph - The parsed paragraph
     * @param {Object} numbering - Its numbering
     * @param {{run: {item: Object}, definition: ?Object}} place - See listPlaces
     * @returns {boolean}
     */
    markerFormattingLost(paragraph, numbering, { run: { item }, definition }) {
        const text = paragraph.runs.find(run => run.text && run.text.trim() !== '') || {};
        const level = definition ? definition.run : {};
        const color = run => (run.color || '#000000').toLowerCase();
        const background = run => (run.background || '').toLowerCase();
        if (color(item) !== color(text) && (item.color || level.color !== undefined)) return true;
        if (background(item) !== background(text) && item.background) return true;
        if (numbering.format === 'bullet') return false;
        if (level.fontSize && Math.abs(level.fontSize - (text.fontSize || 12)) >= 1) return true;
        return ['bold', 'italic', 'underline', 'strike', 'superscript'].some(name =>
            Boolean(item[name]) !== Boolean(text[name]) && (item[name] || level[name] !== undefined));
    }

    /**
     * Lay a list paragraph out for a marker written as text, and give the marker's items: the
     * marker, then what Word puts after it (w:suff), a tab to the hanging indent, a space or nothing. A
     * space takes a tab's place where a tab wouldn't reach the hanging indent: in a centered or right-aligned
     * paragraph, and in one whose stops are its positional tabs' (see placePositionalTabs).
     * A marker the level aligns to end, or be centered, where the first line starts (w:lvlJc) starts
     * that much further left, by its estimated width.
     * Without a marker, the first line starts where the tab would have brought it, except at a level
     * without a number (numFmt none), whose first line hangs like a body paragraph's.
     * @param {Object} layout - The parsed paragraph or note layout, given the indents and tab stops
     *   of a paragraph that isn't an automatic list item
     * @param {{text: string}} marker - See countListItem
     * @param {{layout: Object, run: Object, definition: ?Object}} place - See listPlaces
     * @param {Array<Object>} items - The paragraph's parsed items
     * @returns {?Array<Object>} Parsed items, null when Word shows no marker
     */
    placeTextMarker(layout, marker, { layout: { tabStops, ...indents }, run, definition }, items) {
        const { suffix, justify, format } = definition || { suffix: 'tab' };
        for (const key of ['leftIndent', 'rightIndent', 'firstLineIndent']) delete layout[key];
        Object.assign(layout, indents);
        const aligned = ['center', 'right', 'end'].includes(layout.alignment === 'justify' ? '' : layout.alignment);
        const tab = suffix === 'tab' && !aligned && !layout.positionalTabStops;
        const hang = Math.max(layout.cutHang || 0, -layout.firstLineIndent || 0);
        let shift = 0;
        if (hang > 0) {
            const width = marker.text.length * (run.item.fontSize || 12) * MARKER_CHARACTER_WIDTH;
            const share = ['right', 'end'].includes(justify) ? 1 : justify === 'center' ? 0.5 : 0;
            shift = Math.round(width * share * 10) / 10;
            if (layout.firstLineIndent < 0) layout.firstLineIndent = Math.round((layout.firstLineIndent - shift) * 10) / 10;
            // The marker's shift may be what takes the line past the margin
            if (hang + shift > (layout.leftIndent || 0)) layout.cutHang = hang;
            if (marker.text === '' && tab && !run.hidden && format !== 'none') {
                layout.firstLineIndent = 0;
                delete layout.cutHang;
            }
        }
        if (!layout.positionalTabStops) {
            delete layout.tabStops;
            if (tabStops.length > 0) layout.tabStops = [...tabStops];
        }
        // With w:doNotUseIndentAsNumberingTabStop, the marker's tab goes on to the next real stop
        this.hangingIndent(layout, !['noTabHangInd', 'doNotUseIndentAsNumberingTabStop'].some(option => this.compatibility.has(option)));
        if (marker.text === '') {
            this.settleLabelStop(layout, items);
            return null;
        }
        const text = suffix === 'space' || (suffix === 'tab' && !tab) ? `${marker.text} ` : marker.text;
        // The tab has the marker's font and size, so it doesn't raise the line
        const { fontFamily, fontSize } = run.item;
        const placed = [{ ...run.item, text }, ...(tab ? [{ type: 'tab', fontFamily, fontSize }] : [])];
        this.settleLabelStop(layout, [...placed, ...items], shift);
        return placed;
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
     * Turn a right-to-left paragraph's layout (w:bidi) into the left-to-right one the UDF has: Word reads
     * its left and right, in w:jc and w:ind, as the start and end of its lines, so the paragraph
     * stands at the right margin unless it is centered, justified or set to the end. Its first line
     * starts at the right too, where a first-line or hanging indent can't be written: it is left out.
     * Run once the paragraph's layers are merged, before clampMarginIndents.
     * @param {Object} paragraph - Merged paragraph properties (see readParagraphProperties)
     * @returns {boolean} Whether it is right-to-left
     */
    mirrorRightToLeft(paragraph) {
        const { rightToLeft, leftIndent, rightIndent } = paragraph;
        delete paragraph.rightToLeft;
        if (!rightToLeft) return false;
        paragraph.alignment = { left: 'right', right: 'left' }[paragraph.alignment || 'left'] || paragraph.alignment;
        for (const key of INDENT_PROPERTIES) delete paragraph[key];
        if (rightIndent !== undefined) paragraph.leftIndent = rightIndent;
        if (leftIndent !== undefined) paragraph.rightIndent = leftIndent;
        return true;
    }

    /**
     * Bring a paragraph Word pulls into the page margin (a negative left or right indent, which
     * dragging the ruler's indent markers past the margin gives) back to the margin: a negative
     * side indent becomes 0. The format's indents aren't negative, and how the UYAP editor would
     * draw a negative paragraph inset is unverified. Where the left indent was negative, the first
     * line keeps its place from the margin when that is at or right of it, and starts at the margin
     * otherwise: with L the left indent and F the first-line indent, it is written at max(L + F, 0),
     * summed in twips before rounding (w:left="-567" w:firstLine="1134" starts 567 twips, 28.4 pt, in).
     * Tab stops are measured from the margin, so they stay where they are. A side less than half a
     * point in the margin gives no note.
     * Every paragraph's first line is placed the same way: where it starts is summed in twips and
     * rounded as a tab stop's position is, so that a line starting at a stop is never written just
     * before it, where its tab would hardly move.
     * Run before hangingIndent, which then sees no negative left indent. The exact twips
     * readParagraphProperties keeps for this (leftIndentTwips, firstLineIndentTwips) are removed. A hanging
     * indent that reaches past the margin leaves its width in points (cutHang) until settleLabelStop.
     * @param {Object} paragraph - The parsed paragraph or note layout, its indents resolved
     * @returns {boolean} Whether a side indent was moved by a whole point or more (marginIndents)
     */
    clampMarginIndents(paragraph) {
        const { leftIndentTwips, firstLineIndentTwips } = paragraph;
        delete paragraph.leftIndentTwips;
        delete paragraph.firstLineIndentTwips;
        const exact = (twips, points) => (Number.isFinite(twips) ? twips : (points || 0) * 20);
        const left = exact(leftIndentTwips, paragraph.leftIndent);
        const first = exact(firstLineIndentTwips, paragraph.firstLineIndent);
        const start = twipsToTenths(left + first);
        // A first line that hangs past the margin, which is cut there, still has its text at the hang's width (see settleLabelStop)
        if (-first > Math.max(left, 0)) paragraph.cutHang = twipsToTenths(-first);
        // One that rounds to 0 points moved nothing worth a note
        let moved = Math.round(left / 20) < 0;
        if (left < 0) {
            paragraph.leftIndent = 0;
            paragraph.firstLineIndent = Math.max(start, 0);
        } else if (paragraph.firstLineIndent) {
            paragraph.firstLineIndent = Math.round((start - twipsToTenths(left)) * 10) / 10 || 0;
        }
        const right = paragraph.rightIndent || 0;
        if (right < 0) {
            paragraph.rightIndent = 0;
            if (Math.round(right) < 0) moved = true;
        }
        return moved;
    }

    /**
     * Settle a paragraph's hanging indent (a negative firstLineIndent, see readParagraphProperties).
     * A list paragraph keeps no first-line indent, as before: its ListLevel drives the editor's
     * list indentation, and how that combines with a negative FirstLineIndent is unverified.
     * Any other paragraph keeps it, clamped so that the first line starts no further left than
     * the margin, and gets the tab stop Word implies at the left indent, beside its own stops: a
     * left stop without a leader, unless one of its own stops is at that position.
     * List paragraphs are those with numbering whose level is a list (format other than none) and
     * whose marker isn't written as text.
     * @param {Object} paragraph - The parsed paragraph, with its numbering and tabStops resolved
     * @param {boolean} [impliedStop] - Whether Word implies that stop: not with the compatibility option w:noTabHangInd
     */
    hangingIndent(paragraph, impliedStop = !this.compatibility.has('noTabHangInd')) {
        if (!(paragraph.firstLineIndent < 0)) return;
        const numbering = paragraph.numbering;
        if (numbering && numbering.format !== 'none' && !numbering.asText) {
            paragraph.firstLineIndent = 0;
            return;
        }

        const leftIndent = Math.max(paragraph.leftIndent || 0, 0);
        paragraph.firstLineIndent = Math.max(paragraph.firstLineIndent, -leftIndent) || 0;
        if (paragraph.firstLineIndent === 0 || !impliedStop) return;

        const stops = paragraph.tabStops || [];
        if (stops.some(({ position }) => position === leftIndent)) return;
        paragraph.tabStops = [...stops, { position: leftIndent, alignment: 0, leader: 0 }]
            .sort((a, b) => a.position - b.position);
    }

    /**
     * Give the tab after a hanging paragraph's label the stop it lost where the hang was cut at the margin
     * (see clampMarginIndents). The line starts at the margin instead of left of it, so a label that
     * reached to the left indent, such as "1-)", may now end past it, and its tab would go to
     * the paragraph's next stop: that of the amounts at the right margin, say. A left stop at the
     * width of the hang keeps the text as far from the start of its label as in Word. Nothing changes where
     * the label ends before the left indent anyway, where no label stands before the first tab, or
     * where a line after a line break has a tab that would stop there instead of further on.
     * @param {Object} layout - The parsed paragraph or note layout, its hanging indent settled
     * @param {Array<Object>} items - Its parsed items, a marker written as text included
     * @param {number} [shift] - How much further left a right-aligned or centered marker makes the
     *   line start, in points: room the label may need, too
     */
    settleLabelStop(layout, items, shift = 0) {
        const { cutHang } = layout;
        delete layout.cutHang;
        const leftIndent = layout.leftIndent || 0;
        const columns = [cutHang || 0, cutHang + shift || 0].filter(column => column > leftIndent);
        if (columns.length === 0 || layout.positionalTabStops) return;

        // What stands before the first tab of each line that has one, and how wide it may be
        const labels = [];
        let line = [];
        let lines = 1;
        let tabbed = false;
        for (const item of items) {
            if (item.type === 'break' || item.type === 'pageBreak') {
                line = [];
                lines++;
                tabbed = false;
            } else if (item.type !== 'tab') {
                if (!this.floatingImages.has(item)) line.push(item);
            } else if (!tabbed) {
                tabbed = true;
                const widths = line.map(estimatedWidth);
                labels.push({
                    line: lines, shown: line.some(other => other.type !== 'text' || other.text.trim() !== ''),
                    least: widths.reduce((sum, { least }) => sum + least, 0), most: widths.reduce((sum, { most }) => sum + most, 0)
                });
            }
        }
        const [label, ...others] = labels;
        if (!label || label.line !== 1 || !label.shown || label.most <= leftIndent) return;
        const position = columns.find(column => label.most <= column) || columns[columns.length - 1];
        // A label wider than that passes it, as it passes the left indent in Word
        if (label.least >= position) return;
        const stops = layout.tabStops || [];
        if (others.some(other => leftIndent + other.least < position) || stops.some(stop => stop.position === position)) return;
        layout.tabStops = [...stops, { position, alignment: 0, leader: 0 }].sort((a, b) => a.position - b.position);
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
                    const text = NOTE_WHITESPACE_ELEMENTS.includes(child.localName) ? ' ' : runChildText(child, formatting);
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
        return readChildren(run).filter(child => child.namespaceURI === WORD_NS || isExtendedSymbol(child)).flatMap(child => {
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
                return readChildren(run).map(child => runChildText(child, formatting)).join('');
            })
            .join('');
        const base = text(childElement(ruby, 'rubyBase'), true).trim();
        if (base === '') return null;
        const guide = text(childElement(ruby, 'rt'), false).trim();
        // The guide text isn't written, so nothing else tells whether it can be seen
        for (const run of childElement(ruby, 'rt') ? this.paragraphRuns(childElement(ruby, 'rt')).filter(({ namespaceURI }) => namespaceURI === WORD_NS) : []) {
            const formatting = this.parseRunFormatting(run, paragraphRun);
            const item = { type: 'text', text: readChildren(run).map(child => runChildText(child, formatting)).join(''), ...formatting };
            settleSight([item], this.backgroundFill || '#FFFFFF', this.onPictures);
            this.unseenWords.read([{ text: item.text, isSeen: !formatting.hidden && !UNSEEN_ITEMS.has(item) }]);
        }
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
            return readChildren(run).map(child => child.localName === 'ruby' ? rubyText(child)
                : formatting.hidden ? ''
                    : child.localName === 'tab' || child.localName === 'ptab' ? ' ' : runChildText(child, formatting)).join('');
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
     * Write into a part's content controls bound to a data store (w:dataBinding) the value the
     * store holds, as Word does when it opens the document: a program that fills in a template may
     * replace only the store, leaving another case's text in the control. Only plain text, date,
     * drop-down and combo box controls whose content is one run of text or more in one paragraph are
     * written, in the formatting of their first run, or of the control when that is its placeholder.
     * A control whose path or store can't be read keeps its text, and so does one whose node is
     * empty or whose value can't be shown the control's way. Each control whose text and stored value
     * differ is kept for its boundControls finding (see refreshedIn).
     * @param {Document} doc - A parsed part, before its runs are read
     */
    async refreshBoundControls(doc) {
        for (const sdt of Array.from(doc.getElementsByTagNameNS(WORD_NS, 'sdt'))) {
            const properties = childElement(sdt, 'sdtPr');
            const binding = properties && Array.from(properties.children).find(el => el.localName === 'dataBinding');
            const kind = properties && ['text', 'date', 'dropDownList', 'comboBox'].map(name => childElement(properties, name)).find(Boolean);
            const content = childElement(sdt, 'sdtContent');
            if (!binding || !kind || !content || content.getElementsByTagNameNS(WORD_NS, 'sdt').length > 0) continue;
            const attribute = name => binding.getAttributeNS(binding.namespaceURI, name) || '';
            const stored = await this.storedValue(attribute('storeItemID'), attribute('xpath'), attribute('prefixMappings'));
            if (stored === null) continue;

            const runs = Array.from(content.getElementsByTagNameNS(WORD_NS, 'r')).filter(run => !isDeletedRun(run, content));
            const plain = run => Array.from(run.children).every(child => child.namespaceURI === WORD_NS && ['rPr', 't', 'br', 'tab'].includes(child.localName));
            if (runs.length === 0 || !runs.every(plain) || content.getElementsByTagNameNS(WORD_NS, 'p').length > 1) continue;
            const textOf = nodes => nodes.map(run => Array.from(run.children)
                .map(child => (child.localName === 't' ? wordText(child) : child.localName === 'rPr' ? '' : ' ')).join('')).join('');
            const tidy = text => text.replace(/\s+/g, ' ').trim();
            const shown = textOf(runs);
            const value = controlText(kind, stored);
            const placeholder = childElement(properties, 'showingPlcHdr');
            const isPlaceholder = Boolean(placeholder) && this.isOn(placeholder);
            if (tidy(value === null ? stored : value) === tidy(shown) || (isPlaceholder && tidy(stored) === '')) continue;
            const names = [shown, value === null ? stored : value].map(text => shortExample(tidy(text)));
            // A date the store and the control agree on is only written differently
            if (value === null && kind.localName === 'date' && stored.slice(0, 10) === (kind.getAttribute('w:fullDate') || '').slice(0, 10)) continue;
            this.refreshedControls.set(sdt, isPlaceholder ? names[1] : `${names[0]} → ${names[1] || '""'}`);
            if (value === null || tidy(value) === '') continue;

            const [first, ...others] = runs;
            for (const child of Array.from(first.children)) if (child.localName !== 'rPr') child.remove();
            value.split(/\r\n?|\n/).forEach((line, i) => {
                const create = name => doc.createElementNS(WORD_NS, first.prefix ? `${first.prefix}:${name}` : name);
                if (i > 0) first.appendChild(create('br'));
                const t = create('t');
                t.setAttribute('xml:space', 'preserve');
                t.textContent = line;
                first.appendChild(t);
            });
            for (const run of others) run.remove();
            if (isPlaceholder) {
                placeholder.remove();
                const old = childElement(first, 'rPr');
                if (old) old.remove();
                const own = childElement(properties, 'rPr');
                if (own) first.insertBefore(own.cloneNode(true), first.firstChild);
            }
        }
    }

    /**
     * The examples of the bound content controls in or around a paragraph whose stored value isn't
     * the text they showed (see refreshBoundControls), each given once
     * @param {Element} para - The w:p element
     * @returns {Array<string>}
     */
    refreshedIn(para) {
        if (this.refreshedControls.size === 0 || this.inDiscardedCell || this.parsingNote) return [];
        const examples = [];
        for (const [sdt, example] of this.refreshedControls) {
            if (!para.contains(sdt) && !sdt.contains(para)) continue;
            examples.push(example);
            this.refreshedControls.delete(sdt);
        }
        return examples;
    }

    /**
     * The text of the node a content control is bound to: in the custom XML part, or the document
     * properties, its store id names, along a plain path of elements and at most one attribute, such as
     * /ns0:dosya[1]/ns0:davaci[1]
     * @param {string} storeId - w:storeItemID; without one, the first store with the node
     * @param {string} path - w:xpath
     * @param {string} mappings - w:prefixMappings, e.g. xmlns:ns0='urn:dosya'
     * @returns {Promise<string|null>} null when the store, the path or the node can't be read, or the
     *   node holds elements
     */
    async storedValue(storeId, path, mappings) {
        if (!this.dataStores || this.dataStores.zip !== this.zip) this.dataStores = { zip: this.zip, stores: await this.readDataStores() };
        const prefixes = {};
        for (const [, prefix, , uri] of mappings.matchAll(/xmlns:([^\s=]+)\s*=\s*(["'])(.*?)\2/g)) prefixes[prefix] = transitionalName(uri);
        const steps = path.trim().replace(/\/text\(\)$/, '').split('/');
        if (steps.shift() !== '' || steps.length === 0) return null;
        const id = storeId.trim().toUpperCase();
        for (const store of this.dataStores.stores.filter(candidate => id === '' || candidate.id === id)) {
            let node = store.root.ownerDocument;
            for (const [i, step] of steps.entries()) {
                const match = /^(@?)(?:([^\s:/@[\]()*]+):)?([^\s:/@[\]()*]+)(?:\[(\d+)\])?$/.exec(step.trim());
                if (!match || (match[2] && !(match[2] in prefixes))) return null;
                const [, isAttribute, prefix, name, position = '1'] = match;
                const namespace = prefix ? prefixes[prefix] : null;
                if (isAttribute) {
                    if (i !== steps.length - 1) return null;
                    const owner = node;
                    node = owner.hasAttributeNS && owner.hasAttributeNS(namespace, name) ? { textContent: owner.getAttributeNS(namespace, name) } : null;
                } else {
                    node = Array.from(node.children).filter(el => (el.namespaceURI || null) === (namespace || null) &&
                        el.localName === name)[Number(position) - 1] || null;
                }
                if (!node) break;
            }
            if (node) return node.children && node.children.length > 0 ? null : node.textContent || '';
        }
        return null;
    }

    /**
     * The package's data stores: its custom XML parts, each by the id in its properties part, and
     * the document properties by their fixed ids
     * @returns {Promise<Array<{id: string, root: Element}>>}
     */
    async readDataStores() {
        const stores = [];
        // A store that can't be read whole leaves its controls their text, so it isn't reported
        const rootOf = async path => {
            const file = this.partFile(path);
            const doc = file && await this.readXmlDocument(file, { repair: false });
            return doc && doc.documentElement;
        };
        const read = async (path, id) => {
            const root = await rootOf(path);
            if (root) stores.push({ id: id.toUpperCase(), root });
        };
        const parts = Object.values(this.relationships).filter(rel => rel.type === `${PART_RELATIONSHIP_TYPE}customXml` && rel.path);
        for (const { path } of parts) {
            try {
                const properties = Object.values(await this.readRelationships(path))
                    .find(rel => rel.type === `${PART_RELATIONSHIP_TYPE}customXmlProps` && rel.path);
                const item = properties && await rootOf(properties.path);
                const id = item && Array.from(item.attributes).find(attribute => attribute.localName === 'itemID');
                await read(path, id ? id.value : '');
            } catch (error) {
                rethrowFatal(error);
                console.warn(`Could not read ${path}:`, error);
            }
        }
        for (const [path, id] of Object.entries(PROPERTY_STORES)) {
            try {
                await read(path, id);
            } catch (error) {
                rethrowFatal(error);
                console.warn(`Could not read ${path}:`, error);
            }
        }
        return stores;
    }

    /**
     * Note a field met in the body, a table cell, a text box, a header or a footer, where it is (this.location), for
     * reportBodyFields. Nothing is noted in a cell the generator writes empty, nor in a note's
     * paragraphs, whose findings noteText records.
     * @param {Element} element - The field's w:fldChar begin, or its w:fldSimple
     */
    meetBodyField(element) {
        if (this.inDiscardedCell || this.parsingNote) return;
        this.bodyFields.push({ element, location: copyLocation(this.location) });
    }

    /**
     * Report the fields of the body, header and footer where each was met (see partFields): those Word recalculates
     * (fieldResults), MACROBUTTON type-over prompts (placeholderText), mail-merge fields (mergeFields),
     * EQ formulas (equations), fields that store no result (emptyFields) and field numbering with no
     * stored number (fieldNumbering, with the text of the paragraph the field begins in as the
     * example, see meetParagraphFields). It waits for the whole body to be parsed, so whether a
     * field's result shows is decided by its runs as they were parsed, through the table style of
     * the cell holding them.
     */
    reportBodyFields() {
        for (const { element, location, paragraphText: text = '' } of this.bodyFields) {
            const { recalculated, prompts, numbering, merge, equations, empty } = this.partFields(element.ownerDocument);
            if (recalculated.has(element)) this.addFinding('fieldResults', recalculated.get(element), location);
            if (prompts.has(element)) this.addFinding('placeholderText', prompts.get(element), location);
            if (merge.has(element)) this.addFinding('mergeFields', merge.get(element), location);
            if (numbering.has(element)) this.addFinding('fieldNumbering', text, location);
            if (equations.has(element)) this.addFinding('equations', equations.get(element), location);
            if (empty.has(element)) this.addFinding('emptyFields', empty.get(element), location);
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
     * Give a part's fields that Word draws from their code the result it shows (see
     * addDisplayFieldResults), noting them for their findings (see partFields)
     * @param {Document} doc - A parsed XML part, before anything else reads its fields
     */
    addDisplayFieldResults(doc) {
        for (const [element, code] of addDisplayFieldResults(doc)) this.drawnFields.set(element, code);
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
     * - equations: the EQ fields written as linear text (equations, see equationFieldText), by it;
     * - empty: the other fields that store no result, whose text isn't in the file (emptyFields), by
     *   their code. Not those that never show any (SILENT_FIELDS), nor one whose stored result is empty.
     * Fields nested in another field's instruction aren't among any of them, nor are fields that are
     * deleted or moved away or in a branch of mc:AlternateContent that isn't read.
     * @param {Document} doc - A parsed XML part
     * @returns {{recalculated: Map<Element, string>, prompts: Map<Element, string>, numbering: Set<Element>,
     *   merge: Map<Element, string>, equations: Map<Element, string>, empty: Map<Element, string>}}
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
     *   merge: Map<Element, string>, equations: Map<Element, string>, empty: Map<Element, string>}}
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
        // Those two layers of each paragraph, looked up once however many runs it has
        const paragraphLayers = new Map();
        const layersOf = para => {
            if (!paragraphLayers.has(para)) {
                let table = {};
                for (let el = para && para.parentElement; el; el = el.parentElement) {
                    if (el.namespaceURI !== WORD_NS) continue;
                    if (el.localName === 'txbxContent') break;
                    if (el.localName === 'tbl') {
                        table = this.tableRunLayer(childElement(el, 'tblPr'));
                        break;
                    }
                }
                paragraphLayers.set(para, { table, styleRun: para ? this.paragraphStyle(childElement(para, 'pPr')).run : {} });
            }
            return paragraphLayers.get(para);
        };
        const formattingOf = run => {
            if (!runFormatting.has(run)) {
                let para = run.parentElement;
                while (para && !(para.namespaceURI === WORD_NS && para.localName === 'p')) para = para.parentElement;
                const { table, styleRun } = layersOf(para);
                const tableRun = this.tableRun;
                this.tableRun = table;
                try {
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
            const run = runHolding(el);
            const inRun = Boolean(run);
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
                            open[i].ended = true;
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
                const text = !shown ? '' : NOTE_WHITESPACE_ELEMENTS.includes(el.localName) ? ' ' : runChildText(el, formattingOf(run));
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
        const equations = new Map();
        const empty = new Map();
        const codeOf = field => fieldCode(field.instruction);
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
            const drawn = this.drawnFields.get(field.element);
            if (drawn === 'MACROBUTTON' && result) prompts.set(field.element, result);
            if (drawn === 'EQ' && result) equations.set(field.element, result);
            // A field with no result stored at all, whose code isn't hidden: what Word would show, if
            // anything, isn't in the file
            if (code && !drawn && !SILENT_FIELDS.includes(code) && !NUMBERING_FIELDS.includes(code) &&
                !RECALCULATED_FIELDS.includes(code) && !MERGE_FIELDS.includes(code) && !mergeInInstruction.has(field) &&
                !field.content && (field.simple || (field.ended && !field.inResult && !hidden(runHolding(field.element))))) {
                empty.set(field.element, code);
            }
            // A field whose code is hidden hides its number too: nothing is lost
            if (NUMBERING_FIELDS.includes(code) && !result && (field.simple || !hidden(runHolding(field.element)))) {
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
        return { recalculated: reported, prompts, numbering, merge, equations, empty };
    }

    /**
     * Whether a paragraph draws a border line (w:pBdr), which the UDF gives only cells: an edge whose
     * line style isn't nil or none, from the document defaults, the table style (in a cell), the
     * paragraph style chain or the paragraph's own w:pPr. Each edge inherits on its own, so an edge
     * set to none hides only that edge.
     * @param {Object} styleParagraph - The paragraph style's paragraph properties (see resolveStyle)
     * @param {Object} own - The paragraph's own properties (see readParagraphProperties)
     * @param {Object} [table] - The table style's paragraph properties (see tableParagraphLayer)
     * @returns {boolean}
     */
    hasParagraphBorder(styleParagraph, own, table = {}) {
        return Object.values(this.paragraphBorderEdges(styleParagraph, own, table)).some(Boolean);
    }

    /**
     * The line each edge of a paragraph's border draws, resolved as hasParagraphBorder's parameters say
     * @returns {Object<string,?Object>} Edge (see PARAGRAPH_BORDER_EDGES) -> its line (see
     *   readBorderLine) or null; only the edges set somewhere
     */
    paragraphBorderEdges(styleParagraph, own, table = {}) {
        return {
            ...this.styles.defaults.paragraph.borderEdges, ...table.borderEdges, ...styleParagraph.borderEdges, ...own.borderEdges
        };
    }

    /**
     * Whether a paragraph's shading can be seen where it stands: white, as text
     * pasted from web pages has it, shows only over a text box's or cell's own fill or a page color
     * @param {string|null|undefined} shading - '#RRGGBB', or nothing without one
     * @param {string|null} [behind] - The fill it stands on, null for the page: that of the paragraph being parsed
     * @returns {boolean}
     */
    shadingShows(shading, behind = this.backgroundFill) {
        if (!shading) return false;
        const isWhite = color => color.toUpperCase() === '#FFFFFF';
        return !isWhite(shading) || (behind ? !isWhite(behind) : this.pageColorShown);
    }

    /**
     * Report the borders and shading of a paragraph that is written without them
     * @param {Object} box - See writeParagraphBoxes
     */
    reportLostBox(box) {
        if (Object.values(box.edges).some(Boolean)) this.addFinding('paragraphBorders', box.example, box.location);
        if (box.shadingShows) this.addFinding('paragraphShading', box.example, box.location);
    }

    /**
     * Write the body's bordered and shaded paragraphs as tables, as the UDF gives only cells borders
     * and a fill: each run of such paragraphs becomes one table with a row per paragraph, so that a long
     * one can run over pages. Consecutive paragraphs with the same borders and indents share one box,
     * as Word draws them (ECMA-376 Part 1, 17.3.1.24): its top edge is the first one's, its bottom
     * edge the last one's, with the between line, if any, in between. Different boxes with a space
     * between them are tables of their own, as the space would else fill or widen one of them. Run once
     * the paragraphs' spaces are settled. A paragraph a cell can't hold as the body does (see boxFits) stays as it is, and so
     * does a whole box (see boxGroups) that would touch a table of the document or has a tab a cell sets
     * otherwise (see tabStopsFit, tabbedLinesFit); they are reported as before.
     * @param {Array<Object>} elements - The body's paragraphs, tables and page breaks
     * @returns {Array<Object>} The elements to write
     */
    writeParagraphBoxes(elements) {
        if (this.bodyBoxes.length === 0) return elements;
        const written = [];
        const drawn = new Set();
        for (const { paragraphs, previous, next } of this.boxGroups(elements)) {
            const touchesTable = [previous, next].some(element => element && element.type === 'table');
            if (!touchesTable && paragraphs.every(paragraph => this.tabStopsFit(paragraph) && this.tabbedLinesFit(paragraph))) paragraphs.forEach(paragraph => drawn.add(paragraph));
        }
        // A page break at the document's end isn't written
        let end = elements.length;
        while (end > 0 && elements[end - 1].type === 'pageBreak') end--;
        for (let i = 0; i < elements.length; i++) {
            const run = [];
            while (drawn.has(elements[i + run.length])) run.push(elements[i + run.length]);
            if (run.length === 0) {
                written.push(elements[i]);
                continue;
            }
            const previous = written[written.length - 1];
            const next = elements[i + run.length];
            i += run.length - 1;
            append(written, this.spaceBeforeBox(previous, run[0]));
            this.spaceAfterBox(run[run.length - 1], next);
            append(written, this.boxTables(run));
            // A document can't end in a table: Word always has a paragraph after one
            if (i + 1 >= end) written.push({ type: 'paragraph', alignment: 'left', runs: [], markRun: { ...run[run.length - 1].markRun } });
        }
        for (const box of this.bodyBoxes) {
            if (box.written) this.addFinding('paragraphBoxes', box.example, box.location);
            else this.reportLostBox(box);
        }
        return written;
    }

    /**
     * The paragraphs a table can draw borders and shading around, those that share one box or one
     * shaded area together, so that none is drawn in part
     * @param {Array<Object>} elements - See writeParagraphBoxes
     * @returns {Array<{paragraphs: Array<Object>, previous: Object|undefined, next: Object|undefined}>} previous, next: the
     *   elements beside them
     */
    boxGroups(elements) {
        const groups = [];
        let paragraphs = [];
        elements.forEach((element, i) => {
            if (element.type !== 'paragraph' || !this.boxFits(element)) {
                paragraphs = [];
                return;
            }
            if (paragraphs.length === 0 || !this.sharesBox(elements[i - 1], element)) {
                paragraphs = [];
                groups.push({ paragraphs, previous: elements[i - 1] });
            }
            paragraphs.push(element);
            groups[groups.length - 1].next = elements[i + 1];
        });
        return groups;
    }

    /**
     * Whether a cell has a paragraph's tab stops as the body does: none beyond its text, and no decimal one,
     * which lines up a cell's text without a tab in it
     * @param {Object} paragraph - A parsed body paragraph
     * @returns {boolean}
     */
    tabStopsFit({ tabStops = [] }) {
        return tabStops.every(({ position, alignment }) => position <= this.textWidth - NO_ROOM_COLUMN && alignment !== TAB_ALIGNMENTS.decimal);
    }

    /**
     * Whether each line with a tab that Word shows as one stays one in a cell, whose margins leave it less
     * room than the page: the end of a line at the right margin, such as a date or a number
     * after a tab, would else drop to a line of its own at the left. Where the text ends is only estimated, so
     * a line that may not fit doesn't.
     * @param {Object} paragraph - A parsed body paragraph
     * @returns {boolean}
     */
    tabbedLinesFit(paragraph) {
        if (!paragraph.runs.some(item => item.type === 'tab')) return true;
        // Whether each stretch up to a line break has a tab and takes more than one line; half a point is rounding
        const wraps = (width, measure) => {
            const stretches = [];
            let lines = [];
            for (const line of paragraphLines(paragraph, 0, width + 0.5, this.tabInterval, this.floatingImages, measure)) {
                lines.push(line);
                if (line.ends === '') continue;
                stretches.push(lines);
                lines = [];
            }
            return [...stretches, lines].map(stretch => stretch.length > 1 && stretch.some(({ tabbed }) => tabbed));
        };
        const onPage = wraps(this.textWidth, ({ least }) => least);
        const inCell = wraps(this.textWidth - NO_ROOM_COLUMN, ({ most }) => most);
        return inCell.every((wrapped, i) => !wrapped || onPage[i]);
    }

    /**
     * Whether a paragraph has borders or shading that a table cell around it can draw, and the cell can
     * hold it as the body does (but for its tabs, see tabStopsFit and tabbedLinesFit): no page break in it, no picture
     * or bar beyond the cell's text, and not so long or high that a row that doesn't break across pages would leave much of one empty.
     * White shading alone shows nothing on the page.
     * @param {Object} paragraph - A parsed body paragraph
     * @returns {boolean}
     */
    boxFits(paragraph) {
        const box = this.paragraphBoxes.get(paragraph);
        if (!box || box.edges.bar) return false;
        if (!Object.values(box.edges).some(Boolean) && (!box.shading || box.shading.toUpperCase() === '#FFFFFF')) return false;
        const room = this.textWidth - NO_ROOM_COLUMN;
        const line = room - (paragraph.leftIndent || 0) - (paragraph.rightIndent || 0);
        return line >= MIN_TEXT_COLUMN &&
            paragraph.runs.every(item => item.type !== 'pageBreak' && !(item.type === 'image' && item.width > line)) &&
            paragraphText(paragraph).length <= MAX_BOX_TEXT && paragraphHeight(paragraph, line) <= MAX_BOX_HEIGHT;
    }

    /**
     * Move the space before a run of boxed paragraphs out of its box, where Word leaves it: to the
     * paragraph before it, or on a new page, which has none, to an empty one
     * @param {Object|undefined} previous - The element written before the run
     * @param {Object} first - The run's first paragraph
     * @returns {Array<Object>} The empty paragraph to write before the box, if any
     */
    spaceBeforeBox(previous, first) {
        const space = first.spaceBefore || 0;
        delete first.spaceBefore;
        const endsPage = paragraph => paragraph.runs.length > 0 && paragraph.runs[paragraph.runs.length - 1].type === 'pageBreak';
        if (!previous || previous.type !== 'paragraph' || endsPage(previous)) return this.boxSpacer(space);
        if (space) previous.spaceAfter = Math.round(((previous.spaceAfter || 0) + space) * 10) / 10;
        return [];
    }

    /**
     * Move the space after a run of boxed paragraphs out of its box, to the paragraph after it. At the
     * end of a page or of the document it shows nothing, and is left out.
     * @param {Object} last - The run's last paragraph
     * @param {Object|undefined} next - The element after it
     */
    spaceAfterBox(last, next) {
        const space = last.spaceAfter || 0;
        delete last.spaceAfter;
        if (space && next && next.type === 'paragraph' && !(next.runs[0] && next.runs[0].type === 'pageBreak')) {
            next.spaceBefore = Math.round(((next.spaceBefore || 0) + space) * 10) / 10;
        }
    }

    /**
     * An empty paragraph as high as a space beside a box, its small line included
     * @param {number} space - In points
     * @returns {Array<Object>} None for a space no higher than that line
     */
    boxSpacer(space) {
        const line = SPACER_SIZE * USUAL_SINGLE_LINE_SHARE;
        if (space <= line) return [];
        return [{ type: 'paragraph', alignment: 'left', runs: [], spaceAfter: Math.round((space - line) * 10) / 10, markRun: { fontFamily: 'Times New Roman', fontSize: SPACER_SIZE } }];
    }

    /**
     * The tables that draw a run of boxed paragraphs, parted where two different boxes have a space
     * between them (see writeParagraphBoxes), with the empty paragraphs that keep those spaces
     * @param {Array<Object>} run - The paragraphs
     * @returns {Array<Object>}
     */
    boxTables(run) {
        const written = [];
        let from = 0;
        for (let i = 1; i <= run.length; i++) {
            let spacer = [];
            if (i < run.length) {
                const [above, below] = [run[i - 1], run[i]];
                if (this.sharesBox(above, below)) continue;
                spacer = this.boxSpacer((above.spaceAfter || 0) + (below.spaceBefore || 0));
                delete above.spaceAfter;
                delete below.spaceBefore;
                // With hardly any space between them, they stay rows of one table
                if (spacer.length === 0) continue;
            }
            written.push(this.boxTable(run.slice(from, i)), ...spacer);
            from = i;
        }
        return written;
    }

    /**
     * How far a boxed paragraph's box is from the text's left and right edges, in points: it starts at
     * the first line where that hangs to the left of the others
     * @param {Object} paragraph
     * @returns {Array<number>}
     */
    boxSides({ leftIndent, rightIndent, firstLineIndent }) {
        return [Math.max(0, (leftIndent || 0) + Math.min(0, firstLineIndent || 0)), rightIndent || 0];
    }

    /**
     * What Word goes by to draw paragraphs in one box: their borders and indents
     * @param {Array<Object>} run - The paragraphs
     * @returns {Array<string>} The same for two that share one
     */
    boxKeys(run) {
        return run.map(paragraph => {
            const { edges } = this.paragraphBoxes.get(paragraph);
            return JSON.stringify([PARAGRAPH_BORDER_EDGES.map(edge => edges[edge] || null), this.boxSides(paragraph)]);
        });
    }

    /**
     * Whether Word draws a paragraph in the box, or the shaded area, of the one above it
     * @param {Object} above - Both have borders or shading
     * @param {Object} below
     * @returns {boolean}
     */
    sharesBox(above, below) {
        const [upper, lower] = this.boxKeys([above, below]);
        const { edges, shading } = this.paragraphBoxes.get(above);
        // Shading alone makes one area of paragraphs only where its color is the same
        return upper === lower && (Object.values(edges).some(Boolean) || shading === this.paragraphBoxes.get(below).shading);
    }

    /**
     * The table that draws a run of paragraphs' borders and shading (see writeParagraphBoxes), as
     * wide as the text. Indents all of them share, wide enough to see, are columns with nothing in
     * them beside the box, as Word draws it from indent to indent; others stay inside the box.
     * @param {Array<Object>} run - The paragraphs
     * @returns {Object} A table, as parseTable gives one
     */
    boxTable(run) {
        const boxes = run.map(paragraph => this.paragraphBoxes.get(paragraph));
        const sides = run.map(paragraph => this.boxSides(paragraph));
        const keys = this.boxKeys(run);
        // Tab stops count from the text's left edge, so a paragraph with a tab keeps its indent in the box
        const tabbed = run.some(paragraph => paragraph.runs.some(item => item.type === 'tab'));
        const [left, right] = sides[0].map((side, k) =>
            (!tabbed && side >= MIN_BOX_INDENT && sides.every(others => others[k] === side) ? side : 0));

        const rows = run.map((paragraph, i) => {
            const { edges, shading, example, location } = boxes[i];
            boxes[i].written = true;
            if (left) {
                paragraph.leftIndent = Math.round((paragraph.leftIndent - left) * 10) / 10;
                if (paragraph.tabStops) {
                    paragraph.tabStops = paragraph.tabStops.map(stop => ({ ...stop, position: stop.position - left })).filter(stop => stop.position > 0);
                }
            }
            if (right) paragraph.rightIndent = 0;
            // The fill is written now, so it isn't needed behind the letters
            for (const item of paragraph.runs) if (item.backdrop === shading) delete item.backdrop;
            const cell = {
                paragraphs: [paragraph], blocks: [paragraph], colspan: 1, vAlign: 'top', bgColor: shading,
                borders: {
                    top: (keys[i - 1] !== keys[i] && edges.top) || null,
                    right: edges.right || null,
                    bottom: (keys[i + 1] === keys[i] ? edges.between : edges.bottom) || null,
                    left: edges.left || null
                }
            };
            const { approximated, mixed } = cellBorderChoice(cell, {});
            if (approximated || mixed) this.addFinding('tableBorders', example, location);
            return { cells: [cell], gridBefore: left ? 1 : 0, gridAfter: right ? 1 : 0 };
        });
        return {
            type: 'table', rows,
            columnWidths: [left, this.textWidth - left - right, right].filter(width => width > 0),
            border: boxes.some(box => Object.values(box.edges).some(Boolean)) ? 'borderCell' : 'borderNone'
        };
    }

    /**
     * The color a paragraph's shading (w:shd in w:pPr) draws, which the UDF gives only cells: the nearest of
     * the paragraph's own w:pPr, the paragraph style chain, the table style (in a cell) and the document
     * defaults that sets a shading decides (see shadingColor), so a later w:val="nil" or "auto"
     * fill clears an inherited one
     * @param {Object} styleParagraph - The paragraph style's paragraph properties (see resolveStyle)
     * @param {Object} own - The paragraph's own properties (see readParagraphProperties)
     * @param {Object} [table] - The table style's paragraph properties (see tableParagraphLayer)
     * @returns {string|null|undefined} '#RRGGBB', or nothing for a paragraph without shading
     */
    paragraphShading(styleParagraph, own, table = {}) {
        return { ...this.styles.defaults.paragraph, ...table, ...styleParagraph, ...own }.shading;
    }

    /**
     * The fill of the text box around a paragraph (see textBoxFill), looking no further out than container
     * @param {Element} para - The w:p element
     * @param {Element} container
     * @returns {string|undefined} undefined outside a text box
     */
    boxFillAround(para, container) {
        for (let el = para.parentElement; el && el !== container; el = el.parentElement) {
            if (el.namespaceURI === WORD_NS && el.localName === 'txbxContent') return this.textBoxFill(el);
        }
        return undefined;
    }

    /**
     * What the text of a footnote's or endnote's text box without a plain fill stands on (see settleBoxText). A note has no
     * estimated layout, so anything else drawn in it may be behind the box.
     * @param {Element} para - The w:p element
     * @param {Element} note - The w:footnote or w:endnote element
     * @param {Array<Object>} items - The paragraph's parsed items
     * @returns {Array<string>|null} See settleBackdrop
     */
    noteBoxColors(para, note, items) {
        let textBox = para.parentElement;
        while (textBox && !(textBox.namespaceURI === WORD_NS && textBox.localName === 'txbxContent')) textBox = textBox.parentElement;
        const shape = textBox && textBoxShape(textBox);
        const own = shape ? this.shapeFill(shape) : [];
        if (own && own.length === 0) for (const item of items) this.onPictures.add(item);
        if (own) return own;
        return this.canvasPaints(shape) || this.drawsBeside(note, shape) ? [] : null;
    }

    /**
     * Whether anything with a fill, or a picture, is drawn in a note or text box beside a shape
     * @param {Element} holder - The w:footnote, w:endnote or w:txbxContent
     * @param {Element} shape - One in it
     * @returns {boolean}
     */
    drawsBeside(holder, shape) {
        return Array.from(holder.getElementsByTagName('*')).some(el => el !== shape && !el.contains(shape) &&
            (el.localName === 'pic' || GROUP_SHAPE_ELEMENTS.includes(el.localName) || (el.namespaceURI === VML_NS && VML_SHAPE_ELEMENTS.includes(el.localName))) &&
            this.isInReadBranch(el) && showsOnPage(this.shapeFill(el)));
    }

    /**
     * The fill a paragraph of a footnote or endnote stands on in Word: that of the nearest cell or text box
     * around it in the note that has one.
     * @param {Element} para - The w:p element
     * @param {Element} note - The w:footnote or w:endnote element
     * @returns {string|null} '#RRGGBB', or null for the page
     */
    noteFillAround(para, note) {
        for (let el = para.parentElement; el && el !== note; el = el.parentElement) {
            if (el.namespaceURI !== WORD_NS) continue;
            let fill = null;
            if (el.localName === 'txbxContent') {
                fill = this.textBoxFill(el);
            } else if (el.localName === 'tc') {
                const tcPr = childElement(el, 'tcPr');
                fill = cellFill(tcPr && childElement(tcPr, 'shd'));
                if (fill === undefined) {
                    const format = this.noteCellFormat(el, note);
                    fill = format && format.fill;
                }
            }
            if (fill) return fill;
        }
        return null;
    }

    /**
     * The color a text box's shape is filled with, which its text stands on in Word
     * @param {Element} textBox - The w:txbxContent element
     * @returns {string} '#RRGGBB'; '' for a shape without one plain color (see shapeFill): what the text stands on is
     *   settled later, if it can be told (see settleBoxText)
     */
    textBoxFill(textBox) {
        const shape = textBoxShape(textBox);
        const fill = shape && this.shapeFill(shape);
        return fill && fill.length === 1 ? fill[0] : '';
    }

    /**
     * The colors a shape is filled with
     * @param {Element} shape - A DrawingML or VML shape, picture or other member of a drawing
     * @returns {Array<string>|null} '#RRGGBB', more than one for a gradient or pattern; none for a picture or a color
     *   that can't be read, which may be anything. null for a shape without a fill, or one too transparent to
     *   be seen, and for VML WordArt, whose fill colors its letters, not what is behind them
     */
    shapeFill(shape) {
        const childNamed = (element, name) => Array.from(element ? element.children : []).find(el => el.localName === name);
        const known = colors => (colors.length > 0 && colors.every(Boolean) ? colors : []);
        if (shape.namespaceURI === VML_NS) {
            const fill = childElement(shape, 'fill', VML_NS);
            if (childElement(shape, 'imagedata', VML_NS)) return [];
            if (childElement(shape, 'textpath', VML_NS) || !vmlSetting(shape, fill, 'filled')) return null;
            const type = ((fill && fill.getAttribute('type')) || '').trim().toLowerCase();
            const colors = [vmlColor((fill && fill.getAttribute('color')) || shape.getAttribute('fillcolor') || 'white')];
            if (['', 'solid'].includes(type)) {
                const opacity = vmlFixed(fill ? fill.getAttribute('opacity') : shape.getAttribute('opacity'));
                return opacity !== null && 1 - opacity >= UNSEEN_TRANSPARENCY ? null : known(colors);
            }
            if (!['gradient', 'gradientradial', 'pattern'].includes(type) || fill.hasAttribute('opacity') || fill.getAttributeNS(OFFICE_NS, 'opacity2')) return [];
            const stops = (fill.getAttribute('colors') || '').split(';').map(stop => stop.trim().split(/\s+/)[1]).filter(Boolean);
            return known([...colors, vmlColor(fill.getAttribute('color2') || 'white'), ...stops.map(vmlColor)]);
        }

        if (['pic', 'graphicFrame', 'contentPart'].includes(shape.localName)) return [];
        if (shape.localName === 'cxnSp') return null;
        const fillOf = element => Array.from(element ? element.children : []).find(el => el.namespaceURI === DRAWING_NS && /Fill$/.test(el.localName));
        let fill = fillOf(childNamed(shape, 'spPr'));
        for (let el = shape.parentElement; fill && fill.localName === 'grpFill' && el; el = el.parentElement) {
            const group = childNamed(el, 'grpSpPr');
            if (group) fill = fillOf(group);
        }
        if (!fill) {
            const reference = childNamed(childNamed(shape, 'style'), 'fillRef');
            if (!reference || ['', '0', '1000'].includes((reference.getAttribute('idx') || '').trim())) return null;
            fill = reference;
        }
        if (['noFill', 'grpFill'].includes(fill.localName)) return null;
        if (fill.localName === 'blipFill') return [];
        const paints = fill.localName === 'gradFill' ? Array.from(fill.getElementsByTagNameNS(DRAWING_NS, 'gs'))
            : fill.localName === 'pattFill' ? ['fgClr', 'bgClr'].map(name => childNamed(fill, name)).filter(Boolean) : [fill];
        const opacities = paints.map(paint => {
            const alpha = paint.getElementsByTagNameNS(DRAWING_NS, 'alpha')[0];
            const share = alpha ? drawingPercentage(alpha.getAttribute('val')) : null;
            return share === null ? 1 : share / 100000;
        });
        if (paints.length > 0 && opacities.every(opacity => 1 - opacity >= UNSEEN_TRANSPARENCY)) return null;
        if (paints.length > 1 && opacities.some(opacity => opacity < COVER_OPACITY)) return [];
        return known(paints.map(paint => {
            const color = this.drawingColor(paint);
            return color ? `#${color}` : '';
        }));
    }

    /**
     * Parse a run element (text with formatting)
     * @param {Element} run - The run element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @param {{found: boolean, text: string}} [hidden] - Set when the run is hidden (w:vanish) and
     *   holds content: its text is appended to text, and found becomes true when it is more than blanks
     *   (see hiddenRunContent)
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
        if (run.namespaceURI === MATH_NS) return inFieldInstruction(run) ? [] : this.parseEquation(run, paragraphRun, hidden, lost);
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
        if (isRaised(resolved)) formatting.raised = true;

        // Whether a field's result shows is decided by its runs as parsed here (see recalculatedFields)
        this.runShown.set(run, !isHidden);
        // A field Word recalculates is written as its last result and reported where it begins, once the
        // body is parsed (see reportBodyFields), and a phonetic guide where it stands, whether or not this
        // run is hidden: what they show is in other runs
        const children = readChildren(run);
        for (const child of children) {
            if (child.namespaceURI !== WORD_NS || inFieldInstruction(child)) continue;
            if (child.localName === 'fldChar' && child.getAttribute('w:fldCharType') === 'begin') this.meetBodyField(child);
            if (child.localName !== 'ruby') continue;
            const example = this.phoneticGuideExample(child, paragraphRun);
            if (example !== null) this.addFinding('phoneticGuides', example);
        }

        if (isHidden) {
            const { readable, text } = hiddenRunContent(run);
            if (hidden) {
                if (readable) hidden.found = true;
                hidden.text += text;
            }
            // A phonetic guide's base text runs show or hide by their own formatting
            return children.filter(child => child.localName === 'ruby' && !inFieldInstruction(child)).flatMap(rubyItems);
        }

        // All Caps shows the text in capitals, and so does Small Caps, those of its small letters
        // smaller (see smallCapsPieces). Word upper-cases by the run's language, so Turkish text, or
        // text with no language set, keeps its dotted capital İ.
        const turkish = !lang || lang.toLowerCase().startsWith('tr');
        const upperCase = text => turkish ? text.toLocaleUpperCase('tr-TR') : text.toUpperCase();
        const piecesOf = text => caps ? [{ text: upperCase(text), small: false }]
            : smallCaps ? smallCapsPieces(text, upperCase) : [{ text, small: false }];
        // asIs keeps the text as it is: a symbol is a fixed glyph, which All Caps doesn't change. Text
        // joins the run's own text item before it of the same font and size, not a phonetic guide's base
        // text item. A tab character typed in the text is a tab, as Word shows it.
        let ownText = null;
        let showsText = false;
        const addTab = (properties = {}) => items.push({ ...formatting, type: 'tab', ...properties });
        const addPiece = (text, small, ownFont) => {
            if (text === '') return;
            const fontSize = small ? smallCapsSize(formatting.fontSize) : formatting.fontSize;
            const fontFamily = ownFont || formatting.fontFamily;
            if (ownText && items[items.length - 1] === ownText && ownText.fontSize === fontSize && ownText.fontFamily === fontFamily) {
                ownText.text += text;
            } else {
                ownText = { ...formatting, fontFamily, fontSize, text };
                items.push(ownText);
            }
        };
        const addText = (text, asIs = false, ownFont = '') => {
            if (!text) return;
            if (text.trim() !== '') showsText = true;
            text.split('\t').forEach((part, index) => {
                if (index > 0) addTab();
                for (const piece of asIs ? [{ text: part, small: false }] : piecesOf(part)) addPiece(piece.text, piece.small, ownFont);
            });
        };

        // A run in a symbol font shows its text and symbols as Unicode characters (see
        // symbolFontText), which the symbol font has no glyphs for: they are written in the font the run
        // would have without it
        const symbolFont = isSymbolFont(resolved.fontFamily);
        if (symbolFont) formatting.fontFamily = this.textFontFamily(run, paragraphRun);

        // A line break is as high as the run's font and size; a page break carries them too, for
        // where it is written as a line break (in a table cell, or a column break outside the body)
        const font = { fontFamily: formatting.fontFamily, fontSize: formatting.fontSize };

        // A note's number, in the formatting of the run Word draws it in, always a superscript
        const markItem = type => {
            const { subscript, raised, ...own } = formatting;
            return { ...own, type, superscript: true };
        };

        for (const child of children) {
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
                addText(symbol.text, true, symbol.font);
            } else if (isExtendedSymbol(child)) {
                addText(extendedSymbolText(child), true);
            } else if (localName === 'tab') {
                addTab();
            } else if (localName === 'ptab') {
                // A positional tab (w:ptab) aligns the text after it at a point Word computes from the
                // margins or indents, ignoring the paragraph's tab stops. It is written as a tab, and
                // its paragraph's stops are settled once the paragraph is (see placePositionalTabs).
                addTab({ positional: positionalTab(child) });
            } else if (localName === 'br') {
                // A column break starts a new page in a section with one column (see
                // columnBreaksPage), marked so parseParagraph can keep it a line break where the
                // paragraph has no page of its own to end; in a note it stays a line break
                const breakType = child.getAttribute('w:type');
                if (breakType === 'page') items.push({ type: 'pageBreak', ...font });
                else if (breakType === 'column' && this.columnBreaksPage && !this.parsingNote) items.push({ type: 'pageBreak', columnBreak: true, ...font });
                else items.push({ type: 'break', ...font });
                this.pageBreakElements.set(items[items.length - 1], child);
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
                // Where a header's or footer's page number stood (see dropPageFields)
                if (child.getAttribute('w:fldCharType') === 'pageField') {
                    items.push({ ...formatting, type: 'pageField', isNumber: child.getAttribute('pageNumber') === 'true' });
                }
                else if (field) {
                    const { text, example } = formFieldContent(child, field);
                    addText(text, field.code === 'FORMCHECKBOX');
                    this.addFinding('formFields', example);
                }
            } else if (this.parsingNote && (localName === 'footnoteRef' || localName === 'endnoteRef')) {
                items.push(markItem('noteMark'));
            } else if (this.parsingNote && (localName === 'footnoteReference' || localName === 'endnoteReference')) {
                // In a note, nested note references are left out (see parseNoteParagraphs)
                continue;
            } else if (localName === 'footnoteReference' || localName === 'endnoteReference') {
                const kind = localName === 'footnoteReference' ? 'footnote' : 'endnote';
                const notes = kind === 'footnote' ? this.footnotes : this.endnotes;
                const id = child.getAttribute('w:id');
                // A note with no text is still a note; a reference to a missing one adds nothing, and is
                // reported by the part the note should be in
                if (!id || !Object.prototype.hasOwnProperty.call(notes, id)) this.addFinding('damagedParts', `${kind}s.xml`);
                if (id && Object.prototype.hasOwnProperty.call(notes, id)) {
                    // The formatted paragraphs go with a note that has text or a picture; an empty one
                    // is its number alone
                    const parsedNote = this.noteParagraphs[kind][id];
                    const { mark } = (parsedNote && parsedNote[0]) || {};
                    const item = {
                        ...markItem(`${kind}Ref`),
                        id: id,
                        content: notes[id],
                        paragraphs: noteShows(notes[id], parsedNote) ? parsedNote : [{ items: [], layout: { alignment: 'left' }, mark }]
                    };
                    // A custom mark (Insert Footnote › Custom mark) is the run after the
                    // reference: Word shows no number for it and doesn't count it
                    const customMark = this.isOn(child, 'w:customMarkFollows', false);
                    if (customMark) item.customMark = true;
                    items.push(item);
                    // An automatic number in a format the generator can't write is written as
                    // decimal, which is a setting of the whole document: reported once per kind
                    const numbering = this.sectionNoteNumbering(kind);
                    if (numbering) {
                        const { format, start, eachSection } = numbering;
                        item.numbering = { format, start, eachSection, section: this.noteSection.index };
                    }
                    if (kind === 'footnote' && !customMark && !this.inDiscardedCell) this.meetFootnoteNumber(numbering);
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
        // An EQ field's fraction stands beside the text as an equation's does (see separateEquations)
        if (EQUATION_FIELD_RUNS.has(run)) for (const item of items) item.mathEdges = { starts: true, ends: true };
        return items;
    }

    /**
     * Parse an equation (m:oMath) into a text item of its linear text (see mathText), reported as
     * an equations finding. The text takes the paragraph's run formatting, as a run without its
     * own w:rPr would, but the color, background, transparency and size of its own runs, so that what
     * can't be seen in Word stays unseen; All Caps doesn't change it, as x and X are different variables. Its hidden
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
        const edges = {};
        const pieces = this.equationPieces(oMath, paragraphRun, hidden, drawings, edges);
        const { starts, ends } = edges;
        // Linear text can't hold a picture: it follows the equation's
        const pictures = drawings.flatMap(drawing => this.parsePictures(drawing, hidden));
        if (pieces.every(({ text }) => text.trim() === '')) return pictures;
        const resolved = this.parseRunFormatting(oMath, paragraphRun);
        // hidden, caps, smallCaps, lang and vertAlign don't apply to the equation's text as a whole;
        // double strikethrough is written as a strikethrough and a styled underline as an underline, as for a
        // run; character spacing, position, scale, borders and text effects are only reported, as for a run
        const { hidden: isHidden, caps, smallCaps, lang, vertAlign, doubleStrike, underlineStyle, hAnsiFontFamily, ...formatting } = resolved;
        for (const key of REPORTED_RUN_PROPERTIES) delete formatting[key];
        if (doubleStrike) formatting.strike = true;
        if (lost) {
            recordLostFormatting(resolved, lost);
            if (isRaised(resolved)) lost.characterSpacing = true;
        }

        this.addFinding('equations', shortExample(pieces.map(({ text }) => text).join('')));
        const items = [];
        const parent = oMath.parentElement;
        if (parent && parent.namespaceURI === MATH_NS && parent.localName === 'oMathPara' &&
            childElements(parent, 'oMath', MATH_NS)[0] !== oMath) {
            items.push({ type: 'break', fontFamily: formatting.fontFamily, fontSize: formatting.fontSize });
        }
        // A tab character typed in the equation is a tab, as in a run, and an equation array's lines are lines
        const written = [];
        const { color, background, unseen, outlineColor, ...rest } = formatting;
        for (const { text, look } of pieces) {
            const own = look ? { ...rest, ...look } : formatting;
            text.split(/([\t\n])/).forEach(part => {
                if (part === '\t') written.push({ ...own, type: 'tab' });
                else if (part === '\n') written.push({ type: 'break', fontFamily: own.fontFamily, fontSize: own.fontSize });
                else if (part !== '') written.push({ ...own, text: part, mathEdges: {} });
            });
        }
        // Where it meets the text beside it (see separateEquations)
        if (written[0].mathEdges) written[0].mathEdges.starts = starts;
        const last = written[written.length - 1];
        if (last.mathEdges) last.mathEdges.ends = ends;
        append(items, written);
        items.push(...pictures);
        return items;
    }

    /**
     * Where Word draws a displayed equation (m:oMathPara) that is alone in its paragraph: at its own
     * m:oMathParaPr/m:jc, else the document's m:mathPr/m:defJc, else centered, whatever the
     * paragraph's own alignment. Lines grouped around their center (centerGroup) are written centered.
     * @param {Array<Element>} runs - The paragraph's runs (see paragraphRuns)
     * @param {Object} paragraphRun - Run properties from the paragraph's style (see resolveStyle)
     * @returns {'left'|'center'|'right'|null} null when the paragraph holds anything else that shows, or no such equation
     */
    displayEquationAlignment(runs, paragraphRun) {
        const equations = runs.filter(run => run.namespaceURI === MATH_NS);
        if (equations.length === 0) return null;
        const parent = equations[0].parentElement;
        if (!equations.every(run => run.parentElement === parent) || parent.namespaceURI !== MATH_NS || parent.localName !== 'oMathPara') return null;
        const shows = run => hiddenRunContent(run).shows && !this.parseRunFormatting(run, paragraphRun).hidden;
        if (runs.some(run => run.namespaceURI !== MATH_NS && shows(run))) return null;
        const alignment = mathCharacter(parent, 'oMathParaPr', 'jc', this.displayMathAlignment);
        return ['left', 'right'].includes(alignment) ? alignment : 'center';
    }

    /**
     * Linear text of an equation (see mathText), in pieces by the look of its runs. An equation whose runs with text are all hidden
     * has none: the operators and brackets of its structures (a fraction's /, a script's ^) would
     * be all that is left.
     * @param {Element} oMath - The m:oMath element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @param {{found: boolean, text: string}} [hidden] - Set when a hidden run has text, which is appended
     * @param {Array<Element>} [drawings] - Receives the drawings its shown runs hold (see mathText)
     * @param {Object} [edges] - Gets starts and ends: whether a structure is at the text's start and end
     * @returns {Array<{text: string, look: Object|null}>} See mathPieces. The lines of an equation array are ended by line feeds
     */
    equationPieces(oMath, paragraphRun = {}, hidden = null, drawings = [], edges = {}) {
        const hiddenRuns = { found: false, text: '' };
        const visible = { found: false };
        // Word ends an equation with the line break before the next one, which starts a line anyway
        const looks = { own: JSON.stringify(runLook(this.parseRunFormatting(oMath, paragraphRun))), list: [], plain: false };
        const text = this.mathText(oMath, { paragraphRun, hidden: hiddenRuns, visible, drawings, looks })
            .replace(/[\uFDD1\uFDD3]+$/, marks => marks.replaceAll(MATH_BREAK, ''));
        if (hiddenRuns.found && hidden) {
            if (!BLANK_TEXT.test(hiddenRuns.text)) hidden.found = true;
            hidden.text += hiddenRuns.text;
        }
        const bare = text.replace(MATH_LOOK_MARKS, '');
        edges.starts = /^[\uFFFE\uFFFF]*\uFFFE/.test(bare);
        edges.ends = /\uFFFF[\uFFFE\uFFFF]*$/.test(bare);
        return hiddenRuns.found && !visible.found ? [] : mathPieces(settleMathText(text, '\n'), looks);
    }

    /**
     * Linear text of an equation as a whole (see equationPieces)
     * @param {Element} oMath - The m:oMath element
     * @param {Object} [paragraphRun] - Run properties from the paragraph's style (see resolveStyle)
     * @returns {string}
     */
    equationText(oMath, paragraphRun = {}) {
        return this.equationPieces(oMath, paragraphRun).map(({ text }) => text).join('');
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
     * An accent (m:acc) or bar (m:bar) is its combining character after a single letter, and after
     * the parentheses around anything longer. A limit below or above (m:limLow, m:limUpp) is
     * base_(limit) or base^(limit), scripts before a base (m:sPre) (_sub^sup)base, and the lines
     * of an equation array (m:eqArr) are lines, or parts separated by "; " inside another structure,
     * without the & marks that line them up. A phantom that isn't shown (m:phant with m:show off) is hidden
     * text. Other structures (boxes, group characters, ...) are read in document order.
     * Where a structure meets a letter or number that would run into it, a space keeps them apart
     * (see settleMathText, which the text needs once it is whole: until then it marks them).
     * A hidden run (m:r or w:r whose w:rPr, character style or paragraph style resolves w:vanish
     * on, see parseRunFormatting) adds nothing.
     * @param {Element} element - An m:oMath, or an element inside one
     * @param {{paragraphRun?: Object, hidden?: {found: boolean, text: string}|null,
     *   visible?: {found: boolean}|null, drawings?: Array<Element>|null,
     *   looks?: {own: string, list: Array<Object>, plain: boolean}|null}} [context] - paragraphRun: run properties from the paragraph's
     *   style; hidden: set when a hidden run has text, which is appended to hidden.text; visible:
     *   set when a run that isn't hidden has text other than whitespace; drawings: receives each
     *   w:drawing, w:pict and w:object of a run that isn't hidden, which adds no text; aligned: whether
     *   it is in an equation array, where & is no text; looks: receives the look (see runLook) of each run whose words look
     *   unlike the paragraph's own text, which are marked with its number (see markLook), and whether others have words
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
            const formatting = this.parseRunFormatting(element, context.paragraphRun || {});
            const isHidden = formatting.hidden;
            const text = this.mathChildrenText(element, { ...context, hidden: null, visible: null, looks: null, drawings: isHidden ? null : context.drawings });
            if (isHidden) {
                if (context.hidden && text !== '') {
                    context.hidden.found = true;
                    context.hidden.text += text.replaceAll(MATH_BREAK, ' ');
                }
                return '';
            }
            if (text.trim() === '') return text;
            if (context.visible) context.visible.found = true;
            // A line break has no look
            if (!context.looks || text.replaceAll(MATH_BREAK, '').trim() === '') return text;
            const look = runLook(formatting);
            if (JSON.stringify(look) !== context.looks.own) return markLook(text, context.looks.list.push(look) - 1);
            context.looks.plain = true;
            return text;
        }
        if (ns === WORD_NS) {
            if (name === 't') return wordText(element);
            if (name === 'sym') return symbolText(element).text;
            if (name === 'br' || name === 'cr') return MATH_BREAK;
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
            return el ? settleMathText(children(el)) : '';
        };
        const structure = text => `${MATH_START}${text}${MATH_END}`;
        const operand = partName => this.mathOperand(childElement(element, partName, MATH_NS), context);
        const hidden = (properties, flag) => {
            const pr = childElement(element, properties, MATH_NS);
            return mathIsOn(pr && childElement(pr, flag, MATH_NS));
        };

        switch (name) {
            case 't': {
                const text = oneLine(element.textContent || '');
                return context.aligned ? text.replaceAll('&', '') : text;
            }
            case 'f': {
                const properties = childElement(element, 'fPr', MATH_NS);
                const type = properties && childElement(properties, 'type', MATH_NS);
                if (type && type.getAttributeNS(MATH_NS, 'val') === 'noBar') {
                    return structure(`binom(${part('num')}, ${part('den')})`);
                }
                return structure(`${operand('num')}/${operand('den')}`);
            }
            case 'sSup':
                return structure(`${operand('e')}^${operand('sup')}`);
            case 'sSub':
                return structure(`${operand('e')}_${operand('sub')}`);
            case 'sSubSup':
                return structure(`${operand('e')}_${operand('sub')}^${operand('sup')}`);
            case 'sPre': {
                const sub = operand('sub');
                const sup = operand('sup');
                return structure(`(${sub ? `_${sub}` : ''}${sup ? `^${sup}` : ''})${operand('e')}`);
            }
            case 'limLow':
            case 'limUpp': {
                // The base is read once: twice at every level would take forever in deeply nested limits,
                // and count its hidden text and pictures twice
                const written = this.mathOperand(childElement(element, 'e', MATH_NS), context, true);
                const limit = operand('lim');
                return structure(limit ? `${written}${name === 'limLow' ? '_' : '^'}${limit}` : written);
            }
            case 'acc':
            case 'bar': {
                const base = part('e');
                if (base.trim() === '') return base;
                const letters = Array.from(base.replace(MATH_LOOK_MARKS, '')).length;
                const mark = name === 'acc' ? mathCharacter(element, 'accPr', 'chr', '\u0302')
                    : mathCharacter(element, 'barPr', 'pos', 'bot') === 'top' ? '\u0305' : '\u0332';
                // The mark over a single letter is drawn with it, so it goes inside the marks of the letter's look
                return structure(letters > 1 ? `(${base})${mark}` : base.replace(/\uFDD3*$/, ends => mark + ends));
            }
            case 'phant': {
                const properties = childElement(element, 'phantPr', MATH_NS);
                const show = properties && childElement(properties, 'show', MATH_NS);
                if (!show || mathIsOn(show)) return children(element);
                // It takes its room in Word, so what is on either side of it stays apart
                const text = settleMathText(this.mathChildrenText(element, { ...context, hidden: null, visible: null, looks: null, drawings: null }));
                if (context.hidden && text !== '') {
                    context.hidden.found = true;
                    context.hidden.text += text;
                }
                return structure('');
            }
            case 'eqArr':
                return childElements(element, 'e', MATH_NS)
                    .map(line => this.mathChildrenText(line, { ...context, aligned: true }).trim()).join(MATH_LINE);
            case 'rad': {
                const degree = hidden('radPr', 'degHide') ? '' : operand('deg');
                return structure(`${degree}√(${part('e')})`);
            }
            case 'd': {
                const begin = mathCharacter(element, 'dPr', 'begChr', '(');
                const end = mathCharacter(element, 'dPr', 'endChr', ')');
                const separator = mathCharacter(element, 'dPr', 'sepChr', '|');
                const parts = childElements(element, 'e', MATH_NS).map(el => settleMathText(children(el)));
                return `${begin}${parts.join(separator)}${end}`;
            }
            case 'nary': {
                const sub = hidden('naryPr', 'subHide') ? '' : operand('sub');
                const sup = hidden('naryPr', 'supHide') ? '' : operand('sup');
                const body = part('e');
                return structure(`${mathCharacter(element, 'naryPr', 'chr', '∫')}${sub ? `_${sub}` : ''}${sup ? `^${sup}` : ''}` +
                    (body ? ` ${body}` : ''));
            }
            case 'func':
                return structure(`${part('fName')} ${part('e')}`);
            case 'm': {
                // Rows and cells can sit in the selected branch of mc:AlternateContent.
                const matrixParts = (parent, name) => Array.from(parent.children).flatMap(child => {
                    if (child.namespaceURI === MATH_NS && child.localName === name) return [child];
                    if (child.namespaceURI !== MARKUP_COMPATIBILITY_NS || child.localName !== 'AlternateContent') return [];
                    const branch = this.alternateContentBranch(child);
                    return branch ? matrixParts(branch, name) : [];
                });
                const rows = matrixParts(element, 'mr').map(row =>
                    `[${matrixParts(row, 'e').map(el => settleMathText(children(el))).join(', ')}]`);
                return structure(`matrix(${rows.join(', ')})`);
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
     * @param {boolean} [sign] - Whether a single character that is no letter or digit, such as =, stays bare too
     * @returns {string} '' for a missing part
     */
    mathOperand(part, context = {}, sign = false) {
        if (!part) return '';
        const text = settleMathText(this.mathChildrenText(part, context));
        const bare = text.replace(MATH_LOOK_MARKS, '');
        if (text === '' || SIMPLE_MATH_OPERAND.test(bare) || (sign && Array.from(bare).length === 1)) return text;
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
        // A header's or footer's is headersFooters (see parseHeaderFooterPart)
        if (this.inHeaderFooter) return;
        this.embeddedChunks++;
        this.addFinding('embeddedContent', embeddedChunkName(altChunk, this.relationships));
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
     * table style, the default paragraph style (Normal) included (but see defaultStyleYields).
     * The on/off properties in TOGGLE_PROPERTIES (bold, italic, strike, hidden, caps, small caps and
     * the text effects) toggle between a character style and what is under it (17.7.3): on in both is
     * off, and off in the character style leaves the value unchanged. A paragraph style resets a table style's instead, as Word does
     * (MS-OI29500, 17.7.6 and 17.7.8), so a bold heading stays bold in a bold header row. Each of the two takes the
     * document defaults' value where it sets none, and where those turn the property on, it is on when both are
     * on or both off. Direct formatting always sets them outright.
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
            fontSize: this.builtInFontSize(),
            fontSizeCs: this.builtInFontSize(),
            ...defaults,
            ...tableRun,
            ...paragraphRun,
            ...characterRun,
            ...direct
        };

        if (tableRun.fontSize !== undefined && this.yieldingStyles.has(paragraphRun) &&
            characterRun.fontSize === undefined && direct.fontSize === undefined) formatting.fontSize = tableRun.fontSize;

        for (const key of TOGGLE_PROPERTIES) {
            if (key in direct) continue;
            const byDefault = defaults[key] === true;
            const under = paragraphRun[key] ?? tableRun[key] ?? byDefault;
            const character = characterRun[key] ?? byDefault;
            formatting[key] = (under !== character) !== byDefault;
        }
        // A run Word lays out as complex script (w:rtl or w:cs on) shows its Arabic or Hebrew text by the
        // complex-script properties. Text with Latin letters keeps the ordinary ones, which is what
        // Turkish text is formatted by, whatever its w:szCs and w:bCs say.
        if (formatting.rightToLeft || formatting.complexScript) {
            const text = [WORD_NS, MATH_NS].flatMap(ns => childElements(run, 't', ns)).map(t => t.textContent || '').join('');
            if (COMPLEX_SCRIPT_LETTER.test(text) || !/\p{L}/u.test(text)) {
                for (const [key, plain] of Object.entries(COMPLEX_SCRIPT_PROPERTIES)) {
                    if (formatting[key] !== undefined) formatting[plain] = formatting[key];
                }
                if (formatting.fontFamilyCs) formatting.hAnsiFontFamily = formatting.fontFamilyCs;
            }
        }
        for (const key of [...Object.keys(COMPLEX_SCRIPT_PROPERTIES), 'rightToLeft', 'complexScript']) delete formatting[key];
        settleTextFill(formatting);
        if (formatting.textScale > 0 || formatting.letterSpacing < 0 || formatting.fitText) {
            settleSqueezedText(formatting, [WORD_NS, MATH_NS].flatMap(ns => childElements(run, 't', ns)).reduce((sum, t) => sum + (t.textContent.match(/[\p{L}\p{N}]/gu) || []).length, 0));
        } else {
            delete formatting.fitWidth;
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
     * @returns {Array<Object>} Parsed images; one with no data when the drawing shows no picture, with
     *   holdsBoxes when it has text boxes (see removedByAccept)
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
                .map(({ guessed, ...image }) => (boxes.length > 0 && !isDiagram ? { ...image, holdsBoxes: true } : image));
        }

        // A lone picture (or a shape filled with one) is sized from wp:extent, its whole box. A
        // group's background or a fill overlay effect isn't a picture of its own. Several pictures
        // are written as a group's are, whatever holds them.
        const primary = blips.filter(isPrimaryPicture);
        const grouped = group || primary.length > 1 ? primary : [];
        const pictures = grouped.length > 0 ? grouped : [blips[0]];
        const anchor = childElement(drawing, 'anchor', WORDML_DRAWING_NS);
        // Text neither wraps around it nor makes room for it
        const behind = Boolean(anchor) && (liesBehindText(anchor) || Boolean(childElement(anchor, 'wrapNone', WORDML_DRAWING_NS)));
        let embedded = false;
        const images = pictures.map(blip => {
            const image = { type: 'image', width: 0, height: 0, data: null };
            const xfrm = pictureTransform(blip);
            const path = this.embedPicture(image, blip, drawing, pixels => {
                const own = grouped.length > 0 && groupedPictureSize(blip, drawing);
                return own ? { ...own, guessed: false }
                    : pictureSize(extent, extentPoints(xfrm && childElement(xfrm, 'ext', DRAWING_NS)), pixels);
            });
            const crop = path ? this.visibleCrop(pictureCrop(blip), path) : null;
            const turn = path ? pictureTurn(blip, drawing) : null;
            const place = path && pictures.length === 1 && !group && !leftOut &&
                this.pageBackdrop(image, turn, behind, false, (size, page) => drawingPagePosition(anchor, size, page));
            if (place) {
                const fade = pictureFade(blip);
                this.keepBackdrop(image, path, place, Boolean(fade));
                this.queueTransform(image, path, { crop: this.pageCrop(place, crop, turn) || crop, turn, color: fade || pictureColor(blip),
                    effects: hasPictureEffects(blip, [...(fade ? [] : APPLICABLE_BLIP_EFFECTS), 'lum', 'alphaModFix']) }, drawing);
                return null;
            }
            if (path) embedded = true;
            if (path && anchor && (this.inHeaderFooter || liesBehindText(anchor))) this.fitPage(image);
            // Grayscale and Black and White are applied with the crop and turn; other color
            // changes, transparency and frames are only reported
            const color = path ? pictureColor(blip) : null;
            const effects = Boolean(path) && hasPictureEffects(blip);
            if (crop || turn || color || effects || this.needsConversion(path)) {
                this.queueTransform(image, path, { crop, turn, color, effects }, drawing);
            }
            return image;
        }).filter(Boolean);
        // A picture Word floats (wp:anchor: wrapped, behind or in front of the text) is
        // written inline where it is anchored, as the UDF can't position it
        if (embedded && anchor) {
            if (!childElement(anchor, 'wrapTopAndBottom', WORDML_DRAWING_NS)) for (const image of images) this.floatingImages.add(image);
            this.pictureFinding('floatingImages', this.nearestParagraphText(drawing));
        }
        if (grouped.length > 1 || (group && leftOut)) {
            this.pictureFinding('groupedDrawings', this.nearestParagraphText(drawing));
        }
        return images;
    }

    /**
     * Settle which text of some blocks can be seen (see settleSight), and report what can't, once per paragraph
     * @param {Array<Object>} blocks - Parsed paragraphs and tables
     * @param {string} written - The fill they are written on, '' for one that isn't known
     * @param {Object|null} [around] - Where they are, for a paragraph made of several, such as a line of a header's table
     */
    keepUnseenText(blocks, written, around = null) {
        for (const block of blocks) {
            if (block.type === 'table') {
                for (const cell of block.rows.flatMap(row => row.cells)) this.keepUnseenText(cell.blocks || cell.paragraphs, cell.bgColor || written, around);
            } else if (block.type === 'paragraph') {
                // A cell written empty has no place
                const place = this.paragraphPlaces.has(block) ? this.paragraphPlaces.get(block) : around;
                const codes = settleSight([...(block.marker || []), ...block.runs], written, this.onPictures);
                for (const code of place ? codes : []) this.addFinding(code, '', place);
            }
        }
    }

    /**
     * Note a paragraph's floating drawings, to tell once the text around them is known which of them cover it (see
     * reportCovers): those of its runs that are shown, but not the ones in its text boxes
     * @param {Object} paragraph - The parsed paragraph
     * @param {Array<Element>} runs - Its runs
     * @param {Object} styleRun - Run properties from its style (see resolveStyle)
     */
    meetFloating(paragraph, runs, styleRun) {
        if (this.inDiscardedCell) return;
        const holds = [...PICTURE_ELEMENTS, 'AlternateContent'];
        for (const run of runs) {
            if (!Array.from(run.children).some(child => holds.includes(child.localName))) continue;
            const drawings = PICTURE_ELEMENTS.flatMap(name => Array.from(run.getElementsByTagNameNS(WORD_NS, name)))
                .filter(el => !this.isInTextBox(el, run) && this.isInReadBranch(el));
            if (drawings.length === 0 || this.parseRunFormatting(run, styleRun).hidden) continue;
            for (const drawing of drawings) {
                const floating = drawing.localName === 'drawing' ? this.floatingDrawing(drawing) : this.floatingShape(drawing);
                if (floating) {
                    this.floating.push({ ...floating, paragraph, location: copyLocation(this.location),
                        relationships: this.partRelationships || this.relationships });
                }
            }
        }
    }

    /**
     * Give the floating drawings met in one paragraph to the one it is joined to, or left out before
     * @param {Object} from - A parsed paragraph
     * @param {Object} to
     */
    moveFloating(from, to) {
        for (const drawing of this.floating) if (drawing.paragraph === from) drawing.paragraph = to;
    }

    /**
     * A floating DrawingML drawing, or an inline one other than a picture, as reportCovers looks at it
     * @param {Element} drawing - The w:drawing
     * @returns {{front: boolean, behind: boolean, depth: number, members: Array<{element: Element, paint: Object|null, box: Object, text: boolean, picture: boolean}>,
     *   inCell: boolean, size: {width: number, height: number}, wrap: Object|null, at: Function|null}|null} front: it is drawn over the text, which doesn't wrap around it; behind:
     *   it is drawn behind the text; depth: the higher, the nearer; members: its shapes and pictures, what each hides with
     *   (see drawingPaint), where it stands in the drawing and whether it has text of its own or is a picture; inCell: a
     *   table cell it is in, not the page, places it; wrap: the space the text keeps to it (above, below and, unless no line
     *   may stand beside it, sides), null when the text runs on under or over it; at: its place on a page (see placeOnPage), and whether that is its
     *   distance from its paragraph, null for an inline drawing, whose members can only cover one another. null for a
     *   picture in the line, which is among the paragraph's own (see paragraphLines)
     */
    floatingDrawing(drawing) {
        const anchor = childElement(drawing, 'anchor', WORDML_DRAWING_NS);
        const holder = anchor || childElement(drawing, 'inline', WORDML_DRAWING_NS);
        const size = extentPoints(holder && childElement(holder, 'extent', WORDML_DRAWING_NS));
        if (!(size.width >= 0 && size.height >= 0)) return null;
        const pictures = Array.from(holder.getElementsByTagName('*')).filter(el => el.localName === 'pic' &&
            [PICTURE_NS, DRAWING_NS].includes(el.namespaceURI) && !this.isInTextBox(el, drawing) && this.isInReadBranch(el));
        const members = [...this.drawingShapes(drawing), ...pictures].sort((a, b) => (a.compareDocumentPosition(b) & 4 ? -1 : 1)).map(member => ({
            paint: drawingPaint(member) || (lineWeight(member) >= MIN_COVER_HEIGHT ? { blip: null } : null),
            element: member, box: drawingMemberBox(member, drawing, size), text: this.findTextBoxes(member).some(box => this.textBoxShows(box)),
            picture: member.localName === 'pic'
        }));
        if (!anchor) {
            if (pictures.length > 0 && !drawingGroup(drawing)) return null;
            return { front: false, behind: false, depth: 0, members, inCell: false, wrap: null, size, at: null };
        }
        const vertical = childElement(anchor, 'positionV', WORDML_DRAWING_NS);
        const beside = ['', 'paragraph', 'line'].includes((vertical && vertical.getAttribute('relativeFrom')) || '');
        const behind = liesBehindText(anchor);
        const distance = side => (Number(anchor.getAttribute(`dist${side}`)) || 0) / EMUS_PER_POINT;
        const overAndUnder = Boolean(childElement(anchor, 'wrapTopAndBottom', WORDML_DRAWING_NS));
        const wraps = overAndUnder || ['wrapSquare', 'wrapTight', 'wrapThrough'].some(name => childElement(anchor, name, WORDML_DRAWING_NS));
        return {
            front: !behind && Boolean(childElement(anchor, 'wrapNone', WORDML_DRAWING_NS)), behind,
            depth: Number(anchor.getAttribute('relativeHeight')) || 0, members, size,
            // A picture with text only above and below it is laid out as a line of its own
            wrap: wraps && !(overAndUnder && pictures.length > 0) ? { sides: overAndUnder ? null : ['L', 'R'].map(distance), above: distance('T'), below: distance('B') } : null,
            inCell: !['0', 'false', 'off'].includes((anchor.getAttribute('layoutInCell') || '').trim().toLowerCase()),
            at: page => ({ ...drawingPagePosition(anchor, size, page), beside })
        };
    }

    /**
     * The same for a VML shape (see floatingDrawing)
     * @param {Element} element - The w:pict or w:object
     * @returns {Object|null}
     */
    floatingShape(element) {
        const shapes = Array.from(element.getElementsByTagNameNS(VML_NS, '*')).filter(el => VML_SHAPE_ELEMENTS.includes(el.localName) &&
            !isVmlCanvasBackground(el) && !this.isInTextBox(el, element) && this.isInReadBranch(el));
        const outer = shapes.length > 0 ? outermostVmlGroup(shapes[0], element) || shapes[0] : null;
        if (!outer || WATERMARK_SHAPE_IDS.test(outer.getAttribute('id') || '')) return null;
        const floats = isVmlAbsolute(outer, element);
        if (!floats && childElement(outer, 'imagedata', VML_NS)) return null;
        const members = shapes.filter(shape => shape === outer || outer.contains(shape)).map(shape => ({
            element: shape, paint: vmlPaint(shape), box: vmlMemberBox(shape, outer), text: this.findTextBoxes(shape).some(box => this.textBoxShows(box)),
            picture: Boolean(childElement(shape, 'imagedata', VML_NS))
        }));
        const size = vmlShapeSize(outer);
        if (!floats) return { front: false, behind: false, depth: 0, members, inCell: false, wrap: null, size, at: null };
        const depth = Number(vmlStyleValue(outer, 'z-index')) || 0;
        const distance = side => {
            const length = vmlStyleLength(outer, `mso-wrap-distance-${side}`);
            // Word's own distance beside a shape, and none above and below it, unless it says otherwise
            return length ? vmlLengthToPoints(outer, 'width', length) || 0 : ['left', 'right'].includes(side) ? 9 : 0;
        };
        const overAndUnder = Array.from(outer.children).some(el => el.localName === 'wrap' && (el.getAttribute('type') || '').trim().toLowerCase() === 'topandbottom');
        return {
            front: depth >= 0 && !isVmlWrapped(outer), behind: depth < 0, depth, members, size,
            wrap: isVmlWrapped(outer) && !size.guessed ? { sides: overAndUnder ? null : ['left', 'right'].map(distance), above: distance('top'), below: distance('bottom') } : null,
            inCell: !['f', 'false', '0'].includes((outer.getAttributeNS(OFFICE_NS, 'allowincell') || '').trim().toLowerCase()),
            at: page => ({ ...vmlPagePosition(outer, size, page),
                beside: ['', 'text', 'line'].includes((vmlStyleValue(outer, 'mso-position-vertical-relative') || '').toLowerCase()) })
        };
    }

    /**
     * Whether a floating text box stands past an edge of the page. One placed by its paragraph is looked at sideways only:
     * how far down the page that is can only be estimated.
     * @param {Element} textBox - The w:txbxContent
     * @returns {boolean}
     */
    isBoxOffPage(textBox) {
        let outer = textBox.parentElement;
        while (outer && !(outer.namespaceURI === WORD_NS && PICTURE_ELEMENTS.includes(outer.localName))) outer = outer.parentElement;
        const drawing = outer && this.page ? (outer.localName === 'drawing' ? this.floatingDrawing(outer) : this.floatingShape(outer)) : null;
        const member = drawing && drawing.at && drawing.members.find(({ element }) => element.contains(textBox));
        if (!member) return false;
        return this.pagesAround(textBox).every(page => {
            const { left, top, beside } = drawing.at(page);
            const isPast = (from, length, side, drift) => from + length + drift <= EDGE_SLACK || from >= side - EDGE_SLACK;
            return isPast(left + member.box.left, member.box.width, page.width, this.columnDrift(textBox, page)) ||
                (!beside && isPast(top + member.box.top, member.box.height, page.height, 0));
        });
    }

    /**
     * The pages something may stand on: its own section's, or every section's for what a header, footer or note holds
     * @param {Element} element
     * @returns {Array<Object>} See pageGeometry
     */
    pagesAround(element) {
        const all = this.sectionPages;
        const own = all.length > 1 && element.ownerDocument === this.document
            ? all.find(({ sectPr }) => element.compareDocumentPosition(sectPr) & 4) : null;
        return own ? [own.page] : all.length > 0 ? all.map(({ page }) => page) : [this.page];
    }

    /**
     * The page of each section, in document order
     * @returns {Array<{sectPr: Element, page: Object}>} See pageGeometry; what a section doesn't say is the main one's
     */
    readSectionPages() {
        return this.bodySections().filter(Boolean).map(sectPr => {
            const read = (name, attribute) => {
                const holder = childElement(sectPr, name);
                return holder && this.measureToPoints(holder.getAttribute(`w:${attribute}`));
            };
            const [width, height] = ['w', 'h'].map(side => read('pgSz', side));
            const page = { ...this.page, ...(width > 0 && height > 0 && { width, height }), hasColumns: hasColumns(sectPr) };
            for (const side of ['left', 'right', 'top', 'bottom']) page[side] = read('pgMar', side) ?? page[side];
            return { sectPr, page };
        });
    }

    /**
     * How much farther to the right than the text's left edge the column something stands in may begin, in points: a
     * table's cell or one of several columns of text may be anywhere across the page
     * @param {Element} element
     * @param {Object} page - See pagesAround
     * @returns {number}
     */
    columnDrift(element, page) {
        return inTableCell(element) || page.hasColumns ? Math.max(0, page.width - page.left - page.right) : 0;
    }

    /**
     * The room a text box has for its text, if its shape has a size of its own
     * @param {Element} textBox - The w:txbxContent
     * @returns {{width: number, height: number}|null} Points, from side to side of the text and from its top to the box's
     *   bottom edge; null for a box that grows with its text or shrinks it, one whose text is turned or goes on in
     *   another box, and one that doesn't say how high it is
     */
    textBoxRoom(textBox) {
        const holder = textBox.parentElement;
        const shape = holder && holder.parentElement;
        if (!shape) return null;
        if (shape.namespaceURI === WORDPROCESSING_SHAPE_NS && shape.localName === 'wsp') {
            const body = childElement(shape, 'bodyPr', WORDPROCESSING_SHAPE_NS);
            const read = name => (body && body.getAttribute(name)) || '';
            const grows = ['spAutoFit', 'normAutofit'].some(name => body && childElement(body, name, DRAWING_NS));
            if (!body || grows || !['', 'horz'].includes(read('vert')) || continuesInAnotherBox(shape)) return null;
            let drawing = shape.parentElement;
            while (drawing && !(drawing.namespaceURI === WORD_NS && drawing.localName === 'drawing')) drawing = drawing.parentElement;
            const inline = drawing && (childElement(drawing, 'inline', WORDML_DRAWING_NS) || childElement(drawing, 'anchor', WORDML_DRAWING_NS));
            const size = extentPoints(inline && childElement(inline, 'extent', WORDML_DRAWING_NS));
            const properties = childElement(shape, 'spPr', WORDPROCESSING_SHAPE_NS);
            if (!(size.width > 0 && size.height > 0) || isSideways(xfrmTurn(properties && childElement(properties, 'xfrm', DRAWING_NS)).units)) return null;
            const box = drawingMemberBox(shape, drawing, size);
            const inset = (name, usual) => (/^-?\d+$/.test(read(name)) ? Number(read(name)) / EMUS_PER_POINT : usual);
            return {
                width: read('wrap') === 'none' ? MAX_PICTURE_SIDE : box.width - inset('lIns', TEXT_BOX_INSETS.side) - inset('rIns', TEXT_BOX_INSETS.side),
                height: box.height - inset('tIns', TEXT_BOX_INSETS.top)
            };
        }
        if (shape.namespaceURI !== VML_NS || holder.namespaceURI !== VML_NS || holder.localName !== 'textbox') return null;
        const style = (element, name) => (vmlStyleValue(element, name) || '').toLowerCase();
        const { width, height, guessed } = vmlShapeSize(shape);
        const relative = parseFloat(style(shape, 'mso-height-percent')) > 0;
        if (guessed || relative || ['t', 'true'].includes(style(holder, 'mso-fit-shape-to-text')) || style(holder, 'layout-flow').startsWith('vertical') ||
            continuesInAnotherBox(shape) || isSideways(vmlStyleTurn(shape).units || 0)) return null;
        const insets = (holder.getAttribute('inset') || '').split(',').map(part => /^\s*(-?[\d.]+)\s*([a-z]*)\s*$/i.exec(part))
            .map(match => match && parseFloat(match[1]) * VML_POINTS_PER_UNIT[match[2].toLowerCase() || 'px']);
        const inset = (index, usual) => (Number.isFinite(insets[index]) && insets[index] !== null ? insets[index] : usual);
        return {
            width: style(shape, 'mso-wrap-style') === 'none' ? MAX_PICTURE_SIDE : width - inset(0, TEXT_BOX_INSETS.side) - inset(2, TEXT_BOX_INSETS.side),
            height: height - inset(1, TEXT_BOX_INSETS.top)
        };
    }

    /**
     * Whether a paragraph's words stand past the edges of the page, moved there by its indents or its frame
     * @param {Object} stands - Its indents as the document gives them (see givenIndents), its alignment and its frame's place
     * @param {Array<Object>} items - Its parsed items
     * @param {Element} para - Its w:p element
     * @param {boolean} isOwnColumn - Whether its column is the page's, not a cell's or a text box's that may be anywhere on it
     * @returns {boolean}
     */
    standsOffPage({ framePlace, ...layout }, items, para, isOwnColumn) {
        const { leftIndent, rightIndent, firstLineIndent } = layout;
        if (!this.page || (!framePlace && Math.min(leftIndent, rightIndent, leftIndent + firstLineIndent) >= 0) ||
            !items.some(item => item.type === 'text' && HAS_WORDS.test(item.text))) return false;
        return this.pagesAround(para).every(page => (framePlace ? this.isFramePast(framePlace, page, this.columnDrift(para, page))
            : this.isIndentedPast(layout, items, page, isOwnColumn && !page.hasColumns)));
    }

    /** Whether a frame (see framePlace) stands past the edges of a page */
    isFramePast({ x, y, across, down, width }, page, drift) {
        const start = x + (across === 'page' ? 0 : page.left);
        return start >= page.width - EDGE_SLACK || start + (width || page.width) + drift <= EDGE_SLACK || y + (down === 'margin' ? page.top : 0) >= page.height - EDGE_SLACK;
    }

    /** Whether a line of a paragraph stands past the edges of a page by its indents (see standsOffPage) */
    isIndentedPast(layout, items, { width, left, right }, isOwnColumn) {
        const column = isOwnColumn ? width - left - right : this.tableSpace.width;
        // Text in the margin is seen, and how far a cell or text box is from the page's edges isn't known
        const from = isOwnColumn ? -left : -width;
        const to = isOwnColumn ? width - left : width;
        const lines = paragraphLines({ ...layout, runs: items }, 0, column, this.tabInterval || DEFAULT_TAB_INTERVAL, this.floatingImages);
        return lines.some(({ spans }) => spans.some(([start, end]) => end > start && (start < from - EDGE_SLACK || start > to - EDGE_SLACK)));
    }

    /**
     * The text box or table cell of a fixed height a paragraph of a footnote or endnote is in
     * @param {Element} para - The w:p element
     * @param {Element} note - The w:footnote or w:endnote element
     * @returns {Element|null} The w:txbxContent, or the w:tc of a row of an exact height
     */
    noteRoomAround(para, note) {
        for (let el = para.parentElement; el && el !== note; el = el.parentElement) {
            if (el.namespaceURI !== WORD_NS) continue;
            if (el.localName === 'txbxContent') return el;
            const trPr = el.localName === 'tc' && childElement(el.parentElement, 'trPr');
            const trHeight = trPr && childElement(trPr, 'trHeight');
            if (trHeight && trHeight.getAttribute('w:hRule') === 'exact' && this.rowHeight(trPr)) return el;
        }
        return null;
    }

    /**
     * Whether a text box, table cell or frame of a fixed height has a line Word doesn't show (see reportClippedText)
     * @param {{room: {width: number, height: number}, blocks: Array<Object>, cutsLines: boolean}} box
     * @param {number|undefined} defaultTabStop - See readDefaultTabStop
     * @returns {boolean}
     */
    hidesLines({ room, blocks, cutsLines }, defaultTabStop) {
        const column = { left: 0, width: Math.max(room.width, MIN_TEXT_COLUMN) };
        const { lines } = this.storyLayout(blocks, 0, defaultTabStop > 1 ? defaultTabStop : 36, column);
        const shown = lines.filter(({ spans, pictures }) => spans.length > 0 || pictures.length > 0);
        const last = shown[shown.length - 1];
        // A row, frame or box may be set lower than a single line, to hide it: one can't be read when no more than the tips of
        // its small letters show. Word puts the space of a wider line spacing under the line.
        const readableFrom = ({ start, height, size }) => start.flow * (1 - LAYOUT_DRIFT) +
            (size > 0 ? Math.max(0, Math.min(height, size * SINGLE_LINE_HEIGHT) - size * (DESCENT + SMALL_LETTERS * (1 - READABLE_SHARE))) : 0);
        if (cutsLines) return shown.some(line => readableFrom(line) >= room.height);
        // A small box, such as one to tick, shows its only line right up to its edge
        return (shown.length > 1 && last.start.flow * (1 - LAYOUT_DRIFT) >= room.height) ||
            (shown.length > 0 && shown[0].spans.length > 0 && readableFrom(shown[0]) >= room.height + TEXT_BOX_INSETS.top);
    }

    /**
     * Report each text box, table cell and frame of a fixed height with a line below its bottom edge, where Word doesn't show
     * it, and each picture an exact line height cuts off: all of the text and the whole picture are written. Where the lines are is only estimated, so the text is kept; the finding doesn't quote it,
     * as it would show what was hidden. Each box gets clipped: whether it was reported.
     * @param {number|undefined} defaultTabStop - See readDefaultTabStop
     */
    reportClippedText(defaultTabStop) {
        for (const box of this.fixedBoxes) {
            box.clipped = this.hidesLines(box, defaultTabStop);
            if (box.clipped) this.outOfSight.push(box);
        }
        for (const { blocks, location } of this.outOfSight) {
            hideFromNotes(this.flattenToParagraphs(blocks.filter(({ type }) => type !== 'pageBreak')));
            this.addFinding('clippedText', '', location);
        }
        const reported = new Set(this.outOfSight.flatMap(({ blocks }) => blocks));
        for (const { paragraph, location } of this.cutPictures) {
            if (!reported.has(paragraph)) this.addFinding('clippedText', '', location);
        }
    }

    /**
     * Report the paragraphs in frames of an exact height, as those in other frames are where they are parsed. One in a
     * frame that hides text in Word isn't quoted (see reportClippedText, which comes first).
     */
    reportExactFrames() {
        for (const { example, location, box } of this.exactFrames.values()) {
            this.addFinding('textFrames', box && box.clipped === false ? example : '', location);
        }
    }

    /**
     * Report the rows whose height is kept only roughly. One with text the row hides in Word isn't quoted
     * (see reportClippedText, which comes first).
     */
    reportRowHeights() {
        for (const { example, location, boxes } of this.tallRows) {
            this.addFinding('rowHeights', boxes.every(({ clipped }) => clipped === false) ? example : '', location);
        }
    }

    /**
     * The cells of a table row of an exact height, as reportClippedText looks at them. One merged with the
     * cells below it is as high as their rows together, if they have an exact height too: another row grows with it.
     * @param {Object} table - The parsed table, the row's cells and their blocks included
     * @param {number} i - The row's index
     * @param {Object} source
     * @param {Array<Array<Object>>} source.merges - See verticalMerges
     * @param {function(number): boolean} source.isExact - Whether the row of an index has an exact height
     * @param {function(number): ?Element} source.propertiesOf - The w:tcPr of the row's cell of an index
     * @param {function(?Element): Object} source.marginsOf - The margins in twips it gives the cell
     * @param {function(number): Object} source.locationOf - Where that cell is
     * @returns {Array<Object>}
     */
    exactRowBoxes(table, i, { merges, isExact, propertiesOf, marginsOf, locationOf }) {
        const boxes = [];
        let column = table.rows[i].gridBefore || 0;
        table.rows[i].cells.forEach((cell, j) => {
            const width = table.columnWidths.slice(column, column += cell.colspan).reduce((sum, w) => sum + w, 0);
            if (merges[i][j].joinsAbove) return;
            let height = 0;
            for (let k = i; k === i || (merges[k] && merges[k].some(merge => merge.joinsAbove && merge.first === cell)); k++) {
                if (!isExact(k)) return;
                height += table.rows[k].height;
            }
            const tcPr = propertiesOf(j);
            const direction = tcPr && childElement(tcPr, 'textDirection');
            if (direction && VERTICAL_TEXT_DIRECTIONS.includes(direction.getAttribute('w:val'))) return;
            const margins = marginsOf(tcPr);
            const room = { width: width - (margins.left + margins.right) / 20, height: height - margins.top / 20 };
            let blocks = cell.blocks.filter(block => !this.textBoxBlocks.has(block));
            if (this.tablesAsLines) {
                // Their paragraphs are taken apart when they are written (see tableLines)
                if (blocks.some(block => block.type === 'table')) return;
                blocks = blocks.map(block => ({ ...block, runs: [...block.runs] }));
            }
            boxes.push({ room, blocks, location: locationOf(j), cutsLines: true, clipped: null });
        });
        return boxes;
    }

    /**
     * Take in which words of the written text can be seen, and which can't, before the findings are listed
     * @param {Array<Object>} blocks - Parsed paragraphs and tables, header, footer and body
     */
    meetWords(blocks) {
        const read = items => this.unseenWords.read(items.filter(item => item.type === 'text' || item.type === 'tab' || item.type === 'break')
            .map(item => ({ text: item.type === 'text' ? item.text : ' ', isSeen: !UNSEEN_ITEMS.has(item) })));
        for (const paragraph of this.flattenToParagraphs(blocks.filter(block => block.type !== 'pageBreak'))) {
            read([...(paragraph.marker || []), { type: 'tab' }, ...paragraph.runs]);
        }
        for (const paragraphs of Object.values(this.noteParagraphs).flatMap(notes => Object.values(notes))) {
            for (const { marker, items } of paragraphs) read([...(marker || []), { type: 'tab' }, ...items]);
        }
    }

    /**
     * Report hidden text that is left out. The finding doesn't quote it, nor may any other.
     * @param {string} text
     * @param {Object} [location] - See addFinding
     */
    reportHidden(text, location = this.location) {
        this.unseenWords.read([{ text, isSeen: false }]);
        this.addFinding('hiddenText', '', location);
    }

    /**
     * Report each text box that shows something, once it is known which text can't be seen: the finding quotes the
     * first words that can.
     */
    reportTextBoxes() {
        for (const { shown, blocks, location } of this.textBoxNotes) {
            if (!shown) continue;
            const example = blocks.filter(block => block.type !== 'pageBreak').flatMap(block => (block.type === 'table' ? this.flattenToParagraphs([block]) : [block]))
                .map(block => quotableText(block.runs)).find(text => text.trim() !== '');
            this.addFinding('textBoxes', shortExample(example || ''), location);
        }
    }

    /**
     * The estimated layouts of the page's texts (see storyLayout), made when they are first asked for
     * @param {Array<Object>} elements - The body's blocks
     * @param {{header: Array<Object>|null, footer: Array<Object>|null}} headersFooters
     * @param {Object} pageSetup - See parsePageSetup
     * @param {number|undefined} defaultTabStop - See readDefaultTabStop
     * @returns {function(): {body: Object, margins: Array<Object>}} margins: of the headers and footers
     */
    pageStories(elements, headersFooters, pageSetup, defaultTabStop) {
        let stories = null;
        return () => {
            if (stories) return stories;
            const { page } = this;
            const tabInterval = defaultTabStop > 1 ? defaultTabStop : 36;
            const lay = (blocks, top) => this.storyLayout(blocks || [], top, tabInterval);
            const header = lay(headersFooters.header, page.header);
            const footerTop = page.height - pageSetup.footerOffset - lay(headersFooters.footer, 0).height;
            // The first pages' own headers stand at the top of the page, not in the body's text
            const letterheads = [...this.letterheads.values()];
            const inLetterhead = new Set(letterheads.flat());
            const margins = [header, lay(headersFooters.footer, footerTop), ...letterheads.map(blocks => lay(blocks, page.header))];
            const body = lay(elements.filter(block => !inLetterhead.has(block)), Math.max(page.top, page.header + header.height));
            stories = { body, margins };
            return stories;
        };
    }

    /**
     * Settle what the text of the text boxes without a plain fill stands on (see markBackdrop): their gradient or pattern;
     * for a box with no fill, the shape under it in its group, or the page or table cell when nothing else is drawn there.
     * Where that can't be told, the text is left as it is, and noted if it may have been unseen (see doubtfulText).
     * @param {Function} pageStories - See pageStories
     */
    settleBoxText(pageStories) {
        const owners = new Map(this.floating.flatMap(drawing => drawing.members.map((member, index) => [member.element, { drawing, index }])));
        const areas = new Map();
        // A line as thick as a band is drawn behind a title too
        const paints = ({ element }) => showsOnPage(this.shapeFill(element)) || lineWeight(element) >= MIN_COVER_HEIGHT;
        // The drawings that paint something, with which of their members do, looked up when first needed
        let painted = null;
        const painters = () => {
            painted = painted || this.floating.map(drawing => ({ drawing, shows: drawing.members.map(paints) }))
                .filter(({ shows }) => shows.length === 0 || shows.includes(true));
            return painted;
        };
        for (const { textBox, blocks, paragraph, around, location } of this.textBoxNotes) {
            const items = this.flattenToParagraphs(blocks.filter(block => block.type !== 'pageBreak'))
                .flatMap(block => [...(block.marker || []), ...block.runs]).filter(item => item.backdrop === '');
            const shape = textBoxShape(textBox);
            if (items.length === 0 || !shape) continue;
            const own = this.shapeFill(shape);
            if (own && own.length === 0) for (const item of items) this.onPictures.add(item);
            settleBackdrop(items, own || this.colorsBehind({ shape, paragraph, around, location }, owners.get(shape), painters, pageStories, areas));
        }
    }

    /**
     * What is drawn behind a text box that has no fill
     * @param {{shape: Element, paragraph: Object|null, around: string|undefined, location: Object}} box - around: the fill of the text
     *   box it is in, '' for one that isn't known, undefined for one that is in none
     * @param {{drawing: Object, index: number}|undefined} owner - The floating drawing or group it is in, and its place there
     * @param {function(): Array<{drawing: Object, shows: Array<boolean>}>} painters - The floating drawings that paint something, and
     *   which of their members do
     * @param {Function} pageStories - See pageStories
     * @param {Map<Object, Array<Object>>} areas - Where the members of each drawing, and the fills and pictures of each story, stand, as
     *   far as already looked up
     * @returns {Array<string>|null} See settleBackdrop; null when nothing but the page or its table cell is
     */
    colorsBehind({ shape, paragraph, around, location }, owner, painters, pageStories, areas) {
        const covers = (from, length, start, size) => Math.min(from + length, start + size) - Math.max(from, start);
        if (owner) {
            const { members } = owner.drawing;
            const { box } = members[owner.index];
            for (let k = owner.index - 1; k >= 0; k--) {
                const under = members[k].box;
                const fill = lineWeight(members[k].element) >= MIN_COVER_HEIGHT ? [] : this.shapeFill(members[k].element);
                const [across, down] = [covers(box.left, box.width, under.left, under.width), covers(box.top, box.height, under.top, under.height)];
                if (!fill || !(across > 0 && down > 0)) continue;
                // One that isn't opaque, or leaves a part of the box to what is under it, is only one of the things behind the text
                const whole = across >= box.width - 1 && down >= box.height - 1 && members[k].paint;
                if (whole) return fill;
                if (showsOnPage(fill)) return [];
            }
            if (this.canvasPaints(shape)) return [];
        }
        if (around !== undefined) {
            let outer = shape.parentElement;
            while (outer && !(outer.namespaceURI === WORD_NS && outer.localName === 'txbxContent')) outer = outer.parentElement;
            return around && !(outer && this.drawsBeside(outer, shape)) ? [around] : [];
        }
        // The page's own color isn't written, nor is what another section's or page's header draws
        if (this.pageColorShown || this.unreadBackdrops) return [];

        const own = owner ? owner.drawing : { front: false, behind: false, depth: 0, at: null, paragraph, location };
        // Behind the text, in it, or in front of it
        const layer = ({ behind, at }) => (behind ? 0 : at ? 2 : 1);
        const others = painters().filter(({ drawing: other }) => other !== own &&
            (layer(other) < layer(own) || (own.at && layer(other) === layer(own) && other.depth <= own.depth)));
        const { body, margins } = pageStories();
        const stories = [body, ...margins];
        // What is in the text itself: its pictures, and the fills of table cells and paragraphs
        const drawn = stories.flatMap(story => {
            if (!areas.has(story)) {
                const pictures = story.lines.flatMap(({ pictures: spans, start, height, page, drift }) => spans.map(([left, right]) =>
                    ({ page, drift, flow: start.flow, top: start.page, height, left, width: right - left })));
                areas.set(story, [...story.fills.filter(({ color }) => showsOnPage([color])), ...pictures].map(area => ({ ...area, story })));
            }
            return areas.get(story);
        });
        if (others.length === 0 && drawn.length === 0) return null;

        const areasOf = drawing => {
            if (!areas.has(drawing)) areas.set(drawing, this.drawingAreas(drawing, stories));
            return areas.get(drawing);
        };
        const story = stories.find(({ places }) => places.has(own.paragraph));
        if (!story) return [];
        const place = story.places.get(own.paragraph);
        let area;
        if (own.at) {
            area = areasOf(own)[owner.index];
        } else {
            // In a line of its paragraph
            area = { story, page: place.page, drift: place.drift, flow: place.flow, top: place.top, height: Math.max(place.height || 0, own.size ? own.size.height : 0), left: 0, width: this.page.width };
        }
        const columns = story === body && this.sections.some(({ sectPr }) => sectPr && hasColumns(sectPr));
        const near = other => {
            if (!other || (other.apart && other.story === story)) return true;
            if (!columns && !(Math.min(area.left + area.width, other.left + other.width) - Math.max(area.left, other.left) > 0)) return false;
            const touches = (start, end, slack) => Math.min(start + area.height, end + other.height) - Math.max(start, end) > -slack;
            if (other.story === story && area.flow !== null && other.flow !== null) {
                return touches(area.flow, other.flow, LAYOUT_SLACK + Math.min(MAX_LAYOUT_DRIFT, Math.abs(area.flow - other.flow) * LAYOUT_DRIFT));
            }
            // A header is on every page, and a page's number may be one off
            const drift = Math.max(area.drift, other.drift);
            if (other.story === story && Math.abs(area.page - other.page) > (drift > 0 ? 1 : 0)) return false;
            // How high one placed by the page itself stands is known
            const unsure = Math.max(area.flow === null ? 0 : area.drift, other.flow === null ? 0 : other.drift);
            return touches(area.top, other.top, LAYOUT_SLACK + Math.min(MAX_LAYOUT_DRIFT, unsure));
        };
        // The fill of the cell the box is in is what its text is written on
        const inOwnCell = ({ cell }) => {
            for (let at = place.cell; at; at = at.outer) if (at === cell) return Boolean(cell);
            return false;
        };
        return drawn.some(other => !inOwnCell(other) && near(other)) ||
            others.some(({ drawing, shows }) => areasOf(drawing).some((at, i) => shows[i] !== false && near(at))) ? [] : null;
    }

    /**
     * Where the members of a drawing stand
     * @param {Object} drawing - See meetFloating
     * @param {Array<Object>} stories - See storyLayout
     * @returns {Array<Object|null>} In the order of its members, or of the drawing itself when it has none; null where that isn't known
     */
    drawingAreas(drawing, stories) {
        const story = stories.find(({ places }) => places.has(drawing.paragraph));
        const boxes = drawing.members.length > 0 ? drawing.members.map(({ box }) => box) : [{ left: 0, top: 0, ...drawing.size }];
        if (!story) return boxes.map(() => null);
        const place = story.places.get(drawing.paragraph);
        // A group in the text is somewhere in its paragraph
        const spot = drawing.at ? this.drawingSpot(drawing, place) : { left: 0, top: place.top, rise: 0 };
        return boxes.map(box => ({
            story, page: place.page, drift: place.drift, flow: spot.rise === null ? null : place.flow + spot.rise + (drawing.at ? box.top : 0),
            top: spot.top + (drawing.at ? box.top : 0), height: drawing.at ? box.height : Math.max(place.height || 0, drawing.size.height),
            left: drawing.at ? spot.left + box.left : 0, width: drawing.at ? box.width : this.page.width
        }));
    }

    /**
     * Whether the drawing canvas a shape is in has a background of its own
     * @param {Element} shape
     * @returns {boolean}
     */
    canvasPaints(shape) {
        for (let el = shape.parentElement; el; el = el.parentElement) {
            if (el.namespaceURI === WORDPROCESSING_CANVAS_NS && el.localName === 'wpc') {
                const background = childElement(el, 'bg', WORDPROCESSING_CANVAS_NS);
                return Boolean(background) && Array.from(background.children).some(fill => /Fill$/.test(fill.localName) && fill.localName !== 'noFill');
            }
            if (el.namespaceURI === VML_NS && el.localName === 'group') {
                const first = Array.from(el.children).find(child => child.namespaceURI === VML_NS && VML_SHAPE_ELEMENTS.includes(child.localName));
                if (first && isVmlCanvasBackground(first)) return this.shapeFill(first) !== null;
            }
        }
        return false;
    }

    /**
     * Report each drawing in front of the text that lies on words, a covered name, say, or on a picture, such as a
     * blacked out part of a screenshot: the UDF has neither the shape nor its place, so what is under it shows. Where the lines are is only estimated (see storyLayout), so nothing is
     * left out for it, and a doubtful case is reported. The finding quotes nothing, as it would show what was covered.
     * @param {Function} pageStories - See pageStories
     */
    async reportCovers(pageStories) {
        const covers = this.floating.filter(({ front, members }) => (front || members.length > 1) && members.some(({ paint }) => paint));
        if (covers.length === 0) return;
        const { body, margins } = pageStories();

        const opaque = new Map();
        const hides = async ({ blip }, relationships) => {
            if (!blip) return true;
            const id = this.pictureRelationship(blip, relationships);
            const path = id && Object.prototype.hasOwnProperty.call(relationships, id) && relationships[id].path;
            const file = this.partFile(path);
            if (!file || this.unreadableImages.has(path)) return false;
            if (!opaque.has(path)) {
                const bytes = await this.readPart(file);
                opaque.set(path, await isOpaquePicture(bytes, imageFormat(bytes)));
            }
            return opaque.get(path);
        };

        const spots = new Map();
        for (const cover of covers) {
            const stories = isInMargin(cover) ? margins : [body, ...margins];
            for (const [i, { paint }] of cover.members.entries()) {
                const under = paint && this.contentUnder(cover, i, stories, spots);
                if (!under || !await hides(paint, cover.relationships)) continue;
                hideFromNotes(under);
                this.addFinding('coveredText', '', cover.location);
                break;
            }
        }
    }

    /**
     * A paragraph as it stands on its own page, before its layout was scaled to the written one
     * (see scaleWideLayout), as the drawings on it are placed on that page
     * @param {Object} paragraph
     * @returns {Object}
     */
    ownLayout(paragraph) {
        const factor = this.layoutFactors.get(paragraph);
        if (!factor) return paragraph;
        const own = { ...paragraph };
        scaleLayout(own, 1 / factor);
        return own;
    }

    /**
     * About where the lines and paragraphs of a story, such as the body, stand. Text keeps clear of the drawings it wraps
     * around where they leave it no room beside them, from the paragraph they are anchored in on.
     * @param {Array<Object>} blocks - Its paragraphs and tables
     * @param {number} top - Where it starts on the page, in points
     * @param {number} tabInterval - Points between the default tab stops
     * @param {{left: number, width: number}} [column] - Where its text runs, by default between the page's margins
     * @returns {{lines: Array<Object>, places: Map<Object, Object>, fills: Array<Object>, height: number}} lines: those with words or pictures,
     *   each with its paragraph (block), where its letters are from top to bottom, in the story as if it had one long page (flow) and on its page
     *   (letters), how far off the latter may be (drift), and where it starts and how high it is; places: each paragraph's, and its cell's;
     *   fills: the shaded cells and paragraphs, apart for one that stands elsewhere on the page than laid out here
     */
    storyLayout(blocks, top, tabInterval, column = null) {
        const { page } = this;
        const { left: start, width: across } = column || { left: page.left, width: page.width - page.left - page.right };
        const given = new Set(blocks);
        const pageEnd = page.height - page.bottom;
        const lines = [];
        const places = new Map();
        const fills = [];
        // The drawings the text keeps clear of, by paragraph, and the room they take from there on. Those in the line make it higher.
        const wrapped = new Map();
        const inline = new Map();
        if (!column) {
            for (const drawing of this.floating) {
                if (drawing.wrap) wrapped.set(drawing.paragraph, [...(wrapped.get(drawing.paragraph) || []), drawing]);
                if (!drawing.at) inline.set(drawing.paragraph, Math.max(inline.get(drawing.paragraph) || 0, drawing.size.height));
            }
        }
        let taken = [];
        // Word sets a line that finds no room beside such drawings below the first of them to end
        const clear = (at, height, from, to) => {
            for (;;) {
                const beside = taken.filter(({ page: on, top: start, bottom, left, right }) => on === at.page &&
                    at.y + height > start && at.y < bottom && left < to && right > from);
                if (beside.length === 0) return;
                let room = 0;
                let x = from;
                for (const { left, right } of beside) {
                    room = Math.max(room, Math.min(to, left) - x);
                    x = Math.max(x, right);
                }
                if (Math.max(room, to - x) >= MIN_WRAPPED_LINE) return;
                const bottom = Math.min(...beside.map(area => area.bottom));
                at.flow += bottom - at.y;
                at.y = bottom;
            }
        };
        const down = (at, height) => {
            at.flow += height;
            at.y += height;
            at.drift += height * LAYOUT_DRIFT;
        };
        const nextPage = at => {
            at.y = page.top;
            at.page++;
        };
        const lay = (block, at, left, width, cell, apart = false) => {
            // The page starts here for certain
            const breakPage = () => {
                nextPage(at);
                at.drift = 0;
            };
            if (block.type === 'pageBreak' || block.startsPage) breakPage();
            if (block.type === 'table') {
                layTable(block, at, left, width, cell, apart || this.placedApart.has(block));
                return;
            }
            // A text box's text isn't in the lines (see contentUnder), but in its own story's
            if (block.type !== 'paragraph' || (this.textBoxBlocks.has(block) && !(column && given.has(block)))) return;
            const own = this.ownLayout(block);
            const ownLines = paragraphLines(own, left, width, tabInterval, this.floatingImages);
            if (inline.has(block) && own.lineRule !== 'exact' && ownLines.every(({ height }) => height < inline.get(block))) ownLines[0].height = inline.get(block);
            const from = left + (own.leftIndent || 0);
            const to = left + width - (own.rightIndent || 0);
            taken = taken.filter(({ page: on }) => on === at.page);
            clear(at, ownLines[0].height, from, to);
            const place = { ...at, top: at.y, left, width, cell, before: block.spaceBefore || 0 };
            places.set(block, place);
            for (const drawing of wrapped.get(block) || []) {
                const spot = this.drawingSpot(drawing, place);
                const { sides, above, below } = drawing.wrap;
                // One in a table cell leaves the cells beside it alone
                const inCell = cell && drawing.inCell;
                taken.push({ page: at.page, top: spot.top - above, bottom: spot.top + drawing.size.height + below,
                    left: sides ? spot.left - sides[0] : inCell ? left : -Infinity, right: sides ? spot.left + drawing.size.width + sides[1] : inCell ? left + width : Infinity });
            }
            taken.sort((a, b) => a.left - b.left);
            const highlighted = own.runs.find(item => item.background);
            const color = this.shadings.get(block) || (highlighted && highlighted.background);
            if (color) fills.push({ color, apart: apart || this.placedApart.has(block), page: at.page, drift: at.drift, flow: at.flow, top: at.y, left, width, height: 0 });
            const fill = color ? fills[fills.length - 1] : null;
            down(at, block.spaceBefore || 0);
            for (const { height, size, spans, pictures, ends } of ownLines) {
                clear(at, height, from, to);
                if (at.y + height > pageEnd && at.y > page.top) nextPage(at);
                if (spans.length > 0 || pictures.length > 0) {
                    // The small letters, from the baseline up, which is where a word is read
                    const base = height - size * DESCENT;
                    const span = [base - size * SMALL_LETTERS, base];
                    lines.push({ block, spans, pictures, height, size, page: at.page, drift: at.drift, start: { flow: at.flow, page: at.y },
                        flow: span.map(y => at.flow + y), letters: span.map(y => at.y + y) });
                }
                down(at, height);
                if (ends === 'pageBreak' && !cell) breakPage();
            }
            down(at, block.spaceAfter || 0);
            place.height = at.flow - place.flow;
            if (fill) fill.height = place.height;
        };
        const layTable = (table, at, left, width, outer, apart) => {
            const total = table.columnWidths.reduce((sum, column) => sum + column, 0);
            const scale = total > width * 1.1 ? width / total : 1;
            for (const row of table.rows) {
                const start = { ...at };
                let column = row.gridBefore || 0;
                let end = { ...at };
                down(end, row.height || 0);
                const filled = [];
                for (const cell of row.cells) {
                    const x = left + table.columnWidths.slice(0, column).reduce((sum, part) => sum + part, 0) * scale;
                    const across = table.columnWidths.slice(column, column += cell.colspan).reduce((sum, part) => sum + part, 0) * scale;
                    const own = { ...start };
                    const room = Math.max(MIN_TEXT_COLUMN, across - 2 * CELL_TEXT_INSET);
                    const edges = { top: start.y, flow: start.flow, outer };
                    for (const block of cell.blocks || cell.paragraphs) lay(block, own, x + CELL_TEXT_INSET, room, edges, apart);
                    if (own.flow > end.flow) end = own;
                    if (cell.bgColor) filled.push({ color: cell.bgColor, apart, cell: edges, page: start.page, drift: start.drift, flow: start.flow, top: start.y, left: x, width: across });
                }
                for (const fill of filled) fills.push({ ...fill, height: end.flow - start.flow });
                Object.assign(at, end);
            }
        };
        const at = { flow: 0, y: top, page: 0, drift: 0 };
        for (const block of blocks) lay(block, at, start, across, null);
        return { lines, places, fills, height: at.flow };
    }

    /**
     * Where a drawing stands on the page its paragraph is on
     * @param {Object} drawing - See meetFloating; one that has a place (at)
     * @param {Object} place - Its paragraph's (see storyLayout)
     * @returns {{place: Object, left: number, top: number, rise: number|null}} rise: how far below its paragraph's top that
     *   is, null when it isn't placed by it. In a table cell Word places it by the cell's edges, unless it is told not to.
     */
    drawingSpot(drawing, place) {
        const { page } = this;
        if (place.cell && drawing.inCell) {
            const inside = drawing.at({ width: place.width, height: page.height, left: 0, right: 0, top: 0, bottom: 0, header: 0 });
            const start = inside.beside ? place : { top: place.cell.top, flow: place.cell.flow };
            return { place, left: place.left + inside.left, top: start.top + inside.top, rise: start.flow + inside.top - place.flow };
        }
        const { left, top, beside } = drawing.at(page);
        const rise = beside ? top - page.header : null;
        return { place, left, top: beside ? place.top + rise : top, rise };
    }

    /**
     * What a member of a drawing lies on, if that is words or a picture, as far as can be told. A picture on another one isn't
     * looked at, nor one behind the text, which is there to have something on it.
     * @param {Object} cover - See meetFloating
     * @param {number} index - The member's place among the drawing's
     * @param {Array<Object>} stories - The layouts its paragraph may be in (see storyLayout)
     * @param {Map<Object, Object|null>} spots - Where the drawings stand, as far as already looked up
     * @returns {Array<Object>|null} The paragraphs with the words, none for a picture; null when it lies on nothing
     */
    contentUnder(cover, index, stories, spots) {
        const { box, paint } = cover.members[index];
        if (!(box.width >= MIN_COVER_WIDTH && box.height >= MIN_COVER_HEIGHT)) return null;
        const { page } = this;
        const overlap = (from, to, start, end) => Math.min(to, end) - Math.max(from, start);
        // Another drawing's member, or one below it in the same drawing, whose places are measured from those given
        const coversMember = (member, own, other) => (member.text || (member.picture && !paint.blip)) &&
            overlap(own.left + box.left, own.left + box.left + box.width, other.left + member.box.left, other.left + member.box.left + member.box.width) >= 2 * MIN_COVER_WIDTH &&
            overlap(own.top + box.top, own.top + box.top + box.height, other.top + member.box.top, other.top + member.box.top + member.box.height) >= 2 * MIN_COVER_HEIGHT;
        const corner = { left: 0, top: 0 };
        const wordsOf = members => members.flatMap(({ element }) => this.textBoxNotes.filter(({ textBox }) => element.contains(textBox)))
            .flatMap(({ blocks }) => this.flattenToParagraphs(blocks.filter(({ type }) => type !== 'pageBreak')));
        const below = cover.members.filter((member, k) => k < index && coversMember(member, corner, corner));
        if (below.length > 0) return wordsOf(below);
        if (!cover.front) return null;

        const story = stories.find(({ places }) => places.has(cover.paragraph));
        // A header that isn't written; anywhere else, such as in a text box, only its paragraph's own words are known to be near
        if (!story) return (!isInMargin(cover) || this.boxOfBlock.has(cover.paragraph)) && HAS_WORDS.test(paragraphText(cover.paragraph)) ? [cover.paragraph] : null;

        const findSpot = drawing => {
            const place = story.places.get(drawing.paragraph);
            return place && drawing.at ? this.drawingSpot(drawing, place) : null;
        };
        // A drawing's paragraph is in one story only
        const spotOf = drawing => {
            if (!spots.get(drawing)) spots.set(drawing, findSpot(drawing));
            return spots.get(drawing);
        };
        // How wide lines are isn't known where the text is in columns
        const columns = story === stories[0] && this.sections.some(({ sectPr }) => sectPr && hasColumns(sectPr));

        const spot = spotOf(cover);
        const { place, left, top, rise } = spot;
        const from = left + box.left;
        const onSpan = ([start, end]) => columns || overlap(from, from + box.width, start - LAYOUT_SLACK, end + LAYOUT_SLACK) >= MIN_COVER_WIDTH;
        // The middle of the one is in the other, so a drawing that only touches a picture isn't on it
        const amid = (at, length, start, size) => Math.abs(at + length / 2 - start - size / 2) <= Math.max(length, size) / 2;
        const onLine = (line, letters, lineTop, start, drift) => {
            // Most lines are nowhere near: a long document with many drawings has millions of pairs
            const reach = LAYOUT_SLACK + MAX_LAYOUT_DRIFT;
            if (lineTop > start + box.top + box.height + reach || lineTop + line.height < start + box.top - reach) return false;
            const slack = LAYOUT_SLACK + Math.min(drift, MAX_LAYOUT_DRIFT);
            return (overlap(start + box.top - slack, start + box.top + box.height + slack, ...letters) >= (letters[1] - letters[0]) * 0.35 &&
                line.spans.some(onSpan)) || (!paint.blip && amid(start + box.top, box.height, lineTop, line.height) &&
                line.pictures.some(([start, end]) => columns || amid(from, box.width, start, end - start)));
        };
        const onPage = (line, drift) => onLine(line, line.letters, line.start.page, top, drift);
        // From its paragraph's top, with or without the space before it
        const besideLine = line => {
            const distance = line.flow[0] - place.flow;
            return onLine(line, line.flow, line.start.flow, place.flow + rise, (distance < 0 ? -distance : distance) * LAYOUT_DRIFT + place.before);
        };
        const covered = story.lines.filter(line => (rise !== null ? besideLine(line) : line.page === place.page && onPage(line, line.drift)));
        // The header and footer are on every page
        if (!isInMargin(cover)) {
            for (const other of stories) if (other !== story) append(covered, other.lines.filter(line => onPage(line, rise === null ? 0 : place.drift)));
        }
        if (covered.length > 0) return covered.map(({ block }) => block);

        // The text of another drawing behind it, or the picture
        const order = this.floating.indexOf(cover);
        const under = this.floating.flatMap((other, i) => {
            // Of two at the same height the later one is on top
            if (other === cover || !other.at || !(other.behind || other.depth < cover.depth || (other.depth === cover.depth && i < order))) return [];
            if (!other.members.some(({ text, picture }) => text || (picture && !other.behind))) return [];
            const its = spotOf(other);
            return its && its.place.page === place.page ? other.members.filter(member => (member.text || !other.behind) && coversMember(member, spot, its)) : [];
        });
        return under.length > 0 ? wordsOf(under) : null;
    }

    /**
     * Shrink a picture that lies behind the text, which it takes no room from in Word, or that floats in a header or
     * footer, to what the page's text area holds: written in the text, one as large as the page would leave a page of its
     * own that can't hold it, and a letterhead's band across the page would run off its right edge. (Other pictures
     * are fitted once their paragraph's layout and column are settled, see fitToPage.)
     * @param {Object} image - The parsed image
     */
    fitPage(image) {
        this.shrinkPicture(image, this.textWidth, this.textHeight);
    }

    /**
     * Shrink a picture, keeping its proportions, to a room it doesn't fit
     * @param {Object} image - The parsed image
     * @param {number} width - Points
     * @param {number} height
     * @returns {number} How large it is now, as a share of its size before
     */
    shrinkPicture(image, width, height) {
        const scale = Math.min(width / image.width, height / image.height);
        if (!(scale > 0 && scale < 1)) return 1;
        image.width = Math.max(1, Math.floor(image.width * scale));
        image.height = Math.max(1, Math.floor(image.height * scale));
        return scale;
    }

    /**
     * Fit what is written to the page and to the columns of its tables, as neither may be as wide as those Word
     * shows it on: whatever reached past the paper's edge or a cell's would be lost. This comes last, once
     * the pictures' sizes and all layouts are settled.
     * @param {Array<Object>} blocks - Paragraphs and tables
     * @param {number} width - The width of their lines, in points
     */
    fitToPage(blocks, width) {
        for (const block of blocks) {
            if (block.type === 'table') this.fitTable(block, width);
            else if (block.type === 'paragraph') this.fitParagraph(block, block.runs, width, LEAST_LINE, () => this.reportShrunk(block));
        }
    }

    /**
     * Fit a table's cells to its columns as they are written. In a table that is made narrower, the
     * paragraphs' layout is scaled as its columns are.
     * @param {Object} table - A parsed table
     * @param {number} space - The width it can take, in points
     */
    fitTable(table, space) {
        if (!this.fixedTables.has(table)) this.widenPictureColumns(table, space);
        const widths = writtenColumnWidths(table, space);
        const total = table.columnWidths.reduce((sum, width) => sum + width, 0);
        for (const row of table.rows) {
            let column = row.gridBefore || 0;
            for (const cell of row.cells) {
                const width = widths.slice(column, column += Math.max(1, cell.colspan || 1)).reduce((sum, own) => sum + own, 0);
                const room = Math.max(1, width - CELL_SIDE_MARGINS);
                const blocks = cell.blocks || cell.paragraphs;
                const paragraphs = blocks.filter(block => block.type === 'paragraph');
                const before = paragraphs.map(({ leftIndent = 0, rightIndent = 0 }) => leftIndent + rightIndent);
                const own = total > space ? width * total / space - CELL_SIDE_MARGINS : room;
                this.scaleWideLayout(paragraphs, { textWidth: own }, room);
                for (const block of blocks) {
                    if (block.type === 'table') this.fitTable(block, room);
                }
                // Word shows a cell's narrow lines too: only those the table made narrower get room
                paragraphs.forEach((paragraph, i) => this.fitParagraph(paragraph, paragraph.runs, room,
                    own > room + 1 ? Math.min(LEAST_LINE, own - before[i], room) : 0, () => this.reportShrunk(paragraph), CELL_SIDE_MARGINS));
            }
        }
    }

    /**
     * Give a column narrower than a picture in it the width that holds it, as Word does when it opens a table whose layout
     * isn't fixed: from the room the table leaves free, then from what the other columns don't need for their own
     * pictures and longest words. Programs that don't lay tables out write columns their pictures don't fit.
     * @param {Object} table - A parsed table, its columnWidths changed in place
     * @param {number} space - The width it can take, in points
     */
    widenPictureColumns(table, space) {
        const widths = table.columnWidths;
        const sum = list => list.reduce((total, width) => total + width, 0);
        const limit = Math.max(sum(widths), space);
        const cells = table.rows.flatMap(row => {
            let column = row.gridBefore || 0;
            return row.cells.map(cell => {
                const start = column;
                column += Math.max(1, cell.colspan || 1);
                return { start, end: column, paragraphs: this.flattenToParagraphs(cell.blocks || cell.paragraphs) };
            });
        }).filter(({ end }) => end <= widths.length).sort((a, b) => (a.end - a.start) - (b.end - b.start));
        /** The most room an item of a cell needs, its paragraph's indents and the cell's margins included */
        const most = (paragraphs, widthOf) => paragraphs.reduce((max, { runs, leftIndent = 0, rightIndent = 0 }) =>
            runs.reduce((widest, item) => Math.max(widest, (widthOf(item) || -Infinity) + leftIndent + rightIndent + CELL_SIDE_MARGINS), max), 0);
        const picture = item => (item.type === 'image' && item.data && !this.floatingImages.has(item) ?
            Math.min(limit, item.width * Math.min(1, this.textHeight / item.height)) : 0);

        // What each column lacks: a cell across several shares it out among them
        const short = widths.map(() => 0);
        for (const { start, end, paragraphs } of cells) {
            const own = sum(widths.slice(start, end));
            const lacks = most(paragraphs, picture) - own - sum(short.slice(start, end));
            // A picture may reach into its cell's margins, which can be 0 in Word
            if (!(lacks > CELL_SIDE_MARGINS + PICTURE_ROUNDING)) continue;
            for (let c = start; c < end; c++) short[c] += lacks * widths[c] / own;
        }
        const missing = sum(short);
        if (missing === 0) return;
        const needed = widths.map(() => LEAST_COLUMN);
        const word = item => (item.type !== 'text' ? picture(item) :
            item.text.split(/\s+/).reduce((widest, text) => Math.max(widest, estimatedWidth({ ...item, text }).most), 0));
        for (const { start, end, paragraphs } of cells) {
            if (end - start === 1) needed[start] = Math.max(needed[start], most(paragraphs, word));
        }
        const free = limit - sum(widths);
        const spare = widths.map((width, c) => (short[c] ? 0 : Math.max(0, width - needed[c])));
        const taken = Math.min(sum(spare), Math.max(0, missing - free));
        const given = Math.min(missing, free + taken);
        table.columnWidths = widths.map((width, c) => width + short[c] * given / missing - (taken ? spare[c] * taken / sum(spare) : 0));
    }

    /**
     * Report a picture of a paragraph that was made clearly smaller to fit (shrunkImages), where the paragraph is
     * @param {Object} paragraph - A parsed paragraph
     */
    reportShrunk(paragraph) {
        const place = this.paragraphPlaces.get(paragraph);
        // null in a cell that is written empty
        if (place !== null) this.addFinding('shrunkImages', shortExample(paragraphText(paragraph)), place || { kind: 'document' });
    }

    /**
     * Make room for a paragraph's words between its indents, and shrink its pictures to the room they have there. Where
     * wide indents leave a picture little, the indents give way, all of it in a paragraph without text.
     * @param {Object} layout - Its indents and tab stops, changed in place
     * @param {Array<Object>} items - Its parsed items
     * @param {number} width - The width of its lines, in points
     * @param {number} least - The least room for a line
     * @param {function(): void} report - Called for each picture made clearly smaller
     * @param {number} [margin] - The room beside the lines a picture may still reach into: a cell's margins, which
     *   can be 0 in Word
     */
    fitParagraph(layout, items, width, least, report, margin = 0) {
        const pictures = items.filter(item => item.type === 'image' && item.data && item.width > 0 && item.height > 0);
        const text = items.some(item => item.type === 'text' && item.text.trim() !== '');
        if (!text && pictures.length === 0) return;
        const start = () => Math.max(0, (layout.leftIndent || 0) + (layout.firstLineIndent || 0));
        const firstBreak = items.findIndex(item => item.type === 'break' || item.type === 'pageBreak');
        // One that starts the paragraph is on its first line, one after a break isn't, and any other may be on either
        const first = items.find(item => item.type !== 'text' || item.text !== '');
        const edgeOf = image => (image === first ? start() : firstBreak === -1 || items.indexOf(image) < firstBreak ?
            Math.max(start(), layout.leftIndent || 0) : layout.leftIndent || 0);
        const roomFor = image => width - (layout.rightIndent || 0) - edgeOf(image);
        const slack = margin + PICTURE_ROUNDING;

        const needed = pictures.filter(image => image.width > roomFor(image) + slack)
            .map(image => Math.min(image.width * Math.min(1, this.textHeight / image.height), width) * (text ? LEAST_PICTURE_SHARE : 1));
        this.makeRoom(layout, width, Math.max(text && !this.fitsLine(layout, items, width) ? least : 0, ...needed));
        for (const image of pictures) {
            const room = image.width > roomFor(image) + slack ? roomFor(image) : Infinity;
            if (room === Infinity && image.height <= this.textHeight + PICTURE_ROUNDING) continue;
            if (this.shrinkPicture(image, room, this.textHeight) < 1 - SHOWN_SHRINKING) report();
        }
    }

    /**
     * Whether a paragraph is one line that fits between its indents, such as a page number far to the right,
     * which then need not give way
     * @param {Object} layout - Its indents
     * @param {Array<Object>} items - Its parsed items
     * @param {number} width - The width of its lines, in points
     * @returns {boolean} false where that can't be told
     */
    fitsLine({ leftIndent = 0, rightIndent = 0, firstLineIndent = 0 }, items, width) {
        return items.every(item => item.type === 'text' || item.type === 'image') &&
            Math.max(0, leftIndent + firstLineIndent) + items.reduce((sum, item) => sum + estimatedWidth(item).most, 0) <= width - rightIndent;
    }

    /**
     * Narrow a paragraph's indents where they leave its lines less than some width, the left one and the first
     * line's first. A hanging indent's stop stays at the left indent. A paragraph Word starts past the
     * edge of the paper stays there: nobody saw it.
     * @param {Object} layout - Changed in place
     * @param {number} width - The width of its lines, in points
     * @param {number} least - The least room between the indents
     */
    makeRoom(layout, width, least) {
        const left = layout.leftIndent || 0;
        const start = left + (layout.firstLineIndent || 0);
        if (width - (layout.rightIndent || 0) - Math.max(left, start) >= least || Math.max(left, start) >= this.paperEdge) return;
        const tenths = points => Math.floor(Math.max(0, points) * 10) / 10;
        if (width - (layout.rightIndent || 0) < least) layout.rightIndent = tenths(width - least);
        const most = tenths(width - (layout.rightIndent || 0) - least);
        layout.leftIndent = Math.min(left, most);
        if (layout.firstLineIndent) {
            // A hanging line hangs as far as before, as far as the margin lets it
            const first = layout.firstLineIndent < 0 ? Math.max(0, layout.leftIndent + layout.firstLineIndent) : Math.min(start, most);
            layout.firstLineIndent = Math.round((first - layout.leftIndent) * 10) / 10 || 0;
        }
        if (layout.tabStops && layout.leftIndent !== left) {
            layout.tabStops = layout.tabStops.map(stop => (stop.position === left ? { ...stop, position: layout.leftIndent } : stop))
                .sort((a, b) => a.position - b.position);
        }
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
                    if (run.namespaceURI === MATH_NS) return settleMathText(this.mathText(run)).trim() !== '';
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
                const turn = path ? vmlTurn(shape, element).turn : null;
                const place = path && pictures.length === 1 && leftOut.length === 0 && !isInVmlGroup(picture, element) &&
                    this.pageBackdrop(image, turn, isVmlAbsolute(shape, element) && !isVmlWrapped(shape),
                        WATERMARK_SHAPE_IDS.test(shape.getAttribute('id') || ''), (size, page) => vmlPagePosition(shape, size, page));
                if (place) {
                    const fade = vmlPictureFade(picture);
                    const { crop, readable } = vmlCrop(picture);
                    const own = this.visibleCrop(crop, path);
                    this.keepBackdrop(image, path, place, Boolean(fade));
                    this.queueTransform(image, path, { crop: this.pageCrop(place, own, turn) || own, turn, color: fade || vmlPictureColor(picture),
                        cropReported: !readable, effects: hasVmlPictureEffects(picture, ['gain', 'blacklevel']) }, element);
                    return null;
                }
                // An absolutely positioned shape floats like a wp:anchor picture (see parseDrawing). In
                // a v:group, Word positions every shape absolutely within the group, so only the
                // outermost group's own style says whether the picture floats.
                if (path && isVmlAbsolute(outermostVmlGroup(picture, element) || shape, element)) {
                    floating = true;
                    this.floatingImages.add(image);
                    if (this.inHeaderFooter) this.fitPage(image);
                }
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
            }).filter(Boolean);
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
            const bytes = await this.readPart(this.partFile(path));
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
     * instead (see parseCellBlocks), those cells included, and its borders aren't written. Nor is a
     * header's or footer's table written as one (see tableLines): the notes on a table's layout are left out.
     * @param {Element} tbl - The table element
     * @param {function(number, number): void} [enterCell] - Called with a cell's 1-based row and
     *   w:tc position in that row before its content is parsed (see parseBodyBlocks)
     * @param {boolean} [bodyLevel] - Whether the table is a table of the document body (not
     *   nested in a cell or in a text box), the only kind whose header rows Word repeats
     * @returns {Object} Parsed table; each cell has its content as blocks (paragraphs and
     *   written nested tables, in document order) and as paragraphs (see flattenToParagraphs).
     *   A row Word repeats at the top of each page has header: true (see repeatedHeaderRows), and
     *   one with a height (w:trHeight) has it in points as height. Its columnWidths are in points, one
     *   per column (see settleColumns). A body table whose first paragraph has Page break before
     *   has startsPage: true. null for a table with nothing to write: no rows, or only rows left out.
     */
    parseTable(tbl, enterCell = null, bodyLevel = false) {
        const depth = this.tableDepth + 1;
        const tooDeep = depth > MAX_TABLE_DEPTH;
        const flattened = tooDeep || this.tablesAsLines;
        const table = {
            type: 'table',
            rows: [],
            columnWidths: [],
            border: 'borderCell'
        };

        const tblGrid = childElement(tbl, 'tblGrid');
        const tblPr = this.withFirstRowExceptions(tbl, childElement(tbl, 'tblPr'));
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
        // Each kept row's cells taken out as tracked deletions (see removeDeletedCells), by position
        const removedCells = [];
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
        // The rows left out before each kept row, and after the last one: each one's number, and for a
        // hidden row (see hiddenRowContent) where it hides what, for a deleted one null
        const omittedRows = [[]];
        let rowNumber = 0;
        const unrecognized = elements => {
            for (const example of this.unrecognizedExamples(elements.filter(holdsContent))) this.addFinding('unrecognizedContent', example);
        };
        for (const tr of this.contentChildren(tbl)) {
            if (tr.localName !== 'tr') {
                if (!TABLE_CONTENT_ELEMENTS.includes(tr.localName)) unrecognized([tr]);
                continue;
            }
            rowNumber++;
            const trPr = childElement(tr, 'trPr');
            if (tableRowDeleted(trPr)) {
                omittedRows[omittedRows.length - 1].push({ number: rowNumber, hidden: null });
                continue;
            }
            const rowChildren = this.contentChildren(tr);
            const tcs = rowChildren.filter(tc => tc.localName === 'tc');
            unrecognized(rowChildren.filter(child => !ROW_CONTENT_ELEMENTS.includes(child.localName)));
            // A row without cells is nothing in Word, unless it skips grid columns
            if (tcs.length === 0 && !(trPr && (childElement(trPr, 'gridBefore') || childElement(trPr, 'gridAfter')))) continue;
            // Word doesn't show a row whose paragraphs are all hidden, marks included
            const hidden = this.hiddenRowContent(tcs, tblPr);
            if (hidden) {
                omittedRows[omittedRows.length - 1].push({ number: rowNumber, hidden });
                continue;
            }
            const groups = horizontalMerges(tcs);
            cellElements.push(groups.map(group => group.map(position => tcs[position])));
            cellPositions.push(groups.map(group => group.map(position => (CELL_POSITIONS.get(tcs[position]) || position + 1) - 1)));
            removedCells.push(REMOVED_CELLS.get(tr) || []);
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
            omittedRows.push([]);
            const row = { type: 'row', cells: cellElements[cellElements.length - 1].map(group => this.parseTableCell(group)) };
            const height = this.rowHeight(trPr);
            if (height) row.height = height;
            table.rows.push(row);
        }
        // A row left out is reported in document order with the kept rows' findings: a deleted one at
        // its first cell, a hidden one's content where it is
        const reportOmitted = rows => rows.forEach(({ number, hidden }) => {
            if (!hidden) {
                if (enterCell) enterCell(number, 1);
                this.addFinding('trackedChanges');
                return;
            }
            for (const { cell, text } of hidden) {
                if (enterCell) enterCell(number, cell);
                this.reportHidden(text);
            }
        });
        // No row left: Word's Accept All removes a table whose rows are all deleted, and a table
        // whose rows are all hidden isn't shown
        if (table.rows.length === 0) {
            reportOmitted(omittedRows[0]);
            return null;
        }
        // Written as lines, it still stands where Word puts it (see tableLines)
        if (this.tablesAsLines) {
            const style = this.resolvedTableStyle(tblPr);
            table.placement = Object.assign({}, style && style.placement, this.readTablePlacement(tblPr));
        }
        const { narrow, width } = this.settleColumns(table, tblGrid, tblPr, rowProperties, cellElements);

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
            cell.vAlign = this.readCellVerticalAlign(tcPr) || formats[i][j].vAlign || 'top';
        }));
        // Whether each row's cells start with a paragraph that has Page break before. Only a break
        // before the table can be written; one in a later row is reported.
        const breaksPage = (i, j) => bodyLevel && this.startsWithPageBreak(cellElements[i][j][0], formats[i][j].paragraph);
        if (table.rows[0].cells.length > 0 && breaksPage(0, 0)) table.startsPage = true;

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
        // A nested table's room is the cell it is in, less the cell's margins
        const outerSpace = this.tableSpace;
        const outerFill = this.backgroundFill;
        const outerBoxFill = this.boxFill;
        const cellSpaces = table.rows.map(row => {
            let column = row.gridBefore;
            return row.cells.map(cell => {
                const width = table.columnWidths.slice(column, column += cell.colspan).reduce((sum, w) => sum + w, 0);
                return { width: Math.max(width - NO_ROOM_COLUMN, MIN_TEXT_COLUMN), known: outerSpace.known };
            });
        });
        const firstText = paragraphs => paragraphs.map(paragraphText).find(text => text.trim() !== '') || '';
        const isExact = i => table.rows[i].height > 0 && childElement(rowProperties[i], 'trHeight').getAttribute('w:hRule') === 'exact';
        // The alignment the rows give the table together (see rowsAlignment)
        const rowsPlacement = this.rowsAlignment(rowProperties);
        // How much of its room the table leaves free, which is how far its alignment can move it. A row that
        // skips columns is narrower than the table, so it moves further
        const free = width === null ? null : outerSpace.width - width;
        const skipsColumns = ({ gridBefore, gridAfter }) => table.columnWidths.reduce((sum, w, c) =>
            sum + (c < gridBefore || c >= table.columnWidths.length - gridAfter ? w : 0), 0) * 20 > TABLE_INDENT_TOLERANCE;
        try {
            table.rows.forEach((row, i) => {
                reportOmitted(omittedRows[i]);
                row.cells.forEach((cell, j) => {
                    const discarded = !tooDeep && merges[i][j].joinsAbove;
                    // A cell of a nested table may be in a cell written empty: that stays so
                    const wasDiscarded = this.inDiscardedCell;
                    if (discarded) this.inDiscardedCell = true;
                    // A table too deep's cells and their shading aren't written, so its text keeps
                    // only the whole-table layer, as a table in a note does (see noteTableRun)
                    this.tableRun = tooDeep ? wholeTableRun : formats[i][j].run;
                    this.tableParagraph = tooDeep ? wholeTableParagraph : formats[i][j].paragraph;
                    this.tableSpace = cellSpaces[i][j];
                    this.backgroundFill = cell.bgColor || outerFill;
                    // In a text box, a filled cell's text stands on its cell
                    this.boxFill = cell.bgColor && !tooDeep ? undefined : outerBoxFill;
                    try {
                        // Each w:tc's content, located at its own position. A cell joined by
                        // w:hMerge keeps a continuation's content after the first's, as Word's
                        // Merge Cells does, unless it shows nothing (Word writes them empty).
                        cell.blocks = [];
                        cellElements[i][j].forEach((tc, k) => {
                            if (enterCell) enterCell(rowNumbers[i], cellPositions[i][j][k] + 1);
                            const blocks = this.parseCellBlocks(tc);
                            const paragraphs = this.flattenToParagraphs(blocks);
                            if (k === 0 || !blocksShowNothing(blocks)) append(cell.blocks, blocks);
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
                    if (!flattened) {
                        this.checkCellBorders(cell, merges[i][j], discarded, table.border !== 'borderNone',
                            this.hasDiagonalLine(cellElements[i][j][0], formats[i][j]));
                    }
                });
                // A row with an exact or tall minimum height, written at the height of its contents,
                // located at its first cell
                const reported = !this.inDiscardedCell && !this.parsingNote;
                const boxes = reported && isExact(i) ? this.exactRowBoxes(table, i, {
                    merges,
                    isExact,
                    propertiesOf: j => childElement(cellElements[i][j][0], 'tcPr'),
                    marginsOf: tcPr => this.cellMargins(tblPr, rowExceptions[i], tcPr),
                    locationOf: j => {
                        if (enterCell) enterCell(rowNumbers[i], cellPositions[i][j][0] + 1);
                        return copyLocation(this.location);
                    }
                }) : [];
                append(this.fixedBoxes, boxes);
                if (!flattened && reported && tallRows[i]) {
                    if (enterCell) enterCell(rowNumbers[i], 1);
                    this.tallRows.push({ example: shortExample(firstText(row.cells.flatMap(cell => cell.paragraphs))),
                        location: copyLocation(this.location), boxes });
                }
                // A row Word starts on a new page, located at its first cell. The first row of a table that
                // opens the document is at the top of one already.
                const canBreak = i > 0 || (!table.startsPage && (this.body.paragraphs > 0 || this.body.tables > 1));
                if (!flattened && canBreak && row.cells.some((cell, j) => !merges[i][j].joinsAbove && breaksPage(i, j))) {
                    if (enterCell) enterCell(rowNumbers[i], 1);
                    this.addFinding('rowPageBreaks', shortExample(firstText(row.cells.flatMap(cell => cell.paragraphs))));
                }
                // The exceptions the row's cells can't be written with, located at its first cell
                if (!flattened) {
                    const written = row.cells.filter((cell, j) => !merges[i][j].joinsAbove);
                    const rowFree = skipsColumns(row) ? null : free;
                    for (const code of this.rowExceptionsLost(tblPr, rowExceptions[i], rowProperties[i], cellElements[i].flat(), rowsPlacement, rowFree)) {
                        if (enterCell) enterCell(rowNumbers[i], 1);
                        this.addFinding(code, shortExample(firstText(written.flatMap(cell => cell.paragraphs))));
                    }
                }
                for (const position of removedCells[i]) {
                    if (enterCell) enterCell(rowNumbers[i], position);
                    this.addFinding('trackedChanges');
                }
                // An inserted row, or a row formatting change, located at its first cell
                if (changedRows[i]) {
                    if (enterCell) enterCell(rowNumbers[i], 1);
                    this.addFinding('trackedChanges', shortExample(firstText(row.cells.flatMap(cell => cell.paragraphs))));
                }
            });
            reportOmitted(omittedRows[table.rows.length]);
            // Table-level notes are located at the table's first cell, with the first text of the
            // cells the generator writes
            const shown = table.rows.flatMap((row, i) => row.cells.filter((cell, j) => !merges[i][j].joinsAbove));
            const tableNote = code => {
                const location = enterCell ? (enterCell(1, 1), this.location) : startLocation;
                this.addFinding(code, shortExample(firstText(shown.flatMap(cell => cell.paragraphs))), location);
            };
            // A table written as a table that Word doesn't draw at the left margin, inline: the
            // <table> has no alignment, indent or position
            if (!flattened && this.tableMoved(tblPr, rowsPlacement, table.rows.some(skipsColumns) ? null : free)) tableNote('tablePlacement');
            // A table clearly narrower than the room it has: its widths are written, but whether the
            // editor keeps the table's own width isn't known
            if (!flattened && narrow) tableNote('tableWidth');
            // Its table style's header-row, first- or last-column or banded-row formatting that the
            // cells aren't written with: table properties and cell properties other than shading,
            // borders and vertical alignment
            if (!flattened && this.tableStyleConditional(tblPr, formats)) tableNote('tableStyleConditional');
            // Cell margins, cell spacing, no-wrap or fit-text cells: the UDF's cells have none of them.
            // Nor can text sit in the middle or at the bottom of cells merged over several rows.
            if (!flattened && (this.cellLayoutLost(tblPr, rowProperties, cellElements.flat(2)) ||
                table.rows.some((row, i) => row.cells.some((cell, j) => mergedAlignmentLost(cell, merges[i][j]))))) {
                tableNote('cellLayout');
            }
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
            this.tableSpace = outerSpace;
            this.backgroundFill = outerFill;
            this.boxFill = outerBoxFill;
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
        if (this.floatsTable(tblPr)) return 0;
        let count = 0;
        while (count < headerRows.length && headerRows[count]) count++;
        return count;
    }

    /**
     * Record a tableBorders finding for a cell whose border attributes can't describe its lines:
     * a line style with no documented equivalent was approximated as solid, its edges draw
     * different lines and the heaviest was written for the whole cell (see cellBorderChoice), or a
     * diagonal line crosses it
     * @param {Object} cell - Parsed cell, with its borders and paragraphs
     * @param {{joinsAbove: boolean, joinsBelow: boolean}} merge - The cell's vertical merge
     * @param {boolean} discarded - Whether the generator writes the cell empty (it continues a merge)
     * @param {boolean} bordered - Whether its table is written with borders
     * @param {boolean} diagonal - Whether Word draws a diagonal line in it (see hasDiagonalLine)
     */
    checkCellBorders(cell, merge, discarded, bordered, diagonal) {
        const { approximated, mixed } = bordered ? cellBorderChoice(cell, merge) : {};
        if (!approximated && !mixed && !(diagonal && !discarded)) return;
        const text = discarded ? '' : cell.paragraphs.map(paragraphText).find(t => t.trim() !== '');
        this.addFinding('tableBorders', shortExample(text || ''));
    }

    /**
     * Whether Word draws a diagonal line in a cell (w:tl2br or w:tr2bl, which cross out an empty
     * cell or split a corner header): its own w:tcBorders, else its table style's formatting
     * @param {Element} tc - The w:tc element
     * @param {{diagonals: Object<string,?Object>}} format - Its table style formatting (see tableCellFormats)
     * @returns {boolean}
     */
    hasDiagonalLine(tc, format) {
        const tcPr = childElement(tc, 'tcPr');
        const own = this.readBorders(tcPr && childElement(tcPr, 'tcBorders'), DIAGONAL_EDGES);
        return Object.values(Object.assign({}, format.diagonals, own)).some(Boolean);
    }

    /**
     * Whether the first thing in a cell of a body table is a paragraph that starts on a new page
     * @param {Element} tc - The w:tc element
     * @param {Object} table - The cell's table style paragraph layer (see tableCellFormats)
     * @returns {boolean}
     */
    startsWithPageBreak(tc, table) {
        const first = this.contentChildren(tc).find(child => child.localName !== 'tcPr' && !JOIN_TRANSPARENT_ELEMENTS.includes(child.localName));
        return Boolean(first) && first.localName === 'p' && this.bodyPageBreakBefore(first, table);
    }

    /**
     * A cell's vertical alignment as a w:tcPr sets it (w:vAlign w:val)
     * @param {Element|null} tcPr - The w:tcPr of a cell, table style or conditional format
     * @returns {string|undefined} Nothing when it sets none
     */
    readCellVerticalAlign(tcPr) {
        const vAlign = tcPr && childElement(tcPr, 'vAlign');
        return (vAlign && vAlign.getAttribute('w:val')) || undefined;
    }

    /**
     * What a table row hides, when Word doesn't show the row at all: every paragraph of every
     * cell, nested tables included, has a hidden mark (see paragraphMarkHidden) and shows nothing.
     * A list item counts as showing something, as do an equation, a text box, a tracked deletion
     * (which Word shows until it is accepted) and anything the converter doesn't recognise, so such
     * a row is kept. So is a row whose table style, or that of
     * a table nested in it, hides or shows text: which cells it reaches isn't settled yet here.
     * @param {Array<Element>} tcs - The row's w:tc elements
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {Array<{cell: number, text: string}>|null} The hidden paragraphs that hold something,
     *   each with its cell's 1-based w:tc position and its text; null when the row is shown
     */
    hiddenRowContent(tcs, tblPr) {
        const styleSetsHidden = properties => {
            const style = this.resolvedTableStyle(properties);
            return Boolean(style) && [style, ...Object.values(style.conditional)].some(({ run }) => 'hidden' in run);
        };
        if (tcs.length === 0 || styleSetsHidden(tblPr)) return null;
        const outerRun = this.tableRun;
        this.tableRun = {};
        const found = [];
        const paragraphHidden = (para, cell) => {
            const pPr = childElement(para, 'pPr');
            const style = this.paragraphStyle(pPr);
            const { numId } = { ...style.numPr, ...this.readNumberingProperties(pPr) };
            if (!this.paragraphMarkHidden(para) || (numId !== undefined && numId !== '0')) return false;
            if (['del', 'moveFrom'].some(name => para.getElementsByTagNameNS(WORD_NS, name).length > 0) ||
                para.getElementsByTagNameNS(MATH_NS, '*').length > 0 || this.findTextBoxes(para).length > 0 ||
                this.unrecognizedInline(para, style.run).length > 0) {
                return false;
            }
            let text = '';
            let readable = false;
            for (const run of this.paragraphRuns(para)) {
                const content = hiddenRunContent(run);
                if (!content.shows) continue;
                if (!this.parseRunFormatting(run, style.run).hidden) return false;
                if (content.readable) readable = true;
                text += content.text;
            }
            if (readable) found.push({ cell, text });
            return true;
        };
        const blocksHidden = (container, cell) => this.contentChildren(container).every(child => {
            if (child.localName === 'p') return paragraphHidden(child, cell);
            if (child.localName !== 'tbl') return child.localName === 'tcPr' || JOIN_TRANSPARENT_ELEMENTS.includes(child.localName);
            return !styleSetsHidden(childElement(child, 'tblPr')) && this.contentChildren(child).filter(tr => tr.localName === 'tr').every(tr =>
                this.contentChildren(tr).filter(tc => tc.localName === 'tc').every(tc => blocksHidden(tc, cell)));
        });
        try {
            return tcs.every((tc, k) => blocksHidden(tc, k + 1)) ? found : null;
        } finally {
            this.tableRun = outerRun;
        }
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
        const color = hexColor(border.getAttribute('w:color'));
        return { val, size, color: color ? color.slice(1) : 'auto' };
    }

    /**
     * A table's style (w:tblStyle, else the default table style) with its w:basedOn chain applied
     * underneath it: the nearest style that sets each border edge, cell border edge, alignment,
     * indent, cell margin side, cell spacing, table layout, cell option (see readCellOptions), paragraph property, run property, the cell shading, the cells' vertical alignment and each diagonal line wins (tab stops and paragraph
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
     *   cellFill: string|null|undefined, vAlign: string|undefined, diagonals: Object<string,?Object>,
     *   conditional: Object<string,Object>,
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
                vAlign: chain.reduce((align, style) => style.vAlign ?? align, undefined),
                diagonals: Object.assign({}, ...chain.map(style => style.diagonals)),
                conditional: Object.fromEntries([...new Set(chain.flatMap(style => Object.keys(style.conditional)))]
                    .map(type => {
                        const formats = chain.map(style => style.conditional[type]).filter(Boolean);
                        return [type, {
                            run: Object.assign({}, ...formats.map(format => format.run)),
                            paragraph: mergeParagraphLayers(formats.map(format => format.paragraph)),
                            cellFill: formats.reduce((fill, format) => format.cellFill === undefined ? fill : format.cellFill, undefined),
                            borders: Object.assign({}, ...formats.map(format => format.borders)),
                            vAlign: formats.reduce((align, format) => format.vAlign ?? align, undefined),
                            diagonals: Object.assign({}, ...formats.map(format => format.diagonals)),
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
     * neCell, swCell and seCell where both their row and column apply. A band size of 0, Word's
     * default (MS-OI29500, 17.7.6.5 and 17.7.6.7), turns that banding off. A format's vertical alignment goes to
     * every cell of the rows it touches, a column's or a corner cell's too (17.7.6.8).
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Object} table - The parsed table
     * @param {boolean[]} [headerRows] - Whether each of its rows repeats as a header row
     * The conditional formats' paragraph properties layer over the style's whole-table ones the
     * same way, and their borders give the cell's edges by region (see conditionalCellBorders).
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Object} table - The parsed table
     * @param {boolean[]} [headerRows] - Whether each of its rows repeats as a header row
     * @returns {Array<Array<{run: Object, paragraph: Object, fill: string|null, vAlign: string|undefined,
     *   diagonals: Object<string,?Object>,
     *   borders: Object<string,?Object>, types: string[]}>>} Per row, per cell: run, the table
     *   style run layer of its paragraphs (see parseRunFormatting); paragraph, the table style
     *   paragraph layer of its paragraphs (see parseParagraph); fill, its shading where it sets
     *   none of its own ('#' and the fill, null for none); vAlign and diagonals, its vertical
     *   alignment and diagonal lines where it sets none of its own; borders, the cell edges its conditional
     *   formats set (see conditionalCellBorders); types, the conditional formats the style defines
     *   that apply to it
     */
    tableCellFormats(tblPr, table, headerRows = []) {
        const style = this.resolvedTableStyle(tblPr);
        if (!style) return table.rows.map(row => row.cells.map(() => ({ run: {}, paragraph: {}, fill: null, vAlign: undefined, diagonals: {}, borders: {}, borderLayers: {}, types: [] })));
        const look = this.tableLook(tblPr);
        const sizes = Object.assign({ row: 0, col: 0 }, style.bandSizes, this.readBandSizes(tblPr));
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
                    diagonals: Object.assign({}, style.diagonals, ...formats.map(format => format.diagonals)),
                    types,
                    regions,
                    span: [start, column]
                };
            });
        });
        cells.forEach(row => {
            const vAlign = CONDITIONAL_FORMAT_ORDER.filter(type => row.some(cell => cell.types.includes(type)))
                .reduce((align, type) => style.conditional[type].vAlign ?? align, style.vAlign);
            for (const cell of row) cell.vAlign = vAlign;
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
     * A table's properties with the width and indent its first row's exceptions set (w:tblPrEx/w:tblW and
     * w:tblInd), which Word gives the whole table; in any other row it ignores them (MS-OI29500, 17.4.51 and 17.4.64)
     * @param {Element} tbl - The w:tbl element; its w:tblPr is changed
     * @param {Element|null} tblPr - Its w:tblPr
     * @returns {Element|null} The w:tblPr
     */
    withFirstRowExceptions(tbl, tblPr) {
        const first = this.contentChildren(tbl).find(child => child.localName === 'tr');
        const tblPrEx = first && childElement(first, 'tblPrEx');
        for (const name of tblPr && tblPrEx ? ['tblW', 'tblInd'] : []) {
            const exception = childElement(tblPrEx, name);
            if (!exception) continue;
            const own = childElement(tblPr, name);
            if (own) own.remove();
            tblPr.appendChild(exception.cloneNode(true));
        }
        return tblPr;
    }

    /**
     * Read the alignment (w:jc), indent (w:tblInd) and right-to-left column order (w:bidiVisual) a
     * table's or table style's w:tblPr sets
     * @param {Element|null} tblPr - The w:tblPr
     * @returns {{jc?: string, ind?: {w: number, type: string}, rightToLeft?: boolean}} Only what it sets: jc is the
     *   w:jc w:val; ind is the w:tblInd width in twips (0 when missing or unreadable) and
     *   its w:type (dxa when missing)
     */
    readTablePlacement(tblPr) {
        const placement = {};
        const jc = tblPr && childElement(tblPr, 'jc');
        if (jc && jc.hasAttribute('w:val')) placement.jc = jc.getAttribute('w:val');
        const ind = tblPr && childElement(tblPr, 'tblInd');
        if (ind) {
            placement.ind = { w: this.measureToTwips(ind.getAttribute('w:w')) || 0, type: ind.getAttribute('w:type') || 'dxa' };
        }
        const bidiVisual = tblPr && childElement(tblPr, 'bidiVisual');
        if (bidiVisual) placement.rightToLeft = this.isOn(bidiVisual);
        return placement;
    }

    /**
     * Whether Word draws a table somewhere other than at the left margin, inline with the text
     * (see tablePlacement): its alignment, resolved through its table style chain to its own
     * w:tblPr (see resolvedTableStyle), or the one all its rows set (see rowsAlignment), is center,
     * right or end and it doesn't fill its room (see alignmentMoves); its indent, resolved the same way, is a dxa width more than
     * TABLE_INDENT_TOLERANCE from 0 (nil is 0; pct and auto aren't read); it floats (w:tblpPr); or
     * its first column is the rightmost one (w:bidiVisual)
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {{jc?: string}} rowsPlacement - The alignment its rows set together
     * @param {number|null} free - See alignmentMoves
     * @returns {boolean}
     */
    tableMoved(tblPr, rowsPlacement, free) {
        if (this.floatsTable(tblPr)) return true;
        const style = this.resolvedTableStyle(tblPr);
        const { jc, ind, rightToLeft } = Object.assign({}, style && style.placement, this.readTablePlacement(tblPr), rowsPlacement);
        if (rightToLeft) return true;
        if (MOVED_TABLE_ALIGNMENTS.includes(jc)) return this.alignmentMoves(jc, free);
        return Boolean(ind) && ind.type === 'dxa' && Math.abs(ind.w) > TABLE_INDENT_TOLERANCE;
    }

    /**
     * Whether a table floats, with the text around it (w:tblpPr). Word ignores one without attributes, one in a
     * text box, footnote, endnote or comment, and one that is no distance from the text and not placed down
     * from it (MS-OI29500, 17.4.57), and lays the table out in the text.
     * @param {Element|null} tblPr - The table's w:tblPr
     * @returns {boolean}
     */
    floatsTable(tblPr) {
        const tblpPr = tblPr && childElement(tblPr, 'tblpPr');
        if (!tblpPr || tblpPr.attributes.length === 0) return false;
        for (let el = tblPr.parentElement; el; el = el.parentElement) {
            if (el.namespaceURI === WORD_NS && ['txbxContent', 'footnote', 'endnote', 'comment'].includes(el.localName)) return false;
        }
        const [x, y] = ['w:tblpX', 'w:tblpY'].map(name => this.measureToTwips(tblpPr.getAttribute(name)) || 0);
        return x !== 0 || y !== 0 || tblpPr.hasAttribute('w:tblpXSpec') || tblpPr.hasAttribute('w:tblpYSpec') ||
            (tblpPr.getAttribute('w:horzAnchor') || 'text') !== 'text' || tblpPr.getAttribute('w:vertAnchor') === 'text';
    }

    /**
     * Whether an alignment puts a table's left edge more than TABLE_INDENT_TOLERANCE from the left margin,
     * on either side: a centred table as wide as the text stands where a left-aligned one does, and one
     * wider than the text hangs out into the margin
     * @param {string|undefined} jc - Its w:jc
     * @param {number|null} free - The width of its room it leaves free, in points, below 0 for a table
     *   wider than that; null when it isn't known, and any such alignment then counts
     * @returns {boolean}
     */
    alignmentMoves(jc, free) {
        if (!MOVED_TABLE_ALIGNMENTS.includes(jc)) return false;
        return free === null || Math.abs(jc === 'center' ? free / 2 : free) * 20 > TABLE_INDENT_TOLERANCE;
    }

    /**
     * The alignment a table's rows give it together (w:trPr/w:jc), which Word lays each row out by:
     * the one every row sets, else none, and a row that differs is reported on its own (see
     * rowExceptionsLost)
     * @param {Array<Element|null>} rowProperties - Its kept rows' w:trPr
     * @returns {{jc?: string}}
     */
    rowsAlignment(rowProperties) {
        const alignments = new Set(rowProperties.map(trPr => this.readTablePlacement(trPr).jc));
        const [jc] = alignments;
        return alignments.size === 1 && jc !== undefined ? { jc } : {};
    }

    /**
     * The conditional formats (w:tblStylePr) a table style defines, by w:type (the first of each
     * type): the run properties of its w:rPr, the paragraph properties of its w:pPr, the shading
     * of its w:tcPr/w:shd, the borders of its w:tcPr/w:tcBorders (all six edges: insideH and
     * insideV are the edges between the cells of the region it covers, see conditionalCellBorders),
     * its w:tcPr/w:vAlign, and whether it sets anything the converter doesn't apply (a non-empty
     * w:tblPr, or a w:tcPr child other than those, such as w:tcMar). One that sets nothing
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
                vAlign: this.readCellVerticalAlign(tcPr),
                diagonals: this.readBorders(tcPr && childElement(tcPr, 'tcBorders'), DIAGONAL_EDGES),
                unapplied: UNAPPLIED_CONDITIONAL_PARTS.some(name => {
                    const part = childElement(tblStylePr, name);
                    return Boolean(part) && part.firstElementChild !== null;
                }) || (Boolean(tcPr) && childElements(tcPr).some(child => !APPLIED_CONDITIONAL_CELL_PARTS.includes(child.localName)))
            };
            if ((rPr && rPr.firstElementChild) || (pPr && pPr.firstElementChild) || format.cellFill !== undefined ||
                Object.keys(format.borders).length > 0 || format.vAlign !== undefined ||
                Object.keys(format.diagonals).length > 0 || format.unapplied) formats[type] = format;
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
     * properties, or cell properties other than shading, borders and vertical alignment, such as
     * w:tcMar (see readConditionalFormats). Its run and paragraph properties and those three are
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
     * The notes for a row's table property exceptions (w:tr/w:tblPrEx) and its own alignment
     * (w:trPr/w:jc) that the UDF can't keep, in order (its borders are applied, see rowBorders; its
     * w:tblW, w:tblInd, w:tblLayout and w:tblLook aren't reported: the widths and the indent are the table's, see
     * settleColumns and withFirstRowExceptions, and the look only drives conditional formatting, see tableStyleConditional):
     * - tablePlacement: its w:jc (its w:trPr's over its exceptions') moves the row from
     *   where its table is. The table's
     *   alignment and indent resolve as in tableMoved; the row's are those with its own over them.
     *   Center differs from right or end, and either from left (start, both or none), unless the table
     *   fills its room, where they are one place (see alignmentMoves). Indents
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
     * @param {{jc?: string}} rowsPlacement - The alignment the table's rows set together (see rowsAlignment)
     * @param {number|null} free - See alignmentMoves; null too for a row that skips columns
     * @returns {string[]} Finding codes
     */
    rowExceptionsLost(tblPr, tblPrEx, trPr, tcs, rowsPlacement, free) {
        const codes = [];
        const style = this.resolvedTableStyle(tblPr);

        const { ind, ...own } = this.readTablePlacement(tblPrEx);
        const { jc } = this.readTablePlacement(trPr);
        if (jc !== undefined) own.jc = jc;
        if (own.jc !== undefined) {
            const tablePlacement = Object.assign({}, style && style.placement, this.readTablePlacement(tblPr), rowsPlacement);
            const rowPlacement = Object.assign({}, tablePlacement, own);
            const side = ({ jc }) => !this.alignmentMoves(jc, free) ? 'left' : jc === 'center' ? 'center' : 'right';
            // Word reads no indent for a row that isn't left-aligned
            const indent = ({ jc, ind }) => !ind || MOVED_TABLE_ALIGNMENTS.includes(jc) ? 0 : ind.type === 'dxa' ? ind.w : ind.type === 'nil' ? 0 : undefined;
            const [tableIndent, rowIndent] = [indent(tablePlacement), indent(rowPlacement)];
            if (side(rowPlacement) !== side(tablePlacement) || (side(rowPlacement) === 'left' &&
                tableIndent !== undefined && rowIndent !== undefined && Math.abs(rowIndent - tableIndent) > TABLE_INDENT_TOLERANCE)) {
                codes.push('tablePlacement');
            }
        }
        if (!tblPrEx) return codes;

        const tableSpacing = this.readCellSpacing(tblPr && childElement(tblPr, 'tblCellSpacing')) ??
            (style ? style.cellSpacing : undefined) ?? 0;
        const trSpacing = this.readCellSpacing(trPr && childElement(trPr, 'tblCellSpacing'));
        const spacing = this.readCellSpacing(childElement(tblPrEx, 'tblCellSpacing'));
        const spacingLost = spacing !== undefined && spacing !== tableSpacing && trSpacing === undefined;
        const margins = this.readCellMargins(childElement(tblPrEx, 'tblCellMar'));
        const marginsLost = Object.keys(margins).length > 0 && tcs.some(tc => {
            const tcPr = childElement(tc, 'tcPr');
            const without = this.cellMargins(tblPr, null, tcPr);
            const withException = this.cellMargins(tblPr, tblPrEx, tcPr);
            return Object.keys(DEFAULT_CELL_MARGINS).some(side => Math.abs(withException[side] - without[side]) > CELL_MARGIN_TOLERANCE);
        });
        if (spacingLost || marginsLost) codes.push('cellLayout');

        if ((trSpacing ?? spacing ?? tableSpacing) > 0 && tableShadingFill(childElement(tblPrEx, 'shd'))) {
            codes.push('tableShading');
        }
        return codes;
    }

    /**
     * The margins a cell has, in twips, by side: Word's default, the table style chain's w:tblCellMar, the table's own,
     * its row's exceptions', the style chain's cell margins, then the cell's own, the last that sets a side winning
     * @param {Element|null} tblPr - The table's w:tblPr
     * @param {Element|null} tblPrEx - The row's w:tblPrEx
     * @param {Element|null} tcPr - The cell's w:tcPr
     * @returns {Object<string,number>}
     */
    cellMargins(tblPr, tblPrEx, tcPr) {
        const style = this.resolvedTableStyle(tblPr);
        return Object.assign({}, DEFAULT_CELL_MARGINS, style && style.cellMargins,
            this.readCellMargins(tblPr && childElement(tblPr, 'tblCellMar')),
            this.readCellMargins(tblPrEx && childElement(tblPrEx, 'tblCellMar')),
            style && style.cellOptions.margins, this.readCellOptions(tcPr).margins);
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
     * except explicit w:type="auto", "pct" or "nil" resolve to 0 instead of inheriting an outer layer
     * (MS-OI29500 2.1.153).
     * @param {Element|null} el - The w:tblCellSpacing element
     * @returns {number|undefined}
     */
    readCellSpacing(el) {
        if (!el) return undefined;
        const type = el.getAttribute('w:type') || 'dxa';
        if (type === 'auto' || type === 'pct' || type === 'nil') return 0;
        return this.readTableWidth(el);
    }

    /**
     * A table measurement (ST_TblWidth: a cell margin, w:tblCellSpacing), in twips: its w:w when
     * its w:type is dxa or missing. A pct or auto width, a nil one, which Word ignores (MS-OI29500, 17.4.6),
     * and a w:w that can't be read, give nothing.
     * @param {Element|null} el - The element, with w:w and w:type
     * @returns {number|undefined}
     */
    readTableWidth(el) {
        if (!el) return undefined;
        const type = el.getAttribute('w:type') || 'dxa';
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
     * A table row's height (w:trPr/w:trHeight w:val, exact or at least), which the generator keeps as
     * space around the text of a row its text doesn't fill (see UdfGenerator.rowSpace)
     * @param {Element|null} trPr - The row's w:trPr
     * @returns {number|null} Points; null when none is set: no w:trHeight, a w:hRule of auto, or a
     *   missing, 0 or malformed w:val
     */
    rowHeight(trPr) {
        const trHeight = trPr && childElement(trPr, 'trHeight');
        if (!trHeight || !['exact', 'atLeast'].includes(trHeight.getAttribute('w:hRule') || 'atLeast')) return null;
        const points = this.measureToPoints(trHeight.getAttribute('w:val'));
        return points > 0 ? points : null;
    }

    /**
     * Whether a table row has a height worth checking in the converted row, which keeps it only
     * roughly (see rowHeights): an exact one, or a minimum of more than ROW_MIN_HEIGHT_TOLERANCE twips
     * @param {Element|null} trPr - The row's w:trPr
     * @returns {boolean}
     */
    rowHeightLost(trPr) {
        const height = this.rowHeight(trPr);
        if (height === null) return false;
        return childElement(trPr, 'trHeight').getAttribute('w:hRule') === 'exact' || height * 20 > ROW_MIN_HEIGHT_TOLERANCE;
    }

    /**
     * A preferred width (ST_TblWidth: w:tblW, w:tcW)
     * @param {Element|null} el - The element, with w:w and w:type
     * @returns {{points?: number, share?: number}|null} points for a dxa width (the default type), share
     *   (1 for all of it) for a pct one, in fiftieths of a percent or with a % sign. A bare pct of
     *   100 or less would be 2% or less, narrower than a cell's margins, so it is read as a percentage
     *   whose sign was left out. null for auto, nil, and a width that isn't above 0.
     */
    preferredWidth(el) {
        if (!el) return null;
        const value = (el.getAttribute('w:w') || '').trim();
        const percent = /^(\d+(?:\.\d+)?)%$/.exec(value);
        const type = el.getAttribute('w:type') || 'dxa';
        if (type === 'pct' || (percent && type === 'dxa')) {
            const number = percent ? Number(percent[1]) : /^\d+(?:\.\d+)?$/.test(value) ? Number(value) : 0;
            const share = percent || number <= 100 ? number / 100 : number / 5000;
            return share > 0 ? { share } : null;
        }
        const points = type === 'dxa' ? this.measureToPoints(value) : null;
        return points > 0 ? { points } : null;
    }

    /**
     * The width in points of each grid column of a table as its cells' preferred widths (w:tcW) give it
     * @param {Object} table - The parsed table, its rows' gridBefore and cells' colspan settled
     * @param {Array<Array<number|null>>} cellWidths - Each cell's preferred width in points
     * @param {Array<number|null>} known - The widths already known, by column, which stay
     * @returns {{widths: Array<number|null>, complete: boolean, agree: boolean}} widths: a known one,
     *   else the widest a cell in only that column asks for, else its share of what a wider cell
     *   leaves for the columns nothing else gives; null where nothing tells. complete: every column
     *   has a cell of its own with a width; agree: the cells of each column ask for the same one.
     */
    columnWidthsFromCells(table, cellWidths, known) {
        const single = known.map(() => ({ least: Infinity, most: 0 }));
        const wide = [];
        table.rows.forEach((row, i) => {
            let column = row.gridBefore;
            row.cells.forEach((cell, j) => {
                const start = column;
                column += cell.colspan;
                const width = cellWidths[i][j];
                // A row that ends early may leave out its last cell's w:gridSpan, or w:gridAfter
                if (width === null || (j === row.cells.length - 1 && column + row.gridAfter < known.length)) return;
                if (cell.colspan > 1) wide.push({ start, end: column, width });
                else single[start] = { least: Math.min(single[start].least, width), most: Math.max(single[start].most, width) };
            });
        });
        const widths = known.map((width, c) => width ?? (single[c].most || null));
        wide.sort((a, b) => (a.end - a.start) - (b.end - b.start));
        for (const { start, end, width } of wide) {
            const range = widths.slice(start, end);
            const missing = range.filter(w => w === null).length;
            const rest = width - range.reduce((sum, w) => sum + (w || 0), 0);
            if (missing === 0 || rest <= 0) continue;
            for (let c = start; c < end; c++) widths[c] = widths[c] ?? rest / missing;
        }
        return {
            widths,
            complete: single.every(({ most }) => most > 0),
            agree: single.every(({ least, most }) => most - least <= Math.max(1, most * 0.05))
        };
    }

    /**
     * Settle a parsed table's columns, which its vertical merges, borders and written widths all
     * go by: how many it has, the columns each cell spans and each row skips, and their widths.
     *
     * The table has the columns of its w:tblGrid, and any more its rows' cells need; without a grid,
     * those of its widest row. A w:gridSpan that runs past them is cut back to them, a row that
     * doesn't fill them skips the rest (w:gridAfter), unless its last cell's w:tcW shows it reaches
     * further, and columns no row reaches are dropped.
     *
     * A column's width is its w:gridCol's. The cells' w:tcW give those the grid leaves out or
     * gives as 0, or all of them when the grid is a placeholder the cells contradict: Word saves a
     * grid with the widths it drew, but other programs often write equal or token ones, and Word
     * lays the table out by the cells then. What neither tells is shared out equally.
     * @param {Object} table - The parsed table: its rows' gridBefore, gridAfter and its columnWidths, in
     *   points, are set, and its cells' colspan put right
     * @param {Element|null} tblGrid - Its w:tblGrid
     * @param {Element|null} tblPr - Its w:tblPr
     * @param {Array<Element|null>} rowProperties - Its rows' w:trPr
     * @param {Array<Array<Array<Element>>>} cellElements - The w:tc elements of each row's cells
     * @returns {{narrow: boolean, width: number|null}} Whether the table is clearly narrower than the room it
     *   has (see tableWidth), and its width in points, or null when it or its room isn't known
     */
    settleColumns(table, tblGrid, tblPr, rowProperties, cellElements) {
        const { rows } = table;
        const usable = points => (points > 0 && Number.isFinite(points) ? points : null);
        const grid = (tblGrid ? childElements(tblGrid, 'gridCol') : []).map(col => usable(this.measureToPoints(col.getAttribute('w:w'))));
        const spanOf = cells => cells.reduce((sum, cell) => sum + cell.colspan, 0);

        const most = rows.reduce((max, row) => Math.max(max, row.cells.length), Math.max(MAX_TABLE_COLUMNS, grid.length));
        let columns = Math.min(most, rows.reduce((max, row, i) => {
            // Where the row's last cell starts: past the grid, that column is needed whatever the cell spans
            if (grid.length > 0) return Math.max(max, spanOf(row.cells.slice(0, -1)) + 1);
            const { gridBefore, gridAfter } = this.rowGridSkips(rowProperties[i], row.cells, 0);
            return Math.max(max, gridBefore + spanOf(row.cells) + gridAfter);
        }, Math.max(1, grid.length)));

        rows.forEach((row, i) => {
            let room = columns - row.cells.length;
            for (const cell of row.cells) {
                cell.colspan = 1 + Math.min(cell.colspan - 1, room);
                room -= cell.colspan - 1;
            }
            Object.assign(row, this.rowGridSkips(rowProperties[i], row.cells, columns));
        });

        const style = this.resolvedTableStyle(tblPr);
        const fixed = (this.readTableLayout(tblPr) ?? (style ? style.tableLayout : undefined)) === 'fixed';
        if (fixed) this.fixedTables.add(table);
        if (this.floatsTable(tblPr)) this.placedApart.add(table);
        const preferred = this.preferredWidth(tblPr && childElement(tblPr, 'tblW'));
        const tableWidth = preferred && (preferred.points || preferred.share * this.tableSpace.width);
        const room = tableWidth || this.tableSpace.width;
        const cellWidths = cellElements.map(row => row.map(tcs => {
            const widths = tcs.map(tc => {
                const tcPr = childElement(tc, 'tcPr');
                const width = this.preferredWidth(tcPr && childElement(tcPr, 'tcW'));
                return width && (width.points || width.share * room);
            });
            return widths.every(Boolean) ? widths.reduce((sum, width) => sum + width, 0) : null;
        }));

        const total = list => list.reduce((sum, width) => sum + width, 0);
        const known = Array.from({ length: columns }, (_, c) => grid[c] ?? null);
        const none = known.map(() => null);
        const cells = this.columnWidthsFromCells(table, cellWidths, none);
        const gridComplete = known.every(Boolean);
        let widths = known;
        const byCells = cells.complete && (!gridComplete || (cells.agree && this.isPlaceholderGrid(known, cells.widths, fixed)));
        if (byCells) {
            widths = cells.widths;
        } else if (!gridComplete) {
            ({ widths } = this.columnWidthsFromCells(table, cellWidths, known));
        }
        const given = widths.filter(Boolean);
        const guessed = given.length === 0;
        if (given.length < columns) {
            const left = tableWidth ? (tableWidth - total(given)) / (columns - given.length) : 0;
            const share = guessed ? room / columns : left >= NO_ROOM_COLUMN ? left : total(given) / given.length;
            widths = widths.map(width => width || share);
        }
        // Token widths, unless the cells ask for no more, as in a row of boxes for one letter each
        const least = NO_ROOM_COLUMN * columns;
        const placeholder = total(widths) < Math.min(least, room) && !(cells.complete && total(cells.widths) <= total(widths) * 1.05);
        // A table's own width holds where it is a share of the page now written, or the cells gave the
        // widths; one with no room for the columns is a token too
        const ownWidth = !fixed && tableWidth >= least && (preferred.share || byCells);
        if (placeholder || (ownWidth && Math.abs(total(widths) - tableWidth) > tableWidth * 0.1)) {
            const scale = room / total(widths);
            widths = widths.map(width => width * scale);
        }

        // The columns each row reaches, its last cell taken as far as its own width shows
        const ends = rows.map((row, i) => {
            const end = row.gridBefore + spanOf(row.cells);
            const last = row.cells[row.cells.length - 1];
            const width = cellWidths[i][row.cells.length - 1];
            if (!last || row.gridAfter > 0 || end === columns || !width) return end + row.gridAfter;
            let best = end;
            let reached = total(widths.slice(end - last.colspan, end));
            let miss = Math.abs(reached - width);
            for (let c = end; c < columns; c++) {
                reached += widths[c];
                if (Math.abs(reached - width) >= miss) break;
                miss = Math.abs(reached - width);
                best = c + 1;
            }
            last.colspan += best - end;
            return best;
        });
        columns = ends.reduce((max, end) => Math.max(max, end), 1);
        rows.forEach((row, i) => {
            row.gridAfter += columns - ends[i];
        });
        widths = widths.slice(0, columns);
        this.widenTextSlivers(table, widths, cellElements);
        table.columnWidths = widths.map(width => Math.round(width * 100) / 100);
        const isKnown = this.tableSpace.known && !guessed;
        const narrow = isKnown && total(widths) < this.tableSpace.width * NARROW_TABLE_SHARE;
        // Word fits a table to its text when nothing but token or equal grid columns, as programs write
        // without laying the table out, says how wide it is. A share of the page holds whatever the grid says
        const fitted = !tableWidth && (placeholder || (!fixed && equalColumns(grid) && !cellWidths.flat().some(Boolean)));
        const drawn = preferred && preferred.share && !fixed ? tableWidth : total(widths);
        return { narrow, width: isKnown && !fitted ? drawn : null };
    }

    /**
     * Whether a table's grid is one a program wrote without laying the table out, and the cells'
     * own widths say otherwise: its columns are all alike or have no room for text, or the
     * layout is fixed, where Word goes by the cells; and a column's share of the table, or the table's
     * whole width, differs clearly. A single column is alike in any table, so that alone says nothing.
     * In any other grid that differs from the cells, Word has fitted the columns to their contents.
     * @param {number[]} grid - The grid's widths
     * @param {number[]} cells - The widths the cells ask for
     * @param {boolean} fixed - Whether the table's layout is fixed
     * @returns {boolean}
     */
    isPlaceholderGrid(grid, cells, fixed) {
        const sum = list => list.reduce((total, width) => total + width, 0);
        const [gridTotal, cellTotal] = [sum(grid), sum(cells)];
        const alike = equalColumns(grid);
        if (!fixed && !alike && gridTotal >= NO_ROOM_COLUMN * grid.length) return false;
        return Math.abs(cellTotal - gridTotal) > gridTotal * 0.1 || grid.some((width, c) => {
            const share = cells[c] / cellTotal;
            return Math.abs(width / gridTotal - share) > Math.max(0.02, share * 0.2);
        });
    }

    /**
     * Give a column too narrow for a letter the least width that holds one, when a cell of that
     * column alone has text, taking it from the widest column if that one can spare it
     * @param {Object} table - The parsed table
     * @param {number[]} widths - Its columns' widths in points, changed in place
     * @param {Array<Array<Array<Element>>>} cellElements - The w:tc elements of each row's cells
     */
    widenTextSlivers(table, widths, cellElements) {
        if (!widths.some(width => width < NO_ROOM_COLUMN)) return;
        const slivers = new Set();
        table.rows.forEach((row, i) => {
            let column = row.gridBefore;
            row.cells.forEach((cell, j) => {
                if (cell.colspan === 1 && widths[column] < NO_ROOM_COLUMN && !cell.vMergeContinue &&
                    cellElements[i][j].some(tc => tc.textContent.trim() !== '')) slivers.add(column);
                column += cell.colspan;
            });
        });
        for (const sliver of slivers) {
            const widest = widths.indexOf(widths.reduce((max, width) => Math.max(max, width), 0));
            const missing = MIN_TEXT_COLUMN - widths[sliver];
            if (widths[widest] - missing < 2 * MIN_TEXT_COLUMN) return;
            widths[widest] -= missing;
            widths[sliver] = MIN_TEXT_COLUMN;
        }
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
     * is set on both (see winningBorderLine). Cells above and below each other share an edge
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
        // opposing cell's border (MS-OI29500 2.1.169); otherwise Word's weights decide. A cell's own nil
        // doesn't, whatever 2.1.169 says: Word itself writes a grid, such as one pasted from Excel, with a line in
        // one cell and nil in the next one.
        const resolveShared = (a, b) => {
            if ((a.nil && a.layer > b.layer) || (b.nil && b.layer > a.layer)) return { suppressed: true, line: null };
            const line = winningBorderLine(a.line, b.line);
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
     * Parse a table cell's properties. Its content, its vertical alignment, and the table style's
     * shading where the cell sets none (see tableCellFormats), are added by parseTable. A cell joined by a horizontal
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
            bgColor: null
        };

        // Get cell properties
        const tcPr = childElement(tc, 'tcPr');
        if (tcPr) {
            // Grid span (colspan)
            const gridSpan = childElement(tcPr, 'gridSpan');
            if (gridSpan) {
                const span = parseInt(gridSpan.getAttribute('w:val'), 10);
                if (span > 1) cell.colspan = Math.min(span, MAX_TABLE_COLUMNS);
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

            // Background color: the cell's own shading wins over its table style's (see parseTable);
            // an "auto" or missing fill is none
            const fill = cellFill(childElement(tcPr, 'shd'));
            if (fill !== undefined) cell.bgColor = fill;
        }

        if (joined.length > 0) {
            cell.colspan = [tc, ...joined].reduce((sum, el) => sum + this.parseTableCell([el]).colspan, 0);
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
            append(blocks, paragraphs);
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
                        append(paragraphs, cell.paragraphs);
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
            'distribute': 'justify',
            // Thai and Arabic text stretched to the line's width between or within letters
            'thaiDistribute': 'justify',
            'lowKashida': 'justify',
            'mediumKashida': 'justify',
            'highKashida': 'justify'
        };
        return alignments[val] || 'left';
    }
}
