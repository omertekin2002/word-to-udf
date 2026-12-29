/**
 * PDF Parser Module
 * Rebuilds a document from a PDF for UdfGenerator, in the shape DocxParser gives it.
 *
 * A PDF holds no paragraphs, tables or headers: only letters, lines and pictures at positions on
 * each page (js/pdf-reader.js reads those). This works out the rest. Letters on one baseline make
 * a line; lines make a paragraph while each breaks only because the next word didn't fit; ruled
 * boxes make tables; lines repeated at the top or bottom of the pages make the header and footer.
 * A page with no text of its own (a scan), or whose letters can't be read, is written as a picture.
 *
 * Everything below is in points, measured from the page's top left corner with y down. A line's y
 * is its baseline.
 */

// What a PDF failure is called in the console; app.js has the message for each code
const PDF_FAILURES = {
    pdfCorrupt: 'The PDF is damaged or is not a PDF',
    pdfEncrypted: 'The PDF opens only with a password',
    pdfProtected: 'The PDF is protected in a way pdf.js does not know',
    pdfLibrary: 'The PDF reader could not be loaded',
    pdfTooLarge: 'The PDF is too large to convert in the browser'
};

// The largest PDF read, and the most picture data (as Base64) written, in bytes
const MAX_PDF_BYTES = 200 * 1024 * 1024;
const MAX_PDF_PICTURE_BYTES = 200 * 1024 * 1024;
// The largest canvas every browser draws on, in pixels: Safari on iPhones allows the least
const MAX_CANVAS_SIDE = 8192;
const MAX_CANVAS_AREA = 4096 * 4096;
// How often drawing something is tried, each time at half the resolution
const MAX_DRAWING_TRIES = 3;

// The notes a PDF conversion can have, in the order they are listed within a tier (see app.js)
const PDF_FINDING_CODES = ['pdfXfaForm', 'pdfLostPages', 'pdfUncountedPages', 'pdfDamagedPages', 'pdfMissingText', 'pdfLostPictures', 'pdfFormFields', 'pdfCoveredText', 'pdfWhiteText', 'pdfCutText', 'pdfFadedText', 'pdfScannedPages', 'pdfUnreadableText',
    'pdfUnreadableLines', 'pdfCrossedText', 'pdfFigureText', 'pdfSymbols', 'pdfTinyText', 'pdfBarcodes', 'pdfTurkishLetters', 'pdfLetterOrder', 'pdfSignature',
    'pdfPageNumberWritten', 'pdfPageNumbers', 'pdfRotatedText', 'pdfOverlaps', 'pdfDrawings', 'pdfComments', 'pdfAttachments', 'pdfLinks', 'pdfHyphenation',
    'pdfFractions', 'pdfLineNumbers', 'pdfLayout', 'pdfHeadersFooters', 'pdfVaryingHeaders', 'pdfBlankPages', 'pdfFootnotes', 'pdfColumns', 'pdfPageSetup', 'pdfTables',
    'pdfPicturePlacement', 'pdfVerticalText', 'pdfDropCaps', 'pdfFonts', 'pdfSubscript'];
// Those whose examples name a font, a page size or one letter, not the document's words: they are never cut short
// because an unseen text happens to have the same word or number
const PDF_NAMING_CODES = ['pdfTurkishLetters', 'pdfPageSetup', 'pdfFonts'];

// Turkish letters as they come out of a font that names them by their Windows-1254 codes but is
// read as Windows-1252: the six letters the two code pages differ in
const MISREAD_TURKISH = { 'Ð': 'Ğ', 'Ý': 'İ', 'Þ': 'Ş', 'ð': 'ğ', 'ý': 'ı', 'þ': 'ş' };
// Characters some fonts draw with the glyph of a Turkish letter or sign, and name instead of it
const SHARED_LETTERS = { '\u0219': 'ş', '\u0218': 'Ş', '\u02EE': '”' };
// Words that show a document is in Turkish, once those letters are put right
const TURKISH_WORDS = new Set(['ve', 'bir', 'bu', 'ile', 'için', 'olan', 'olarak', 'şirket', 'şirketi', 'tarihli', 'tarihinde', 'sayılı',
    'davacı', 'davalı', 'vekili', 'müvekkil', 'dava', 'davanın', 'karar', 'mahkemesi', 'hukuk', 'kanunu', 'kanun', 'madde', 'maddesi', 'dilekçe',
    'dilekçesi', 'adres', 'adresi', 'sözleşme', 'sözleşmesi', 'sayın', 'müdürlüğü', 'türk', 'türkiye', 'açıklamalar', 'sonuç', 'talep', 'nedeniyle']);
// Other words and endings a letter put right makes, for fonts that need more to go by
const TURKISH_FORMS = /^(?:ayrıca|adına|karşı|arasında|tarafından|alacağı|alacaklı|borçlu|ödeme|başvuru|şekilde|değil|gereği|istanbul|dosyası|sözleşmenin|şirketin|davalının|davacının|mahkemesine)$|[dtl][ıiuü]ğ[ıiuü]|m[ıiuü]ş(?:t[ıiuü]r)?$|[ıi]nda$/;
// The signs and letters the codes from 0x80 on stand for on a Macintosh, and in Windows-1252
const MAC_ROMAN = 'ÄÅÇÉÑÖÜáàâäãåçéèêëíìîïñóòôöõúùûü†°¢£§•¶ß®©™´¨≠ÆØ∞±≤≥¥µ∂∑∏π∫ªºΩæø¿¡¬√ƒ≈∆«»…\u00A0ÀÃÕŒœ–—“”‘’÷◊ÿŸ⁄€‹›\uFB01\uFB02‡·‚„‰ÂÊÁËÈÍÎÏÌÓÔ\uF8FFÒÚÛÙıˆ˜¯˘˙˚¸˝˛ˇ';
const WINDOWS_1252 = '€\0‚ƒ„…†‡ˆ‰Š‹Œ\0Ž\0\0‘’“”•–—˜™š›œ\0žŸ' + Array.from({ length: 96 }, (_, i) => String.fromCharCode(0xA0 + i)).join('');
// The Turkish letters of Mac Turkish and of Windows-1254, by code: what is at theirs otherwise
const MAC_TURKISH = { 0xDA: 'Ğ', 0xDB: 'ğ', 0xDC: 'İ', 0xDD: 'ı', 0xDE: 'Ş', 0xDF: 'ş' };
const WINDOWS_TURKISH = { 0xD0: 'Ğ', 0xDD: 'İ', 0xDE: 'Ş', 0xF0: 'ğ', 0xFD: 'ı', 0xFE: 'ş' };
// The code pages of fonts of single bytes that are read as Mac Roman and aren't: what a code
// stands for in each, or undefined where it is read rightly
const MISREAD_CODE_PAGES = [
    code => MAC_TURKISH[code],
    code => WINDOWS_TURKISH[code] || (code < 0x80 ? undefined : WINDOWS_1252[code - 0x80])
];
// TeX's own code page (T1, "Cork"), by code, where it differs from Latin-1: LaTeX's Turkish documents have
// it, and their older fonts of dots (Type 3) name no letter, so ş is read as ³ and ğ as §
const CORK = {
    0x10: '“', 0x11: '”', 0x12: '„', 0x13: '«', 0x14: '»', 0x15: '–', 0x16: '—', 0x19: 'ı', 0x1B: 'ff', 0x1C: 'fi', 0x1D: 'fl', 0x1E: 'ffi', 0x1F: 'ffl',
    0x7F: '-', 0xD7: 'Œ', 0xDF: 'SS', 0xF7: 'œ', 0xFF: 'ß',
    ...Object.fromEntries(Array.from('ĂĄĆČĎĚĘĞĹĽŁŃŇŊŐŔŘŚŠŞŤŢŰŮŸŹŽŻĲİđ§ăąćčďěęğĺľłńňŋőŕřśšşťţűůÿźžżĳ¡¿£', (letter, i) => [0x80 + i, letter]))
};
// And that of its fonts of signs (TS1), which have no letters
const TEX_SIGNS = { 0x84: '†', 0x85: '‡', 0x87: '‰', 0x88: '•', 0xBF: '€' };
// Windows' quotation marks, dashes, dots, euro and degree signs where they can stand, read as Mac
// Roman: an apostrophe before an ending is í, a quotation ìthisî. No language writes these letters so
const MISREAD_SIGNS = [/\p{L}í(?:[ns]?[ıiuüý]n|[ny]?[ıiuüeaý]|[dt][ae]n?|[dt][ıiuüý]r?|l[ıiuüaeý]\p{L}*|n[ıiuüý]n?\p{L}*)$/u, /^[(ì]*ì\p{L}.*[^ì]$/u, /\p{L}î[.,;:)]*$/u, /^[ñó]$/, /^Ä$/, /\d∞/, /\p{L}{2}Ö$/u, /^ß$/];
// Signs that don't stand beside letters like this in any word, and letters Turkish hasn't
const MISPLACED_SIGN = /\p{L}[€‚ƒ„‹›¡¢£¤¥¦§¨©ª¬®¯±²³´µ¶·¸¹º¼½¾¿×÷]\p{L}|\p{L}[–—]’\p{L}|\p{L}[†‡ˆ‰˜™]|[ŠšŽžŒœŸ]/u;
// Accents as characters of their own, by the combining mark that puts them on a letter
const SPACING_ACCENTS = {
    '\u00A8': '\u0308', '\u00B4': '\u0301', '\u00B8': '\u0327', '\u02C6': '\u0302', '\u02C7': '\u030C',
    '\u02D8': '\u0306', '\u02D9': '\u0307', '\u02DA': '\u030A', '\u02DB': '\u0328', '\u02DC': '\u0303'
};
// Scripts that draw some vowel signs and joined letters in another place than the text has them
const REORDERED_SCRIPTS = /[\p{Script=Devanagari}\p{Script=Bengali}\p{Script=Gurmukhi}\p{Script=Gujarati}\p{Script=Oriya}\p{Script=Tamil}\p{Script=Telugu}\p{Script=Kannada}\p{Script=Malayalam}\p{Script=Sinhala}\p{Script=Khmer}\p{Script=Myanmar}]/u;
// Letters with accents Turkish doesn't use (it has â, î and û in a few words)
const FOREIGN_LETTER = /[áéíóúæœøåäëïñãõàèìòùêôßÁÉÍÓÚÆŒØÅÄËÏÑÃÕÀÈÌÒÙÊÔ]/;

// A single line's height, as a multiple of the font size: Times New Roman's and Arial's
const SINGLE_LINE = 1.15;
// The font size and margins (2.5 cm) of a document that gives nothing to measure
const DEFAULT_PDF_FONT_SIZE = 12;
const DEFAULT_PDF_MARGIN = 70.9;
// The least margin written, and the most: a short last page says little about the bottom margin
const MIN_PDF_MARGIN = 20;
const MAX_PDF_VERTICAL_MARGIN = 113.4;

/** A sum of money or a share, not a date or a number of a file */
const SUM_OF_MONEY = /^[-+(]?(?:[₺$€%]\s?)?\d{1,3}(?:[.\s]?\d{3})*(?:,\d{1,4}\)?(?:\s?(?:TL|TRY|USD|EUR|[₺$€%]))?|\)?\s?(?:TL|TRY|USD|EUR|[₺$€%]))$/;
// Dots that lead to an amount or a page number: "Kira farkı..........875,25 TL"
const LEADS_TO_NUMBER = /\p{L}.*(?:[.…·_]\s?){8,}\s?\d[\d.,]*(?:\s?(?:TL|TRY|₺))?$/u;

/** A number, a date or an amount, as a row of a list ends with */
const LAST_VALUE = /^[-+(]?(?:[₺$€%]\s?)?\d[\d.,/:-]*\)?(?:\s?(?:TL|TRY|USD|EUR|[₺$€%]))?$/;

// How close two positions are to count as the same, in points
const SAME_POSITION = 2;
// How far from the left margin a table may start, and how tall its rows may be, before its place or
// height is reported (pdfTables), in points: 1/8 in and 1 cm, as for a Word table
const MOVED_TABLE = 9;
const TALL_ROW = 28.35;
// What a cell takes beside its text, in points: the editor's margins at both sides, and what rounding can cost
const CELL_ROOM = 11.8;
// The most a row's height counts for, in points (about 7 cm)
const MOST_ROW_HEIGHT = 200;
// The most text, in letters and in points, that a box is written with in one row, and a paragraph in a box at
// all: the editor may not break a row across pages, and this is about half a page (as for a Word box)
const MOST_BOX_TEXT = 1500;
const MOST_BOX_HEIGHT = 400;
// Letters and digits a scanned page may still show (a stamp, a page number) before it counts as text
const MAX_SCAN_LETTERS = 60;
// The share of a large picture that has to be writing of its own for the page to be a scan
const MIN_SCAN_DETAIL = 0.015;
// The same for any mark at all: a few squares of the sheet, more than specks of dust leave
const MIN_MARK_DETAIL = 0.004;
// The same for writing too faint to be told from a watermark otherwise, and the lines of text on a
// page from which on it is typed rather than printed over a scan
const MIN_FAINT_DETAIL = 0.1;
const MIN_BODY_ROWS = 6;
// More separate small drawings than this on a page without text are its text, drawn as shapes
const MAX_SEPARATE_DRAWINGS = 12;
// The share of a page's letters in lines that can't be read before all of it is written as one picture
const MAX_UNREAD_SHARE = 0.3;
// The resolution of a line or barcode written as a picture
const LINE_PICTURE_DPI = 220;
// Text of at most this size, in points, can't be seen on the page
const MIN_TEXT_SIZE = 1;
// Letters a word set lower than its line can have to be taken for subscript
const MAX_SUBSCRIPT_WORD = 5;
// The most empty lines written for one gap; a larger one is written as space above
const MAX_EMPTY_LINES = 12;
// The most spaces written for one gap, and the most letters written as one superscript
const MAX_SPACES = 60;
const MAX_RAISED_LETTERS = 12;

// How a list item starts: a bullet, or a number or letter with its punctuation
const LIST_MARKER = /^(?:[-–—•●○▪■□◆◦➢➤✓✔☐☑☒*·⋅❖]|\(?(?:\d{1,3}|[a-zçğıöşü]|[ivxlc]{1,6}|[IVXLC]{1,6}|[A-ZÇĞİÖŞÜ])[.)]|\d{1,3}(?:\.\d{1,3}){1,4}\.?|\d{1,3}[-–]\)?|\(\d{1,3}\))$/;
// An amount with its thousands set apart, which isn't a number of the kind 1.1.1
const AMOUNT = /^\(?\d{1,3}(?:\.\d{3})+\.?$/;
// The bullets among the list markers: signs that begin nothing but an item. A dash can also stand in a sentence
const BULLET = /^[•●○▪■□◆◦➢➤✓✔☐☑☒*·⋅❖]$/;
// After a number, the date it begins
const MONTH = /^(?:Ocak|Şubat|Mart|Nisan|Mayıs|Haziran|Temmuz|Ağustos|Eylül|Ekim|Kasım|Aralık)(?!\p{L})/u;
// Words that keep the next one on their line: a number, an initial, a title or "m."
const TIED_WORD = /^\(?(?:\d+(?:[.,]\d+)*[.)]?|\p{Lu}\.|(?:Av|Dr|Prof|Doç|No|Nr|md|m|s|sy|c|bkz|vb)\.)$/iu;
// An amount at the end of a line, without its currency
const AMOUNT_END = /\d,\d{2}$/;
// The end of a sentence, or of a label or a clause that stands on a line of its own
const SENTENCE_END = /[.:;!?…]["”’')\]]*$/;
// An ordinal is none: "yönergenin 4. / Maddesi", "2. / Bası"
const ORDINAL_END = /(?:^|\s)\d{1,3}\.$/;
// A line that is only a rule or a blank to fill in, typed with its characters
const TYPED_RULE = /^(?:[._…·‥‐‑–—=*-]\s?){5,}$/;
// A contents list's line: its text, dots and a page number
const LEADER_LINE = /(?:[.…·‥]\s?){4,}\s*(?:\d{1,4}|[ivxlc]{1,7}|[IVXLC]{1,7})$/;
// The same before a value: an amount, a share, a date
const LEADER_VALUE = /(?:[.…·‥]\s?){4,}\s*(?:[%₺$€]\s?)?\d[\d.,/:-]*\s?(?:[%₺$€]|TL|TRY|USD|EUR)?$/;
// or before anything else that is short
const LEADER_TEXT = /(?:[.…·‥]\s?){4,}(?:(?!\.{4})[^…·‥]){1,40}$/;
// The widest line spacing taken for a paragraph's own, as a multiple of the font size
const MAX_PITCH = 3.7;
// "Dönem:", "Karar No :", at the start of a line
const LABEL = /^\p{Lu}[\p{L}.]*(?: [\p{L}.()]+){0,3} ?:/u;
// An address, and the parts of one that look like a label where it wraps before them
const ADDRESS = /(?:^|\s)(?:mah|cad|sok|sk|cd|bulv|blv|apt|s[iİ]te)(?:\.|\p{L}*)(?=\s)|\sno ?:/iu;
const ADDRESS_LABEL = /^(?:no|daire|kat|blok|apt|d|k|(?:[iİ]ç |d[ıI]ş )?kap[ıI](?: no)?)\.? ?:/iu;
// A hyphen that ends a word at the end of a line, right after a letter, a digit or a bracket
const LINE_HYPHEN = /[\p{L}\p{N})][-\u2010]$/u;
// Words that join two others
// (Without the Turkish locale a pattern doesn't take İ for i)
const CONJUNCTION = /^(?:ve|veya|ya|[iİ]l[ea])$/i;
// Turkish endings, one after the other, as the end of a split word is made of
const WORD_ENDINGS = /^(?:l[ae]r|l[ıiuü][kğ]|s[ıiuü]z|[ns]?[ıiuü]n|[ns][ıiuü]|[nyd]?[dt][ae]n?|[dt][ıiuü][rğk]?|m[ae]k?|m[ıiuü][şz]?|c[ıiuü]|ç[ıiuü]|y[ae]|y[ıiuü]|y?l[ae]|n[ae]|[ae]|[ıiuü]|[ıiuü]?[nm]|k|r)+$/;
// Words that stand in Turkish compounds written with a hyphen, and short words that can
const COMPOUND_WORDS = ['işçi', 'işveren', 'kayıp', 'kaçak', 'eğitim', 'öğretim', 'alt', 'üst', 'iç', 'dış', 'ön', 'son', 'araştırma', 'geliştirme',
    'alacak', 'verecek', 'borç', 'avukat', 'müvekkil', 'idari', 'mali', 'hukuki', 'siyasi', 'ticari', 'sınai', 'sosyo', 'sosyal', 'ekonomik', 'kültürel',
    'elektrik', 'elektronik', 'üretici', 'tüketici', 'kira', 'kiracı', 'kiralayan', 'alıcı', 'satıcı', 'alım', 'satım', 'yapım', 'onarım', 'bakım',
    'gelir', 'gider', 'giriş', 'çıkış', 'anne', 'baba', 'karı', 'koca', 'mal', 'hizmet', 'arama', 'kurtarma', 'kuzey', 'güney', 'doğu', 'batı',
    'yazılı', 'sözlü', 'genel', 'özel', 'maddi', 'manevi', 'davacı', 'davalı', 'türk'];
const SHORT_WORDS = new Set(['alt', 'üst', 'ön', 'iç', 'en', 'iş', 'üç', 'su', 'ana', 'ara', 'dış', 'son', 'ek', 'et', 'el']);
// An accent drawn on its own over the letter it belongs to
const LETTER_MARK = /^[\p{M}\p{Sk}´¨¸]+$/u;
// The words for page, and a page number with one: "Sayfa 1 / 5", "Page 1 of 5". (Without the
// Turkish locale a pattern takes neither İ for i nor I for ı.)
const PAGE_NAMES = 'sayfa|sah[iİ]fe|syf|shf|sf|page';
const PAGE_NO = '(?:no|numaras[ıI])';
const PAGE_WORD = new RegExp(`(?<!\\p{L})(?:${PAGE_NAMES})(?!\\p{L})`, 'iu');
const PAGE_LABEL = new RegExp(`^(?:${PAGE_NAMES})\\.?(?:\\s*${PAGE_NO}\\.?)?\\s*:?$`, 'iu');
const PAGE_COUNT = '(?:\\s*(?:\\/|\\||-|–|of|den|dan)\\s*(?:toplam\\s*)?(?<count>\\d{1,4}))?';
const NAMED_NUMBER = `(?:${PAGE_NAMES})\\.?\\s*${PAGE_NO}?\\s*[:.]?\\s*(?<value>\\d{1,4})${PAGE_COUNT}`;
// Text that holds nothing but a page number, on its own, with signs around it or with the word
const PAGE_NUMBER = new RegExp(`^[\\s\\-–—.|~·•*()[\\]<>]*(?:(?:${PAGE_NAMES}|s|p|pg|sh)\\.?\\s*${PAGE_NO}?\\s*[:.]?\\s*)?(?<value>\\d{1,4}|[ivxlc]{1,8})` +
    `${PAGE_COUNT}\\s*\\.?\\s*(?:(?:${PAGE_NAMES})\\.?)?[\\s\\-–—.|~·•*()[\\]<>]*$`, 'iu');
// One at the end or the start of other text: with the word, or parted from it by a sign
const NUMBERS_IN_TEXT = [
    new RegExp(`\\s(?:[|•·–-]\\s*)?${NAMED_NUMBER}\\s*$`, 'iu'), new RegExp(`\\s[|•·]\\s*(?<value>\\d{1,4})${PAGE_COUNT}\\s*$`, 'iu'),
    /\s[-–]\s*(?<value>\d{1,4})\s*\/\s*(?<count>\d{1,4})\s*$/u,
    new RegExp(`^${NAMED_NUMBER}(?:\\s*[|•·–-])?(?=\\s)`, 'iu'), new RegExp(`^(?<value>\\d{1,4})${PAGE_COUNT}\\s*[|•·](?=\\s)`, 'iu')
];
// One of so many beside other text, with nothing but spaces between: only the other pages can prove it
const COUNT_IN_TEXT = [/\s\(?(?<value>\d{1,4})\s?\/\s?(?<count>\d{1,4})\)?\s*$/u, /^\(?(?<value>\d{1,4})\s?\/\s?(?<count>\d{1,4})\)?(?=\s)/u];
// A number alone beside other text, after a dash, "s." or only a space: "Örnek Hukuk – 1", "Örnek Rapor, s. 1".
// So many things are numbered like this that it takes the same line on the pages, see validNumbers
const BARE_NUMBER_IN_TEXT = [/\s(?:(?<sign>[-–—]|\(|\[|(?:s|p|sh|pg)[.:])\s*)?(?<value>\d{1,4})(?:\s*[-–—)\]])?\s*$/iu, /^(?:[-–—([]\s*)?(?<value>\d{1,4})(?:\s*(?<sign>[-–—])|[)\]])?(?=\s)/u];
// A short label at the start of a line: "Tarih: 01.02.2024"
const LINE_LABEL = /^\p{Lu}[\p{L}.]*(?: [\p{L}.]+){0,2} ?:\s/u;
// A number between two dashes or brackets
const NUMBER_BETWEEN = /^\s*(?:[-–—]\s*[^\s\p{P}]+\s*[-–—]|\([^)]+\)|\[[^\]]+\])\s*$/u;
// What a footnote starts with
const NOTE_MARK = /^(?:\d{1,3}(?!\d)[.)]?|\[\d{1,3}\]|\(\d{1,3}\)|[*†‡]+)/;
// A clause: "MADDE 5 –"
const CLAUSE = /^(?:(?:Ek|EK|Geçici|GEÇİCİ) )?(?:Madde|MADDE) \d{1,3}\s*[-–—.:]/;
// What a number after it is the number of, rather than the page's: "Fatura No", "TANIK", in small letters.
// Right before a sign that parts the two ("Örnek belge | 1") only the word for number is
const NUMBERED_THING = /(?:[:#]|(?<!\p{L})(?:no|nu|numarası|ek|madde|tanık|taksit|senet|fatura|dosya|esas|karar|bölüm|kısım|rev|revizyon|sayı|sıra|cilt|celse|oturum|duruşma|delil|belge|form)\.?)$/u;
// The heading of an annex: "EK 1", "Ek-2: Tutanak", "EK A"
const ANNEX = /^\s*(?:EK|Ek)\s*[-–:.]?\s*(?:\d{1,3}|\p{Lu})(?![\p{L}\d])/u;
// Parts, copies, pictures and parties, of which a file can have one a page, before or without a colon. A
// name such as "Hizmet Sözleşmesi" is the document's title, and "2024/115 Esas" has its number before it
const NUMBERED_PART = /(?<!\p{L})(?:no|nu|numarası|ek|eki|madde|tanık|tanığı|taksit|senet|senedi|fatura|faturası|dosya|dosyası|(?<!\d\/\d{1,6}\s)(?:esas|karar)|bölüm|kısım|rev|revizyon|sayı|sayısı|sıra|cilt|celse|oturum|duruşma|delil|belge|form|formu|makbuz|makbuzu|fiş|fişi|sözleşme|protokol|vekaletname|tutanak|dilekçe|nüsha|suret|kopya|örnek|asıl|birim|parti|lot|seri|versiyon|sürüm|ver|v|adet|miktar|toplam|tutar|kişi|grup|etap|faz|aşama|blok|kat|daire|kapı|oda|ada|parsel|pafta|hisse|koli|kutu|paket|tablo|çizelge|şekil|resim|fotoğraf|foto|kroki|soru|cevap|gün|hafta|ay|yıl|dönem|kod|kodu|tarih|tarihi|davacı|davalı|müşteki|sanık|şüpheli|mağdur|alacaklı|borçlu|ortak|vekil|ihtar|ihtarname|m|md)[.:#\s]*$/u;
const NUMBER_LABEL = /(?:[:#]|(?<!\p{L})(?:no|nu|numarası)\.?)$/u;

/**
 * An Error for a PDF failure the app explains to the user
 * @param {string} code - A PDF_FAILURES key
 * @returns {Error}
 */
function pdfFailure(code) {
    const error = new Error(PDF_FAILURES[code]);
    error.code = code;
    return error;
}

/**
 * The longest the document is worked on before the browser gets to paint and take clicks, in ms. In a tab
 * in the background it has neither to do, and every pause lasts a second or more there.
 */
const maxWorkTime = () => (typeof document !== 'undefined' && document.hidden ? 2000 : 50);

/**
 * Whether a letter printed twice in one color looks bold: a hair beside itself, or once filled and
 * once outlined, which browsers do with a font of outlines (Type 3). At the very same place, as when a
 * line is sent twice, the second changes nothing.
 */
const isThickened = (a, b) => a.solid === b.solid &&
    (Boolean(a.isOutline) !== Boolean(b.isOutline) || a.font.isType3 !== b.font.isType3 || Math.max(Math.abs(a.x0 - b.x0), Math.abs(a.y - b.y)) >= Math.max(0.1, a.size * 0.01));

/** Whether nothing at all is on a page */
const isBareSheet = page => ['chars', 'images', 'lost', 'drawings', 'fills', 'rules', 'turned', 'repeated', 'hidden'].every(name => page[name].length === 0) &&
    page.missing + page.invisible + page.masked === 0;

/** Whether a letter or word is in Turkish, by what it would be once its letters are put right */
function looksTurkish(word) {
    const text = word.toLocaleLowerCase('tr').replace(/[^\p{L}]/gu, '');
    return TURKISH_WORDS.has(text) || TURKISH_FORMS.test(text);
}

/**
 * Whether a color is the black text is printed in: the editor's own text color, or one of the
 * near-blacks word processors and CMYK files have for it (100% K, as pdf.js shows it, is #2C2E35).
 * Dark grey and navy are colors.
 */
function isPrintedBlack(color) {
    // Asked for every letter, so the usual answers come first
    if (color === '#000000' || color === '#2C2E35') return true;
    const value = parseInt(color.substring(1), 16);
    const [red, green, blue] = [value >> 16, (value >> 8) & 0xFF, value & 0xFF];
    const most = Math.max(red, green, blue);
    return most <= 0x24 && most - Math.min(red, green, blue) <= 8;
}

/** A letter's width in its font, in thousandths of its size, with the font: the same for all its digits */
const widthInFont = char => `${char.font.id} ${Math.round((char.x1 - char.x0) / char.size * 200)}`;

// The numbers from 1 to 100 by their Roman numeral
const ROMAN_NUMBERS = new Map(Array.from({ length: 100 }, (_, i) => [formatNumber(i + 1, 'lowerRoman'), i + 1]));

/** The number a Roman numeral stands for, or null for letters that aren't one */
function romanValue(text) {
    const lower = text.toLowerCase();
    return (text === lower || text === text.toUpperCase()) && ROMAN_NUMBERS.has(lower) ? ROMAN_NUMBERS.get(lower) : null;
}

const sum = values => values.reduce((total, value) => total + value, 0);

function median(values) {
    if (values.length === 0) return 0;
    const sorted = [...values].sort((a, b) => a - b);
    return sorted[Math.floor(sorted.length / 2)];
}

/**
 * The value most of the weight gathers around: values within `tolerance` count together
 * @param {Array<[number, number]>} entries - [value, weight] pairs
 * @param {number} tolerance
 * @returns {{value: number, weight: number}} The heaviest group's middle value
 */
function heaviestGroup(entries, tolerance) {
    const sorted = [...entries].sort((a, b) => a[0] - b[0]);
    // (Letters of a font without widths weigh nothing, but stand somewhere all the same)
    let best = { value: 0, weight: sorted.length > 0 ? -1 : 0 };
    for (let from = 0, to = 0, weight = 0; from < sorted.length; from++) {
        while (to < sorted.length && sorted[to][0] - sorted[from][0] <= tolerance) weight += sorted[to++][1];
        if (weight > best.weight) best = { value: median(sorted.slice(from, to).map(entry => entry[0])), weight };
        weight -= sorted[from][1];
    }
    return best;
}

/** Positions in order, those within `tolerance` of the one before taken together as their mean */
function clusterPositions(values, tolerance) {
    const clusters = [];
    for (const value of [...values].sort((a, b) => a - b)) {
        const last = clusters[clusters.length - 1];
        if (last && value - last[last.length - 1] <= tolerance) last.push(value);
        else clusters.push([value]);
    }
    return clusters.map(cluster => sum(cluster) / cluster.length);
}

/** Whether some small letters are Turkish endings and nothing else, with vowels that go together: "mesi", "lerin" */
function isWordEnding(text) {
    return (text.length <= 5 || /^(?:l[ae]r|m[ae]s|m[ae]kt|s[ıiuü]n)/.test(text)) && WORD_ENDINGS.test(text) && !(/[aıou]/.test(text) && /[eiöü]/.test(text));
}

/**
 * Which of a letter's copies, drawn over each other, is seen: the last one, on top, unless that is a
 * light one on paper, which is only the highlight or the edge of a darker one
 */
function seenCopy(copies) {
    const light = ({ color }) => (color ? brightness(color) : 0);
    const top = copies.reduce((a, b) => (b.order > a.order ? b : a));
    return light(top) > 200 && !top.background ? copies.reduce((a, b) => (light(b) < light(a) ? b : a)) : top;
}

/** Where in its line a letter is read, see PdfParser.keepWhole */
const placeOf = char => (char.after === undefined ? char.x0 : char.after);

/** How far two texts are level with each other, from the height of their letters, in points */
function sharedHeight(a, b) {
    return Math.min(a.y + a.size * 0.2, b.y + b.size * 0.2) - Math.max(a.y - a.size * 0.75, b.y - b.size * 0.75);
}

/** The rows of a page's text (see PdfParser.rowsOf), found by their height on it */
class RowIndex {
    constructor(rows = []) {
        this.rows = rows;
        this.bands = new Map();
        for (const row of rows) this.enter(row);
    }

    bandsOf({ y, size }) {
        const bands = [];
        for (let band = Math.floor((y - size * 0.75) / 12); band <= Math.floor((y + size * 0.2) / 12); band++) bands.push(band);
        return bands;
    }

    enter(row) {
        for (const band of this.bandsOf(row)) {
            if (!this.bands.has(band)) this.bands.set(band, new Set());
            this.bands.get(band).add(row);
        }
    }

    /** The rows that may be level with a text */
    near(text) {
        const found = new Set();
        for (const band of this.bandsOf(text)) {
            for (const row of this.bands.get(band) || []) if (!row.joined) found.add(row);
        }
        return found;
    }

    start(piece) {
        const row = { pieces: [], y: piece.y, size: piece.size, widths: new Map() };
        this.rows.push(row);
        this.add(row, piece);
        this.enter(row);
    }

    /** A row stands where most of its text of its own size does, whatever is raised or lowered in it */
    add(row, piece) {
        row.pieces.push(piece);
        if (Math.abs(piece.size - row.size) > row.size * 0.1) return;
        const y = Math.round(piece.y * 2) / 2;
        row.widths.set(y, (row.widths.get(y) || 0) + piece.x1 - piece.x0);
        if (Math.abs(piece.y - row.y) < 0.5 || row.widths.get(y) <= (row.widths.get(Math.round(row.y * 2) / 2) || 0)) return;
        row.y = piece.y;
        this.enter(row);
    }

    join(row, other) {
        for (const piece of other.pieces) this.add(row, piece);
        if (other.start !== undefined) row.start = other.start;
        other.joined = true;
    }
}

/** A table or a picture as an entry among a page's lines, at its middle */
function objectOf({ x0, y0, x1, y1 }, size, more) {
    return { x0, x1, y: (y0 + y1) / 2, y0, y1, size, words: [{ x0, x1, gap: 0, text: '', chars: [] }], text: '', ...more };
}

/** A line spacing as one of those word processors offer, or rounded */
function usualSpacing(spacing) {
    const common = [1, 1.15, 1.5, 2].find(value => Math.abs(value - spacing) <= 0.06);
    return Math.max(1, Math.min(3, common || Math.round(spacing * 20) / 20));
}

/** A size or position rounded to half a point */
const halfPoint = value => Math.round(value * 2) / 2;

/** Whether a line starts with a list marker; `isNumbered`: with a number alone, see markNumbers */
function startsWithMarker({ words, isNumbered = false }) {
    return isNumbered || LIST_MARKER.test(words[0].text);
}

/** A list marker's kind and its place in its list, or null for one without an order (a bullet, a dash) */
function markerOrder(text) {
    const [, open, prefix, own, close] = /^(\(?)((?:\d{1,3}\.)*)(\d{1,3}|\p{L}{1,6})([.)–-]*)$/u.exec(text) || [];
    if (own === undefined) return null;
    const style = `${open}${prefix}${close.replace('–', '-')}`;
    if (/\d/.test(own)) return { style: `${style} 1`, values: [Number(own)] };
    const isUpper = own === own.toLocaleUpperCase('tr');
    const values = [];
    // Turkish lists count a, b, c, ç, d or without the Turkish letters: the next letter but one goes too
    if (own.length === 1) values.push('abcçdefgğhıijklmnoöprsştuüvyz'.indexOf(own.toLocaleLowerCase('tr')));
    if (/^[ivxlc]+$/i.test(own)) values.push(-Array.from(own.toLowerCase(), letter => ({ i: 1, v: 5, x: 10, l: 50, c: 100 })[letter])
        .reduce((total, value, i, all) => total + (value < (all[i + 1] || 0) ? -value : value), 0));
    return { style: `${style} ${isUpper ? 'A' : 'a'}`, values };
}

/** Whether one marker comes right after another in a list */
function isNextMarker(before, after) {
    if (!before || !after || before.style !== after.style) return false;
    return before.values.some(from => after.values.some(to => (/1$/.test(before.style) ? to === from + 1
        : from < 0 ? to === from - 1 : from >= 0 && to >= 0 && (to === from + 1 || to === from + 2))));
}

/** A short piece of document text to show in a note */
function pdfExample(text) {
    const flat = text.replace(/\uFFFC/g, ' ').replace(/\s+/g, ' ').trim();
    return flat.length > MAX_EXAMPLE_LENGTH ? `${flat.slice(0, MAX_EXAMPLE_LENGTH - 1).trimEnd()}…` : flat;
}

/**
 * Whether a link's text is its address, whole and not as part of another: compared without a scheme
 * (see LINK_SCHEME), a leading www., an e-mail's subject and the last slashes, in either case.
 * Spaces in the text say nothing, as a long address is broken over lines anywhere.
 * @param {string} text - The link's letters
 * @param {string} address - Where it links to
 */
function linkTextIsAddress(text, address) {
    // Escapes of letters that aren't UTF-8 stay as they are
    const plain = value => value.replace(/(?:%[0-9a-f]{2})+/gi, escapes => {
        try {
            return decodeURIComponent(escapes);
        } catch (error) {
            return escapes;
        }
    }).normalize('NFKC').replace(/[\u00AD\u2010\u2011]/g, '-').toLowerCase();
    const bare = address.trim().replace(/^(mailto:[^?]*)\?subject=[^&]*$/i, '$1').replace(LINK_SCHEME, '').replace(/^www\./i, '').replace(/\/+$/, '');
    const letters = Array.from(plain(bare).replace(/\s+/g, ''));
    const shown = plain(text);
    if (letters.length > shown.length) return false;
    const spaced = value => Array.from(value, letter => letter.replace(/[\\^$.*+?()[\]{}|/]/, '\\$&')).join('\\s*');
    // Not at the end of another address, nor in its path or query, nor going on as a longer one
    const [before, after] = ['(?<![\\p{L}\\p{N}_@.-])(?<!\\.[\\p{L}\\p{N}]+/\\S*)', '(?![/?&=#@._:~+%-]*[\\p{L}\\p{N}])'];
    return new RegExp(`${before}(?:${spaced('www.')}\\s*)?${spaced(letters)}${after}`, 'u').test(shown);
}

class PdfParser {
    /**
     * @param {Object} [options]
     * @param {function(): Promise<Object>} [options.loadLibrary] - Loads pdf.js; tests give their own
     * @param {function(Object, Object, Object): Promise<string>} [options.renderRegion] - Draws part of a
     *   page as a picture (see renderPdfRegion); tests give their own
     */
    constructor({ loadLibrary = loadPdfLibrary, renderRegion = renderPdfRegion } = {}) {
        this.loadLibrary = loadLibrary;
        this.renderRegion = renderRegion;
        this.findings = new Map();
        this.unseenWords = new UnseenWords(); // Those no finding may quote
        this.isTex = false; // Whether the document's fonts have TeX's code page: see fixTexLetters
        this.codePages = new Set(); // The MISREAD_CODE_PAGES the document's fonts were found to need
        this.reportedStrokes = new Set(); // Where the drawn lines left out were, see reportStrokes
        this.pictureBytes = 0;
    }

    /**
     * Read a PDF into the document UdfGenerator writes
     * @param {Blob|Uint8Array} file - A browser File, or a Buffer in the tests
     * @param {Object} [options]
     * @param {function(number, number)} [options.onPage] - Told the page about to be read, and how many there are
     * @param {function(): boolean} [options.isCancelled] - Whether to stop: the file was removed
     * @returns {Promise<?Object>} The document (see DocxParser.parse), or null once cancelled
     */
    async parse(file, { onPage = () => {}, isCancelled = () => false } = {}) {
        if (file.size > MAX_PDF_BYTES || file.length > MAX_PDF_BYTES) throw pdfFailure('pdfTooLarge');
        // A copy each time: pdf.js takes the bytes over, and the receipt still needs the file's own
        const read = async () => {
            const buffer = typeof file.arrayBuffer === 'function' ? await file.arrayBuffer() : file;
            return Uint8Array.from(new Uint8Array(buffer.buffer || buffer, buffer.byteOffset || 0, buffer.byteLength));
        };
        const library = await this.loadLibrary().catch(error => {
            console.error('PDF reader:', error);
            throw pdfFailure('pdfLibrary');
        });
        const options = { read, onPage, isCancelled };
        this.messages = [];
        const stopListening = listenToPdfLibrary(message => this.messages.push(message));
        try {
            this.inFile = null;
            this.file = null;
            this.lateFonts = null;
            let [bytes, added] = [null, null];
            for (;;) {
                const { lateFonts } = this;
                const document = await this.readFile(library, bytes ? bytes.slice() : await read(), added, options);
                if (document !== undefined) return document;
                if (this.lateFonts !== lateFonts) continue;
                // A page is missing from the page tree, and pdf.js finds none after it: fill its place
                const repaired = (await PdfFile.read(await read())).withPagesFilled();
                [bytes, added] = repaired ? [repaired.bytes, repaired.added] : [null, new Set()];
            }
        } finally {
            this.file = null;
            stopListening();
        }
    }

    /**
     * Read the whole file, see parse
     * @param {Uint8Array} bytes - What to read
     * @param {?Set<number>} added - The object numbers of the empty pages put where the file misses
     *   some; null if it wasn't looked for such places yet
     * @returns {Promise<Object|null|undefined>} undefined if it should be, before going on, or if the
     *   pages have to be read again with what the last of them told of the fonts (see lateFonts)
     */
    async readFile(library, bytes, added, { read, onPage, isCancelled }) {
        this.findings = new Map();
        this.unseenWords = new UnseenWords(); // Those no finding may quote
        this.isTex = false;
        this.codePages = new Set();
        this.reportedStrokes = new Set();
        this.pictureBytes = 0;
        this.frame = null; // The last frame around a page: see tablesOf
        this.openBox = null; // The last box a page's end cut: see tablesOf
        this.tableAtEnd = null; // The last table of the page before: see tablesOf
        this.columns = null; // Those of the last page set in columns: see splitColumns
        this.rowsOver = null; // The table of rows the last page ended with: see restOfRows
        this.messages.length = 0;
        const signed = this.hasSignature(bytes);
        const task = library.getDocument(pdfOpenOptions(bytes));
        try {
            const pdf = await this.open(task, library);
            const declared = this.messages.map(message => WRONG_PAGE_COUNT.exec(message)).filter(Boolean).map(match => Number(match[1]))[0] || 0;
            if (declared > 0 && !added) return undefined;
            const layers = await pdf.getOptionalContentConfig().catch(() => null);
            const attachments = await pdf.getAttachments().catch(() => null);
            for (const [, { filename }] of attachments instanceof Map ? attachments : Object.entries(attachments || {})) {
                this.addFinding('pdfAttachments', filename || '');
            }
            // A form that only Adobe Reader builds from its own data: the pages just say to wait
            const { info = {} } = await pdf.getMetadata().catch(() => ({})) || {};
            if (info.IsXFAPresent && !info.IsAcroFormPresent) this.addFinding('pdfXfaForm');
            const fonts = new Map();
            const pages = [];
            for (let number = 1; number <= pdf.numPages; number++) {
                if (isCancelled()) return null;
                onPage(number, pdf.numPages);
                // Let the browser paint and take clicks between pages
                await new Promise(resolve => setTimeout(resolve, 0));
                this.messages.length = 0;
                const source = await pdf.getPage(number).catch(error => {
                    console.error(`PDF page ${number}:`, error);
                    return null;
                });
                if (!source && !added) return undefined;
                const isLost = !source || Boolean(added && source.ref && added.has(source.ref.num));
                pages.push(isLost ? this.lostPage(number) : await this.readPage(library, source, number, fonts, layers, read));
            }
            if (isCancelled()) return null;
            // A font of whose letters the first pages had too few to tell that nothing identifies them
            if (!this.lateFonts && [...fonts.values()].some(font => font.isLate)) {
                this.lateFonts = new Map([...fonts.values()].map(({ key, id, codes, isUnnamed, cut, repaired }) => [sameFontKey({ key, id }), { codes, isUnnamed, cut, repaired }]));
                return undefined;
            }
            // Pages the file counts after one that is missing, which pdf.js doesn't look for
            if (pages.length > 0 && pages[pages.length - 1].lost) {
                for (let number = pages.length + 1; number <= Math.min(declared, MAX_LOST_PAGES); number++) pages.push(this.lostPage(number));
            } else {
                // A page tree that counts too few: pdf.js, like other viewers, stops at its number
                const { pageCount } = await this.lookInFile(read);
                for (let i = pdf.numPages; i < pageCount; i++) this.addFinding('pdfUncountedPages');
            }
            if (pages.every(page => page.lost)) throw pdfFailure(pages.some(page => page.tooLarge) ? 'pdfTooLarge' : 'pdfCorrupt');
            return await this.buildDocument(pages, signed, isCancelled);
        } finally {
            await task.destroy();
        }
    }

    async open(task, library) {
        try {
            return await task.promise;
        } catch (error) {
            if (error instanceof library.PasswordException || (error && error.name === 'PasswordException')) throw pdfFailure('pdfEncrypted');
            // By a certificate, or a company's own system: no password opens it here
            if (error && /encryption (?:method|algorithm)/.test(error.message)) throw pdfFailure('pdfProtected');
            if (error && ['InvalidPDFException', 'FormatError', 'UnknownErrorException', 'XRefParseException'].includes(error.name)) {
                throw pdfFailure('pdfCorrupt');
            }
            throw error;
        }
    }

    /** Whether the file is digitally signed: a signature covers the bytes its /ByteRange names */
    hasSignature(bytes) {
        const pattern = Array.from('/ByteRange', char => char.charCodeAt(0));
        for (let at = bytes.indexOf(pattern[0]); at >= 0; at = bytes.indexOf(pattern[0], at + 1)) {
            if (pattern.every((code, i) => bytes[at + i] === code)) return true;
        }
        return false;
    }

    /**
     * Record one occurrence of something the conversion dropped, changed or guessed
     * @param {string} code - A PDF_FINDING_CODES value
     * @param {string} [example] - A piece of the document's text, or a name
     * @param {?number} [page] - The page it is on, from 1
     */
    addFinding(code, example = '', page = null) {
        if (!this.findings.has(code)) this.findings.set(code, { code, count: 0, examples: [], occurrences: [] });
        const finding = this.findings.get(code);
        const text = pdfExample(example);
        finding.count++;
        if (text && finding.examples.length < MAX_FINDING_EXAMPLES && !finding.examples.includes(text)) finding.examples.push(text);
        const location = page === null ? { kind: 'document' } : { kind: 'page', page };
        if (finding.occurrences.length < MAX_FINDING_OCCURRENCES &&
            !finding.occurrences.some(entry => entry.example === text && entry.location.page === location.page)) {
            finding.occurrences.push({ example: text, location });
        }
    }

    // ---- Reading pages -------------------------------------------------------------------------

    /** Report a page that isn't in the document, and give what stands for it: nothing */
    lostPage(number, tooLarge = false) {
        this.addFinding('pdfLostPages', '', number);
        return { number, chars: [], rules: [], fills: [], pictures: [], width: A4_POINTS[0], height: A4_POINTS[1], lost: true, tooLarge };
    }

    /**
     * Read a page (see convertPage), or report it. One that fails shouldn't lose the others, but it
     * must not go missing unnoticed either.
     * @param {Object} source - pdf.js's page
     */
    async readPage(library, source, number, fonts, layers, read) {
        try {
            return await this.convertPage(library, source, number, fonts, layers, read);
        } catch (error) {
            if (error && PDF_FAILURES[error.code]) throw error;
            // The console tells a fault of the converter's own from a damaged page
            console.error(`PDF page ${number}:`, error);
            return this.lostPage(number);
        }
    }

    /**
     * Whether pdf.js passed over some of the page it just read, as the file is damaged there. Pictures
     * the file doesn't hold are counted by themselves.
     * @param {function(): Promise<Uint8Array>} read - Reads the file
     */
    async isDamaged(page, source, read) {
        if (this.messages.some(message => PAGE_DAMAGE.test(message))) return true;
        if (this.messages.filter(message => ABSENT_OBJECT.test(message)).length > page.absent) return true;
        // It says nothing of content that isn't in the file, all of a page's or a part of it
        if (!source.ref) return false;
        return (await this.lookInFile(read)).lostContent.has(source.ref.num);
    }

    /** What the file itself says of its pages, their content and its fonts, see PdfFile: read once */
    async lookInFile(read) {
        if (!this.inFile) {
            const file = await PdfFile.read(await read());
            this.inFile = { lostContent: file.pagesWithLostContent(), fonts: file.fonts(), pageCount: file.pageCount() };
        }
        return this.inFile;
    }

    /**
     * Read a page, and draw its pictures while pdf.js still holds it
     * @returns {Promise<Object>} What readPdfPage gives, plus number, pictures, and picture for a
     *   page written as one
     */
    async convertPage(library, source, number, fonts, layers, read) {
        // Few files need it, so only for those the file is kept beside pdf.js's own copy
        const readMarks = async () => {
            if (!this.file) this.file = await PdfFile.read(await read());
            return source.ref ? this.file.markedContent(source.ref.num) : null;
        };
        const known = { inFile: (await this.lookInFile(read)).fonts, known: this.lateFonts, readMarks };
        const page = await readPdfPage(library, source, fonts, layers, known);
        page.number = number;
        page.pictures = [];
        page.isBlank = isBareSheet(page);
        // Before anything is drawn, which reads the page again and says it all again
        if (await this.isDamaged(page, source, read)) {
            if (page.isBlank) return this.lostPage(number);
            this.addFinding('pdfDamagedPages', '', number);
        }
        for (const remark of page.annotations.remarks) this.addFinding('pdfComments', remark, number);
        for (const name of page.annotations.files) this.addFinding('pdfAttachments', name, number);

        if (page.missing > 0) this.addFinding('pdfMissingText', '', number);
        for (const field of page.annotations.fields) this.addFinding('pdfFormFields', field, number);
        for (const letter of page.repaired) this.addFinding('pdfTurkishLetters', letter, number);
        this.dropTinyText(page);
        this.fixTexLetters([page]);
        this.fixCodePages([page]);
        // Before some of it becomes a header, a note or a picture's label
        this.meetWords([page.chars, ...page.turned.map(({ chars }) => chars)].flatMap(drawnWords));
        for (const text of page.repeated) this.unseenWords.read([{ text, isSeen: true }]);
        const letters = page.chars.filter(char => char.text !== ' ');
        const pageBox = { x0: 0, y0: 0, x1: page.width, y1: page.height };
        const unread = letters.some(char => char.unread) ? this.unreadLines(page) : { boxes: [], letters: 0, lines: 0 };
        const share = unread.letters / letters.length;
        // Most of its text runs at a slant no line can be read along
        const isSlanted = page.slanted > MAX_SCAN_LETTERS && page.slanted > letters.length;
        const isUnreadable = isSlanted || share > 0.95 || (share > MAX_UNREAD_SHARE && unread.lines > 3);
        const draw = (box, dpi, parts) => this.drawPicture(library, source, page, box, dpi, parts);
        const lostArea = most(mergeTouchingBoxes(page.lost, 1).map(boxArea), 0) / boxArea(pageBox);
        if (lostArea > 0.5 && letters.length === 0 && page.images.length === 0 && page.drawings.length === 0) {
            return { ...page, ...this.lostPage(number), width: page.width, height: page.height };
        }

        let kind = this.isScan(page, letters) ? 'pdfScannedPages' : (isUnreadable ? 'pdfUnreadableText' : null);
        this.meetUnseen(page.hidden.map(({ char }) => char));
        this.meetUnseen(page.unseen);
        this.takeBars(page);
        joinShading(page);
        const barcodes = kind ? [] : this.barcodes(page);
        const drawn = [...barcodes, ...unread.boxes];
        let symbols = [];
        let pictures = [];
        if (!kind) {
            // Text the picture shows isn't written again beside it
            page.chars = page.chars.filter(char => !drawn.some(({ chars }) => chars.has(char)));
            symbols = page.chars.filter(char => char.unread).map(char => textBeside(page, char));
            page.chars = page.chars.filter(char => !char.unread);
            takeCheckBoxes(page);
            takeBullets(page);
            takeThinPictures(page);
            const { kept, left, text, crossed, isDrawing } = this.picturesToKeep(page, letters.length);
            if (isDrawing) {
                kind = isDrawing;
            } else {
                pictures = kept;
                this.blackOutPictures(page, pictures);
                for (let i = 0; i < left; i++) this.addFinding('pdfDrawings', '', number);
                for (const label of text) this.addFinding('pdfFigureText', label, number);
                for (const words of crossed) this.addFinding('pdfCrossedText', words, number);
            }
        }
        if (kind) {
            const data = await draw(pageBox, this.pageDpi(page), { whole: true, isPage: true });
            if (data === undefined) return { ...this.lostPage(number, true), annotations: page.annotations };
            this.addFinding(kind, '', number);
            page.picture = { ...pageBox, data };
        } else {
            for (const words of symbols) this.addFinding('pdfSymbols', words, number);
            for (const { text } of barcodes) this.addFinding('pdfBarcodes', text, number);
            for (let i = 0; i < unread.boxes.length; i++) this.addFinding('pdfUnreadableLines', '', number);
            for (let i = 0; i < page.lost.length; i++) this.addFinding('pdfLostPictures', '', number);
            for (const text of page.repeated) this.addFinding('pdfRotatedText', text, number);
            for (const { box, dpi, rulings, whole, blocks } of pictures) {
                const data = await draw(box, dpi, { rulings, whole, blocks });
                if (data === undefined) this.addFinding('pdfLostPictures', '', number);
                else if (data !== null) page.pictures.push({ x0: box.x0, y0: box.y0, x1: box.x1, y1: box.y1, data, outlines: outlinesOf(box) });
            }
            for (const { box } of drawn) {
                const shown = intersectBoxes(box, pageBox);
                const data = await draw(shown, LINE_PICTURE_DPI, { whole: true });
                if (data === undefined) this.addFinding('pdfMissingText', '', number);
                else if (data !== null) page.pictures.push({ ...shown, data });
            }
            this.placeBars(page);
            this.placeSmallPictures(page);
        }
        // Only where they are matters from here on, not their pixels and lines
        page.images = [...page.images, ...page.lost];
        for (const name of ['images', 'drawings']) page[name] = page[name].map(({ x0, y0, x1, y1, order }) => ({ x0, y0, x1, y1, order }));
        page.shapes = [];
        page.blocks = [];
        page.layers = null;
        page.detail = null;
        page.lost = false;
        source.cleanup();
        return page;
    }

    /**
     * Take in letters a reader of the page can't see: no finding quotes the words they make (see UnseenWords)
     * @param {Array<Object>} chars - Letters in the order they are drawn in
     */
    meetUnseen(chars) {
        for (const word of drawnWords(chars)) this.unseenWords.read([{ text: word.map(char => char.text).join(''), isSeen: false }]);
    }

    /**
     * Take in letters that are written, whether or not a reader can see them
     * @param {Array<Array<Object>>} words - Each its letters
     */
    meetWords(words) {
        const isUnseen = ({ isBare, isPale, isPartlyHidden, alpha }) => Boolean(isBare || isPale || isPartlyHidden || alpha < MIN_TEXT_OPACITY);
        this.unseenWords.read(words.flatMap(chars => [...chars.map(char => ({ text: char.text, isSeen: !isUnseen(char) })), { text: ' ', isSeen: true }]));
    }

    /** Leave out text too small to be seen, such as marks a program leaves for itself, and report it */
    dropTinyText(page) {
        const tiny = page.chars.filter(char => !(char.size > MIN_TEXT_SIZE) || char.isSqueezed);
        if (tiny.length === 0) return;
        page.chars = page.chars.filter(char => char.size > MIN_TEXT_SIZE && !char.isSqueezed);
        this.meetUnseen(tiny);
        if (tiny.some(char => char.text !== ' ')) this.addFinding('pdfTinyText', '', page.number);
    }

    /**
     * The parts of lines whose letters the PDF doesn't identify, to be written as pictures: a word
     * without some of its letters would be another word. A mark that stands alone, such as a bullet
     * or an icon, isn't one.
     * @returns {{boxes: Array<{box: Object, chars: Set<Object>}>, letters: number, lines: number}}
     *   letters and lines: how many there are in them
     */
    unreadLines(page) {
        // A symbol font the PDF doesn't hold would be drawn with another font's letters
        const isUnread = char => char.unread && char.x1 > char.x0 && (char.font.embedded || !char.font.symbol);
        // Symbols nothing identifies stand beside the words, not among their letters
        const isSymbols = word => word.chars.every(char => isUnread(char) && char.font.symbol);
        const result = { boxes: [], letters: 0, lines: 0 };
        const isLetter = char => !char.unread && !char.font.symbol && /[\p{L}\p{N}]/u.test(char.text);
        const textFonts = new Set(page.chars.filter(isLetter).map(char => char.font));
        const digits = new Set(page.chars.filter(char => isLetter(char) && /\d/.test(char.text)).map(widthInFont));
        // One letter can be a word, and one digit a term ("7 gün"). Only a mark that begins its line,
        // further from the text than a space and not as wide as a digit, is taken for a bullet.
        const isWord = ([word, next], isStart) => word.chars.length === 1 && textFonts.has(word.chars[0].font) &&
            (!isStart || digits.has(widthInFont(word.chars[0])) || Boolean(next && next.gap < word.chars[0].size * 0.5));
        // Lines are put together again once these are taken out, so copies are used here
        for (const line of this.buildLines(page.chars.map(char => ({ ...char, original: char })))) {
            // A wide gap or a table's line ends the part; what is on its other side stays text
            const parts = [];
            for (const word of line.words) {
                const last = parts.length > 0 ? parts[parts.length - 1].slice(-1)[0] : null;
                const isApart = !last || word.x0 - last.x1 > line.size * 2 || isSymbols(word) !== isSymbols(last) || this.isRuledApart(page, line, last, word);
                if (isApart) parts.push([word]);
                else parts[parts.length - 1].push(word);
            }
            for (const [index, words] of parts.entries()) {
                const next = parts[index + 1];
                const isStart = words.length > 1 || Boolean(next && !this.isRuledApart(page, line, words[0], next[0]));
                const isBroken = words.some(({ chars }, i) => chars.some(isUnread) && (chars.length > 1 ||
                    (i > 0 && words[i - 1].chars.every(isUnread)) || isWord(words.slice(i), i === 0 && index === 0 && isStart)));
                if (!isBroken) continue;
                const chars = new Set(words.flatMap(word => word.chars.map(char => char.original)));
                const size = Math.max(...words.flatMap(word => word.chars.map(char => char.size)));
                const box = { x0: words[0].x0 - 1.5, x1: Math.max(...words.map(word => word.x1)) + 1.5, y0: line.y - size, y1: line.y + size * 0.28 };
                if (!words.every(isSymbols)) {
                    result.letters += chars.size;
                    result.lines++;
                }
                // The next line of the same text goes into the same picture
                const last = result.boxes[result.boxes.length - 1];
                if (last && box.y0 - last.box.y1 < size * 0.8 && Math.abs(last.box.x0 - box.x0) < size * 3 && last.line !== line.y) {
                    last.box = unionBoxes(last.box, box);
                    last.line = line.y;
                    for (const char of chars) last.chars.add(char);
                } else {
                    result.boxes.push({ box, chars, line: line.y });
                }
            }
        }
        // Copies drawn a hair apart, spaces and accents aren't in the lines' words
        for (const { box, chars } of result.boxes) {
            for (const char of page.chars) {
                const [x, y] = [(char.x0 + char.x1) / 2, char.y - char.size / 3];
                if (x > box.x0 && x < box.x1 && y > box.y0 && y < box.y1) chars.add(char);
            }
        }
        return result;
    }

    /** Whether an upright line, as a table has between its cells, stands between two words of a line */
    isRuledApart(page, line, left, right) {
        const middle = line.y - line.size * 0.3;
        return page.rules.some(rule => !rule.horizontal && rule.at > left.x1 - 1 && rule.at < right.x0 + 1 && rule.from < middle && rule.to > middle);
    }

    /**
     * Barcodes set in a font of bars, which as text would be only their number
     * @returns {Array<{box: Object, chars: Set<Object>, text: string}>}
     */
    barcodes(page) {
        const shows = new Map();
        for (const char of page.chars) {
            if (!char.font.barcode) continue;
            const key = `${char.font.id} ${Math.round(char.y)}`;
            if (!shows.has(key)) shows.set(key, []);
            shows.get(key).push(char);
        }
        return [...shows.values()].map(chars => ({
            box: {
                x0: least(chars.map(char => char.x0)) - 2, x1: most(chars.map(char => char.x1)) + 2,
                y0: chars[0].y - chars[0].size - 1, y1: chars[0].y + chars[0].size * 0.25
            },
            chars: new Set(chars),
            text: chars.map(char => char.text).join('')
        }));
    }

    /**
     * Put right the letters of TeX's fonts that say nothing of them (see CORK), once that makes Turkish
     * words. A font in which "m³" is a unit has other codes.
     * @param {Array<Object>} pages - See fixCodePages
     */
    fixTexLetters(pages) {
        const lettered = new Set(pages.flatMap(page => page.chars).filter(({ text }) => /^[A-Za-z]$/.test(text)).map(({ font }) => font));
        const letterOf = ({ font, code, text, unread, isRecoded }) => {
            if (!(font.isType3 || font.embedded) || font.composite || font.symbol || isRecoded || (code < 0x80 && code > 0x1F && code !== 0x7F)) return undefined;
            const letter = (lettered.has(font) ? CORK : TEX_SIGNS)[code];
            return letter && letter !== text && (unread || (font.codes.has(code) && font.codes.get(code).raw)) ? letter : undefined;
        };
        const words = pages.flatMap(page => drawnWords(page.chars)).filter(word => word.some(letterOf));
        if (words.length === 0) return;
        const others = new Set(words.filter(word => /^[\d.,]*[cdk]?m³|^§+\d*$/.test(word.map(({ text }) => text).join(''))).flatMap(word => word.filter(letterOf).map(({ font }) => font)));
        const own = words.filter(word => !word.some(char => letterOf(char) && others.has(char.font)));
        // One word can be chance; the fonts of a document have the same codes, so a heading goes by its text
        const known = new Set(own.map(word => word.map(char => letterOf(char) || char.text).join('')).filter(looksTurkish));
        if (known.size < (this.isTex ? 0 : 2)) return;
        this.isTex = true;
        // Fonts of dots are LaTeX's; another, as of a document bound together with one, has to show it
        // itself, or its "25°C" would be changed
        const shown = new Set(own.filter(word => looksTurkish(word.map(char => letterOf(char) || char.text).join(''))).flatMap(word => word.filter(letterOf).map(({ font }) => font)));
        for (const char of own.flat()) {
            const letter = letterOf(char);
            if (!letter || !(char.font.isType3 || shown.has(char.font))) continue;
            this.addFinding('pdfTurkishLetters', `${char.unread ? '?' : char.text} → ${letter}`);
            Object.assign(char, { text: letter, unread: false, isRecoded: true });
        }
    }

    /**
     * Put right the letters and signs of fonts whose codes are read by the wrong code page (see
     * MISREAD_CODE_PAGES), where that makes Turkish words of them, where signs stand as no letter can,
     * or where the file says nothing at all of the font's letters: programs that compress PDFs
     * (Ghostscript) leave that out, and those fonts' codes are Windows'.
     * @param {Array<Object>} pages - A page as it is read, and all of them at the end: a title page can
     *   have too few words to tell by
     */
    fixCodePages(pages) {
        const isCoded = ({ font, code }) => !font.composite && !font.symbol && code >= 0x80;
        // What a code is read as shows whether it was read as Mac Roman
        const isMac = ({ font, code }) => {
            const { text = '' } = font.codes.get(code) || {};
            return text.normalize('NFKC') === MAC_ROMAN[code - 0x80].normalize('NFKC') || (code === 0xDB && text === '\u00A4');
        };
        const chars = pages.flatMap(page => page.chars.filter(char => isCoded(char) && !char.isRecoded && isMac(char)));
        if (chars.length === 0) return;
        const words = pages.flatMap(page => drawnWords(page.chars));
        for (const font of new Set(chars.map(char => char.font))) {
            const own = new Set(chars.filter(char => char.font === font));
            if (font.codePage === undefined) font.codePage = this.codePageOf(font, own, words);
            if (font.codePage === undefined) continue;
            for (const char of own) {
                const letter = MISREAD_CODE_PAGES[font.codePage](char.code);
                char.isRecoded = true;
                if (!letter || letter === '\0') continue;
                const read = char.unread ? '?' : char.text;
                char.text = letter === '\u00A0' ? ' ' : letter === '\u00AD' ? '-' : letter;
                char.unread = false;
                if (char.text !== read && char.text !== ' ') this.addFinding('pdfTurkishLetters', `${read} → ${char.text}`);
            }
        }
    }

    /**
     * Which of the MISREAD_CODE_PAGES a font needs, or undefined if none, or if there is too little to tell
     * @param {Set<Object>} own - The font's letters that one of them can change
     */
    codePageOf(font, own, words) {
        const repairs = MISREAD_CODE_PAGES.map((letterAt, i) => {
            const letterOf = char => (own.has(char) ? letterAt(char.code) : undefined);
            const changed = words.filter(word => word.some(letterOf)).map(word => word.map(char => letterOf(char) || char.text).join(''));
            return { i, count: changed.length, known: new Set(changed.filter(looksTurkish)).size };
        });
        const best = repairs.reduce((a, b) => (b.known > a.known ? b : a));
        // A heading of a word or two goes by what the text around it showed
        if (best.known >= (this.codePages.has(best.i) ? 1 : 2) && best.known >= best.count * 0.1) {
            this.codePages.add(best.i);
            return best.i;
        }
        const read = words.filter(word => word.some(char => own.has(char))).map(word => word.map(char => char.text).join(''));
        const signs = MISREAD_SIGNS.filter(sign => read.some(word => sign.test(word))).length;
        if (!font.isUndeclared && signs < (this.codePages.has(1) ? 1 : 2)) return undefined;
        // Words that are right as they are read
        if (signs === 0 && read.some(looksTurkish)) return undefined;
        // A Macintosh's own letters give signs inside words as Windows' codes: "Müdür" is "MŸdŸr"
        const wrong = letterOf => words.filter(word => word.some(char => own.has(char)) && MISPLACED_SIGN.test(word.map(letterOf).join(''))).length;
        const asWindows = char => (own.has(char) && MISREAD_CODE_PAGES[1](char.code)) || char.text;
        return wrong(asWindows) > wrong(char => char.text) ? undefined : 1;
    }

    /**
     * Whether a page is a scan: a picture fills it, and it has next to no text of its own. What is
     * printed over a scan later (a registry stamp, a verification line, a form's values) can be
     * longer than that, but the picture then still shows writing where that text isn't. One that
     * doesn't is a letterhead or a background.
     */
    isScan(page, letters) {
        const box = joinPictures(page).sort((a, b) => boxArea(b) - boxArea(a))[0];
        if (!box || boxArea(box) <= page.width * page.height * 0.5) return letters.length === 0 && page.invisible > 0;
        if (letters.length <= MAX_SCAN_LETTERS || page.invisible > letters.length) return true;
        const outside = letters.length - lettersInBox(page, box).length;
        if (outside <= MAX_SCAN_LETTERS && this.holdsWriting(page, box)) return true;
        // With nothing typed on the sheet but a line at its edge, as an e-signature leaves, any mark on it
        // counts: a signature, a few words in pencil
        const isAtEdge = letters.every(({ y }) => y < page.height * 0.12 || y > page.height * 0.9);
        return isAtEdge && rowsOf(letters) <= 2 && boxArea(box) > page.width * page.height * 0.9 && this.detailOf(page, box).faint >= MIN_MARK_DETAIL;
    }

    /**
     * Whether a large picture under text is a page of writing, not a letterhead or a background. Faint
     * writing counts too where only a few lines stand on it, but there has to be more of it: a pale
     * emblem has some edges as well.
     */
    holdsWriting(page, box) {
        const known = this.detailOf(page, box);
        return known.dark >= MIN_SCAN_DETAIL || (known.faint >= MIN_FAINT_DETAIL && rowsOf(lettersInBox(page, box)) < MIN_BODY_ROWS);
    }

    /** See ownDetail: asked twice of most pages, and slow to find out */
    detailOf(page, box) {
        if (!page.detail || page.detail.of !== box.parts[0]) page.detail = { of: box.parts[0], ...ownDetail(page, box.parts, box) };
        return page.detail;
    }

    /**
     * The resolution to draw a whole page at: for the size it is shown at. A photo whose page is measured
     * in its pixels is much larger than paper, and gets no more pixels than it has.
     */
    pageDpi(page) {
        const paper = page.width > page.height ? [A4_POINTS[1], A4_POINTS[0]] : A4_POINTS;
        const shown = Math.min(1, (paper[0] - 2 * MIN_PDF_MARGIN) / page.width, (paper[1] - 2 * MIN_PDF_MARGIN) / page.height);
        const isPicture = page.images.length > 0 && page.chars.length + page.drawings.length + page.fills.length + page.rules.length === 0;
        // A4 itself is a little larger than what fits inside its margins
        const dpi = PAGE_PICTURE_DPI * (shown > 0.9 ? 1 : shown);
        return isPicture && shown < 0.9 ? Math.min(dpi, most(page.images.map(image => image.dpi))) : dpi;
    }

    /**
     * A picture's data, counted against the most a document may hold
     * @param {{whole: boolean, rulings: boolean, isPage: boolean}} parts - Whether to draw everything
     *   in the box, or its straight lines and rectangles along with its pictures and curves; and
     *   whether it is a whole page
     * @returns {Promise<?string|undefined>} null if nothing shows there, undefined if it can't be drawn
     */
    async drawPicture(library, source, page, box, dpi, { whole = false, rulings = false, isPage = false, blocks = [] }) {
        const inches = Math.max(boxWidth(box), boxHeight(box)) / 72;
        const canvasLimit = Math.min(MAX_CANVAS_SIDE / inches, Math.sqrt(MAX_CANVAS_AREA / boxArea(box)) * 72);
        const limited = Math.min(dpi, canvasLimit, isPage ? Infinity : PICTURE_MAX_PIXELS / inches);
        const written = whole || rulings ? new Set() : this.writtenPaths(page, box);
        let data;
        for (let tries = 0; data === undefined; tries++) {
            if (tries === MAX_DRAWING_TRIES) return undefined;
            try {
                data = await this.renderRegion(library, source, {
                    box: { x0: box.x0, y0: box.y0, x1: box.x1, y1: box.y1 }, dpi: limited / 2 ** tries, whole, rulings, isPage, written, blocks, layers: page.layers,
                    rotation: page.rotation, skew: isPage ? 0 : page.skew, icons: page.annotations.icons, pens: page.annotations.pens, unprinted: page.annotations.unprinted
                });
            } catch (error) {
                // A browser short of memory can still draw it smaller
                console.error(`PDF page ${page.number}, drawing:`, error);
            }
        }
        if (data === null) return null;
        this.pictureBytes += data.length;
        if (this.pictureBytes > MAX_PDF_PICTURE_BYTES) throw pdfFailure('pdfTooLarge');
        return data;
    }

    /**
     * The lines through a picture's place that aren't its own: a table's borders, and those that go
     * on past it. Areas are never left out: one can lie behind the picture, or cover part of it. Nor
     * are lines side by side without a gap: they were drawn to hide what is under them.
     * @returns {Set<string>} See PdfPageInterpreter.pathKey
     */
    writtenPaths(page, box) {
        const areas = new Set(page.fills.map(fill => fill.path));
        const own = growBox(box, 3);
        const inTables = new Set(this.tablesOf(page).flatMap(rulesOfTable));
        const isCrossing = rule => boxesTouch(ruleBox(rule), box);
        const hiding = new Set();
        for (const isAcross of [true, false]) {
            const sorted = page.rules.filter(rule => rule.horizontal === isAcross && isCrossing(rule)).sort((a, b) => a.at - b.at);
            sorted.forEach((rule, i) => {
                const next = sorted[i + 1];
                if (next && next.at - rule.at > 0.1 && next.at - rule.at <= (rule.thickness + next.thickness) / 2 + 0.2) hiding.add(rule).add(next);
            });
        }
        return new Set(page.rules.filter(rule => {
            if (hiding.has(rule)) return false;
            const { x0, y0, x1, y1 } = ruleBox(rule);
            if (areas.has(rule.path) || rule.thickness > 3 || !boxesTouch({ x0, y0, x1, y1 }, own)) return false;
            return inTables.has(rule) || x0 < own.x0 || x1 > own.x1 || y0 < own.y0 || y1 > own.y1;
        }).flatMap(rule => rule.paths || [rule.path]));
    }

    /**
     * The pictures and drawings of a page with text that are worth keeping, strips and strokes
     * joined into one. A drawing around or behind text (a rounded frame, a background) is left out:
     * the text is written on its own, and a picture of an empty frame would only push it aside.
     * A chart or a stamp is kept with the labels in it, which are taken out of the text.
     * @param {number} letterCount - How many letters the page has, those only a picture will show included
     * @returns {{kept: Array<Object>, left: number, text: Array<string>, crossed: Array<string>, isDrawing: ?string}} kept:
     *   { box, dpi, rulings, whole }, see drawPicture; left: how many were left out; text: the labels
     *   that are in a picture; crossed: see takeCrossings; isDrawing: for a page that is one drawing, or
     *   text drawn as shapes, the note it is written as a picture with
     */
    picturesToKeep(page, letterCount) {
        const result = { kept: [], left: 0, text: [], crossed: [], isDrawing: null };
        const pageArea = page.width * page.height;
        const keep = (box, dpi, rulings) => result.kept.push({ box, dpi, rulings, whole: false });
        const keepWhole = box => {
            const labels = lettersInBox(page, box);
            result.kept.push({ box: intersectBoxes(box, { x0: 0, y0: 0, x1: page.width, y1: page.height }), dpi: 220, rulings: true, whole: true });
            if (labels.length > 0) result.text.push(textPieces(labels).map(piece => piece.chars.map(char => char.text).join('')).join(' '));
            const gone = new Set(labels);
            page.chars = page.chars.filter(char => !gone.has(char));
        };

        for (const box of joinPictures(page)) {
            if (Math.min(boxWidth(box), boxHeight(box)) < MIN_PICTURE_SIDE) continue;
            const isBackground = boxArea(box) > pageArea * 0.4 && lettersInBox(page, box).length > MAX_SCAN_LETTERS &&
                !this.holdsWriting(page, box);
            if (isBackground || isBehindText(page, box)) result.left++;
            else keep(box, Math.min(PICTURE_MAX_DPI, Math.max(PICTURE_MIN_DPI, box.dpi)), false);
        }

        const codes = findCodes(page);
        const coded = new Set(codes.flatMap(code => code.parts.map(part => part.rule || part)));
        page.fills = page.fills.filter(fill => !coded.has(fill));
        page.rules = page.rules.filter(rule => !coded.has(rule));
        for (const code of codes) keep(growBox(code, 0.5), 220, true);
        // Only now: the squares of a code stand in rows like the pieces of a dashed line
        Object.assign(page, joinDashes(page));
        takeBullets(page);

        for (const { box, isLabelled } of this.barCharts(page)) {
            if (isLabelled) keepWhole(growChart(page, box));
            else if (lettersInBox(page, box).length > 0) result.left++;
            else keep(box, 220, true);
        }

        // A drawing's own straight lines and rectangles stay within it. Any that go on past it are a
        // table's borders or an underline, which the document writes itself.
        const ownsRulings = box => {
            const own = growBox(box, 3);
            return [...page.fills, ...page.rules.map(ruleBox)].every(rule => !boxesTouch(rule, box) ||
                (rule.x0 >= own.x0 && rule.x1 <= own.x1 && rule.y0 >= own.y0 && rule.y1 <= own.y1));
        };
        const isInPicture = box => result.kept.some(({ box: picture }) => boxArea(intersectBoxes(picture, box)) > boxArea(box) * 0.8);
        // Frames around text are set aside, so what else is in them isn't taken for part of them
        const crossings = takeCrossings(page, page.drawings);
        page.drawings = crossings.left;
        result.crossed = crossings.texts;
        const frames = page.drawings.filter(drawing => drawing.y1 - drawing.y0 > 12 && isFrame(drawing) && lettersInBox(page, drawing).length > 0);
        const loose = [...page.drawings.filter(drawing => !frames.includes(drawing) && !page.bars.has(drawing.order)), ...this.looseAreas(page, result)];
        const words = mergeTouchingBoxes(loose, 3).filter(box => !isInPicture(box) && !(isStrip(box) && box.parts.length > 8));
        const isLarge = box => Math.min(boxWidth(box), boxHeight(box)) >= MIN_PICTURE_SIDE && Math.max(boxWidth(box), boxHeight(box)) >= 10;
        const drawings = words.filter(isLarge);
        result.left += frames.length;

        if (letterCount <= MAX_SCAN_LETTERS) {
            const sketch = this.sketchedTable(page, drawings);
            const area = most([...drawings, ...sketch].map(boxArea), 0);
            if (area > pageArea * 0.5) return { ...result, isDrawing: 'pdfScannedPages' };
            if (drawings.length > MAX_SEPARATE_DRAWINGS) return { ...result, isDrawing: 'pdfUnreadableText' };
        }
        // Letters drawn as shapes: a "7" by itself is as small as a speck, and yet no one's to leave out
        const lines = joinDrawnLetters(page, words).filter(box => !tickTypedBox(page, box));
        const kept = lines.filter(isLarge);
        const beside = kept.filter(box => boxHeight(box) <= MAX_DRAWN_LETTER);
        for (const box of lines) {
            if (isLarge(box)) continue;
            if (lettersInBox(page, box).length > 0) {
                // A mark over a letter chooses it or takes it out
                if (drawnMark(box) && box.parts.every(part => part.strokes)) kept.push(box);
                continue;
            }
            if (!isDrawnLetter(box)) {
                // An answer in a form can be a cross of two strokes. Two that make no mark are the arrow of
                // a list to choose from.
                const isOther = box.parts.some(({ curved }) => curved) || sum(box.parts.map(({ outline }) => outline.length - 1)) > 2;
                const mark = isFormMark(page, box, lines) ? drawnMark(box) || isOther : false;
                if (mark === true) {
                    kept.push(box);
                } else if (mark) {
                    writeMark(page, box, mark);
                } else if (box.parts.some(part => part.strokes && part.points.length > 0) && Math.min(boxWidth(box), boxHeight(box)) >= MIN_PICTURE_SIDE) {
                    result.left++;
                }
                continue;
            }
            if (lineUnder(page, box) !== null || beside.some(other => isOnLineOf(box, other))) kept.push(box);
            // (A plain bar by itself is more likely a part of a form's boxes)
            else if (box.parts.some(part => part.points.length > 0)) result.left++;
        }
        const tables = kept.length > 0 ? this.tablesOf(page) : [];
        for (const box of joinDrawings(page, kept)) {
            const inside = lettersInBox(page, box);
            const kind = inside.length > 0 && !box.parts[0].parts ? kindOfDrawing(page, box, inside) : 'ink';
            const chart = hasAxes(page, box, tables) ? growChart(page, box) : null;
            if (chart && areLabels(page, chart, lettersInBox(page, chart))) keepWhole(chart);
            else if (kind === 'behind') result.left++;
            else if (kind === 'figure') keepWhole(growBox(box, 1));
            else keep(box, 220, ownsRulings(box));
        }
        // A band across the page with a logo on it is kept as one picture, which shows the logo too
        result.kept = result.kept.filter(({ box }) => !result.kept.some(other => boxArea(other.box) > boxArea(box) * 1.1 &&
            boxArea(intersectBoxes(other.box, box)) > boxArea(box) * 0.95));
        return result;
    }

    /**
     * The filled areas of a page that no table, chart or highlight accounts for: parts of a logo or
     * an emblem. Bands across the page, and strips down it, are decoration.
     * @param {{left: number}} result - Counts those left out
     * @returns {Array<Object>}
     */
    looseAreas(page, result) {
        // One painted over a part of some letters can't be written with them
        const crossed = page.fills.filter(fill => !fill.isClear && brightness(fill.color) < DARK_FILL && !this.isBar(page, fill) &&
            lettersInBox(page, fill).some(char => char.painted < fill.order && !char.isMark));
        result.left += crossed.length;
        const dark = [...page.fills.filter(fill => !fill.isClear && brightness(fill.color) < DARK_FILL), ...page.backdrops]
            .filter(area => lettersInBox(page, area).length === 0);
        if (dark.length === 0) return [];
        const tables = this.tablesOf(page);
        const ruling = new Set(tables.flatMap(rulesOfTable));
        const loose = dark.filter(area => {
            const [width, height] = [boxWidth(area), boxHeight(area)];
            if (page.bars.has(area.order) || ruling.has(area) || isCellShading(tables, area) || this.isBar(page, area)) return false;
            if (result.kept.some(({ box }) => boxArea(intersectBoxes(box, area)) > boxArea(area) * 0.8)) return false;
            const holdsPicture = result.kept.some(({ box }) => boxArea(intersectBoxes(box, area)) > boxArea(box) * 0.8);
            if (((width > page.width * 0.55 && height < 60) && !holdsPicture) || (height > 200 && width < 15) || width * height > page.width * page.height * 0.5) {
                if (width > 20 && height > 8) result.left++;
                return false;
            }
            return true;
        });
        const colorOf = parts => (parts && parts.every(({ color }) => color === parts[0].color) ? parts[0].color || null : null);
        // The blocks of one logo stand a little apart
        const logos = mergeTouchingBoxes(loose, 6).flatMap(box => (lettersInBox(page, box).length > 0 ? box.parts : [box]));
        return logos.filter(area => !isStrip(area)).map(area => ({ ...area, points: [], outline: [[area.x0, area.y0], [area.x1, area.y0], [area.x1, area.y1], [area.x0, area.y1]],
            curved: false, closed: true, fills: true, strokes: false, color: area.color || colorOf(area.parts) }));
    }

    /**
     * Grids crossed by a drawing's slanted lines, with next to no text in their squares: a plan of
     * rooms or land, not a table
     */
    sketchedTable(page, drawings) {
        return this.tablesOf(page).filter(table => {
            const cells = (table.xs.length - 1) * (table.ys.length - 1);
            const own = drawings.filter(box => boxesTouch(box, table));
            const strokes = own.flatMap(box => box.parts).filter(part => part.strokes && !part.curved);
            return strokes.length >= 5 && rowsOf(lettersInBox(page, table)) <= cells * 0.3 &&
                sum(own.map(box => boxArea(intersectBoxes(box, table)))) > boxArea(table) * 0.15;
        });
    }

    /**
     * Charts drawn as plain rectangles, which would otherwise pass for shading: three bars or more
     * that stand on one line, or start from one, and differ in length
     * @returns {Array<{box: Object, isLabelled: boolean}>} Each one's box, with the axis lines that
     *   touch it, and whether what is written in it or on its bars is its labels
     */
    barCharts(page) {
        const bars = page.fills.filter(fill => Math.min(boxWidth(fill), boxHeight(fill)) >= 3 && lettersInBox(page, fill).length === 0);
        const charts = [];
        for (const [base, length] of [[bar => bar.y1, boxHeight], [bar => bar.x0, boxWidth]]) {
            for (const position of clusterPositions(bars.map(base), 1)) {
                let group = bars.filter(bar => Math.abs(base(bar) - position) <= 1);
                // Names blacked out in a list of parties start at one place and differ in length too: without
                // an axis there, bars as high as the words beside them are written in their lines
                const hasAxis = () => page.rules.some(rule => !rule.horizontal && Math.abs(rule.at - position) <= 3 &&
                    rule.from <= least(group.map(bar => bar.y1)) && rule.to >= most(group.map(bar => bar.y0)));
                if (length === boxWidth && group.length > 2 && !hasAxis()) group = group.filter(bar => !this.isBar(page, bar));
                if (group.length < 3 || new Set(group.map(bar => Math.round(length(bar) / 2))).size < 3) continue;
                const box = group.reduce(unionBoxes);
                const isAxis = rule => boxesTouch(rule, chart, 3) &&
                    Math.max(boxWidth(rule), boxHeight(rule)) < Math.max(boxWidth(box), boxHeight(box)) * 2;
                let chart = box;
                // Twice: an axis can stand clear of the bars and touch only the other axis
                for (let pass = 0; pass < 2; pass++) chart = [chart, ...page.rules.map(ruleBox).filter(isAxis)].reduce(unionBoxes);
                if (Math.min(boxWidth(chart), boxHeight(chart)) < 10 || charts.some(other => boxesTouch(other.box, chart, 0))) continue;
                const letters = lettersInBox(page, chart);
                const isLabelled = letters.length > 0 && group.every(bar => brightness(bar.color) < DARK_FILL) && length === boxHeight &&
                    areLabels(page, chart, letters) && textPieces(letters).every(piece => piece.chars.length <= 12);
                // With room for half the width of the axes
                charts.push({ isLabelled, box: intersectBoxes({ x0: 0, y0: 0, x1: page.width, y1: page.height }, growBox(chart, 1)) });
            }
        }
        return charts;
    }

    /**
     * Find the dark areas that do nothing but black out text, by their order: page.bars. They are
     * written as blocks, so their outlines aren't a table's lines, nor they a drawing.
     */
    takeBars(page) {
        const covered = new Map();
        for (const { char, cover } of page.hidden) {
            if (cover.color === null || brightness(cover.color) > DARK_FILL || Math.abs(char.angle) > 2) continue;
            if (!covered.has(cover)) covered.set(cover, { area: 0, rows: new Map() });
            const own = covered.get(cover);
            own.area += (char.x1 - char.x0) * char.size;
            own.rows.set(Math.round(char.y / 3), char.size * 1.8);
        }
        // Full of text, or of lines of it, however short: one over the rows of a table
        const isFull = (cover, { area, rows }) => area > boxArea(cover) * 0.25 || sum([...rows.values()]) > boxHeight(cover) * 0.6;
        const bars = [...covered].filter(own => isFull(...own)).map(([cover]) => cover);
        // Outlined in the same step, or in the one right after
        const isOutlineOf = (rule, bar) => rule.order >= bar.order && rule.order <= bar.order + 6 && isWithin(ruleBox(rule), growBox(bar, 2));
        // Nothing is left under a bar where the text was taken out of the file. Outlined in its own
        // color, it would look like a table's cell, but it stands in a line of text, away from all lines.
        for (const fill of page.rules.length > 0 ? page.fills : []) {
            if (fill.isClear || brightness(fill.color) > DARK_BAR || bars.includes(fill) || boxWidth(fill) < boxHeight(fill) * 1.2) continue;
            const near = page.rules.filter(rule => boxesTouch(ruleBox(rule), growBox(fill, 2)));
            const isOwn = near.length > 3 && near.every(rule => rule.color === fill.color && isOutlineOf(rule, fill));
            if (!isOwn) continue;
            // (Its own label, or that of the bar next to it, isn't the line's text)
            const beside = { ...page, chars: page.chars.filter(char => !page.fills.some(other => other.color === fill.color && isInBox(other, (char.x0 + char.x1) / 2, char.y - char.size / 3))) };
            // (A label as large as the text, with no words before it on the line, is a dark heading's)
            const label = lettersInBox(page, fill);
            const word = label.length > 0 && this.letterBeside(beside, fill);
            if (word && most(label.map(char => char.size)) > word.size * 0.85 &&
                !beside.chars.some(char => char.text !== ' ' && Math.abs(char.y - word.y) < 1 && char.x1 <= fill.x0 + 1)) continue;
            if (this.isBar(beside, fill) && !page.fills.some(other => other !== fill && other.color !== fill.color && boxesTouch(other, fill, 1))) bars.push(fill);
        }
        page.bars = new Set(bars.map(({ order }) => order));
        const isOutline = rule => bars.some(bar => isOutlineOf(rule, bar));
        if (bars.length > 0) page.rules = page.rules.filter(rule => !isOutline(rule));
    }

    /**
     * Give the pictures kept the solid blocks typed over them (█), which black out what they show: a
     * picture is drawn without the page's text. In a line of other text they are written there too.
     */
    blackOutPictures(page, pictures) {
        for (const picture of pictures) {
            if (picture.whole || page.blocks.length === 0) continue;
            const under = [...page.images, ...page.drawings, ...page.fills].filter(item => boxesTouch(item, picture.box));
            picture.blocks = page.blocks.filter(({ box, char }) => boxesTouch(box, picture.box) && under.some(item => item.order < char.painted && boxesTouch(item, box)));
            const over = new Set(picture.blocks.map(({ char }) => char));
            const gone = new Set();
            for (const char of over) {
                if (!isInBox(picture.box, ...letterPoint(char))) continue;
                const row = [...over].filter(other => Math.abs(other.y - char.y) < char.size * 0.3);
                const [from, to] = [least(row.map(({ x0 }) => x0)), most(row.map(({ x1 }) => x1))];
                const isInLine = page.chars.some(other => !over.has(other) && other.text !== ' ' && Math.abs(other.y - char.y) < char.size * 0.3 &&
                    Math.max(other.x0 - to, from - other.x1) < char.size * 2);
                if (!isInLine) gone.add(char);
            }
            page.chars = page.chars.filter(char => !gone.has(char));
            page.turned = page.turned.filter(({ chars }) => !chars.every(char => gone.has(char) || char.text === ' '));
        }
    }

    /** Whether a dark area is a bar in a line of text, as names are blacked out: as high as the line */
    isBar(page, area) {
        if (area.color === null || area.color === undefined || brightness(area.color) > DARK_BAR) return false;
        const char = this.letterBeside(page, area);
        return Boolean(char) && area.y0 < char.y - char.size * 0.35 && area.y1 > char.y - char.size * 0.2 && boxHeight(area) > char.size * 0.5 && boxHeight(area) < char.size * 2 && boxWidth(area) > char.size * 0.8;
    }

    /** The letter nearest to an area among those on a line that runs through its middle */
    letterBeside(page, area) {
        const middle = (area.y0 + area.y1) / 2;
        let best = null;
        for (const char of page.chars) {
            if (char.text === ' ' || char.isMark || middle < char.y - char.size * 0.95 || middle > char.y + char.size * 0.25) continue;
            const distance = Math.max(0, char.x0 - area.x1, area.x0 - char.x1);
            if (!best || distance < best.distance) best = { char, distance };
        }
        return best && best.char;
    }

    /**
     * Write the bars that black out words as blocks as wide, and report the text that something
     * painted over it hides. That text itself is written nowhere.
     */
    placeBars(page) {
        const bars = [];
        const place = (area, color, { y, size, font }) => {
            const box = { x0: area.x0, x1: area.x1, y0: y - size, y1: y };
            // What was written on the bar afterwards shows in its place
            if (lettersInBox(page, box).length > 0 || bars.some(bar => Math.abs(bar.y - y) < size * 0.5 && bar.x0 < box.x1 && bar.x1 > box.x0)) return;
            // A block is about 0.7 of the letter size wide
            bars.push(markLetter(page, { text: '█'.repeat(Math.max(1, Math.round(boxWidth(box) / (size * 0.7)))), x0: area.x0, x1: area.x1, y, size, color, solid: color, font }));
        };
        const rows = new Map();
        const numbers = new Map();
        for (const { char, cover } of page.hidden) {
            if (Math.abs(char.angle) > 2 || cover.color === null || cover.glyph || brightness(cover.color) > DARK_FILL) continue;
            if (!numbers.has(cover)) numbers.set(cover, numbers.size);
            const key = `${numbers.get(cover)} ${Math.round(char.y)}`;
            if (!rows.has(key)) rows.set(key, { cover, chars: [] });
            rows.get(key).chars.push(char);
        }
        for (const { cover, chars } of rows.values()) {
            const own = { x0: least(chars.map(char => char.x0)), x1: most(chars.map(char => char.x1)) };
            const isPlain = !cover.contains && cover.y1 - cover.y0 < chars[0].size * 2.5;
            place(isPlain ? cover : own, cover.color, chars[0]);
        }
        if (page.fills.length > 0) {
            const tables = this.tablesOf(page);
            // Part of a larger area that has text on it. (A bar right under one with a label on it stands
            // between words of its own line.)
            const isPart = fill => {
                if (!page.fills.some(other => other !== fill && other.color === fill.color && boxesTouch(other, fill, 0.7) && lettersInBox(page, other).length > 0)) return false;
                const char = this.letterBeside(page, fill);
                return !char || Math.max(char.x0 - fill.x1, fill.x0 - char.x1) > char.size * 0.75 || page.fills.some(other => other.color === fill.color && isWithin({ x0: char.x0, x1: char.x1, y0: char.y - char.size / 3, y1: char.y - char.size / 3 }, other));
            };
            for (const fill of page.fills) {
                // A short label written on a bar has the rest of the bar beside it
                const label = page.bars.has(fill.order) ? lettersInBox(page, fill).filter(char => char.text !== ' ') : [];
                if (label.length > 0 && label.every(char => char.order === undefined || brightness(char.solid || '#000000') > 200)) {
                    const beside = this.letterBeside({ ...page, chars: page.chars.filter(char => !label.includes(char) && char.size >= label[0].size) }, fill);
                    const sides = [{ ...fill, x1: least(label.map(char => char.x0)) }, { ...fill, x0: most(label.map(char => char.x1)) }];
                    for (const side of beside ? sides : []) if (boxWidth(side) > beside.size * 0.5) place(side, fill.color, beside);
                    continue;
                }
                // (One over less of a cell than colors it would show nowhere if it weren't written)
                if (fill.isClear || fill.isCell || isPart(fill) || !this.isBar(page, fill) || lettersInBox(page, fill).length > 0 || isCellShading(tables, fill, SHADED_SHARE) ||
                    page.pictures.some(picture => boxArea(intersectBoxes(picture, fill)) > boxArea(fill) * 0.5)) continue;
                place(fill, fill.color, this.letterBeside(page, fill));
            }
        }
        page.chars = page.chars.concat(bars);
        // Once a page: how much is hidden is no one's business either
        if (page.hidden.length + page.masked > 0) this.addFinding('pdfCoveredText', '', page.number);
        for (let i = 0; i < page.cut; i++) this.addFinding('pdfCutText', '', page.number);
        page.hidden = [];
    }

    /** Put pictures no higher than a line of text into the line they stand on: an icon, a bullet */
    placeSmallPictures(page) {
        page.pictures = page.pictures.filter(picture => {
            const beside = this.letterBeside(page, picture);
            if (!beside || boxHeight(picture) > beside.size * 1.7 || boxWidth(picture) > beside.size * 12) return true;
            page.chars.push(markLetter(page, { text: '\uFFFC', picture, x0: picture.x0, x1: picture.x1, y: beside.y, size: beside.size, font: beside.font }));
            return false;
        });
    }

    /**
     * Take page numbers drawn as shapes, as the UYAP editor's PDFs have them, out of the lines of the
     * header or footer they are level with: those lines are the same on each page, and the numbers aren't.
     */
    partDrawnNumbers(pages) {
        const drawn = pages.flatMap(page => page.chars.filter(({ picture }) => picture && picture.outlines && (picture.y1 < page.height * 0.12 || picture.y0 > page.height * 0.88)).map(char => ({ page, char })));
        for (const { page, char } of drawn) {
            const { picture } = char;
            const level = drawn.filter(other => other.page !== page && Math.abs(other.char.picture.y1 - picture.y1) <= SAME_POSITION * 2 && Math.abs(other.char.picture.x0 - picture.x0) <= 20);
            if (level.some(other => isSamePicture(other.char.picture, picture))) continue;
            const isFar = !page.chars.some(other => other !== char && other.text !== ' ' && Math.abs(other.y - char.y) < char.size * 0.5 && Math.max(other.x0 - char.x1, char.x0 - other.x1) < char.size * 3);
            if (level.length === 0 && !(isFar && pages.length > 1)) continue;
            page.chars = page.chars.filter(other => other !== char);
            page.pictures.push(Object.assign(picture, { isParted: true }));
        }
    }

    /**
     * Bring the drawn page numbers whose header or footer was taken off their page next to its text: far
     * below it they would make the text area as high as the paper.
     */
    placeDrawnNumbers(page) {
        for (const picture of page.pictures.filter(({ isParted }) => isParted)) {
            const isTop = picture.y1 < page.height / 2;
            const next = page.lines.reduce((a, b) => (!a || (isTop ? b.y < a.y : b.y > a.y) ? b : a), null);
            const at = next && (isTop ? next.y - next.size * 1.2 - boxHeight(picture) : next.y + next.size * 0.5);
            if (next && (isTop ? at > picture.y0 : at < picture.y0)) Object.assign(picture, { y0: at, y1: at + boxHeight(picture) });
        }
    }

    // ---- The document --------------------------------------------------------------------------

    /**
     * @param {Array<Object>} pages - See readPage
     * @param {boolean} signed - Whether the PDF is digitally signed
     * @param {function(): boolean} isCancelled - See parse
     * @returns {Promise<?Object>} The parsed document, or null once cancelled
     */
    async buildDocument(pages, signed, isCancelled) {
        let since = Date.now();
        // Asked before each step: lets the browser paint and take clicks, one of which can cancel this
        const isStopped = async () => {
            if (Date.now() - since > maxWorkTime()) {
                await new Promise(resolve => setTimeout(resolve, 0));
                since = Date.now();
            }
            return isCancelled();
        };
        this.addFinding('pdfLayout');
        if (signed) this.addFinding('pdfSignature');
        this.fixTexLetters(pages.filter(page => !page.picture));
        this.fixCodePages(pages.filter(page => !page.picture));
        this.fixTurkishLetters(pages);
        this.fixSharedLetters(pages);

        const written = pages.filter(page => !page.picture && !page.lost);
        this.noteRulePage = undefined; // See isNoteRule
        this.takeSideNumbers(written);
        this.partDrawnNumbers(written);
        this.textSize = heaviestGroup(written.flatMap(page => page.chars.map(char => [char.size, char.x1 - char.x0])), 0.3).value;
        this.markRunningRules(written);
        for (const [i, page] of written.entries()) {
            if (await isStopped()) return null;
            this.keepLightText(page);
            page.grids = [];
            page.sets = findColumns(page, this.tablesOf(page), page.grids, written[i - 1]);
            this.writeFractions(page);
            for (const part of columnParts(page)) this.levelRows(part);
            this.markTableStart(page, written[i + 1]);
            this.markTableEnd(page, written[i - 1]);
            for (const part of columnParts(page)) this.writeBlanks(part, page);
            this.layLines(page);
            this.reportFaintText(page);
            this.markLinks(page);
            // With its lines known, tables that lines close only in part can be told too
            page.tables = null;
            page.strokes = null;
            page.drawsBrackets = this.drawsBrackets(page);
        }
        if (await isStopped()) return null;
        this.takeLineNumbers(written);
        this.vocabulary = this.vocabularyOf(written);
        if (await isStopped()) return null;
        this.measureSpaces(written);
        const { header, footer, pageNumber } = this.takeHeadersAndFooters(written, written.length === pages.length);
        if (await isStopped()) return null;
        this.measureText(written);
        this.markTitles(written);
        this.written = this.writtenPage(pages);

        const elements = [];
        const notes = [];
        this.lastPage = null; // See appendPage: what the next page's text can run on from
        this.blankSheets = [];
        this.columns = null; // See columnsBefore
        this.rowsOver = null;
        this.sheet = null; // See sheetHalves
        this.notesPage = undefined; // See takeFootnotes
        this.wrappedItems = []; // How the items of the list so far wrap, see continues
        this.itemKind = null;
        this.notesJustified = undefined; // See areNotesJustified
        this.noteNumber = 0;
        for (const page of pages) {
            if (await isStopped()) return null;
            this.appendPage(elements, notes, page);
        }
        for (const page of this.blankSheets) if (page.isBlank) this.addFinding('pdfBlankPages', '', page.number);
        this.appendNotes(elements, notes);
        const parted = this.partTallBoxes(elements);

        this.reportFonts(written);
        this.reportLinks(pages);
        const pageSetup = this.pageSetup(pages, header, footer);
        const finish = list => list.map(element => this.finishElement(element, pageSetup));
        const document = {
            elements: finish(parted),
            header: header.length > 0 ? finish(header) : null,
            footer: footer.length > 0 ? finish(footer) : null,
            pageNumber,
            pageSetup,
            findings: []
        };
        const quote = example => this.unseenWords.quote(example);
        document.findings = PDF_FINDING_CODES.filter(code => this.findings.has(code)).map(code => this.findings.get(code)).map(finding => (PDF_NAMING_CODES.includes(finding.code) ? finding : {
            ...finding,
            examples: [...new Set(finding.examples.map(quote))].filter(Boolean),
            occurrences: finding.occurrences.map(({ example, location }) => ({ example: quote(example), location }))
        }));
        return document;
    }

    /**
     * Put back the Turkish letters of fonts that give them as Ý, Þ or ð. Those are Icelandic letters
     * too, so they are fixed only when the document reads as Turkish, and never in a word with an
     * accent Turkish doesn't use, such as Þórður. A font that writes some of the six letters rightly
     * may mean what it says: there, a letter is fixed only when the font has no right one of its own
     * and it makes a Turkish word.
     */
    fixTurkishLetters(pages) {
        const isMisread = text => Object.prototype.hasOwnProperty.call(MISREAD_TURKISH, text);
        const right = new Set(Object.values(MISREAD_TURKISH));
        const written = pages.filter(page => !page.picture);
        const rightLetters = new Map();
        for (const char of pages.flatMap(page => page.chars.filter(({ text }) => right.has(text)))) {
            if (!rightLetters.has(char.font.id)) rightLetters.set(char.font.id, new Set());
            rightLetters.get(char.font.id).add(char.text);
        }
        const words = written.flatMap(page => drawnWords(page.chars));
        const fixedText = word => word.map(({ text }) => (isMisread(text) ? MISREAD_TURKISH[text] : text)).join('');

        const known = words.map(word => fixedText(word).toLocaleLowerCase('tr').replace(/[^\p{L}]/gu, '')).filter(text => TURKISH_WORDS.has(text));
        if (known.length < 2 && !known.some(text => text.length > 4)) return;
        const turkish = words.filter(word => !word.some(({ text }) => FOREIGN_LETTER.test(text)));
        const key = ({ font, text }) => `${font.id} ${text}`;
        const makesWords = new Set(turkish.filter(word => word.some(({ text }) => isMisread(text)) && looksTurkish(fixedText(word)))
            .flatMap(word => word.filter(({ text }) => isMisread(text)).map(key)));
        const isWrong = char => {
            if (!isMisread(char.text)) return false;
            const own = rightLetters.get(char.font.id);
            return !own || (!own.has(MISREAD_TURKISH[char.text]) && makesWords.has(key(char)));
        };
        for (const word of turkish) {
            for (const char of word.filter(isWrong)) {
                const fixed = MISREAD_TURKISH[char.text];
                this.addFinding('pdfTurkishLetters', `${char.text} → ${fixed}`);
                char.text = fixed;
            }
        }
    }

    /**
     * Put back the ş and the closing quotation mark of fonts that draw another character with the same
     * glyph and name only that one: ș, which only Romanian writes, and ˮ. Where the file itself says
     * which one it means (see givenTexts), what it leaves is right.
     */
    fixSharedLetters(pages) {
        const chars = pages.filter(page => !page.picture).flatMap(page => page.chars);
        const isShared = ({ text }) => Object.prototype.hasOwnProperty.call(SHARED_LETTERS, text);
        if (!chars.some(isShared) || chars.some(({ isGiven }) => isGiven)) return;
        if (!chars.some(({ text }) => /[ğĞıİ]/.test(text)) || chars.some(({ text }) => /[ăĂțȚ]/.test(text))) return;
        for (const char of chars.filter(isShared)) {
            const fixed = SHARED_LETTERS[char.text];
            this.addFinding('pdfTurkishLetters', `${char.text} → ${fixed}`);
            char.text = fixed;
        }
    }

    // ---- Lines ---------------------------------------------------------------------------------

    /**
     * A page's lines, and apart from them the text drawn over other text (a stamp, a name typed over
     * another), which would cut through the lines it covers. Sets the page's lines and overlays.
     */
    layLines(page) {
        const lines = this.buildLines(page.chars);
        for (const { dropCap } of lines) if (dropCap) this.addFinding('pdfDropCaps', dropCap);
        page.lines = lines.filter(line => !line.overlay);
        page.overlays = [];
        const usual = heaviestGroup(page.lines.map(line => [line.size, line.x1 - line.x0]), 0.3).value;
        for (const line of lines.filter(({ overlay }) => overlay)) {
            // Big, pale and over the text: a watermark, left out as a slanted one is
            const isPale = line.words.every(word => word.chars.every(({ color, faint }) => faint || (color && brightness(color) > 150)));
            if (isPale && line.size >= usual * 2) {
                this.addFinding('pdfRotatedText', line.text, page.number);
                continue;
            }
            this.addFinding('pdfOverlaps', line.text, page.number);
            page.overlays.push(line);
        }
    }

    /** Report the text written that the page hardly shows: once a page, and not what was left out as a watermark */
    reportFaintText(page) {
        const words = [...page.lines, ...page.overlays].flatMap(line => line.words).map(({ chars }) => chars);
        this.meetWords(words);
        // White on the white page: words of it, not a stray dot
        const isWhite = word => word.filter(({ isBare, isPale, text }) => (isBare || isPale) && /[\p{L}\p{N}]/u.test(text)).length > 1;
        if (words.some(isWhite)) this.addFinding('pdfWhiteText', '', page.number);
        // Written darker than the page shows it
        const isFaint = ({ alpha }) => alpha < MIN_TEXT_OPACITY;
        if (page.faded > 0 || words.some(word => word.some(isFaint))) this.addFinding('pdfFadedText', '', page.number);
    }

    /**
     * Gather letters into lines, top to bottom, each a list of words
     * @param {Array<Object>} chars - Letters (see PdfPageInterpreter)
     * @returns {Array<Object>} Lines: { words, x0, x1, y, size, text }, and overlay on those that
     *   are drawn over another line's letters
     */
    buildLines(chars) {
        const parts = new Map();
        for (const char of chars) {
            if (!parts.has(char.column)) parts.set(char.column, []);
            parts.get(char.column).push(char);
        }
        // The texts of two columns are never one line, level or not
        const lines = [...parts].flatMap(([column, own]) => this.linesOf(own).map(line => Object.assign(line, column && { column })));
        return lines.sort((a, b) => a.y - b.y || a.x0 - b.x0);
    }

    /** The lines of one column, or of a page's text outside its columns: see buildLines */
    linesOf(chars) {
        const letters = chars.filter(char => char.text !== ' ' && char.size > MIN_TEXT_SIZE);
        const rows = this.rowsOf(this.withoutCopies(this.piecesOf(letters)));
        const kept = new Set(rows.flatMap(row => row.pieces.flatMap(piece => piece.chars.map(char => char.show))));
        const left = new Set(letters.filter(char => !kept.has(char.show)).map(char => char.show));
        this.giveSpaces(rows, chars.filter(char => char.text === ' ' && char.size > MIN_TEXT_SIZE && !left.has(char.show)));
        this.markColumns(rows);
        return rows.map(row => {
            this.keepWhole(row.pieces);
            const line = this.buildLine(row.pieces.flatMap(piece => piece.chars), row.spaces);
            if (row.overlay) line.overlay = true;
            if (row.dropCap) line.dropCap = row.dropCap;
            // Beside a drop cap, a line starts where the letter does
            if (row.start !== undefined) line.x0 = Math.min(line.x0, row.start);
            return line;
        });
    }

    /**
     * Find the letters that start a column of their own though next to nothing parts them from the text
     * before, as a row's number from its date in a spreadsheet's print: texts drawn on their own that
     * start at one place in several rows. Digits set apart one by one are columns where other rows
     * have theirs at the same places, not one number: `startsColumn`.
     */
    markColumns(rows) {
        const found = [];
        for (const { pieces, size, spaces } of rows) {
            const letters = pieces.flatMap(piece => piece.chars).filter(char => char.size > size * 0.85).sort((a, b) => a.x0 - b.x0);
            const gaps = letters.slice(1).map((char, i) => char.x0 - letters[i].x1);
            const isTight = median(gaps) < size * 0.05;
            const isDigit = (char, i) => /^\d$/.test(char.text) && (i === 0 || gaps[i - 1] > size * 0.3) && (i === gaps.length || gaps[i] > size * 0.3);
            const alone = letters.filter(isDigit);
            for (const [i, char] of letters.entries()) {
                if (i === 0 || !isTight || gaps[i - 1] <= size * 0.09 || char.show === letters[i - 1].show) continue;
                // Beside a number or after a list item's mark: a letter or an accent from another font is
                // drawn on its own within a word too, a little apart
                const isAfterMark = i < 8 && LIST_MARKER.test(letters.slice(0, i).map(({ text }) => text).join(''));
                const isAfterNumber = /\d/.test(letters[i - 1].text);
                if (!isAfterMark && !isAfterNumber && !/\d/.test(char.text)) continue;
                // A gap as wide as a space is one, unless it follows either
                if (gaps[i - 1] > size * 0.25 && !isAfterMark && !isAfterNumber) continue;
                // (Words with a space before them start under each other by chance)
                if (!(char.spacesBefore > 0) && !spaces.some(space => space.x0 > letters[i - 1].x0 && space.x0 < char.x0)) found.push({ char, x: char.x0, kind: 'text', y: char.y });
            }
            // (Ten or more are one long number, such as an identity number's, letter by letter, and so is a whole date)
            const isDate = /^(?:0[1-9]|[12]\d|3[01])(?:0[1-9]|1[0-2])(?:19|20)\d\d$/.test(alone.map(({ text }) => text).join(''));
            if (alone.length > 2 && alone.length < 10 && !isDate) for (const char of alone) found.push({ char, x: char.x0, kind: letters.some(({ text }) => text === ':') ? 'labelled' : 'digit', y: char.y });
        }
        found.sort((a, b) => a.x - b.x);
        for (let from = 0, to; from < found.length; from = to) {
            to = from + 1;
            while (to < found.length && found[to].x - found[from].x <= 0.8) to++;
            const own = found.slice(from, to);
            // Two numbers after labels of their own can be typed letter by letter alike
            for (const [kind, fewest] of [['text', 3], ['labelled', 3], ['digit', 2]]) {
                const alike = own.filter(other => other.kind === kind);
                if (new Set(alike.map(({ y }) => Math.round(y))).size >= fewest) for (const { char } of alike) char.startsColumn = kind;
            }
        }
    }

    /** Where a piece's end touches the next one's start, the next one's letters come after it: `after` */
    keepWhole(pieces) {
        let before = null;
        for (const piece of pieces.sort((a, b) => a.x0 - b.x0)) {
            const shared = before ? before.x1 - piece.x0 : 0;
            if (shared > 0 && piece.x1 > before.x1 && shared < piece.size * 1.2 && shared < Math.min(piece.x1 - piece.x0, before.x1 - before.x0) * 0.5) {
                const end = most(before.chars.map(placeOf));
                piece.chars.forEach((char, i) => { if (char.x0 <= end) char.after = end + (i + 1) / 1000; });
            }
            if (!before || piece.x1 > before.x1) before = piece;
        }
    }

    /**
     * Letters as the pieces they were drawn in: of one size, color and baseline, each letter after
     * the one before it, with no more than a wide space between
     * @returns {Array<Object>} { chars, x0, x1, y, size, style, order }
     */
    piecesOf(letters) {
        const pieces = [];
        for (const char of letters) {
            const piece = pieces[pieces.length - 1];
            const last = piece && piece.chars[piece.chars.length - 1];
            const goesOn = last && Math.abs(char.y - last.y) <= char.size * 0.08 && Math.abs(char.size - last.size) <= 0.3 &&
                char.color === last.color && Boolean(char.overlay) === Boolean(last.overlay) &&
                char.x0 >= last.x0 && char.x0 > last.x1 - char.size * 0.3 && char.x0 < last.x1 + last.spaced + char.size * 1.5;
            if (goesOn || (last && LETTER_MARK.test(char.text) && char.x0 >= piece.x0 && char.x0 <= piece.x1 && Math.abs(char.y - last.y) <= char.size)) {
                piece.chars.push(char);
                piece.x1 = Math.max(piece.x1, char.x1);
            } else {
                pieces.push({ chars: [char], x0: char.x0, x1: char.x1, y: char.y, size: char.size,
                    style: `${halfPoint(char.size)} ${char.color}`, order: pieces.length });
            }
        }
        // Dots and underscores in a row are a blank to fill in: text over them is meant to be there
        for (const { chars } of pieces) {
            for (let from = 0, to; from < chars.length; from = to) {
                to = from + 1;
                while (to < chars.length && chars[to].text === chars[from].text) to++;
                if (/^[_.…·‥]$/.test(chars[from].text) && (to - from >= 3 || chars[from].filler)) {
                    for (let i = from; i < to; i++) chars[i].filler = true;
                }
            }
        }
        return pieces;
    }

    /**
     * Leave out all but the one seen of text drawn more than once, slightly moved: a shadow, letters
     * in relief, or bold made by printing twice
     */
    withoutCopies(pieces) {
        const places = new Map();
        const dropped = new Set();
        for (const piece of pieces) {
            if (piece.chars.length < 2) continue;
            const { size } = piece;
            let seen = piece;
            const text = `${Math.round(size)} ${piece.chars.map(char => char.text).join('')}`;
            const [column, row] = [Math.floor(piece.x0 / size), Math.floor(piece.y / size)];
            for (let i = 0; i < 9; i++) {
                const key = `${column + i % 3 - 1} ${row + Math.floor(i / 3) - 1} ${text}`;
                const other = places.get(key);
                if (!other) continue;
                const [across, down] = [piece.x0 - other.x0, piece.y - other.y].map(Math.abs);
                if (Math.max(across, down) > size * 0.4 || across > (piece.x1 - piece.x0) / 2 || Math.abs(piece.x1 - other.x1 - piece.x0 + other.x0) > size * 0.1) continue;
                const shown = seenCopy([other.chars[0], seen.chars[0]]) === seen.chars[0] ? seen : other;
                dropped.add(shown === seen ? other : seen);
                places.delete(key);
                seen = shown;
                // Only a hair apart and in one color, they thicken the letters
                if (Math.max(across, down) < size * 0.12 && isThickened(piece.chars[0], other.chars[0])) for (const char of seen.chars) char.bold = true;
                else if (piece.chars[0].solid === other.chars[0].solid) seen.chars.forEach((char, k) => { char.bold = piece.chars[k].bold || other.chars[k].bold; });
            }
            places.set(`${Math.floor(seen.x0 / size)} ${Math.floor(seen.y / size)} ${text}`, seen);
        }
        return this.withoutDoubles(pieces.filter(piece => !dropped.has(piece)));
    }

    /**
     * Leave out pieces all of whose letters stand a hair away from the same letters of longer ones:
     * a word printed over again to make it bold, or an outline drawn around letters
     */
    withoutDoubles(pieces) {
        const places = new Map();
        const kept = new Set();
        const cellOf = (x, y) => `${Math.floor(x / 4)} ${Math.floor(y / 4)}`;
        const twinOf = char => {
            const reach = char.size * 0.12;
            for (let x = Math.floor((char.x0 - reach) / 4); x <= Math.floor((char.x0 + reach) / 4); x++) {
                for (let y = Math.floor((char.y - reach) / 4); y <= Math.floor((char.y + reach) / 4); y++) {
                    const twin = (places.get(`${x} ${y} ${char.text}`) || []).find(other => Math.abs(other.x0 - char.x0) < reach &&
                        Math.abs(other.y - char.y) < reach && Math.max(other.size, char.size) < Math.min(other.size, char.size) * 1.4);
                    if (twin) return twin;
                }
            }
            return null;
        };
        for (const piece of [...pieces].sort((a, b) => b.chars.length - a.chars.length || a.order - b.order)) {
            const twins = piece.chars.map(twinOf);
            if (twins.every(Boolean)) {
                piece.chars.forEach((char, i) => {
                    const twin = twins[i];
                    if (char.solid === twin.solid) twin.bold = twin.bold || char.bold || isThickened(char, twin);
                    else if (seenCopy([twin, char]) === char) Object.assign(twin, { color: char.color, solid: char.solid, background: char.background });
                });
                continue;
            }
            kept.add(piece);
            for (const char of piece.chars) {
                const key = `${cellOf(char.x0, char.y)} ${char.text}`;
                if (!places.has(key)) places.set(key, []);
                places.get(key).push(char);
            }
        }
        return pieces.filter(piece => kept.has(piece));
    }

    /**
     * Put pieces of text that stand on one line together. Text over other text gets a row of its own
     * rather than be mixed into it, and so does large text beside several lines.
     * @returns {Array<Object>} { pieces, y, size, spaces, overlay, start, dropCap }
     */
    rowsOf(pieces) {
        const usual = heaviestGroup(pieces.map(piece => [piece.size, piece.x1 - piece.x0]), 0.3).value;
        const weight = new Map();
        for (const { style, chars } of pieces) weight.set(style, (weight.get(style) || 0) + chars.length);
        const index = new RowIndex();

        const isInitial = piece => piece.chars.length <= 2 && piece.size >= usual * 1.6;
        const isSmall = piece => piece.chars.length <= 3 && piece.size < usual * 0.9;
        // The text most of the page is in comes first, so it makes the rows the rest is fitted to
        const placed = pieces.filter(piece => !isInitial(piece)).sort((a, b) => isSmall(a) - isSmall(b) ||
            weight.get(b.style) - weight.get(a.style) || b.chars.length - a.chars.length || a.y - b.y || a.x0 - b.x0);
        for (const piece of placed) this.placePiece(index, piece);
        for (const piece of pieces.filter(isInitial)) this.placeInitial(index, piece);
        this.joinRows(index);

        // Of two texts over each other, the page's usual one, or the one drawn first, is the line
        for (const row of index.rows) {
            for (const other of index.near(row)) {
                if (other === row || row.overlay || other.overlay || sharedHeight(row, other) <= Math.min(row.size, other.size) * 0.35 ||
                    !this.isOver(row, other)) continue;
                const rank = ({ pieces: own }) => [own.some(piece => piece.chars[0].overlay) ? 1 : 0, -weight.get(own[0].style), own[0].order];
                const [a, b] = [rank(row), rank(other)];
                const at = a.findIndex((value, i) => value !== b[i]);
                (a[at] > b[at] ? row : other).overlay = true;
            }
        }
        for (const row of index.rows.filter(({ overlay }) => overlay)) {
            for (const piece of row.pieces) for (const char of piece.chars) char.overlay = true;
        }
        return index.rows;
    }

    /** Add a piece to the row it stands on, or start one with it */
    placePiece(index, piece) {
        let best = null;
        let nearest = Infinity;
        const isBeside = (other, { size }) => piece.x0 < other.x1 + size * 0.6 && piece.x1 > other.x0 - size * 0.6;
        // A raised mark can stand level with a line of the next column, but it is its own word's, whose
        // baseline needn't be quite the one of the texts beside it
        const isMarkOf = row => piece.chars.length <= 3 && !piece.chars.every(char => /[._\-–—\s]/.test(char.text)) && piece.size < row.size * 0.8 &&
            row.pieces.some(other => other.size > piece.size * 1.2 && isBeside(other, row) && sharedHeight(other, piece) > piece.size * 0.5);
        const near = [...index.near(piece)];
        const marked = near.filter(isMarkOf);
        for (const row of marked.length > 0 ? marked : near) {
            const smaller = Math.min(row.size, piece.size);
            if (marked.length === 0 && sharedHeight(row, piece) <= smaller * 0.5) continue;
            const distance = Math.abs(row.y - piece.y);
            if (marked.length === 0 && Math.max(row.size, piece.size) > smaller * 1.3 && distance > smaller * 0.35) {
                // Of quite another size: a raised or lowered mark beside its word, or a text of its own
                const isMark = piece.size === smaller && piece.chars.length <= 3 && row.pieces.some(other => isBeside(other, row));
                if (!isMark) continue;
            }
            const score = row.pieces[0].style === piece.style && distance <= piece.size * 0.1 ? 0 : 0.1 + distance / smaller;
            if (score >= nearest || this.isOver({ pieces: [piece], size: piece.size, y: piece.y }, row)) continue;
            nearest = score;
            best = row;
        }
        if (best) index.add(best, piece);
        else index.start(piece);
    }

    /**
     * Place one or two large letters: in front of the first of the lines beside it (a drop cap, or a
     * box to tick before an address of two lines), or on the line it stands on
     */
    placeInitial(index, piece) {
        const [top, bottom] = [piece.y - piece.size * 0.8, piece.y + piece.size * 0.1];
        const beside = [...index.near(piece)].filter(row => {
            const middle = row.y - row.size * 0.3;
            return middle > top && middle < bottom && row.size < piece.size / 1.3 && !this.isOver({ pieces: [piece], size: piece.size, y: piece.y }, row) &&
                row.pieces.some(other => other.x0 < piece.x1 + piece.size && other.x1 > piece.x0 - piece.size);
        }).sort((a, b) => a.y - b.y);
        if (beside.length < 2) {
            if (beside.length === 1) index.add(beside[0], piece);
            else this.placePiece(index, piece);
            return;
        }
        const startOf = row => least(row.pieces.map(other => other.x0));
        const leads = beside.every(row => startOf(row) > piece.x0);
        const row = leads ? beside[0]
            : beside.reduce((a, b) => (Math.abs(b.y - piece.y) < Math.abs(a.y - piece.y) ? b : a));
        // "A" before "Blok" is a word of its own: a drop cap's word goes on in small letters, or all in capitals
        const next = row.pieces.flatMap(other => other.chars).sort((a, b) => a.x0 - b.x0).slice(0, 2).map(char => char.text).join('');
        const isDropCap = leads && piece.chars.every(char => /\p{L}/u.test(char.text)) && startOf(row) < piece.x1 + piece.size * 0.5 &&
            !/^\p{Lu}\p{Ll}/u.test(next);
        const { y } = row;
        const last = piece.chars[piece.chars.length - 1];
        for (const char of piece.chars) {
            char.y = y;
            // UDF has no drop cap: the letter is written at its line's size
            if (isDropCap) char.size = row.size;
        }
        if (isDropCap) {
            last.x1 = startOf(row);
            last.initial = true;
            for (const other of beside) other.start = piece.x0;
            row.dropCap = piece.chars.map(char => char.text).join('');
        }
        index.add(row, { ...piece, y, size: isDropCap ? row.size : piece.size });
    }

    /**
     * Join the rows that are one line after all: text of another size beside a single line, and a
     * raised or lowered word that fills a gap in its line
     */
    joinRows(index) {
        const length = row => sum(row.pieces.map(piece => piece.chars.length));
        const isLarger = (a, b) => a.size > b.size * 1.3;
        const beside = (row, test) => [...index.near(row)].filter(other => other !== row && test(other) &&
            sharedHeight(row, other) > Math.min(row.size, other.size) * 0.5);
        for (const row of [...index.rows]) {
            if (row.joined) continue;
            const smaller = beside(row, other => isLarger(row, other));
            if (smaller.length === 1 && beside(smaller[0], other => isLarger(other, smaller[0])).length === 1 && !this.isOver(row, smaller[0])) {
                index.join(row, smaller[0]);
            }
        }
        for (const row of [...index.rows]) {
            if (row.joined || length(row) > 40) continue;
            const [x0, x1] = [least(row.pieces.map(piece => piece.x0)), most(row.pieces.map(piece => piece.x1))];
            const reach = row.size * 0.7;
            for (const line of index.near(row)) {
                if (line === row || Math.abs(line.y - row.y) > row.size * 0.75 || isLarger(row, line) || length(line) <= length(row)) continue;
                const letters = line.pieces.filter(piece => piece.x1 > x0 - reach && piece.x0 < x1 + reach).flatMap(piece => piece.chars);
                const before = letters.some(char => char.x1 > x0 - reach && char.x1 < x0 + row.size * 0.1);
                const after = letters.some(char => char.x0 < x1 + reach && char.x0 > x1 - row.size * 0.1);
                const isFree = letters.every(char => char.x1 < x0 + row.size * 0.1 || char.x0 > x1 - row.size * 0.1);
                if (!before || !after || !isFree) continue;
                index.join(line, row);
                break;
            }
        }
        index.rows = index.rows.filter(row => !row.joined);
    }

    /**
     * Whether two rows have letters over each other. Marks over letters, ticks over boxes, text on
     * dots, small raised and lowered marks, and letters a wrong width makes overlap don't count.
     */
    isOver(a, b) {
        const isText = char => !char.filler && /[\p{L}\p{N}]/u.test(char.text);
        for (const one of a.pieces) {
            for (const other of b.pieces) {
                // A raised mark and a lowered one under it don't touch
                if (one.x0 >= other.x1 || other.x0 >= one.x1 || sharedHeight(one, other) <= 0) continue;
                const [short, long] = one.chars.length <= other.chars.length ? [one, other] : [other, one];
                if (short.chars.length <= 3 && short.size < long.size * 0.85) continue;
                const isAlike = one.style === other.style && Math.abs(one.y - other.y) <= one.size * 0.05;
                let count = 0;
                // Both run from left to right: walk them side by side
                // Letters half a letter off share just half of their width with each neighbor
                for (let i = 0, k = 0; i < short.chars.length && k < long.chars.length;) {
                    const [p, q] = [short.chars[i], long.chars[k]];
                    const shared = Math.min(p.x1, q.x1) - Math.max(p.x0, q.x0);
                    if (shared > Math.min(p.x1 - p.x0, q.x1 - q.x0) * (isAlike ? 0.35 : 0.45) && isText(p) && isText(q)) count++;
                    if (p.x1 < q.x1) i++;
                    else k++;
                }
                // One letter over another where two texts meet end to end isn't text over text
                const isEdge = count === 1 && short.chars.length > 2 && Math.min(one.x1, other.x1) - Math.max(one.x0, other.x0) < short.size * 0.6;
                if (count >= (isAlike ? 3 : 1) && !isEdge) return true;
            }
        }
        return false;
    }

    /** Hand the space characters to the rows they were drawn in: spaces */
    giveSpaces(rows, spaces) {
        const index = new RowIndex(rows);
        const drawnIn = new Map();
        for (const row of rows) {
            row.spaces = [];
            for (const piece of row.pieces) for (const char of piece.chars) drawnIn.set(char.show, row);
        }
        for (const space of spaces) {
            let row = drawnIn.get(space.show);
            if (!row || sharedHeight(row, space) <= 0) {
                row = null;
                for (const other of index.near(space)) {
                    if (sharedHeight(other, space) > Math.min(other.size, space.size) * 0.5 &&
                        (!row || Math.abs(other.y - space.y) < Math.abs(row.y - space.y))) row = other;
                }
            }
            if (row) row.spaces.push(space);
        }
    }

    /**
     * One line of letters as words, with the gap before each
     * @param {Array<Object>} chars - The letters
     * @param {Array<Object>} spaces - The space characters among them
     */
    buildLine(chars, spaces) {
        const { letters: sorted, marks } = this.joinAccents([...chars].sort((a, b) => placeOf(a) - placeOf(b)));
        spaces.sort((a, b) => a.x0 - b.x0);
        const size = heaviestGroup(sorted.map(char => [char.size, char.x1 - char.x0]), 0.3).value;
        const y = heaviestGroup(sorted.filter(char => char.size > size * 0.9).map(char => [char.y, char.x1 - char.x0]), 0.5).value;

        // Letters drawn twice, a hair apart, are one letter: bold, or in relief if the copies' colors
        // differ. Two narrow letters of a condensed word aren't, however close.
        let letters = [];
        const copies = new Map();
        for (const char of sorted) {
            const twin = letters.slice(-3).find(other => {
                const reach = other.show === char.show ? size * 0.03 : Math.max(size * 0.03, Math.min(size * 0.12, (other.x1 - other.x0) * 0.4));
                // (A text's own full stop over one of the dots it is written on isn't drawn twice)
                return other.text === char.text && Boolean(other.filler) === Boolean(char.filler) && Math.abs(other.x0 - char.x0) < reach && Math.abs(other.y - char.y) < size * 0.12;
            });
            if (!twin) {
                letters.push(char);
                continue;
            }
            if (!copies.has(twin)) copies.set(twin, [{ ...twin }]);
            copies.get(twin).push(char);
            if (isThickened(char, copies.get(twin)[0])) twin.bold = true;
        }
        for (const [letter, drawn] of copies) {
            const seen = seenCopy(drawn);
            Object.assign(letter, { color: seen.color, solid: seen.solid, font: seen.font });
            if (seen.background) letter.background = seen.background;
        }
        letters = this.fillBlanks(letters);

        const gaps = letters.slice(1).map((char, i) => char.x0 - letters[i].x1 - letters[i].spaced);
        // Below zero where the letters overlap: set tight, or in a font whose widths the PDF has wrong
        const ownGaps = gaps.filter((gap, i) => letters[i + 1].order === letters[i].order + 1);
        const overlap = ownGaps.length > 3 ? Math.min(0, median(ownGaps)) : 0;
        const between = this.spacesBetween(letters, gaps, spaces, size, overlap);
        const thresholds = this.wordGaps(gaps, between, size, letters);

        // The text after an item's number that all but fills the room up to its tab stop: "10)" and "İcra", a hair
        // further on than letters written together stand
        const closing = letters.slice(0, 8).findIndex(({ text }) => text === ')' || text === '.' || text === '-');
        const isAfterNumber = closing > 0 && closing + 1 < letters.length && /^(?:\(?(?:\d{1,3}|\p{Ll}|[ivxlc]{1,6})\)|\d{1,3}[.-]|[IVXLC]{1,6}[.-])$/u.test(letters.slice(0, closing + 1).map(({ text }) => text).join('')) &&
            letters[closing + 1].show !== letters[closing].show && gaps[closing] > size * 0.015 && (letters[closing].text !== ')' && /\d/.test(letters[closing - 1].text) ? /^["“\p{Lu}]/u : /^["“\p{Lu}\d]/u).test(letters[closing + 1].text);

        const words = [];
        letters.forEach((char, i) => {
            const previous = letters[i - 1];
            if (previous && previous.endsFraction) {
                Object.assign(char, { startsWord: true, spacesBefore: 1, spacesWidth: 0, besideFraction: true });
            } else if (char.startsWord === undefined) {
                // Kept on the letter: a line taken apart into cells keeps the words it had
                const { count, width, isTied } = previous ? between[i - 1] : { count: 0, width: 0, isTied: false };
                // A check box, a bar or a small picture is a word of its own unless it touches the next one
                const isBesideMark = Boolean(previous) && (char.isMark || previous.isMark) && gaps[i - 1] > size * 0.05;
                Object.assign(char, { startsWord: !previous || count > 0 || Boolean(char.startsColumn) || isBesideMark || (isAfterNumber && i === closing + 1) || gaps[i - 1] > thresholds[i - 1], spacesBefore: count, spacesWidth: width, isTied });
            }
            const drawn = [char, ...(marks.get(char) || [])];
            if (!previous || char.startsWord) {
                // A formula's own room around a fraction is one space
                const gap = !previous ? 0 : char.besideFraction ? size * 0.25 : char.x0 - previous.x1;
                words.push({
                    x0: char.x0, x1: char.x1, gap, chars: drawn, tab: false,
                    spaces: char.spacesBefore, spacesWidth: char.spacesWidth, isTied: Boolean(char.isTied)
                });
            } else {
                const word = words[words.length - 1];
                word.chars.push(...drawn);
                word.x1 = Math.max(word.x1, char.x1);
            }
        });
        const last = letters[letters.length - 1];
        if (spaces.some(space => space.x0 >= (last.x0 + last.x1) / 2)) last.spaceAfter = true;
        // Inside the row too: taken apart into columns, a letter here ends a line
        between.forEach(({ count }, i) => { if (count > 0) letters[i].spaceAfter = true; });
        for (const word of words) word.text = word.chars.map(char => char.text).join('');
        return this.lineOf(words, y, size);
    }

    /**
     * Put accents drawn on their own on the letters they stand over: a combining mark, or an accent
     * with a width drawn before its letter as TeX does. One that makes a letter with its base (ş, ğ)
     * becomes that letter; another stays a mark after it, as in vowelled Arabic.
     * @param {Array<Object>} chars - A line's letters, by position
     * @returns {{letters: Array<Object>, marks: Map<Object, Array<Object>>}} marks: by letter
     */
    joinAccents(chars) {
        // A vowel sign that takes room of its own, as Hindi has beside a letter, is a letter here
        const isMark = char => /^\p{M}+$/u.test(char.text) && !(/^\p{Mc}/u.test(char.text) && char.x1 > char.x0);
        const isAccent = char => isMark(char) || Object.prototype.hasOwnProperty.call(SPACING_ACCENTS, char.text);
        const marks = new Map();
        if (!chars.some(isAccent)) return { letters: chars, marks };
        const bases = chars.filter(char => !isAccent(char));
        const byOrder = new Map(bases.map(char => [char.order, char]));
        const alone = new Set();
        for (const accent of chars.filter(isAccent)) {
            const middle = (accent.x0 + accent.x1) / 2;
            const over = bases.filter(char => middle > char.x0 + char.size * 0.02 && middle < char.x1 - char.size * 0.02);
            const nearest = over.sort((a, b) => Math.abs(a.x0 + a.x1 - middle * 2) - Math.abs(b.x0 + b.x1 - middle * 2))[0];
            // Text writes a mark after its letter, wherever the font then draws it
            const before = isMark(accent) ? byOrder.get(accent.order - 1) : null;
            const follows = before && !RIGHT_TO_LEFT.test(before.text) && middle > before.x0 - before.size * 0.3 && middle < before.x1 + before.size * 0.25;
            // Drawn left to right, a mark in Arabic or Hebrew comes before its letter
            const after = isMark(accent) ? byOrder.get(accent.order + 1) : null;
            const leads = after && RIGHT_TO_LEFT.test(after.text) && middle > after.x0 - after.size * 0.02 && middle < after.x1 + after.size * 0.02;
            const base = follows ? before : (leads ? after : nearest);
            if (!base) {
                alone.add(accent);
                continue;
            }
            const mark = isMark(accent) ? accent.text : SPACING_ACCENTS[accent.text];
            // The dotless letters are there to be given an accent
            const plain = mark === '\u0307' ? base.text : base.text.replace('ı', 'i').replace('ȷ', 'j');
            const letter = `${plain}${mark}`.normalize('NFC');
            if (Array.from(letter).length === 1) base.text = letter;
            else if (base.text.normalize('NFD').includes(mark)) continue; // A second copy of it
            else if (isMark(accent)) marks.set(base, [...(marks.get(base) || []), accent].sort((a, b) => a.order - b.order));
            else alone.add(accent);
        }
        return { letters: chars.filter(char => !isAccent(char) || alone.has(char)), marks };
    }

    /**
     * Take out the dots and underscores that text was written over, those between its words too, where
     * a dot would read as a full stop; the underscores underline it
     */
    fillBlanks(letters) {
        const fillers = letters.filter(char => char.filler);
        if (fillers.length === 0) return letters;
        const text = letters.filter(char => !char.filler);
        const middleOf = char => (char.x0 + char.x1) / 2;
        const isOver = (char, filler) => char.x0 <= middleOf(filler) && char.x1 >= middleOf(filler);
        // Texts written on a blank: from the first letter over it to the last, words and all
        const values = [];
        let at = 0;
        text.forEach((char, i) => {
            while (at < fillers.length && middleOf(fillers[at]) < char.x0) at++;
            if (at === fillers.length || !isOver(char, fillers[at])) return;
            const last = values[values.length - 1];
            // (Words no further apart than words are, where the blank isn't seen for more than a dot or two)
            const isNext = last && text.slice(last.to + 1, i + 1).every((next, k) => next.x0 - text[last.to + k].x1 <= char.size * 0.45);
            if (isNext) last.to = i;
            else values.push({ from: i, to: i });
        });
        // A narrow letter or word at either end can stand between two of the blank's
        const [start, end] = [least(fillers.map(filler => filler.x0)), most(fillers.map(filler => filler.x1))];
        const isTouching = i => {
            if (!text[i - 1] || !text[i]) return false;
            const [from, to] = [text[i - 1].x1, text[i].x0];
            return to - from < text[i].size * 0.15 || (to - from <= text[i].size * 0.45 && fillers.some(filler => filler.x0 < to && filler.x1 > from));
        };
        for (const value of values) {
            while (isTouching(value.from) && text[value.from - 1].x0 > start) value.from--;
            while (isTouching(value.to + 1) && text[value.to + 1].x1 < end) value.to++;
        }
        const isIn = (filler, { from, to }) => middleOf(filler) >= text[from].x0 && middleOf(filler) <= text[to].x1;
        const gone = new Set(fillers.filter(filler => values.some(value => isIn(filler, value))));
        for (const value of values) {
            if ([...gone].some(filler => filler.text === '_' && isIn(filler, value))) for (const char of text.slice(value.from, value.to + 1)) char.underline = true;
        }
        return letters.filter(char => !gone.has(char));
    }

    /**
     * The space characters between each two letters of a line, and their width together. A space
     * counts where it keeps the letters apart: browsers draw one without a width for a break a word
     * could take or a soft hyphen that didn't break the line, and some programs one that the next
     * letter then covers.
     * @param {number} overlap - How far the line's letters usually overlap, zero or below
     * @returns {Array<{count: number, width: number, isTied: boolean}>} One for each gap; isTied: a
     *   space that doesn't break
     */
    spacesBetween(letters, gaps, spaces, size, overlap) {
        const found = gaps.map(() => []);
        const places = new Map(letters.map((char, i) => [char.order, i]));
        const drawn = new Map(spaces.map(own => [own.order, own]));
        let at = 1;
        for (const space of spaces) {
            while (at < letters.length && letters[at].x0 < space.x0 - 0.01) at++;
            // Between the letters it was drawn between, where another text drawn over this one, or a
            // font's wrong widths, put others there
            // (Several can be drawn one after another, but one on the other side of a picture isn't its neighbor)
            const [before, after] = [-1, 1].map(step => {
                let last = space;
                while (drawn.has(last.order + step) && Math.abs((step < 0 ? last.x0 - drawn.get(last.order + step).x1 : drawn.get(last.order + step).x0 - last.x1)) <= size * 0.1) last = drawn.get(last.order + step);
                return last.order + step;
            });
            const [from, to] = [places.get(before), places.get(after)];
            const isDrawnIn = from !== undefined && to > from && letters[to].x0 >= letters[from].x0;
            const i = isDrawnIn ? to : at;
            if (i >= letters.length) continue;
            const [previous, next] = isDrawnIn ? [letters[from], letters[to]] : [letters[i - 1], letters[i]];
            // (Right after a letter, one can begin under its end: a font's wrong width)
            if ((!isDrawnIn || space.x0 < previous.x0 + (previous.x1 - previous.x0) * 0.3) && this.isUnderLetters(space, letters.slice(Math.max(0, i - 3), i + 3))) continue;
            if (!isDrawnIn && (space.x0 < previous.x0 - 0.01 || (previous.x1 > previous.x0 && space.x0 <= previous.x0 + (previous.x1 - previous.x0) * 0.3))) continue;
            const gap = next.x0 - previous.x1;
            const room = gap - Math.min(Math.max(0, previous.tracking), previous.tracking + space.tracking, overlap);
            // Words drawn over each other's ends, by widths that aren't the font's, have their space
            // under the second one
            const isCovered = isDrawnIn && next.x0 > previous.x0 && gap < overlap - size * 0.15;
            // A leader's dots or a bracket may cover most of a space's width, a letter doesn't
            const isApart = /[\p{L}\p{N}\p{M}]/u.test(next.text) ? room > Math.min(size, next.size, previous.size) * 0.03 : next.x0 > space.x0 + 0.01;
            if (!isCovered && !isApart) continue;
            // Drawn twice, as the letters may be
            const last = found[i - 1][found[i - 1].length - 1];
            if (!last || space.x0 - last.x0 > (space.x1 - space.x0) * 0.85) found[i - 1].push(space);
        }
        return found.map(own => ({ count: own.length, width: sum(own.map(space => space.x1 - space.x0)), isTied: own.some(space => space.isTied) }));
    }

    /**
     * Whether a space stands on letters rather than between them, as those LibreOffice draws over an
     * underlined text once more for its line
     */
    isUnderLetters({ x0, x1 }, letters) {
        return x1 > x0 && sum(letters.filter(char => !char.filler).map(char => Math.max(0, Math.min(char.x1, x1) - Math.max(char.x0, x0)))) > (x1 - x0) * 0.75;
    }

    /**
     * How wide each gap of a line has to be to part two words where no space character does
     * @param {Array<number>} gaps - The gaps between its letters
     * @param {Array<{count: number}>} between - See spacesBetween
     * @param {Array<Object>} letters
     * @returns {Array<number>}
     */
    wordGaps(gaps, between, size, letters) {
        // Texts far apart, as in a table's cells, can be written in different ways
        const thresholds = [];
        for (let from = 0; from <= gaps.length; from++) {
            let to = from;
            while (to < gaps.length && gaps[to] <= size * 1.5) to++;
            const isNumber = letters.slice(from, to + 1).every(char => /^\d$/.test(char.text));
            const own = this.gapsOfText(gaps.slice(from, to), between.slice(from, to), size, isNumber);
            // Where some spaces are drawn and others only left out, and nothing is between them and the letters'
            // own gaps, the narrowest left out are a little under the usual width. Not around a single letter, as in
            // letters set apart, nor between digits or before dots.
            const isBare = i => between[from + i].count === 0 && gaps[from + i] > size * 0.06;
            const bare = own.map((_, i) => i).filter(isBare);
            const isTight = between.slice(from, to).some(({ count }) => count > 0) && bare.length > 3 && bare.every((at, k) => k === 0 || at - bare[k - 1] > 1) && bare.every(i => gaps[from + i] >= size * 0.16) &&
                bare.filter(i => gaps[from + i] > size * 0.18).length > 1;
            own.forEach((threshold, i) => {
                const isPart = /^\d$/.test(letters[from + i].text) && /^\d$/.test(letters[from + i + 1].text) || /^[.…\p{M}]/u.test(letters[from + i + 1].text);
                thresholds.push(isTight && !isPart ? Math.min(threshold, size * 0.16) : threshold);
            });
            if (to < gaps.length) thresholds.push(size * 0.18);
            from = to;
        }
        return thresholds;
    }

    /** The same for a text without such gaps */
    gapsOfText(gaps, between, size, isNumber = false) {
        const usual = size * 0.18;
        const thresholds = gaps.map(() => usual);
        const hasSpaces = between.some(({ count }) => count > 0);
        if (!hasSpaces && gaps.length > 3) {
            // Letters set apart by their positions ("D İ L E K Ç E"): most gaps are as wide as a space
            const middle = median(gaps);
            // But where letters also stand close together, the wide gaps are spaces between short words
            const close = gaps.filter(gap => gap < size * 0.05).length;
            // (Digits far apart are numbers of their own, unless there are as many as in one long number)
            const isApart = isNumber && gaps.length < 9 && middle > size * 0.8;
            if (middle > size * 0.12 && !isApart && close < gaps.length * 0.2) return thresholds.fill(middle * 1.6);
            // Narrow spaces: nearly all gaps are next to nothing or clearly more
            const sorted = [...gaps].sort((a, b) => a - b);
            const wide = sorted.findIndex(gap => gap >= size * 0.09);
            const below = Math.max(wide > 0 ? sorted[wide - 1] : 0, size * 0.03);
            if (wide > 0 && (sorted.length - wide >= 2 || sorted[wide] >= size * 0.13) && middle < size * 0.05 && sorted[wide] > below * 1.8) {
                return thresholds.fill(Math.min(usual, (below + sorted[wide]) / 2));
            }
        }
        // A stretch of letters set apart within a line: three gaps or more, all about as wide
        const isLoose = i => gaps[i] > size * 0.12 || between[i].count > 0;
        const stretches = [];
        for (let from = 0, to; from < gaps.length; from = to + 1) {
            to = from;
            while (to < gaps.length && isLoose(to)) to++;
            if (to > from) stretches.push({ from, to, own: gaps.slice(from, to).filter((gap, i) => between[from + i].count === 0) });
        }
        const spaced = stretches.filter(({ own }) => own.length >= 3);
        if (spaced.length === 0) return thresholds;
        const wordGap = median(stretches.filter(({ own }) => own.length > 0 && own.length < 3).flatMap(({ own }) => own));
        for (const { from, to, own } of spaced) {
            const middle = median(own);
            if (middle > size * 0.8 || own.filter(gap => Math.abs(gap - middle) <= middle * 0.25).length < own.length * 0.6) continue;
            // As wide as the gaps between the line's words, they are single letters: "5 x 4 = 20"
            if (!hasSpaces && middle > wordGap * 0.7) continue;
            for (let i = from; i < to; i++) thresholds[i] = Math.max(usual, middle * 1.6);
        }
        return thresholds;
    }

    lineOf(words, y, size) {
        return { words, x0: words[0].x0, x1: most(words.map(word => word.x1)), y, size, text: words.map(word => word.text).join(' ') };
    }

    /**
     * Some words of a line as a line of their own, on their own letters' baseline: the texts of two
     * columns can stand a little higher and lower on one row, or be of different sizes
     */
    partOf(line, words) {
        const chars = words.flatMap(word => word.chars).filter(char => char.x1 > char.x0);
        if (chars.length === 0) return this.lineOf(words, line.y, line.size);
        const size = heaviestGroup(chars.map(char => [char.size, char.x1 - char.x0]), 0.3).value;
        const y = heaviestGroup(chars.filter(char => char.size > size * 0.9).map(char => [char.y, char.x1 - char.x0]), 0.5).value;
        return { ...this.lineOf(words, y, size), ...(line.margin && { margin: line.margin }), ...(line.column && { column: line.column }) };
    }

    // ---- Labels beside texts of several lines ---------------------------------------------------

    /**
     * Put the texts that stand in the middle of a taller one beside them, or at its foot, level with
     * its first line: cells of a table without lines, centered from top to bottom as browsers and
     * spreadsheets do. Read line by line, a label would come after the first line of its own value.
     */
    levelRows(page) {
        const tables = this.tablesOf(page);
        const parts = this.textParts(page.chars.filter(char => !tables.some(table => isInBox(table, (char.x0 + char.x1) / 2, char.y - char.size / 3))));
        const moves = new Map();
        const ends = new Set(); // Those right of the block, where the row's first line ends
        const goesOn = own => parts.some(part => !own.includes(part) && own.some(({ x0, x1, y, size }) => part.x0 < x1 && part.x1 > x0 && Math.abs(part.y - y) <= Math.max(size, part.size) * 1.45));
        // Beside each other on a wide sheet, two pages have nothing across its middle: a label goes by its own one's
        const middle = page.width / 2;
        const isSheet = page.width > page.height * 1.2 && !parts.some(part => part.x0 < middle + page.width * 0.025 && part.x1 > middle - page.width * 0.025);
        const isBeside = (part, other) => !isSheet || (part.x0 < middle) === (other.x0 < middle);
        for (const lines of this.textBlocks(parts)) {
            const besideOf = own => parts.filter(part => isBeside(part, own[0]) && part.y > own[0].y - 1 && part.y < own[own.length - 1].y + 1 && !own.includes(part));
            const all = besideOf(lines);
            if (all.length === 0) continue;
            // A paragraph over or under the table can stand as close as its lines, but runs over all of its columns
            const [top, bottom] = [least(all.map(part => part.y)), most(all.map(part => part.y))];
            const isAcross = line => all.some(part => part.x1 > line.x0 && part.x0 < line.x1);
            const start = lines.findLastIndex(line => line.y < top - line.size * 0.6 && isAcross(line)) + 1;
            const end = lines.findIndex(line => line.y > bottom + line.size * 0.6 && isAcross(line));
            const block = lines.slice(start, end < 0 ? lines.length : end);
            if (block.length < 2) continue;
            const [first, last] = [block[0], block[block.length - 1]];
            const [x0, x1] = [least(block.map(part => part.x0)), most(block.map(part => part.x1))];
            const beside = besideOf(block);
            if (beside.length === 0 || beside.some(part => part.x1 > x0 - first.size * 0.1 && part.x0 < x1 + first.size * 0.1)) continue;
            // Set as wide apart as the block's lines are, one right under another at its left edge
            // (after the mark of an item) is that text's next line
            const pitch = most(block.slice(1).map((line, i) => line.y - block[i].y));
            const isNextLine = ([part]) => parts.some(other => other.chars.slice(0, 4).some(char => Math.abs(char.x0 - part.x0) <= 1) && other.x1 > part.x1 && isBetween(part.y - other.y, part.size, pitch * 1.05));
            // The mark of an item right before the line it is level with, under a heading or another item's text
            const isMark = ([part]) => LIST_MARKER.test(part.chars.map(({ text }) => text).join('').trim()) && part.length <= 5 &&
                block.some((line, i) => i > 0 && Math.abs(line.y - part.y) <= 0.5 && isBetween(line.x0 - part.x1, 0, line.size * 5) &&
                    (BULLET.test(part.chars.map(({ text }) => text).join('').trim()) || Math.abs(line.x0 - block[0].x0) > 1.2 || this.hadRoom(block, i - 1) || (block[i - 1].chars.every(char => char.bold) && !line.chars.every(char => char.bold || char.text === ' '))));
            for (const column of this.textColumns(beside)) {
                const rows = this.rowsBeside(block, column) || [];
                const isOff = ({ label }) => label.every(part => block.every(({ y }) => Math.abs(y - part.y) > part.size * 0.17));
                // Where one of several stands between two lines, so in the middle, the others do too
                const areCentered = rows.length > 1 && rows.some(isOff);
                // As long as the text beside it, or going on over or under it, one is a column of its own
                const isLong = ({ label, line, foot }) => line !== foot &&
                    sum(label.map(part => part.length)) > sum(block.slice(block.indexOf(line), block.indexOf(foot) + 1).map(part => part.length)) * 0.6;
                if (rows.some(isLong) || rows.some(({ label }) => this.isRunningText(label))) continue;
                for (const row of rows) {
                    const { label, line, foot } = row;
                    // Or a word of a line whose spaces are stretched wide
                    const isInLine = parts.some(part => !label.includes(part) && !block.includes(part) && label.some(({ x0, x1, y, size }) => Math.abs(part.y - y) <= 0.6 &&
                        Math.max(part.x0 - x1, x0 - part.x1) < size * 4) && goesOn([part]));
                    // Nor does it go by a text beyond a nearer one of several lines
                    const isBeyond = parts.some(part => part.y > line.y - 1 && part.y < foot.y + 1 && goesOn([part]) &&
                        (part.x0 > label[0].x1 && part.x1 < x0 || part.x0 > x1 && part.x1 < label[0].x0));
                    if (block.indexOf(foot) - block.indexOf(line) > 14 || goesOn(label) || isNextLine(label) || isMark(label) || isInLine || isBeyond) continue;
                    const shift = line.y - label[0].y;
                    if (line === foot || Math.abs(shift) <= SAME_POSITION * 0.8) continue;
                    if (areCentered || isOff(row) || this.isRowLike(parts, block, label, foot)) {
                        // Beside two texts, level with the one that starts higher
                        for (const part of label) moves.set(part, Math.min(shift, moves.has(part) ? moves.get(part) : shift));
                        if (label[0].x0 > x1) ends.add(label[0]);
                    }
                }
            }
            const atFoot = this.rowsAtFoot(block, beside);
            // (A text right under another, or one of a column as long as the block, is a line of a column of its own)
            const isOver = (part, other) => other.x0 < part.x1 && other.x1 > part.x0;
            const isUnder = ([part]) => parts.some(other => isOver(part, other) && other.y < part.y && part.y - other.y <= Math.max(part.size, other.size) * 1.45);
            const lettersOf = own => sum(own.map(({ length }) => length));
            const isInColumn = ([part]) => lettersOf(beside.filter(other => isOver(part, other))) > lettersOf(block) * 0.6;
            for (const [part, shift] of atFoot.some(row => isUnder(row) || isNextLine(row) || isMark(row) || isInColumn(row)) ? [] : atFoot) {
                if (!moves.has(part)) moves.set(part, shift);
                if (part.x0 > x1) ends.add(part);
            }
        }
        // A row's short texts move together or not at all
        const isLeft = part => parts.some(other => other !== part && Math.abs(other.y - part.y) <= 0.6 && !moves.has(other) && !goesOn([other]));
        for (let left; (left = [...moves.keys()].filter(isLeft)).length > 0;) for (const part of left) moves.delete(part);
        if (moves.size === 0) return;
        // A table with lines only across is told by its rows as they stand
        const copyOf = list => list.map(item => ({ ...item }));
        const { tables: ruled } = findPageTables({ ...page, tables: null, rules: copyOf(page.rules), fills: copyOf(page.fills), lines: this.buildLines(copyOf(page.chars)).filter(line => !line.overlay) });
        for (const [part, shift] of moves) {
            const { x0, x1, y, size, chars } = part;
            if (ruled.some(table => isInBox(table, (x0 + x1) / 2, y - size / 3))) continue;
            const isBehind = box => box.x0 > x0 - 3 && box.x1 < x1 + 3 && box.y0 > y - size * 1.4 && box.y1 < y + size * 0.6;
            for (const rule of page.rules) if (rule.horizontal && isBehind(ruleBox(rule))) rule.at += shift;
            for (const fill of page.fills.filter(isBehind)) Object.assign(fill, { y0: fill.y0 + shift, y1: fill.y1 + shift });
            for (const char of chars) Object.assign(char, { y: char.y + shift, isLevelled: true });
            if (ends.has(part)) chars[chars.length - 1].endsRow = true;
        }
    }

    /** A page's letters as texts on one baseline, parted where a wide gap is: { chars, x0, x1, y, size } */
    textParts(chars) {
        const rows = [];
        const byPlace = new Map();
        for (const char of chars) {
            if (char.size <= MIN_TEXT_SIZE) continue;
            const key = Math.round(char.y);
            // (A hair apart, two baselines can round to different points, and further apart to one)
            const row = [key, key - 1, key + 1].flatMap(own => byPlace.get(own) || []).find(own => Math.abs(own[0].y - char.y) <= 0.6);
            if (row) {
                row.push(char);
                continue;
            }
            rows.push([char]);
            byPlace.set(key, [...(byPlace.get(key) || []), rows[rows.length - 1]]);
        }
        for (const row of rows) row.sort((a, b) => a.x0 - b.x0);
        // Where texts after a wide gap start in other rows, a narrower one parts two columns too
        const starts = [];
        for (const row of rows) {
            const letters = row.filter(char => char.text !== ' ');
            letters.forEach((char, i) => { if (i > 0 && char.x0 - letters[i - 1].x1 > char.size * 1.5) starts.push(char.x0); });
        }
        const parts = [];
        for (const row of rows) {
            let part = null;
            for (const char of row) {
                if (char.text === ' ') continue;
                // (A row's number stands nearer to its text)
                const isNumber = part && part.chars.length <= 4 && /^\d{1,3}[.)]?$/.test(part.chars.map(({ text }) => text).join(''));
                if (part && char.x0 - part.x1 <= char.size * (isNumber ? 0.6 : 1.5) && !(char.x0 - part.x1 > char.size * 0.8 && starts.filter(x => Math.abs(x - char.x0) <= 0.6).length > 1)) {
                    part.x1 = Math.max(part.x1, char.x1);
                    part.chars.push(char);
                } else {
                    parts.push(part = { x0: char.x0, x1: char.x1, y: char.y, chars: [char], row });
                }
            }
        }
        for (const part of parts) {
            part.size = median(part.chars.map(char => char.size));
            const letters = new Set(part.chars);
            part.chars = part.row.filter(char => letters.has(char) || (char.text === ' ' && char.x0 > part.x0 && char.x1 < part.x1));
            part.length = letters.size;
        }
        // Raised marks belong to the text they stand at
        const isMark = part => part.length <= 3 && parts.some(other => part.size <= other.size * 0.85 && Math.abs(other.y - part.y) < other.size &&
            part.x0 < other.x1 + other.size && part.x1 > other.x0 - other.size);
        return parts.filter(part => !isMark(part)).sort((a, b) => a.y - b.y || a.x0 - b.x0);
    }

    /** The texts of two lines or more under each other, evenly spaced and with one left edge, middle or right edge */
    textBlocks(parts) {
        const blocks = [];
        const taken = new Set();
        const isUnder = (part, other) => other.y - part.y > part.size * 0.8 && other.x0 < part.x1 && other.x1 > part.x0 &&
            Math.abs(other.size - part.size) <= 0.6 && Math.abs(other.x0 - part.x0) <= part.size * 3.5;
        parts.forEach((start, from) => {
            if (taken.has(start)) return;
            const run = [start];
            for (let i = from + 1; i < parts.length; i++) {
                const last = run[run.length - 1];
                if (parts[i].y - last.y > last.size * 2.6) break;
                if (isUnder(last, parts[i]) && !taken.has(parts[i])) run.push(parts[i]);
            }
            for (const part of run) taken.add(part);
            // Rows are parted by more than a line's distance
            const step = least(run.slice(1).map((part, i) => part.y - run[i].y));
            let block = [start];
            for (const part of [...run.slice(1), null]) {
                // (A colon starts the value of another row)
                if (part && part.y - block[block.length - 1].y <= step * 1.12 + 0.5 && part.chars[0].text[0] !== ':') {
                    block.push(part);
                    continue;
                }
                blocks.push(block);
                block = [part];
            }
        });
        const isEven = (own, place) => most(own.map(place)) - least(own.map(place)) <= 1.2;
        return blocks.filter(block => block.length > 1 && block[0].x1 - block[0].x0 > block[0].size * 4 &&
            [[block.slice(1), part => part.x0], [block, part => part.x0 + part.x1], [block, part => part.x1]].some(([own, place]) => isEven(own, place)));
    }

    /** Texts beside a block by the columns they stand in, each as its own blocks from the top down */
    textColumns(parts) {
        const columns = [];
        for (const part of [...parts].sort((a, b) => a.x0 - b.x0)) {
            const column = columns[columns.length - 1];
            if (column && part.x0 < column.x1) {
                column.parts.push(part);
                column.x1 = Math.max(column.x1, part.x1);
            } else {
                columns.push({ x1: part.x1, parts: [part] });
            }
        }
        return columns.map(column => {
            const labels = [];
            for (const part of column.parts.sort((a, b) => a.y - b.y)) {
                const label = labels[labels.length - 1];
                if (label && part.y - label[label.length - 1].y <= part.size * 1.45) label.push(part);
                else labels.push([part]);
            }
            return labels;
        });
    }

    /**
     * Share the lines of a block among the labels in one column beside it, so that each stands in the
     * middle of its own, or one alone at the foot of all of them
     * @returns {?Array<{label: Array<Object>, line: Object, foot: Object}>} line and foot: the first and
     *   the last line of each; null if the labels don't stand so
     */
    rowsBeside(block, labels) {
        const middleOf = own => (own[0].y + own[own.length - 1].y) / 2 - own[0].size * 0.3;
        // Each level with a line, the first with the first: rows set from the top
        const isLevel = ([part], lines) => lines.some(line => Math.abs(line.y - part.y) <= 0.6);
        if (labels.length > 1 && isLevel(labels[0], block.slice(0, 1)) && labels.every(label => isLevel(label, block))) return null;
        const rows = [];
        let from = 0;
        for (const label of labels) {
            let to = from + label.length - 1;
            while (to < block.length && Math.abs(middleOf(block.slice(from, to + 1)) - middleOf(label)) > label[0].size * 0.14) to++;
            if (to >= block.length) break;
            rows.push({ label, line: block[from], foot: block[to] });
            from = to + 1;
        }
        // After several, the text under the table can follow at the same distance, if their lines are full
        const isFull = ({ line, foot }) => block.slice(block.indexOf(line), block.indexOf(foot)).every(own => !this.hadRoom(block, block.indexOf(own)));
        if (rows.length === labels.length && (from === block.length || (rows.length > 1 && rows.every(isFull)))) return rows;
        const [label] = labels;
        const [line, foot] = [block[0], block[block.length - 1]];
        // (The next word had room on a sentence's last line over it: the label's own text starts at the foot)
        const above = block.length > 1 ? block[block.length - 2].chars.map(({ text }) => text).join('').trim() : '';
        const startsThere = /\p{Ll}{3}[.!?]["”’)]?$/u.test(above) && this.hadRoom(block, block.length - 2) && /^\p{Lu}/u.test(foot.chars[0].text);
        const isAtFoot = labels.length === 1 && label.length === 1 && label[0].x1 < line.x0 && Math.abs(label[0].y - foot.y) <= 1 && !startsThere;
        return isAtFoot ? [{ label, line, foot }] : null;
    }

    /**
     * The texts beside a block of several rows that stand level with the last line of each, as
     * spreadsheets set them, and how far each has to go up. Rows set from the top look alike but for
     * their lines: a row's lines wrap where the next word had no room, and only its last can end before.
     * @returns {Array<Array>} [text, shift]
     */
    rowsAtFoot(block, beside) {
        const feet = beside.map(part => block.findIndex(line => Math.abs(line.y - part.y) <= 1));
        const isFoot = i => feet.includes(i);
        // (An amount after its row's last line reads well where it is)
        if (beside.every(part => part.x0 > block[0].x0) || beside.some(part => this.isRunningText([part])) || isFoot(-1) || new Set(feet).size < 2 || !isFoot(block.length - 1)) return [];
        // (Only of lines with one left edge, and not by the longest line alone, which always looks full)
        if (block.some(line => Math.abs(line.x0 - block[0].x0) > 1.2)) return [];
        const hadRoom = i => this.hadRoom(block, i);
        const inner = block.slice(0, -1).map((_, i) => i);
        const wrapped = inner.filter(i => !isFoot(i));
        if (wrapped.some(hadRoom) || (wrapped.length < 2 && !wrapped.some(i => /^\p{Ll}/u.test(block[i + 1].chars[0].text)))) return [];
        // From the top, the first line would have a text beside it, and each one after which none begins be full
        if (isFoot(0) && !inner.some(i => isFoot(i) && !isFoot(i + 1) && hadRoom(i))) return [];
        return beside.map((part, k) => {
            let start = feet[k];
            while (start > 0 && !isFoot(start - 1)) start--;
            return [part, block[start].y - part.y];
        }).filter(([, shift]) => shift < -SAME_POSITION);
    }

    /** Whether a sentence begun before lines ends in them, as in a column of prose: they are no label then */
    isRunningText(own) {
        // (After a word, not an abbreviation such as "Av.")
        return /^\p{Ll}.*\p{Ll}{4}[.;!?]/u.test(own.map(({ chars }) => chars.map(({ text }) => text).join('')).join(''));
    }

    /** Whether the first word of the line after it had room on a block's line, which so didn't wrap */
    hadRoom(block, i) {
        const { x0, chars } = block[i + 1];
        const letters = chars.filter(char => char.text !== ' ');
        const isGap = (char, k) => k > 0 && (char.x0 - letters[k - 1].x1 > char.size * 0.18 || chars.some(space => space.text === ' ' && space.x0 > letters[k - 1].x0 && space.x0 < char.x0));
        const end = letters.findIndex(isGap);
        const word = letters[(end < 0 ? letters.length : end) - 1];
        return block[i].x1 + word.size * 0.25 + word.x1 - x0 <= most(block.map(part => part.x1));
    }

    /**
     * Whether a label level with a later line of a block belongs to all of it: nothing stands close
     * over or under the block, and another row of the page has the same two columns
     */
    isRowLike(parts, block, label, foot) {
        const [first, last] = [block[0], block[block.length - 1]];
        if (foot !== last) return false;
        const step = (last.y - first.y) / (block.length - 1);
        const [x0, x1] = [least(block.map(part => part.x0)), most(block.map(part => part.x1))];
        // (But for a paragraph that runs over both columns)
        const isClose = part => !block.includes(part) && (part.x0 >= label[0].x1 || part.x1 <= label[0].x0) && part.x0 < x1 && part.x1 > x0 && part.y > first.y - step * 1.12 - 0.5 && part.y < last.y + step * 1.12 + 0.5;
        if (parts.some(isClose)) return false;
        const others = parts.filter(part => part.y < first.y - 1 || part.y > last.y + 1);
        const isAt = (part, other) => Math.abs(part.x0 - other.x0) <= 1 || Math.abs(part.x1 - other.x1) <= 1;
        return others.some(part => isAt(part, label[0]) && others.some(other => other !== part && Math.abs(other.y - part.y) <= 1 && Math.abs(other.x0 - block[block.length - 1].x0) <= 1));
    }

    // ---- Fractions, line numbers and split words -------------------------------------------------

    /**
     * Write each fraction drawn as one text over another, with a line between, as `a/b` on the line
     * it belongs to: read line by line, its two halves would leave the formula
     */
    writeFractions(page) {
        const across = page.rules.filter(rule => rule.horizontal && rule.thickness <= 2 && rule.to - rule.from >= 3 && rule.to - rule.from < page.width * 0.5);
        if (across.length === 0 || across.length > 500) return;
        const down = page.rules.filter(rule => !rule.horizontal);
        const written = new Set();
        for (const rule of across) {
            const { at, from, to } = rule;
            // A table's line, or one of several under each other
            if (down.some(({ at: x, from: top, to: bottom }) => x > from - RULE_JOIN && x < to + RULE_JOIN && top < at + RULE_JOIN && bottom > at - RULE_JOIN)) continue;
            const near = page.chars.filter(char => !written.has(char) && char.size > 1 && Math.abs(char.y - at) < char.size * 1.6 &&
                char.x1 > from - char.size * 6 && char.x0 < to + char.size * 6);
            const isWithin = char => (char.x0 + char.x1) / 2 > from - 1 && (char.x0 + char.x1) / 2 < to + 1;
            const part = (least, most) => {
                const chars = near.filter(char => isWithin(char) && char.y - at > char.size * least && char.y - at < char.size * most);
                const letters = chars.filter(char => char.text !== ' ');
                if (letters.length === 0) return null;
                const [x0, x1] = [Math.min(...letters.map(char => char.x0)), Math.max(...letters.map(char => char.x1))];
                const { y, size } = letters[0];
                // One line of text, on its own between the ends of the rule
                const isAlone = letters.every(char => Math.abs(char.y - y) <= size * 0.4) && !near.some(char => char.text !== ' ' && !chars.includes(char) &&
                    Math.abs(char.y - y) < size * 0.12 && char.x1 > from - size * 0.4 && char.x0 < to + size * 0.4);
                return isAlone && Math.abs(x0 + x1 - from - to) <= Math.max(8, (to - from) * 0.2) ? { chars, letters, width: x1 - x0 } : null;
            };
            const [over, under] = [part(-0.95, 0.05), part(0.55, 1.5)];
            if (!over || !under || (Math.max(over.width, under.width) < (to - from) * 0.6 && to - from > over.letters[0].size * 1.5)) continue;
            // The rest of the formula, level with the line and next to it
            const operand = near.filter(char => char.text !== ' ' && !isWithin(char) && char.y - at > char.size * 0.08 && char.y - at < char.size * 0.5 &&
                Math.max(from - char.x1, char.x0 - to) < char.size * 1.5)
                .sort((a, b) => Math.max(from - a.x1, a.x0 - to) - Math.max(from - b.x1, b.x0 - to))[0];
            if (!operand) continue;
            // A sum's total or a name over a title looks the same: a formula has a sign next to it, or whole numbers alone
            const isNumber = ({ letters }) => letters.length <= 3 && letters.every(char => /\d/.test(char.text));
            if (!/[=+\-\u2212\u2013×x*·÷/()%<>≤≥≈]/.test(operand.text) && !(isNumber(over) && isNumber(under))) continue;

            const textOf = ({ chars }) => this.buildLines(chars.map(char => ({ ...char }))).flatMap(line => line.words);
            const inBrackets = words => (words.length === 1 && /^(?:[\p{L}\p{N}]+|\d+[.,]\d+)$/u.test(words[0].text) ? words.flatMap(word => word.chars)
                : [{ ...words[0].chars[0], text: '(', startsWord: false }, ...words.flatMap(word => word.chars),
                    { ...words[0].chars[0], text: ')', startsWord: false }]);
            const [top, bottom] = [textOf(over), textOf(under)].map(words => {
                words[0].chars[0].startsWord = false;
                return inBrackets(words);
            });
            const letters = [...top, { ...top[0], text: '/', startsWord: false }, ...bottom];
            const step = (to - from) / letters.length;
            letters.forEach((char, i) => {
                Object.assign(char, { x0: from + step * i, x1: from + step * (i + 1), y: operand.y, size: operand.size, spaced: 0 });
                written.add(char);
            });
            letters[0].startsWord = true;
            Object.assign(letters[0], { spacesBefore: 1, spacesWidth: 0, besideFraction: true });
            letters[letters.length - 1].endsFraction = true;
            const gone = new Set([...over.chars, ...under.chars]);
            page.chars = page.chars.filter(char => !gone.has(char)).concat(letters);
            page.rules = page.rules.filter(other => other !== rule);
            this.addFinding('pdfFractions', letters.map(char => (char.startsWord ? ' ' : '') + char.text).join(''), page.number);
        }
    }

    /**
     * Take the line numbers out of the margin (Word's Line Numbers): numbers left of the text that
     * count its lines, by ones or by a step, wrapped lines too. A numbered list counts its items.
     */
    takeLineNumbers(pages) {
        for (const page of pages) {
            const numbered = page.lines.map((line, at) => ({ line, at, number: /^\d{1,4}$/.test(line.words[0].text) ? Number(line.words[0].text) : null }))
                .filter(({ line, number }) => number !== null && (line.words.length === 1 || line.words[1].gap > line.size * 0.5));
            const edge = heaviestGroup(numbered.map(({ line }) => [line.words[0].x1, 1]), 1.5);
            const start = heaviestGroup(numbered.map(({ line }) => [line.words[0].x0, 1]), 1.5);
            const isAligned = ({ line }) => (edge.weight >= start.weight ? Math.abs(line.words[0].x1 - edge.value) : Math.abs(line.words[0].x0 - start.value)) <= 1.5;
            const column = numbered.filter(isAligned);
            const right = most(column.map(({ line }) => line.words[0].x1));
            const text = column.filter(({ line }) => line.words.length > 1);
            if (text.length < 5) continue;
            const numberedLines = new Set(column.map(({ line }) => line));
            const step = median(column.slice(1).map(({ number }, i) => number - column[i].number));
            const counts = column.slice(1).filter(({ number, at }, i) => number - column[i].number === step && at - column[i].at === step).length;
            // They stand beside lines that carry on a sentence from a full line before, unlike a list's or a
            // table's rows, and nothing else is out there
            const end = most(page.lines.map(line => line.x1));
            const isFull = line => line.x1 > end - (end - right) * 0.2 && end > page.width * 0.7 &&
                line.words.slice(numberedLines.has(line) ? 2 : 1).every(word => word.gap < line.size * 1.5);
            const goesOn = text.filter(({ line, at }) => at > 0 && /^\p{Ll}/u.test(line.words[1].text) && isFull(page.lines[at - 1])).length;
            const outside = page.lines.filter(line => line.x0 < right && !column.some(entry => entry.line === line)).length;
            if (step < 1 || counts < (column.length - 1) * 0.8 || column.length * step < page.lines.length * 0.7 ||
                goesOn < text.length * 0.2 || outside > page.lines.length * 0.1) continue;
            for (const { line } of column) {
                this.addFinding('pdfLineNumbers', line.words[0].text, page.number);
                const words = line.words.slice(1);
                if (words.length === 0) {
                    page.lines.splice(page.lines.indexOf(line), 1);
                    continue;
                }
                Object.assign(words[0], { gap: 0, spaces: 0, spacesWidth: 0 });
                const size = heaviestGroup(words.flatMap(word => word.chars.map(char => [char.size, char.x1 - char.x0])), 0.3).value;
                page.lines[page.lines.indexOf(line)] = this.lineOf(words, line.y, size);
            }
        }
    }

    /**
     * What the document says of its own spelling, for the words split at the ends of lines: its
     * whole words, its words with a hyphen, whether it splits words at all, whether it writes the
     * space a line ends with, whether it does so only where a line wraps, and the fonts whose soft hyphens only split words
     * @returns {Object} { words, starts, hyphenated, splits, endsSpaces, marksWraps, softFonts }
     */
    vocabularyOf(pages) {
        const words = new Set();
        const hyphenated = new Set();
        const ends = [];
        const bare = text => text.toLocaleLowerCase('tr').replace(/\u2010/g, '-').replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}-]+$/gu, '');
        // Many fonts name their only hyphen as the soft one. Where a font has both, and the soft ones
        // stand only at the ends of lines, they are what split the words there.
        const [softFonts, hardFonts, softInside] = [new Set(), new Set(), new Set()];
        let [full, spaced] = [0, 0];
        // Lines that surely wrap, and those that surely end a paragraph; and how many of them say so
        const [wrapped, ended] = [{ count: 0, shown: 0 }, { count: 0, shown: 0 }];
        for (const { lines, width } of pages) {
            for (const { words: own } of lines) {
                own.forEach(({ chars }, i) => chars.forEach((char, k) => {
                    if (char.text !== '-') return;
                    const isEnd = i === own.length - 1 && k === chars.length - 1;
                    (!char.soft ? hardFonts : isEnd ? softFonts : softInside).add(char.font);
                }));
            }
            lines.forEach((line, at) => {
                const { chars } = line.words[line.words.length - 1];
                const isSpaced = Boolean(chars[chars.length - 1].spaceAfter);
                const isFinished = SENTENCE_END.test(line.text);
                const below = lines[at + 1];
                if (below && !isFinished && /^\p{Ll}/u.test(below.text) && !LINE_HYPHEN.test(line.text) && line.x1 >= width * 0.7) {
                    wrapped.count++;
                    if (isSpaced) wrapped.shown++;
                } else if (isFinished && line.x1 < width * 0.7) {
                    ended.count++;
                    if (!isSpaced) ended.shown++;
                }
                line.words.forEach((word, i) => {
                    const text = bare(word.text);
                    const isLast = i === line.words.length - 1;
                    const before = i === 0 && at > 0 ? lines[at - 1].words[lines[at - 1].words.length - 1].text : '';
                    if (LINE_HYPHEN.test(word.text)) {
                        ends.push(text.replace(/-+$/, ''));
                        return;
                    }
                    // The rest of a split word is no word
                    if (text === '' || LINE_HYPHEN.test(before)) return;
                    if (text.includes('-')) {
                        hyphenated.add(text);
                        for (const part of text.split('-')) words.add(part);
                    } else {
                        words.add(text);
                    }
                    if (!isLast || line.x1 < width * 0.7) return;
                    full++;
                    if (word.chars[word.chars.length - 1].spaceAfter) spaced++;
                });
            });
        }
        // Halves that aren't words of the document were split by the program that made it
        const halves = ends.filter(text => /^\p{L}{2,}$/u.test(text));
        const broken = halves.filter(text => !words.has(text)).length;
        // By their first letters, to look up those that start alike
        const starts = new Map();
        for (const word of words) {
            const key = word.slice(0, 3);
            if (!starts.has(key)) starts.set(key, []);
            starts.get(key).push(word);
        }
        return {
            words, starts, hyphenated, splits: broken >= 3 && broken > halves.length * 0.5, endsSpaces: full >= 3 && spaced >= full * 0.8,
            // Word ends every line with a space, a paragraph's last one too, and browsers none
            marksWraps: wrapped.count >= 3 && wrapped.shown >= wrapped.count * 0.95 && ended.count >= 2 && ended.shown >= ended.count * 0.9,
            softFonts: new Set([...softFonts].filter(font => hardFonts.has(font) && !softInside.has(font)))
        };
    }

    /**
     * How the last word of a line and the first of the next go together
     * @param {Object} last - The word that ends a line
     * @param {Object} next - The word that starts the next
     * @param {Object} line - The line `last` ends
     * @returns {{space: boolean, hyphen: boolean, guessed: boolean}} space: they are two words;
     *   hyphen: false for one that only split the word; guessed: it might have, but was kept
     */
    lineBreak(last, next, line) {
        const [end, start] = [last.text, next.text];
        const apart = { space: true, hyphen: true, guessed: false };
        const joined = { space: false, hyphen: true, guessed: false };
        const spaceAfter = Boolean(last.chars[last.chars.length - 1].spaceAfter);
        if (LINE_HYPHEN.test(end)) {
            const known = this.hyphenBreak(end, start, last.chars[last.chars.length - 1]);
            if (known !== 'part') return { space: false, hyphen: false, guessed: false };
            // "alt- ve üst": the hyphen stands for the word that follows later. A space character after
            // the hyphen says nothing: Word writes one wherever a line ends
            if (CONJUNCTION.test(start) || (line.words.length === 1 && LIST_MARKER.test(end))) return apart;
            return { ...joined, guessed: this.isSplitWord(end, start) && !this.isKnownCompound(end, start) };
        }
        if (last.chars[last.chars.length - 1].isBroken) return joined;
        if (spaceAfter) return apart;
        // A file number, "2024/" and "1234"
        if (/\d\/$/.test(end) && /^\d/.test(start)) return joined;
        if (this.isBrokenValue(end, start, line)) return joined;
        const isAddress = /:\/\/|www\.|@/i.test(end) && !/^(?:https?:|www\.)/i.test(start) && !/[,;)]$/.test(end);
        if (isAddress && (/[?&=_%#@]$/.test(end) || /^[/?&=_#.]\w/.test(start) || (/[=&?_%]/.test(start) && !start.includes('@')) ||
            (/[/.]$/.test(end) && /^[\w-]+(?:[./][\w-]+)*(?:\/|\.(?:html?|aspx?|php|jsp|pdf|docx?|com|org|net|gov|edu|tr))[.,;)]*$/i.test(start)))) return joined;
        // The document ends its lines with a space where a word ends, and here there is none
        const fills = line.words.length === 1 && last.chars.length > 20 && /[\p{L}\p{N}]/u.test(end);
        if (this.vocabulary && this.vocabulary.endsSpaces && (isAddress || fills)) return joined;
        return apart;
    }

    /**
     * Whether a date or an amount wider than its cell was broken between two digits: the line has no
     * room for one more, and only the two pieces together are a whole one
     */
    isBrokenValue(end, start, line) {
        const isWhole = text => /^(?:\d{1,2}([./])\d{1,2}\1(?:\d{2}|(?:19|20)\d{2})|\d{1,3}(?:\.\d{3})*,\d{2})$/.test(text);
        const isFull = line.isFullValue || (Boolean(line.cellWidth) && line.words.length === 1 && line.x1 - line.x0 + line.size * 0.5 > line.cellWidth - 11);
        return isFull && /\d$/.test(end) && /^\d{1,3}$/.test(start) && isWhole(end + start) && !isWhole(end);
    }

    /** Whether a hyphen at the end of a line can have split a word: letters of one case around it */
    isSplitWord(end, start) {
        // A vowel alone is a syllable: "a-" and "tanma"; "e-" is a word of its own, "e-posta"
        if (/(?:^|[^\p{L}\p{N}-])[aıioöuü][-\u2010]$/u.test(end) && /^\p{Ll}{3}/u.test(start)) return true;
        return !/[-\u2010]\p{L}+[-\u2010]$/u.test(end) &&
            ((/\p{L}{2,}[-\u2010]$/u.test(end) && /^\p{Ll}{2}/u.test(start)) || (/\p{Lu}{2,}[-\u2010]$/u.test(end) && /^\p{Lu}{2}/u.test(start))) &&
            !/[@\d]|:\/\/|www\./.test(end) && !/@|:\/\//.test(start);
    }

    /** The two halves of a word around the hyphen that ends a line, in small letters, without punctuation */
    halvesOf(end, start) {
        return [/(\p{L}+)[-\u2010]$/u.exec(end)[1], /^\p{L}+/u.exec(start)[0]].map(text => text.toLocaleLowerCase('tr'));
    }

    /** Whether the document, or usage, writes the word with a hyphen of its own: "kayıp-kaçak" */
    isKnownCompound(end, start) {
        const [left, right] = this.halvesOf(end, start);
        const { words, hyphenated } = this.vocabulary || { words: new Set(), hyphenated: new Set() };
        if (hyphenated.has(`${left}-${right}`)) return true;
        // With another ending: "kayıp-kaçak" for "kayıp-kaçağın"
        const stem = `${left}-${right.slice(0, Math.max(3, Math.min(right.length - 1, 4)))}`;
        if ([...hyphenated].some(word => word.startsWith(stem))) return true;
        if (words.has(left + right)) return false;
        const isHalf = (text, isRight) => COMPOUND_WORDS.some(word => text === word || (isRight && word.length >= 4 && text.startsWith(word.slice(0, -1))));
        return isHalf(left, false) && isHalf(right, true);
    }

    /**
     * Whether a hyphen at the end of a line only split the word, or is part of it
     * @param {Object} hyphen - The hyphen's own letter
     * @returns {string} 'split' or 'part'
     */
    hyphenBreak(end, start, hyphen) {
        if (hyphen.soft && this.vocabulary && this.vocabulary.softFonts.has(hyphen.font)) return 'split';
        if (!this.isSplitWord(end, start)) return 'part';
        // Browsers and typesetters write this one only where they split a word
        if (end.endsWith('\u2010')) return 'split';
        if (this.isKnownCompound(end, start)) return 'part';
        const [left, right] = this.halvesOf(end, start);
        const { words, starts, splits } = this.vocabulary || { words: new Set(), starts: new Map(), splits: false };
        const whole = left + right;
        if (words.has(whole) || (starts.get(whole.slice(0, 3)) || []).some(word => word.length > left.length + 2 && (word.startsWith(whole) || (whole.startsWith(word) && whole.length - word.length <= 5)))) return 'split';
        // "alacaklı-" and "ve borçlu", unless the document splits its words: "çerçe-" and "ve"
        // Nor is a word split after a consonant with a vowel to follow: "ALACAK-" and "İLE"; and only
        // short ones ("fa-ile") have two vowels there, so not "ANAPARA-" and "İLE" either
        if (CONJUNCTION.test(start)) return splits && !words.has(left) && !(/^i/.test(right) && (left.length > 3 || /[^aeıioöuüâîû]$/.test(left))) ? 'split' : 'part';
        const isWord = text => (words.has(text) && text.length > 2) || SHORT_WORDS.has(text);
        // A surname of two words: "ÖRNEKOĞLU-DENEMECİ"
        if ((isWord(left) && isWord(right)) || /.o[gğ]lu$/.test(left)) return 'part';
        // What follows is only an ending, or too short for a word of its own
        if (isWordEnding(right) || (right.length <= 3 && !words.has(right)) || (left.length <= 2 && !SHORT_WORDS.has(left))) return 'split';
        return splits ? 'split' : 'part';
    }

    // ---- Headers and footers -------------------------------------------------------------------

    /**
     * Take the lines repeated at the top and bottom of the pages, and the page numbers, out of the
     * pages. The rest of a page is its body. Numbers that count the pages 1, 2, 3, as the UYAP editor does, become
     * the UDF's own page number; others are left out.
     *
     * Only what is certain to belong to the edge is taken: a line has to stand there on the pages
     * alike but for a page number, and a number counts as one only where it can't be anything else
     * (see validNumbers). A line whose other numbers differ, such as a file number, an annex or a
     * hearing's date, is its page's own text.
     * @param {Array<Object>} pages - The pages with text
     * @param {boolean} [isWhole] - Whether the file has no others, such as scans, which would show them too
     * @returns {{header: Array<Object>, footer: Array<Object>, pageNumber: Object|null}} The repeated lines as
     *   paragraphs, and the formatting of the page number, or null when there is none to write
     */
    takeHeadersAndFooters(pages, isWhole = true) {
        const result = { header: [], footer: [], pageNumber: null };
        // The numbers taken out: { page, number } (see pageNumbersIn), for each edge
        const counted = { header: [], footer: [], side: pages.filter(page => page.sideNumber).map(page => ({ page, number: page.sideNumber })) };
        this.measureText(pages);
        const named = { header: [], footer: [] };
        // The footers first: whether the text runs on over a header shows in the last lines before it
        for (const edge of ['footer', 'header']) {
            const units = pages.flatMap(page => this.edgeUnits(page, edge));
            if (isWhole) this.markOutside(units, pages, edge);
            this.validNumbers(units, pages, edge);
            const taken = this.repeatedUnits(units, pages, edge, counted[edge]);
            this.markMargin(units, pages, edge, counted[edge]);
            if (taken.length === 0) continue;

            taken.sort((a, b) => a.y - b.y);
            const lines = taken.filter(({ isRule }) => !isRule);
            named[edge] = (lines.length > 0 ? lines : taken).map(({ line }) => line.text);
            // Placed by the text area of the pages it heads
            this.measureText(pages);
            const area = { ...pages[0].area, justified: false, isRunning: true };
            // Lines with tabs, as a name and an address side by side, are lines of their own
            const stretches = [];
            for (const { line, edges } of taken) {
                this.markTabs([line], area);
                for (const word of line.words) if (edges && this.startsColumn(word, line, edges)) word.tab = true;
                const isPlain = !line.words.some(word => word.tab);
                const last = stretches[stretches.length - 1];
                if (last && last.isPlain && isPlain) last.lines.push(line);
                else stretches.push({ isPlain, lines: [line] });
            }
            for (const { lines: own } of stretches) {
                // Lines that all end short of the text's edge are lines of their own, as a stamp's are,
                // unless one shows that they go on
                if (!own.some((line, i) => i > 0 && this.goesOn(own[i - 1], line))) for (const line of own) Object.assign(line, { right: area.right, isInset: false });
                result[edge].push(...this.paragraphs(own, area, pages[0]));
            }
        }
        for (const text of [...named.header, ...named.footer]) this.addFinding('pdfHeadersFooters', text);
        for (const page of pages) this.placeDrawnNumbers(page);
        this.measureText(pages);
        // The same picture at the same place on most pages (a letterhead) belongs to them all. Different
        // ones there, such as each page's signature, are the pages' own.
        for (const edge of ['header', 'footer']) {
            const tried = [];
            for (const picture of pages.length > 1 ? pages.flatMap(page => page.pictures) : []) {
                const inZone = edge === 'header' ? picture.y1 < pages[0].height * 0.25 : picture.y0 > pages[0].height * 0.8;
                const isLevel = other => Math.abs(other.x0 - picture.x0) <= SAME_POSITION && Math.abs(other.y0 - picture.y0) <= SAME_POSITION &&
                    Math.abs(boxWidth(other) - boxWidth(picture)) <= SAME_POSITION && isSamePicture(other, picture);
                if (!inZone || tried.some(isLevel)) continue;
                tried.push(picture);
                const same = pages.map(page => page.pictures.find(isLevel));
                const having = pages.filter((page, i) => same[i]);
                // Or on the odd or on the even pages, as text can be: two of them can also share a stamp
                const parities = new Set(having.map(({ number }) => number % 2));
                const isOnSide = parities.size === 1 && having.length > 2 && having.length >= pages.filter(({ number }) => parities.has(number % 2)).length * 0.6;
                if (having.length < Math.max(2, pages.length * 0.6) && !isOnSide) continue;
                pages.forEach((page, i) => {
                    if (same[i]) page.pictures = page.pictures.filter(other => other !== same[i]);
                    else this.addFinding('pdfVaryingHeaders', '', page.number);
                });
                const width = pages[0].width;
                const paragraph = this.pictureParagraph([picture], { left: DEFAULT_PDF_MARGIN, right: width - DEFAULT_PDF_MARGIN });
                result[edge][edge === 'header' ? 'unshift' : 'push'](paragraph);
                this.addFinding('pdfHeadersFooters');
            }
        }
        // Ones that start over or don't start at 1, as in a bundle of documents or a part of one, or
        // that many pages have none of, would come out as other numbers
        const all = [...counted.header, ...counted.footer, ...counted.side];
        const isPlain = entries => {
            const having = new Set(entries.map(({ page }) => page));
            return having.size === 0 || having.size >= pages.length * 0.6 || pages.slice(1).every(page => having.has(page));
        };
        const isCounting = all.length > 0 && all.every(({ page, number }) => !number.isRoman && number.value === page.number) &&
            isPlain(counted.header) && isPlain(counted.footer) && isPlain(counted.side);
        if (isCounting) {
            // The footer's number, which is where the UDF has it, else the header's
            const [{ page, number }] = [counted.footer, counted.header, counted.side].find(own => own.length > 0);
            const word = [...number.words].find(({ text }) => /\d/.test(text));
            result.pageNumber = this.formatOf(word.chars.find(char => /\d/.test(char.text)) || word.chars[0], number.line, new Set());
            this.addFinding('pdfPageNumberWritten', number.line.text, page.number);
        }
        for (const { page, number } of isCounting ? [] : all) this.addFinding('pdfPageNumbers', number.line.text, page.number);
        return result;
    }

    /**
     * Take the page numbers in the margin beside the text, where Word has some, off the pages before
     * they join the line they are level with, and the short line at them: a number alone on its side
     * of all other text, at the same height on the pages and going up with them. The number of an item
     * or a table's row can do so too, so it has to stand clear of the text in the outer part of the
     * margin, and be the only one that counts the pages. In doubt it stays: that shows. Sets sideNumber.
     */
    takeSideNumbers(pages) {
        const found = [];
        for (const page of pages) {
            const pieces = textPieces(page.chars.filter(char => char.text !== ' '));
            const [left, right] = [Math.min(...pieces.map(piece => piece.x0)), Math.max(...pieces.map(piece => piece.x1))];
            // A number alone at the right or left end
            for (const isLeft of [true, false]) {
                const outer = pieces.reduce((a, b) => (a && (isLeft ? a.x0 <= b.x0 : a.x1 >= b.x1) ? a : b), null);
                const text = outer ? outer.chars.map(char => char.text).join('') : '';
                if (!/^\d{1,4}$/.test(text) || pieces.length < 4) continue;
                const others = pieces.filter(piece => piece !== outer);
                const edge = isLeft ? Math.min(...others.map(piece => piece.x0)) : Math.max(...others.map(piece => piece.x1));
                const margin = isLeft ? edge : page.width - edge;
                const middle = (outer.x0 + outer.x1) / 2;
                // Word sets a short line of its own at one, in the margin
                const near = growBox(outer, outer.y1 - outer.y0);
                const isLined = page.rules.some(rule => rule.horizontal && rule.to - rule.from < 60 && (isLeft ? rule.to < edge - 4 : rule.from > edge + 4) && boxesTouch(ruleBox(rule), near));
                const isOutside = (isLeft ? edge - outer.x1 : outer.x0 - edge) >= (isLined ? 4 : 18) && (isLined || (isLeft ? middle : page.width - middle) <= margin * 0.62);
                if (!isOutside || this.isRuledIn(page, outer, isLeft, edge)) continue;
                // (Those above or below all text are in the header or footer: see edgeUnits)
                const isBeside = pieces.some(piece => piece.y1 < outer.y0) && pieces.some(piece => piece.y0 > outer.y1);
                const [{ y, size }] = outer.chars;
                const isOnLine = others.some(({ chars: [char] }) => Math.abs(char.y - y) <= 0.5 && Math.abs(char.size - size) <= 0.3);
                found.push({ page, isLeft, isBeside, isOnLine, edge, chars: outer.chars, offset: Number(text) - page.number, y: outer.y1, margin: isLeft ? left : page.width - right });
            }
        }
        // On facing pages the margins change sides
        const isAlike = (a, b) => a.offset === b.offset && Math.abs(a.y - b.y) <= 6 && Math.abs(a.margin - b.margin) <= 8;
        for (const own of found) {
            const alike = found.filter(other => isAlike(own, other));
            if (new Set(alike.map(({ page }) => page)).size < Math.max(2, pages.length * 0.6) || own.page.sideNumber) continue;
            if (alike.filter(({ isBeside }) => isBeside).length < alike.length * 0.5 || alike.every(({ isOnLine }) => isOnLine)) continue;
            if (alike.filter(({ page }) => this.hasEdgeNumber(page)).length >= alike.length * 0.5) continue;
            const { page, isLeft, edge, chars } = own;
            const [line] = this.buildLines(chars.map(char => ({ ...char })));
            [page.sideNumber] = this.pageNumbersIn({ lines: [line], table: null });
            page.chars = page.chars.filter(char => !chars.includes(char));
            const near = growBox({ x0: line.x0, x1: line.x1, y0: line.y - line.size, y1: line.y }, line.size * 3);
            page.rules = page.rules.filter(rule => !((isLeft ? ruleBox(rule).x1 < edge : ruleBox(rule).x0 > edge) && rule.to - rule.from < 100 && boxesTouch(ruleBox(rule), near)));
        }
    }

    /** Whether lines or a color make a cell of a text beside all other, up to `edge`: a line between the two, or some that hold both */
    isRuledIn(page, { x0, x1, y0, y1 }, isLeft, edge) {
        const reaches = box => box.x0 <= x0 + 1 && box.x1 >= x1 - 1 && (isLeft ? box.x1 > edge : box.x0 < edge);
        const isRow = (top, bottom) => bottom - top < page.height * 0.5;
        const across = page.rules.filter(rule => rule.horizontal && reaches(ruleBox(rule))).map(({ at }) => at);
        return page.rules.some(rule => !rule.horizontal && rule.from < y0 + 1 && rule.to > y1 - 1 && (isLeft ? isBetween(rule.at, x1, edge) : isBetween(rule.at, edge, x0))) ||
            across.some(top => top <= y0 + 1 && across.some(bottom => bottom >= y1 - 1 && isRow(top, bottom))) ||
            page.fills.some(fill => reaches(fill) && fill.y0 <= y0 + 1 && fill.y1 >= y1 - 1 && isRow(fill.y0, fill.y1));
    }

    /** Whether a page has a number of its own at its top or foot, before its lines are known */
    hasEdgeNumber(page, isKind = () => true) {
        const chars = page.chars.filter(({ y }) => y < page.height * 0.12 || y > page.height * 0.88);
        return this.buildLines(chars.map(char => ({ ...char }))).some(line => this.pageNumbersIn({ lines: [line], table: null })
            .some(number => !number.isRoman && number.value === page.number && isKind(number)));
    }

    /**
     * What stands at the top or bottom of a page, from the edge inwards: lines, and small tables with
     * all the lines level with them
     * @returns {Array<Object>} { page, at, lines, table, y, gap, isSmall, rule, numbers } - at: its place
     *   in the list; y: how far from the paper's edge; gap: how far from the text further in; rule: the
     *   drawn line it is; numbers: see pageNumbersIn
     */
    edgeUnits(page, edge) {
        const isTop = edge === 'header';
        const { lines, height, area } = page;
        // Where the text of all pages stands further in on both sides, as on a journal's printed page, so
        // does its edge. Pages that only end early, as short petitions do, have their signature there.
        const [above, below] = [area.top, height - area.bottom];
        const isSetIn = Math.min(above, below) > height * 0.12 && Math.abs(above - below) < height * 0.08;
        const reach = Math.max(height * 0.2, isSetIn ? Math.min(height * 0.3, (isTop ? above : below) + height * 0.04) : 0);
        const from = y => (isTop ? y : height - y);
        const units = [];
        for (let i = 0; i < lines.length && units.length < 30;) {
            const line = isTop ? lines[i] : lines[lines.length - 1 - i];
            if (from(line.y) > reach) break;
            const table = this.tablesOf(page).find(other => line.y > other.y0 && line.y - line.size / 2 < other.y1);
            let own = [line];
            if (table) {
                if (from(isTop ? table.y1 : table.y0) > reach + 4) break;
                own = lines.filter(other => other.y > table.y0 && other.y - other.size / 2 < table.y1);
                // One with a row left empty is there to be filled in, such as for signatures
                if (this.hasEmptyRow(page, table, own)) break;
            }
            i += own.length;
            const last = own.reduce((a, b) => (from(b.y) > from(a.y) ? b : a));
            const next = isTop ? lines[i] : lines[lines.length - 1 - i];
            const size = most(own.map(({ size: value }) => value));
            const inner = table ? (isTop ? Math.max(last.y, table.y1) : Math.min(last.y, table.y0 + last.size)) : last.y;
            const unit = {
                page, at: units.length, lines: own, table, size, y: from(own[0].y),
                gap: next ? Math.abs(next.y - inner) - (isTop ? next.size : size) * 0.8 : Infinity, next, isSmall: size <= area.size - 0.7
            };
            const [char] = own[0].words[0].chars;
            // A drawn line is known by its place: how many underscores it became depends on the room over it
            if (own.length === 1 && own[0].words.length === 1 && char.separator) Object.assign(unit, { y: from(char.separator.at), rule: char.separator });
            unit.numbers = unit.rule ? [] : this.pageNumbersIn(unit);
            units.push(unit);
        }
        return this.withDrawnLines(units, page, edge);
    }

    /** Whether a line drawn at a page's edge parts the header or the footer from the text: it is as wide as that, or nearly */
    isWideRule({ from, to }, { left, right }) {
        return to - from > (right - left) * 0.6;
    }

    /**
     * A page's units with the drawn lines among them that had no room to be written: the same line
     * can have it on another page. Text over or under a line stands as far from the page's text as the line does.
     */
    withDrawnLines(units, page, edge) {
        const isTop = edge === 'header';
        const from = y => (isTop ? y : page.height - y);
        const reach = most(units.map(({ y }) => y), 0) + page.height * 0.03;
        const bare = this.strokesOf(page).filter(stroke => !stroke.isCurve && !stroke.rules.some(rule => rule.used) && this.isWideRule(stroke, page.area) &&
            from(stroke.at) <= reach && !this.isTableLine(stroke, page));
        for (const stroke of bare) {
            const further = page.lines.filter(line => (isTop ? line.y > stroke.at : line.y < stroke.at));
            const next = further[isTop ? 0 : further.length - 1];
            units.push({ page, lines: [], table: null, size: page.area.size * 0.5, y: from(stroke.at), gap: Infinity, next, isSmall: true, numbers: [], rule: stroke });
        }
        if (bare.length > 0) units.sort((a, b) => a.y - b.y);
        for (let i = units.length - 1; i >= 0; i--) {
            const [unit, inner] = [units[i], units[i + 1]];
            unit.at = i;
            if (unit.rule && this.isWideRule(unit.rule, page.area)) Object.assign(unit, { isSmall: true, gap: Infinity });
            if (inner && inner.rule && inner.gap === Infinity) unit.gap = Infinity;
        }
        return units;
    }

    /** Whether a table has a row high enough for a line, but with no text or picture in it */
    hasEmptyRow(page, table, lines) {
        const height = most(lines.map(({ size }) => size)) * 1.1;
        const isIn = (y0, y1) => lines.some(({ y, size }) => y > y0 && y - size / 2 < y1) ||
            page.pictures.some(picture => picture.y0 < y1 && picture.y1 > y0 && picture.x0 < table.x1 && picture.x1 > table.x0);
        return table.ys.some((y, i) => i > 0 && y - table.ys[i - 1] > height && !isIn(table.ys[i - 1], y));
    }

    /** Whether a word of a table's line starts another column than the word before it */
    startsColumn(word, line, edges) {
        const before = line.words[line.words.indexOf(word) - 1];
        return Boolean(before) && edges.some(x => x > (before.x0 + before.x1) / 2 && x < (word.x0 + word.x1) / 2);
    }

    /**
     * What could be the page number in a line or a table at a page's edge: a number that stands
     * alone, or alone between wide gaps, with nothing but signs, the word for page and the number of
     * pages around it; or one after that word at either end of other text. The cells of a table can
     * hold several ("Revizyon No 02"): the likeliest comes first.
     * @returns {Array<Object>} { value, count, line, words, hasWord, isRoman, isListLike, isAlone, isParted, cellsBefore, label, isBetween, isWeak } -
     *   words: those that are the number's; isAlone: its unit holds nothing else; isParted: a sign
     *   stands between it and the text before it; label: that text, on its line; isBetween: it stands
     *   between two dashes or brackets; isWeak: only the same line on the other pages can prove it; isBare:
     *   so does it, with no number of all pages beside it; hasSign: a dash or "s." stands before it; isNamed: "s." does
     */
    pageNumbersIn({ lines, table }) {
        // "Sayfa No" and the number can stand in two columns: how many words before it are its label
        const labelLength = (line, word) => {
            const before = line.words.slice(0, line.words.indexOf(word));
            return [3, 2, 1].find(length => PAGE_LABEL.test(before.slice(-length).map(({ text }) => text).join(' '))) || 0;
        };
        const numberOf = (match, line, own) => {
            const { value, count } = match.groups;
            const isRoman = !/\d/.test(value);
            const before = line.words.slice(0, line.words.indexOf(own[0]));
            const named = labelLength(line, own[0]);
            const words = new Set([...(named > 0 ? before.slice(-named) : []), ...own]);
            const gap = before.length > named ? line.words[before.length - named].gap : 0;
            return {
                isLeading: line.words[0] === own[0] && line.words.length > own.length && !/[|•·–-]\s*$/.test(match[0]),
                gap: gap / line.size, value: isRoman ? romanValue(value) : Number(value), count: count ? Number(count) : null, line, words, isRoman,
                hasWord: named > 0 || PAGE_WORD.test(match[0]), isListLike: /[.)]\s*$/.test(match[0]) && !NUMBER_BETWEEN.test(match[0]), isBetween: NUMBER_BETWEEN.test(match[0]),
                isAlone: lines.length === 1 && words.size === line.words.length, isParted: /^\s[|•·]/.test(match[0]),
                cellsBefore: table ? before.filter((word, i) => i === 0 || this.startsColumn(word, line, table.xs)).length : 0,
                label: before.slice(0, before.length - named).map(word => word.text).join(' ')
            };
        };
        const parts = [];
        for (const line of lines) {
            let part = null;
            for (const word of line.words) {
                const isApart = !part || word.gap > line.size || (table && this.startsColumn(word, line, table.xs));
                if (isApart) parts.push({ line, words: part = [] });
                part.push(word);
            }
        }
        const textOf = words => words.map(word => word.text).join(' ');
        const alone = [];
        for (const { line, words } of parts) {
            // "Sayfa No" and ": 1 / 4" can stand in two cells
            const match = PAGE_NUMBER.exec(labelLength(line, words[0]) > 0 ? textOf(words).replace(/^:/, '') : textOf(words));
            if (match && (/\d/.test(match.groups.value) || romanValue(match.groups.value) !== null)) alone.push(numberOf(match, line, words));
        }
        const likely = ({ hasWord, count }) => (hasWord ? 2 : 0) + (count !== null ? 1 : 0);
        if (alone.length > 0) return alone.sort((a, b) => likely(b) - likely(a));
        for (const { line, words } of parts) {
            const text = textOf(words);
            for (const pattern of NUMBERS_IN_TEXT) {
                const match = pattern.exec(text);
                // "Sayfa 2 de yazan hüküm" is a sentence about a page
                if (!match || (match.index === 0 && /^\s+\p{Ll}/u.test(text.slice(match[0].length)))) continue;
                const start = match.index === 0 ? 0 : text.slice(0, match.index).split(' ').length;
                return [numberOf(match, line, words.slice(start, start + match[0].trim().split(' ').length))];
            }
        }
        for (const line of lines) {
            // ("2024/115 Esas" starts with a case's number)
            const match = COUNT_IN_TEXT.map(pattern => pattern.exec(line.text)).find(found => found && Number(found.groups.value) <= Number(found.groups.count));
            if (!match) continue;
            const count = match[0].trim().split(' ').length;
            const words = match.index === 0 ? line.words.slice(0, count) : line.words.slice(-count);
            return [{ ...numberOf(match, line, words), isWeak: true }];
        }
        for (const line of table ? [] : lines) {
            const text = textOf(line.words);
            const match = BARE_NUMBER_IN_TEXT.map(pattern => pattern.exec(text)).find(Boolean);
            if (!match) continue;
            const count = match[0].trim().split(' ').length;
            const words = match.index === 0 ? line.words.slice(0, count) : line.words.slice(-count);
            return [{ ...numberOf(match, line, words), isBare: true, hasSign: Boolean(match.groups.sign), isNamed: /^\p{L}/u.test(match.groups.sign || '') }];
        }
        return [];
    }

    /**
     * Set the place each page has in the count: its number or, where that has more of the pages' own numbers
     * go up with them, its number among the pages with text. A scan put between the pages isn't counted.
     */
    countPages(units, pages) {
        const most = placeOf => {
            const counts = new Map();
            for (const { page, y, numbers } of units) {
                for (const key of new Set(numbers.map(({ value, isRoman }) => `${value - placeOf(page)} ${isRoman} ${Math.round(y / 6)}`))) counts.set(key, (counts.get(key) || 0) + 1);
            }
            return Math.max(0, ...counts.values());
        };
        const written = pages.filter(page => page.lines.length > 0); // (Scans aren't among the pages)
        const [own, among] = [page => page.number, page => pages[0].number + written.indexOf(page)];
        const placeOf = most(among) > most(own) ? among : own;
        for (const page of pages) page.place = placeOf(page);
    }

    /**
     * Keep the numbers that do count the pages: alike at one height, each the page's own number plus
     * the same offset, and of the same number of pages where they give it. Numbers of annexes, cases
     * and sections go up with the pages too, so without the word for page a number has to stand alone
     * or in its own column of the line, and not be set like a heading. Each unit gets its number, or null.
     */
    validNumbers(units, pages, edge) {
        this.countPages(units, pages);
        // The other pages' numbers at the same height that are as far from their pages' own
        const alikeOf = ({ y, page }, { value, count }, isAlike) => units.filter(unit => Math.abs(unit.y - y) <= 2 &&
            unit.numbers.some(other => other.value - unit.page.place === value - page.place && other.count === count && isAlike(other)));
        const restOf = ({ line, words }, space = '') => line.words.filter(word => !words.has(word)).map(word => word.text).join(space);
        const isBoldNumber = ({ words }) => [...words].every(word => word.chars.every(char => char.bold));
        const isFilled = ({ lines, height }) => lines.some(line => line.y > height * 0.75 && line.y < height * 0.92);
        // Whether the same line stands at the edge of all pages, or of all but the first or one side's, with a
        // number that goes up with them. That proves one after "Paraf:" at the other end of its line and one
        // right after a name, unless the name is a thing's of which there can be one on each page
        const isProven = ({ number, size, page, table, y, isSmall }) => {
            const { value, gap, label, isBare, hasSign, isNamed } = number;
            const name = restOf(number, ' ').toLocaleLowerCase('tr');
            if (table || value < 1 || (value >= 1900 && value < 2100) || !(y < page.height * 0.075 || (isSmall && y < page.height * 0.12))) return false;
            // (An address can have its own number at the start of the next line: "Çiçek Sokak No:   2 / 152 K: 3")
            const { line } = number;
            const hasOwn = page.lines.some(other => other.y > line.y && other.y - line.y < line.size * 1.6 && Math.abs(other.x0 - line.x0) <= 1 && /^\d/.test(other.text));
            if (!/\p{L}{2}/u.test(name) || (!isNamed && !hasOwn && NUMBERED_PART.test((label || name).toLocaleLowerCase('tr'))) || (isBare ? /[:#]\s*$/.test(label) : gap < 8)) return false;
            const having = new Set(alikeOf({ y, page }, number, other => restOf(other, ' ').toLocaleLowerCase('tr') === name)
                .filter(unit => Math.abs(unit.size - size) < 0.3).map(unit => unit.page));
            const lacking = pages.filter(other => !having.has(other));
            const isOnSide = having.size > 2 && new Set([...having].map(other => other.number % 2)).size === 1 && !lacking.some(other => other.number % 2 === page.number % 2);
            if (having.size < 2 || !(isOnSide || lacking.length === 0 || (lacking.length === 1 && lacking[0] === pages[0]))) return false;
            if (!isBare) return true;
            // On top of pages that end early, in letters as large as the text's, it is a heading of what each page holds
            if (edge === 'header' && size > page.area.size - 0.7) {
                const before = pages.filter(other => having.has(pages[pages.indexOf(other) + 1]));
                if (before.filter(isFilled).length <= before.length / 2) return false;
            }
            const isFew = having.size === 2 && (value !== page.place || !name.includes(' '));
            // Beside a page number it counts something else
            return !(isFew || (!hasSign && !name.includes(' '))) && ![...having].some(other => this.hasEdgeNumber(other, own => !own.isBare));
        };
        const isPlausible = unit => {
            const { number, size, page, table, y, isSmall } = unit;
            const { value, count, hasWord, isRoman, isListLike, isAlone, label } = number;
            if (count !== null && value > count) return false;
            if (isAlone && !isRoman && value === page.place && unit.isOutside) return true;
            if (number.isBare) return isProven(unit);
            if (number.isWeak) {
                // The same text of several words on all pages of the count, and no kind of thing that is numbered
                const alike = alikeOf({ y, page }, number, other => other.isWeak && restOf(other) === restOf(number));
                return new Set(alike.map(unit => unit.page)).size === pages.length && pages.length > 1 && count >= pages.length &&
                    (count === pages.length || pages.length > 2) &&
                    !NUMBERED_THING.test(label.toLocaleLowerCase('tr')) && !/^\p{L}*$/u.test(restOf(number, ' '));
            }
            // "Sayfa 1 ..." can also start a line of the text
            const isRunOn = number.isLeading && size > page.area.size - 0.7 && number.line.x1 - number.line.x0 > (page.area.right - page.area.left) * 0.7;
            if (hasWord) return !isRunOn;
            // "Tanık   1" and "Fatura No:   7" are texts with a number, not a name and a page
            const counted = number.isParted && !table ? NUMBER_LABEL : NUMBERED_THING;
            // (but one that gives this page and all of them, away from the label, is the page's)
            const isOwn = count === pages.length && value === page.place && count > 1 && number.gap > 4 && !table;
            if (!isOwn && counted.test(label.toLocaleLowerCase('tr')) && (table || number.gap < 8 || !label.includes(' ') || /(?:no|:)\s*$/i.test(label)) && !isProven(unit)) return false;
            // So are "Adet   1" in a table (a name, a title and a number in one row are a header), and
            // "1.   Taraflar" and "Toplam adet   1" where the text's own lines stand
            const isInMargin = isSmall || y < page.height * 0.075;
            if (!isAlone && count === null && (table ? number.cellsBefore === 1 : isListLike || !isInMargin)) return false;
            if (count === null && value >= 1900 && value < 2100 && pages.length < 12) return false;
            if (isRoman && (isListLike || size > page.area.size - 0.7)) return edge === 'footer' && !isListLike;
            if (edge === 'footer') return true;
            const isLarge = size > page.area.size + 0.6;
            if (isListLike || (isLarge && (!isAlone || size > page.area.size * 1.4))) return false;
            // A bold one alone could be a section's: it has to stand in the margin, on several pages.
            // So could one larger than the text: on all of them, or all but the first
            if (!isAlone || !(isBoldNumber(number) || isLarge)) return true;
            const alike = alikeOf({ y, page }, number, other => other.isAlone && isBoldNumber(other) === isBoldNumber(number) && other.isBetween === number.isBetween);
            // Right over a bold line on every page, it is that one's number: "2" over "DELİLLER"
            const isOverHeading = unit => {
                const own = unit.page.lines.filter(line => line.y > unit.y + 1);
                const next = own.reduce((first, line) => (first && first.y <= line.y ? first : line), null);
                return Boolean(next) && next.y - unit.y < number.line.size * 3 && (next.size > page.area.size + 0.6 || next.words.every(word => word.chars.every(char => char.bold)));
            };
            const having = new Set(alike.map(unit => unit.page)).size;
            // Large ones on pages that end early are those of parts or annexes
            const early = isLarge ? pages.slice(0, -1).filter(other => !isFilled(other)) : [];
            if (early.length > 0 && early.length >= (pages.length - 1) / 2) return false;
            return y < page.height * 0.075 && having >= (number.isBetween || !isBoldNumber(number) ? 2 : 3) && (!isLarge || having >= pages.length - 1) &&
                (number.isBetween || !alike.every(isOverHeading));
        };
        const rows = [];
        const plausible = units.map(unit => unit.numbers.filter(number => isPlausible({ ...unit, number })));
        units.forEach((unit, i) => { unit.numbers = plausible[i]; });
        // Of several, the one that goes up with the pages
        const isCounting = (unit, { value, isRoman }) => units.some(other => other.page !== unit.page && Math.abs(other.y - unit.y) <= 6 &&
            other.numbers.some(own => own.isRoman === isRoman && own.value - other.page.place === value - unit.page.place));
        for (const unit of units) {
            unit.number = unit.numbers.find(number => isCounting(unit, number)) || unit.numbers[0] || null;
            if (!unit.number) continue;
            const row = rows.find(other => Math.abs(other.y - unit.y) <= 6);
            if (row) row.units.push(unit);
            else rows.push({ y: unit.y, units: [unit] });
        }
        for (const { units: row } of rows) {
            const groups = new Map();
            for (const unit of row) {
                const { value, isRoman, isAlone } = unit.number;
                const key = `${value - unit.page.place} ${isRoman} ${isAlone}`;
                if (!groups.has(key)) groups.set(key, []);
                groups.get(key).push(unit);
            }
            const counting = [...groups.values()].filter(group => new Set(group.map(({ page }) => page)).size > 1 &&
                new Set(group.map(({ number }) => number.count)).size === 1);
            const known = new Set(counting.flat());
            for (const unit of row) {
                if (known.has(unit)) continue;
                const { value, count, hasWord, isAlone, isRoman, gap, label } = unit.number;
                const isOwn = value === unit.page.place;
                // One left over among others, as where the numbers start again
                const isAmong = isAlone && known.size > 1 && counting.some(([other]) => other.number.isAlone && Math.abs(other.size - unit.size) < 0.3 &&
                    Math.abs(other.y - unit.y) <= 1);
                // On a single page only "1" at the very edge, away from the text, is one
                const nearEdge = unit.y < unit.page.height * (edge === 'header' ? 0.08 : 0.1);
                const isFit = isOwn && (unit.gap > unit.size || unit.isOutside) && !(count !== null && count < pages.length);
                // (or beside a name, in a header or footer that nothing repeats: see markOutside)
                const isBeside = !isRoman && gap > 4 && /\p{L}{2}/u.test(label) && unit.isOutside;
                const isSingle = isFit && nearEdge && (isAlone || isBeside);
                const isNamed = hasWord && (count !== null ? row.length > 1 : isOwn) && (unit.isSmall || nearEdge);
                if (!isAmong && !isSingle && !isNamed) unit.number = null;
            }
        }
    }

    /**
     * Take out the units that stand on the pages alike, and the numbers found before. Those of odd and
     * even pages may differ, and the first page may have none.
     * @param {Array<Object>} counted - Gets the numbers taken out: { page, number }
     * @returns {Array<{line: Object, y: number, edges: ?Array<number>}>} The lines of the header or
     *   footer; edges: the columns of the table a line was in
     */
    repeatedUnits(units, pages, edge, counted) {
        const textOf = ({ lines, number }) => lines.map(line => line.words.filter(word => !number || !number.words.has(word)).map(word => word.text).join('')).join('\n').trim();
        const boxOf = ({ table, rule }) => (rule ? [rule.from, rule.to] : table ? [table.x0, table.x1, table.y1 - table.y0, ...table.xs, ...table.ys.map(y => y - table.y0)] : []);
        const byText = new Map();
        for (const unit of units) {
            unit.text = unit.rule ? '_' : textOf(unit);
            unit.group = null;
            if (unit.text === '') continue;
            if (!byText.has(unit.text)) byText.set(unit.text, []);
            const alike = byText.get(unit.text);
            const box = boxOf(unit);
            unit.group = alike.find(other => Math.abs(other.y - unit.y) <= 4 && other.units[other.units.length - 1].page !== unit.page &&
                other.box.length === box.length && other.box.every((value, i) => Math.abs(value - box[i]) <= RULE_JOIN)) || null;
            if (unit.group) unit.group.units.push(unit);
            else alike.push(unit.group = { y: unit.y, box, units: [unit] });
        }
        const groups = [...byText.values()].flat();
        const byPage = new Map(pages.map(page => [page, []]));
        for (const unit of units) byPage.get(unit.page).push(unit);
        // Whether a page number goes up with the pages at its place
        const counts = ({ page, y, number }) => units.some(other => other.page !== page && !other.group && other.number && Math.abs(other.y - y) <= 6 &&
            other.number.value - other.page.place === number.value - page.place);
        // Lines repeated together stand apart from the text together
        for (const own of byPage.values()) {
            for (let i = own.length - 1; i >= 0; i--) {
                const [unit, next] = [own[i], own[i + 1]];
                const isBlock = next && unit.group && next.group && next.group.units.length > 1 && next.group.units.length === unit.group.units.length;
                // (A page number alone on the line under a title is of its block too)
                const isOverNumber = next && unit.group && unit.group.units.length > 1 && !next.group && next.number && counts(next);
                unit.blockGap = isBlock || isOverNumber ? Math.max(unit.gap, next.blockGap) : unit.gap;
            }
        }
        const alone = groups.filter(({ units: own }) => own.length === 1 && own[0].isOutside);
        for (const group of groups) group.isRunning = alone.includes(group) || this.isOnPages(group, pages, byPage, byText);
        const isRunning = unit => (unit.group ? unit.group.isRunning : unit.number !== null);

        // They reach from the edge to a clear space before the text: what repeats below that, such as
        // the names in the petitions of one client, is the text's own beginning
        const runOf = own => {
            const end = own.findIndex(unit => !isRunning(unit));
            return end < 0 ? own : own.slice(0, end);
        };
        const running = edge === 'header' ? this.runningOver(pages, new Map([...byPage].map(([page, own]) => [page, runOf(own)]))) : new Set();
        for (const group of alone) running.add(group);
        const inside = new Map();
        const keyOf = unit => unit.group || Math.round(unit.y / 6);
        for (const own of byPage.values()) {
            const run = runOf(own);
            // (Notes at the foot of a page stand closer than the text's own lines: there, so much clearer than they)
            // (What repeats in the outer half of the margin at the top is no text's beginning, however close that is,
            // and a number that counts the pages all by itself is less in doubt than a text)
            const isClear = ({ y, gap, size, isSmall, next, group, number, page: { area } }) => (isSmall && next && next.size > size + 0.6) || (edge === 'header' && Boolean(group) && y - size * 0.75 < area.left * 0.55) ||
                (!group && number.isAlone && !number.isRoman && gap > size * 0.8) ||
                gap > (isSmall && next && next.size < area.size - 0.7 ? Math.max(size * 0.5, next.size * 0.56) : Math.max(size * 0.5, (area.pitchOf(area.size) - area.size * 0.8) * 1.4));
            // (The lines right under such a one, repeated with it, are its own)
            const isWithin = i => i >= 0 && Boolean(run[i].group) && (isClear(run[i]) || (isWithin(i - 1) && run[i].y - run[i - 1].y < run[i].size * 1.3 && run[i].group.units.length === run[i - 1].group.units.length));
            let last = run.length - 1;
            while (last >= 0 && !isClear(run[last]) && !running.has(run[last].group) && !(edge === 'header' && isWithin(last))) last--;
            // The line between them and the text goes with them
            while (last >= 0 && run[last + 1] && run[last + 1].rule) last++;
            run.forEach((unit, i) => {
                const key = keyOf(unit);
                if (!inside.has(key)) inside.set(key, []);
                inside.get(key).push(i <= last);
                unit.isInRun = i <= last;
            });
        }
        // Once most pages show it, it goes from all: on one of them the text can end close to it. A
        // number that goes up with the pages at one height is less in doubt.
        const agrees = key => {
            const votes = inside.get(key) || [];
            return votes.filter(Boolean).length >= votes.length * (typeof key === 'number' ? 0.2 : 0.5) && votes.some(Boolean);
        };
        // Pages that are all alike, such as copies of a form, would have nothing left
        const isLeft = own => own.some(unit => !unit.isInRun) || own.length === 0 || own[0].page.lines.length > sum(own.map(({ lines }) => lines.length)) || own[0].page.pictures.length > 0;
        if (pages.length > 1 && units.some(unit => unit.group && unit.group.isRunning) && ![...byPage.values()].some(isLeft)) {
            for (const unit of units) if (unit.group) inside.delete(unit.group);
        }

        const taken = [];
        const gone = new Set();
        for (const own of byPage.values()) {
            for (const unit of own) {
                if (!isRunning(unit) || !(agrees(keyOf(unit)) || (!unit.group && unit.isInRun))) break;
                gone.add(unit);
            }
        }
        for (const group of groups) {
            const own = group.units.filter(unit => gone.has(unit));
            if (own.length === 0) continue;
            const isRule = Boolean(own[0].rule);
            const { lines, number, table } = isRule ? own.reduce((a, b) => (b.lines.length > 0 && (a.lines.length === 0 || b.size > a.size) ? b : a)) : own[own.length - 1];
            // One that has no room on any page is left to be reported
            if (isRule && lines.length > 0) for (const { rule } of own) for (const part of rule.rules) part.used = true;
            for (const line of lines) {
                const words = line.words.filter(word => !number || !number.words.has(word));
                if (words.length === 0) continue;
                taken.push({ line: words.length < line.words.length && !table ? this.withoutNumber(line, words, own[own.length - 1].page) : this.lineOf(words, line.y, line.size), y: line.y, edges: table ? table.xs : null, group, isRule });
            }
            const having = new Set(own.map(({ page }) => page));
            const text = lines.flatMap(line => line.words.filter(word => !number || !number.words.has(word)).map(word => word.text)).join(' ');
            for (const page of isRule ? [] : pages) if (!having.has(page)) this.addFinding('pdfVaryingHeaders', text, page.number);
        }
        // Their underlines, strikes and highlights are theirs on every page, or they'd be left as drawings
        for (const [page, own] of byPage) {
            const lines = own.filter(unit => gone.has(unit) && !unit.rule).flatMap(unit => unit.lines);
            if (lines.length === 0) continue;
            const tables = this.tablesOf(page);
            const letters = new LetterRows(page.chars);
            // (What a line of its own was written for isn't an underline, too, nor is the line across the
            // page under two texts at its sides)
            const strokes = this.strokesOf(page);
            const isAcross = stroke => this.isWideRule(stroke, page.area) && lines.some(line => stroke.at > line.y && stroke.at < line.y + line.size &&
                sum(line.words.map(word => Math.max(0, Math.min(word.x1, stroke.to) - Math.max(word.x0, stroke.from)))) < (stroke.to - stroke.from) * 0.6);
            page.strokes = strokes.filter(stroke => !isAcross(stroke) && !stroke.rules.some(rule => rule.used));
            this.styleWords(page, tables, shadeCells(tables, page, letters), letters, lines);
            page.strokes = strokes;
        }
        for (const unit of units) {
            if (!gone.has(unit)) continue;
            const { page, number, table } = unit;
            if (number) counted.push({ page, number });
            page.lines = page.lines.filter(line => !unit.lines.includes(line));
            page.runningLines = [...(page.runningLines || []), ...unit.lines.map(({ x0, x1 }) => ({ from: x0, to: x1 }))];
            if (!table) continue;
            // The table goes with its text, and so does a box beside it, such as the page number's
            const isIn = (line, { x0, x1, y0, y1 }) => line.y > y0 && line.y - line.size / 2 < y1 && line.words.some(word => word.x0 < x1 && word.x1 > x0);
            const empty = page.tables.filter(other => unit.lines.some(line => isIn(line, other)) && !page.lines.some(line => isIn(line, other)));
            page.tables = page.tables.filter(other => !empty.includes(other));
            for (const box of empty) {
                const ruling = new Set(rulesOfTable(box));
                page.rules = page.rules.filter(rule => !ruling.has(rule));
                page.fills = page.fills.filter(fill => boxArea(intersectBoxes(fill, box)) < boxArea(fill) * 0.8);
            }
        }
        return this.levelTexts(taken);
    }

    /**
     * A line of a header or footer without the page number that ran on from its text: in the middle or at the
     * right of the page as it was, and without the comma that led to the number
     */
    withoutNumber(line, words, { area }) {
        const last = words[words.length - 1];
        if (last !== line.words[line.words.length - 1] && /[^,]{2},$/.test(last.text) && last.chars.length > 1 && last.chars[last.chars.length - 1].text === ',') {
            const chars = last.chars.slice(0, -1);
            words = [...words.slice(0, -1), { ...last, chars, text: last.text.slice(0, -1), x1: chars[chars.length - 1].x1 }];
        }
        const rest = this.lineOf(words, line.y, line.size);
        if (line.words.some((word, i) => i > 0 && word.gap > line.size)) return rest;
        const isAtRight = Math.abs(line.x1 - area.right) <= SAME_POSITION && line.x0 > area.left + (area.right - area.left) * 0.3;
        const by = isAtRight ? line.x1 - rest.x1 : this.isCenteredIn(line, area) ? (line.x0 + line.x1 - rest.x0 - rest.x1) / 2 : 0;
        const move = item => ({ ...item, x0: item.x0 + by, x1: item.x1 + by });
        return { ...move(rest), words: words.map(move) };
    }

    /**
     * The groups of units (see repeatedUnits) at the top of the pages that the text runs on over, which
     * makes them a header however close it stands: a tall letterhead pushes the text down. They cut a
     * sentence, or on every page follow a full one that ends in running text. The petitions of
     * one client, which begin alike too, start after a signature or a page that ended early.
     * @param {Map<Object, Array<Object>>} runs - The repeated units of each page, from its edge inwards
     * @returns {Set<Object>}
     */
    runningOver(pages, runs) {
        const found = new Set();
        const bottom = most(pages.map(({ lines }) => most(lines.map(line => line.y), 0)));
        const followed = pages.slice(1).map((page, i) => {
            const run = runs.get(page);
            const { next } = run[run.length - 1] || {};
            const before = pages[i].lines[pages[i].lines.length - 1];
            if (run.length === 0 || page.number !== pages[i].number + 1 || !before || !next) return { run, isFull: false };
            const { left, right, size, pitchOf } = page.area;
            const isCut = /[\p{L},]$/u.test(before.text) && before.x1 > right - before.size * 4 && /^\p{Ll}/u.test(next.text);
            const isFull = bottom - before.y <= pitchOf(size) * 3 && before.y > page.height * 0.75;
            const isText = before.words.length > 2 && (before.x1 - before.x0 > (right - left) * 0.6 || (/[.:;]$/.test(before.text) && before.x0 - left < size * 4));
            return { run, isCut, isFull, isText, next: next.text };
        });
        const isAll = pages.length > 2 && followed.every(({ isFull }) => isFull) && followed.filter(({ isText }) => isText).length >= followed.length * 0.6 &&
            new Set(followed.map(({ next }) => next)).size === followed.length;
        for (const { run, isCut } of followed) if (isAll || isCut) for (const { group } of run) if (group) found.add(group);
        return found;
    }

    /** The texts of odd and even pages that stand level and clear of each other go on one line */
    levelTexts(taken) {
        const result = [];
        for (const entry of taken) {
            const { line, group } = entry;
            const level = entry.edges ? null : result.find(other => !other.edges && other.group !== group && Math.abs(other.line.y - line.y) <= 4 &&
                !other.group.units.some(({ page }) => group.units.some(unit => unit.page === page)) &&
                (other.line.x1 + line.size < line.x0 || line.x1 + line.size < other.line.x0));
            if (!level) {
                result.push(entry);
                continue;
            }
            const [first, second] = [level.line, line].sort((a, b) => a.x0 - b.x0);
            const words = [...first.words, ...second.words.map((word, i) => (i > 0 ? word : { ...word, gap: word.x0 - first.x1, spaces: 0, spacesWidth: 0 }))];
            level.line = this.lineOf(words, level.line.y, level.line.size);
        }
        return result;
    }

    /**
     * Whether a repeated text is a header or footer. One on all pages, or on all but the first, is; so
     * is one on most pages, on the odd or on the even ones, in smaller type or at the paper's very
     * edge. A page with other text in its place shows it to be a heading or a signature that some of
     * the documents in the file share.
     */
    isOnPages({ units, y }, pages, byPage, byText) {
        const [unit] = units;
        if (units.length === pages.length) return pages.length > 1;
        const clear = units.filter(({ isSmall, y: from, blockGap, size, page }) => (isSmall || from < page.height * 0.08) && blockGap > size * 0.8);
        const isApart = clear.length === units.length;
        // On the second page of two, only its page number tells
        if (units.length === 1) return pages.length === 2 && unit.page === pages[1] && Boolean(unit.number) && unit.number.hasWord && isApart;
        if (units.length < pages.length * 0.25) return false;
        const having = new Set(units.map(({ page }) => page));
        const lacking = pages.filter(page => !having.has(page));
        const isAfterFirst = lacking.length === 1 && lacking[0] === pages[0];
        if (isAfterFirst && isApart) return true;
        // The names of two chapters, one after the other, are no headers of odd and even pages
        const sideOf = pagesOf => new Set([...pagesOf].map(({ number }) => number % 2));
        const isTakingTurns = ({ group }) => isApart && group.units.length > 1 && !group.units.some(({ page }) => having.has(page)) &&
            sideOf(having).size === 1 && sideOf(group.units.map(({ page }) => page)).size === 1;
        const isTaken = page => {
            const other = byPage.get(page).find(({ text, y: from }) => text !== '' && from < y + 4);
            // (The first page can have the lines of the others a little lower)
            // (Nor is a longer version of the text itself, as the first pages can have, another text)
            return Boolean(other) && !isTakingTurns(other) && !(unit.text.length > 5 && other.text.includes(unit.text)) &&
                !byText.get(other.text).some(({ units: alike }) => alike.length > 1 && alike.some(({ page: its }) => having.has(its)));
        };
        if (lacking.some(isTaken)) return false;
        // (A page number written with its word, in the same line or the one beside it, tells however close the text is)
        const isNumbered = ({ page, size }) => byPage.get(page).some(({ number, group, y: at }) => number && number.hasWord && number.value === page.place && group && group.units.length === units.length && Math.abs(at - y) <= size * 1.6);
        // (Nor does any text begin in the outer half of the margin at the top, but where the first page's does)
        const isStart = byPage.get(lacking[0]).some(({ text, y: from }) => text !== '' && Math.abs(from - y) <= 4);
        const isOuter = ({ y: at, size, page: { area } }) => !isStart && at - size * 0.75 < area.left * 0.55;
        if (isAfterFirst) return units.every(({ blockGap, size }) => blockGap > size * 0.8) || (units.length > 1 && (units.every(isNumbered) || units.every(isOuter)));
        // (Of so many pages, a few can have their text right up to it)
        if (pages.length > 4 && units.length >= pages.length * 0.6 && clear.length >= units.length * 0.8) return true;
        if (!isApart) return false;
        // One that is a table from its edge on hides whether it has it
        if (lacking.every(page => byPage.get(page).length === 0) && units.length > lacking.length) return true;
        const parities = sideOf(having);
        return parities.size === 1 && units.length >= pages.filter(page => parities.has(page.number % 2)).length * 0.6;
    }

    /**
     * Whether what stands at the edge of a file's only page, or of the second of two where the first shows
     * none, is a header or footer though nothing repeats it: it lies outside the frame the text's other
     * margins make, clear of the text, and on two pages beyond where the first one's text begins or ends.
     * A title or a signature starts at the text's own margin; in doubt it stays in the text.
     */
    isOutside(unit, pages, edge) {
        const { page, y, size, gap, next, isSmall, table, lines } = unit;
        const isTop = edge === 'header';
        if (pages.length > 2 || page !== pages[pages.length - 1] || !next || table || lines.length === 0) return false;
        const { area, width, height } = page;
        const margin = Math.min(area.left, width - area.right);
        // (A line's own height is over it, towards a footer's text)
        const reach = isTop ? y : y + size * 0.8;
        // The first words of a footnote are its mark's
        if (size > area.size * 1.25 || (!isTop && NOTE_MARK.test(lines[0].text) && /\p{L}{2}/u.test(lines[0].text))) return false;
        // An item, a clause and what a star marks are the text's, "- 1 -" isn't
        if (!this.hasOwnNumber(unit) && (startsWithMarker(lines[0]) || CLAUSE.test(lines[0].text) || /^\(?[*†‡]/.test(lines[0].text))) return false;
        if (pages.length === 1) {
            // As large as the text, or near to it, it has to be nearer to the paper's edge
            const isRuled = Boolean(next.words[0].chars[0].separator) && this.isWideRule(next.words[0].chars[0].separator, area);
            const [share, room] = !isSmall ? [isRuled ? 0.8 : 0.6, 1.5] : gap > size * 2.5 ? [1, 0] : [0.9, 1.2];
            return reach < Math.min(margin * share, height * 0.09) && gap > size * room && !(isTop && this.weightOf(lines[0]) === 'bold');
        }
        const [{ lines: before }] = pages;
        if (before.length === 0) return false;
        // What the first page's text goes on with isn't: this page's text may begin further up than that one's
        const last = before[before.length - 1];
        const isLower = line => /^\p{Ll}/u.test(line.text);
        if (isTop && Math.abs(last.size - size) < 0.3 && (isLower(lines[0]) || (!SENTENCE_END.test(last.text) && !isLower(next)))) return false;
        const start = isTop ? least(before.map(line => line.y - line.size)) : height - most(before.map(line => line.y));
        if (reach >= start) return false;
        // Small type can stand close over a text that begins right where the first page's does
        const startsAlike = isTop && isSmall && Math.abs(next.y - next.size - start) <= SAME_POSITION / 2;
        // (The first page's last lines can have gone to this one, whose text then ends below that one's)
        const room = isSmall ? margin + 6 : isTop ? margin : margin * 0.75;
        return reach < Math.min(room, height * 0.09) && gap > size * (startsAlike ? 0.5 : 0.8);
    }

    /** Whether a unit has the number of its page, alone or after a word for page */
    hasOwnNumber({ numbers, page }) {
        return numbers.some(({ value, isAlone, hasWord, isRoman }) => value === page.place && !isRoman && (isAlone || hasWord));
    }

    /**
     * Whether the outermost line of a page stands nearer to the paper's edge than text usually begins or ends:
     * a margin of 1.5 cm (42.5 points), or for type as large as the text at the top 1.27 cm (36), Word's narrow
     * one. The side margins don't tell: many a page of text has a smaller one at its top, and there its first
     * line, though a short paragraph, isn't a header.
     */
    standsAtEdge(unit, pages, edge) {
        if (!unit) return false;
        const { page, y, size, gap, next, isSmall } = unit;
        const isTop = edge === 'header';
        const [{ lines: before }] = pages;
        const isNear = limit => (isTop ? y - size * 0.8 : y - size * 0.2) < limit;
        // The second page's text begins under it where the first one's does
        const startsAlike = isTop && pages.length > 1 && before.length > 0 && Boolean(next) && Math.abs(next.y - next.size - least(before.map(line => line.y - line.size))) <= SAME_POSITION;
        if (isSmall) return isNear(42) || (startsAlike && gap > size * 2);
        // What is as large as the text and as far from it as its own paragraphs are from each other may be one of them
        const isAsText = pages.flatMap(({ lines }) => lines.slice(1).filter((line, i) => Math.abs(line.y - lines[i].y - line.size * 0.8 - gap) < 1)).length > 2;
        return !isAsText && isNear(isTop && !startsAlike ? 34 : 42);
    }

    /** Mark the units, from the edge inwards, up to the last one of a header or footer that nothing repeats: see isOutside */
    markOutside(units, pages, edge) {
        const own = units.filter(({ page }) => page === pages[pages.length - 1]);
        const isRule = unit => Boolean(unit) && Boolean(unit.rule);
        const isNearEdge = this.standsAtEdge(own.find(unit => !isRule(unit)), pages, edge);
        const last = own.findLastIndex((unit, i) => !isRule(unit) && (isNearEdge || this.hasOwnNumber(unit)) && this.isOutside(unit, pages, edge) && own.slice(0, i).every(other => !other.table));
        // A line between it and the text goes with it
        const end = last >= 0 && isRule(own[last + 1]) && this.isWideRule(own[last + 1].rule, own[last].page.area) ? last + 1 : last;
        own.forEach((unit, i) => { unit.isOutside = i <= end; });
    }

    /**
     * Mark the small lines left at the very edge of a page, clear of its text, such as a chapter's
     * name: a paragraph that goes on over the page goes on past them (see appendPage)
     */
    markMargin(units, pages, edge, counted) {
        if (pages.length < 2) return;
        const byPage = new Map(pages.map(page => [page, []]));
        for (const unit of units) if (unit.page.lines.includes(unit.lines[0])) byPage.get(unit.page).push(unit);
        // A frame of small text beyond the text of all pages, such as the stamp of an electronic signature
        // (one of several cells as wide as the text is a table of its own)
        const isTextWide = ({ xs }, { left, right }) => xs.length > 2 && Math.abs(xs[0] - left) < 12 && Math.abs(xs[xs.length - 1] - right) < 12;
        const isFrame = ({ page, table, lines, isSmall, gap, size }) => Boolean(table) && !isTextWide(table, page.area) && isSmall && gap > size && gap !== Infinity && lines.length <= 8 &&
            (table.xs.length - 1) * (table.ys.length - 1) <= 3 && (edge === 'header' ? table.y1 : page.height - table.y0) < page.height * 0.14;
        const frames = new Map([...byPage].map(([page, own]) => [page, own.slice(0, own.findIndex(unit => !isFrame(unit)))]));
        const ends = pages.map(page => {
            const framed = new Set((frames.get(page) || []).flatMap(({ lines }) => lines));
            const ys = page.lines.filter(line => !line.margin && !framed.has(line)).map(line => (edge === 'header' ? line.y - line.size : line.y));
            return edge === 'header' ? least(ys, page.height) : most(ys, 0);
        });
        const end = edge === 'header' ? least(ends) : most(ends);
        for (const [page, own] of byPage) {
            for (const { table, lines } of frames.get(page)) {
                if (edge === 'header' ? table.y1 > end + 2 : table.y0 < end - 2) break;
                for (const line of lines) line.margin = edge;
                own.shift();
            }
        }
        // They don't show where the text area ends
        if (pages.some(page => frames.has(page) && frames.get(page).some(({ lines }) => lines[0].margin))) this.measureText(pages);
        for (const [page, own] of byPage) {
            const passed = this.passedOver(page, pages, edge);
            if (passed) {
                passed.margin = edge;
                continue;
            }
            const end = own.findIndex(unit => unit.gap > unit.size * 1.2 || !unit.isSmall || unit.table);
            if (end < 0) continue;
            const margin = own.slice(0, end + 1);
            if (margin.some(({ isSmall, table, y, gap }) => !isSmall || table || y > page.height * 0.12 || gap === Infinity)) continue;
            // Small text under a line are notes
            const top = least(margin.flatMap(({ lines }) => lines.map(line => line.y - line.size)));
            if (edge === 'footer' && page.rules.some(rule => rule.horizontal && rule.at < top + 4 && rule.at > top - 20)) continue;
            if (this.isRestOver(page, pages, edge)) continue;
            for (const unit of margin) {
                for (const line of unit.lines) line.margin = edge;
                if (!unit.number) continue;
                // The name of a chapter stays, the page number beside it goes
                const { line, words } = unit.number;
                const rest = line.words.filter(word => !words.has(word));
                counted.push({ page, number: unit.number });
                page.lines = page.lines.flatMap(other => (other !== line ? [other] : rest.length > 0 ? [{ ...this.lineOf(rest, line.y, line.size), margin: edge }] : []));
            }
        }
    }

    /** Whether a sentence goes on from the page before in a page's first line, or from its last on in the next page's first */
    isRestOver(page, pages, edge) {
        const isHeader = edge === 'header';
        const other = pages.find(({ number }) => number === page.number + (isHeader ? -1 : 1));
        if (!other) return false;
        const [own, its] = [page, other].map(({ lines }) => lines.filter(line => !line.margin));
        const [above, below] = isHeader ? [its[its.length - 1], own[0]] : [own[own.length - 1], its[0]];
        return Boolean(above && below) && Math.abs(above.size - below.size) <= 0.3 && Math.abs(above.x0 - below.x0) <= SAME_POSITION &&
            ((this.goesOn(above, below) && /^\p{Ll}/u.test(below.text)) || (!SENTENCE_END.test(above.text) && above.x1 - above.x0 > page.width * 0.4 && !page.area.isApart));
    }

    /**
     * The first or last line of a page, if a sentence goes on past it from page to page: it starts away from
     * the margin, where the sentence goes on
     * @returns {?Object} The line
     */
    passedOver(page, pages, edge) {
        const isHeader = edge === 'header';
        const other = pages.find(({ number }) => number === page.number + (isHeader ? -1 : 1));
        if (!other) return null;
        const [own, its] = [page, other].map(({ lines }) => lines.filter(line => !line.margin));
        if (own.length < 3 || its.length < 3) return null;
        const line = isHeader ? own[0] : own[own.length - 1];
        const [above, below] = isHeader ? [its[its.length - 1], own[1]] : [own[own.length - 2], its[0]];
        const isAtMargin = ({ x0 }) => Math.abs(x0 - page.area.left) <= SAME_POSITION;
        const [height, gap] = isHeader ? [line.y, below.y - line.y] : [page.height - line.y, line.y - above.y];
        const isApart = height < page.height * 0.12 && gap > line.size * 1.5 && !isAtMargin(line) && isAtMargin(below) && line.x1 - line.x0 < (page.area.right - page.area.left) * 0.6;
        // (In a column the line right under another, as far as lines are apart there, goes on with it)
        const isNext = Math.abs(line.x0 - (isHeader ? below : above).x0) <= SAME_POSITION;
        return isApart && !isNext && !this.isInTable(page, line) && this.goesOn(above, below) && above.x1 + this.neededRoom(above, below) >= page.area.right - above.size * 2 ? line : null;
    }

    // ---- Measuring -----------------------------------------------------------------------------

    /** The page's tables, found once: see findPageTables */
    tablesOf(page) {
        if (page.tables) return page.tables;
        const { table: over, lines: before } = (page.lines && this.tableAtEnd && this.tableAtEnd.page === page.number - 1 && this.tableAtEnd) || {};
        const parts = columnParts(page);
        // (What the page before shows to be a table's is one part's, or its text would be written once for each)
        const holdsEnd = ({ lines }) => !lines || lines.some(({ y, x0 }) => y > page.end.y0 && y < page.end.y1 && x0 > page.end.x0 - 1 && x0 < page.end.x1);
        const holder = page.end && parts.find(holdsEnd);
        const found = parts.map(whole => {
            const part = whole === holder || !page.end ? whole : { ...whole, end: null };
            const own = findPageTables(over ? { ...part, over, before } : part);
            for (const table of own.tables) if (part.column) table.column = part.column;
            return own;
        });
        const [shown, frames] = ['tables', 'frames'].map(name => found.flatMap(own => own[name]));
        const tables = page.lines ? withGrids(shown, page) : shown;
        const left = sum(found.map(own => own.left));
        tables.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
        page.tables = tables;
        if (page.lines) {
            // The end of a frame that runs around all pages is no table either
            const [first] = tables;
            const isEnd = first && this.frame && this.frame.page === page.number - 1 && isBox(first) && isOpenAt(first, true) &&
                Math.abs(first.x0 - this.frame.x0) <= RULE_JOIN && Math.abs(first.x1 - this.frame.x1) <= RULE_JOIN;
            if (isEnd) {
                frames.push(first);
                tables.splice(0, 1, ...first.inner);
            }
            if (frames.length > 0) this.frame = { page: page.number, x0: frames[0].x0, x1: frames[0].x1 };
            for (const frame of frames) {
                this.addFinding('pdfDrawings', '', page.number);
                for (const rule of frame.rules) rule.used = true;
            }
            for (let i = 0; i < left; i++) this.addFinding('pdfTables', '', page.number);
            // A box over several pages has only its sides on those in the middle
            const goesOn = frames.length === 0 && this.openBox && this.openBox.page === page.number - 1 && withOpenBox(page, this.openBox.table, tables);
            if (goesOn) page.tables = goesOn;
            const last = page.tables[page.tables.length - 1];
            if (last) this.tableAtEnd = { page: page.number, table: last, lines: page.lines };
            if (last && isBox(last) && isOpenAt(last, false)) this.openBox = { page: page.number, table: last };
        }
        return page.tables;
    }

    /** Whether a line is level with one of the page's tables */
    isInTable(page, line) {
        return this.tablesOf(page).some(table => table.column === line.column && line.y > table.y0 && line.y - line.size / 2 < table.y1);
    }

    /**
     * What a line says of the edge its text wraps at, going by the line under it: words set apart to
     * reach it are at it; a sentence that goes on left less room than its next word needs
     * @param {?number} [mirrored] - The sum of the area's edges, where it is known
     * @returns {?{from: number, to: number, isFlush: boolean}} The edge is from `from` to below `to`
     */
    edgeAt(line, below, mirrored = null) {
        const isAlike = other => Math.abs(line.x0 - other.x0) <= 0.6 && Math.abs(line.x1 - other.x1) <= 1;
        // A stretched line with no room for the next word isn't a paragraph's last, whatever that word is
        const isWrapped = () => Math.abs(line.x0 - below.x0) <= 0.6 && Math.abs(line.size - below.size) <= 0.3 && below.x1 < line.x1 - SAME_POSITION &&
            below.y > line.y && below.y - line.y <= line.size * 2.1 && !LIST_MARKER.test(below.words[0].text) && !this.isLooseEnd(line, below);
        // (or by so little that only a line that ends as far from the right as the next starts from the left shows it)
        if (below && mirrored !== null && Math.abs(line.x1 - (mirrored - below.x0)) <= 0.5 && this.isFitted(line, below) && this.goesOn(line, below)) return { from: line.x1, to: line.x1 + SAME_POSITION, isFlush: true };
        if (this.isStretched(line) && below && (this.goesOn(line, below) || isAlike(below) || isWrapped())) return { from: line.x1, to: line.x1 + SAME_POSITION, isFlush: true };
        if (!below || Math.abs(line.size - below.size) > 1 || below.y <= line.y || below.y - line.y > line.size * MAX_PITCH) return null;
        if (!this.goesOn(line, below) || line.words.length < 2) return null;
        // Lines centered on each other, and a last column at a tab, don't end at the edge
        if (Math.abs(line.x0 - below.x0) > SAME_POSITION && Math.abs(line.x0 + line.x1 - below.x0 - below.x1) <= 6) return null;
        const gaps = line.words.slice(1).map(word => word.gap);
        if (Math.max(...gaps) > Math.max(line.size * 1.6, median(gaps) * 2.5)) return null;
        return { from: line.x1, to: line.x1 + this.neededRoom(line, below), isFlush: false };
    }

    /**
     * Where most lines say the text wraps
     * @param {Array<{from: number, to: number}>} edges - See edgeAt
     * @returns {{from: number, to: number, count: number}}
     */
    commonEdge(edges) {
        const steps = edges.flatMap(({ from, to }) => [[from - 0.5, 1], [to, -1]]).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
        const best = { from: 0, to: 0, count: 0 };
        let count = 0;
        steps.forEach(([at, step], i) => {
            count += step;
            if (count > best.count) Object.assign(best, { from: at + 0.5, to: steps[i + 1][0], count });
        });
        return best;
    }

    /** Whether a line's words are set apart evenly, wider than its font's own space, as justifying does */
    isStretched(line) {
        const words = line.words.slice(startsWithMarker(line) ? 2 : 1);
        if (words.length < 2) return false;
        const gaps = words.map(word => word.gap);
        const [smallest, next] = [...gaps].sort((a, b) => a - b);
        // (Among many, a single one can be narrowed by the kerning of its letters)
        const least = gaps.length >= 8 && smallest >= line.size * 0.2 ? next : smallest;
        const most = Math.max(...gaps);
        if (least < line.size * 0.24 || most > least * 1.7 || most > line.size * (words.length > 2 ? 4 : 1.8) || words.some(word => word.spaces > 1)) return false;
        return median(gaps) > this.naturalSpace(line) * 1.06;
    }

    /**
     * Whether a line's spaces were made to fit its width, however little: wider or, as TeX does it too,
     * narrower than its font's, and most of them alike
     * @param {Object} [last] - The paragraph's last line, whose spaces aren't
     */
    isFitted(line, last = null) {
        const excess = own => own.words.slice(1).map(({ gap, chars: [{ font }] }) => gap / own.size - ((this.spaces && this.spaces.get(font.id)) || NaN));
        const own = excess(line);
        if (own.length < 4 || own.some(Number.isNaN)) return false;
        const usual = median(own);
        // Letters set apart have wider spaces on every line
        const isAlike = last && last.words.length > 2 && Math.abs(median(excess(last)) - usual) < 0.006;
        return !isAlike && Math.abs(usual) >= 0.006 && usual < 0.35 && own.filter(value => Math.abs(value - usual) <= 0.004).length >= own.length / 2;
    }

    /** The width of a space in a line's font as the document sets it, stretched lines aside, in points */
    naturalSpace(line) {
        return line.size * (this.ownSpace(line) || 0.27);
    }

    /** The space of a line's font as a share of its size, as far as the document shows it: see measureSpaces */
    ownSpace(line) {
        return this.spaces && this.spaces.get(line.words[0].chars[0].font.id);
    }

    /** Find the space of each font of the document, as a share of its size (see naturalSpace), and whether any are drawn */
    measureSpaces(pages) {
        const fonts = new Map();
        this.drawsSpaces = pages.some(page => page.lines.some(line => line.words.some(word => word.spaces > 0)));
        for (const line of pages.flatMap(page => page.lines)) {
            const { id } = line.words[0].chars[0].font;
            const words = line.words.slice(1).filter(word => word.spaces <= 1 && word.gap < line.size);
            if (words.length === 0) continue;
            if (!fonts.has(id)) fonts.set(id, { gaps: [], drawn: [] });
            const { gaps, drawn } = fonts.get(id);
            gaps.push(median(words.map(word => word.gap)) / line.size);
            for (const word of words) if (word.spaces === 1 && word.spacesWidth > 0) drawn.push(word.spacesWidth / line.size);
        }
        this.spaces = new Map([...fonts].map(([id, { gaps, drawn }]) => {
            const narrow = gaps.sort((a, b) => a - b)[Math.floor(gaps.length * 0.1)];
            // Wider than the font's own on most lines alike: words the author set apart. Where no space
            // is drawn, the narrowest gaps show it: a paragraph's last line isn't stretched.
            const isSet = gaps.length >= 5 && median(gaps) < narrow * 1.04;
            return [id, drawn.length > 0 ? Math.max(median(drawn), isSet ? narrow : 0) : (gaps.length >= 5 ? Math.min(narrow, 0.33) : 0)];
        }));
    }

    /**
     * Take in the full stops, commas and hyphens that some programs let hang a little over the edge the
     * other lines of a justified text end at: these lines end there, too
     */
    takeInHanging(lines) {
        const widest = most(lines.map(line => line.x1 - line.x0));
        const long = lines.filter(line => line.words.length > 1 && line.x1 - line.x0 > widest * 0.6);
        const { value, weight } = heaviestGroup(long.map(line => [line.x1, 1]), 0.4);
        if (weight < 4 || weight < long.length * 0.4) return;
        const isHanging = line => /[.,:;!?'"’”»)\]\u00ad\u2010–—-]$/.test(line.text);
        // Where words end out there as well, that is another edge
        if (long.filter(line => line.x1 > value + 0.7 && !isHanging(line)).length > long.length * 0.1) return;
        for (const line of long) {
            if (line.x1 <= value + 0.7 || line.x1 > value + line.size * 0.45 || !isHanging(line)) continue;
            line.x1 = value;
            line.words[line.words.length - 1].x1 = value;
        }
    }

    /** Whether lines are justified to an edge: enough of them end there, and not by chance, with ordinary spaces */
    isJustifiedAt(edge, lines) {
        const ending = lines.filter(line => Math.abs(line.x1 - edge) <= 1.5);
        // A line across two columns shows nothing (the gap before a second column's first word is the strip)
        const whole = ending.filter(line => line.words.slice(1).every(word => word.gap < line.size * 1.6));
        return ending.length >= Math.max(3, lines.length * 0.25) && whole.length > 0 &&
            whole.filter(line => this.isStretched(line)).length >= whole.length * 0.3;
    }

    /**
     * Where the text of some lines starts and wraps
     * @param {Array<Array<Object>>} pages - Each page's lines outside its tables
     * @param {Array<Object>} tables - The pages' tables
     * @param {number} width - The paper's
     * @param {function(): Array<Object>} [strokes] - Gives the lines drawn on them, also over a footer that left the text,
     *   and where the lines of such a footer or header go from and to
     * @returns {{left: number, right: number, justified: boolean, middle: ?number, ragged: ?Object, isSure: boolean, isApart: boolean}}
     *   ragged: from where to where the right edge may be, if only uneven lines show it; isSure: whether
     *   the lines show both edges; isApart: whether there are only short ones, in the right part of the
     *   page, which end where they were ended
     */
    measureEdges(pages, tables, width, strokes = () => []) {
        const lines = pages.flat();
        const long = lines.filter(line => line.x1 - line.x0 > width * 0.4);
        const starts = heaviestGroup(lines.map(line => [line.x0, 1]), SAME_POSITION);
        let left = starts.weight > 0 ? starts.value : DEFAULT_PDF_MARGIN;
        // The leftmost place lines share. A few numbers hanging out of the text, and lines centered on
        // the page, which start alike by chance, don't make a margin.
        const fewest = Math.max(2, lines.length * 0.01);
        const isCentered = line => Math.abs(line.x0 + line.x1 - width) < 6;
        const before = lines.filter(line => line.x0 < left - SAME_POSITION).sort((a, b) => a.x0 - b.x0);
        for (const x0 of new Set(before.map(line => line.x0))) {
            const own = before.filter(line => line.x0 >= x0 && line.x0 <= x0 + SAME_POSITION);
            // (The entries of a table of contents, with dots up to a page number, start at the margin)
            const isContents = own.length > 2 && own.every(line => /(?:[.…·]\s?){4,}\s*\d+$/.test(line.text));
            const isHanging = own.every(line => LIST_MARKER.test(line.words[0].text)) && own.length < starts.weight * 0.2 && !isContents;
            // (One is enough where all others start with a list's marker or hang under it)
            const isOverList = own.length === 1 && !own.some(startsWithMarker) && !own.every(isCentered) &&
                lines.every(line => own.includes(line) || startsWithMarker(line) || line.x0 > left + SAME_POSITION);
            if ((own.length < fewest && !isOverList) || isHanging || (!own.some(line => LIST_MARKER.test(line.words[0].text)) && own.every(isCentered) && most(own.map(line => line.x1)) - least(own.map(line => line.x1)) > 1)) continue;
            left = heaviestGroup(own.map(line => [line.x0, 1]), SAME_POSITION).value;
            break;
        }
        const edges = pages.flatMap(own => own.map((line, i) => this.edgeAt(line, own[i + 1])).filter(Boolean));
        // (Those that end far before the furthest are a first column's, or a narrow block's)
        const reach = left + (most(long.map(line => line.x1), left + 1) - left) * 0.6;
        const outward = edges.filter(({ from }) => from > reach);
        const edge = this.commonEdge(outward);
        // The outermost place enough justified lines end at, else the edge the ragged lines show
        const ends = heaviestGroup(long.map(line => [line.x1, 1]), 1.5);
        const isSetIn = line => line.x0 > left + 20;
        // The values of a table without lines can be justified up to a little before the text's own edge, which
        // titles of other lengths in the middle, all over the same place, show then
        const titles = lines.filter(line => isSetIn(line) && !line.words.slice(1).some(word => word.gap > line.size * 1.6));
        const placeOf = line => line.x0 + line.x1 - left;
        const inTable = this.isJustifiedAt(ends.value, long) && !long.some(line => !isSetIn(line) && Math.abs(line.x1 - ends.value) <= 1.5 && this.isStretched(line));
        const titled = inTable ? titles.map(placeOf).find(to => {
            const own = titles.filter(line => Math.abs(placeOf(line) - to) <= 0.6);
            return own.length > 1 && most(own.map(line => line.x0)) - least(own.map(line => line.x0)) > 3 && to > ends.value + SAME_POSITION && to <= ends.value + 20 && !lines.some(line => line.x1 > to + 1.5);
        }) : undefined;
        const justified = titled === undefined && this.isJustifiedAt(ends.value, long);
        const furthest = most(long.map(line => line.x1), left + 1);
        const isRare = at => lines.filter(line => line.x1 > at + 3).length <= Math.max(1, lines.length * 0.05);
        const mirrored = width - left;
        let right = furthest;
        let isSure = justified;
        let isApart = false;
        // Whether only its longest line shows the right edge: what is justified ends further in
        let isFurthest = false;
        if (titled !== undefined) {
            right = titled;
            isSure = true;
        } else if (justified) {
            const flush = edges.filter(({ isFlush }) => isFlush);
            const outer = clusterPositions(flush.map(({ from }) => from), 0.7).filter(at => flush.filter(({ from }) => Math.abs(from - at) <= 1).length >= 3);
            // (Words too long for their lines run out of a text whose other lines all end level)
            const isLevel = long.filter(line => Math.abs(line.x1 - ends.value) <= 1.5).length >= long.length * 0.6 && !outer.some(at => at > ends.value + 1.5);
            right = [ends.value, ...outer.filter(at => at > ends.value)].find(isRare) || (isLevel ? ends.value : furthest);
            isFurthest = right === furthest && furthest > ends.value + 1.5;
        } else if (edge.count >= 2 && edge.count >= outward.length * 0.6 && edge.from - left > width * 0.35 &&
            lines.filter(line => line.x1 > edge.to).length <= Math.max(1, lines.length * 0.1)) {
            // Anywhere up to where the next words would have fitted; equal margins are the likeliest
            // (How wide a space is wasn't always read exactly, so a line can end a little further out)
            const reached = most(lines.map(line => line.x1).filter(x => x < edge.to + 1), edge.from);
            const agreeing = edges.filter(({ from, to }) => from <= mirrored + 1 && mirrored < to).length;
            right = (mirrored >= reached - 1 && mirrored < edge.to) || (mirrored >= reached && agreeing >= edge.count * 0.8) ? mirrored : reached;
            isSure = true;
        } else {
            const trimmed = [...long.map(line => line.x1)].sort((a, b) => b - a)[Math.floor(long.length * 0.05)] || 0;
            right = Math.max(left + 1, trimmed, mirrored);
        }
        // A line in the middle between two places shows that the text goes from the one to the other, as a line
        // drawn there does, a table under its title, or a footer with a text at each end
        const isBetween = to => lines.some(line => isSetIn(line) && Math.abs(line.x0 + line.x1 - left - to) <= 1);
        if (!justified && lines.some(isSetIn)) {
            // (Lines that wrapped show between which two places it ends, unless the longest goes past both)
            const isOpen = to => to >= furthest - 1 && (!isSure || to < Math.max(edge.to, furthest + 1));
            const drawn = [...strokes(), ...tables.map(({ x0, x1 }) => ({ from: x0, to: x1 }))].filter(({ from, to }) => Math.abs(from - left) <= 1 && isOpen(to) && to - from > width * 0.5 && isBetween(to));
            if (drawn.length > 0) right = drawn[0].to;
            // (and so does the longest line, past where most seemed to end)
            else if (isSure && furthest > right + SAME_POSITION && isBetween(furthest)) right = furthest;
        }

        // Next to no text outside the tables: they show the margins better than a heading does
        if (!isSure && tables.length > 0) {
            const [from, to] = [least(tables.map(table => table.x0)), most(tables.map(table => table.x1))];
            if (left > width * 0.25) {
                left = from;
                right = most(lines.map(line => line.x1), right);
            }
            left = Math.min(left, from);
            right = to >= furthest && isBetween(to) ? to : Math.max(right, to);
        } else if (left > width * 0.25 && lines.every(isCentered)) {
            left = least(lines.map(line => line.x0), DEFAULT_PDF_MARGIN);
            right = Math.max(width - left, furthest);
        } else if (left > width * 0.25 && long.length === 0) {
            // Short lines in the right part of the page alone, as a title or a signature, show no margin
            isApart = true;
            left = DEFAULT_PDF_MARGIN;
            right = Math.max(width - left, most(lines.map(line => line.x1), 0));
        } else if (left > width * 0.4) {
            left = least(lines.map(line => line.x0));
            right = Math.max(right, width - left);
        }
        // Lines of uneven length don't show the right margin well; the middle of the page does as well
        const middle = !justified && Math.abs((left + right - width) / 2) < 12 ? width / 2 : null;
        // and so does any place between those where they may have ended
        const ragged = isSure && !justified ? { left, right, from: Math.min(right, edge.from), to: Math.max(right, edge.to) } : null;
        return { left, right, justified, middle, ragged, isSure, isApart, isFurthest };
    }

    /**
     * Measure the text area the pages share: the margins, the usual font size and line pitch.
     * Pages of another width, and those with margins of their own, are measured on their own.
     */
    measureText(pages) {
        const groups = new Map();
        for (const page of pages) {
            const key = `${Math.round(page.width / 5)} ${Math.round(page.height / 5)}`;
            if (!groups.has(key)) groups.set(key, []);
            groups.get(key).push(page);
        }
        for (const group of groups.values()) {
            // The text in tables has the cells' margins, not the page's: it counts only when there is no other
            const outside = new Map(group.map(page => [page, this.wholeLines(page.lines.filter(line => !line.margin && !this.isInTable(page, line)))]));
            for (const own of outside.values()) this.takeInHanging(own);
            const all = group.flatMap(page => page.lines);
            // What is left in the margins doesn't show where the text area is
            const hasBody = all.some(line => !line.margin);
            const bodyOf = page => (hasBody ? page.lines.filter(line => !line.margin) : page.lines);
            const body = group.flatMap(bodyOf);
            const hasOutside = [...outside.values()].some(own => own.length > 0);
            const linesOf = page => (hasOutside ? outside.get(page) : bodyOf(page));
            const lines = group.flatMap(linesOf);
            const { width } = group[0];
            const size = heaviestGroup(lines.map(line => [line.size, line.x1 - line.x0]), 0.3).value || DEFAULT_PDF_FONT_SIZE;
            // Which line comes after which shows in each column alone
            const textsOf = page => (page.sets && page.sets.length > 0 ? [undefined, ...page.sets.flatMap(({ columns }) => columns.map(({ key }) => key))]
                .map(key => page.lines.filter(line => !line.margin && line.column === key && !this.isInTable(page, line))) : [linesOf(page)]);
            const pitchOf = this.pitchesOf(group.flatMap(textsOf));
            const top = least(body.map(line => line.y - line.size), group[0].height);
            const bottom = most(body.map(line => line.y + line.size * 0.25), 0);
            const areaOf = (own, paper) => {
                const edges = this.measureEdges(own.map(linesOf), own.flatMap(page => this.tablesOf(page)), width, () => own.flatMap(page => [...this.strokesOf(page), ...(page.runningLines || [])]));
                // Columns stand over all of the text's width, though few of their lines may fill it
                for (const { columns } of own.flatMap(page => page.sets || [])) {
                    const [{ left }, { right }] = [columns[0], columns[columns.length - 1]];
                    if (left < edges.left - SAME_POSITION) edges.left = left;
                    if (right > edges.right + SAME_POSITION) edges.right = right;
                }
                const area = { ...edges, indents: own.flatMap(textsOf).flatMap(lines => this.indentsOf(lines).map(line => line.x0)),
                    pitches: own.flatMap(textsOf).flatMap(lines => this.indentsOf(lines).map(line => lines[lines.indexOf(line) + 1].y - line.y)), size, pitchOf, top, bottom, paper, ...this.reachOfPictures(own, { ...edges, top, bottom }) };
                // Text that starts further down than the margin written is moved there with space
                return { ...area, writtenTop: Math.min(area.pageTop, MAX_PDF_VERTICAL_MARGIN) };
            };
            const main = areaOf(group, group);
            for (const page of group) page.area = main;
            if (group.length > 1) {
                this.measureMargins(group, main, areaOf, linesOf);
                this.shiftMargins(group, linesOf);
            }
        }
    }

    /** A page's lines with those level in its columns as one, as wide as the page's text is */
    wholeLines(lines) {
        const rows = [];
        for (const line of lines) {
            const row = rows[rows.length - 1];
            const last = row && row[row.length - 1];
            if (last && line.column && last.column && line.column !== last.column && line.x0 > last.x1 && Math.abs(line.y - last.y) <= line.size * 0.5) row.push(line);
            else rows.push([line]);
        }
        return rows.map(row => (row.length === 1 ? row[0] : this.lineOf(row.flatMap((line, i) => line.words.map((word, k) => (i > 0 && k === 0 ? { ...word, gap: word.x0 - row[i - 1].x1 } : word))), row[0].y, row[0].size)));
    }

    /**
     * Move the area of a page whose margins changed sides for binding, but which has too few lines to
     * show them by itself: its text starts, and its full lines end, as far from those of the other pages
     */
    shiftMargins(group, linesOf) {
        for (const page of group) {
            const lines = linesOf(page);
            const { left, right, justified, size } = page.area;
            if (!justified || lines.length < 3) continue;
            const shift = least(lines.map(line => line.x0)) - left;
            const full = lines.filter(line => line.x1 - line.x0 > (right - left) * 0.9 && Math.abs(line.x1 - right - shift) <= SAME_POSITION * 1.5);
            if (Math.abs(shift) < 12 || full.length < 2 || lines.some(line => line.x1 > right + shift + size * 0.5)) continue;
            page.area = { ...page.area, left: left + shift, right: right + shift, middle: null };
        }
    }

    /**
     * Give pages set with other margins than most (files joined into one, margins that change sides
     * for binding) an area of their own. Both margins have to differ: text further in on one side is
     * indented. So is a page of little but a list, whose items start further in than another of its
     * lines, which stands where lines of the other pages do.
     * @param {function(Object): Array<Object>} linesOf - A page's lines that show its margins
     */
    measureMargins(group, main, areaOf, linesOf) {
        const starts = group.map(page => linesOf(page).map(line => line.x0));
        const isAt = (own, x) => own.filter(other => Math.abs(other - x) <= 1).length;
        const isSetIn = ({ page, area }) => area.left > main.left + 4 && linesOf(page).every(line => line.x1 <= main.right + 3) &&
            linesOf(page).some(({ x0 }) => x0 < area.left - 4 && x0 >= main.left - SAME_POSITION &&
                (Math.abs(x0 - main.left) <= SAME_POSITION || starts.some((own, i) => group[i] !== page && isAt(own, x0) > 1)));
        // (A few lines alone on a page, set in on both sides, are the rest of a quotation, and so are more of them
        // over a date or a signature that ends at the other pages' right margin, or among lines that go on past it)
        // (nor are twice as many proof of margins, where both sides are set in alike)
        const isEven = ({ left, right }) => Math.abs((left - main.left) - (main.right - right)) <= 1;
        const isQuotation = ({ page, area }) => area.left > main.left + 4 && area.right < main.right - 4 &&
            (linesOf(page).length <= (isEven(area) ? 16 : 8) || linesOf(page).some(({ x1 }) => Math.abs(x1 - main.right) <= 1.5 || (x1 > area.right + 4 && x1 <= main.right + 3)));
        const own = group.map(page => ({ page, area: areaOf([page], group) }))
            .filter(({ page, area }) => area.isSure && !area.isFurthest && page.lines.length >= 5 && !isSetIn({ page, area }) && !isQuotation({ page, area }));
        if (own.length === 0) return;
        // (Where uneven lines only show between which places they end, both can end at one place among those,
        // unless it is as far off as the left one, as with margins that change sides)
        const endsOf = area => (area.ragged ? [area.ragged.from, area.ragged.to] : [area.right, area.right]);
        const canEndAlike = (a, b) => Boolean(a.ragged || b.ragged) && Math.max(endsOf(a)[0], endsOf(b)[0]) <= Math.min(endsOf(a)[1], endsOf(b)[1]) + 1.5;
        const isMoved = (a, b) => Math.abs((a.left - b.left) - (a.right - b.right)) <= 4;
        const differs = (a, b) => Math.abs(a.left - b.left) > 4 && (isMoved(a, b) || !canEndAlike(a, b)) && Math.abs(a.right - b.right) > (a.justified && b.justified ? 4 : 12);
        const sets = [];
        for (const { page, area } of own) {
            const set = sets.find(others => !differs(others[0].area, area) && Math.abs(others[0].area.left - area.left) <= 4);
            if (set) set.push({ page, area });
            else sets.push([{ page, area }]);
        }
        if (!sets.some(([{ area }]) => differs(area, main)) && !sets.some(([{ area }], i) => sets.some((other, k) => k > i && differs(other[0].area, area)))) return;
        sets.sort((a, b) => b.length - a.length);
        const shared = areaOf(sets[0].map(({ page }) => page), group);
        for (const page of group) page.area = shared;
        for (const set of sets.slice(1)) {
            const area = areaOf(set.map(({ page }) => page), group);
            if (differs(area, shared)) for (const { page } of set) page.area = area;
        }
    }

    /**
     * The usual distance between two lines of a paragraph, for each font size. Paragraphs of one line
     * don't show it: what is between them can be space.
     * @param {Array<Array<Object>>} blocks - Lines that follow each other
     * @returns {function(number): number}
     */
    pitchesOf(blocks) {
        const [inside, any] = [{}, {}];
        for (const lines of blocks) {
            const furthest = most(lines.map(line => line.x1));
            for (let i = 1; i < lines.length; i++) {
                const [above, below] = [lines[i - 1], lines[i]];
                const [pitch, key] = [below.y - above.y, Math.round(below.size)];
                if (Math.abs(above.size - below.size) > 0.6 || pitch <= below.size * 0.9 || pitch >= below.size * MAX_PITCH) continue;
                (any[key] ||= []).push([pitch, 1]);
                const isWrapped = this.goesOn(above, below) ? above.x1 + this.neededRoom(above, below) > furthest - (furthest - above.x0) * 0.3
                    : this.isStretched(above);
                if (isWrapped) (inside[key] ||= []).push([pitch, 1]);
            }
        }
        const known = new Map();
        // A size of which nothing shows it has the spacing of the text there is most of
        const [mainSize] = Object.keys(inside).sort((a, b) => inside[b].length - inside[a].length);
        const usual = mainSize ? Math.max(SINGLE_LINE, heaviestGroup(inside[mainSize], 0.6).value / mainSize) : SINGLE_LINE;
        return size => {
            const key = Math.round(size);
            if (!known.has(key)) {
                const single = heaviestGroup((any[key] || []).filter(([pitch]) => pitch < size * 1.36), 0.6);
                known.set(key, inside[key] ? heaviestGroup(inside[key], 0.6).value : single.weight >= 2 ? single.value : 0);
            }
            return known.get(key) || size * usual;
        };
    }

    /**
     * How far up and down the pictures of a short document go past its text: its margins have to
     * leave room for them, or a picture that shares a page with text moves to the next. In a longer one
     * every other page would pay for it. Without any text the pictures alone say where the margins are.
     * @returns {Object} pageTop and pageBottom, and left and right where there is no text
     */
    reachOfPictures(pages, { left, right, top, bottom }) {
        const pictures = pages.length <= 2 ? pages.flatMap(page => page.pictures || []) : [];
        if (pictures.length === 0) return { pageTop: top, pageBottom: bottom };
        const { width, height } = pages[0];
        const { x0, y0, x1, y1 } = pictures.reduce(unionBoxes);
        const reach = {
            pageTop: Math.max(MIN_PDF_MARGIN, Math.min(top, y0)),
            // The line a picture stands on is a little higher than the picture
            pageBottom: Math.min(height - MIN_PDF_MARGIN, Math.max(bottom, y1 + 12))
        };
        if (pages.some(page => page.lines.length > 0)) return reach;
        return { ...reach, left: Math.max(MIN_PDF_MARGIN, Math.min(left, x0)), right: Math.min(width - MIN_PDF_MARGIN, Math.max(right, x1)) };
    }

    /**
     * The one page the document gets: turned as most are, with the margins most have
     * @returns {Object} area and bottomMargin: null where no page has text
     */
    writtenPage(pages) {
        const landscape = pages.filter(page => page.width > page.height).length > pages.length / 2;
        const measured = pages.filter(page => (page.width > page.height) === landscape && page.area);
        const [width, height] = landscape ? [A4_POINTS[1], A4_POINTS[0]] : A4_POINTS;
        if (measured.length === 0) return { landscape, width, height, measured, area: null, bottomMargin: null };
        const areas = [...new Set(measured.map(page => page.area))];
        const area = areas.reduce((a, b) => (measured.filter(page => page.area === b).length > measured.filter(page => page.area === a).length ? b : a));
        const bottomMargin = Math.min(measured.length > 1 ? MAX_PDF_VERTICAL_MARGIN : DEFAULT_PDF_MARGIN, height - area.pageBottom);
        return { landscape, width, height, measured, area, bottomMargin };
    }

    /**
     * The page setup written: UDF has only A4, so another size keeps its text width where it fits
     * @returns {Object} See DocxParser.parsePageSetup
     */
    pageSetup(pages, header, footer) {
        const { landscape, width, height, measured, area, bottomMargin } = this.writtenPage(pages);
        for (const page of pages) {
            const isA4 = Math.abs(page.width - width) <= 6 && Math.abs(page.height - height) <= 6;
            if (!isA4) this.addFinding('pdfPageSetup', `${Math.round(page.width * 25.4 / 72)} × ${Math.round(page.height * 25.4 / 72)} mm`, page.number);
        }

        const margin = value => Math.round(Math.max(MIN_PDF_MARGIN, value) * 10) / 10;
        if (measured.length === 0) {
            // Pictures of pages only: as large as the paper lets them be
            return { leftMargin: MIN_PDF_MARGIN, rightMargin: MIN_PDF_MARGIN, topMargin: MIN_PDF_MARGIN, bottomMargin: MIN_PDF_MARGIN, landscape };
        }
        const leftMargin = margin(Math.min(area.left, width * 0.4));
        const setup = {
            leftMargin,
            rightMargin: margin(width - leftMargin - (area.right - area.left)),
            topMargin: margin(area.writtenTop),
            bottomMargin: margin(bottomMargin),
            landscape
        };
        if (header.length > 0) setup.headerOffset = margin(Math.min(setup.topMargin / 2, 35.4));
        if (footer.length > 0) setup.footerOffset = margin(Math.min(setup.bottomMargin / 2, 35.4));
        return setup;
    }

    // ---- Pages ---------------------------------------------------------------------------------

    /**
     * Add a page's content to the document, joining the paragraph and the table that run on from
     * the page before, and keeping a page break only where that page ended early
     */
    appendPage(elements, notes, page) {
        const isFirst = elements.length === 0;
        if (page.lost) {
            // What follows it doesn't go on from what comes before it
            this.lastPage = null;
            return;
        }
        if (page.picture) {
            this.appendBlankSheets(elements);
            if (!isFirst) elements.push({ type: 'pageBreak' });
            elements.push({ type: 'pagePicture', page });
            this.lastPage = { page, last: elements[elements.length - 1], picture: true };
            return;
        }

        const { blocks: all, notes: pageNotes } = this.pageBlocks(page);
        this.addNotes(notes, pageNotes, page);
        if (all.length === 0) {
            // An empty sheet, unless its notes were all it had: they are written at the end
            if (pageNotes.length > 0) return;
            if (!isFirst) this.blankSheets.push(page);
            else if (page.isBlank) this.addFinding('pdfBlankPages', '', page.number);
            return;
        }
        if (this.blankSheets.length > 0) this.lastPage = null;
        this.appendBlankSheets(elements);
        const previous = this.lastPage;
        // The lines in the margins stay out of what runs on from page to page
        const isMargin = block => Boolean(block.margin || (block.lines && block.lines[0].margin));
        const from = Math.max(0, all.findIndex(block => !isMargin(block)));
        const to = all.length - Math.max(0, [...all].reverse().findIndex(block => !isMargin(block)));
        const [above, blocks, below] = [all.slice(0, from), all.slice(from, to), all.slice(to)];
        const { area } = page;
        const last = previous ? previous.last : null;
        const first = blocks[0];

        // What was left of the page before (a page that ends early says nothing of the bottom margin:
        // the least it can have is the most written)
        const foot = page => page.textBottom || Math.max(page.area.bottom, page.height - MAX_PDF_VERTICAL_MARGIN);
        const room = previous && !previous.picture ? foot(previous.page) - previous.bottom : 0;
        const pitch = area.pitchOf(area.size);
        // Five lines, but no more of the page than that: large type fills it with fewer
        const littleRoom = Math.max(page.height * 0.12, Math.min(pitch * 5, page.height * 0.15));

        let joined = false;
        let isRunOn = false; // Whether it goes on in a paragraph
        if (!isFirst && previous && !previous.picture) {
            // Text and tables go on only from the foot of a page to the top of the next. A table also
            // stops where its next row didn't fit.
            const nextRow = first.type === 'table' ? this.roomForRow(first, last) : 0;
            const startsAtTop = first.top - area.top <= littleRoom;
            const runsOn = startsAtTop && room <= Math.max(littleRoom, nextRow);
            const next = previous.page.area.paper === area.paper && startsAtTop && room <= littleRoom ? this.joinedOver(last, first, page, blocks[1]) : null;
            if (last.type === 'table' && first.type === 'table' && runsOn && this.joinTables(last, first, page)) {
                blocks.shift();
                joined = true;
            } else if (next) {
                blocks[0] = next;
                elements[elements.lastIndexOf(last)] = next;
                isRunOn = true;
                joined = true;
            }
        }
        if (joined) {
            // What stands in the margins between the two pages follows what runs on over them
            const at = elements.lastIndexOf(isRunOn ? blocks[0] : last);
            const between = elements.splice(at + 1).filter(element => element.lines || element.margin);
            for (const block of above) if (block.type === 'table') this.reportTable(block, area, page);
            elements.push(...[...between, ...above].map(block => ({ ...block, spaceBefore: 0 })));
        } else if (!isFirst) {
            // Whether what this page starts with would have fitted on the one before
            // (of a long paragraph its first lines would have, as it can go on over the page)
            const needed = first.type === 'paragraph' && first.lines ? Math.min(first.lines.length, 3) * pitch : first.bottom - first.top;
            const wasShort = room > littleRoom && room > needed + area.size;
            // Word moves a heading to the next page with the start of what comes after it. Where both would have
            // fitted, and before an annex even if only its heading would have, the page was ended on purpose.
            const wasHeading = this.isHeading(first, blocks[1], area) &&
                room > (ANNEX.test(first.lines[0].text) ? needed : this.heightWithNext(blocks, area) + area.size * 0.5);
            if (!previous || previous.picture || wasShort || wasHeading || page.startsWithTitle || previous.page.area.paper !== area.paper) {
                elements.push({ type: 'pageBreak' });
            }
        }

        area.tight = this.missingHeight(all, page);
        if (area.tight === 0) this.fitGap(all, below, page);
        const added = joined ? [...blocks.slice(isRunOn ? 1 : 0), ...below] : all;
        let before = isRunOn ? blocks[0] : null;
        let end = isRunOn ? blocks[0] : last;
        added.forEach((block, i) => {
            this.appendSpace(elements, before, block, area, i === 0 && !isRunOn);
            elements.push(block);
            if (block.type === 'table') this.reportTable(block, area, page);
            before = block;
            if (!below.includes(block)) end = block;
        });
        this.lastPage = { page, last: end, bottom: most(blocks.map(block => block.bottom), end.bottom || 0), picture: false };
    }

    /**
     * The paragraph that runs on from the end of a page to the start of the next, or null where none does
     * @param {Object} [next] - What follows on the new page
     */
    joinedOver(last, first, page, next = null) {
        if (last.type !== 'paragraph' || first.type !== 'paragraph' || !last.lines || !first.lines) return null;
        const area = last.area || page.area;
        const isColumn = Boolean(first.area) && first.area !== page.area;
        // A line of its own at the top of a column, such as "Cevap", heads what is below it
        const [top] = first.lines;
        const isHead = isColumn && first.lines.length === 1 && /^["“(]*\p{Lu}/u.test(top.text) && !/[.,:;!?]["”)]*$/.test(top.text) &&
            (top.x1 - top.x0 < (area.right - area.left) * 0.5 || (this.weightOf(top) === 'bold' && last.lines.every(line => this.weightOf(line) !== 'bold')));
        if (isHead) return null;
        // Two texts side by side often end alike: after the end of a sentence only a justified line that
        // fills its column shows that more follows
        const end = last.lines[last.lines.length - 1];
        const isSentence = /[.:;!?]["”)]*$/.test(end.text) && /^["“(]*[\p{Lu}\d]/u.test(first.lines[0].text);
        const isFull = last.lines.length > 2 && last.lines.every(line => Math.abs(line.x1 - area.right) <= 1.5);
        if (isColumn && isSentence && !isFull) return null;
        // Nor does a finished sentence go on in a heading, however full its line is
        const isAlike = last.alignment === 'center' || last.lines.every(line => this.weightOf(line) === 'bold');
        if (isSentence && !isAlike && this.isHeading(first, next, first.area || page.area)) return null;
        // One line that starts far in, such as a signature on the right, isn't the start of a running text
        if (last.lines.length === 1 && end.x0 - area.left > (area.right - area.left) * 0.25) return null;
        const lines = this.movedInto(first.lines, first.area || page.area, area);
        if (!lines || !this.continues(last.lines, lines[0], area, { ahead: lines[1], acrossPages: true })) return null;
        return { ...this.paragraphOf([...last.lines, ...lines], area, page), spaceBefore: last.spaceBefore, area, bottom: first.bottom };
    }

    /**
     * Lines of one column as they would stand in another as wide, or as they are if it is the same
     * @returns {?Array<Object>} null if the columns differ in width
     */
    movedInto(lines, from, to) {
        if (from.left === to.left && from.right === to.right) return lines;
        const ratio = (to.right - to.left) / (from.right - from.left);
        if (ratio < 0.85 || ratio > 1.18) return null;
        // Lines of uneven length don't show how wide their column is: those only move
        const scale = ratio < 0.94 || ratio > 1.06 ? 1 : ratio;
        const place = x => to.left + (x - from.left) * scale;
        return lines.map(line => ({
            ...line, x0: place(line.x0), x1: place(line.x1), right: place(line.right), words: line.words.map(word => ({ ...word, x0: place(word.x0), x1: place(word.x1) }))
        }));
    }

    /** How high the headings a page starts with are with the start of what follows: two lines, a row or a picture */
    heightWithNext(blocks, area) {
        let i = 1;
        while (i < blocks.length - 1 && this.isHeading(blocks[i], blocks[i + 1], area)) i++;
        const next = blocks[i];
        // Three lines aren't parted either: one of them would stand alone
        const lines = next.lines && next.lines.slice(0, next.lines.length === 3 ? 3 : 2);
        const bottom = next.type === 'table' ? next.top + (next.bottom - next.top) / next.rows.length
            : lines ? lines[lines.length - 1].y + area.size * 0.25 : next.bottom;
        return bottom - blocks[0].top;
    }

    /** Whether a page starts with a heading: a line or two centered, bold or larger, with text of another kind after it */
    isHeading(block, next, area) {
        if (block.type !== 'paragraph' || !block.lines || block.lines.length > 2 || !next) return false;
        const isStrong = ({ runs, alignment, lines }) => alignment === 'center' || lines[0].size > area.size + 1 ||
            runs.every(run => run.type !== 'text' || run.bold || run.text.trim() === '');
        const text = block.lines.map(line => line.text).join(' ');
        const isCapitals = /\p{Lu}{2}/u.test(text) && !/\p{Ll}/u.test(text);
        if (!isStrong(block) && !isCapitals) return false;
        // Over a table or a picture, too
        if (next.type === 'table' || (next.type === 'paragraph' && !next.lines)) return true;
        return next.type === 'paragraph' && (next.lines.length > 1 || !isStrong(next));
    }

    /**
     * Mark the pages of a file whose pages each start with a title at one height, larger than the
     * text, as slides do: each is a page of its own, however full the one before is
     */
    markTitles(pages) {
        const titles = pages.map(page => {
            const line = page.lines.find(({ margin }) => !margin);
            return line && page.lines.length > 1 && line.size > page.area.size * 1.2 ? line : null;
        });
        const height = heaviestGroup(titles.filter(Boolean).map(line => [line.y, 1]), 4);
        const isTitle = line => Boolean(line) && Math.abs(line.y - height.value) <= 4;
        if (pages.length < 2 || titles.filter(isTitle).length < Math.max(2, pages.length * 0.6)) return;
        pages.forEach((page, i) => { page.startsWithTitle = isTitle(titles[i]); });
    }

    /** Write the empty sheets since the last page that has something; those at the document's ends aren't */
    appendBlankSheets(elements) {
        for (const { area } of this.blankSheets) {
            elements.push({ type: 'pageBreak' }, {
                type: 'paragraph', runs: [], alignment: 'left', lineSpacing: 1, markRun: { fontFamily: 'Times New Roman', fontSize: halfPoint(area.size) }
            });
        }
        this.blankSheets = [];
    }

    /** Lines as they would stand `by` points further right */
    movedLines(lines, by) {
        if (Math.abs(by) <= 0.5) return lines;
        const move = item => ({ ...item, x0: item.x0 + by, x1: item.x1 + by });
        return lines.map(line => ({ ...move(line), right: line.right + by, words: line.words.map(move) }));
    }

    /**
     * How much of a page's empty space has to go for all of it to fit the page written: pictures
     * that reach the paper's edges stand on lines a little higher than they are
     */
    missingHeight(blocks, page) {
        const pictures = blocks.filter(block => (block.runs || []).some(run => run.type === 'image')).length;
        const { area } = page;
        if (pictures === 0 || area.pageBottom === undefined || area.pageBottom <= area.bottom) return 0;
        const [bottom, top] = [most(blocks.map(block => block.bottom)), Math.max(MIN_PDF_MARGIN, area.pageTop)];
        return Math.max(0, bottom - blocks[0].top + pictures * 8 - (page.height - MIN_PDF_MARGIN - top) + Math.max(0, blocks[0].top - top));
    }

    /**
     * Make the widest gap of a page that ends early no wider than the page written has room for, less
     * a line: an address at its foot can stand in the margin, and would go to a page of its own.
     * @param {Array<Object>} below - Those of the blocks that stand in the margin
     */
    fitGap(blocks, below, page) {
        const { area, height, bottomMargin } = this.written;
        const last = blocks[blocks.length - 1];
        if (!area || blocks.length < 2 || page.area.paper !== area.paper || !last.lines) return;
        const gapOf = i => blocks[i].top - blocks[i - 1].bottom;
        const widest = blocks.map((block, i) => i).slice(1).reduce((a, b) => (gapOf(b) >= gapOf(a) ? b : a));
        const { size, y } = last.lines[last.lines.length - 1];
        const pitch = page.area.pitchOf(page.area.size);
        const isBelow = below.includes(blocks[widest]);
        if (!isBelow && gapOf(widest) < page.height * 0.12) return;
        const end = y + size * (SINGLE_LINE * (last.lineSpacing || 1) - 0.9);
        const over = end - page.area.writtenTop + size * SINGLE_LINE - (height - area.writtenTop - Math.max(MIN_PDF_MARGIN, bottomMargin));
        if (over > 0) blocks[widest].lessSpace = Math.min(over, gapOf(widest) - (isBelow ? size * 0.5 : pitch * 2));
    }

    /**
     * Keep the empty space above a block: as empty lines where whole lines fit it, as petitions
     * are typed, else as space above the paragraph
     */
    appendSpace(elements, above, block, area, isPageTop) {
        if (isPageTop && elements.length > 0 && elements[elements.length - 1].type !== 'pageBreak') return;
        const firstSize = block.lines ? block.lines[0].size : area.size;
        const pitch = area.pitchOf(firstSize);
        if (above && above.lines && above.lineSpacing && block.lines) this.fitSpacing(above, block);
        // Next to a table or a picture, the space around the text
        let extra = above && above.lines && above.lineSpacing && block.lines
            ? this.spaceBetween(above, block)
            : (above ? block.top - above.bottom : block.top - area.writtenTop);
        if (area.tight > 0 && extra > 0) {
            const less = Math.min(extra, area.tight);
            [extra, area.tight] = [extra - less, area.tight - less];
        }
        if (block.lessSpace > 0) extra -= block.lessSpace;
        if (extra < 1) return;
        const lines = Math.round(extra / pitch);
        if (lines >= 1 && lines <= MAX_EMPTY_LINES && Math.abs(extra - lines * pitch) <= Math.max(0.8, pitch * 0.08 * Math.sqrt(lines))) {
            const spacing = Math.max(1, Math.round(pitch / (firstSize * SINGLE_LINE) * 20) / 20);
            for (let i = 0; i < lines; i++) {
                elements.push({ type: 'paragraph', runs: [], alignment: 'left', lineSpacing: spacing, markRun: { fontFamily: this.familyOf(block), fontSize: halfPoint(firstSize) } });
            }
        } else if (block.type === 'paragraph') {
            block.spaceBefore = halfPoint(extra);
        }
    }

    /**
     * Write a paragraph of one line, whose spacing is only taken from the document's other text, as
     * close as it stands to the text under it: labels and signatures often have single spacing
     */
    fitSpacing(above, block) {
        const [line, next] = [above.lines[0], block.lines[0]];
        if (above.lines.length > 1 || !(above.lineSpacing > 1) || Math.abs(line.size - next.size) > 0.3) return;
        const extra = this.spaceBetween(above, block);
        if (extra < -1) {
            above.lineSpacing = usualSpacing(above.lineSpacing + extra / (line.size * SINGLE_LINE));
            if (Math.abs(line.x0 - next.x0) <= SAME_POSITION) block.spacingAbove = above.lineSpacing;
        } else if (extra > 1 && above.spacingAbove < above.lineSpacing) {
            // The last of them has space under it, which doesn't show its spacing: as the one above it
            above.lineSpacing = above.spacingAbove;
        }
    }

    /**
     * The space between two texts that their own line spacing doesn't account for: a line's space is
     * under it, and larger letters reach higher
     */
    spaceBetween(above, block) {
        const [last, first] = [above.lines[above.lines.length - 1], block.lines[0]];
        return first.y - last.y - last.size * SINGLE_LINE * above.lineSpacing - (first.size - last.size) * 0.9;
    }

    familyOf(block) {
        const run = (block.runs || []).find(item => item.type === 'text');
        return run ? run.fontFamily : 'Times New Roman';
    }

    /**
     * A page's paragraphs, tables and pictures, top to bottom
     * @returns {{blocks: Array<Object>, notes: Array<Object>}} notes: the footnotes at its foot
     */
    pageBlocks(page) {
        const { area } = page;
        const tables = this.tablesOf(page);
        const letters = new LetterRows(page.chars);
        const pieces = writtenPieces(page.lines.flatMap(line => line.words.flatMap(word => word.chars)));
        for (const line of page.overlays) for (const piece of writtenPieces(line.words.flatMap(word => word.chars))) pieces.push(piece);
        const inTables = fillTables(tables, pieces);
        this.styleWords(page, tables, shadeCells(tables, page, letters), letters);
        for (const { text } of placeTurnedText(tables, page.turned)) this.addFinding('pdfRotatedText', text, page.number);

        let lines = page.lines;
        if (inTables.size > 0) lines = lines.map(line => this.lineWithout(line, inTables)).filter(Boolean);
        const footnotes = this.columnNotes(page, lines) || { notes: [{ lines: this.takeFootnotes(page, lines, area), area }] };
        if (footnotes.rest) lines = footnotes.rest;
        else lines = lines.filter(line => !footnotes.notes[0].lines.includes(line));

        let { pictures } = page;
        const parsed = new Map();
        for (const table of tables) {
            const own = pictures.filter(picture => boxArea(intersectBoxes(picture, table)) > boxArea(picture) * 0.7);
            pictures = pictures.filter(picture => !own.includes(picture));
            parsed.set(table, this.tableOf(table, page, own));
        }

        const margins = edge => {
            const own = lines.filter(line => line.margin === edge);
            this.markTabs(own, area);
            return this.paragraphs(own, area, page);
        };
        const text = lines.filter(line => !line.margin);
        // Frames in the margins, as the lines there (see markMargin)
        const framesAt = edge => tables.filter(table => {
            const own = page.lines.filter(line => line.column === table.column && line.y > table.y0 && line.y - line.size / 2 < table.y1);
            return own.length > 0 && own.every(line => line.margin === edge);
        }).map(table => ({ ...parsed.get(table), margin: edge }));
        const [headed, footed] = [framesAt('header'), framesAt('footer')];
        const inMargin = new Set([...headed, ...footed].map(({ rows }) => rows));
        // Tables stand among the lines, and so do pictures with no text beside them: one across the
        // columns parts what is above it from what is below
        const isAlone = picture => !text.some(line => line.y > picture.y0 + 2 && line.y - line.size * 0.7 < picture.y1 - 2);
        const flow = [...text, ...tables.filter(table => !inMargin.has(parsed.get(table).rows)).map(table => objectOf(table, area.size, { table, ...(table.column && { column: table.column }) })),
            ...pictures.filter(isAlone).map(picture => objectOf(picture, area.size, { picture, ...(page.sets.length > 0 && { column: (columnAt(page.sets, picture) || {}).key }) }))].sort((a, b) => a.y - b.y);
        const regions = this.regionsOf(flow, area, page);
        const byTop = (a, b) => a.top - b.top;
        const blocks = [...[...headed, ...margins('header')].sort(byTop), ...this.regionBlocks(regions, page, parsed, pictures), ...[...margins('footer'), ...footed].sort(byTop)];
        // (Rows found among the columns can have lines between them)
        this.reportStrokes(page);

        this.placeOverlays(blocks, page.overlays.map(line => this.lineWithout(line, inTables)).filter(Boolean), area, page);
        return {
            blocks,
            notes: this.noteBlocks(footnotes.notes, page)
        };
    }

    /** A line without some of its letters, or null if none are left */
    lineWithout(line, gone) {
        if (!line.words.some(word => word.chars.some(char => gone.has(char)))) return line;
        const words = line.words.map(word => {
            const chars = word.chars.filter(char => !gone.has(char));
            if (chars.length === word.chars.length) return word;
            if (chars.length === 0) return null;
            return { ...word, chars, text: chars.map(char => char.text).join(''), x0: chars[0].x0, x1: most(chars.map(char => char.x1)) };
        }).filter(Boolean);
        return words.length > 0 ? this.partOf(line, words) : null;
    }

    /**
     * The blocks of a page's regions (see splitColumns), in reading order: their paragraphs, tables
     * and pictures. A paragraph that goes on from the foot of a column to the top of the next is one.
     * @param {Map<Object, Object>} parsed - The parsed table for each of the page's tables
     * @returns {Array<Object>}
     */
    regionBlocks(regions, page, parsed, pictures) {
        const own = regions.map(() => []);
        for (const picture of pictures) own[this.regionOf(picture, regions)].push(picture);
        const blocks = [];
        regions.forEach((region, i) => {
            const { area } = region;
            const parts = this.textAndTables(region, parsed, page);
            for (const group of this.levelPictures(own[i])) this.placePicture(parts, group, region, page);

            for (const block of parts) if (block.type === 'table' && region.columns) block.isInColumn = true;

            const last = blocks[blocks.length - 1];
            const before = regions[i - 1];
            const goesOver = before && region.columns && before.columns === region.columns && last && parts.length > 0 && parts[0].top < region.columns.top + area.size;
            const room = goesOver ? region.columns.bottom - last.bottom : Infinity;
            if (last && last.type === 'table' && parts.length > 0 && parts[0].type === 'table') {
                // (A table stops where its next row didn't fit)
                const [first] = parts;
                if (room < Math.max(area.pitchOf(area.size) * 1.6, this.roomForRow(first, last)) && this.joinTables(last, first, page)) parts.shift();
            } else if (room < area.pitchOf(area.size) * 1.6) {
                const joined = this.joinedOver(last, parts[0], page, parts[1]);
                if (joined) {
                    blocks[blocks.length - 1] = { ...joined, top: last.top };
                    parts.shift();
                }
            }
            for (const block of parts) blocks.push(block);
        });
        return blocks;
    }

    /**
     * The lines of running text that justifying stretches over their column's whole width. In a narrow one
     * the gaps between their words are as wide as those after a form's labels.
     * @returns {Set<Object>}
     */
    justifiedLines(lines) {
        const isNear = (a, b) => Math.abs(a - b) <= 1.5;
        const stretched = lines.filter(line => this.isStretched(line));
        const isSpread = line => {
            const gaps = line.words.slice(1).map((word, i) => word.x0 - line.words[i].x1);
            return gaps.length > 0 && most(gaps) <= least(gaps) * 1.7;
        };
        const found = new Set();
        // From one line of a paragraph to the next: two words alone could be a label and its value
        const goesOn = (line, other) => found.has(other) && Math.abs(line.y - other.y) <= line.size * 2.2;
        const isFull = line => isSpread(line) && stretched.filter(other => isNear(other.x0, line.x0) && isNear(other.x1, line.x1)).length > 1;
        lines.forEach((line, i) => {
            if (isFull(line) && (line.words.length > 2 || goesOn(line, lines[i - 1]))) found.add(line);
        });
        return found;
    }

    /**
     * Whether a word goes on from the one before it on its line, whatever stands above and below: they are
     * drawn in one go, with a space no wider than the line's others. No label is parted from its value
     * there, nor a column from the next: justified text has wide spaces that line up by chance.
     */
    isRunOn({ words, size }, i) {
        const isOneGo = k => k > 0 && k < words.length && words[k].chars[0].show !== undefined && (words[k].spaces || 0) < 2 &&
            words[k].chars[0].show === words[k - 1].chars[words[k - 1].chars.length - 1].show;
        if (!isOneGo(i)) return false;
        const gapOf = k => words[k].x0 - words[k - 1].x1;
        const others = words.map((_, k) => k).filter(k => k !== i && isOneGo(k)).map(gapOf);
        return others.length > 0 ? gapOf(i) <= least(others) * 1.7 : gapOf(i) <= size * 0.6;
    }

    /**
     * Whether some lines still have the words of each line of others side by side and in their order,
     * though labels were joined or moved: only at a wide gap, where a value starts, can a line be parted
     */
    keepsOrder(lines, before) {
        const textOf = words => words.map(word => word.text).join('').replace(/[^\p{L}\p{N}]/gu, '');
        const text = textOf(lines.flatMap(line => line.words));
        return textOf(before.flatMap(line => line.words)).length === text.length && before.every(line => {
            const starts = line.words.map((_, i) => i).filter(i => i === 0 || (line.words[i].x0 - line.words[i - 1].x1 > line.size * 0.5 && !this.isRunOn(line, i)));
            return starts.every((from, k) => text.includes(textOf(line.words.slice(from, starts[k + 1]))));
        });
    }

    /**
     * Join the lines of labels too long for their column, in forms and tables without lines: a line
     * right under a label whose first word had no room there, where the form's entries stand further
     * apart. Read line by line, its end would be an entry of its own, or stand inside the value.
     * The order the page is drawn in tells the same of a single label, beside a text that runs on.
     */
    joinLabels(lines) {
        const isNear = (a, b) => Math.abs(a - b) <= 1.5;
        const isWide = (line, i) => line.words[i].x0 - line.words[i - 1].x1 > line.size * 1.2 && !this.isRunOn(line, i);
        const firstGap = line => line.words.findIndex((word, i) => i > 0 && i <= 5 && isWide(line, i));
        const running = this.justifiedLines(lines);
        const forms = lines.map(line => [line, running.has(line) ? -1 : firstGap(line)]).filter(([, i]) => i > 0).map(([line, i]) => ({ x: line.x0, start: line.words[i].x0 }));
        const joined = new Map();
        for (const { x, start } of forms.filter((own, i) => forms.findIndex(other => isNear(other.x, own.x) && isNear(other.start, own.start)) === i)) {
            // Each line's label and value in this form: either can be missing
            const parts = lines.map(line => {
                if (joined.has(line) || running.has(line)) return null;
                if (isNear(line.x0, start)) return { label: [], value: line.words };
                if (!isNear(line.x0, x)) return null;
                // (In running text a word can stand there by chance: before a value the gap is wide, or the line's widest by far)
                const gaps = line.words.map((word, i) => (i > 0 ? word.x0 - line.words[i - 1].x1 : 0));
                const isApart = i => isWide(line, i) || gaps.every((gap, k) => k === 0 || k === i || gap < gaps[i] * 0.75);
                const at = line.words.findIndex((word, i) => i > 0 && isNear(word.x0, start) && gaps[i] > line.size * 0.5 && isApart(i) && !this.isRunOn(line, i));
                const label = at < 0 ? line.words : line.words.slice(0, at);
                return label.length > 5 || label[label.length - 1].x1 > start - 1 ? null : { label, value: at < 0 ? [] : line.words.slice(at) };
            });
            const isForm = parts.filter(own => own && own.label.length > 0 && own.value.length > 0).length >= 3;
            const right = most(parts.filter(Boolean).flatMap(({ value }) => value.map(word => word.x1)));
            const hasNoRoom = (words, word, end) => words[words.length - 1].x1 + word.chars[0].size * 0.25 + word.x1 - word.x0 > end;
            const isBold = words => words.every(word => word.chars.every(char => char.bold));
            const isColon = words => words.length > 0 && words[0].text.startsWith(':');
            // The labels' lines from the top down: a value centered beside one stands between two of its lines
            const labels = lines.map((line, i) => i).filter(i => parts[i] && parts[i].label.length > 0);
            const yOf = i => this.partOf(lines[i], parts[i].label).y;
            const near = labels.map((i, k) => (k > 0 && parts.slice(labels[k - 1], i).every(Boolean) ? { i, above: labels[k - 1], step: yOf(i) - yOf(labels[k - 1]) } : null)).filter(Boolean);
            // (With a further cell at its end, a line's value goes on nowhere)
            const isWhole = value => value.every((word, k) => k === 0 || word.x0 - value[k - 1].x1 <= word.chars[0].size * 1.2);
            // Drawn before the value beside its first line, which runs on: a cell's text, then the next one's
            const isDrawnFirst = ({ i, above }) => {
                const [over, own] = [parts[above], parts[i]];
                if (over.value.length === 0 || own.value.length === 0) return false;
                // (Prose: numbers and codes in columns of their own run on nowhere)
                const text = over.value.map(word => word.text).join('');
                if (over.value.length < 3 || text.length < over.value.length * 3.5 || !isWhole(over.value) || !isWhole(own.value)) return false;
                const orders = [over.label, own.label, over.value, own.value].map(words => words[0].chars[0].order);
                return orders.every((order, k) => k === 0 || order > orders[k - 1]) && /^["“”'‘]*[\p{Ll}\d]/u.test(own.value[0].text) &&
                    hasNoRoom(over.value, own.value[0], right - 1.5);
            };
            if (!isForm && !near.some(isDrawnFirst)) continue;
            const goesOn = ({ i, above }) => {
                const [over, own] = [parts[above], parts[i]];
                if (over.value.length > 0 && own.value.length > 0 && (isColon(own.value) || !isWhole(over.value) || !isWhole(own.value) || !hasNoRoom(over.value, own.value[0], right - 1.5))) return false;
                // (A date under a date is the next entry's)
                const isDate = words => words.length === 1 && /^\d{1,2}[./-]\d{1,2}[./-]\d{4}$/.test(words[0].text);
                if (isDate(over.label) && isDate(own.label)) return false;
                // (Nor does one with its value right after it, "Dosya No: 2019/499")
                if (over.label.some(word => /\p{L}:$/u.test(word.text))) return false;
                return hasNoRoom(over.label, own.label[0], start - lines[i].size * 1.2) && !/[:.;]$/.test(over.label[over.label.length - 1].text) &&
                    !LIST_MARKER.test(over.label[0].text) && !LIST_MARKER.test(own.label[0].text) && isBold(over.label) === isBold(own.label);
            };
            // Where all entries stand as far apart, a label without a value ends the one above if each value has a colon
            const hasColons = labels.filter(i => isColon(parts[i].value)).length >= 3 && labels.every(i => parts[i].value.length === 0 || isColon(parts[i].value));
            const pitch = least(near.map(({ step }) => step));
            const entries = near.filter(({ step }) => step >= pitch * 1.1);
            const tight = near.filter(own => !entries.includes(own));
            // (A line over the form or a heading under it stands apart from it, however close its entries are)
            const isEntryOfForm = ({ i, above }) => [k => k <= above, k => k >= i].every(isBeyond => labels.some(k => isBeyond(k) && parts[k].value.length > 0));
            const isSpaced = entries.filter(isEntryOfForm).length > 1 && tight.every(({ step }) => step <= pitch * 1.05) && tight.every(goesOn);
            // (it stands between the two, or on the first one's line: then a label left empty, as "VEKİLİ" under
            // a party or a heading over the next ones, looks the same, and only the words tell)
            const textOf = i => parts[i].label.map(word => word.text).join(' ');
            const isPhrase = ({ i, above }) => /^\p{Ll}/u.test(textOf(i)) || (/[ıiuü]n$/.test(textOf(above).toLocaleLowerCase('tr')) && /[ıiuü]$/.test(textOf(i).toLocaleLowerCase('tr')));
            const isEnd = own => hasColons && parts[own.i].value.length === 0 && isColon(parts[own.i - 1].value) &&
                (own.i === own.above + 1 ? isPhrase(own) : own.i === own.above + 2 && parts[own.above].value.length === 0);
            // Nor is an empty label another's end if the form has it again
            const isEntry = own => parts[own.i].value.length === 0 && parts[own.above].value.length > 0 && !isPhrase(own) && labels.some(i => i !== own.i && textOf(i) === textOf(own.i));
            // A label's lines are no further apart than those of the values beside them: one that is starts an entry, as a date under a date
            const valueY = i => this.partOf(lines[i], parts[i].value).y;
            const valuePitch = least(lines.map((line, i) => i).filter(i => i > 0 && [i - 1, i].every(k => parts[k] && parts[k].value.length > 0) && parts[i].label.length === 0).map(i => valueY(i) - valueY(i - 1)));
            const ends = near.filter(own => own.step <= lines[own.i].size * 1.8 && (isDrawnFirst(own) ||
                (isForm && tight.includes(own) && own.step <= valuePitch * 1.3 && goesOn(own) && (isSpaced ? !isEntry(own) : isEnd(own)))));
            for (const { above: from } of ends.filter(({ above }) => !ends.some(({ i }) => i === above))) {
                let to = from;
                for (const { i, above } of ends) if (above === to) to = i;
                const own = parts.slice(from, to + 1);
                // The value can begin beside any of them
                const first = from + own.findIndex(({ value }) => value.length > 0);
                if (first < from) continue;
                const line = lines[first];
                const label = own.flatMap(part => part.label);
                // Side by side, in the room they had
                const width = sum(label.map(word => word.x1 - word.x0 + line.size * 0.25));
                const scale = Math.min(1, (start - line.size * 1.3 - x) / width);
                let at = x;
                const placed = label.map((word, k) => {
                    const place = value => at + (value - word.x0) * scale;
                    const result = { ...word, x0: at, x1: place(word.x1), gap: k > 0 ? line.size * 0.25 : word.gap, chars: word.chars.map(char => ({ ...char, x0: place(char.x0), x1: place(char.x1), y: line.y })) };
                    at = result.x1 + line.size * 0.25 * scale;
                    return result;
                });
                const [value, ...rest] = parts[first].value;
                for (let k = from; k <= to; k++) joined.set(lines[k], parts[k].value.length > 0 && k > first ? { ...this.partOf(lines[k], parts[k].value), isWrapped: true } : null);
                joined.set(line, { ...line, ...this.lineOf([...placed, { ...value, gap: Math.max(value.gap, value.x0 - placed[placed.length - 1].x1) }, ...rest], line.y, line.size), isFullValue: parts[first].value.length === 1 });
            }
        }
        return joined.size === 0 ? lines : lines.map(line => (joined.has(line) ? joined.get(line) : line)).filter(Boolean);
    }

    /**
     * Put labels that stand at the middle of a value of several lines before its first line, as forms
     * without lines have them: there they would be read inside the value's sentence. Other labels under
     * or over each other, with their values beside them, tell what is one; where any of them stands at
     * the first of several lines, they all do.
     * @param {boolean} isCarriedOn - Whether the first lines can be the rest of the text on the page before
     */
    raiseLabels(lines, isCarriedOn) {
        const isNear = (a, b) => Math.abs(a - b) <= 1.5;
        // What stands before each wide gap of a line: "Label   34   1.250,00" has two
        const running = this.justifiedLines(lines);
        const labelled = lines.map(line => (running.has(line) ? [] : line.words).flatMap((word, i) => (i > 0 && i <= 5 && word.x0 - line.words[i - 1].x1 > line.size * 1.2 && !this.isRunOn(line, i)
            ? [{ label: line.words.slice(0, i), x: line.x0, start: word.x0 }] : [])));
        // (a label alone between two lines of its value stands before them, too)
        lines.forEach((line, i) => {
            const [above, below] = [lines[i - 1], lines[i + 1]];
            if (above && below && isNear(above.x0, below.x0) && line.x1 < above.x0 - line.size) labelled[i].push({ label: line.words, x: line.x0, start: above.x0, isBetween: true });
        });
        const starts = labelled.flat().filter((own, i, all) => all.filter(other => isNear(other.x, own.x) && isNear(other.start, own.start)).length > 1);
        const found = [];
        for (const { x, start } of starts.filter((own, i) => starts.findIndex(other => isNear(other.x, own.x) && isNear(other.start, own.start)) === i)) {
            const isValue = line => line && isNear(line.x0, start);
            // (The last words of a sentence, back at the margin between two items set in, are no label)
            const isEnding = (line, above) => Boolean(above) && /^\p{Ll}/u.test(line.text) && /[.!?…]["”’)]*$/.test(line.text) && !SENTENCE_END.test(above.text);
            const isAlone = (line, above) => isNear(line.x0, x) && line.x1 < start - line.size && line.words.length <= 5 && !isEnding(line, above);
            const right = most(lines.filter((line, i) => isValue(line) || labelled[i].some(other => !other.isBetween && isNear(other.start, start))).map(line => line.x1));
            const values = [];
            lines.forEach((line, i) => {
                const beside = labelled[i].find(other => !other.isBetween && isNear(other.x, x) && isNear(other.start, start));
                const isBeside = Boolean(beside);
                if (!isBeside && !isAlone(line, lines[i - 1])) return;
                // (A bullet stands at its item's first line)
                if (isBeside && beside.label.length === 1 && BULLET.test(beside.label[0].text)) return;
                // The value's lines, one step apart
                const near = isBeside ? [line] : [lines[i - 1], lines[i + 1]].filter(isValue);
                if (near.length === 0 || (!isBeside && near.length < 2)) return;
                let [from, to] = isBeside ? [i, i] : [i - 1, i + 1];
                // Half a line over or under its label the value is on the label's line all the same
                const labelY = isBeside ? this.partOf(line, beside.label).y : line.y;
                const yOf = own => (isBeside && own === line ? this.partOf(line, line.words.slice(beside.label.length)).y : own.y);
                const steps = [[lines[i - 1], line], [line, lines[i + 1]]].filter(pair => pair.every(Boolean) && pair.some(isValue)).map(([a, b]) => yOf(b) - yOf(a));
                const pitch = isBeside ? least(steps) : near[1].y - near[0].y;
                // Each line but the last is full: the text goes on beside the label
                const goesOn = (a, b) => {
                    const above = lines[a];
                    const first = isBeside && b === i ? line.words[beside.label.length] : lines[b].words[0];
                    // A sentence of one line that ends right over a label can be another text
                    if (b === i && !(isValue(lines[a - 1]) && yOf(above) - yOf(lines[a - 1]) <= pitch * 1.1) &&
                        /\p{Ll}{5}[.!?]["”’)]?$/u.test(above.text) && !/^\p{Ll}/u.test(first.text)) return false;
                    return yOf(lines[b]) - yOf(above) <= pitch * 1.1 && above.x1 + above.size * 0.2 + first.x1 - first.x0 > right - 1.5;
                };
                if (!isBeside && !goesOn(from, to)) return;
                while (isValue(lines[from - 1]) && goesOn(from - 1, from)) from--;
                while (isValue(lines[to + 1]) && goesOn(to, to + 1)) to++;
                if (from === to) return;
                const value = lines.slice(from, to + 1).filter(other => other !== line || isBeside);
                const isMiddle = Math.abs((yOf(value[0]) + yOf(value[value.length - 1])) / 2 - labelY) <= pitch * 0.15;
                // The text of a further cell on a line of the value would come to stand inside it. Its gap
                // is wider than the others of the line, which justified text stretches alike.
                const isLast = value.every(other => {
                    const own = other === line ? line.words.slice(beside.label.length) : other.words;
                    const gaps = own.slice(1).map((word, k) => word.x0 - own[k].x1).sort((g, h) => h - g);
                    return gaps.length === 0 || gaps[0] <= line.size * 1.2 || (gaps.length > 1 && gaps[0] < gaps[1] * 1.5);
                });
                // One that levelRows has put at the first line stood in the middle, too
                const wasMoved = word => word.chars.every(char => char.isLevelled);
                const isLevelled = isBeside && beside.label.every(wasMoved);
                const isAtTop = !isLevelled && Math.abs(yOf(lines[from]) - labelY) <= pitch * 0.15;
                // The number of an item always stands at its first line
                const isItem = LIST_MARKER.test(line.words[0].text) || /^\p{L}[-–]$/u.test(line.words[0].text);
                // (its value's lines go on under it, unless a further cell or an item stands between them)
                const isValueBeside = isLevelled && from === i && isLast && !line.words.slice(beside.label.length).some(wasMoved) &&
                    !value.slice(1).some(other => LIST_MARKER.test(other.words[0].text));
                values.push({ pitch, isValueBeside, isAtTop, isRaised: from < i && !isItem && (from > 0 || !isCarriedOn) && isMiddle && isLast, line, first: lines[from], value: value.slice(1), label: isBeside ? beside.label : line.words, rest: isBeside ? line.words.slice(beside.label.length) : [] });
            });
            // Lines further apart than the closest are values of one line in rows under each other
            const own = values.filter(({ pitch }) => pitch <= least(values.map(value => value.pitch)) * 1.3);
            if (!own.some(value => value.isAtTop)) found.push(...own.filter(value => value.isRaised));
            found.push(...own.filter(({ isValueBeside }) => isValueBeside).map(({ value, line, rest }) => ({ value, full: rest.length === 1 ? line : null })));
        }
        if (found.length === 0) return lines;
        return lines.map(line => {
            const [lowered, raised] = [found.find(own => own.line === line), found.find(own => own.first === line)];
            if (lowered) return lowered.rest.length > 0 ? { ...this.partOf(line, lowered.rest), isWrapped: true } : null;
            if (!raised && found.some(({ full }) => full === line)) return { ...line, isFullValue: true };
            if (!raised) return found.some(({ value }) => value.includes(line)) ? { ...line, isWrapped: true } : line;
            const label = raised.label.map(word => ({ ...word, chars: word.chars.map(char => ({ ...char, y: line.y })) }));
            const [first, ...rest] = line.words;
            return { ...line, ...this.lineOf([...label, { ...first, gap: first.x0 - label[label.length - 1].x1 }, ...rest], line.y, line.size), isFullValue: line.words.length === 1 };
        }).filter(Boolean);
    }

    /** Whether the text at a page's end stops in the middle of a sentence, on a line filled to its end */
    isCutAtEnd(ended) {
        const { lines, runs } = (ended && !ended.picture && ended.last) || {};
        if (!lines || !runs) return false;
        const { left, right } = ended.page.area;
        return lines[lines.length - 1].x1 > right - (right - left) * 0.15 && !/[.!?:;]["”’)]*\s*$/.test(lines[lines.length - 1].text);
    }

    /**
     * The paragraphs and tables of a region. A table parts the text over it from the text under it,
     * and a label beside it goes before or after it. A paragraph that runs around a table is kept
     * whole, and the table goes after it, as UDF has no text beside a table.
     */
    textAndTables({ lines: all, area }, parsed, page) {
        const middleOf = line => line.y - line.size / 3;
        const text = all.filter(line => !line.table && !line.picture);
        const placed = this.raiseLabels(this.joinLabels(text), this.isCutAtEnd(this.lastPage));
        // Wrongly taken for labels, the words of a sentence would change places: then its lines stay as they are
        const lines = this.keepsOrder(placed, text) ? placed : [...text];
        const blocks = [];
        // The lines from one table's edge to the next, with the room they have beside it
        let from = 0;
        const place = (to, own) => {
            const part = lines.slice(from, to);
            from = Math.max(from, to);
            if (part.length === 0) return;
            this.markTabs(part, own);
            const found = this.paragraphs(part, own, page);
            // The tables passed since the last text stand beside or between the paragraph's lines
            let at = blocks.length;
            while (at > 0 && blocks[at - 1].isBeside) at--;
            if (at > 0 && this.runsOnInto(blocks[at - 1], found[0])) blocks[at - 1] = this.joinParagraphs(blocks[at - 1], found.shift(), page);
            for (const block of found) blocks.push(block);
        };
        const countTo = y => {
            const count = lines.findIndex(line => middleOf(line) > y);
            return count < 0 ? lines.length : count;
        };
        // Lines that go on over or under the table, not a label or a signature level with a row
        const isAround = level => level.length > 2 || lines.some(line => !level.includes(line) && level.some(other =>
            Math.abs(line.y - other.y) < line.size * 1.8 && Math.abs(line.x0 - other.x0) <= SAME_POSITION && Math.max(line.x1 - line.x0, other.x1 - other.x0) > (area.right - area.left) * 0.3));
        for (const { table } of all.filter(line => line.table).sort((a, b) => a.table.y0 - b.table.y0)) {
            const block = parsed.get(table) || this.tableOf(table, page, []);
            const start = Math.max(from, countTo(table.y0));
            const to = countTo(table.y1);
            const level = lines.slice(start, to);
            if (level.length === 0 || !isAround(level)) {
                const isBefore = line => (line.x0 + line.x1) / 2 <= table.x0;
                const labels = level.filter(isBefore);
                lines.splice(start, level.length, ...labels, ...level.filter(line => !isBefore(line)));
                place(start + labels.length, area);
                blocks.push(block);
                continue;
            }
            place(start, area);
            this.addFinding('pdfTables', level[0].text, page.number);
            const isLeft = median(level.map(line => (line.x0 + line.x1) / 2)) < (table.x0 + table.x1) / 2;
            const own = level.filter(line => (isLeft ? line.x0 < table.x0 : line.x1 > table.x1));
            blocks.push({ ...block, isBeside: true });
            place(to, { ...area, middle: null, ...(isLeft ? { right: most(own.map(line => line.x1)) } : { left: least(own.map(line => line.x0)) }) });
        }
        place(lines.length, area);
        return blocks.map(({ isBeside, ...block }) => block);
    }

    /** Whether a paragraph goes on in one beside or under a table, or in its cell on the next page */
    runsOnInto(last, first) {
        if (!last || !first || last.type !== 'paragraph' || first.type !== 'paragraph' || !last.lines || !first.lines || !last.area || !first.area) return false;
        const end = last.lines[last.lines.length - 1];
        // (Where both stand at the same place, only the cells' margins were measured differently)
        const isLevel = Math.abs(last.area.left - first.area.left) <= 6 && Math.abs(first.lines[0].x0 - end.x0) <= 0.6;
        const shift = isLevel ? 0 : last.area.left - first.area.left;
        if (/[.!?:]["”’)]?$/.test(end.text)) {
            // A justified text's lines all end at the edge, but for a paragraph's last
            const isJustified = last.alignment === 'justify' && last.lines.length > 2;
            if (isJustified && last.area.right - end.x1 > 0.7) return false;
            // With other room nothing else tells whether the next sentence is a new paragraph
            const [before, after] = [end.words[end.words.length - 1], first.lines[0].words[0]].map(word => Boolean(word.chars[0].bold || word.chars[0].font.bold));
            if (shift !== 0 && !/^\p{Ll}/u.test(first.lines[0].text) && (!isJustified || before !== after)) return false;
        }
        const [line, ahead] = this.movedLines(first.lines.slice(0, 2), shift);
        return this.continues(last.part || last.lines, line, last.area, { ahead, acrossPages: true });
    }

    /** One paragraph of two, see runsOnInto */
    joinParagraphs(a, b, page) {
        const lines = [...a.lines, ...b.lines];
        // Both parts show the layout; with other room, the longer one does
        const isShifted = a.area.left !== b.area.left || a.area.right !== b.area.right;
        const layout = isShifted ? (b.lines.length > a.lines.length ? { ...b, firstLineIndent: a.firstLineIndent } : a) : this.paragraphOf(lines, a.area, page);
        return { ...layout, runs: isShifted ? this.runsOf(lines, page) : layout.runs, lines, part: b.lines, area: b.area, top: a.top, bottom: b.bottom, spaceBefore: a.spaceBefore };
    }

    /** The place in a page's regions of the one a picture stands in */
    regionOf(picture, regions) {
        const [x, y] = [(picture.x0 + picture.x1) / 2, (picture.y0 + picture.y1) / 2];
        const pitch = regions[0].area.size * 1.5;
        const isIn = ({ columns, area }) => columns && y > columns.top - pitch && y < columns.bottom + pitch && x > area.left - 8 && x < area.right + 8 &&
            boxWidth(picture) <= (area.right - area.left) * 1.1;
        const column = regions.findIndex(isIn);
        if (column >= 0) return column;
        // Else among the text it follows: the last region that starts above it
        const topOf = ({ lines, columns }) => (columns ? columns.top : lines.length > 0 ? least(lines.map(line => line.y - line.size)) : -Infinity);
        const above = regions.map((region, i) => i).filter(i => topOf(regions[i]) <= y);
        return above.length > 0 ? above[above.length - 1] : 0;
    }

    /** Put pictures that stand side by side among the blocks of their region, after what starts above their middle */
    placePicture(blocks, group, { lines, area }, page) {
        const picture = group.reduce(unionBoxes);
        if (lines.some(line => !line.table && !line.picture && line.y > picture.y0 + 2 && line.y - line.size * 0.7 < picture.y1 - 2)) {
            this.addFinding('pdfPicturePlacement', '', page.number);
        }
        const middle = (picture.y0 + picture.y1) / 2;
        const at = blocks.findIndex(block => block.top > Math.min(middle, picture.y0 + 12));
        blocks.splice(at < 0 ? blocks.length : at, 0, { ...this.pictureParagraph(group, area), sourceWidth: page.area.right - page.area.left });
    }

    /** Write text that was over other text as paragraphs of its own, after the paragraph it covered */
    placeOverlays(blocks, overlays, area, page) {
        if (overlays.length === 0) return;
        this.markTabs(overlays, area);
        const after = new Map();
        for (const paragraph of this.paragraphs(overlays, area, page)) {
            const { y } = paragraph.lines[0];
            let host = blocks.filter(block => block.top <= y && block.bottom >= y - 1).pop() || null;
            if (!host) host = blocks.filter(block => block.top <= y).pop() || null;
            if (!after.has(host)) after.set(host, []);
            // It takes no room of its own on the page
            const at = host ? host.bottom : blocks.length > 0 ? blocks[0].top : y;
            after.get(host).push({ ...paragraph, top: at, bottom: at });
        }
        const placed = [...(after.get(null) || []), ...blocks.flatMap(block => [block, ...(after.get(block) || [])])];
        blocks.length = 0;
        for (const block of placed) blocks.push(block);
    }

    /**
     * The footnotes under the columns of a page, each column's under a line at its own edge
     * @returns {?{notes: Array<{lines: Array<Object>, area: Object}>, rest: Array<Object>}} The notes in
     *   the order of the columns and the other lines, or null where no column has any
     */
    columnNotes(page, lines) {
        const { size } = page.area;
        const rules = page.rules.filter(rule => rule.horizontal && !rule.used && rule.to - rule.from > 30 && rule.to - rule.from < page.width * 0.4 && rule.at > page.height * 0.4);
        const text = lines.filter(line => !line.margin);
        const isUnder = (line, { at, from }) => line.y > at && line.y - at < size * 4 && line.words.some(word => Math.abs(word.x0 - from) <= size * 2 && word.chars[0].size < size - 0.7);
        const over = rules.filter(rule => text.some(line => isUnder(line, rule)));
        if (over.length === 0) return null;
        // (Notes can be drawn after the columns, and stand in none, or be the end of one)
        const { columns: drawn } = page.sets[page.sets.length - 1] || {};
        // The columns show without what is below the lines
        const top = least(over.map(({ at }) => at));
        const isSmall = line => line.y > top && line.words.some(word => word.chars[0].size < size - 0.7 && !this.raisedLetters(line).has(word.chars[0]));
        const areas = drawn ? drawn.map(({ left, right }, i) => ({ ...page.area, middle: null, left, right, isColumn: i > 0 })) : this.quietly(() => {
            const regions = this.splitColumns(text.filter(line => !isSmall(line)), page.area, page);
            const { columns } = regions.findLast(region => region.columns) || {};
            return columns ? columns.areas || regions.filter(region => region.columns === columns).map(({ area }) => area) : [];
        });
        if (areas.length < 2) return null;
        const ends = areas.map((area, i) => (i + 1 < areas.length ? areas[i + 1].left - 1 : Infinity));
        const columnOf = word => ends.findIndex(end => word.x0 < end);
        // Notes of the page's whole width stand under all of them, and run on between two
        const isBetween = word => areas.some((area, i) => i > 0 && word.x1 > areas[i - 1].right + 2 && word.x0 < area.left - 2);
        if (text.some(line => line.y > top && line.words.some(isBetween))) return null;
        // (What an earlier set's columns hold isn't under the last ones)
        const isElsewhere = line => Boolean(drawn && line.column) && !drawn.some(({ key }) => key === line.column);
        const without = (line, isLeft) => {
            const words = line.words.filter(isLeft);
            return words.length === line.words.length ? [line] : words.length > 0 ? [this.partOf(line, words)] : [];
        };
        const notes = areas.map((area, i) => {
            const parts = text.flatMap(line => (isElsewhere(line) ? [] : without(line, word => columnOf(word) === i))).sort((a, b) => a.y - b.y);
            return { lines: this.takeFootnotes(page, parts, area), area };
        }).filter(({ lines: own }) => own.length > 0);
        const taken = new Set(notes.flatMap(({ lines: own }) => own.flatMap(line => line.words)));
        const rest = lines.flatMap(line => without(line, word => !taken.has(word)));
        // Where the last column has none, the text goes on down to the page's foot
        if (notes.length > 0 && notes[notes.length - 1].area !== areas[areas.length - 1]) page.textBottom = undefined;
        return notes.length > 0 ? { notes, rest: rest.sort((a, b) => a.y - b.y) } : null;
    }

    /** The paragraphs of a page's notes; those of one column can go on in the next */
    noteBlocks(notes, page) {
        const blocks = [];
        for (const { lines, area } of notes) {
            if (lines.length === 0) continue;
            const own = this.paragraphs(lines, { ...area, justified: this.areNotesJustified(lines, area) }, page);
            const last = blocks[blocks.length - 1];
            const joined = last && this.noteMark(own[0].lines[0]) === null && this.joinedOver(last, own[0], page);
            if (joined) blocks.splice(-1, 1, joined, ...own.slice(1));
            else blocks.push(...own);
        }
        return blocks.map(block => ({ ...block, page: page.number }));
    }

    /**
     * The lines of a page's footnotes: smaller text at the foot of the page, under a line at the left
     * margin. It starts with a mark the page's text has too, raised, or goes on from the notes of the
     * page before; a name and "(imza)" under a line are a signature, and stay in their place.
     */
    takeFootnotes(page, lines, { left, right, size, isColumn = false }) {
        // (or of the column before)
        const isRunOn = this.notesPage !== undefined && this.notesPage.number >= page.number - 1;
        const body = lines.filter(line => !line.margin);
        // (A table's line can be drawn cell by cell: its first piece alone is as short as the one over notes)
        const separators = joinRules(page.rules.filter(rule => rule.horizontal && !rule.used)).filter(rule => Math.abs(rule.from - left) <= 4 &&
            rule.to - rule.from > 30 && rule.at > page.height * 0.4).sort((a, b) => b.at - a.at);
        for (const separator of separators) {
            const below = body.filter(line => line.y > separator.at);
            if (below.length === 0) continue;
            if (below.some(line => line.size > size - 0.7)) return [];
            // (Under a column, Word's line of two inches fills more of it)
            const isShort = separator.to - separator.from < Math.max((right - left) * 0.55, Math.min(150, (right - left) * 0.8));
            // Word draws a line across the page over notes that go on from the page before,
            // other programs a short one: there the last note must have stopped in the middle
            const goesOn = isRunOn && Math.abs(below[0].size - this.notesPage.size) <= 0.5 && below[0].y - separator.at < size * 3 &&
                (!isShort || !this.notesPage.hasEnded) &&
                // (Not the last line of a table: the text under it names its source)
                !(page.tables || []).some(table => Math.abs(table.y1 - separator.at) <= 1.5 && table.ys.length > 2);
            if (!goesOn && !(isShort && this.isNoteMarked(below, body, isColumn))) continue;
            if (this.isTableUnder(separator, body)) continue;
            page.textBottom = separator.at;
            // Drawn twice by some programs
            for (const rule of page.rules) if (rule.horizontal && Math.abs(rule.at - separator.at) < 2 && Math.abs(rule.from - separator.from) < 3) rule.used = true;
            this.measureBlocks(below, { ...page.area, left, right });
            this.markNotes(below);
            this.notesPage = { number: page.number, size: below[0].size, hasEnded: /[.:;!?]["”)]*$/.test(below[below.length - 1].text) };
            const marked = below.filter(line => this.noteMark(line) !== null);
            for (const line of marked) this.noteNumber = parseInt(this.noteMark(line), 10) || this.noteNumber;
            for (const line of marked.length > 0 ? marked : below.slice(0, 1)) this.addFinding('pdfFootnotes', line.text, page.number);
            return below;
        }
        return [];
    }

    /**
     * Whether a page's footnotes are justified, which their own lines show: a style of their own often
     * leaves them ragged under a justified text. Where they don't, as those before, or as the text.
     */
    areNotesJustified(lines, area) {
        const isAtEdge = line => Math.abs(line.x1 - area.right) <= SAME_POSITION;
        if (lines.some(line => isAtEdge(line) && this.isStretched(line))) this.notesJustified = true;
        // One that ends short of the edge and yet had no room for the next line's first word
        else if (lines.some((line, i) => {
            const below = lines[i + 1];
            return below && !below.startsNote && below.y > line.y && !isAtEdge(line) && line.x1 < area.right && line.x1 + this.neededRoom(line, below) >= area.right - 1.5;
        })) this.notesJustified = false;
        return this.notesJustified === undefined ? area.justified : this.notesJustified;
    }

    /**
     * The mark of a footnote that a line starts with, or null. Letters raised there are it by themselves:
     * many programs write no space after them, and "¹4857 sayılı Kanun" isn't note 14857
     */
    noteMark(line) {
        const { chars } = line.words[0];
        const raised = this.raisedLetters(line);
        const end = chars.findIndex(char => !raised.has(char));
        const [mark = null] = (end > 0 && NOTE_MARK.exec(chars.slice(0, end).map(char => char.text).join(''))) || NOTE_MARK.exec(line.text) || [];
        return mark;
    }

    /**
     * Whether a drawn line stands under the heads of a table without other lines, whose rows can be numbered
     * as notes are: most rows under it have two wide gaps or more, or the line above it, in
     * their type, has one where they do
     */
    isTableUnder({ at }, lines) {
        // (Not those of a justified note's line, stretched since a long address had no room on it)
        const right = most(lines.map(line => line.x1));
        const isStretchedOut = ({ words, x1 }) => {
            const gaps = words.slice(1).map((word, i) => word.x0 - words[i].x1);
            return x1 > right - 2 && gaps.length > 1 && most(gaps.slice(1)) <= least(gaps.slice(1)) * 1.2;
        };
        const gapsOf = line => (isStretchedOut(line) ? [] : line.words.slice(1).map((word, i) => ({ from: line.words[i].x1, to: word.x0 })).filter(({ from, to }) => to - from > line.size * 1.5));
        const isMost = rows => rows.length > 1 && rows.length > below.length / 2;
        const below = lines.filter(line => line.y > at);
        if (isMost(below.filter(line => gapsOf(line).length > 1))) return true;
        const head = lines.filter(line => line.y <= at).pop();
        // (A gap of larger text above is the one between two columns, which their notes have as well)
        const heads = head && at - head.y < head.size * 1.5 && below.length > 0 && Math.abs(head.size - below[0].size) <= 0.5 ? gapsOf(head) : [];
        return heads.length > 0 && isMost(below.filter(line => gapsOf(line).some(gap => heads.some(({ from, to }) => Math.min(to, gap.to) - Math.max(from, gap.from) > line.size))));
    }

    /** Whether the text under a line starts with a note's mark: raised there, or raised or in brackets in the text above */
    isNoteMarked(below, body, isColumn = false) {
        const written = this.noteMark(below[0]);
        if (written === null) return false;
        const mark = written.replace(/[.)]$/, '');
        const isRaised = (char, line) => (char.size < line.size * 0.85 ? line.y - char.y > line.size * 0.12 : char.size < line.size * 0.95 && line.y - char.y > line.size * 0.25);
        if (isRaised(below[0].words[0].chars[0], below[0])) return true;
        // Written at full size, it counts the notes (or, under a line to sign on in a column, the witnesses)
        if (!isColumn && written === mark && [1, this.noteNumber + 1].includes(Number(mark))) return true;
        const above = body.filter(line => !below.includes(line));
        if (/^[[(]/.test(mark)) return above.some(line => line.text.includes(mark));
        return above.some(line => {
            const raised = line.words.map(word => word.chars.filter(char => isRaised(char, line)).map(char => char.text).join(''));
            // Typed after its word at full size, a star is a mark as well
            return raised.some(text => text.replace(/[.)]$/, '') === mark) || (/^[*†‡]/.test(mark) && line.words.some(word => word.text.length > mark.length && word.text.endsWith(mark)));
        });
    }

    /** Add a page's notes to those before; the first goes on with the last one if it has no mark of its own */
    addNotes(notes, own, page) {
        if (own.length === 0) return;
        const last = notes[notes.length - 1];
        const goesOn = last && last.page === page.number - 1 && this.noteMark(own[0].lines[0]) === null && this.joinedOver(last, own[0], page);
        if (goesOn) notes.pop();
        notes.push(...(goesOn ? [{ ...goesOn, page: page.number }, ...own.slice(1)] : own));
    }

    /**
     * Mark the lines that start a footnote: with a raised number or a sign at the notes' left edge, or
     * with the number after the last note's. A wrapped line can start with a number as well.
     */
    markNotes(lines) {
        const left = least(lines.map(line => line.x0));
        let number = 0;
        for (const line of lines) {
            const mark = this.noteMark(line);
            if (mark === null || line.x0 > left + line.size) continue;
            const value = Number(mark.replace(/\D/g, ''));
            const isRaised = this.raisedLetters(line).has(line.words[0].chars[0]);
            line.startsNote = isRaised || !value || (number > 0 && value === number + 1);
            if (line.startsNote || number === 0) number = value;
        }
    }

    /** The footnotes of every page, after the text, under a line of their own */
    appendNotes(elements, notes) {
        if (notes.length === 0) return;
        const text = value => ({ type: 'text', text: value, fontFamily: 'Times New Roman', fontSize: 10 });
        elements.push({ type: 'paragraph', runs: [], alignment: 'left' });
        elements.push({ type: 'paragraph', runs: [text('────────────────────')], alignment: 'left' });
        for (const note of notes) elements.push({ ...note, spaceBefore: 0 });
    }

    /**
     * Keep white and other light text readable without the dark area it stands on: give it the area's
     * color as its background or, on a picture, drawing or gradient, make it black
     */
    keepLightText(page) {
        const whitesUnder = char => page.whites.filter(({ order }) => order < char.painted);
        for (const char of page.chars) {
            // Pale because it is half transparent isn't light: the ink counts
            if (!char.color || brightness(char.solid) < 200 || char.isBare) continue;
            const [x, y] = [(char.x0 + char.x1) / 2, char.y - char.size / 3];
            const isBehind = box => isInBox(box, x, y) && (box.isClear || box.order < char.painted);
            const fill = page.fills.filter(box => isBehind(box) && brightness(char.solid) - brightness(box.color) > 50 && !isWhitened(box, x, y, whitesUnder(char))).pop();
            if (fill) char.background = fill.color;
            else if ([page.images, page.drawings, page.backdrops].some(boxes => boxes.some(isBehind))) char.color = null;
        }
    }

    // ---- Underlines, strikethrough and highlighting --------------------------------------------

    /**
     * The level lines drawn on a page that are no part of a table or a box, the pieces of one line
     * joined: dashes, dots, and a line drawn anew for each word or cell. A curve as flat as a line, such
     * as a wavy underline, is one too.
     * @returns {Array<Object>} { at, from, to, thickness, color, isDotted, isCurve, rules } from the top down
     */
    strokesOf(page) {
        if (page.strokes) return page.strokes;
        const tables = this.tablesOf(page);
        const inTables = new Set(tables.flatMap(rulesOfTable));
        const down = page.rules.filter(rule => !rule.horizontal && rule.to - rule.from > 3);
        const strokes = [];
        const isDotted = rule => Boolean(rule.isDotted) || rule.style === 'dotted';
        const across = page.rules.filter(rule => rule.horizontal && !inTables.has(rule)).sort((a, b) => a.at - b.at || a.from - b.from);
        let level = [];
        const close = () => {
            let last = null;
            for (const rule of level.sort((a, b) => a.from - b.from)) {
                // Dashes stand no further apart than twice their length; words' own lines, a space apart
                const reach = last ? Math.min(4, Math.max(0.6, Math.min(last.piece, rule.to - rule.from) * 2)) : 0;
                if (last && rule.from - last.to <= reach && last.color === rule.color && Math.abs(last.thickness - rule.thickness) <= 0.5) {
                    last.isDotted ||= isDotted(rule) || (rule.from - last.to > 0.6 && last.piece <= last.thickness * 2.5);
                    last.to = Math.max(last.to, rule.to);
                    last.rules.push(rule);
                } else {
                    strokes.push(last = { ...rule, isDotted: isDotted(rule), piece: rule.to - rule.from, rules: [rule] });
                }
            }
            level = [];
        };
        for (const rule of across) {
            if (level.length > 0 && rule.at - level[0].at > 0.4) close();
            level.push(rule);
        }
        close();
        // (The underline of a text that fills its cell ends a little before the cell's lines)
        const isBoxed = ({ at, from, to }) => down.some(rule => at >= rule.from - RULE_JOIN && at <= rule.to + RULE_JOIN &&
            (Math.abs(rule.at - from) <= 1.5 || Math.abs(rule.at - to) <= 1.5));
        const isShown = box => page.pictures.some(picture => isWithin(box, growBox(picture, 3)));
        const curves = page.drawings.filter(box => boxHeight(box) <= 4 && boxWidth(box) >= 8).map(box => (
            { at: (box.y0 + box.y1) / 2, from: box.x0, to: box.x1, thickness: 0.5, color: '#000000', isDotted: false, isCurve: true, rules: [] }));
        const seen = [...strokes, ...curves].filter(stroke => !isShown(ruleBox({ ...stroke, horizontal: true }))).sort((a, b) => a.at - b.at);
        // The next line below as wide as one, if any
        for (const [i, stroke] of seen.entries()) stroke.twin = seen.slice(i + 1).find(other => other.at > stroke.at + 6 && Math.abs(other.from - stroke.from) <= 1 && Math.abs(other.to - stroke.to) <= 1) || null;
        page.strokes = seen.filter(stroke => !isBoxed(stroke));
        page.boxStrokes = seen.filter(isBoxed);
        return page.strokes;
    }

    /** Whether a line is a table's though it isn't joined to it: one of a double border, or one over several columns */
    isTableLine({ at, from, to }, page) {
        // One that starts and ends within a cell is a blank or an underline in it, however near the cell's edge
        const isAtColumn = xs => xs.some(x => Math.abs(x - from) <= 4 || Math.abs(x - to) <= 4 || (x > from && x < to));
        return this.tablesOf(page).some(({ x0, x1, y0, y1, xs, ys }) => from < x1 + 4 && to > x0 - 4 && at > y0 - 4 && at < y1 + 4 &&
            (ys.some(y => Math.abs(y - at) <= (isAtColumn(xs) ? 4 : 0.7)) || xs.some(x => x > from + 4 && x < to - 4)));
    }

    /**
     * The lines drawn through a line's words. With single spacing they are as near to the line above,
     * whose underline or blank they aren't.
     * @returns {Set<Object>}
     */
    strikesOf(strokes, lines) {
        return new Set(strokes.filter(({ at, from, to }) => lines.some(line => line.y > at && line.y - line.size < at &&
            sum(line.words.filter(({ chars: [{ y, size, font }] }) => !font.symbol && y - at > size * 0.15 && y - at < size * 0.5)
                .map(word => Math.max(0, Math.min(word.x1, to) - Math.max(word.x0, from)))) > (to - from) * 0.5)));
    }

    /**
     * Whether a line drawn close under a line of text underlines it: it starts and ends where words
     * do, or runs over spaces. One that starts under a word after a label and runs on past the last
     * word is a blank with something written on it; one under a table's row or a heading, from edge to
     * edge, underlines nothing.
     */
    isUnderline(stroke, line, page) {
        // (Beside another column's line, the words over it can stand lower than most of the line)
        const over = line.words.filter(word => word.x1 > stroke.from + 1 && word.x0 < stroke.to - 1);
        const base = Math.max(line.y, most(over.flatMap(word => word.chars.map(char => char.y)), line.y));
        const depth = (stroke.at - base) / line.size;
        const margin = line.size * 0.4;
        const isAtEdge = x => line.words.some(word => x > word.x0 - margin && x < word.x1 + margin);
        const isOnSpace = x => page.chars.some(char => char.text === ' ' && Math.abs(char.y - line.y) < line.size * 0.3 && x >= char.x0 - 1 && x <= char.x1 + 1);
        const isEnd = x => isAtEdge(x) || isOnSpace(x);
        if (stroke.to < line.x0 || stroke.from > line.x1 || this.isBorder(stroke, line, page) || this.isHeadingRule(stroke, line, page.lines) || this.isTableTop(stroke, line, page)) return false;
        // One from the start of a word on can go a little past the last one, as under a space or a tab
        const isStart = line.words.some(word => Math.abs(word.x0 - stroke.from) < line.size * 0.15);
        const isPast = isStart && stroke.to > line.x1 && stroke.to < line.x1 + line.size * 2;
        if (depth < 0.45 && isEnd(stroke.from) && (isEnd(stroke.to) || isPast)) return true;
        const first = line.words.find(word => word.x1 > stroke.from + 1 && word.x0 < stroke.to - 1);
        // (What is written on a blank isn't bold, as another column's heading over its border is)
        return Boolean(first) && this.isFilledIn(stroke, line, page.lines) &&
            (!this.isUnderColumn(stroke, line) || (Math.abs(first.x0 - stroke.from) <= line.size * 0.25 && !first.chars.every(char => char.bold)));
    }

    /**
     * Whether a line drawn under a line of text is the border of its paragraph: it runs over the whole width
     * of the text, further below than an underline, and mostly under the gap between texts at both ends
     */
    isBorder(stroke, line, page) {
        const { left, right } = page.area || {};
        const isWide = left !== undefined && stroke.from <= left + SAME_POSITION && stroke.to >= right - SAME_POSITION;
        return isWide && stroke.at - line.y > line.size * 0.25 && line.words.some(word => word.gap > line.size * 3) &&
            sum(line.words.map(word => word.x1 - word.x0)) < (stroke.to - stroke.from) * 0.6;
    }

    /**
     * Whether a line close under a title further out, that goes on far past its end, is the first one of a table:
     * another as wide is drawn below, and all the text between the two stands over them
     */
    isTableTop({ at, from, to }, line, page) {
        if (from < line.x0 + line.size || to < line.x1 + line.size * 2) return false;
        const next = joinRules(page.rules.filter(rule => rule.horizontal)).filter(rule => rule.at > at + line.size && Math.abs(rule.from - from) <= 1 && Math.abs(rule.to - to) <= 1).sort((a, b) => a.at - b.at)[0];
        const rows = next ? page.lines.filter(({ y }) => y > Math.max(at, line.y) && y < next.at) : [];
        return rows.length > 1 && rows.every(({ x0, x1 }) => x0 >= from - 1 && x1 <= to + 1);
    }

    /**
     * Whether a line is drawn under a heading, from its first letter on over the whole width of the text or of
     * its column: a heading in bold isn't what is written on a blank, and none follows it
     * @param {Array<Object>} lines - The page's lines
     */
    isHeadingRule(stroke, line, lines) {
        const words = line.words.filter(word => word.x1 > stroke.from + 1 && word.x0 < stroke.to - 1);
        const at = line.words.indexOf(words[0]);
        if (at < 0 || Math.abs(words[0].x0 - stroke.from) > SAME_POSITION || stroke.to < words[words.length - 1].x1 + line.size * 2) return false;
        const depth = (stroke.at - words[0].chars[0].y) / line.size;
        if (depth < 0.1 || depth > 1.2 || !words.every(word => word.chars.every(char => char.bold || char.font.bold)) || /[:.]$/.test(words[words.length - 1].text)) return false;
        // It is as wide as the page's text, or as several lines of a column's
        const isWide = other => other !== line && other.words.some(word => Math.abs(word.x0 - stroke.from) <= SAME_POSITION) &&
            other.words.some(word => Math.abs(word.x1 - stroke.to) <= other.size * 2);
        const isWhole = () => stroke.from <= least(lines.map(({ x0 }) => x0)) + SAME_POSITION && stroke.to >= most(lines.map(({ x1 }) => x1)) - SAME_POSITION;
        if (lines.filter(isWide).length < 2 && !isWhole()) return false;
        if (words.length === line.words.length) return true;
        // Beside one that doesn't take all of its line stands other columns' text, not a label
        const isLabelled = at > 0 && (/:$/.test(line.words[at - 1].text) || words[0].x0 - line.words[at - 1].x1 < line.size * 1.2);
        const isBeside = other => other.words.some(word => word.x0 > stroke.to + 6 || word.x1 < stroke.from - 6);
        return !isLabelled && lines.filter(isBeside).length > 1;
    }

    /** The baseline of the words over a drawn line: they can stand a little higher than others of the line, as in another column */
    baseOver({ from, to }, line) {
        const over = line.words.filter(word => word.x1 > from + 1 && word.x0 < to - 1);
        return over.length > 0 ? Math.min(line.y, most(over.map(word => most(word.chars.map(char => char.y))))) : line.y;
    }

    /**
     * Whether a line drawn close under a heading is the first of the rows under it, a table without other
     * lines: they start and end within it, two of them with a text at the same place after a wide gap
     */
    isTopOfRows({ at, from, to, twin }, line, lines) {
        // (or the first of the two around the names of a table's columns)
        const between = twin ? lines.filter(own => own.y > at + own.size * 0.5 && own.y < twin.at) : [];
        const isWide = ({ words, size }) => words.some((word, i) => i > 0 && word.x0 - words[i - 1].x1 > size * 1.5);
        if (!/:$/.test(line.text) && between.length === 1 && twin.at - at < between[0].size * 3 && to - from > between[0].size * 15 && isWide(between[0]) &&
            between[0].words[0].x0 >= from - 1 && between[0].x1 <= to + 1) return true;
        if (/[:._…]$/.test(line.text) || to < line.x1 + line.size * 4 || this.weightOf(line) !== 'bold') return false;
        const rows = lines.filter(own => own.y > at + 1 && own.y < at + own.size * 8).slice(0, 4);
        if (rows.length < 2 || rows[0].y > at + rows[0].size * 2.5 || !rows.every(own => own.x0 > from - SAME_POSITION && own.x1 < to + SAME_POSITION) || rows[0].x0 > from + 12) return false;
        const starts = rows.map(own => own.words.filter((word, i) => i > 0 && word.x0 - own.words[i - 1].x1 > own.size * 1.2).map(word => word.x0));
        return starts.some((own, i) => own.some(x => starts.some((other, k) => k > i && other.some(place => Math.abs(place - x) <= 1.5))));
    }

    /** Whether a line drawn under a line of text starts after a label: a blank to fill in */
    isFilledIn(stroke, line, lines) {
        if (this.isTopOfRows(stroke, line, lines)) return false;
        const before = line.words.filter(word => word.x1 <= stroke.from + line.size * 0.4);
        const depth = (stroke.at - line.y) / line.size;
        // (An item's mark is no label: under its text is the first line of what comes next)
        const isMark = before.length === 1 && (BULLET.test(before[0].text) || LIST_MARKER.test(before[0].text)) && line.words.some(word => word.x1 > stroke.from + 1 && word.x0 < stroke.to - 1);
        return before.length > 0 && !(isMark && depth > 0.45) && depth > -0.2 && depth < 0.9;
    }

    /**
     * Whether a line drawn under a text and past it is the border under another column's heading: what stands
     * before it is far to its left and doesn't say that something follows. (A line that ends with an amount is
     * over a total.)
     */
    isUnderColumn(stroke, line) {
        const label = line.words.filter(word => word.x1 <= stroke.from + line.size * 0.4).pop();
        const over = line.words.filter(word => word.x1 > stroke.from + 1 && word.x0 < stroke.to - 1).pop();
        return Boolean(label && over) && stroke.to - over.x1 > line.size * 0.6 && !/:$/.test(label.text) && stroke.from - label.x1 > line.size * 1.2;
    }

    /** Find the few rows of a table at the foot of a page that only the next page shows to be one: see tableStart */
    markTableStart(page, next) {
        if (!next || page.chars.length === 0 || next.chars.length === 0) return;
        // Making lines takes time: only with something drawn at the end of the one page and the start of the other
        const isDrawn = ({ chars, rules, fills }, isAtEnd) => {
            const ys = chars.map(char => char.y);
            const isNear = isAtEnd ? (y => y > most(ys) - 150) : (y => y < least(ys) + 150);
            return rules.some(rule => rule.horizontal && isNear(rule.at)) || fills.some(fill => isNear(fill.y0) && boxWidth(fill) > 20 && boxHeight(fill) < 60);
        };
        if (!isDrawn(page, true) || !isDrawn(next, false)) return;
        // and with a heading that is on both, letter by letter at the same places
        const rowsOf = chars => {
            const rows = new Map();
            for (const char of chars) {
                if (char.text.trim() === '') continue;
                const y = Math.round(char.y * 10);
                if (!rows.has(y)) rows.set(y, []);
                rows.get(y).push(char);
            }
            return [...rows.values()].filter(row => row.length > 1).map(row => row.sort((a, b) => a.x0 - b.x0));
        };
        const keyOf = row => row.map(char => char.text).join('');
        const after = new Map(rowsOf(next.chars).map(row => [keyOf(row), row]));
        if (!rowsOf(page.chars).some(row => after.has(keyOf(row)) && Math.abs(after.get(keyOf(row))[0].x0 - row[0].x0) <= 1.5)) return;
        const [own, follower] = [page, next].map(({ chars, ...rest }) => ({ ...rest, chars, lines: this.buildLines(chars.map(char => ({ ...char }))).filter(line => !line.overlay) }));
        page.start = tableStart(own, follower);
    }

    /**
     * Mark the one line across a page that parts its header or footer from the text, which can be as wide as
     * a table's: another page has it at the same place, with the same text beyond it
     */
    markRunningRules(pages) {
        const found = pages.flatMap(page => [true, false].flatMap(isTop => {
            // From the page's edge on; a line can be drawn twice
            const across = page.rules.filter(rule => rule.horizontal && rule.to - rule.from >= page.width * 0.3).sort((a, b) => (isTop ? a.at - b.at : b.at - a.at));
            const [first] = across;
            if (!first || (isTop ? first.at > page.height * 0.15 : first.at < page.height * 0.85)) return [];
            const all = across.filter(rule => Math.abs(rule.at - first.at) <= 1);
            const { at: next = NaN } = across[all.length] || {};
            if (page.rules.some(rule => !rule.horizontal && rule.from < first.at + 1 && rule.to > first.at - 1)) return [];
            const chars = page.chars.filter(char => char.text !== ' ' && (isTop ? char.y < first.at : char.y - char.size * 0.5 > first.at));
            // (One right at the page's text and far from what stands beyond it is the first of a table's)
            const gapTo = own => Math.min(...own.map(char => (char.y < first.at ? first.at - char.y : char.y - char.size * 0.7 - first.at) / char.size));
            const inside = page.chars.filter(char => char.text !== ' ' && !chars.includes(char));
            if (gapTo(chars) > 2.5 && gapTo(inside) < 1.5) return [];
            const text = chars.map(char => (/\d/.test(char.text) ? '' : `${char.text}${Math.round(char.y)}`)).sort().join('');
            return text === '' ? [] : [{ page, isTop, text, all, next, at: first.at, from: first.from, to: most(all.map(({ to }) => to)) }];
        }));
        // (Two at the same places are a table's)
        const isSame = (a, b) => a.page !== b.page && a.isTop === b.isTop && a.text === b.text && !(Math.abs(a.next - b.next) <= 0.6) && ['at', 'from', 'to'].every(key => Math.abs(a[key] - b[key]) <= 0.6);
        for (const own of found) if (found.some(other => isSame(own, other))) for (const rule of own.all) rule.isRunning = true;
    }

    /** Find the last row of a table, or the rest of one, that only the page before shows to be a table's: see tableEnd */
    markTableEnd(page, before) {
        if (!before || page.column || page.chars.length === 0 || before.chars.length === 0) return;
        // Making lines takes time: only where the page starts between two lines as wide as one near the other's end, or under one
        const isLevel = (one, other) => Math.abs(one.from - other.from) <= RULE_JOIN && Math.abs(one.to - other.to) <= RULE_JOIN;
        const wide = ({ rules }) => joinRules(rules.filter(rule => rule.horizontal)).filter(({ from, to }) => to - from > page.width * 0.3);
        const first = wide(page).filter(({ at }) => at < page.height * 0.4);
        const last = wide(before).filter(({ at }) => at > before.height * 0.6);
        const isFirst = ({ at }) => !page.chars.some(char => char.y < at && char.y > page.height * 0.12);
        if (!first.some((rule, i) => (isFirst(rule) || first.slice(i + 1).some(other => isLevel(rule, other))) && last.some(other => isLevel(rule, other)))) return;
        const [own, previous] = [page, before].map(({ chars, ...rest }) => ({ ...rest, tables: null, lines: this.buildLines(chars.map(char => ({ ...char }))).filter(line => !line.overlay) }));
        const { table, top } = tableEnd(own, { ...previous, chars: before.chars });
        Object.assign(page, { end: table, tableTop: top });
    }

    /**
     * Write the blanks and separators drawn as lines, which nothing else on the page would show: with
     * underscores as wide, on the line of text they belong to or, with room for it, on one of their
     * own. A dotted line between two texts is written as dots. What can't be written so is reported,
     * see reportStrokes.
     */
    writeBlanks(page, whole = page) {
        if (!page.rules.some(rule => rule.horizontal && rule.to - rule.from >= 1)) return;
        const blankStrokes = () => this.strokesOf(page).filter(stroke => !stroke.isCurve && stroke.to - stroke.from >= 12 && !this.isTableLine(stroke, page));
        if (blankStrokes().length === 0) return;
        // Copies: the lines are made again with the blanks in them
        const lines = this.buildLines(page.chars.map(char => ({ ...char }))).filter(line => !line.overlay);
        // Lines only across can be a table's too, which the text between them tells
        page.tables = findPageTables({ ...page, lines }).tables;
        page.strokes = null;
        const strokes = blankStrokes();
        if (strokes.length === 0) return;
        const size = heaviestGroup(lines.map(line => [line.size, line.x1 - line.x0]), 0.3).value || DEFAULT_PDF_FONT_SIZE;
        const blanks = [];
        const alone = [];
        const strikes = this.strikesOf(strokes, lines);
        for (const [i, stroke] of strokes.entries()) {
            // (The line a table that goes on from the page before starts with is no blank)
            if (page.tableTop && Math.abs(stroke.at - page.tableTop.at) <= RULE_JOIN && Math.abs(stroke.from - page.tableTop.from) <= RULE_JOIN) continue;
            if (strikes.has(stroke) || this.isNoteRule(stroke, lines, size, page) || lines.some(line => this.isHeadingRule(stroke, line, lines))) continue;
            // The second line of a double one
            const isTwin = strokes.slice(0, i).some(other => stroke.at - other.at < 4 && Math.abs(other.from - stroke.from) < 3 && Math.abs(other.to - stroke.to) < 3);
            const line = lines.filter(own => stroke.at > this.baseOver(stroke, own) - own.size * 0.2 && stroke.at < own.y + own.size * 0.9)
                .sort((a, b) => Math.abs(a.y - stroke.at) - Math.abs(b.y - stroke.at))[0];
            if (!line) {
                if (isTwin) stroke.used = true;
                else alone.push(stroke);
                continue;
            }
            if (this.isTopOfRows(stroke, line, lines) || this.isTableTop(stroke, line, { rules: page.rules, lines }) || this.isUnderColumn(stroke, line)) continue;
            const isLevel = stroke.at < line.y + line.size * 0.45;
            const over = line.words.filter(word => word.x1 > stroke.from + 1 && word.x0 < stroke.to - 1);
            if (isTwin || !(this.isFilledIn(stroke, line, lines) || (isLevel && over.length === 0))) continue;
            let from = stroke.from;
            const pieces = [];
            for (const word of [...over, null]) {
                // A space from what is written on it
                const [before, after] = [from > stroke.from, Boolean(word)];
                const space = line.size * 0.25;
                pieces.push({ from: before ? from + space : from, to: after ? word.x0 - space : stroke.to, before, after });
                if (word) from = Math.max(from, word.x1);
            }
            // An amount over a line that ends with it, as above a total, isn't written on a blank: only underlined
            const isSum = over.length > 0 && pieces[pieces.length - 1].to - pieces[pieces.length - 1].from < line.size * 0.3 && /\d/.test(over.map(word => word.text).join(''));
            for (const piece of isSum ? [] : pieces) {
                const width = piece.to - piece.from;
                // Between two words of an underlined text, or typed as spaces: see styleWords
                const spaces = page.chars.filter(char => char.text === ' ' && Math.abs(char.y - line.y) < line.size * 0.3 && char.x0 > piece.from - 1 && char.x1 < piece.to + 1);
                const following = line.words.find(word => word.x0 >= piece.to - line.size);
                const next = Boolean(following) && !this.isRuledApart(page, line, { x1: piece.from + 2 }, following);
                const isTyped = next && sum(spaces.map(char => char.x1 - char.x0)) > width * 0.6;
                if (width < Math.max(12, line.size * 1.2) || (piece.before && piece.after) || isTyped) continue;
                blanks.push(this.blankLetter(page, stroke, piece, { y: line.y, size: line.size, font: line.words[0].chars[0].font }, next && !piece.before && !piece.after));
                stroke.used = true;
            }
        }
        blanks.push(...this.separators(page, alone, strokes.filter(stroke => !stroke.used), lines, size));
        for (const { rules, used } of strokes) if (used) for (const rule of rules) rule.used = true;
        for (const blank of blanks) if (page.column) blank.column = page.column;
        if (blanks.length > 0) whole.chars.push(...blanks);
    }

    /**
     * How wide a letter that draws a blank, an underscore, a dot or an underlined space, is at most: the
     * editor may draw each letter a whole number of points wide (see editorWidth)
     * @returns {?number} null for a font whose letters aren't known
     */
    blankWidth(text, { font, size, bold }) {
        const item = { text, fontFamily: font.family, fontSize: halfPoint(size), bold };
        const { letters, known } = fontWidths(item);
        return known ? Math.max(letters.get(text) * item.fontSize, wholePointWidth(item)) : null;
    }

    /** How wide an underscore, or a dot, of a blank is at most, in any font */
    underscoreWidth(text, char) {
        const known = this.blankWidth(text, char);
        if (known !== null) return known;
        const width = text === '.' ? 0.25 : /^(?:Cambria|Garamond)/.test(char.font.family) ? 0.5 : 0.556;
        return Math.max(width * char.size, Math.round(width * halfPoint(char.size)));
    }

    /** A letter standing for a blank drawn as a line: as many underscores, or dots, as are surely no wider */
    blankLetter(page, stroke, { from, to }, { y, size, font }, isBetween = false) {
        const letter = isBetween && stroke.isDotted ? '.' : '_';
        const width = this.underscoreWidth(letter, { font, size });
        const color = isPrintedBlack(stroke.color) ? null : stroke.color;
        return markLetter(page, {
            text: letter.repeat(Math.max(2, Math.floor((to - from) / width + 0.1))), isBlank: true, x0: from, x1: to, y, size,
            color, solid: color, font: { id: 'mark', family: font.family, known: true }
        });
    }

    /**
     * Lines drawn on a page away from its text: separators, a place to sign, lines to write on. Those
     * with no room above for a line of text are left to be reported, and so are the lines between a
     * table's rows.
     */
    separators(page, alone, strokes, lines, size) {
        const font = { family: 'Times New Roman' };
        const isRow = stroke => {
            const equal = strokes.filter(other => Math.abs(other.from - stroke.from) <= 2 && Math.abs(other.to - stroke.to) <= 2);
            const apart = equal.slice(1).filter((other, i) => lines.some(line => line.y > equal[i].at && line.y < other.at));
            return equal.length > 2 && apart.length >= (equal.length - 1) / 2;
        };
        const blanks = [];
        let [above, before] = [-Infinity, -Infinity];
        for (const stroke of alone.filter(stroke => stroke.to - stroke.from >= 20)) {
            const over = lines.filter(line => line.y < stroke.at + line.size * 0.2).pop();
            const under = lines.find(line => line.y > stroke.at);
            // Two next to each other, to sign on, share their room
            if (stroke.at - above > 2) [before, above] = [above, stroke.at];
            const free = Math.max(before, over ? over.y + over.size * 0.25 : 0);
            const own = Math.min(size, DEFAULT_PDF_FONT_SIZE, (stroke.at - free) / 0.9);
            if (own < Math.max(5, Math.min(size, DEFAULT_PDF_FONT_SIZE) * 0.6) || (under && under.y - under.size * 0.95 < stroke.at - under.size * 0.3) || isRow(stroke)) continue;
            blanks.push({ ...this.blankLetter(page, stroke, stroke, { y: stroke.at - own * 0.1, size: own, font }), separator: stroke });
            stroke.used = true;
        }
        return blanks;
    }

    /**
     * Whether a drawn line is the one over a page's footnotes (see takeFootnotes): only smaller text
     * follows it, with a note's mark unless the page before ended with notes that can go on here. Smaller
     * than the document's text will do where tables in small type are most of the page.
     */
    isNoteRule({ at, from, to }, lines, size, page) {
        // Under a column, only what stands in it counts, and there the mark has to be raised: a line to
        // sign on can have small text under it as well
        const under = lines.find(line => line.y > at && line.words.some(word => word.x0 < to && word.x1 > from));
        const start = under ? under.words.findIndex((word, i) => Math.abs(word.x0 - from) <= size * 2 && (i === 0 || word.gap > size)) : -1;
        if (start < 0) return false;
        const end = under.words.findIndex((word, i) => i > start && word.gap > size * 2);
        const first = start === 0 && end < 0 ? under : this.partOf(under, under.words.slice(start, end < 0 ? undefined : end));
        // (A stamp, a heading or the numbers of the lines further to the left make no column. Notes of the
        // column before can go on in it, without a mark)
        const isBeside = line => sum(line.words.filter(word => word.x1 < from).map(word => word.text.length)) > 5;
        const isUnderColumn = Boolean(page.column && !page.column.endsWith(' 0')) || lines.filter(isBeside).length > lines.length / 3;
        const goesOn = isUnderColumn && this.noteRulePage === page.number && first.y - at < size * 3;
        if (isUnderColumn && !goesOn && !this.raisedLetters(first).has(first.words[0].chars[0])) return false;
        const isTextAbove = () => {
            if ((page.others || []).some(({ bottom }) => bottom < at)) return true;
            const above = lines.filter(line => line.y < at && line.x1 - line.x0 > page.width * 0.4 && !page.tables.some(table => line.y > table.y0 && line.y - line.size / 2 < table.y1));
            return above.length === 0 || above.some(line => line.size > this.textSize - 0.3);
        };
        // (Or not smaller, on a page of little but tables in small type: a short line at the margin over the number
        // that is raised after a word further up shows it)
        const markOf = line => [...this.raisedLetters(line)].map(char => char.text).join('');
        const isMarked = () => to - from < page.width * 0.4 && first === under && Math.abs(first.x0 - from) <= SAME_POSITION && first.size <= size && first.words.length > 2 &&
            /^\d+$/.test(first.words[0].text) && lines.some(line => line.y < at && markOf(line) === first.words[0].text && !this.raisedLetters(line).has(line.words[0].chars[0]));
        const isSmaller = first.size <= size - 0.7 || (first.size <= this.textSize - 0.7 && isTextAbove()) || isMarked();
        if (!isSmaller || at <= page.height * 0.4 || to - from <= 30) return false;
        const isNote = (to - from < page.width * 0.55 && (goesOn || this.noteMark(first) !== null)) || (this.noteRulePage === page.number - 1 && first.y - at < size * 3);
        if (isNote) this.noteRulePage = page.number;
        return isNote;
    }

    /**
     * Cut the blanks that go on past the text's right edge, or as far as there once the editor has drawn
     * the text before them, where they would wrap. One that would keep less than half its length goes on
     * the next line rather than nearly disappear.
     */
    fitBlanks(lines, area) {
        for (const line of lines) {
            const word = line.words[line.words.length - 1];
            const blank = word.chars[word.chars.length - 1];
            const right = area.right + SAME_POSITION;
            if (!blank.isBlank || blank.x0 >= right - line.size) continue;
            if (blank.x1 <= right) {
                const room = area.left + Math.floor(area.right - area.left) - 0.5 - Math.max(blank.x0, this.writtenEnd(line));
                const count = Math.max(2, Math.floor(room / this.underscoreWidth(blank.text[0], blank)));
                if (count >= blank.text.length || count < blank.text.length / 2) continue;
                // It stays as wide as it is drawn for all that goes by its place
                word.chars = [...word.chars.slice(0, -1), { ...blank, text: blank.text.slice(0, count) }];
                word.text = word.chars.map(char => char.text).join('');
                line.text = line.words.map(({ text }) => text).join(' ');
                continue;
            }
            const start = Math.max(blank.x0, line.words.length === 1 ? area.left : blank.x0);
            const count = Math.max(2, Math.floor(blank.text.length * (area.right - start) / (blank.x1 - blank.x0)));
            const cut = { ...blank, text: blank.text.slice(0, count), x0: start, x1: area.right };
            word.chars = [...word.chars.slice(0, -1), cut];
            if (word.chars.length === 1) word.x0 = start;
            word.x1 = area.right;
            word.text = word.chars.map(char => char.text).join('');
            Object.assign(line, { x0: line.words[0].x0, x1: area.right, text: line.words.map(({ text }) => text).join(' ') });
        }
    }

    /** Where a line's text before the blank at its end reaches in an editor that draws letters whole points wide */
    writtenEnd(line) {
        const last = line.words[line.words.length - 1];
        const widthOf = (text, { font, size, bold }) => wholePointWidth({ text, fontFamily: font.family, fontSize: halfPoint(size), bold });
        let x = line.x0;
        line.words.forEach((word, i) => {
            if (word.tab) x = word.x0;
            else if (i > 0) x += widthOf(' '.repeat(word.chars[0].ruled || word.chars[0].blank ? this.blankSpaces(word, line) : this.spacesBefore(word, line)), word.chars[0]);
            for (const char of word === last ? word.chars.slice(0, -1) : word.chars) x += widthOf(char.text, char);
        });
        return x;
    }

    /**
     * Report the drawn lines nothing was made of, once a page; one at the same place on every page,
     * under a letterhead, only on the first
     */
    reportStrokes(page) {
        const left = [...this.strokesOf(page), ...page.boxStrokes].filter(stroke => !stroke.used && !stroke.rules.some(rule => rule.used) &&
            stroke.to - stroke.from >= 20 && !this.isTableLine(stroke, page));
        // A line down beside text, as beside a passage that was changed; one between columns has text on both sides
        const isBeside = rule => {
            const level = page.lines.filter(line => line.y > rule.from && line.y - line.size * 0.7 < rule.to);
            return level.some(line => Math.min(Math.abs(line.x0 - rule.at), Math.abs(line.x1 - rule.at)) <= 30) && !level.some(line => line.x0 < rule.at && line.x1 > rule.at) && !(level.some(line => line.x1 <= rule.at) && level.some(line => line.x0 >= rule.at));
        };
        left.push(...page.rules.filter(rule => !rule.horizontal && !rule.used && rule.to - rule.from >= 12 && rule.to - rule.from < page.height * 0.6 &&
            !this.tablesOf(page).some(table => rule.at > table.x0 - 3 && rule.at < table.x1 + 3 && rule.to > table.y0 && rule.from < table.y1) && isBeside(rule)));
        const places = left.map(({ at, from, to }) => [at, from, to].map(value => Math.round(value / 2)).join(' '));
        if (places.some(place => !this.reportedStrokes.has(place))) this.addFinding('pdfDrawings', '', page.number);
        for (const place of places) this.reportedStrokes.add(place);
    }

    /**
     * Whether a filled area is the background of a box of text: it holds whole lines, two or more, and
     * nothing is written beside it. The background of a page, a table or a side column isn't one.
     */
    isTextBox(page, fill, rows) {
        if (boxHeight(fill) > page.height * 0.6 || boxWidth(fill) < page.width * 0.25) return false;
        const letters = rows.between(fill.y0 + 1, fill.y1 + 200).filter(char => char.y > fill.y0 + 1 && char.y - char.size * 0.7 < fill.y1 - 1);
        return letters.every(char => char.x0 > fill.x0 - 1 && char.x1 < fill.x1 + 1 && char.y < fill.y1 + 1 && char.y - char.size * 0.7 > fill.y0 - 1) && rowsOf(letters) > 1;
    }

    /**
     * Give each word the lines and fills drawn along it, which aren't part of a table
     * @param {Set<Object>} shading - The fills that color a table's cells
     * @param {LetterRows} letters - The page's letters
     * @param {Array<Object>} [lines] - The lines to style, all of the page's when left out
     */
    styleWords(page, tables, shading, letters, lines = [...page.lines, ...page.overlays]) {
        const all = this.strokesOf(page);
        const strikes = this.strikesOf(all, lines);
        const strokes = all.filter(stroke => !strikes.has(stroke));
        const ruling = new Set(tables.flatMap(rulesOfTable));
        const loose = page.rules.filter(rule => rule.horizontal && rule.thickness <= 2.5 && !ruling.has(rule));
        const colors = page.fills.filter(fill => !shading.has(fill) && !ruling.has(fill));
        // A color of its own shows on that of the box around it
        const boxes = new Set(colors.filter(fill => this.isTextBox(page, fill, letters)));
        // The one painted last shows
        const areas = [...colors].sort((a, b) => b.order - a.order);
        for (const line of lines) {
            const near = loose.filter(rule => rule.at > line.y - line.size && rule.at < line.y);
            const under = strokes.filter(stroke => stroke.at > this.baseOver(stroke, line) - line.size * 0.2 && stroke.at < line.y + line.size * 0.9 &&
                stroke.thickness <= Math.max(2.5, line.size * 0.3) && this.isUnderline(stroke, line, page));
            const fills = areas.filter(fill => fill.y0 < line.y - line.size * 0.4 && fill.y1 > line.y - line.size * 0.2 &&
                (boxHeight(fill) < line.size * 2.2 || boxes.has(fill)));
            const level = strokes.filter(stroke => stroke.at > line.y - line.size * 0.05 && stroke.at < line.y + line.size * 0.45);
            if (near.length === 0 && under.length === 0 && level.length === 0 && fills.length === 0) continue;
            line.words.forEach((word, i) => {
                // A line under a wide gap alone is a blank to fill in
                const from = i > 0 ? line.words[i - 1].x1 : word.x0;
                if (word.x0 - from <= line.size) return;
                const own = level.filter(stroke => stroke.from < word.x0 && stroke.to > from &&
                    (under.includes(stroke) || (stroke.from >= from - line.size * 0.5 && stroke.to <= word.x0 + line.size * 0.5)));
                // Kept on the letter, which goes to the lines of a table's cell
                const [letter] = word.chars;
                letter.ruled = sum(own.map(stroke => Math.min(stroke.to, word.x0) - Math.max(stroke.from, from))) > (word.x0 - from) * 0.6;
                // Written before the tab, if one stands in the gap: see runsOf
                const [start, end] = [Math.max(from, least(own.map(stroke => stroke.from))), Math.min(word.x0 - line.size * 0.5, most(own.map(stroke => stroke.to)))];
                const isInGap = own.every(stroke => !this.isTableLine(stroke, page) && stroke.from >= from - line.size * 0.5 && stroke.to <= word.x0 + line.size * 0.5);
                if (isInGap && end - start >= Math.max(12, line.size * 1.2)) letter.blank = { from: start, to: end };
                if (letter.ruled || letter.blank) for (const stroke of own) stroke.used = true;
            });
            for (const word of line.words) {
                // The line under a tick is its box's
                const isMark = word.chars.every(char => char.font.symbol);
                for (const char of word.chars) {
                    const middle = (char.x0 + char.x1) / 2;
                    const isOver = ({ from, to }) => middle >= from - 0.5 && middle <= to + 0.5;
                    for (const rule of isMark || char.isBlank ? [] : near) {
                        const height = (char.y - rule.at) / char.size;
                        if (!isOver(rule) || height <= 0.15 || height >= 0.5) continue;
                        char.strike = true;
                        rule.used = true;
                    }
                    for (const stroke of isMark || char.isBlank ? [] : under) {
                        if (!isOver(stroke) || (char.y - stroke.at) / char.size > 0.05) continue;
                        char.underline = true;
                        stroke.used = true;
                    }
                    const fill = fills.find(box => middle > box.x0 && middle < box.x1 && (box.isClear || box.order < char.painted) && !char.isMark &&
                        !isWhitened(box, middle, char.y - char.size / 3, page.whites.filter(({ order }) => order < char.painted)));
                    if (fill) char.background = fill.color;
                }
            }
        }
    }

    // ---- Columns -------------------------------------------------------------------------------

    /**
     * The rest of a table without lines between its columns (see rowsAcross) at the top of the next page:
     * lines whose words keep to its columns, no further from each other than on the page before
     * @returns {{table: Object, to: number}|null} to: the number of lines it takes
     */
    restOfRows(lines, { table, x, lines: before }, page) {
        const { xs } = table;
        const columnOf = word => xs.findIndex((at, i) => i > 0 && word.x0 >= xs[i - 1] - 1 && word.x1 <= at + 1);
        const step = most(before.slice(1).map((line, i) => line.y - before[i].y));
        let to = 0;
        while (to < lines.length && !lines[to].table && !lines[to].picture && lines[to].words.every(word => columnOf(word) > 0) &&
            (to === 0 || lines[to].y - lines[to - 1].y <= step + 1.5)) to++;
        const own = lines.slice(0, to);
        const isBeside = line => new Set(line.words.map(columnOf)).size > 1;
        const isRepeated = to > 1 && own[0].text === before[0].text;
        const rest = own.slice(isRepeated ? 1 : 0);
        if (!rest.some(isBeside)) return null;
        const box = { x0: -Infinity, x1: Infinity, y0: -Infinity, y1: Infinity };
        const spans = textSpans(own, box, page.lines);
        const under = spans.slice(isRepeated ? 1 : 0);
        // A row starts at each label of a narrow first column, or where both sides start anew
        const isLabelled = xs.length > 3 && xs[1] - xs[0] < (xs[2] - xs[1]) * 0.5;
        const labels = isLabelled ? rest.map((line, i) => i).filter(i => i > 0 && columnOf(rest[i].words[0]) === 1) : [];
        let rows = [0, ...labels].map((from, i, all) => under.slice(from, all[i + 1]));
        if (!isLabelled) {
            // The row that the page cut can go on in one column only, over the first row of the page's own
            const [left, right] = [span => span.to <= x, span => span.from >= x].map(isOn => under.filter(({ spans: own }) => own.some(isOn)));
            const from = left.length > 0 && right.length > 0 ? under.indexOf(left[0].y > right[0].y ? left[0] : right[0]) : 0;
            const levels = levelRows(under.slice(from), x, true, true);
            if (levels) rows = [under.slice(0, from), ...levels.rows].filter(row => row.length > 0);
            else if (under.length - from > 2) return null;
            to -= under.length - rows.flat().length;
        }
        const [left, right] = [xs[0], xs[xs.length - 1]];
        const across = this.strokesOf(page).filter(stroke => !stroke.isCurve && stroke.from < left + 12 && stroke.to > right - 12);
        const found = proseTable([...(isRepeated ? [spans.slice(0, 1)] : []), ...rows], x, across.map(stroke => ({ ...stroke, horizontal: true, parts: stroke.rules })), table);
        const letters = lines.slice(0, to).flatMap(line => line.words.flatMap(word => word.chars));
        if (fillTables([found], writtenPieces(letters)).size < letters.length) return null;
        for (const stroke of across) if (stroke.rules.some(rule => found.rules.has(rule))) for (const rule of stroke.rules) rule.used = true;
        return { table: found, to };
    }

    /**
     * The regions of a page's text, in reading order: its columns (see findColumns), and what stands
     * over, between and under them
     */
    regionsOf(lines, area, page) {
        const regions = [];
        let rest = lines;
        for (const grid of page.grids) rest = this.withDrawnRows(rest, grid, area, page);
        for (const { columns, first } of page.sets) {
            const own = columns.map(({ key }) => rest.filter(line => line.column === key));
            if (own.filter(list => list.length > 0).length < 2) continue;
            const [top, bottom] = [least(own.flat().map(line => line.y - line.size)), most(own.flat().map(line => line.y))];
            // A line level with them, as in a wider strip between two, stands where it was written
            const isBefore = line => line.y <= top || (line.y < bottom && Boolean(line.words) && line.words[0].chars[0].order < first);
            const over = rest.filter(line => !line.column && isBefore(line));
            if (over.length > 0) regions.push(...this.stripRegions(over, area, page));
            regions.push(...this.columnRegions(own.filter(list => list.length > 0), area, page));
            this.addFinding('pdfColumns', (own[1].find(line => line.text) || { text: '' }).text, page.number);
            rest = rest.filter(line => !over.includes(line) && !own.some(list => list.includes(line)));
        }
        if (rest.length > 0 || regions.length === 0) regions.push(...this.stripRegions(rest, area, page));
        const { columns } = regions[regions.length - 1];
        if (columns && columns.areas && page.sets.length > 0) this.columns = { page: page.number, of: area, areas: columns.areas };
        return regions;
    }

    /** The regions of a set of columns, one for each */
    columnRegions(parts, area, page) {
        const texts = parts.map(lines => lines.filter(line => !line.table && !line.picture));
        texts.forEach(text => this.takeInHanging(text));
        const [lefts, ends] = [parts.map(lines => least(lines.map(({ x0 }) => x0))), parts.map(lines => most(lines.map(({ x1 }) => x1)))];
        // Those of the page before go on where they were, though only a list's items or short lines are left in them
        const { page: last, areas: before = [] } = this.columns || {};
        if (last === page.number - 1 && before.length === parts.length && before.every(({ left, right }, i) => left < lefts[i] + 3 && right > ends[i] - 3)) {
            before.forEach(({ left, right }, i) => [lefts[i], ends[i]] = [Math.min(left, lefts[i]), Math.max(right, ends[i])]);
        }
        // Columns are as wide as each other, if one has only short lines, too
        const width = most(ends.map((end, i) => end - lefts[i]));
        const areas = parts.map((lines, i) => {
            const right = lefts[i] + width < (i + 1 < parts.length ? lefts[i + 1] - area.size * 0.5 : area.right + 1) ? lefts[i] + width : ends[i];
            return { ...area, middle: null, left: lefts[i], right, justified: area.justified || this.isJustifiedAt(right, texts[i]) };
        });
        // (A table can fill a column, and go on in the next)
        const all = parts.flat();
        const columns = { top: least(all.map(line => (line.table ? line.y0 : line.y - line.size))), bottom: most(all.map(line => (line.table ? line.y1 : line.y))), areas };
        return parts.map((lines, i) => ({ lines, area: areas[i], columns }));
    }

    /**
     * The regions of text whose order doesn't show columns, by the strips it leaves empty: see
     * splitColumns. Where the columns of a page before go on, but too little text is left in them to
     * tell, they are where they were there.
     */
    stripRegions(lines, area, page) {
        const before = this.rowsOver;
        this.rowsOver = null;
        const rest = before && before.page === page.number - 1 && before.of === area ? this.restOfRows(lines, before, page) : null;
        if (rest) {
            const after = lines.slice(rest.to);
            const table = { lines: [objectOf(rest.table, area.size, { table: rest.table })], area, columns: null };
            // All of the page can be the table's, and go on over the next
            if (after.length === 0) this.rowsOver = { ...before, page: page.number };
            return [table, ...(after.length > 0 ? this.stripRegions(after, area, page) : [])];
        }
        let regions = this.splitColumns(lines, area, page);
        // The end of a text in three columns can look like two parts of the page, one under the other
        if (this.columns && this.columns.page === page.number - 1 && this.columns.of === area && this.columns.areas.length > 2 && !lines.some(line => line.table || line.picture)) {
            const { found, rest } = this.columnsBefore(lines, this.columns.areas, true);
            if (found && rest.length === 0 && found.length === this.columns.areas.length) regions = found;
        }
        if (!regions[0].columns && this.columns && page.number - this.columns.page <= 3 && this.columns.of === area) {
            const { found, rest } = this.columnsBefore(lines, this.columns.areas, page.number === this.columns.page + 1);
            if (found) {
                if (found.length > 1) this.addFinding('pdfColumns', found[1].lines[0].text, page.number);
                regions = [...found, ...(rest.length > 0 ? this.splitColumns(rest, area, page) : [])];
            }
        }
        // (Only lines that aren't in the page's columns: a numbered list beside a text would look like one)
        regions = regions.flatMap(region => (region.columns ? [region] : this.withOpenTables(region, page)));
        const { columns } = regions[regions.length - 1];
        const areas = columns && (columns.areas || regions.filter(region => region.columns === columns).map(region => region.area));
        if (columns) this.columns = { page: page.number, of: area, areas };
        return regions;
    }

    /**
     * The lines at the top of a page that go on in the columns of a page before
     * @param {Array<Object>} areas - Those columns
     * @param {boolean} isNext - Whether it is the very next page
     * @returns {{found: ?Array<Object>, rest: Array<Object>}} found: regions, or null
     */
    columnsBefore(lines, areas, isNext) {
        // (A table's lines stand outside its texts, by the margin of its cells)
        const columnOf = ({ x0, x1, chars }) => {
            const slack = chars.length === 0 ? 8 : 3;
            return areas.findIndex(({ left, right }) => x0 >= left - slack && x1 <= right + slack);
        };
        // (A table or picture among them reaches further than its middle)
        const footOf = ({ y, y1, table, picture }) => (table || picture ? y1 : y);
        const headOf = ({ y, y0, table, picture }) => (table || picture ? y0 : y);
        let end = 0;
        let foot = 0;
        while (end < lines.length && lines[end].words.every(word => columnOf(word) >= 0) &&
            (end === 0 || headOf(lines[end]) - foot < Math.max(lines[end].size, 12) * 3.5)) foot = Math.max(foot, footOf(lines[end++]));
        const run = lines.slice(0, end);
        const parts = areas.map((area, i) => run.flatMap(line => {
            const words = line.words.filter(word => columnOf(word) === i);
            return words.length === 0 ? [] : [words.length === line.words.length ? line : this.partOf(line, words)];
        }).sort((a, b) => a.y - b.y));
        // Its text breaks where the column ends
        const isColumn = (part, { right }) => {
            const { wraps, close } = this.wrapsOf(part, right, right);
            return wraps > 0 && wraps >= close * 0.25;
        };
        // One row left over: the first column's line fills it, the last ones needn't
        const isLeftOver = isNext && parts[0].length === 1 && run.length === 1 && parts[0][0].x1 > areas[0].right - 3 &&
            parts.slice(1).some(([line]) => line && Math.abs(line.x0 - areas[parts.findIndex(part => part[0] === line)].left) <= SAME_POSITION);
        if (!(isLeftOver || isColumn(parts[0], areas[0])) || parts.some((part, i) => part.length > 2 && !isColumn(part, areas[i]))) return { found: null, rest: lines };
        const columns = { top: least(run.map(line => line.y - line.size)), bottom: run[run.length - 1].y, areas };
        return {
            found: parts.map((part, i) => ({ lines: part, area: areas[i], columns })).filter(region => region.lines.length > 0),
            rest: lines.slice(end)
        };
    }

    /**
     * How the lines of a text break: at how many the next one's first word would not have fitted
     * @param {number} right - Where the text ends on the right
     * @param {number} bound - Where a line that alone reaches so far could have gone on to
     * @returns {{wraps: number, close: number}} close: how many are followed by a line right below
     */
    wrapsOf(lines, right, bound) {
        const text = lines.filter(line => !line.table && !line.picture);
        const isEdge = text.filter(line => line.x1 >= right - 1.5).length > 1;
        let [wraps, close] = [0, 0];
        for (let i = 1; i < text.length; i++) {
            const [above, below] = [text[i - 1], text[i]];
            const pitch = below.y - above.y;
            if (pitch <= 0 || pitch > above.size * 2.3) continue;
            close++;
            const limit = isEdge || above.x1 < right - 1.5 ? right : bound;
            if (above.words.length > 1 && above.x1 + above.size * 0.25 + below.words[0].x1 - below.words[0].x0 > limit) wraps++;
        }
        return { wraps, close };
    }

    /**
     * Split lines set in two or more columns, so each column is read to its end. Text is in columns
     * where an empty strip runs down the page with prose on both sides of it (see areColumns). Labels
     * and values side by side, and signatures, stay lines.
     * @param {Array<Object>} lines - Lines, and tables and pictures among them (see objectOf): one that
     *   the strip runs through ends the columns, one within a column belongs to it
     * @returns {Array<{lines: Array<Object>, area: Object, columns: ?Object}>} columns: for a column,
     *   what it shares with those beside it: { top, bottom } of their lines
     */
    splitColumns(lines, area, page, depth = 0) {
        const whole = [{ lines, area, columns: null }];
        const isText = line => !line.table && !line.picture;
        const halves = depth === 0 ? this.sheetHalves(lines, area, page) : null;
        if (halves) {
            this.addFinding('pdfColumns', (halves[1].lines.find(isText) || { text: '' }).text, page.number);
            const columns = { top: least(lines.map(line => line.y - line.size)), bottom: most(lines.map(line => line.y)), areas: halves.map(half => half.area) };
            return halves.flatMap(half => this.splitColumns(half.lines, half.area, page, 1).map(region => ({ ...region, columns: region.columns || columns })));
        }
        if (lines.filter(isText).length < 3 || depth > 2) return whole;
        const candidates = new Map();
        const isTopOf = ({ x0, x1 }, x) => x0 >= x - 1 || x1 <= x + 1;
        for (let x = area.left + (area.right - area.left) * 0.12; x < area.right - (area.right - area.left) * 0.12; x += 2) {
            // The longest run of lines the strip isn't crossed in, and with text on both sides. The two
            // sides' lines needn't be level: columns can be set a few points apart
            let run = [];
            const consider = () => {
                const text = run.filter(isText);
                const halves = [line => line.x0 < x, line => line.x1 > x].map(isOn => text.filter(isOn));
                if (halves.some(half => half.length < 2)) return;
                const [from, to] = [Math.max(...halves.map(half => half[0].y)), Math.min(...halves.map(half => half[half.length - 1].y))];
                const isShared = line => line.y >= from - line.size * 0.9 && line.y <= to + line.size * 0.9;
                const shared = text.filter(isShared);
                const count = Math.min(...halves.map(half => half.filter(isShared).length));
                if (count < 2) return;
                let start = run.indexOf(shared[0]);
                // The right column can begin higher up, also with a heading that has more room under it, where
                // the left one begins close to it too (a date there is the page's)
                const edge = least(shared.flatMap(line => line.words.filter(word => word.x0 >= x).slice(0, 1).map(word => word.x0)));
                const isDated = own => /:|\d{1,2}[./]\d{1,2}[./]\d{4}/.test(own.text) && !own.words.every(word => word.chars.every(char => char.bold));
                const isAbove = own => own.x0 >= x && halves[1].some(line => line.y > own.y && line.y - own.y < line.size * (!isDated(own) && Math.abs(own.x0 - edge) <= SAME_POSITION &&
                    halves[0][0].y > own.y && halves[0][0].y - own.y < line.size * 3.5 ? 3.5 : 1.8));
                while (start > 0 && isAbove(run[start - 1])) start--;
                // (but not under a line that has the same text's lines above beside a label)
                const [first, above] = [run[start], lines[lines.indexOf(run[start]) - 1]];
                if (above && isText(above) && first.y - above.y < first.size * 1.8 && above.words.slice(1).some(word => Math.abs(word.x0 - first.x0) <= SAME_POSITION)) start = run.indexOf(shared[0]);
                // A table at the top of one column belongs to it, with the lines level with it in the other
                const tables = run.slice(0, start + 1).filter(line => line.table && line.table.y1 > run[start].y - run[start].size * 4);
                if (tables.length === 1 && isTopOf(tables[0], x)) {
                    const at = run.findIndex(line => line === tables[0] || (isText(line) && line.y > tables[0].table.y0));
                    const under = run.slice(at, start).filter(isText);
                    if (under.length > 1 && under.every(line => (tables[0].x0 >= x ? line.x1 <= x : line.x0 >= x))) start = at;
                }
                const key = `${lines.indexOf(run[start])} ${count}`;
                const end = run.indexOf(shared[shared.length - 1]) + 1 + this.columnTail(run, run.indexOf(shared[shared.length - 1]) + 1, x, count, area, page);
                // Another strip beside this one can be clear of more lines
                const known = candidates.get(key);
                if (!known || known.run.length < end - start) candidates.set(key, { x, run: run.slice(start, end), count, edge });
                // (or of as many: which of the two parts columns shows only when they are read)
                else if (known.run.length === end - start && Math.abs(known.edge - edge) > SAME_POSITION) candidates.set(`${key} ${Math.round(edge)}`, { x, run: run.slice(start, end), count, edge });
                // A sentence that goes on from one to the other shows where the first really ends
                const more = run.slice(start);
                if (end < run.length && !candidates.has(`${key} more`) && more.every(isText)) candidates.set(`${key} more`, { x, run: more, count: count - 0.5, isOpen: true });
            };
            for (const line of lines) {
                if (line.words.some((word, i) => (word.x0 < x + 4 && word.x1 > x - 4) || (i > 0 && word.x0 > x && line.words[i - 1].x1 < x && this.isRunOn(line, i)))) {
                    consider();
                    run = [];
                } else {
                    run.push(line);
                }
            }
            consider();
        }
        let split = null;
        const splitAt = (run, x) => {
            const side = isSide => run.map(line => {
                const words = line.words.filter(isSide);
                return words.length === 0 ? null : isText(line) ? this.partOf(line, words) : line;
            }).filter(Boolean).sort((a, b) => a.y - b.y);
            const sides = [side(word => word.x0 < x), side(word => word.x0 >= x)];
            const areas = sides.map(half => {
                const text = half.filter(isText);
                this.takeInHanging(text);
                const right = most(text.map(line => line.x1));
                return { ...area, middle: null, left: least(text.map(line => line.x0)), right, justified: area.justified || this.isJustifiedAt(right, text) };
            });
            return { run, sides, areas };
        };
        const sorted = [...candidates.values()].sort((a, b) => b.count - a.count);
        for (const { x, run: all, isOpen } of [...sorted.filter(own => !own.isOpen).slice(0, 12), ...sorted.filter(own => own.isOpen).slice(0, 12)]) {
            const areSet = ({ sides, areas }) => {
                const text = sides.map(half => half.filter(isText));
                return text.every(half => half.length > 0) && (isOpen ? this.runsOver(text, areas, page) : this.areColumns(text, areas, area, page, depth));
            };
            const heading = this.pageHeading(all, x, area);
            const found = [all.slice(heading), ...(heading > 0 ? [all] : [])].map(own => splitAt(own, x)).find(areSet);
            if (!found) continue;
            const { run } = found;
            const rows = this.rowsAcross(lines, run, x, page);
            if (rows) {
                if (depth === 0 && rows.to === lines.length) this.rowsOver = { page: page.number, of: area, table: rows.table, x, lines: lines.slice(rows.from) };
                const [before, after] = [lines.slice(0, rows.from), lines.slice(rows.to)];
                return [
                    ...(before.length > 0 ? this.splitColumns(before, area, page, depth) : []),
                    { lines: [objectOf(rows.table, area.size, { table: rows.table })], area, columns: null },
                    ...(after.length > 0 ? this.splitColumns(after, area, page, depth) : [])
                ];
            }
            split = found;
            // Both sides can end and start again further down: columns of their own, or signatures
            const end = this.columnsEnd(run, x);
            if (end > 0) {
                const below = splitAt(run.slice(end), x);
                const isProse = below.sides.every((half, i) => median(half.map(line => line.words.length)) >= 3 && this.wrapsOf(half, below.areas[i].right, below.areas[i].right).wraps > 0);
                // (Text on both sides with nothing between can have paragraphs that begin level by chance)
                const isHeaded = run[end].words.every(word => word.x1 <= x);
                if (!isProse || (isHeaded && this.splitsAgain(below.run, area, page, depth))) split = splitAt(run.slice(0, end), x);
            }
            break;
        }
        if (!split) return whole;

        const start = lines.indexOf(split.run[0]);
        const edge = split.areas[1].left;
        const above = this.touchingLines(lines.slice(0, start).reverse(), split.areas[0], edge).reverse();
        const below = this.touchingLines(lines.slice(start + split.run.length), split.areas[0], edge);
        if (above.length + below.length > 0) split = splitAt([...above, ...split.run, ...below], edge - 1);
        const { run, sides, areas } = split;
        if (depth === 0) this.addFinding('pdfColumns', sides[1].find(isText).text, page.number);
        const before = lines.slice(0, start - above.length);
        const after = lines.slice(start - above.length + run.length);
        const columns = { top: least(run.map(line => line.y - line.size)), bottom: most(run.filter(isText).map(line => line.y)) };
        const regions = sides.map((half, i) => this.splitColumns(half, areas[i], page, depth + 1));
        for (const own of regions) {
            // A side that is itself all columns: they stand side by side with the other
            const isRow = own.every(region => region.columns && region.columns === own[0].columns);
            for (const region of own) if (isRow || !region.columns) region.columns = columns;
        }
        return [
            ...(before.length > 0 ? this.splitColumns(before, area, page, depth) : []),
            ...regions.flat(),
            ...(after.length > 0 ? this.splitColumns(after, area, page, depth) : [])
        ];
    }

    /**
     * How many lines at the top of a page's columns are the page's own, though the strip between two
     * columns runs clear of them: well above all of the text, a title in the middle of the page, where it
     * stands over the second one of three, or texts at the two edges, a reference beside a name
     * @param {number} edge - Where the text right of the strip starts
     */
    pageHeading(run, edge, area) {
        const isBold = line => line.words.every(word => word.chars.every(char => char.bold));
        const hasBoth = line => line.words.some(word => word.x0 >= edge) && line.words.some(word => word.x0 < edge);
        let areTitles = true;
        let found = 0;
        for (let i = 0; i < Math.min(4, run.length - 1) && !run[i].table && !run[i].picture; i++) {
            const [line, next] = [run[i], run[i + 1]];
            const isTitle = Math.abs(line.x0 + line.x1 - area.left - area.right) <= 4 && line.x1 - line.x0 < (area.right - area.left) * 0.5;
            areTitles = areTitles && isTitle && (line.size > next.size + 0.5 || (isBold(line) && !isBold(next)) || !hasBoth(next));
            // Right over the text it is one if both columns start under it on one line, a heading of the second
            // isn't: its own column's text would start lower than the others'
            const isOver = areTitles && hasBoth(next);
            if (next.y - line.y < Math.max(line.size, next.size) * (isOver ? 1.1 : 2.5)) continue;
            const last = line.words.findIndex(word => word.x0 >= edge);
            const isAtEdges = last > 0 && line.x0 - area.left <= SAME_POSITION && area.right - line.x1 <= SAME_POSITION &&
                line.words[last].gap > (area.right - area.left) * 0.3 && !line.words.some((word, k) => k > 0 && k !== last && word.gap > line.size * 2);
            if (isTitle || isAtEdges) found = i + 1;
        }
        return found;
    }

    /**
     * The two halves of a sheet on which two pages are printed side by side: nothing crosses its
     * middle, and on both sides of it the text has the same margins, moved by half a sheet. Labels
     * beside values, signatures and the columns of a table end anywhere.
     * @returns {?Array<{lines: Array<Object>, area: Object}>} The left one first, or null
     */
    sheetHalves(lines, area, page) {
        const middle = page.width / 2;
        if (page.width < page.height * 1.2) return null;
        const boxes = lines.flatMap(line => (line.table || line.picture ? [line] : line.words));
        const strip = Math.max(middle - most(boxes.filter(({ x0, x1 }) => x0 + x1 < page.width).map(({ x1 }) => x1)), 0) +
            Math.max(least(boxes.filter(({ x0, x1 }) => x0 + x1 >= page.width).map(({ x0 }) => x0)) - middle, 0);
        if (strip < Math.max(area.size * 3, page.width * 0.05) || boxes.some(({ x0, x1 }) => x0 < middle && x1 > middle)) return null;
        const sides = [word => word.x1 <= middle, word => word.x0 >= middle].map(isOn => lines.map(line => {
            if (line.table || line.picture) return isOn(line) ? line : null;
            const words = line.words.filter(isOn);
            return words.length === 0 ? null : words.length === line.words.length ? line : this.partOf(line, words);
        }).filter(Boolean));
        const ends = sides.map((own, i) => ({ left: least(own.map(({ x0 }) => x0)) - middle * i, right: most(own.map(({ x1 }) => x1)) - middle * i }));
        const isNear = (a, b) => Math.abs(a - b) <= 6;
        // The last sheet's pages can be short
        const isLike = this.sheet && this.sheet.width === page.width && ends.every(end => isNear(end.left, this.sheet.left) && end.right <= this.sheet.right + 6);
        if (sides.some(own => own.length === 0)) return null;
        if (!isLike) {
            if (sides.some(own => own.length < 4) || !isNear(ends[0].left, ends[1].left) || !isNear(ends[0].right, ends[1].right)) return null;
            const wraps = sides.map((own, i) => this.wrapsOf(own, ends[i].right + middle * i, ends[i].right + middle * i).wraps);
            const text = sides.map(own => own.filter(line => !line.table && !line.picture));
            const level = text[0].filter(line => text[1].some(other => Math.abs(other.y - line.y) < 0.5)).length;
            if (wraps.some(count => count === 0) || (wraps.some(count => count < 3) && level > Math.min(...text.map(own => own.length)) * 0.8)) return null;
            // Claims beside the answers to them can be as wide as each other, too
            if (levelRows(textSpans(lines.filter(line => !line.table && !line.picture), { x0: -Infinity, x1: Infinity, y0: -Infinity, y1: Infinity }, page.lines), middle)) return null;
            this.sheet = { width: page.width, left: Math.min(ends[0].left, ends[1].left), right: Math.max(ends[0].right, ends[1].right) };
        }
        const { left, right } = this.sheet;
        return sides.map((own, i) => ({ lines: own, area: { ...area, middle: null, left: left + middle * i, right: right + middle * i, justified: area.justified || this.isJustifiedAt(right + middle * i, own.filter(line => !line.table && !line.picture)) } }));
    }

    /**
     * The table that texts on both sides of a strip are, if they stand in rows (see levelRows), with
     * its letters in its cells
     * @param {Array<Object>} run - The lines found to stand on both sides of the strip at `x`
     * @returns {?{table: Object, from: number, to: number}} The lines it takes the place of, or null
     */
    rowsAcross(lines, run, x, page) {
        // The strip can be a little narrower beside the lines around the run
        const words = run.flatMap(line => (line.table || line.picture ? [] : line.words));
        let [start, end] = [most(words.filter(word => word.x1 <= x).map(word => word.x1)), least(words.filter(word => word.x0 >= x).map(word => word.x0))];
        const isClear = line => {
            if (!line || line.table || line.picture) return false;
            const [left, right] = [line.words.filter(word => word.x0 < end - 1), line.words.filter(word => word.x0 >= end - 1)];
            const reach = Math.max(start, ...left.map(word => word.x1));
            if (left.length > 0 && right.length > 0 ? right[0].x0 - reach < line.size * 0.6 : reach > end) return false;
            [start, end] = [reach, Math.min(end, ...right.map(word => word.x0))];
            return true;
        };
        let [from, to] = [lines.indexOf(run[0]), lines.indexOf(run[run.length - 1]) + 1];
        while (isClear(lines[from - 1])) from--;
        while (isClear(lines[to])) to++;
        x = (start + end) / 2;
        while (from < to && !(lines[from].x0 < x && lines[from].x1 > x)) from++;
        const own = lines.slice(from, to);
        if (own.length < 3 || own.some(line => line.table || line.picture)) return null;
        const box = { x0: -Infinity, x1: Infinity, y0: -Infinity, y1: Infinity };
        const spans = textSpans(own, box, page.lines);
        const across = this.linesAcross(own, page);
        const found = levelRows(spans, x, across.length > 1 && across.some(({ at }) => at > own[0].y && at < own[own.length - 1].y));
        if (!found) return null;
        const taken = own.slice(0, found.end);
        const table = this.tableOfRows(found.rows, x, taken, across);
        return table && { table, from, to: from + taken.length };
    }

    /** The lines drawn across all of some lines of text */
    linesAcross(lines, page) {
        const [left, right] = [least(lines.map(line => line.x0)), most(lines.map(line => line.x1))];
        return this.strokesOf(page).filter(stroke => !stroke.isCurve && stroke.from < left + 3 && stroke.to > right - 3 &&
            stroke.at > lines[0].y - lines[0].size * 2 && stroke.at < lines[lines.length - 1].y + lines[0].size * 1.5);
    }

    /** The table some rows of text make (see proseTable), filled with their letters, or null where one has no place in it */
    tableOfRows(rows, x, lines, across) {
        const table = proseTable(rows, x, across.map(stroke => ({ ...stroke, horizontal: true, parts: stroke.rules })));
        const letters = lines.flatMap(line => line.words.flatMap(word => word.chars));
        if (fillTables([table], writtenPieces(letters)).size < letters.length) return null;
        for (const stroke of across) if (stroke.rules.some(rule => table.rules.has(rule))) for (const rule of stroke.rules) rule.used = true;
        return table;
    }

    /**
     * Some lines with a table in the place of those the drawing order shows to be its rows (see gridOfRows),
     * where the lines alone don't show it: read across, or column by column, its cells' texts would mix
     */
    withDrawnRows(all, grid, area, page) {
        const { ys, chars, column } = grid;
        // (One row alone is the end of the text in columns that the page before had)
        if (!column && grid.rows.length === 1 && this.columns && this.columns.page === page.number - 1 && this.columns.of === area) return all;
        const lines = all.filter(line => line.column === column);
        const own = lines.filter(line => line.words.some(word => word.chars.some(char => chars.has(char))));
        const letters = own.flatMap(line => line.words.flatMap(word => word.chars));
        const isLevel = line => line.y > ys[0] && line.y - line.size * 0.7 < ys[ys.length - 1];
        if (own.length < 2 || letters.some(char => char.show !== undefined && !chars.has(char)) || lines.some(line => isLevel(line) && !own.includes(line))) return all;
        // (The rows of the page before can go on here. A table that has only some of the rows leaves the others mixed)
        const isWhole = ({ table }) => table && hasRowsOf(table, grid);
        const before = this.rowsOver;
        const isGoingOn = before && before.page === page.number - 1 && before.of === area && this.quietly(() => this.restOfRows(lines, before, page)) !== null;
        const isShown = isGoingOn || this.quietly(() => this.splitColumns(lines, area, page)
            .flatMap(region => (region.columns ? [region] : this.withOpenTables(region, page))).some(region => region.lines.some(isWhole)));
        if (isShown) return all;
        if (grid.isLabelled) {
            const text = lines.filter(line => !line.table && !line.picture);
            const found = this.raiseLabels(this.joinLabels(text), this.isCutAtEnd(this.lastPage)).map(line => line.text).join('').replace(/[^\p{L}\p{N}]/gu, '');
            if (textsOfGrid(grid).every(own => found.includes(own))) return all;
        }
        const strokes = this.linesAcross(own, page).map(stroke => ({ ...stroke, horizontal: true, parts: stroke.rules }));
        const table = tableOfGrid(grid, strokes);
        if (fillTables([table], writtenPieces(letters)).size < letters.length) return all;
        for (const stroke of strokes) if (stroke.rules.some(rule => table.rules.has(rule))) for (const rule of stroke.rules) rule.used = true;
        return [...all.filter(line => !own.includes(line)), objectOf(table, area.size, { table, ...(column && { column }) })].sort((a, b) => a.y - b.y);
    }

    /** A region parted at the tables openTable finds in it, which take the place of their lines */
    withOpenTables(region, page) {
        const { lines, area } = region;
        const open = this.openTable(lines, page);
        if (!open) return [region];
        const [before, after] = [lines.slice(0, open.from), lines.slice(open.to)];
        return [
            ...(before.length > 0 ? [{ ...region, lines: before }] : []),
            { lines: [objectOf(open.table, area.size, { table: open.table })], area, columns: null },
            ...(after.length > 0 ? this.withOpenTables({ ...region, lines: after }, page) : [])
        ];
    }

    /**
     * The first table among some lines that nothing drawn shows and whose cells' texts would mix when
     * read line by line, see openRows
     * @returns {?{table: Object, from: number, to: number}} from and to: the lines it takes the place of
     */
    openTable(lines, page) {
        for (let start = 0; start < lines.length;) {
            const end = lines.findIndex((line, i) => i >= start && (line.table || line.picture));
            const text = lines.slice(start, end < 0 ? lines.length : end);
            const box = { x0: -Infinity, x1: Infinity, y0: -Infinity, y1: Infinity };
            const found = text.length > 3 ? openRows(textSpans(text, box, page.lines)) : null;
            if (found) {
                const own = text.slice(found.from, found.to);
                const table = this.tableOfRows(found.rows, found.x, own, this.linesAcross(own, page));
                if (table) return { table, from: start + found.from, to: start + found.to };
            }
            if (end < 0) break;
            start = end + 1;
        }
        return null;
    }

    /**
     * The lines over or under two columns that belong to them, though a wider paragraph in the first
     * leaves no strip: in several of them a word starts right at the second column's edge
     * @param {Array<Object>} lines - From the columns outwards
     * @param {{left: number}} first - The first column
     * @param {number} edge - Where the second one starts
     * @returns {Array<Object>} Those lines, with a word that runs into the next column's cut there
     */
    touchingLines(lines, { left }, edge) {
        const found = [];
        const last = [null, null];
        let [touching, count] = [0, 0];
        for (const line of lines) {
            if (line.table || line.picture) break;
            const words = line.words.flatMap(word => {
                // (Two texts drawn on their own, not a word that happens to have a letter there, as one drawn letter by letter can)
                const isByLetter = word.chars.length > 3 && word.chars.every((char, i) => i === 0 || char.show !== word.chars[i - 1].show);
                const at = isByLetter ? -1 : word.chars.findIndex((char, i) => i > 0 && char.show !== word.chars[i - 1].show && Math.abs(char.x0 - edge) <= 0.35 && word.chars[i - 1].x1 <= edge + 0.8);
                if (word.x0 > edge - 1 || word.x1 <= edge + 1 || at < 0) return [word];
                return [word.chars.slice(0, at), word.chars.slice(at)].map(chars => ({ ...word, chars, text: chars.map(char => char.text).join(''), x0: chars[0].x0, x1: most(chars.map(char => char.x1)) }));
            });
            const start = words.findIndex(word => word.x0 >= edge - 1);
            const sides = [start < 0 ? words : words.slice(0, start), start < 0 ? [] : words.slice(start)];
            const isNear = side => !last[side] || Math.abs(line.y - last[side].y) <= line.size * 2.6;
            if (sides[0].length > 0 && (sides[0][0].x0 < left - SAME_POSITION || sides[0][0].x0 > left + line.size * 4 || sides[0][sides[0].length - 1].x1 > edge + 0.8 || !isNear(0))) break;
            if (sides[1].length > 0 && ((sides[0].length > 0 && Math.abs(sides[1][0].x0 - edge) > 0.35) || !isNear(1))) break;
            // The two columns' lines can stand a few points apart
            const isBeside = (side, i) => side.length > 0 || (last[i] && Math.abs(last[i].y - line.y) < line.size * 0.9);
            if (sides.every(isBeside)) touching++;
            sides.forEach((side, i) => { if (side.length > 0) last[i] = line; });
            found.push({ ...line, words, sides });
            // Text of one column after them can be the rest of it, but only on a side already begun
            if (touching > 0) count = found.length;
        }
        // Where the strip stays clear, a heading or signatures ended the columns, not a wide paragraph
        const taken = found.slice(0, count);
        const isWide = taken.some(({ words }) => words.some(word => word.x0 < edge - 1 && word.x1 > edge - 10));
        // (Nor are boxes to tick beside questions a column of text)
        const isText = [0, 1].every(i => median(taken.map(({ sides }) => sides[i].length).filter(count => count > 0)) >= 3);
        return touching > 1 && isWide && isText ? taken.map(({ sides, ...line }) => line) : [];
    }

    /**
     * Where columns end though the strip between them runs on: both sides stop at about one height,
     * and further down start again on one line. Between them, a heading or a date of the whole page
     * can stand on the left. Gaps of columns that run on can be level by chance: then sentences go on
     * from the foot of the first to the top of the second, not from the gap, or both columns have as
     * much room elsewhere, above their headings, where the other one's text runs on, or a heading of
     * its own under it that is set like the other's.
     * @param {Array<Object>} run - Lines the strip at `x` runs clear of
     * @returns {number} The first line below them, or -1
     */
    columnsEnd(run, x) {
        const [left, right] = [line => line.words.some(word => word.x1 <= x), line => line.words.some(word => word.x0 >= x)].map(isOn => run.filter(isOn));
        const pitch = median(right.slice(1).map((line, i) => line.y - right[i].y));
        const textIn = isOn => line => line.words.filter(isOn).map(word => word.text).join(' ');
        const [leftOf, rightOf] = [textIn(word => word.x1 <= x), textIn(word => word.x0 >= x)];
        // Whether one text can follow another: 2 plainly, 1 a name can go on in the sentence, 0 it can't
        const follows = (before, after) => (/^["“”'‘(]?\p{Ll}/u.test(after) ? (SENTENCE_END.test(before) ? 0 : 2) : (SENTENCE_END.test(before) ? 2 : 1));
        const numberOf = text => Number((/^(\d{1,3})[.)]\s/.exec(text) || [])[1] || 0);
        const hasRoom = (own, other, room) => own.some((line, i) => i > 0 && line.y - own[i - 1].y > room * 0.85 &&
            other.some(({ y, size }) => y > own[i - 1].y + size * 0.5 && y < line.y - size * 0.5));
        const wordsOn = [line => line.words.filter(word => word.x1 <= x), line => line.words.filter(word => word.x0 >= x)];
        const widest = [left, right].map((lines, side) => {
            const texts = lines.map(wordsOn[side]);
            return { from: least(texts.map(([word]) => word.x0)), to: most(texts.map(words => words[words.length - 1].x1)) };
        });
        for (let i = 1; i < right.length; i++) {
            const [above, next] = [right[i - 1], right[i]];
            const { size } = next;
            const gap = next.y - above.y;
            if (gap < Math.max(size * 2.5, pitch * 1.8) || next.table || next.picture) continue;
            const at = left.findIndex(line => Math.abs(line.y - next.y) <= 3);
            if (at < 1) continue;
            const isApart = k => left[k].y - left[k - 1].y >= Math.max(size * 1.8, pitch * 1.3);
            const own = left.filter(line => line.y <= above.y + 3);
            const [from, to] = [least(own.map(line => line.x0)), most(own.map(line => line.words.filter(word => word.x1 <= x).pop().x1))];
            const isWhole = line => !line.table && !line.picture && (line.x1 - from < (to - from) * 0.85 || line.x1 > to + SAME_POSITION);
            // The first line of a paragraph that goes on
            if (!SENTENCE_END.test(leftOf(left[at - 1])) && left[at].y - left[at - 1].y < pitch * 1.15) continue;
            for (let k = Math.max(1, at - 3); k <= at; k++) {
                // (A line beside one of the second column's is the first one's)
                if (!isApart(k) || left[k].y <= above.y + 3 || !left.slice(k, at).every(isWhole) || Math.abs(left[k - 1].y - above.y) > size * 4) continue;
                if (k === at && Math.min(gap, left[k].y - left[k - 1].y) < Math.max(size * 3, pitch * 2.2)) continue;
                // (Nor is a heading of what follows much nearer to the text above)
                const inner = most(left.slice(k + 1, at + 1).map((line, n) => line.y - left[k + n].y));
                if (k < at && left[k].y - left[k - 1].y < inner * 0.7) continue;
                // A numbered heading or item doesn't stand under the second column if the next number is in it
                const number = Math.max(...left.slice(k, at + 1).map(line => numberOf(leftOf(line))));
                if (number > 0 && right.slice(0, i).some(line => numberOf(rightOf(line)) === number + 1)) continue;
                const [foot, top, end] = [leftOf(left[k - 1]), rightOf(right[0]), leftOf(left[left.length - 1])];
                const lead = follows(foot, top) + follows(end, rightOf(next)) - follows(foot, leftOf(left[k])) - follows(end, top);
                if (lead < 0) continue;
                // Nothing says that they run on where a sentence goes on at the top of the second, or where one
                // side has no more than short lines, as signatures and the rows of a table have, or both have
                // a few that end no sentence, as signatures with an address
                const below = [left.slice(k).map(wordsOn[0]), right.slice(i).map(wordsOn[1])];
                const areSigned = below.every(lines => lines.length <= 6 && !SENTENCE_END.test(lines[lines.length - 1].map(word => word.text).join(' ')));
                // (but the first one's last line does, if it is full and stops in a sentence the second goes on with)
                const runsOn = !SENTENCE_END.test(end) && follows(end, top) === 2 && most(below[0][below[0].length - 1].map(word => word.x1)) > widest[0].to - size;
                const isOpen = lead === 0 && (runsOn || (!areSigned && (foot === '' || follows(foot, top) <= follows(foot, leftOf(left[k]))) &&
                    below.every((lines, side) => lines.some(words => words[words.length - 1].x1 - widest[side].from > (widest[side].to - widest[side].from) * 0.75))));
                const others = [left.filter((line, n) => n < k || n >= at), right];
                if (isOpen && hasRoom(others[0], right, left[k].y - left[k - 1].y) && hasRoom(right, others[0], gap)) continue;
                const heads = [[left, k, wordsOn[0]], [right, i, wordsOn[1]]].map(([lines, n, wordsOf]) => {
                    const starts = lines.map(line => wordsOf(line)[0].x0);
                    const words = wordsOf(lines[n]);
                    const isShort = lines[n + 1] && words[words.length - 1].x1 < wordsOf(lines[n + 1]).pop().x1 - size && !SENTENCE_END.test(words[words.length - 1].text);
                    return isShort ? { size: words[0].chars[0].size, isBold: Boolean(words[0].chars[0].bold), indent: starts[n] - least(starts) } : null;
                });
                if (isOpen && Math.abs(left[k].y - next.y) < size * 2 && heads.every(Boolean) && Math.abs(heads[0].size - heads[1].size) < 0.3 && heads[0].isBold === heads[1].isBold &&
                    Math.abs(heads[0].indent - heads[1].indent) <= SAME_POSITION) continue;
                return Math.min(run.indexOf(left[k]), run.indexOf(next));
            }
        }
        return -1;
    }

    /**
     * How many of the lines below the place where both columns run still belong to one of them. All
     * stand on one side of the strip, and headings, items and tables there need not start at the
     * column's edge. But a list of sources or an address under the columns, of the page's whole width,
     * can have only short lines too: it begins after a gap, and no line from there on fills the column.
     * @param {Array<Object>} run - Lines the strip at `x` runs clear of
     * @param {number} from - The first of them below that place
     * @param {number} count - How many lines the shorter column has there
     */
    columnTail(run, from, x, count, area, page) {
        const sideOf = line => (line.x0 < x ? 0 : 1);
        const [left, right] = [0, 1].map(side => run.slice(0, from).filter(line => sideOf(line) === side || line.x1 > x === (side === 1)));
        const edges = [least(left.map(line => line.x0)), least(right.flatMap(line => line.words.filter(word => word.x0 >= x).slice(0, 1).map(word => word.x0)))];
        const ends = [most(left.flatMap(line => line.words.filter(word => word.x1 <= x).slice(-1).map(word => word.x1))), most(right.map(line => line.x1))];
        const last = [left, right].map(lines => lines[lines.length - 1]);
        const isObject = line => Boolean(line.table || line.picture);
        const tail = [];
        let further = -1; // The first line that starts further out than all beside the other column did
        for (const line of run.slice(from)) {
            const side = sideOf(line);
            // Where those were a list's, set in, the column's own edge shows only below them
            if (!isObject(line) && side === 0 && count >= 5 && line.x0 < edges[0] - 3 && line.x0 >= area.left - 3 && line.x1 <= Math.min(ends[0] + line.size * 2, edges[1] - line.size)) {
                edges[0] = line.x0;
                if (further < 0) further = tail.length;
            }
            const step = line.y - last[side].y;
            const isAtEdge = Math.abs(line.x0 - edges[side]) <= (isObject(line) ? 12 : SAME_POSITION);
            if (line.x0 < edges[side] - (isObject(line) ? 12 : 3) || (count < 5 && (isAtEdge ? line.y - run[from + tail.length - 1].y >= line.size * 3 : step >= line.size * 1.8))) break;
            tail.push({ line, isApart: !isObject(line) && step > line.size * 2, isFull: isObject(line) || line.x1 - edges[side] > (ends[side] - edges[side]) * 0.85 });
            last[side] = line;
        }
        // One that runs into the gutter is of the page's width, and so is all from the gap above it
        const wide = tail.findIndex(({ line }) => !isObject(line) && sideOf(line) === 0 && line.x1 > ends[0] + SAME_POSITION);
        const apart = wide < 0 ? -1 : tail.slice(0, wide + 1).map(({ isApart }) => isApart).lastIndexOf(true);
        if (apart >= 0) tail.splice(apart);
        // A column that goes on to the page's foot is one, unless wider text follows
        // (the text can end further up on a short last page, or on the only one)
        const isAtFoot = tail.length > 3 && apart < 0 && run.length === from + tail.length && tail[tail.length - 1].line.y > Math.max(area.bottom - area.size * 3, page.height * 0.8);
        if (isAtFoot) return tail.length;
        const lastFull = tail.map(({ isFull }) => isFull).lastIndexOf(true);
        const cut = tail.findIndex(({ isApart }, i) => i > lastFull && (isApart || i === further));
        return cut < 0 ? tail.length : cut;
    }

    /**
     * Whether the texts on both sides of a strip are columns: each fills its side, or breaks its lines
     * where the next word wouldn't have fitted there. Beside a text that clearly does, notes in the
     * margin are a column too, unless they stand level with its lines, as labels do with their text.
     */
    areColumns(sides, areas, area, page, depth) {
        if (this.areRows(sides, areas)) return false;
        if (this.runsOver(sides, areas, page)) return true;
        // (The gap before a side's first word is the strip. A justified line of few words is stretched evenly)
        const isStretched = (line, { left, right }) => {
            const gaps = line.words.slice(1).map(word => word.gap);
            return Math.abs(line.x0 - left) <= line.size * 4 && line.x1 >= right - 1.5 && least(gaps) >= most(gaps) * 0.8;
        };
        const hasGaps = (half, i) => half.filter(line => line.words.slice(LIST_MARKER.test(line.words[0].text) ? 2 : 1).some(word => word.gap > line.size * 2) && !isStretched(line, areas[i])).length > half.length * 0.3;
        const widths = areas.map(({ left, right }) => right - left);
        // (Rows of a table fill a side as well, but not with one text, and line by line, unless its cells hold several)
        const level = sides[0].filter(line => sides[1].some(({ y }) => Math.abs(y - line.y) <= 1)).length;
        const areLevel = sides.some(hasGaps) && level > most(sides.map(half => half.length)) * 0.8;
        const isFull = !areLevel && sides.every((half, i) => widths[i] > page.width * 0.15 && half.length >= 5 &&
            half.filter(line => line.x1 - line.x0 > widths[i] * 0.75 && line.words.length > 2).length > half.length * 0.5);
        if (isFull) return true;
        // Spaces of justified text can stand one under the other, too
        const fewest = Math.min(...sides.map(half => half.length));
        const gutter = areas[1].left - areas[0].right;
        if (gutter < sides[1][0].size * (fewest >= 6 ? 0.8 : 1.2)) return false;
        const bounds = [areas[1].left - Math.max(8, sides[1][0].size * 1.5), area.right];
        const wrapped = sides.map((half, i) => {
            const { wraps, close } = this.wrapsOf(half, areas[i].right, bounds[i]);
            const letters = sum(half.map(line => line.text.length)) / half.length;
            // At the column's edge, or in a long one also where its items and quotations start
            const isAt = start => half.filter(line => Math.abs(line.x0 - start) <= SAME_POSITION).length;
            const isLevel = half.filter(line => line.x0 - areas[i].left <= SAME_POSITION).length >= half.length * (half.length >= 6 ? 0.4 : 0.6) ||
                (half.length >= 12 && half.filter(line => isAt(line.x0) >= half.length * 0.2).length >= half.length * 0.7);
            const isProse = wraps >= 1 && wraps >= close * (wraps > 1 ? 0.3 : 0.5) && letters >= 18 && isLevel && widths[i] > page.width * 0.15 &&
                (median(half.map(line => line.words.length)) >= 3 || (wraps >= 8 && wraps >= close * 0.8)); // (a narrow column holds two)
            return { wraps, isProse };
        });
        if (sides.every((half, i) => (hasGaps(half, i) ? this.splitsAgain(half, areas[i], page, depth) : wrapped[i].isProse)) &&
            wrapped[0].wraps + wrapped[1].wraps >= 3) return true;
        const main = wrapped.findIndex(({ isProse, wraps }, i) => isProse && wraps >= 6 && widths[i] > page.width * 0.3 && !hasGaps(sides[i], i));
        if (main < 0) return false;
        const other = sides[1 - main];
        const beside = other.filter(line => sides[main].some(({ y }) => Math.abs(y - line.y) <= 1)).length;
        return other.length >= 2 && beside <= other.length * 0.4 && !hasGaps(other, 1 - main);
    }

    /**
     * Whether a sentence plainly goes on from the foot of one column to the top of the next, so that a few
     * lines show them: the first one's last line is full, the second begins further up in small letters
     * and breaks each line where the next word had no room, and their lines don't stand level.
     */
    runsOver([first, second], areas, page) {
        const [last, next] = [first[first.length - 1], second[0]];
        if (first.length < 3 || second.length < 2 || areas[1].left - areas[0].right < next.size * 1.2 || areas.some(({ left, right }) => right - left < page.width * 0.15)) return false;
        const { wraps, close } = this.wrapsOf(second, areas[1].right, areas[1].right);
        const level = second.filter(line => first.some(({ y }) => Math.abs(y - line.y) <= 1)).length;
        const areAtEdge = second.every(line => Math.abs(line.x0 - areas[1].left) <= SAME_POSITION);
        // (A label of several lines beside its value isn't made up of entries, nor is the value lower case)
        const hasEntries = first.some((line, i) => i > 0 && line.y - first[i - 1].y > line.size * 1.8 && /^["“'‘(]?[\p{Lu}\d]/u.test(line.text));
        return wraps > 0 && wraps === close && close === second.length - 1 && level <= second.length * 0.4 && areAtEdge && hasEntries && next.y < last.y - last.size * 1.5 &&
            last.words.length > 1 && last.x1 >= areas[0].right - 1.5 && !/[.:;!?,]["”)]*$/.test(last.text) && /^\p{Ll}/u.test(next.text) && next.words.length > 1;
    }

    /**
     * Whether the lines on both sides of a strip are rows of a list, such as courts with their case
     * numbers or names with what each is: they stand level one by one, and on one side at least each
     * starts anew, with a capital or a number, and doesn't end as a sentence does. In running text few
     * lines do. Text all in capitals doesn't show it: there the lines of the sides may not run on, breaking
     * where the next word had no room or ending at one edge. Numbers, dates and amounts are always rows.
     */
    areRows(halves, areas) {
        // (Totals under them, on one side only, are no rows to judge the others by)
        const isTotal = (line, other) => line.words.length > 1 && line.y > other[other.length - 1].y + line.size && /\d(?:\s*(?:TL|TRY|[₺$€]))?$/.test(line.text) && line.words.some(word => word.gap > line.size * 1.2);
        const sides = halves.map((half, i) => {
            let end = half.length;
            while (end > 3 && isTotal(half[end - 1], halves[1 - i])) end--;
            return half.slice(0, end);
        });
        const [first, second] = sides;
        const level = first.filter(line => second.some(({ y }) => Math.abs(y - line.y) <= 1)).length;
        // (A total under them can have no number, or a date none beside it)
        const isValue = ({ text }) => /\d/.test(text) && !/\p{L}{2}/u.test(text.replace(/(?<!\p{L})(?:TR|TL|TRY|USD|EUR)(?!\p{L})/gu, ''));
        if (level > 1 && sides.some((half, i) => half.filter(isValue).length >= half.length * 0.9 && level >= half.length * 0.9 && level >= sides[1 - i].length * 0.6)) return true;
        if (level < Math.max(first.length, second.length) * 0.9) return false;
        const isStart = ({ text }) => /^["“(]*(?:\p{Lu}|\d)/u.test(text) && !/[.;!?]["”)]*$/.test(text);
        const areStarts = half => half.filter(isStart).length >= half.length * 0.9;
        if (sides.some(half => areStarts(half) && half.some(({ text }) => /\p{Ll}{2}/u.test(text)))) return true;
        if (sides.some(half => half.some(({ text }) => /\p{Ll}{2}/u.test(text)))) return false;
        // How many of a side's lines run on: next to none in a list of names, where a short column can still
        // look as if the next name had no room
        const shareOf = (half, { right }) => {
            const { wraps, close } = this.wrapsOf(half, right, right);
            const isEdge = half.filter(line => line.x1 > right - 1.5).length > Math.max(2, half.length * 0.5);
            return median(half.map(({ words }) => words.length)) < 4 ? 0 : isEdge ? 1 : wraps / Math.max(1, close);
        };
        const shares = sides.map((half, i) => shareOf(half, areas[i]));
        return sides.some(areStarts) && Math.min(...shares) < 0.5 && Math.max(...shares) < 0.8;
    }

    /** Whether one side of a strip is columns itself, without reporting them */
    splitsAgain(half, area, page, depth) {
        return this.quietly(() => this.splitColumns(half, area, page, depth + 1)).length > 1;
    }

    /**
     * Give a list's item what is known of how the items of that list wrap. Another list starts with its
     * first mark, or with marks of another kind
     */
    startItem(line) {
        const [{ text }] = line.words;
        if (!LIST_MARKER.test(text)) return;
        const kind = text.replace(/\d+/g, '1').replace(/\p{Ll}+/gu, 'a').replace(/\p{Lu}+/gu, 'A');
        if (kind !== this.itemKind || /^\(?[1aAiI][.)]/.test(text)) this.wrappedItems = [];
        this.itemKind = kind;
        line.items = this.wrappedItems;
    }

    /** What a function finds out, without reporting or remembering anything */
    quietly(find) {
        const { findings, rowsOver, sheet } = this;
        this.findings = new Map();
        const found = find();
        Object.assign(this, { findings, rowsOver, sheet });
        return found;
    }

    // ---- Paragraphs ----------------------------------------------------------------------------

    /** Whether a sentence plainly goes on from one line to the next: it doesn't end, and small letters follow */
    goesOn(above, below) {
        if (TYPED_RULE.test(above.text) || (startsWithMarker(below) && below.words.length > 1)) return false;
        return (!this.isFinished(above, below) && /^["“”'‘(]?\p{Ll}/u.test(below.text)) || !this.lineBreak(above.words[above.words.length - 1], below.words[0], above).space;
    }

    /** Whether a line ends a sentence: "5." and "Av." don't before small letters, nor does "m." before a number */
    isFinished(line, below) {
        const { chars, text } = line.words[line.words.length - 1];
        // (The number of a note after the full stop is no word)
        const mark = chars.length - 1 - chars.findLastIndex(char => !(/\d/.test(char.text) && char.size < line.size * 0.85 && char.y < line.y - line.size * 0.1));
        const isTied = TIED_WORD.test(text) && !/[)]$/.test(text) && (/^["“”'‘(]?\p{Ll}/u.test(below.text) || (/\p{Ll}\.$/u.test(text) && /^\d/.test(below.text)));
        return SENTENCE_END.test(mark > 0 ? line.text.slice(0, -mark) : line.text) && !isTied && !ORDINAL_END.test(line.text);
    }

    /**
     * How much room a line would have needed to hold the next line's first word, or the first few
     * where they are tied together: by a non-breaking space, or as "5. maddesi" and "Av. Ad" are
     */
    neededRoom(last, line, withTied = false) {
        const own = (last.words && this.ownSpace(last)) || 0.25;
        const space = Math.min(last.usualGap || last.size * own, last.size * Math.max(own, 0.4));
        let end = 0;
        while (end + 1 < line.words.length && end < 4 && (line.words[end + 1].isTied || (withTied && TIED_WORD.test(line.words[end].text)))) end++;
        return space + line.words[end].x1 - line.words[0].x0;
    }

    /**
     * Find where the text of each line wraps: `right`. That is the area's edge, unless lines that
     * follow each other show one of their own, as a quotation set in on both sides does: `isInset`.
     * Also finds the lines that start level with others of another length, which aren't centered:
     * `isLevel`.
     */
    measureBlocks(lines, area) {
        for (const line of lines) Object.assign(line, { right: area.right, isInset: false, isFlushBlock: false });
        const inset = [];
        let block = null;
        lines.forEach((line, i) => {
            const below = lines[i + 1];
            const edge = this.edgeAt(line, below, area.left + area.right);
            if (!edge) return;
            const start = below ? below.x0 : line.x0;
            const isOwn = edge.from > area.right + SAME_POSITION || edge.to < area.right - 1.5;
            // Two lines in a narrow column that end at the very same place, with spaces too wide for their font, were stretched to it
            const isWide = line.words.slice(1).every(word => word.gap > this.naturalSpace(line) * 1.06);
            const isSame = block && i - block.last <= 3 && Math.abs(start - block.start) <= SAME_POSITION &&
                Math.max(edge.from, block.from) < Math.min(edge.to, block.to) + 1;
            if (isSame) {
                block.from = Math.max(edge.from, block.from);
                block.to = Math.min(edge.to, block.to);
                block.last = i;
                block.count++;
                block.isFlush ||= edge.isFlush || (isWide && block.isWide && Math.abs(edge.from - block.end) <= 0.2);
                Object.assign(block, { end: edge.from, isWide });
            } else if (isOwn) {
                block = { first: i, last: i, start, from: edge.from, to: edge.to, count: 1, isFlush: edge.isFlush, end: edge.from, isWide, isIndented: start > area.left + 8 && Math.abs(line.x0 - start) <= 1 };
                inset.push(block);
            } else {
                block = null;
            }
        });
        const width = area.right - area.left;
        // One line that stops early in a sentence is no proof: a poem, an address. A long one that starts
        // as far in as the next is: a short quotation.
        const isProven = ({ start, from, count, isFlush, isIndented }) => count >= (isFlush || (isIndented && from - start >= width * 0.6) ? 1 : from - start < width * 0.45 ? 3 : 2);
        for (const block of inset) {
            const { first, last, start, from, to, isFlush } = block;
            // It is one where it agrees with a block that starts there and has more lines
            const agrees = () => from - start >= width * 0.6 && inset.some(other => other !== block && isProven(other) && Math.abs(other.start - start) <= SAME_POSITION &&
                Math.max(other.from, from) < Math.min(other.to, to));
            // (nor is one stretched line of a sentence whose line before starts level with it and is longer)
            const above = lines[first - 1];
            if (isFlush && block.count === 1 && above && Math.abs(above.x0 - lines[first].x0) <= SAME_POSITION && above.x1 > from + SAME_POSITION && this.goesOn(above, lines[first])) continue;
            if (from - start < width * 0.3 || (from < area.right && to >= area.right - 1.5) || (!isProven(block) && !agrees())) continue;
            // As far from the right as from the left, if that agrees with the lines
            const mirrored = area.right - (start - area.left);
            const right = isFlush ? from : (mirrored >= from - 1 && mirrored < to ? mirrored : from + Math.min(4, (to - from) * 0.3));
            // Its other lines start there too and had no room for the next word
            const isWrapped = (above, below) => Math.abs(above.x0 - below.x0) <= SAME_POSITION && Math.max(above.x1, below.x1) <= right + SAME_POSITION &&
                below.y > above.y && below.y - above.y <= above.size * MAX_PITCH && above.x1 + this.neededRoom(above, below) >= right - 1.5;
            let [top, bottom] = [first, Math.min(last + 1, lines.length - 1)];
            if (right <= area.right) {
                while (top > 0 && isWrapped(lines[top - 1], lines[top])) top--;
                while (bottom + 1 < lines.length && isWrapped(lines[bottom], lines[bottom + 1])) bottom++;
            }
            // A line that runs past the area's edge says nothing about the one after the block
            const end = right > area.right ? last : bottom;
            for (let i = top; i <= end; i++) {
                const line = lines[i];
                // A heading in the middle, between two such texts, isn't part of them
                const isInText = [lines[i - 1], line].some((above, k) => above && lines[i + k] && this.goesOn(above, lines[i + k]));
                const isHeading = line.x0 > start + line.size * 2 && this.isCenteredIn(line, area) && !isInText;
                if (line.x1 <= right + SAME_POSITION && !isHeading) Object.assign(line, { right, isInset: true });
            }
        }
        lines.forEach((line, i) => {
            line.isFlushBlock = this.isStretched(line) && Math.abs(line.x1 - line.right) <= SAME_POSITION;
            line.isLevel = [lines[i - 1], lines[i + 1]].some(other => other && Math.abs(other.x0 - line.x0) <= 0.6 &&
                Math.abs(other.x1 - line.x1) > SAME_POSITION && Math.abs(other.y - line.y) < line.size * 4);
        });
    }

    /**
     * Take the dots of a contents list out of its lines: the page number after them follows a tab
     * with a leader, so it stays at the right edge whatever the width of the text
     */
    takeLeaders(lines, area) {
        // Dots drawn as a line between two texts
        for (const line of lines) {
            const dots = line.words.find((word, i) => i > 0 && i < line.words.length - 1 && word.chars.every(char => char.isBlank && /^[.]/.test(char.text)));
            if (!dots) continue;
            const next = line.words[line.words.indexOf(dots) + 1];
            Object.assign(next, { hasLeader: true, gap: line.size * 3 });
            const words = line.words.filter(word => word !== dots);
            Object.assign(line, { words, text: words.map(word => word.text).join(' '), hasLeader: true });
        }
        const isDot = char => Boolean(char) && /^[.…·‥]+$/.test(char.text);
        // Where the text after a line's last run of dots begins, among its letters
        const endOfDots = chars => {
            let at = chars.length;
            while (at > 3 && ![1, 2, 3, 4].every(back => isDot(chars[at - back]))) at--;
            return at > 3 ? at : -1;
        };
        // The same, with the first dots of a date to fill in, "../../20..", which belong to it
        const startOfValue = line => {
            const chars = line.words.flatMap(word => word.chars);
            const at = endOfDots(chars);
            const [, dots = ''] = /^\/(\.{2,4})\//.exec(chars.slice(at).map(char => char.text).join('')) || [];
            return at - dots.length;
        };
        const formOf = line => [LEADER_LINE, LEADER_VALUE, LEADER_TEXT].find(own => own.test(line.text));
        const isRow = (line, below) => {
            if (Math.abs(line.x1 - area.right) > SAME_POSITION * 1.5) return false;
            const form = formOf(line);
            if (!form || !/[\p{L}\d]/u.test(line.text.slice(0, line.text.search(form)))) return false;
            if (form === LEADER_LINE) return true;
            // In a sentence the dots stand for words left out, or to be filled in, often in more than one place
            if (/…|[.·‥]{3}/.test(line.text.slice(0, line.text.search(form))) || (below && /^[.…·‥_]{2,}/.test(below.text))) return false;
            const chars = line.words.flatMap(word => word.chars);
            const to = startOfValue(line);
            if (to < 1 || chars[to]?.text === '/' || !chars.slice(to).some(char => /[\p{L}\d]/u.test(char.text))) return false;
            let from = to;
            while (from > 0 && isDot(chars[from - 1])) from--;
            const isLong = chars[to - 1].x1 - chars[from].x0 > (area.right - area.left) * (form === LEADER_VALUE ? 0.1 : 0.25);
            return isLong && !(below && below.y - line.y < line.size * MAX_PITCH && this.goesOn(line, below));
        };
        const rows = lines.map((line, i) => isRow(line, lines[i + 1]));
        // Words close over other text can as well be a sentence that goes on there, unless another such line is beside theirs
        const isLeading = (line, i) => rows[i] && (formOf(line) !== LEADER_TEXT || rows[i - 1] || rows[i + 1] ||
            !lines[i + 1] || lines[i + 1].y - line.y > line.size * MAX_PITCH / 2);
        for (const line of lines.filter(isLeading)) {
            const chars = line.words.flatMap(word => word.chars);
            const from = startOfValue(line);
            if (from < 0 || from === chars.length) continue;
            let dots = from;
            // Not the point of "5." or "vb.", a word before them
            const starts = new Set(line.words.filter(word => /[\p{L}\d]/u.test(word.text)).map(word => word.chars[word.chars.length - 1]));
            while (isDot(chars[dots - 1]) && !(dots < from && starts.has(chars[dots - 1]))) dots--;
            const gone = new Set(chars.slice(dots, from));
            const value = new Set(chars.slice(from));
            const words = line.words.flatMap(word => [false, true].map(isValue => ({ ...word, chars: word.chars.filter(char => !gone.has(char) && value.has(char) === isValue) })))
                .filter(word => word.chars.length > 0);
            const first = words.find(word => value.has(word.chars[0]));
            Object.assign(first, { x0: first.chars[0].x0, gap: line.size * 3, spaces: 0, spacesWidth: 0, hasLeader: true });
            for (const word of words) {
                word.text = word.chars.map(char => char.text).join('');
                word.x1 = Math.max(...word.chars.map(char => char.x1));
            }
            Object.assign(line, { words, text: words.map(word => word.text).join(' '), hasLeader: true });
        }
    }

    /**
     * Part a bold label from its value where the label all but reaches the tab stop of the values around
     * it, or runs over it: there is no gap to show the tab, and the two can look like one word. The first
     * letter that isn't bold stands exactly at the stop.
     */
    partAtStops(lines) {
        const isBold = ({ bold }) => Boolean(bold);
        // The x where a line changes from bold to regular, once, and the gap there
        const changes = lines.map(line => {
            const chars = line.words.flatMap(word => word.chars);
            const at = chars.findIndex(char => !isBold(char));
            if (at < 1 || chars.slice(at).some(isBold) || Math.abs(chars[at].size - chars[at - 1].size) > 0.1) return null;
            return { char: chars[at], x: chars[at].x0, gap: chars[at].x0 - chars[at - 1].x1 };
        });
        lines.forEach((line, i) => {
            const own = changes[i];
            if (!own || own.gap > line.size * 0.55 || own.gap < -line.size * 0.8) return;
            const rows = lines.filter((other, k) => k !== i && Math.abs(k - i) <= 12 && changes[k] && changes[k].gap > line.size * 1.6 &&
                Math.abs(changes[k].x - own.x) <= 0.5 && Math.abs(other.x0 - line.x0) <= SAME_POSITION);
            if (rows.length < 2) return;
            own.char.atStop = true;
            line.words = line.words.flatMap(word => {
                const at = word.chars.indexOf(own.char);
                if (at < 1) return [word];
                const part = (chars, more) => ({ ...word, ...more, chars, text: chars.map(char => char.text).join(''), x0: chars[0].x0, x1: most(chars.map(char => char.x1)) });
                return [part(word.chars.slice(0, at), {}), part(word.chars.slice(at), { gap: Math.max(0, own.gap), spaces: 0, spacesWidth: 0 })];
            });
            line.text = line.words.map(word => word.text).join(' ');
        });
    }

    /**
     * Mark the gaps in lines that a tab made: much wider than a space, or a wide gap whose text lines
     * up with other lines' (the names after "DAVACI :" and "VEKİLİ :")
     */
    markTabs(lines, area) {
        this.markNumbers(lines);
        this.measureBlocks(lines, area);
        this.takeLeaders(lines, area);
        this.partAtStops(lines);
        const wide = [];
        lines.forEach((line, at) => {
            const gaps = line.words.slice(1).map(word => word.gap);
            // Without the gap after a list marker, which is often wider
            const between = startsWithMarker(line) ? gaps.slice(1) : gaps;
            const isAtEdge = Math.abs(line.x1 - line.right) <= SAME_POSITION;
            // (Beside a label, those of a justified text can all be that wide)
            const beside = [...between].sort((a, b) => a - b).slice(0, -1);
            const isEven = isAtEdge && !startsWithMarker(line) && beside.length > 2 && most(beside) <= least(beside) * 1.05;
            line.usualGap = median(between.filter(gap => gap < line.size * 1.2)) || (isEven ? median(beside) : line.size * 0.25);
            // A justified line of few words stretches its spaces, all alike. Between two words it does so
            // where the next word didn't fit, though the space between them was wide.
            const below = lines[at + 1];
            const isPair = between.length === 1 && (area.justified || line.isInset) && below && !line.hasLeader && line.words[line.words.length - 2].x0 - line.x0 < line.size * 4 + between[0] &&
                (this.goesOn(line, below) || below.words[0].x1 - below.words[0].x0 > (line.right - line.x0) * 0.4) &&
                line.x1 - between[0] + line.size * 0.25 + this.neededRoom({ size: line.size }, below, true) > line.right;
            // (Some programs stretch the space after a sentence more than the others)
            const isAfterSentence = i => /\p{Ll}[.!?]$/u.test(line.words[line.words.length - between.length - 1 + i].text) && between[i] < line.size * 1.3;
            const plain = between.filter((gap, i) => !isAfterSentence(i));
            const even = plain.length > 3 && area.justified ? plain : between;
            line.isStretched = isAtEdge && !line.hasLeader && ((between.length > 1 && least(between) > most(even) * 0.6) || Boolean(isPair));
            line.isFlush = area.justified && isAtEdge;
            // Ended by a line break, which stretches however few words there are over the whole width
            line.isForced = line.isStretched && between.length > 1 && least(between) > line.size * 1.6;
            // Names and headings spread evenly over the width have no spaces between them that could stretch
            const isSpread = this.drawsSpaces && line.words.every((word, i) => /^[\p{Lu}\d]/u.test(word.text) && (i === 0 || word.spaces === 0));
            if (line.isForced && isSpread) line.isForced = line.isStretched = false;
        });
        this.markForced(lines);
        lines.forEach(line => {
            const between = line.words.slice(startsWithMarker(line) ? 2 : 1);
            line.words.slice(1).forEach((word, i) => {
                const isInText = line.isStretched && !(i === 0 && between.length < line.words.length - 1);
                if (!isInText && word.gap > line.size * 0.55) wide.push(word.x0);
            });
        });
        const starts = [...lines.map(line => line.x0).filter(x => x > area.left + 4), ...wide];
        for (const line of lines) {
            line.words.forEach((word, i) => {
                // (Of a column, a line's first word can have been marked in the whole line)
                word.tab = false;
                const previous = i > 0 ? line.words[i - 1].text : '';
                const isAfterMarker = i === 1 && startsWithMarker(line);
                if (i === 0 || (line.isStretched && !isAfterMarker)) return;
                const isLinedUp = starts.filter(x => Math.abs(x - word.x0) <= 1).length > 1;
                const isAfterLabel = previous === ':' || previous.endsWith(':') || word.text.startsWith(':');
                // Typed spaces that fill the gap stay spaces, unless they put the text under other text
                const isTyped = word.spaces > 1 && word.spacesWidth > word.gap * 0.8 && (!isLinedUp || word.chars[0].ruled);
                // (The space after a number that only wrapped to the start of its line is stretched like the others)
                const isLikeOthers = isAfterMarker && line.isStretched && line.words.length > 3 && !isLinedUp && Math.abs(word.gap - median(line.words.slice(2).map(other => other.gap))) <= line.size * 0.03;
                word.tab = Boolean(word.hasLeader || word.chars[0].atStop) || (word.gap > Math.max(line.size * 1.6, line.usualGap * 2.5) && !isTyped && !isLikeOthers) ||
                    (word.gap > line.size * 0.55 && isLinedUp && (isAfterLabel || word.gap > line.usualGap * 1.8)) ||
                    (isAfterMarker && !isLikeOthers && word.gap > Math.max(line.size * 0.45, line.usualGap * 1.3)) ||
                    (Boolean(word.chars[0].startsColumn) && word.gap > line.size * (word.chars[0].startsColumn === 'labelled' ? 0.8 : 0.55) && isLinedUp);
            });
        }
        // Beside a label, the first line of a justified text in a column of its own is as wide as the lines under it
        lines.forEach((line, i) => {
            const below = lines[i + 1];
            const at = below && below.isInset ? line.words.findIndex(word => word.tab && Math.abs(word.x0 - below.x0) <= 1) : -1;
            if (at < 0 || Math.abs(line.x1 - below.right) > SAME_POSITION) return;
            const gaps = line.words.slice(at + 1).map(word => word.gap);
            const isFull = line.x1 - sum(gaps.map(gap => gap - line.size * 0.25)) + this.neededRoom({ size: line.size }, below, true) > below.right;
            if (gaps.length > 0 && isFull && least(gaps) > most(gaps) * 0.6) for (const word of line.words.slice(at + 1)) word.tab = false;
        });
        // Rows end with a value, set level with those of other rows near them
        const values = lines.map(line => {
            const at = line.words.findLastIndex(word => word.tab);
            return at > 0 && LAST_VALUE.test(line.words.slice(at).map(word => word.text).join(' ')) ? { x0: line.words[at].x0, x1: line.x1 } : null;
        });
        lines.forEach((line, i) => {
            const { chars } = line.words[line.words.length - 1];
            line.isRow = Boolean(chars[chars.length - 1].endsRow) || Boolean(values[i]) && values.some((other, k) => other && k !== i && Math.abs(k - i) <= 12 &&
                (Math.abs(other.x1 - values[i].x1) <= SAME_POSITION / 2 || Math.abs(other.x0 - values[i].x0) <= SAME_POSITION / 2));
        });
        // The last text of a row stands where another's does, after as many
        const tabsOf = line => line.words.filter(word => word.tab);
        lines.forEach((line, i) => {
            const own = tabsOf(line);
            line.isTabled = own.length > 1 && lines.some((other, k) => k !== i && Math.abs(k - i) <= 12 && tabsOf(other).length === own.length &&
                tabsOf(other).every((word, n) => Math.abs(word.x0 - own[n].x0) <= SAME_POSITION));
        });
        // or in the middle of its column, as signatures do under the parties' names
        const middlesOf = line => line.words.reduce((parts, word, i) => {
            if (i === 0 || word.tab) parts.push([word.x0, word.x1]);
            else parts[parts.length - 1][1] = word.x1;
            return parts;
        }, []).map(([from, to]) => (from + to) / 2);
        lines.forEach((line, i) => {
            const own = tabsOf(line).length > 1 ? middlesOf(line) : [];
            line.isCenteredRow = own.length > 2 && [lines[i - 1], lines[i + 1]].some(other => {
                const middles = other ? middlesOf(other) : [];
                return middles.length === own.length && middles.every((x, k) => Math.abs(x - own[k]) <= SAME_POSITION);
            });
        });
        // A line that starts where text after a tab near it does belongs to that column, wherever its middle is
        const columns = lines.flatMap((line, i) => line.words.filter(word => word.tab).map(({ x0 }) => ({ x0, i })));
        for (const [i, line] of lines.entries()) {
            // But one in the middle of the page, over or under another that is, stands there by chance
            const isInMiddle = this.isMiddle(line, area) && [lines[i - 1], lines[i + 1]].some(other => other && this.isMiddle(other, area) &&
                Math.abs(other.x0 - line.x0) > SAME_POSITION && !other.words.some(word => word.tab) && other.margin === line.margin);
            line.inColumn = !isInMiddle && columns.some(({ x0, i: at }) => Math.abs(x0 - line.x0) <= 1 && Math.abs(at - i) <= 12);
        }
        this.markItems(lines, area);
        this.markHanging(lines);
    }

    /**
     * Tell the lines that start with a list's number without a full stop, "1 Konut", from those that wrapped
     * before a number: `isNumbered`. The numbers count from 1 at one place, each before a capital, and as
     * there are only two, the text of the items hangs under itself.
     */
    markNumbers(lines) {
        const isCandidate = ({ words }) => words.length > 1 && /^[1-9]\d?$/.test(words[0].text) && /^["“(]?\p{Lu}/u.test(words[1].text) && !MONTH.test(words[1].text);
        const numbered = lines.map((line, i) => ({ line, i })).filter(({ line }) => isCandidate(line));
        for (const first of numbered.filter(({ line }) => line.words[0].text === '1')) {
            const run = [first];
            for (const own of numbered) {
                const { line } = run[run.length - 1];
                if (own.i > run[run.length - 1].i && Math.abs(own.line.x0 - line.x0) <= SAME_POSITION && Number(own.line.words[0].text) === Number(line.words[0].text) + 1) run.push(own);
            }
            const isHanging = ({ line, i }) => Boolean(lines[i + 1]) && lines[i + 1].x0 > line.x0 + SAME_POSITION && Math.abs(lines[i + 1].x0 - line.words[1].x0) <= SAME_POSITION * 1.5;
            if (run.length > 2 || (run.length === 2 && run.some(isHanging))) for (const { line } of run) line.isNumbered = true;
        }
    }

    /**
     * Two words at the two edges are such a line too, where they go on from a stretched line in the
     * middle of its sentence or stand among other lines ended so: `isForced`
     */
    markForced(lines) {
        const isPair = line => line.words.length === 2 && Math.abs(line.x1 - line.right) <= SAME_POSITION && !line.hasLeader && line.words[1].gap > line.size * 1.6 &&
            !/:$/.test(line.words[0].text) && !/^:|\d/.test(line.words[1].text) && !LIST_MARKER.test(line.words[0].text);
        const isNext = (line, other) => Boolean(other) && Math.abs(line.x0 - other.x0) <= SAME_POSITION && Math.abs(line.y - other.y) <= line.size * 2.2;
        const mark = (line, above, others) => {
            if (line.isForced || !isPair(line)) return;
            const isCarriedOn = isNext(line, above) && this.isStretched(above) && Math.abs(above.x1 - above.right) <= SAME_POSITION && this.goesOn(above, line);
            if (isCarriedOn || others.some(other => isNext(line, other) && other.isForced)) line.isForced = line.isStretched = true;
        };
        lines.forEach((line, i) => mark(line, lines[i - 1], [lines[i - 1]]));
        for (let i = lines.length - 2; i >= 0; i--) mark(lines[i], null, [lines[i + 1]]);
    }

    /** Whether a line is set in as the first lines of other paragraphs are, over one as far down as sentences go on */
    isIndentedAs(first, line, area) {
        return Boolean(first.isIndentedAlike) && [first.pitches || [], area.pitches || []].some(pitches => pitches.filter(pitch => Math.abs(pitch - (line.y - first.y)) <= 0.3).length > 1);
    }

    /** The first lines that are indented: the next line goes on further out */
    indentsOf(lines) {
        return lines.slice(0, -1).filter((line, i) => line.x0 - lines[i + 1].x0 > 8 && this.goesOn(line, lines[i + 1]));
    }

    /**
     * Tell the lines that start a list item, `isItem`, from those that wrapped before a number: "12.
     * Hukuk Dairesi", "5. maddesi". An item has a bullet, a tab after its number, or a number that
     * goes on from another item's. Also tells the lines that start where a paragraph's indented first
     * line does: `startsIn`, and `isIndentedAlike` where several do, here or on other pages. `isListed`: another item of the list
     * starts at the same place and isn't in the middle. `isEntry`: another item's text goes on further in, or
     * stops without a full stop before the next item, so a line further out isn't this one's unless
     * the list goes on right after it: `isFollowed`.
     */
    markItems(lines, area) {
        const marked = lines.filter(line => {
            const [first, second] = line.words;
            line.isItem = Boolean(second) && startsWithMarker(line) && !AMOUNT.test(first.text);
            line.hasTab = line.isItem && Boolean(second.tab);
            return line.isItem;
        });
        const going = lines.slice(0, -1).filter((line, i) => this.goesOn(line, lines[i + 1])).map(line => ({ x0: line.x0, further: line.x0 - lines[lines.indexOf(line) + 1].x0 }));
        const indents = this.indentsOf(lines).map(line => line.x0);
        for (const line of lines) {
            const countIn = places => places.filter(x => Math.abs(x - line.x0) <= 1).length;
            const count = countIn(indents);
            // (Where more lines go on level, as under the number of an item, one that does otherwise is an exception)
            const level = going.filter(({ x0, further }) => Math.abs(x0 - line.x0) <= 1 && Math.abs(further) <= 1).length;
            Object.assign(line, { startsIn: count > 0 && level <= count * 2, isIndentedAlike: count > 2 || countIn(area.indents || []) > 2 });
        }
        const orders = marked.map(line => markerOrder(line.words[0].text));
        marked.forEach((line, i) => {
            const { text } = line.words[0];
            // (Centered texts that start level are as wide as each other)
            const isAt = other => Math.abs(other.x0 - line.x0) <= SAME_POSITION;
            const isAlike = other => other !== line && isAt(other) && (!this.isMiddle(other, area) || Math.abs(other.x1 - line.x1) > SAME_POSITION * 2);
            if (BULLET.test(text)) line.isListed = marked.some(other => isAlike(other) && other.words[0].text === text);
            if (line.hasTab || BULLET.test(text)) return;
            const isOrdinal = /^\d+\.$/.test(text) && /^\p{Ll}/u.test(line.words[1].text);
            line.inSequence = !isOrdinal && (marked.some((other, k) => k < i && isAt(other) && isNextMarker(orders[k], orders[i])) ||
                marked.some((other, k) => k > i && isAt(other) && isNextMarker(orders[i], orders[k])));
            line.isFirst = Boolean(orders[i]) && !isOrdinal && orders[i].values.some(value => value === 1 || value === 0 || value === -1);
            line.isListed = line.inSequence && !this.isMiddle(line, area) || marked.some(isAlike);
        });
        // Whether the list's next item stands at most a few lines below, at the same place
        for (const [i, line] of marked.entries()) {
            line.isFollowed = marked.slice(i + 1).some((other, k) => Math.abs(other.x0 - line.x0) <= SAME_POSITION && lines.indexOf(other) - lines.indexOf(line) <= 4 &&
                (isNextMarker(orders[i], orders[i + 1 + k]) || (BULLET.test(line.words[0].text) && other.words[0].text === line.words[0].text)));
        }
        // Where such an item goes on further out, those at the end of a page or of the list do as well
        const goingOut = marked.filter(line => {
            const below = lines[lines.indexOf(line) + 1];
            return line.isFollowed && !below.isItem && below.x0 < line.x0 - SAME_POSITION && !SENTENCE_END.test(line.text) && line.x1 + this.neededRoom(line, below) >= line.right - 1.5;
        });
        for (const line of marked) {
            // Of a list whose items' lines all reach the edge before they go on, one that stops short has ended
            const going = marked.filter(other => {
                const below = lines[lines.indexOf(other) + 1];
                return Math.abs(other.x0 - line.x0) <= SAME_POSITION * 3 && below && !below.isItem && this.goesOn(other, below);
            });
            line.isWhole = going.length > 1 && SENTENCE_END.test(line.text) && line.right - line.x1 > line.size && going.every(other => Math.abs(other.x1 - other.right) <= SAME_POSITION);
            line.isFollowed ||= goingOut.some(other => Math.abs(other.x0 - line.x0) <= SAME_POSITION);
            line.isEntry = marked.some(other => {
                const below = lines[lines.indexOf(other) + 1];
                if (!below || Math.abs(other.x0 - line.x0) > SAME_POSITION) return false;
                return below.isItem ? Math.abs(below.x0 - line.x0) <= SAME_POSITION && !SENTENCE_END.test(other.text) : below.x0 > other.x0 + SAME_POSITION && this.goesOn(other, below);
            });
        }
    }

    /**
     * Find the texts whose first line starts further out than their second, without a marker, as the
     * entries of a bibliography do. One alone looks like a line over another text; `hangsAlike` where
     * several full lines go on, in the middle of a sentence, on a line set in as far. Where all paragraphs
     * that surely end, with a line that had ample room, have space after them, `pitchInside` is the
     * distance between the lines of one; `pitches` are all distances at which sentences go on.
     */
    markHanging(lines) {
        const isNear = (a, b) => Math.abs(a - b) <= 1;
        const pairs = lines.slice(0, -1).map((line, i) => [line, lines[i + 1]]).filter(([line, below]) => below.y > line.y && below.y - line.y < line.size * MAX_PITCH);
        const isFull = (line, below) => line.x1 + this.neededRoom(line, below) >= line.right - 1.5;
        const hanging = pairs.filter(([line, below]) => below.x0 - line.x0 > 8 && below.x0 - line.x0 < 100 && !startsWithMarker(line) && !startsWithMarker(below) &&
            !line.words.some(word => word.tab) && (!SENTENCE_END.test(line.text) || ORDINAL_END.test(line.text)) && isFull(line, below));
        for (const [line, below] of pairs) below.hangsAlike = hanging.filter(([first, next]) => isNear(first.x0, line.x0) && isNear(next.x0, below.x0)).length > 1;
        // (A list's items stand close where paragraphs don't, and so does what is signed at the right)
        const left = least(lines.map(({ x0 }) => x0));
        const isApart = ([line, below]) => startsWithMarker(below) || line.x0 > left + (line.right - left) * 0.5;
        const ends = pairs.filter(([line, below]) => !isApart([line, below]) && Math.abs(line.size - below.size) <= 0.6 && !line.words.some(word => word.tab) && line.x1 + this.neededRoom(line, below) < line.right - line.size * 2);
        const going = pairs.filter(([line, below]) => this.goesOn(line, below) && isFull(line, below)).map(([line, below]) => ({ size: line.size, pitch: below.y - line.y }));
        const wrapped = going.map(({ pitch }) => pitch);
        const isSpaced = ([line, below]) => below.y - line.y > median(wrapped) + 1.2;
        // (Rows of one line, as in the head of a petition, stand as close as lines: the last lines of longer texts tell)
        const lasts = new Set(pairs.filter(([line, below]) => this.goesOn(line, below)).map(([, below]) => below));
        const told = ends.filter(([line]) => lasts.has(line));
        const isSpacedApart = wrapped.length > 0 && pairs.filter(isSpaced).length > 1 && (told.length > 2 ? told : ends).every(isSpaced);
        for (const line of lines) {
            const own = going.filter(({ size }) => Math.abs(size - line.size) <= 0.6).map(({ pitch }) => pitch);
            // (A size of which nothing shows it is set as the others are)
            line.pitchInside = !isSpacedApart ? null : own.length > 0 ? median(own) : median(going.map(({ size, pitch }) => pitch / size)) * line.size;
            line.pitches = own;
        }
    }

    /**
     * Gather lines into paragraphs
     * @returns {Array<Object>} Parsed paragraphs, with their lines, area, top and bottom
     */
    paragraphs(lines, area, page) {
        const groups = [];
        lines.forEach((line, i) => {
            const group = groups[groups.length - 1];
            if (group && this.continues(group, line, area, { ahead: lines[i + 1] })) {
                group.push(line);
                if (group.length === 2 && LIST_MARKER.test(group[0].words[0].text)) group[0].items.push({ start: group[0].x0, wrap: line.x0 });
            } else {
                groups.push([line]);
                this.startItem(line);
            }
        });
        const paragraphs = this.mergeCentered(groups, area).map((group, i) => {
            const paragraph = this.paragraphOf(group.lines, group.area || area, page);
            paragraph.area = area;
            paragraph.sourceWidth = page.area.right - page.area.left; // See finishElement
            return paragraph;
        });
        // A paragraph of one line that starts where the longer ones' first lines do is indented like them,
        // unless it stands beside a block that starts there
        const usual = median(paragraphs.filter(({ lines, leftIndent, firstLineIndent }) => lines.length > 1 && !leftIndent && firstLineIndent > 0)
            .map(paragraph => paragraph.firstLineIndent));
        const isBlock = other => other && other.lines.length > 1 && Math.abs((other.leftIndent || 0) - usual) <= SAME_POSITION;
        paragraphs.forEach((paragraph, i) => {
            if (usual === 0 || paragraph.lines.length > 1 || !['left', 'justify'].includes(paragraph.alignment) || paragraph.firstLineIndent ||
                Math.abs((paragraph.leftIndent || 0) - usual) > SAME_POSITION || isBlock(paragraphs[i - 1]) || isBlock(paragraphs[i + 1])) return;
            paragraph.firstLineIndent = usual;
            paragraph.leftIndent = 0;
        });
        this.movePastBlocks(paragraphs, area);
        // Next to a right-aligned paragraph, lines that all end at the edge and start in places of their
        // own are right-aligned too, though the first starts further in, as an indented one would
        const isRight = other => other && other.alignment === 'right';
        paragraphs.forEach((paragraph, i) => {
            if (paragraph.alignment === 'left' && (isRight(paragraphs[i - 1]) || isRight(paragraphs[i + 1])) && this.endsAtRight(paragraph.lines, area)) {
                Object.assign(paragraph, { alignment: 'right', leftIndent: 0, firstLineIndent: 0 });
            }
        });
        return paragraphs;
    }

    /**
     * Lines under each other that start at one place in the right part, as a signature's do, where one ends
     * past the right edge: they move to the left together, as each would lose its place under the others alone
     */
    movePastBlocks(paragraphs, area) {
        const from = area.left + (area.right - area.left) * 0.3;
        const startOf = ({ lines: [line] }) => line.x0;
        const isLoose = ({ lines, alignment }) => (alignment === 'left' || alignment === 'right') && startOf({ lines }) > from &&
            lines.every(line => !line.isInset && !line.words.some(word => word.tab) && Math.abs(line.x0 - lines[0].x0) <= SAME_POSITION);
        for (let i = 0, end; i < paragraphs.length; i = end) {
            end = i + 1;
            if (!isLoose(paragraphs[i])) continue;
            while (end < paragraphs.length && isLoose(paragraphs[end]) && Math.abs(startOf(paragraphs[end]) - startOf(paragraphs[i])) <= SAME_POSITION) end++;
            const block = paragraphs.slice(i, end);
            const lines = block.flatMap(paragraph => paragraph.lines);
            const past = most(lines.map(line => line.x1)) - area.right;
            if (lines.length < 2 || past <= SAME_POSITION) continue;
            for (const paragraph of block) Object.assign(paragraph, { alignment: 'left', leftIndent: Math.max(0, Math.floor(startOf(paragraphs[i]) - area.left - past)), firstLineIndent: 0 });
        }
    }

    /** Whether several lines, none of them stretched, end at the right edge and start in different places away from the left one */
    endsAtRight(lines, area) {
        return lines.length > 1 && lines.every((line, i) => !line.isInset && !line.inColumn && !line.words.some(word => word.tab) &&
            Math.abs(line.x1 - area.right) <= SAME_POSITION && line.x0 > area.left + SAME_POSITION && !this.isStretched(line) &&
            (i === 0 || Math.abs(line.x0 - lines[i - 1].x0) > SAME_POSITION));
    }

    /**
     * Give a block of short lines centered on each other, away from the middle of the page (a
     * signature block), the area they are centered in
     */
    mergeCentered(groups, area) {
        const middleOf = line => (line.x0 + line.x1) / 2;
        const middle = (area.left + area.right) / 2;
        return groups.map((group, i) => {
            const result = { lines: group };
            if (group.length > 1) {
                const block = this.centeredBlock(group, area);
                if (block) result.area = { ...area, block };
                return result;
            }
            const line = group[0];
            const center = middleOf(line);
            if (Math.abs(center - middle) <= 4 || line.x1 - line.x0 > (area.right - area.left) * 0.6 || line.x0 < area.left + 20 ||
                line.words.some(word => word.tab)) return result;
            // The short lines above and below with the same middle; some start further in than others
            const block = [line];
            for (const step of [-1, 1]) {
                for (let k = i + step, from = line; groups[k] && groups[k].length === 1; k += step) {
                    const next = groups[k][0];
                    if (Math.abs(middleOf(next) - center) > SAME_POSITION || Math.abs(next.y - from.y) > line.size * 4) break;
                    block.push(next);
                    from = next;
                }
            }
            const isCentered = most(block.map(other => other.x0)) - least(block.map(other => other.x0)) > 1.5;
            if (isCentered) {
                const reach = Math.min(center - area.left, area.right - center);
                result.area = { ...area, block: { left: center - reach, right: center + reach } };
            }
            return result;
        });
    }

    /**
     * The edges short lines are centered between, away from the middle of the page, where one of
     * them reaches the area's edge and so shows how wide they can be. Lines after the first two
     * count as far as they have the same middle.
     * @returns {{left: number, right: number}|null}
     */
    centeredBlock(lines, area) {
        const middleOf = line => (line.x0 + line.x1) / 2;
        const center = middleOf(lines[0]);
        const isPart = line => Math.abs(middleOf(line) - center) <= 1 && !line.isInset && !line.inColumn && !this.isStretched(line) &&
            line.x0 > area.left + 20 && line.x1 - line.x0 < (area.right - area.left) * 0.6 && !line.words.some(word => word.tab);
        if (!lines.slice(0, 2).every(isPart) || this.isMiddle(lines[0], area)) return null;
        const block = lines.filter(isPart);
        const reach = Math.min(center - area.left, area.right - center);
        const starts = block.map(line => line.x0);
        if (Math.max(...starts) - Math.min(...starts) <= SAME_POSITION || !block.some(line => (line.x1 - line.x0) / 2 >= reach - SAME_POSITION)) return null;
        return { left: center - reach, right: center + reach };
    }

    /**
     * Whether a line carries on the paragraph above it. A line that could have held the next word
     * was ended on purpose, so the next one starts a paragraph.
     * @param {Array<Object>} group - The paragraph's lines so far
     * @param {Object} line - The next line
     * @param {Object} area - The text area
     * @param {Object} [options]
     * @param {Object} [options.ahead] - The line after it, if there is one
     * @param {boolean} [options.acrossPages] - The line starts another page, so the distance says nothing
     */
    continues(group, line, area, { ahead = null, acrossPages = false } = {}) {
        const last = group[group.length - 1];
        const first = group[0];
        if (line.startsNote || last.margin !== line.margin || TYPED_RULE.test(last.text) || TYPED_RULE.test(line.text)) return false;
        // Known from the label beside it, see raiseLabels
        if (line.isWrapped) return true;
        // The last line of a page shows no edge of its own, but the paragraph's next one may
        const isSameBlock = acrossPages && line.isInset && !last.isInset && Math.abs(line.x0 - last.x0) <= SAME_POSITION;
        const { right = area.right } = isSameBlock ? line : last;
        const goesOn = this.goesOn(last, line);
        // A blank drawn at the end of a line is filled in there, unless the sentence goes on after it
        if (!goesOn && last.words[last.words.length - 1].chars.some(char => char.isBlank)) return false;
        // A word split by a hyphen goes on, however short the line is
        // (nor does its amount end before the currency, whose sign no sentence starts with)
        const isSplit = this.isSplitWord(last.words[last.words.length - 1].text, line.words[0].text) ||
            (/^[₺€$]$/.test(line.words[0].text) && AMOUNT_END.test(last.text) && line.words.length > 1 && /^\p{Ll}/u.test(line.words[1].text));
        if (area.isApart && !isSplit && !/^\p{Ll}/u.test(line.text)) return false;
        if (!goesOn && !isSplit && this.endsWithoutSpace(last)) return false;
        // The lines of a stamp in a header, "Tarih: …" under a name
        if (area.isRunning && !goesOn && !isSplit && LINE_LABEL.test(line.text)) return false;
        // Would the next word have fit?
        const needed = this.neededRoom(last, line);
        // (Where only uneven lines show the edge, it can be nearer: enough for a sentence that goes on, or for a
        // line no further down than those of a paragraph are, or one that starts further out than paragraphs do)
        const isClose = line.y > last.y && (last.pitchInside ? line.y - last.y <= last.pitchInside + 0.7 : Boolean(first.startsIn) && !line.startsIn && !line.isItem && line.x0 < first.x0 - SAME_POSITION);
        const isRagged = Boolean(area.ragged) && area.ragged.right === right && area.ragged.left === area.left && (goesOn || isClose);
        // (Paragraphs have space between them, and here is none)
        const isInside = Boolean(last.pitchInside) && line.y > last.y && line.y - last.y <= last.pitchInside + 0.7;
        // (A line that stops a little short in the middle of a sentence, as close to the next, was broken there)
        // (or where only tables show the edge, which can stand out past the text)
        const isBroken = goesOn && (isInside || (area.isSure === false && !acrossPages)) && Math.abs(last.x0 - line.x0) <= 0.6 && last.x1 - last.x0 > (right - area.left) * 0.6;
        const edge = (isRagged ? area.ragged.from : right) - (isBroken ? last.size * 1.5 : 1.5);
        // (A cell can have less room than its lines show, see tableOf)
        const isFull = (goesOn && last.x1 + needed >= last.reach) || last.x1 + needed >= edge ||
            (!SENTENCE_END.test(last.text) && last.x1 + this.neededRoom(last, line, true) >= edge);
        // A few words of another size can fill a line of their own
        const isAlike = Math.max(last.size, line.size) <= Math.min(last.size, line.size) * 1.6;
        if (Math.abs(last.size - line.size) > 1 && !((goesOn || isSplit) && isFull && isAlike)) return false;
        if (!acrossPages && !this.isNextLine(group, line, area, { ahead, isFull, goesOn: goesOn || isSplit })) return false;
        if (this.endsRow(last, line, first)) return false;
        // A date or a label with text beside it that goes on under itself starts an entry, whatever is over it
        const isEntry = Boolean(ahead) && ahead.y > line.y && ahead.x0 > line.x0 + SAME_POSITION && line.words.some(word => word.tab && Math.abs(word.x0 - ahead.x0) <= 0.6);
        if (isEntry && !goesOn && !isSplit && !last.words.some(word => word.tab) && Math.abs(last.x0 - ahead.x0) > SAME_POSITION) return false;

        const block = this.centeredBlock([last, line, ...(ahead ? [ahead] : [])], area);
        if (block && !isSplit) return last.x1 - last.x0 + needed >= block.right - block.left - 1.5;
        // Short lines centered on each other away from the middle of the page, as over a signature
        const isShort = other => other.x0 > area.left + 20 && other.x1 - other.x0 < (area.right - area.left) * 0.6;
        if (!last.isInset && isShort(last) && isShort(line) && Math.abs(last.x0 - line.x0) > SAME_POSITION &&
            Math.abs(last.x0 + last.x1 - line.x0 - line.x1) <= SAME_POSITION && Math.abs(last.x1 - area.right) > SAME_POSITION) return false;
        if (!isSplit && !goesOn && this.isTitleOver(group, line, area)) return false;
        // A centered line has room on both sides, and a right-aligned one on its left
        const side = this.sharedSide(group, line, area, ahead);
        if (side && !isSplit) return needed >= last.x0 - area.left + (side === 'center' ? area.right - last.x1 : 0) - 3;
        if (side) return true;
        // Two lines set in that start in different places but have one middle, or end level, are a signature's, also
        // where the column they stand in is no wider than they are: "Av. …" / "(e-imzalıdır)"
        const isAsLong = Math.abs(last.x0 + last.x1 - line.x0 - line.x1) <= 1 || (Math.abs(last.x1 - line.x1) <= 0.6 && Math.abs(last.x1 - area.right) > SAME_POSITION);
        const isName = other => /^["“(]?\p{L}/u.test(other.text) && !SENTENCE_END.test(other.text) && other.words.length <= 5 && !startsWithMarker(other) && !other.words.some(word => word.tab);
        if (!isSplit && isAsLong && Math.abs(last.x0 - line.x0) > SAME_POSITION && Math.min(last.x1 - last.x0, line.x1 - line.x0) < (area.right - area.left) * 0.8 &&
            [last, line].every(isName) && /^(?:\(|\p{Lu})/u.test(line.text) && line.x0 > area.left + SAME_POSITION) return false;
        // A sentence going on under a tab's column, whose own width may end a little before the text's
        const column = last.words.findLast(word => word.tab);
        // (nor does a row's last cell, far to the right, go on back at the left in a new sentence)
        if (column && !goesOn && !isSplit && column.x0 > area.left + (area.right - area.left) * 0.6 && line.x0 < column.x0 - last.size * 4 && !this.isStretched(last) && /^["“(]?(?:\p{Lu}|[%\d])/u.test(line.text)) return false;
        const goesOnInColumn = Boolean(column) && Math.abs(column.x0 - line.x0) <= SAME_POSITION &&
            ((goesOn && last.x1 + needed >= right - (right - column.x0) * 0.15) || (line.isInset && !SENTENCE_END.test(last.text) && last.x1 + needed >= line.right - 1.5));
        if (!isSplit && !isFull && !goesOnInColumn) return false;
        // A heading in the middle that nearly fills the width, over a line at the margin (none ends with a comma)
        if (!isSplit && !goesOn && !/,$/.test(last.text) && line.x0 < last.x0 - 1 && (this.fillsMiddle(last, area) || (group.length === 1 && this.isMiddle(last, area) && this.isOneHeading(last, line) && (this.isUpper(last) || this.isUpper(line))))) return false;
        if (!isSplit && !goesOn && this.endsParagraph(group, line, area, ahead)) return false;
        if (this.startsItem(group, line)) return false;

        // Lines that start at one place in the right half are a signature's, a name and what the person is, though
        // the next word had no room; as lines of their own they look the same if they aren't
        if (!goesOn && !isSplit && !last.isInset && !first.inColumn && !this.isStretched(last) && /^\p{Lu}/u.test(line.text) && !last.words.some(word => word.tab) &&
            last.x0 > area.left + (area.right - area.left) * 0.55 && Math.abs(line.x0 - last.x0) <= SAME_POSITION) return false;
        if (group.length > 1) return Math.abs(line.x0 - group[1].x0) <= SAME_POSITION * 1.5;
        // A text further out than an item's marker isn't its own, unless paragraphs here start further in than they go on
        // (A line between an item that isn't finished and the next of the list is its own, "Teknoloji Transfer Ofisi /
        // Koordinatörlüğünü,")
        const isFurtherOut = first.isItem && line.x0 < first.x0 - SAME_POSITION;
        const isEnded = /[.!?…]["”’')\]]*$/.test(last.text) ? !ORDINAL_END.test(last.text) : first.isEntry && !first.isFollowed;
        // (A line stretched to the edge, or that ends right at it, isn't a paragraph's last)
        if (isFurtherOut && !isInside && !acrossPages && !goesOn && !isSplit && !first.startsIn && !(group.length === 1 && this.isIndentedAs(last, line, area)) && isEnded && !(last.isFlush && (this.isStretched(last) || Math.abs(last.x1 - area.right) <= 0.1))) return false;
        // Where paragraphs start further in than their other lines, a line that does so starts one, but in a
        // quotation, all of which stands there (nor does it under one just as far in, stretched to the edge)
        // (nor does an amount or a date for which a line that stops in the middle of a sentence had no room)
        const isNumberOf = /[\p{Ll},]$/u.test(last.text) && /^\d/.test(line.text) && !line.isItem;
        const isUnderFull = isNumberOf || this.isStretched(last) && last.right - last.x1 <= 1 && Math.abs(line.x0 - last.x0) <= 0.6;
        if (line.startsIn && !isUnderFull && !isInside && !goesOn && !isSplit && !(line.isInset && last.isInset && Math.abs(line.right - last.right) <= SAME_POSITION) && Math.abs(line.x0 - first.x0) <= SAME_POSITION) return false;
        if (line.x0 <= first.x0 + SAME_POSITION) {
            // Under an item that ends a sentence, where the others like it hang, this isn't its second line
            const items = LIST_MARKER.test(first.words[0].text) && !goesOn && !isSplit && this.isFinished(last, line) ? (first.items || []).filter(({ start }) => Math.abs(start - first.x0) <= SAME_POSITION) : [];
            if (items.some(({ start, wrap }) => wrap > start + SAME_POSITION) && !items.some(({ wrap }) => Math.abs(wrap - line.x0) <= SAME_POSITION)) return false;
            // Level, or the first line is indented; one at the right edge is a date or a name, unless it goes on
            const isAtRight = first.x0 > area.left + (area.right - area.left) * 0.3 && first.x0 - line.x0 > SAME_POSITION;
            return !isAtRight || goesOn || isSplit || (this.isStretched(first) && !first.inColumn);
        }
        return this.hangsUnder(first, line, ahead, goesOn || isSplit);
    }

    /**
     * Whether a line that starts further in than the first one of its paragraph hangs under it: under
     * text that follows a marker or a tab, or as the lines after it do
     */
    hangsUnder(first, line, ahead, goesOn) {
        const [marker, text] = first.words;
        const isMarked = Boolean(text) && startsWithMarker(first);
        if (first.words.some((word, i) => i > 0 && Math.abs(word.x0 - line.x0) <= SAME_POSITION * 1.5 && (word.tab || (i === 1 && isMarked) || (first.words[i - 1].text === ':' && first.words[i - 1].tab)))) return true;
        // A quotation, or centered text, under a full line has another edge or start
        if (line.isInset !== first.isInset || Math.abs((line.right || 0) - (first.right || 0)) > SAME_POSITION) return false;
        if (goesOn) return true;
        const hasNext = Boolean(ahead) && Math.abs(ahead.x0 - line.x0) <= SAME_POSITION && ahead.y - line.y < line.size * MAX_PITCH;
        // As other entries of the list do, or alone between two lines at the margin, where no heading or quotation is
        // (or as the page's last line, where the next word had no room)
        const isLast = !ahead && /[\p{L},]$/u.test(first.text) && first.x1 + this.neededRoom(first, line) >= (first.right || Infinity) - 1.5;
        const isBack = (isLast || (Boolean(ahead) && Math.abs(ahead.x0 - first.x0) <= 1 && ahead.y - line.y < line.size * MAX_PITCH)) && (!SENTENCE_END.test(first.text) || ORDINAL_END.test(first.text)) &&
            this.weightOf(first) !== 'bold' && !this.isUpper(first) && !/^["“”'‘(]/.test(line.text) && line.x0 - first.x0 < 100 &&
            (!first.pitchInside || line.y - first.y <= first.pitchInside + 1.5);
        // (The number after a comma is no item's: "Örnek Yayınları, / 6. Bası, 2016.")
        const isItem = startsWithMarker(line) && (line.inSequence || isMarked || !/,$/.test(first.text));
        if (!line.startsIn && !first.words.some(word => word.tab) && (line.hangsAlike || (isBack && !isItem))) return true;
        // A number wider than the indent: "MADDE 12 -" and a tab
        const isNumbered = first.words.slice(1, 5).some((word, i) => word.tab && word.x0 >= line.x0 - SAME_POSITION && /[\d.)–-]$/.test(first.words[i].text));
        return isNumbered || (hasNext && !SENTENCE_END.test(first.text));
    }

    /** Whether a line is as far below the last one of a paragraph as its lines are from each other */
    isNextLine(group, line, area, { ahead, isFull, goesOn }) {
        const last = group[group.length - 1];
        const pitch = line.y - last.y;
        if (pitch <= 0) return false;
        const size = Math.max(line.size, last.size);
        // A raised mark or a larger word pushes lines apart; else the least more is space between paragraphs
        // (one raised in the line above has its room over that one)
        const isUneven = [last, line].some(({ words, y, size: own }) => words.some(({ chars }) => chars.some(char => char.size > own * 1.05 || (char.size < own * 0.85 && !(y === last.y && char.y < y - own * 0.1)))));
        // (a line that starts under the text of an item, whose own had no more room, goes on with it)
        const first = group[0];
        const isUsual = (last.pitches || []).some(other => Math.abs(other - pitch) <= 0.7);
        const isUnderItem = isFull && (isUsual || !(last.pitches || []).length) && startsWithMarker(first) && first.words.length > 1 && !startsWithMarker(line) && first.words[1].x0 > first.x0 + SAME_POSITION && Math.abs(line.x0 - first.words[1].x0) <= 0.6;
        // (nor does the value beside a label, where its next line starts right under it)
        const isUnderValue = isFull && isUsual && group.length === 1 && !line.words.some(word => word.tab) && first.words.some(word => word.tab && Math.abs(word.x0 - line.x0) <= 0.6);
        // (and so does one back at the margin under a first line set in, as far below as other sentences go on: one
        // of them will do under a line stretched to the edge, which no paragraph ends with)
        // (or nearer to it than to what follows, where no sentence shows how far that is)
        const isNearer = !(last.pitches || []).length && !last.isItem && Boolean(ahead) && ahead.y - line.y > pitch + size * 0.4 && pitch <= size * 1.8 && this.weightOf(last) === this.weightOf(line) && this.isFinished(line, ahead);
        const isBack = isFull && group.length === 1 && !line.isItem && Math.abs(line.x0 - area.left) <= 0.6 && last.x0 > line.x0 + 8 &&
            (isNearer || (last.pitches || []).filter(other => Math.abs(other - pitch) <= 0.3).length > (last.right - last.x1 <= 0.5 && this.isStretched(last) ? 0 : 1));
        const isOpen = goesOn || isUnderItem || isUnderValue || isBack || (isFull && !this.isFinished(last, line));
        const largest = Math.max(line.size, ...line.words.flatMap(word => word.chars.map(char => char.size)));
        const slack = usual => (isOpen || isUneven ? usual * 0.31 : 1.5) + (largest - line.size) * 1.2;
        if (group.length > 1) {
            const own = median(group.slice(1).map((other, i) => other.y - group[i].y).filter(value => value > 0)) || area.pitchOf(line.size);
            return pitch <= own + slack(own) && (goesOn || pitch > own * 0.8);
        }
        const usual = Math.max(area.pitchOf(size), size * SINGLE_LINE);
        if ((isBack && isNearer) || pitch <= usual + slack(usual) || (isFull && last.pitchInside && pitch <= last.pitchInside + 0.7 && pitch <= size * 2.1)) return true;
        // Lines further apart than the document's usual ones, evenly. Paragraphs of one line can stand so, too:
        // then each ends its sentence.
        const isEven = Boolean(ahead) && Math.abs(ahead.y - line.y - pitch) <= 0.7 && Math.abs(ahead.x0 - line.x0) <= SAME_POSITION &&
            (isOpen || this.goesOn(line, ahead) || (!this.isFinished(line, ahead) && line.x1 + this.neededRoom(line, ahead) >= line.right - 1.5));
        // (A sentence also goes on with a number, "6 Ocak / 2022", unless that starts an item or a row under another)
        const countsOn = Number.parseInt(line.text, 10) === Number.parseInt(group[0].text, 10) + 1;
        const hasColumns = [last, line].some(({ words }) => words.some(word => word.tab));
        const goesOnAtNumber = isOpen && !hasColumns && pitch <= size * 1.9 && /^\d/.test(line.text) && !startsWithMarker(line) && !countsOn;
        // A cell's heading of two lines, which nothing else there shows the distance of
        const isHeading = last.cellLines === 2 && isOpen && !hasColumns && !line.isItem && pitch <= size * 2 && this.weightOf(last) === 'bold' && this.weightOf(line) === 'bold';
        // A full line's semicolon ends no sentence where the next line, at the margin, starts small under one set in
        const isAfterSemicolon = /;$/.test(last.text) && /^\p{Ll}/u.test(line.text) && !line.isItem && Math.abs(line.x0 - area.left) <= 0.6 && last.x0 > line.x0 + 8;
        return isFull && pitch <= size * MAX_PITCH && (isEven || isHeading || goesOnAtNumber || ((goesOn || isAfterSemicolon) && pitch <= size * 2.6));
    }

    /**
     * Whether a line is complete in itself: its last column stands at the right edge, as a date, an
     * amount or a page number does, or the next line has the same columns or a label of its own
     */
    endsRow(last, line, first) {
        if (last.hasLeader || (LEADS_TO_NUMBER.test(last.text) && !/^\p{Ll}/u.test(line.text))) return true;
        const tabs = ({ words, isNumbered }) => words.filter((word, i) => word.tab && !(i === 1 && startsWithMarker({ words, isNumbered })));
        const own = tabs(last);
        if (own.length === 0) return false;
        const column = own[own.length - 1];
        if (Math.abs(line.x0 - column.x0) <= SAME_POSITION) return false; // The column's text goes on
        const next = tabs(line);
        // One at an earlier column, where other rows have the last one too, goes on with that one's text
        if (last.isTabled && line.x0 > last.x0 + SAME_POSITION && line.x1 < column.x0 && last.words.some(word => word.tab && word !== column && Math.abs(word.x0 - line.x0) <= SAME_POSITION)) return true;
        // Names under each other in columns, over a text at the margin
        if ((last.isCenteredRow || (last.isTabled && own.length > 1)) && next.length === 0 && !/^\p{Ll}/u.test(line.text) &&
            (line.x0 < last.x0 - SAME_POSITION || (this.weightOf(line) === 'bold' && this.weightOf(last) === 'regular'))) return true;
        // Several columns in both, in a line that had room for more: a heading needn't stand where its values do
        if (own.length > 1 && next.length > 1 && last.x1 < last.right - last.size * 2) return true;
        // A heading in bold over a row that leaves a cell empty or fills it with several lines
        if (own.length > 1 && next.length > 0 && this.weightOf(last) === 'bold' && this.weightOf(line) === 'regular') return true;
        // (Below the first line, or below the last one where a heading that starts elsewhere came first)
        const isAtStart = Math.abs(line.x0 - first.x0) <= SAME_POSITION || (next.length > 0 && Math.abs(line.x0 - last.x0) <= SAME_POSITION);
        // Another label under a row that ends with one and its value, however little room that left
        const at = last.words.indexOf(column);
        const isLabeled = words => LABEL.test(words.map(({ text }) => text).join(' '));
        if (isAtStart && LABEL.test(line.text) && isLabeled(last.words.slice(0, at)) && isLabeled(last.words.slice(at)) && !(ADDRESS.test(last.text) && ADDRESS_LABEL.test(line.text))) return true;
        const start = Math.min(first.x0, last.x0);
        if (last.isRow) return true;
        // The last cell of a borderless table ends a little before the edge, one with a sum of money by its margin
        const isSum = SUM_OF_MONEY.test(last.words.slice(at).map(({ text }) => text).join(' '));
        const isAtEdge = last.right - last.x1 <= (isSum ? last.size : column.gap > last.size * 4 ? last.size * 0.6 : SAME_POSITION);
        // (but not a justified line of a sentence that goes on at the margin)
        const isSentence = last.isFlush && Math.abs(last.size - line.size) < 0.3 && next.length === 0 && line.x0 <= first.x0 + SAME_POSITION && /^\p{Ll}/u.test(line.text) && last.words.length - at > 2 && !last.isTabled && !SENTENCE_END.test(last.text);
        if (isAtEdge && column.x0 > start + (last.right - start) * 0.5 && !isSentence) return true;
        // Amounts of another length start elsewhere, but end level
        return isAtStart && next.length > 0 && (Math.abs(line.x1 - last.x1) <= SAME_POSITION ||
            next.some(word => own.some(other => Math.abs(other.x0 - word.x0) <= SAME_POSITION)));
    }

    /** Whether a paragraph's last line and the next are centered on each other ('center') or end level ('right') */
    sharedSide(group, line, area, ahead = null) {
        const last = group[group.length - 1];
        if (last.isInset || line.isInset || last.inColumn || last.words.some(word => word.tab) || line.words.some(word => word.tab)) return null;
        // An item's text hanging under its number isn't, though both lines are nearly full, and set in as far as they end early.
        // (Less exactly under it, after a sentence's end, the next line may as well be a paragraph of its own)
        const [{ words: [, text] }] = group;
        const isHanging = startsWithMarker(group[0]) && Boolean(text) && (Math.abs(text.x0 - line.x0) <= 1 || (Math.abs(text.x0 - line.x0) <= SAME_POSITION * 1.5 && !this.isFinished(last, line)));
        if (isHanging || (group.length === 1 && startsWithMarker(last) && Math.abs(last.x0 - area.left) <= SAME_POSITION)) return null;
        // Nor are lines that start level with one before them that ends elsewhere
        if (group.slice(1).some(other => Math.abs(other.x0 - line.x0) <= SAME_POSITION && Math.abs(other.x1 - line.x1) > SAME_POSITION)) return null;
        // Lines that start level are neither, unless they are as long as each other
        const isLevel = Math.abs(last.x0 - line.x0) <= SAME_POSITION;
        if (isLevel && Math.abs(last.x1 - line.x1) > SAME_POSITION) return null;
        // (nor where another line of the paragraph starts level with them, too, and ends elsewhere)
        if (isLevel && [...group, ...(ahead ? [ahead] : [])].some(other => Math.abs(other.x0 - last.x0) <= 0.6 && Math.abs(other.x1 - last.x1) > SAME_POSITION * 2)) return null;
        // (nor where a sentence goes on under an item's text or in a text set in as a whole, as the next word had no room)
        if (isLevel && group.length > 1 && group.slice(startsWithMarker(group[0]) ? 1 : 0).every(other => Math.abs(last.x0 - other.x0) <= 0.6) && !SENTENCE_END.test(last.text) && last.x1 + this.neededRoom(last, line) >= area.right - 1.5) return null;
        const isSet = other => this.isStretched(other) && Math.abs(other.x1 - other.right) <= SAME_POSITION;
        if (isSet(last)) return null;
        // An indented first line can end as far from the edge as it starts, and the next one nearly fill the width:
        // then the text goes back to the margin where the next word had no room, or others are indented alike
        // (or it starts right at the margin and stops short of the edge, or fills the width under a line others are indented like)
        const isAtMargin = Math.abs(line.x0 - area.left) <= 0.6 && (area.right - line.x1 > 1.5 || Boolean(last.startsIn || last.isItem));
        const isIndented = group.length === 1 && last.x0 > area.left + 8 && line.x0 <= area.left + SAME_POSITION && !this.isOneHeading(last, line) &&
            (last.isIndentedAlike || isAtMargin || this.goesOn(last, line)) && last.x1 + this.neededRoom(last, line) >= area.right - 1.5;
        if (isIndented) return null;
        const isWithin = other => other.x0 > area.left + SAME_POSITION || other.x1 > area.right - SAME_POSITION;
        const width = area.right - area.left;
        const isOnOther = Math.abs(last.x0 + last.x1 - line.x0 - line.x1) / 2 <= Math.max(3, width * 0.008);
        if (isLevel ? this.isCenteredIn(last, area) && this.isCenteredIn(line, area)
            : this.isMiddle(last, area) && this.isMiddle(line, area) && isWithin(last) && isWithin(line) && isOnOther) return 'center';
        // Lines ending level that start in different places. The first of them can fill the width.
        const isSetRight = other => Math.abs(other.x1 - area.right) <= SAME_POSITION && !this.isStretched(other);
        const differ = (one, other) => Math.abs(one.x0 - other.x0) > SAME_POSITION;
        if (!isSetRight(last) || !isSetRight(line) || startsWithMarker(group[0])) return null;
        if (isLevel) return last.x0 > area.left + width * 0.6 ? 'right' : null;
        const isKnown = group.length > 1 && group.slice(1).every((other, i) => differ(other, group[i]) && isSetRight(other) && isSetRight(group[i]));
        return isKnown || Math.min(last.x0, line.x0) > area.left + SAME_POSITION ? 'right' : null;
    }

    /**
     * Whether a line without room for the next word ends its paragraph all the same: it stops short
     * of the edge the paragraph's other lines reach, or the whole of it is a heading in bold
     */
    endsParagraph(group, line, area, ahead) {
        const last = group[group.length - 1];
        const [above, below] = [last, line].map(own => this.weightOf(own));
        const isOtherWeight = above !== below && above !== 'mixed' && below !== 'mixed';
        const goesOnAsBlank = /[._…]{3,}$/.test(last.text) && /^[._…]{3,}/.test(line.text);
        // A line to fill in up to the edge, over another one or over a heading
        const [blank] = /(?:[._…·‥]\s?){8,}$/.exec(last.text) || [];
        if (blank && !goesOnAsBlank && (isOtherWeight || line.isItem || LABEL.test(line.text) || /:\s*$/.test(last.text.slice(0, -blank.length)))) return true;
        // (The tab after an item's number says nothing about its text)
        if (last.words.some((word, i) => word.tab && !(i === 1 && group.length === 1 && startsWithMarker(last)))) return false;
        // A blank of dots goes on over the line's end
        if (goesOnAsBlank) return false;
        // What a parenthesis holds goes on until it closes
        const text = last.text;
        if (text.lastIndexOf('(') > text.lastIndexOf(')') && !SENTENCE_END.test(text) && /^[^()]*\)/.test(line.text)) return false;
        // Alone at the foot of a page, a quotation's line shows no edge of its own: the next page's lines do
        if (line.isInset && !last.isInset && Math.abs(line.x0 - last.x0) <= SAME_POSITION && [last, line].every(other => Math.abs(other.x1 - line.right) <= 0.6)) return false;
        const flush = group.slice(0, -1).filter(other => Math.abs(other.x1 - other.right) <= SAME_POSITION);
        if (last.right - last.x1 <= 3) {
            // A last line that ends a hair before the edge has ordinary spaces where the others' are stretched
            const isAlmost = last.right - last.x1 > 1 && !this.isStretched(last) && SENTENCE_END.test(last.text) && flush.some(other => this.isStretched(other));
            return isAlmost || this.isLooseEnd(last, line);
        }
        // Some programs justify lines only to within a few points, so one so near the edge may be such a line
        const isNear = !SENTENCE_END.test(last.text) && last.right - last.x1 <= last.size * 0.6 && (flush.length > 1 || this.isStretched(last));
        // A line that hangs right under an item's text, or as those of other entries do, goes on with it
        const isHung = group.length === 1 && !last.isWhole && (Boolean(line.hangsAlike) || (last.words.length > 1 && startsWithMarker(last) && Math.abs(line.x0 - last.words[1].x0) <= SAME_POSITION));
        // So does the line after one with the end of a sentence and the start of another: "… imzalamıştır. Bilirkişi"
        const isBegun = !SENTENCE_END.test(text) && /\p{Ll}{4,}[.?!] ["“(]?\p{Lu}/u.test(text);
        // Where one of its lines before the last stops short as well, the paragraph isn't justified
        if (!isNear && !isHung && !isBegun && flush.length === group.length - 1) {
            if ((area.justified && flush.length > 1) || flush.some(other => this.isStretched(other)) || last.isFlushBlock) return true;
            // One line that reaches the edge can do so by chance, but hardly right before a finished sentence
            const isFinished = flush.length > 0 && this.isFinished(last, line) && !/^\p{Ll}/u.test(line.text);
            // (nor where paragraphs have space between them, and here is none; one in another color is another)
            const colorAt = ({ words }, at) => words.at(at).chars.at(at).color;
            const isClose = Boolean(last.pitchInside) && line.y > last.y && line.y - last.y <= last.pitchInside + 0.7 && String(colorAt(last, -1)) === String(colorAt(line, 0));
            // (nor under an item's or a label's text set in uneven lines, one of which reached the edge, as far down as those are)
            const isUnderItem = group.length > 1 && (startsWithMarker(group[0]) || group[0].words.some(word => word.tab && Math.abs(word.x0 - line.x0) <= SAME_POSITION * 3)) && line.x0 > group[0].x0 + SAME_POSITION && Math.abs(line.x0 - group[1].x0) <= 0.6 &&
                line.y > last.y && line.y - last.y <= last.y - group[group.length - 2].y + 0.7;
            // (nor back at the margin under a first line set in as the others are, as far down as sentences go on)
            const isBack = group.length === 1 && Math.abs(line.x0 - area.left) <= 0.6 && last.x0 > line.x0 + 8 &&
                (this.isIndentedAs(last, line, area) ||
                    (Boolean(last.startsIn) && !line.startsIn && line.y - last.y <= last.size * 1.2));
            if (area.justified && !isClose && !isUnderItem && !isBack && !this.isOneHeading(last, line) && (isFinished || !this.isRagged(last, line, ahead))) return true;
        }
        // A heading in bold, not a sentence in bold that happens to begin or end with a line
        const isHeading = own => !SENTENCE_END.test(own.text) || own.text.endsWith(':');
        if (above === 'bold') return isOtherWeight && isHeading(last) && group.every(other => this.weightOf(other) === 'bold');
        // (Nor one whose bold words go on in the next line, but for a heading of two lines, or whose sentence does
        // where the next word had no room)
        const isTwoLines = ahead && this.weightOf(ahead) === 'bold' && !SENTENCE_END.test(ahead.text) && ahead.x1 + ahead.size * 4 < ahead.right;
        const isCarriedOn = ahead && !isTwoLines && ahead.y - line.y <= (line.y - last.y) * 1.3 && (this.weightOf(ahead) === 'bold' || (/^(?:\p{Ll}|\d+\/\d)/u.test(ahead.text) && (ahead.words[0].chars[0].bold || line.x1 + this.neededRoom(line, ahead) >= area.right - 1.5)));
        return isOtherWeight && isHeading(line) && (!isCarriedOn || this.isUpper(line));
    }

    /**
     * Whether a line that stops short in a justified document belongs to a paragraph that isn't
     * justified: the line under it stops short in the middle of a sentence too, or the sentence isn't
     * finished and no label ("KONU :") follows
     */
    isRagged(last, line, ahead) {
        if (/^\p{Ll}/u.test(line.text)) return true;
        if (line.right - line.x1 <= 3) return false;
        if (ahead && (this.goesOn(line, ahead) || !SENTENCE_END.test(line.text)) && line.x1 + this.neededRoom(line, ahead) >= line.right - 1.5) return true;
        return !this.isFinished(last, line) && !/^\p{Lu}[\p{L} .]{2,30}:/u.test(line.text);
    }

    /**
     * Whether a finished sentence ends its paragraph though the line is full: the document draws the
     * space wherever a line wraps, and here there is none
     */
    endsWithoutSpace(line) {
        const { chars } = line.words[line.words.length - 1];
        return Boolean(this.vocabulary && this.vocabulary.marksWraps) && SENTENCE_END.test(line.text) && !chars[chars.length - 1].spaceAfter;
    }

    /** Whether all of a line's text is bold, none of it ('regular'), or some ('mixed') */
    weightOf(line) {
        const letters = line.words.flatMap(word => word.chars).filter(char => /[\p{L}\d]/u.test(char.text));
        return letters.every(char => char.bold) ? 'bold' : (letters.some(char => char.bold) ? 'mixed' : 'regular');
    }

    /** Whether a line is written in capitals */
    isUpper({ text }) {
        return /\p{Lu}{3}/u.test(text) && !/\p{Ll}/u.test(text);
    }

    /** Whether two lines look like those of one heading, which isn't justified: both bold, or both in capitals */
    isOneHeading(last, line) {
        if (SENTENCE_END.test(last.text)) return false;
        return (this.isUpper(last) && this.isUpper(line)) || (this.weightOf(last) === 'bold' && this.weightOf(line) === 'bold');
    }

    /**
     * Whether a line is complete by its place alone: a heading in the middle, in bold or capitals, over a
     * text at the margin that is neither or starts with a label, or a line at the right edge over one in the middle
     */
    isTitleOver(group, line, area) {
        const last = group[group.length - 1];
        if (group.length === 1 && Math.abs(last.x1 - area.right) <= SAME_POSITION && last.x0 > area.left + (area.right - area.left) * 0.3 && !last.words.some(word => word.tab) &&
            line.x0 > area.left + SAME_POSITION && this.isCenteredIn(line, area)) return true;
        const isTitle = own => this.weightOf(own) === 'bold' || this.isUpper(own);
        return this.isCenteredIn(last, area) && !this.isStretched(last) && !SENTENCE_END.test(last.text) && !startsWithMarker(last) &&
            line.x0 <= area.left + SAME_POSITION && group.every(isTitle) && (!isTitle(line) || (group.length === 1 && LABEL.test(line.text)));
    }

    /** Whether a line was stretched to the edge though the next word had ample room on it: a line break */
    isLooseEnd(last, line) {
        if (!last.isForced && !this.isStretched(last)) return false;
        const words = last.words.slice(1);
        const natural = word => (word.spaces === 1 && word.spacesWidth > 0 ? word.spacesWidth : last.size * 0.25);
        const loose = sum(words.map(word => Math.max(0, word.gap - natural(word))));
        const needed = this.neededRoom({ size: last.size }, line, true);
        return loose > needed + (last.x1 - last.x0) * 0.15;
    }

    /** Whether a line starts a list item, though the line above it is full */
    startsItem(group, line) {
        // "CEVAP :", a label of its own after a finished sentence
        if (/^\p{Lu}[\p{Lu} .]{2,30}:/u.test(line.text) && SENTENCE_END.test(group[group.length - 1].text)) return true;
        // Under a label's row, one of a label, a tab and a colon is the next, also where the first one's label left no room for the tab
        const colon = line.words.findIndex(({ text: own }) => own.startsWith(':'));
        const [top] = group;
        if (colon > 0 && line.words[colon].tab && LABEL.test(line.text) && group.length === 1 && LABEL.test(top.text) && Math.abs(line.x0 - top.x0) <= SAME_POSITION) return true;
        // A clause that is only its number and a blank to fill in: "6.1........"
        if (/^\d{1,3}(?:\.\d{1,3})+\.?\s?[._…]{8,}/.test(line.text)) return true;
        // and the heading of the next one, after it or after a finished sentence, unless justifying stretched that line
        const above = group[group.length - 1];
        const isWrapped = (above.isFlush && this.isStretched(above)) || (Boolean(this.vocabulary && this.vocabulary.marksWraps) && Boolean(above.words.at(-1).chars.at(-1).spaceAfter));
        const isDone = this.isFinished(above, line) && !isWrapped;
        // (A question's number, "Soru 5:", in bold, tells it by itself)
        const isBold = own => own.chars.every(char => char.bold);
        if (/^\p{Lu}\p{L}+ \d{1,3} ?:/u.test(line.text) && line.words.slice(0, 2).every(isBold) && !isBold(above.words.at(-1)) && SENTENCE_END.test(above.text)) return true;
        if (CLAUSE.test(line.text) && (isDone || /[._…]{8,}$/.test(above.text))) return true;
        // So does a label in bold: "Cevap:"
        const label = line.words.findIndex(({ text: own }) => own.endsWith(':'));
        if (isDone && label >= 0 && LABEL.test(line.text) && line.words.slice(0, label + 1).every(isBold) && !above.words.at(-1).chars.at(-1).bold) return true;
        if (!line.isItem) return false;
        const [first, last] = [group[0], group[group.length - 1]];
        const { text } = line.words[0];
        // The end of what a bracket holds: "(Ek- / 4)"
        if (/^[\p{L}\d]{1,3}\)/u.test(text) && /\([^()]*$/.test(last.text)) return false;
        if (line.hasTab || BULLET.test(text)) return true;
        const startsAlike = first.words.length > 1 && startsWithMarker(first);
        if (!/[\p{L}\d]/u.test(text)) return (startsAlike && first.words[0].text === text) || Math.abs(line.x0 - last.x0) > SAME_POSITION;
        // Level with the paragraph's wrapped lines, which hang under the text after its own marker
        const hangs = group.length > 1 && Math.abs(group[1].x0 - first.x0) > SAME_POSITION && Math.abs(line.x0 - group[1].x0) <= SAME_POSITION;
        if (hangs && startsAlike) return false;
        // An ordinal in the middle of a sentence can happen to go on from an item's number: "Örnekköy / 3. Noterliğinde"
        if (/^\d{1,3}\.$/.test(text) && /[\p{L}\d]$/u.test(last.text) && isWrapped) return false;
        // Nor is the letter of a case number an item's: "2025/585 / E. sayılı"
        if (/^[EK]\.$/.test(text) && /\d{4}\/\d+$/.test(last.text)) return false;
        if (line.hangsAlike && !SENTENCE_END.test(last.text)) return false;
        // (One alone at the top of a page can follow the last one of the page before)
        // (Numbers of other widths can end at one place)
        const isLevel = Math.abs(first.x0 - line.x0) <= SAME_POSITION || (startsAlike && line.words.length > 1 && Math.abs(first.words[1].x0 - line.words[1].x0) <= SAME_POSITION);
        const isNext = startsAlike && isLevel && isNextMarker(markerOrder(first.words[0].text), markerOrder(text));
        return Boolean(line.inSequence) || ((Boolean(line.isFirst) || isNext) && SENTENCE_END.test(last.text));
    }

    /** Whether a line's middle is the middle between an area's edges, or of the page */
    isMiddle(line, { left, right, middle = null, ragged = null }) {
        const isIn = (from, to) => isBetween((line.x0 + line.x1) / 2, from - Math.max(3, (right - left) * 0.008), to + Math.max(3, (right - left) * 0.008));
        const isAt = x => isIn(x, x);
        // (A column or a cell in the area has edges of its own)
        const isRagged = ragged !== null && ragged.left === left && ragged.right === right;
        return isAt((left + right) / 2) || (middle !== null && isAt(middle)) || (isRagged && isIn((left + ragged.from) / 2, (left + ragged.to) / 2));
    }

    /** Whether a line stands exactly in the middle and leaves only a few points on both sides, less than an indent */
    fillsMiddle(line, { left, right }) {
        const [before, after] = [line.x0 - left, right - line.x1];
        return before > 1 && before <= 8 && Math.abs(before - after) <= 1 && !this.isStretched(line);
    }

    /** Whether a line sits in the middle between an area's edges, or of the page, with room on both sides */
    isCenteredIn(line, area) {
        return this.fillsMiddle(line, area) || (this.isMiddle(line, area) && line.x0 > area.left + 8 && line.x1 < area.right - 8);
    }

    /**
     * A paragraph from its lines: its text, and the layout that puts it back where it was
     */
    paragraphOf(lines, area, page) {
        this.fitBlanks(lines, area);
        const block = area.block;
        const { left, right } = block || area;
        const first = lines[0];
        const last = lines[lines.length - 1];
        const width = right - left;
        const paragraph = {
            type: 'paragraph', runs: this.runsOf(lines, page), lines,
            top: first.y - first.size, bottom: last.y + last.size * 0.25
        };

        const hasTabs = lines.some(line => line.words.some(word => word.tab));
        const isInset = lines.some(line => line.isInset);
        const edgeOf = line => (line.isInset ? line.right : right);
        const isFlush = line => Math.abs(line.x1 - edgeOf(line)) <= SAME_POSITION;
        const isLevel = lines.some(line => line.isLevel) || (lines.length > 1 && lines.slice(1, -1).some(line => this.isStretched(line)));
        // Of a centered paragraph's lines, one can fill the width
        // (An item is not, whose lines hang under the text after its number)
        const hangs = lines.length > 1 && first.words.length > 1 && lines.slice(1).every(line => Math.abs(line.x0 - first.words[1].x0) <= 0.6);
        const isNumbered = startsWithMarker(first) && (Math.abs(first.x0 - left) <= SAME_POSITION || Boolean(first.isListed) || hangs);
        // A paragraph of one line that is indented like the others, and ends as far from the edge by chance
        const isOff = Math.abs(first.x0 - left - (right - first.x1)) > 5;
        const isIndented = !block && lines.length === 1 && (first.isIndentedAlike || isOff) && width > 0 && first.x1 - first.x0 > width * 0.6 &&
            SENTENCE_END.test(first.text) && this.weightOf(first) !== 'bold' && !this.isUpper(first);
        // A line at the margin and one next to it set in aren't centered where their middles differ, or where the one
        // set in, in the middle, would have had room for the next word
        const middleOf = line => (line.x0 + line.x1) / 2;
        const isUneven = lines.some((line, i) => {
            const above = lines[i - 1];
            const [outer, inner] = i > 0 && above.x0 < line.x0 ? [above, line] : [line, above];
            if (i === 0 || outer.x0 > left + SAME_POSITION || inner.x0 <= left + SAME_POSITION * 4) return false;
            const needed = this.neededRoom(above, line);
            return Math.abs(middleOf(line) - middleOf(above)) > 1.75 ||
                (inner === above && this.goesOn(above, line) && above.x1 + needed >= right - 1.5 && above.x1 - above.x0 + needed < width - 1.5);
        });
        const isCentered = !hasTabs && !isInset && !first.inColumn && !isNumbered && !isUneven && !(isLevel && !block) && !isIndented && lines.some(line => this.isCenteredIn(line, block || area)) &&
            lines.every(line => this.isMiddle(line, block || area));
        const isRight = !hasTabs && !isInset && !isCentered && lines.every(line => Math.abs(line.x1 - right) <= SAME_POSITION) &&
            lines.every(line => line.x0 > left + (lines.length > 1 ? SAME_POSITION : width * 0.3)) && (lines.length === 1 || !lines.some(line => this.isStretched(line))) &&
            (lines.length === 1 || lines.every(line => line.x0 > left + width * 0.3) || lines.slice(1).some(line => line.x0 > first.x0 + SAME_POSITION));
        // One in the right part that ends past the edge would have no room for its words where it starts
        // (but the lines of a header that start together, such as an address, stay together)
        const isOver = !hasTabs && !isInset && !block && lines.length === 1 && first.x1 > right + SAME_POSITION && first.x0 > left + width * 0.3 &&
            !(area.isRunning && page.lines.some(line => line !== first && line.margin === first.margin && Math.abs(line.x0 - first.x0) <= 1 && Math.abs(line.x1 - first.x1) > SAME_POSITION));
        const rest = lines.slice(1);
        // Two lines alone can end level, or one be the document's longest, without being justified
        // (in a justified text, a line with too long a word runs out)
        const isOverrun = line => area.justified && line.x1 > edgeOf(line) && line.x1 < edgeOf(line) + line.size * 4 && lines.slice(0, -1).filter(isFlush).length >= (lines.length - 1) * 0.5;
        const isNearlyFlush = line => isFlush(line) || isOverrun(line) || (lines.length > 3 && this.isStretched(line) && line.x1 < edgeOf(line) && edgeOf(line) - line.x1 <= line.size * 0.6);
        const isJustified = lines.length > 1 && lines.slice(0, -1).every(isNearlyFlush) &&
            (area.justified || lines.length > 3 || lines.slice(0, -1).some(line => this.isStretched(line)) ||
                lines.slice(0, -1).every(line => this.isFitted(line, last) && Math.abs(line.x1 - edgeOf(line)) <= 0.5));
        const isWideSingle = lines.length === 1 && !hasTabs && area.justified && first.x0 < left + width * 0.2 && first.x1 - first.x0 > width * 0.5;

        if (isCentered) {
            paragraph.alignment = 'center';
            if (block) {
                paragraph.leftIndent = Math.max(0, Math.round(left - area.left));
                paragraph.rightIndent = Math.max(0, Math.round(area.right - right));
            }
        } else if (isRight || isOver) {
            paragraph.alignment = 'right';
        } else {
            paragraph.alignment = isJustified || isWideSingle ? 'justify' : 'left';
            const start = rest.length > 0 ? least(rest.map(line => line.x0)) : first.x0;
            const indent = value => (value > SAME_POSITION ? Math.round(value) : 0);
            paragraph.leftIndent = indent(start - area.left);
            const firstLine = Math.round(first.x0 - area.left) - paragraph.leftIndent;
            if (Math.abs(firstLine) > SAME_POSITION) paragraph.firstLineIndent = firstLine;
            const inset = isInset && lines.length > 1 ? Math.round(area.right - median(lines.filter(line => line.isInset).map(line => line.right))) : 0;
            if (inset > SAME_POSITION) paragraph.rightIndent = inset;
        }

        if (hasTabs) {
            // Exactly the stops its text was at, so nothing depends on the editor's own
            const stops = new Map();
            for (const [at, line] of lines.entries()) {
                line.words.forEach((word, i) => {
                    if (!word.tab) return;
                    const next = line.words.slice(i + 1).findIndex(other => other.tab);
                    const end = line.words[next < 0 ? line.words.length - 1 : i + next].x1;
                    const isPast = area.isRunning && end > area.right && word.gap > end - area.right + line.size;
                    // (Where the text goes on at the margin, its last words only fill the line)
                    const isCarriedOn = lines.length > 1 && at < lines.length - 1 && line.isFlush && lines[at + 1].x0 <= first.x0 + SAME_POSITION && /^\p{Ll}/u.test(lines[at + 1].text);
                    const atRight = !isCarriedOn && (isPast || Math.abs(end - area.right) <= SAME_POSITION * 1.5) && next < 0 && word.x0 > area.left + (area.right - area.left) * 0.5;
                    const position = Math.round(((atRight ? area.right : word.x0) - area.left) * 10) / 10;
                    if (position > 0) stops.set(position, { position, alignment: atRight ? 2 : 0, leader: word.hasLeader ? 1 : 0 });
                });
            }
            paragraph.tabStops = [...stops.values()].sort((a, b) => a.position - b.position)
                .filter((stop, i, all) => i === 0 || stop.position - all[i - 1].position > 1);
            paragraph.positionalTabStops = true;
        }

        // The step to another page or column isn't a distance between lines
        const steps = lines.slice(1).map((line, i) => line.y - lines[i].y).filter(value => value > 0 && value <= first.size * MAX_PITCH);
        const pitch = median(steps) || area.pitchOf(first.size);
        const spacing = pitch / (first.size * SINGLE_LINE);
        paragraph.lineSpacing = usualSpacing(spacing);
        paragraph.markRun = { fontFamily: this.familyOf(paragraph), fontSize: halfPoint(first.size) };
        return paragraph;
    }

    /**
     * Whether a paragraph reads right to left: by its letters, by the end its full stop is at where
     * it mixes them, else as the page does. An Arabic name in a Turkish sentence doesn't turn it around.
     */
    readsRightToLeft(lines, page) {
        const shareIn = letters => letters.filter(text => RIGHT_TO_LEFT.test(text)).length / (letters.length || 1);
        const lettersOf = chars => chars.map(char => char.text).filter(text => /\p{L}/u.test(text));
        const share = shareIn(lettersOf(lines.flatMap(line => line.words.flatMap(word => word.chars))));
        if (share === 0 || share > 0.7) return share > 0;
        const { text } = lines[lines.length - 1];
        const [atStart, atEnd] = [/^[.:;?!\u061F\u06D4]/.test(text), /[.:;?!\u061F\u06D4]$/.test(text)];
        if (atStart !== atEnd) return atStart;
        if (share < 0.3 || share > 0.6) return share > 0.6;
        if (page.rightToLeft === undefined) page.rightToLeft = shareIn(lettersOf(page.chars)) > 0.5;
        return page.rightToLeft;
    }

    /**
     * Whether a page names the brackets in Hebrew and Arabic by the way they are drawn, as browsers
     * do, rather than by whether they open or close: then most pairs close before they open
     */
    drawsBrackets(page) {
        let balance = 0;
        for (const line of page.lines) {
            if (!RIGHT_TO_LEFT.test(line.text) || !/[()[\]{}\u00AB\u00BB]/.test(line.text)) continue;
            const items = line.words.flatMap((word, i) => [...(i > 0 ? [{ text: ' ' }] : []), ...word.chars]);
            const open = [];
            for (const { item, isRight } of inReadingOrder(items, this.readsRightToLeft([line], page))) {
                const other = MIRRORED[item.text];
                if (!isRight || !other || /[<>]/.test(item.text)) continue;
                if (open[open.length - 1] !== other) {
                    open.push(item.text);
                    continue;
                }
                open.pop();
                balance += /[([{\u00AB\u2039]/.test(other) ? -1 : 1;
            }
        }
        return balance > 0;
    }

    /**
     * A line with its words, and their letters, in reading order. Words stand left to right on the
     * page, which for Hebrew and Arabic is backwards; the columns between tabs keep their places.
     */
    readLine(line, page, isRightToLeft) {
        if (!RIGHT_TO_LEFT.test(line.text)) return line;
        const words = [];
        for (let start = 0; start < line.words.length;) {
            let end = start + 1;
            while (end < line.words.length && !line.words[end].tab) end++;
            // A vowel mark goes with the letter it stands over
            const items = [];
            line.words.slice(start, end).forEach((word, i) => {
                if (i > 0) items.push({ text: ' ' });
                const letters = word.chars.filter(char => !/^\p{M}+$/u.test(char.text)).map(char => ({ text: char.text, chars: [char] }));
                for (const mark of word.chars.filter(char => /^\p{M}+$/u.test(char.text))) {
                    const distance = ({ chars: [char] }) => Math.abs(char.x0 + char.x1 - mark.x0 - mark.x1);
                    if (letters.length === 0) letters.push({ text: mark.text, chars: [mark] });
                    else letters.reduce((nearest, letter) => (distance(letter) < distance(nearest) ? letter : nearest)).chars.push(mark);
                }
                items.push(...letters);
            });
            let word = { chars: [], tab: line.words[start].tab };
            words.push(word);
            for (const { item, isRight } of inReadingOrder(items, isRightToLeft)) {
                if (!item.chars) words.push(word = { chars: [], tab: false });
                else if (isRight && page.drawsBrackets && MIRRORED[item.text]) word.chars.push({ ...item.chars[0], text: MIRRORED[item.text] });
                else word.chars.push(...item.chars);
            }
            start = end;
        }
        for (const word of words) word.text = word.chars.map(char => char.text).join('');
        return { ...line, words };
    }

    /**
     * The runs of some lines: letters of one format together, a space between words, a tab where
     * one was, and a word broken over two lines put back together
     */
    runsOf(positioned, page) {
        const isRightToLeft = positioned.some(line => RIGHT_TO_LEFT.test(line.text)) && this.readsRightToLeft(positioned, page);
        const lines = positioned.map(line => this.readLine(line, page, isRightToLeft));
        this.joinLinks(positioned);
        this.reportSubscript(positioned, page);
        this.reportLetterOrder(positioned, page);
        const runs = [];
        const push = (text, format) => {
            const run = runs[runs.length - 1];
            if (run && run.type === 'text' && run.key === format.key) run.text += text;
            else runs.push({ type: 'text', text, ...format });
        };
        let format = null;
        lines.forEach((line, lineIndex) => {
            const raised = this.raisedLetters(line);
            line.words.forEach((word, i) => {
                if (i > 0 && word.tab) {
                    if (word.chars[0].blank && !word.hasLeader) push(this.blankBefore(word, line), this.plain(format));
                    // A tab has the font and size of the text before it, which set the height of its line
                    const { fontFamily, fontSize } = runs.findLast(run => run.type === 'text') || this.formatOf(word.chars[0], line, raised);
                    runs.push({ type: 'tab', fontFamily, fontSize });
                } else if (i > 0 || lineIndex > 0) {
                    const above = i > 0 ? null : lines[lineIndex - 1];
                    const previous = above && above.words[above.words.length - 1];
                    const { space, hyphen, guessed } = above ? this.lineBreak(previous, word, above) : { space: true, hyphen: true, guessed: false };
                    if (space) {
                        // A space is underlined or struck only when the words on both sides are
                        const next = this.formatOf(word.chars[0], line, raised);
                        const between = format.key === next.key ? format : this.plain(next);
                        if (i > 0 && (word.chars[0].ruled || word.chars[0].blank)) push(' '.repeat(this.blankSpaces(word, line)), this.underlined(between));
                        else push(' '.repeat(i > 0 ? this.spacesBefore(word, line) : 1), between);
                    } else if (!hyphen) {
                        const run = runs[runs.length - 1];
                        this.addFinding('pdfHyphenation', `${previous.text}${word.text} → ${previous.text.slice(0, -1)}${word.text}`, page.number);
                        run.text = run.text.slice(0, -1);
                    } else if (guessed) {
                        this.addFinding('pdfHyphenation', `${previous.text}${word.text}`, page.number);
                    }
                }
                for (const char of word.chars) {
                    format = this.formatOf(char, line, raised);
                    if (char.picture) runs.push(this.imageRun(char.picture));
                    else push(char.text, format);
                }
            });
        });
        return runs.filter(run => run.type !== 'text' || run.text !== '').map(({ key, ...run }) => (
            run.type === 'text' ? { ...run, text: run.text.normalize('NFC') } : run));
    }

    /** The underscores for a blank drawn before the tab a word stands at, a little short of it, and its space from the text */
    blankBefore({ chars: [{ font, bold, blank: { from, to } }] }, line) {
        const text = '_'.repeat(Math.max(2, Math.floor((to - from) / this.underscoreWidth('_', { font, size: line.size, bold }))));
        const before = most(line.words.filter(word => word.x1 <= from + 0.01).map(word => word.x1), from);
        return from - before > line.size * 0.1 ? ` ${text}` : text;
    }

    /**
     * Mark the letters each of a page's links is over, and give the link their text
     */
    markLinks(page) {
        const { links } = page.annotations;
        if (links.length === 0) return;
        for (const link of links) link.text = '';
        for (const line of [...page.lines, ...page.overlays]) {
            const near = links.filter(({ boxes }) => boxes.some(box => box.y1 > line.y - line.size * 1.5 && box.y0 < line.y + line.size / 2));
            if (near.length === 0) continue;
            const met = new Set();
            for (const word of line.words) {
                const inWord = new Set();
                for (const char of word.chars) {
                    // By its own size: a line can hold a large name and a small address
                    const link = near.find(({ boxes }) => boxes.some(box => isInBox(box, (char.x0 + char.x1) / 2, char.y - char.size / 3)));
                    if (!link) continue;
                    if (!inWord.has(link)) link.text += met.has(link) ? ' ' : '\n';
                    met.add(link);
                    inWord.add(link);
                    link.text += char.text;
                    char.link = link;
                }
            }
        }
    }

    /**
     * Put the parts of a link together again, as a PDF has one for each line, and for each format, the
     * link is in: those to one address that follow each other in a paragraph without a letter between.
     * On one line they touch, too: two links have at least a space between them.
     * @param {Array<Object>} lines - A paragraph's
     */
    joinLinks(lines) {
        let last = null;
        for (const [index, line] of lines.entries()) {
            for (const char of line.words.flatMap(word => word.chars)) {
                const { link = null } = char;
                if (link && last && link !== last.link && link.address === last.link.address && (index !== last.index || this.isTouching(last.link, link))) {
                    if (!link.follows) link.follows = last.link;
                }
                last = link && { link, index };
            }
        }
    }

    /** Whether two links' areas meet side by side */
    isTouching(before, after) {
        return before.boxes.some(a => after.boxes.some(b => boxesTouch(a, b, 1)));
    }

    /**
     * Report the links whose text isn't their address, which the UDF doesn't hold. One at the same place
     * on several pages, as in a header, is one link.
     */
    reportLinks(pages) {
        const placeOf = ({ address, boxes, text }) => [address, text, ...boxes.flatMap(({ x0, y0, x1, y1 }) => [x0, y0, x1, y1]).map(Math.round)].join(' ');
        // A header or footer is read as a paragraph on one page only, so what its links' parts belong
        // to is known by their place
        const parts = new Map();
        for (const page of pages) {
            const links = page.annotations ? page.annotations.links : [];
            for (const link of links) {
                const { address, text = '' } = link;
                // An area over a space belongs to the link it is in the middle or at the end of
                const follows = link.follows || (text === '' && links.find(other => other.text && other.address === address && this.isTouching(other, link)));
                const place = placeOf({ ...link, text });
                const part = parts.get(place);
                if (!part) parts.set(place, { address, text, page: page.number, follows: follows ? placeOf(follows) : null });
                else if (!part.follows && follows) part.follows = placeOf(follows);
            }
        }
        const wholes = new Map();
        for (const [place, part] of parts) {
            const seen = new Set([place]);
            let first = place;
            for (let next = part.follows; next && parts.has(next) && !seen.has(next); next = parts.get(next).follows) {
                seen.add(next);
                first = next;
            }
            if (!wholes.has(first)) wholes.set(first, []);
            wholes.get(first).push({ ...part, at: seen.size });
        }
        for (const own of wholes.values()) {
            const [{ address, page }] = own.sort((a, b) => a.at - b.at);
            if (!linkTextIsAddress(own.map(({ text }) => text).join(''), address)) this.addFinding('pdfLinks', address, page);
        }
    }

    /** How many spaces part a word from the one before it: blanks and spread-out names have more than one */
    spacesBefore(word, line) {
        // Some programs stretch a justified line by adding spaces, most of its gaps alike
        const wide = line.words.map(other => other.spaces || 0).filter(count => count > 1 && count <= 5);
        const isPadded = wide.length > 2 && wide.length > line.words.length * 0.4 && most(wide) - least(wide) <= 1 &&
            line.words.some(other => other.chars.length > 1);
        const isStretched = line.isStretched || line.isFlush || isPadded;
        // A blank to fill in stands out even there
        const isBlank = other => other.spaces > 5 && other.gap > line.size * 2 && (other.chars[0].ruled || other.chars[0].blank);
        const others = line.words.filter(other => other !== word && !isBlank(other)).map(other => other.spaces || 0);
        if (isStretched && !(word.spaces > 5 && word.spaces > most(others) * 2 && word.gap > line.size * 2)) return 1;
        if (word.spaces > 0) return Math.min(word.spaces, MAX_SPACES);
        // Without space characters the gap tells
        const usual = Math.max(line.usualGap || 0, line.size * 0.25);
        return word.gap >= usual * 1.8 ? Math.min(Math.round(word.gap / usual), MAX_SPACES) : 1;
    }

    /**
     * How many underlined spaces draw the blank before a word: no more than surely fit in it, as the
     * editor may draw each a whole number of points wide (see editorWidth), and the text after it
     * would move or wrap
     */
    blankSpaces(word, line) {
        const spaces = this.spacesBefore(word, line);
        if (spaces <= 5) return spaces;
        // In a font whose space isn't known, the gap tells how wide it is
        const average = word.gap / spaces;
        const width = this.blankWidth(' ', word.chars[0]) ?? Math.max(average, Math.round(average));
        return Math.min(spaces, Math.max(5, Math.floor(word.gap / width + 0.1)));
    }

    /**
     * The letters of a line written as superscript: small and raised, a few together beside text of
     * the line's size. A smaller text of its own next to a tab isn't, nor a tick in its box.
     */
    raisedLetters(line) {
        const isSmall = char => char.size < line.size * 0.85;
        const isRaised = char => isSmall(char) && !char.font.symbol && line.y - char.y > line.size * 0.15;
        // Hardly smaller, as HTML's are, or not at all: only a few, raised high right after a letter
        // (One as large has to stand higher: a value typed into a form can be a little off its line)
        const isHigh = char => /[\p{L}\p{N}*†‡()+-]/u.test(char.text) && !char.font.symbol && char.size <= line.size * 1.02 &&
            line.y - char.y > line.size * (char.size < line.size * 0.95 ? 0.25 : 0.35);
        const raised = new Set();
        for (let from = 0, to; from < line.words.length; from = to) {
            to = from + 1;
            while (to < line.words.length && !line.words[to].tab) to++;
            const chars = line.words.slice(from, to).flatMap(word => word.chars);
            const isOwnText = chars.length > 3 && chars.every(isSmall);
            for (let start = 0, end; start < chars.length && !isOwnText; start = end) {
                end = start + 1;
                if (!isRaised(chars[start])) {
                    if (!isHigh(chars[start])) continue;
                    while (end < chars.length && isHigh(chars[end])) end++;
                    const before = chars[start - 1];
                    const isAfterLetter = before && before.size > line.size * 0.95 && Math.abs(before.y - line.y) < line.size * 0.1 && chars[start].x0 - before.x1 < line.size * 0.15;
                    // (All the rest of a line set higher is another text's)
                    const isBack = end === chars.length || Math.abs(chars[end].y - line.y) < line.size * 0.1;
                    if (isAfterLetter && isBack && end - start <= 3) for (const char of chars.slice(start, end)) raised.add(char);
                    continue;
                }
                while (end < chars.length && isRaised(chars[end])) end++;
                if (end - start <= MAX_RAISED_LETTERS) for (const char of chars.slice(start, end)) raised.add(char);
            }
        }
        return raised;
    }

    /**
     * Find a paragraph's subscript letters, smaller than their line and under it, next to letters
     * that are neither. UDF has no subscript: as for Word files, they are written on the line in its
     * size, and reported.
     */
    reportSubscript(lines, page) {
        const found = [];
        for (const line of lines) {
            line.words.forEach(({ chars }, w) => {
                const isLow = chars.map(char => !char.font.symbol && /[\p{L}\p{N}+-]/u.test(char.text) && char.y - line.y < line.size * 0.5 &&
                    (char.size < line.size * 0.85 ? char.y - line.y > line.size * 0.08 : char.size < line.size * 0.95 && char.y - line.y > line.size * 0.15));
                if (!isLow.includes(true)) return;
                // Drawn one after the other: letters of another text over this one, such as a stamp,
                // aren't. A word of its own goes by the end of the word before it.
                const before = isLow.every(Boolean) ? line.words.slice(Math.max(0, w - 1), w).flatMap(word => word.chars.slice(-1))
                    .filter(char => char.subscript || char.size >= line.size * 0.85) : [];
                // Longer words are other text in a smaller size, such as what a form is filled in with
                if (isLow.every(Boolean) && (before.length === 0 || chars.length > MAX_SUBSCRIPT_WORD)) return;
                const orders = [...before, ...chars].map(char => char.order);
                if (most(orders) - least(orders) > orders.length + 2) return;
                const text = chars.map(char => char.text).join('');
                if (chars.some((char, i) => isLow[i] && !char.subscript)) found.push(text);
                chars.forEach((char, i) => { if (isLow[i]) char.subscript = true; });
            });
        }
        if (found.length > 0) this.addFinding('pdfSubscript', found.join(' '), page.number);
    }

    /**
     * Report words in scripts such as Hindi's: a page has their letters where they are drawn, which
     * for some signs isn't where the text has them, and a PDF doesn't say so for each
     */
    reportLetterOrder(lines, page) {
        for (const { words } of lines) {
            for (const { text } of words) {
                if (REORDERED_SCRIPTS.test(text) && /\p{M}/u.test(text)) this.addFinding('pdfLetterOrder', text, page.number);
            }
        }
    }

    /** A letter's format as a run's, with a key that is the same for letters of one format */
    formatOf(char, line, raised) {
        const superscript = raised.has(char);
        const color = char.color && !isPrintedBlack(char.color) ? char.color : null;
        const format = {
            fontFamily: char.font.family,
            fontSize: halfPoint(superscript || char.subscript ? line.size : char.size),
            bold: Boolean(char.bold), italic: Boolean(char.italic),
            underline: Boolean(char.underline), strike: Boolean(char.strike)
        };
        if (superscript) format.superscript = true;
        if (color) format.color = color;
        if (char.background) format.background = char.background;
        return { ...format, key: JSON.stringify(format) };
    }

    underlined({ key, ...format }) {
        const result = { ...format, underline: true };
        return { ...result, key: JSON.stringify(result) };
    }

    plain(format) {
        const { key, ...rest } = format;
        const result = { ...rest, underline: false, strike: false };
        delete result.background;
        delete result.superscript;
        return { ...result, key: JSON.stringify(result) };
    }

    // ---- Tables --------------------------------------------------------------------------------

    /**
     * A parsed table from a found one, its cells filled (see fillTables, shadeCells and placeTurnedText)
     * @param {Object} table - See findPageTables
     * @param {Array<Object>} pictures - The page's pictures in it
     */
    tableOf(table, page, pictures) {
        const { xs, ys } = table;
        const { cells, owner } = cellsOf(table);
        const [columns, rowCount] = [xs.length - 1, ys.length - 1];
        for (const cell of cells) Object.assign(cell, { inner: [], pictures: [] });
        for (const inner of table.inner) {
            const own = pictures.filter(picture => isInBox(inner, ...boxCenter(picture)));
            pictures = pictures.filter(picture => !own.includes(picture));
            cellAt(table, ...boxCenter(inner)).inner.push(this.tableOf(inner, page, own));
        }
        for (const picture of pictures) cellAt(table, ...boxCenter(picture)).pictures.push(picture);

        const line = rule => (rule && !rule.virtual ? { val: rule.style || 'single', size: Math.max(2, Math.round(rule.thickness * 8)), color: rule.color.slice(1) } : null);
        for (const cell of cells) {
            cell.borders = {
                top: line(table.has(true, cell.row, cell.x0, cell.x1)), bottom: line(table.has(true, cell.bottom, cell.x0, cell.x1)),
                left: line(table.has(false, cell.column, cell.y0, cell.y1)), right: line(table.has(false, cell.right, cell.y0, cell.y1))
            };
            const isDrawnNowhere = index => (table.has(false, index, cell.y0, cell.y1) || {}).virtual === true;
            cell.isOpen = isDrawnNowhere(cell.column) || isDrawnNowhere(cell.right);
            // The cell's own color, which its text needn't repeat
            for (const letter of cell.letters || []) {
                if (letter.background === cell.bgColor) delete letter.background;
            }
            const all = this.buildLines(cell.letters || []);
            cell.lines = all.filter(own => !own.overlay);
            cell.overlays = all.filter(own => own.overlay);
        }
        measureCells(cells);
        this.findBrokenWords(cells);
        // The lines of text next to each other in the cells show their spacing, not the page's
        const pitchOf = this.pitchesOf(cells.map(cell => cell.lines));
        for (const cell of cells) cell.area = this.cellArea(cell, page.area, pitchOf);
        // Where the sentences of a column go on over lines that all end before its edge, its widest line tells how
        // much room there is, as beside a column nobody drew. One such line can be chance if the edge is drawn, and
        // entries of a word or three are as likely a list: "fazla mesai ücreti" over "yıllık izin ücreti"
        const columnOf = ({ column, right }) => `${column} ${right}`;
        const reaches = new Map();
        for (const cell of cells) {
            if (!reaches.has(columnOf(cell))) reaches.set(columnOf(cell), { x1: -Infinity, turns: [] });
            const own = reaches.get(columnOf(cell));
            own.x1 = Math.max(own.x1, most(cell.lines.map(({ x1 }) => x1)));
            own.turns.push(...cell.lines.slice(1).map((line, i) => [cell.lines[i], line]).filter(([last, line]) => this.goesOn(last, line)));
        }
        for (const own of reaches.values()) own.isShown = own.turns.every(([last, line]) => last.x1 + this.neededRoom(last, line) >= own.x1);
        for (const cell of cells) {
            const { x1, turns, isShown } = reaches.get(columnOf(cell));
            const sentences = turns.filter(([last]) => last.words.length > 3).length;
            // (With no edge drawn, entries that each begin with a capital go on in small letters)
            const isBegun = turns.length > 0 && turns.every(([last]) => last.words.length > 1 && /^\p{Lu}/u.test(last.text));
            if (isShown && (cell.borders.right ? sentences > 1 : sentences > 0 || isBegun)) cell.reach = x1;
        }
        for (const cell of cells) cell.blocks = this.cellBlocks(cell, page);
        this.alignCells(cells);

        // Rows of one height, though their lines were drawn a hair off, are written alike
        const heights = ys.slice(1).map((y, i) => y - ys[i]);
        const level = new Map();
        let lowest = -Infinity;
        for (const height of [...heights].sort((a, b) => a - b)) {
            if (height - lowest > 1) lowest = height;
            level.set(height, lowest);
        }
        const rows = [];
        for (let row = 0; row < rowCount; row++) {
            const parsed = [];
            for (let column = 0; column < columns;) {
                const cell = owner[row][column];
                const isFirst = cell.row === row;
                const spansRows = cell.bottom - cell.row > 1;
                const entry = {
                    type: 'cell', colspan: cell.right - cell.column, bgColor: cell.bgColor, vAlign: cell.vAlign || 'top',
                    borders: cell.borders, blocks: isFirst ? cell.blocks : [{ type: 'paragraph', runs: [] }],
                    box: cell
                };
                if (isFirst) cell.entry = entry;
                if (spansRows && isFirst) entry.vMergeStart = true;
                if (spansRows && !isFirst) entry.vMergeContinue = true;
                parsed.push(entry);
                column = cell.right;
            }
            // The height between its lines, for the empty space the row leaves (see
            // UdfGenerator.rowSpace); a box taller than any signature space is a frame round a page
            rows.push({ type: 'row', cells: parsed, xs, height: Math.min(MOST_ROW_HEIGHT, Math.round(level.get(heights[row]) * 10) / 10) });
        }
        return {
            type: 'table', rows, xs, areaLeft: page.area.left, openEdges: xs.filter((x, i) => table.down[i].rules.every(rule => rule.virtual)), top: table.y0, bottom: table.y1, columnWidths: this.widthsOf(xs), page: page.number,
            isOpenAtTop: isOpenAt(table, true), isOpenAtFoot: isOpenAt(table, false),
            // Rows with no line between them: then a page's end without one says nothing
            hasOpenRows: table.across.slice(1, -1).some(({ rules }) => rules.every(rule => rule.virtual)),
            hasOpenColumns: table.down.length > 2 && table.down.slice(1, -1).every(({ rules }) => rules.every(rule => rule.virtual))
        };
    }

    widthsOf(xs) {
        return xs.slice(1).map((x, i) => Math.round((x - xs[i]) * 10) / 10);
    }

    /**
     * Report a table whose place, width or empty space the UDF keeps only roughly: one narrower than
     * the text, away from the left margin, or with a row its text leaves clearly empty
     */
    reportTable(table, area, page) {
        const { xs } = table;
        const paragraphs = table.rows.flatMap(row => row.cells.flatMap(cell => cell.blocks.filter(block => block.type === 'paragraph')));
        const textHeight = cell => sum(cell.blocks.map(block => (block.type === 'table' ? block.bottom - block.top
            : sum((block.lines || []).map(line => line.size * SINGLE_LINE * (block.lineSpacing || 1))))));
        const isTall = row => row.height > TALL_ROW && row.cells.every(cell => row.height - textHeight(cell) > TALL_ROW / 2);
        if (xs[xs.length - 1] - xs[0] >= (area.right - area.left) * 0.9 && xs[0] - area.left <= MOVED_TABLE && !table.rows.some(isTall)) return;
        const text = paragraphs.map(paragraph => paragraph.runs.map(run => run.text || '').join('')).find(line => line.trim() !== '');
        this.addFinding('pdfTables', text || '', page.number);
    }

    /**
     * The area a cell's text stands in
     * @param {function(number): number} pitchOf - See pitchesOf
     */
    cellArea(cell, pageArea, pitchOf) {
        const { insetLeft = 5.4, insetRight = 5.4 } = cell;
        const area = { ...pageArea, left: cell.x0 + insetLeft, right: cell.x1 - insetRight, middle: null, block: null, justified: false, tight: 0, pitchOf };
        const end = justifiedEnd(cell.lines);
        if (end === null || end > area.right - 1.5) return area;
        return { ...area, right: end, rightIndent: Math.round(area.right - end) };
    }

    /**
     * Find the words and amounts wider than their cells, which a word processor breaks between any two
     * letters without a hyphen, and mark the letters they are broken after (isBroken). Two short words that
     * fill a line each look the same, so letters are joined only where something shows that it is one word.
     */
    findBrokenWords(cells) {
        const lastOf = line => line.words[line.words.length - 1];
        const endsWithSpace = line => Boolean(lastOf(line).chars.at(-1).spaceAfter);
        const known = this.vocabulary ? this.vocabulary.words : new Set();
        const small = text => text.toLocaleLowerCase('tr');
        const vowel = /[aeıioöuüâîû]/;
        // What no word begins with, but "o" and what is borrowed: "plan", "spor". Letters without a vowel can
        // be an abbreviation ("hk.", "kdv", "m²"), if they aren't what a syllable ends with: "Tü" and "rk"
        const isRest = (text, start) => (start.length === 1 ? start !== 'o' && text === start
            : !vowel.test(start) ? start === text && /^[lnr].$/.test(start) && start !== 'lt'
                : /^[^aeıioöuüâîû]{2}/.test(start) && !/^(?:s|.[lr])/.test(start));
        // Short words that stand on a line of their own: "Baba" and "adı"
        const isOwnWord = text => /^(?:ad[ıi]|ve|veya|ile|no|için|gün|ay|yıl|var|yok|tel|hk|vb|vs)$/.test(text);
        // Where a word that ends a line has its space with it, one without it goes on
        const showsSpaces = Boolean(this.vocabulary && this.vocabulary.endsSpaces) || cells.some(({ lines }) => lines.slice(0, -1).some(endsWithSpace));
        const candidates = [];
        for (const cell of cells) {
            const inset = Math.max(cell.insetLeft, cell.insetRight);
            const room = line => cell.x1 - cell.x0 - inset * 2 - (line.x1 - line.x0);
            // No room for one more letter
            // (Where no text shows the margins, they can be wider than usual: a letter alone, which is no word, shows it.
            // So they can in one cell alone, by where both its lines start)
            const isLetter = ({ words: [word] }) => /^\p{Ll}$/u.test(word.text) && word.text !== 'o';
            const setIn = (line, next) => (isLetter(next) && Math.abs(line.x0 - next.x0) <= 0.6 ? Math.max(0, line.x0 - cell.x0 - inset) * 2 : 0);
            const isFull = (line, next) => !endsWithSpace(line) && !LINE_HYPHEN.test(line.text) && next.y - line.y < line.size * 2 &&
                room(line) > -1.5 - Math.abs(cell.insetLeft - cell.insetRight) && room(line) - setIn(line, next) < letterWidth(next.words[0].chars[0]) + (cell.hasMargin || !isLetter(next) ? 0.3 : 5.4);
            const { lines } = cell;
            for (let i = 0; i + 1 < lines.length; i++) {
                let to = i;
                while (to + 1 < lines.length && isFull(lines[to], lines[to + 1])) to++;
                if (to === i) continue;
                // An amount or a date, whole only with all its pieces
                const isWhole = text => /^\d{1,3}(?:(?:\.\d{3})*,\d{2}(?: (?:TL|TRY|USD|EUR|₺))?|(?:\.\d{3})+ (?:TL|TRY|USD|EUR|₺))$/.test(text) ||
                    /^(?:0?[1-9]|[12]\d|3[01])([./])(?:0?[1-9]|1[0-2])\1(?:19|20)\d{2}$/.test(text);
                const joined = lines.slice(i, to + 1).map((_, k, { length }) => lines.slice(i, i + length - k).map(({ text }) => text).join(''));
                const count = joined.length - joined.findIndex(isWhole);
                // (Its rest has room in the cell: "12" over a "5,00" that runs over the edge are two)
                const hasRoom = lines.slice(i + 1, i + count).every(rest => room(rest) > -1.5 - Math.abs(cell.insetLeft - cell.insetRight));
                if (joined.some(isWhole) && hasRoom && count > 1 && !isWhole(lines[i].text) && /[\d.,/]$/.test(lines[i].text)) {
                    for (const line of lines.slice(i, i + count - 1)) lastOf(line).chars.at(-1).isBroken = true;
                    i += count - 2;
                    continue;
                }
                const [line, next] = [lines[i], lines[i + 1]];
                const [end, start] = [line.text, (/^\p{L}+/u.exec(next.words[0].text) || [''])[0]];
                const isOneCase = /^\p{Lu}{2,}$/u.test(end) ? /^\p{Lu}+$/u.test(start) : /^\p{L}*\p{Ll}$/u.test(end) && /^\p{Ll}+$/u.test(start);
                if (line.words.length > 1 || !isOneCase) continue;
                const isKnown = known.has(small(end + start));
                const isLowerRest = /^\p{Ll}+$/u.test(start) && isRest(next.words[0].text, start);
                if (!isKnown && !isLowerRest && (isOwnWord(small(start)) || !vowel.test(small(start)))) continue;
                // A longer rest is as likely a word on a line of its own: "Başvuru" and "tarihi"
                const isShort = start.length < 4 || to > i + 1;
                candidates.push({ cell, line, isShort, isBroken: isKnown || isLowerRest || (showsSpaces && isShort) });
            }
        }
        // A column too narrow for one word is so for others
        const narrow = new Set(candidates.filter(({ isBroken }) => isBroken).map(({ cell }) => cell.column));
        for (const { cell, line, isShort, isBroken } of candidates) if (isBroken || (isShort && narrow.has(cell.column))) lastOf(line).chars.at(-1).isBroken = true;
    }

    /**
     * What a cell holds from the top down: paragraphs, with the empty space between them, pictures
     * and the tables in it; sets the cell's vertical alignment
     */
    cellBlocks(cell, page) {
        const { area, lines } = cell;
        const items = [...this.levelPictures(cell.pictures).map(group => {
            const picture = this.pictureParagraph(group, area);
            return { ...picture, leftIndent: picture.leftIndent > 6 ? picture.leftIndent : 0 };
        }), ...cell.inner].sort((a, b) => a.top - b.top);
        const boxes = [...lines.map(line => ({ top: line.y - line.size * 0.9, bottom: line.y + line.size * 0.25 })), ...items];
        if (boxes.length > 0) {
            const above = least(boxes.map(box => box.top)) - cell.y0;
            const below = cell.y1 - most(boxes.map(box => box.bottom));
            if (above > 5 && Math.abs(above - below) <= Math.max(3, above * 0.35)) cell.vAlign = 'center';
            else if (above > 8 && above > below * 2.5) cell.vAlign = 'bottom';
        }

        for (const line of lines) Object.assign(line, { cellWidth: cell.x1 - cell.x0, cellLines: lines.length, reach: cell.reach });
        this.markTabs(lines, area);
        const blocks = [];
        // A picture or a table parts the text over it from the text under it
        let from = 0;
        for (const item of [...items, null]) {
            const to = item ? lines.findIndex(line => line.y - line.size > Math.min((item.top + item.bottom) / 2, item.top + 12)) : -1;
            const own = lines.slice(from, to < 0 ? lines.length : Math.max(from, to));
            from += own.length;
            // A frame around most of the page can hold columns
            const regions = cell.x1 - cell.x0 > page.width * 0.5 ? this.splitColumns(own, area, page) : [];
            const paragraphs = regions.length > 1 ? this.regionBlocks(regions, page, new Map(), []) : this.paragraphs(own, area, page);
            // (Texts side by side in it can be rows of a table)
            for (const block of paragraphs) blocks.push(block.type === 'paragraph' ? this.cellParagraph(block, cell) : block);
            if (item) blocks.push(item);
        }

        const spaced = [];
        blocks.forEach((block, i) => {
            if (i > 0) this.appendSpace(spaced, blocks[i - 1], block, area, false);
            spaced.push(block);
        });
        this.markTabs(cell.overlays, area);
        for (const paragraph of this.paragraphs(cell.overlays, area, page)) spaced.push(this.cellParagraph(paragraph, cell));
        for (const paragraph of this.turnedParagraphs(cell, page)) spaced.push(paragraph);
        if (!spaced.some(block => block.type === 'paragraph')) {
            spaced.push({ type: 'paragraph', runs: [], markRun: { fontFamily: 'Times New Roman', fontSize: halfPoint(page.area.size) } });
        }
        return spaced;
    }

    /** A paragraph as a cell has it: placed by the cell's sides, or by those of its column in the cell */
    cellParagraph(paragraph, cell) {
        const { area } = paragraph;
        const isColumn = area.left !== cell.area.left || area.right !== cell.area.right;
        const [left, right, insetLeft, insetRight] = isColumn ? [area.left, area.right, 5.4, 5.4] : [cell.x0, cell.x1, cell.insetLeft, cell.insetRight];
        const result = { ...paragraph, spaceBefore: 0 };
        const width = area.right - area.left;
        const [slackLeft, slackRight] = [
            least(paragraph.lines.map(line => line.x0)) - left, right - most(paragraph.lines.map(line => line.x1))];
        if (result.alignment === 'left' && !result.tabStops) {
            // (Lines that begin at one place and end at others fill a cell with wide margins)
            const isLevel = paragraph.lines.some(line => Math.abs((line.x0 - left) - (right - line.x1)) > Math.max(6, width * 0.08));
            if (!isLevel && Math.abs(slackLeft - slackRight) <= Math.max(3, width * 0.04) && slackLeft > insetLeft + 2.6) result.alignment = 'center';
            else if (slackRight <= Math.max(7, insetRight + 1.5) && slackLeft > Math.max(12, width * 0.2) && paragraph.lines.length === 1) result.alignment = 'right';
        }
        // The rest of a value broken between two digits shows how the whole is aligned
        const rest = paragraph.lines[paragraph.lines.length - 1];
        const isBroken = ({ words, text }) => Boolean(words[words.length - 1].chars.at(-1).isBroken) || this.isBrokenValue(text, rest.text, paragraph.lines[0]);
        if (paragraph.lines.length === 2 && rest.x0 > paragraph.lines[0].x0 + SAME_POSITION && isBroken(paragraph.lines[0])) {
            result.alignment = Math.abs(rest.x0 + rest.x1 - left - right) <= rest.size * 0.5 ? 'center' : 'right';
        }
        // The longest line of any text ends where the cell's text does
        if (result.alignment === 'justify' && !isStretched(paragraph.lines, area.right)) result.alignment = 'left';
        if (result.alignment !== 'left' && result.alignment !== 'justify') {
            result.leftIndent = 0;
            delete result.firstLineIndent;
            delete result.rightIndent;
        } else {
            if (result.leftIndent <= 6) result.leftIndent = 0;
            if (area.rightIndent > 6 && !isColumn) result.rightIndent = area.rightIndent;
        }
        // (No text of a cell starts outside its margin)
        if (result.firstLineIndent < 0) result.firstLineIndent = Math.max(result.firstLineIndent, 0 - (result.leftIndent || 0));
        return result;
    }

    /**
     * Align the texts of the cells. Each stands at its cell's left or right margin or in the middle; where
     * no line is drawn beside the cell, or the text fills it, those over and under it and in its row tell.
     * @param {Array<Object>} cells - See cellsOf, with their blocks and `isOpen`, whether a side isn't drawn
     */
    alignCells(cells) {
        const texts = cells.flatMap(cell => cell.blocks
            .filter(({ lines, tabStops, area }) => lines && !tabStops && area && area.left === cell.area.left && area.right === cell.area.right)
            .map(paragraph => ({ cell, paragraph, x0: least(paragraph.lines.map(line => line.x0)), x1: most(paragraph.lines.map(line => line.x1)) })));
        const grouped = keyOf => {
            const groups = new Map();
            for (const text of texts) {
                if (!groups.has(keyOf(text))) groups.set(keyOf(text), []);
                groups.get(keyOf(text)).push(text);
            }
            return [...groups.values()];
        };
        const rangeOf = numbers => most(numbers) - least(numbers);
        for (const column of grouped(({ cell }) => `${cell.column} ${cell.right}`)) {
            // Values of nearly one width are nearly level on both sides: exactly so they are where they are aligned
            // (and the first row's text with them, where no line shows the cells' sides: it may be no heading)
            const ranges = { left: ({ x0 }) => x0, right: ({ x1 }) => x1, center: ({ x0, x1 }) => (x0 + x1) / 2 };
            const exactOf = values => {
                const [exact, ...others] = Object.keys(ranges).map(alignment => ({ alignment, range: rangeOf(values.map(ranges[alignment])) })).sort((a, b) => a.range - b.range);
                const isExact = values.length > 1 && rangeOf(values.map(({ x0, x1 }) => x1 - x0)) > 0.3 &&
                    ((exact.range <= 0.02 && others[0].range > 0.1) || (values.length > 2 && exact.range <= 0.05 && others[0].range > 0.3));
                return isExact ? { values, alignment: exact.alignment } : null;
            };
            const single = column.filter(({ paragraph }) => paragraph.lines.length === 1);
            const exact = (column.every(({ cell }) => cell.isOpen) && exactOf(single)) || exactOf(single.filter(({ cell }) => cell.row > 0));
            const shown = sharedAlignments(column.flatMap(({ paragraph }) => paragraph.lines));
            for (const text of column) {
                const { cell, paragraph: { lines } } = text;
                const byColumn = shown.splice(0, lines.length);
                // The lines of one text show it themselves
                const own = lines.length > 1 ? sharedAlignments(lines).map(found => found && found.alignment) : [];
                const apart = {
                    left: Math.abs(text.x0 - cell.x0 - cell.insetLeft), right: Math.abs(cell.x1 - text.x1 - cell.insetRight),
                    center: Math.abs(text.x0 - cell.x0 - (cell.x1 - text.x1)) / 2
                };
                // (Two lines, one much shorter, are level on one side only)
                const [level, ...uneven] = Object.keys(ranges).map(alignment => ({ alignment, range: rangeOf(lines.map(ranges[alignment])) })).sort((a, b) => a.range - b.range);
                text.isLevel = lines.length === 2 && level.range <= 0.1 && uneven[0].range > 3;
                const [nearest, next] = Object.keys(apart).sort((a, b) => apart[a] - apart[b]);
                text.fits = Object.keys(apart).filter(key => apart[key] <= 1.3);
                const isClear = text.fits.length > 0 && apart[next] - apart[nearest] >= 0.5;
                text.margin = isClear ? nearest : null;
                const [found] = byColumn.every(other => other && other.alignment === byColumn[0].alignment) ? byColumn : [null];
                if (text.isLevel) text.alignment = level.alignment;
                else if (own.length > 0 && own.every(alignment => alignment === own[0] && alignment !== null && alignment !== 'left')) [text.alignment] = own;
                else if (own.filter(alignment => alignment === 'left').length > own.length / 2) text.alignment = 'left';
                // (Texts indented alike can stand in the middle of a cell by chance. That texts away from the
                // right margin end alike is the chance, as with numbers nearly as wide)
                else if (isClear && !cell.isOpen && !(nearest === 'center' && found && found.alignment !== 'right' && found.count > 2)) text.alignment = nearest;
                // An amount that fills its cell begins where the heading does: the column's other values tell more
                else if (found && !found.isSure && text.fits.length === 3) text.shared = found.alignment;
                // What only two texts share can be chance, unless the cell's edges say so too
                else if (found && (found.isSure || !isClear || text.fits.includes(found.alignment))) text.alignment = found.alignment;
                else if (isClear) text.alignment = nearest;
            }
            // A text at its own margin that only happens to end or begin level with texts aligned otherwise isn't aligned with them
            const isAlone = text => !text.isLevel && text.margin && text.alignment && !text.fits.includes(text.alignment) &&
                !column.some(other => other !== text && other.alignment === text.alignment);
            for (const text of column.filter(isAlone)) text.alignment = text.margin;
            // (Those a little further from the margin than the others were read as aligned by themselves)
            const usual = this.sharedOf(column.filter(({ cell }) => cell.row > 0).map(({ alignment, fits, paragraph }) => (
                { alignment: alignment || (fits.length === 0 && paragraph.alignment !== 'left' ? paragraph.alignment : null) })));
            for (const text of column) if (!text.alignment) text.alignment = text.fits.includes(usual) ? usual : text.shared;
            if (exact) for (const text of exact.values) text.alignment = exact.alignment;
        }
        for (const row of grouped(({ cell }) => cell.row)) {
            // (One text beside another says little)
            const usual = row.filter(({ alignment }) => alignment).length > 1 ? this.sharedOf(row) : null;
            for (const text of row) {
                const { cell } = text;
                // (Not where it would move the text)
                const isNear = text.fits.includes(usual) || (cell.isOpen && usual === 'center' && Math.abs(text.x0 - cell.x0 - (cell.x1 - text.x1)) <= 12);
                // A heading that fills its cell says nothing itself: the others beside it tell more than its column
                const isFull = cell.row === 0 && row.length > 3 && text.fits.length === 3;
                if ((!text.alignment || isFull) && isNear) text.alignment = usual;
            }
        }
        for (const { cell, paragraph, alignment, x0 } of texts) {
            // (A justified text's lines end alike, whatever its first one starts at)
            if (!alignment || alignment === paragraph.alignment || (paragraph.alignment === 'justify' && (alignment === 'left' || paragraph.lines.length > 1))) continue;
            const indent = alignment === 'left' ? Math.floor(x0 - cell.area.left) : 0;
            Object.assign(paragraph, { alignment, leftIndent: indent > 6 ? indent : 0 });
            delete paragraph.firstLineIndent;
            if (alignment !== 'left') delete paragraph.rightIndent;
        }
    }

    /** How most of some texts are aligned, of those that show it; or null */
    sharedOf(texts) {
        const known = texts.map(({ alignment }) => alignment).filter(Boolean);
        return ['left', 'center', 'right'].find(alignment => known.filter(other => other === alignment).length > known.length / 2) || null;
    }

    /** The text of a cell that runs up or down the page, written across */
    turnedParagraphs(cell, page) {
        if (!cell.turned) return [];
        const paragraphs = [];
        for (const isUp of [true, false]) {
            // Where the letters stand tells which way they were turned: see placeTurnedText
            const lines = this.buildLines(cell.turned.filter(char => (char.y > 0) === isUp));
            if (lines.length === 0) continue;
            const area = { ...cell.area, left: least(lines.map(line => line.x0)), right: most(lines.map(line => line.x1)), rightIndent: 0 };
            for (const line of lines) this.addFinding('pdfVerticalText', line.text, page.number);
            this.markTabs(lines, area);
            paragraphs.push(...this.paragraphs(lines, area, page).map(paragraph => ({
                ...paragraph, alignment: 'left', leftIndent: 0, firstLineIndent: 0, spaceBefore: 0, lines: undefined, top: cell.y0, bottom: cell.y1 })));
        }
        return paragraphs;
    }

    // ---- Tables over several pages -------------------------------------------------------------

    /**
     * Carry a table on over a page: its rows follow, less the heading rows repeated on each page, and
     * a row the page's end cut in two is put together again
     * @returns {boolean} Whether `next`, at the top of a page, does go on with it
     */
    joinTables(table, next, page) {
        if (this.isSameForm(table, next)) return false;
        // In the next column of text, or on a page whose margins are the other way round, it is the
        // same table where its columns are as wide
        const shift = table.xs[0] - next.xs[0];
        const isMoved = ((table.isInColumn && next.isInColumn) || Math.abs(shift - table.areaLeft + next.areaLeft) <= SAME_POSITION * 1.5) &&
            Math.abs(shift) > SAME_POSITION * 1.5 && table.xs.length === next.xs.length &&
            table.xs.every((x, i) => Math.abs(x - next.xs[i] - shift) <= SAME_POSITION);
        if (isMoved) {
            next.xs = next.xs.map(x => x + shift);
            next.openEdges = next.openEdges.map(x => x + shift);
            for (const box of new Set(next.rows.flatMap(row => row.cells.map(cell => cell.box)))) Object.assign(box, { x0: box.x0 + shift, x1: box.x1 + shift });
        }
        const xs = this.sharedColumns(table, next);
        if (!xs) return false;
        // (As many columns are the same ones, wherever each page's text put the places between them)
        if (table.xs.length !== xs.length) for (const row of table.rows) this.fitColumns(row, xs);
        if (next.xs.length !== xs.length) for (const row of next.rows) this.fitColumns(row, xs);
        Object.assign(table, { xs, columnWidths: this.widthsOf(xs) });

        const heading = this.repeatedRows(table, next);
        if (heading > 0) {
            table.headingRows = heading;
            for (const row of table.rows.slice(0, heading)) row.header = true;
            next.rows.splice(0, heading);
            // What one page left in doubt, the third one with it settles
            if (table.inDoubt) table.rows.splice(table.inDoubt, heading);
            table.inDoubt = null;
        }
        if (table.rows.length > (table.headingRows || 0)) this.joinCutRow(table, next, page);
        this.alignAlike(table, next);
        for (const row of next.rows) table.rows.push(row);
        table.bottom = next.bottom;
        table.isOpenAtFoot = next.isOpenAtFoot;
        table.hasOpenRows = next.hasOpenRows;
        return true;
    }

    /**
     * Texts all as wide as each other don't show how they are aligned: under a page's end, where the heading
     * is missing, those that stand at the very place of the last row's are aligned as it is
     */
    alignAlike(table, next) {
        const last = table.rows[table.rows.length - 1];
        const lineOf = cell => (cell && cell.blocks.length === 1 && cell.blocks[0].lines && cell.blocks[0].lines.length === 1 ? cell.blocks[0].lines[0] : null);
        if (!last || next.rows.some(({ cells }) => cells.length !== last.cells.length)) return;
        last.cells.forEach((cell, i) => {
            const line = lineOf(cell);
            const isThere = row => {
                const own = lineOf(row.cells[i]);
                return own && Math.abs(own.x0 - line.x0) <= 0.6 && Math.abs(own.x1 - line.x1) <= 0.6;
            };
            if (!line || !next.rows.every(isThere)) return;
            for (const row of next.rows) {
                const [paragraph] = row.cells[i].blocks;
                paragraph.alignment = cell.blocks[0].alignment;
                for (const key of ['leftIndent', 'rightIndent', 'firstLineIndent']) {
                    if (cell.blocks[0][key]) paragraph[key] = cell.blocks[0][key];
                    else delete paragraph[key];
                }
            }
        });
    }

    /**
     * The columns two tables share, one at the foot of a page and one at the top of the next: the
     * same, or all of one's among the other's, as a row with a parted cell gives a page more
     * @returns {?Array<number>} The positions between them, or null for tables of their own
     */
    sharedColumns(a, b) {
        const reach = SAME_POSITION * 1.5;
        const isIn = (x, xs) => xs.some(other => Math.abs(other - x) <= reach);
        // An edge nobody drew is solved from each page's own texts, up to a cell's margins apart
        const reachOf = i => (a.openEdges.includes(a.xs[i]) || b.openEdges.includes(b.xs[i]) ? reach * 3 : reach);
        // (Or anywhere between them: a page without the heading, or with dates alone, shows less)
        const isBetweenTexts = i => a.openEdges.includes(a.xs[i]) && b.openEdges.includes(b.xs[i]) && b.rows.every(({ cells }) => cells.every(({ box, blocks }) => blocks.every(({ lines }) =>
            (lines || []).every(line => (box.x0 < b.xs[i] - 1 ? box.x1 > b.xs[i] + 1 || line.x1 < a.xs[i] : line.x0 > a.xs[i])))));
        if (a.xs.length === b.xs.length && a.xs.every((x, i) => Math.abs(x - b.xs[i]) <= reachOf(i) || isBetweenTexts(i))) return a.xs;
        const isAsWide = Math.abs(a.xs[0] - b.xs[0]) <= reach && Math.abs(a.xs[a.xs.length - 1] - b.xs[b.xs.length - 1]) <= reach;
        if (!isAsWide) return null;
        // Where no line parts the columns, each page's own text tells about where they part
        if (a.xs.length === b.xs.length && a.hasOpenColumns && b.hasOpenColumns && !(this.isBoldRow(b.rows[0]) && this.rowText(a.rows[0]) !== this.rowText(b.rows[0]))) {
            const isWithin = ({ rows }, xs) => rows.every(({ cells }) => cells.every(({ box }) => box.lines.every(({ x0, x1 }) => x0 >= xs[box.column] - 1 && x1 <= xs[box.right] + 1)));
            const shared = isWithin(b, a.xs) ? a.xs : isWithin(a, b.xs) ? b.xs : null;
            if (shared) return shared;
        }
        const [few, many] = a.xs.length <= b.xs.length ? [a.xs, b.xs] : [b.xs, a.xs];
        const [first, second] = [a.rows[0], b.rows[0]].map(row => this.rowText(row));
        const isRepeated = /[\p{L}\p{N}]/u.test(first) && first === second;
        // A frame around text has only its sides, as every table has
        if (!isRepeated && (few.length < 3 || !few.every(x => isIn(x, many)))) return null;
        return [...a.xs, ...b.xs.filter(x => !isIn(x, a.xs))].sort((x, y) => x - y);
    }

    /** How much room a table's next row can have needed on the page before: under the heading written again, its own height */
    roomForRow(next, table) {
        const usual = (next.bottom - next.top) / next.rows.length * 1.5;
        const isRepeated = next.rows.length > 1 && /[\p{L}\p{N}]/u.test(this.rowText(next.rows[0])) && table.type === 'table' && this.rowText(table.rows[0]) === this.rowText(next.rows[0]);
        const boxes = next.rows[isRepeated ? 1 : 0].cells.map(({ box }) => box.y1 - box.y0);
        return Math.max(usual, least(boxes) * 1.05);
    }

    /** Whether all of a row's text is bold, as a heading's */
    isBoldRow(row) {
        const lines = row.cells.flatMap(({ box }) => box.lines);
        return lines.length > 0 && lines.every(({ words }) => words.every(({ chars }) => chars.every(char => char.bold)));
    }

    /** Whether both tables are copies of one form, filled in anew on each page: the same labels all the way down */
    isSameForm(table, next) {
        const [labels, others] = [table, next].map(({ rows }) => rows.map(row => this.cellText(row.cells[0])));
        return labels.length > 2 && labels.length === others.length && labels.every((text, i) => /\p{L}{2}/u.test(text) && text === others[i]) && new Set(labels).size === labels.length;
    }

    /** Give the cells of a row the number of columns they span among others */
    fitColumns(row, xs) {
        const indexOf = x => xs.reduce((best, other, i) => (Math.abs(other - x) < Math.abs(xs[best] - x) ? i : best), 0);
        for (const cell of row.cells) cell.colspan = indexOf(cell.box.x1) - indexOf(cell.box.x0);
    }

    cellText(cell) {
        return cell.blocks.map(block => (block.type === 'table' ? block.rows.map(row => this.rowText(row)).join('\n')
            : block.runs.map(run => (run.type === 'image' ? '\uFFFC' : run.text || '')).join(''))).filter(text => text.trim() !== '').join('\n');
    }

    rowText(row) {
        return row.cells.map(cell => this.cellText(cell)).join('\t');
    }

    /** The pictures in some blocks, those in their tables too */
    picturesIn(blocks) {
        return blocks.flatMap(block => (block.type === 'table' ? block.rows.flatMap(row => row.cells.flatMap(cell => this.picturesIn(cell.blocks)))
            : block.runs.filter(run => run.type === 'image').map(run => run.data)));
    }

    /**
     * How many rows at a table's start the next page repeats. A row that is the same on both pages can
     * be data, or photos: leaving it out would lose it, so it has to look like a heading, and where in
     * doubt it is written twice.
     */
    repeatedRows(table, next) {
        const picturesOf = row => row.cells.flatMap(cell => this.picturesIn(cell.blocks)).join('\n');
        const isSame = (a, b) => a.cells.length === b.cells.length && this.rowText(a) === this.rowText(b) && picturesOf(a) === picturesOf(b) &&
            a.cells.every((cell, i) => cell.colspan === b.cells[i].colspan && Boolean(cell.vMergeContinue) === Boolean(b.cells[i].vMergeContinue));
        const isMerged = row => row.cells.some(cell => cell.vMergeContinue);
        const most = Math.min(table.headingRows || Infinity, table.rows.length, next.rows.length - 1);
        let count = 0;
        while (count < most && /[\p{L}\p{N}]/u.test(this.rowText(table.rows[count])) && isSame(table.rows[count], next.rows[count])) count++;
        if (count === 0) return 0;

        // How the rows under them look, and in which columns those have only numbers
        const body = [table, next].flatMap(({ rows }) => rows.slice(count).slice(-30));
        const lookOf = row => {
            const paragraphs = row.cells.flatMap(cell => cell.blocks.filter(block => block.runs && block.runs.some(run => run.type === 'text' && run.text.trim() !== '')));
            const isBold = paragraphs.every(({ runs }) => runs.every(run => run.type !== 'text' || run.text.trim() === '' || run.bold));
            return `${isBold} ${paragraphs.every(({ alignment }) => alignment === 'center')} ${row.cells[0].bgColor} ${row.cells.every(cell => cell.bgColor)}`;
        };
        const columnsOf = row => {
            let column = 0;
            return row.cells.map(cell => ({ column: (column += cell.colspan) - cell.colspan, text: cell.colspan > 1 ? '' : this.cellText(cell) })).filter(({ text }) => text !== '');
        };
        const isNumber = text => /\p{N}/u.test(text) && !/\p{L}{4}/u.test(text);
        const texts = body.flatMap(columnsOf);
        const isNumeric = (column, isIt = isNumber) => {
            const own = texts.filter(entry => entry.column === column);
            return own.length > 0 && own.filter(({ text }) => isIt(text)).length > own.length * 0.8;
        };
        const [first] = table.rows;
        const isOwnLook = body.filter(row => lookOf(row) === lookOf(first)).length < body.length * 0.2;
        const isPlain = row => !/\p{N}/u.test(this.rowText(row));
        const isHeading = (row, i) => i < (table.headingRows || 0) || (i > 0 && isMerged(row)) || (isOwnLook && lookOf(row) === lookOf(first)) ||
            // Not what the rows under it say too
            columnsOf(row).some(({ column, text }) => !/\p{N}/u.test(text) && isNumeric(column, i === 0 ? other => /\p{N}/u.test(other) : isNumber) && !texts.some(other => other.column === column && other.text === text)) ||
            // A title over all columns, and under one the first row with all of them names them
            (isPlain(row) && (row.cells.length === 1 ? body.some(({ cells }) => cells.length > 1) : i > 0 && table.rows.slice(0, i).every(({ cells }) => cells.some(cell => cell.colspan > 1))));
        const certain = table.rows.slice(0, count).map(isHeading);
        // Over a heading's rows the first one without numbers is of it, though it doesn't tell by itself
        const end = certain.findIndex((is, i) => !is && !(i === 0 && isPlain(first) && certain[1]));
        if (end === 0 && isPlain(first) && count === 1) {
            const { inDoubt } = table;
            if (inDoubt && table.rows[inDoubt] && isSame(table.rows[inDoubt], first)) return 1;
            table.inDoubt = table.rows.length;
        }
        if (end >= 0) count = end;
        // Not in the middle of cells merged down
        while (count > 0 && next.rows[count] && isMerged(next.rows[count])) count--;
        return count;
    }

    /**
     * Put the two parts of a row together that the end of a page cut: the next page's first row goes
     * into the last one where its text carries on that row's sentences, or where the page has no line
     * between them and only some of its cells go on. Where in doubt, they stay two rows.
     */
    joinCutRow(table, next, page) {
        const [above, below] = [table.rows[table.rows.length - 1], next.rows[0]];
        if (!below || above.cells.length !== below.cells.length || above.cells.some((cell, i) => cell.colspan !== below.cells[i].colspan)) return;
        const pairs = above.cells.map((cell, i) => ({ cell: cell.box.entry, own: cell, other: below.cells[i], text: this.cellText(below.cells[i]) }));
        const carriesOn = ({ cell, other }) => {
            const last = cell.blocks[cell.blocks.length - 1];
            const first = other.blocks[0];
            const [end, start] = [last, first].map(block => (block.runs || []).map(run => run.text || '').join(''));
            // A number under a number is the next row's
            return this.runsOnInto(last, first) && !/[.:;!?]\s*$/.test(end) && (/^[\p{Ll}(]/u.test(start) || (/^\p{N}/u.test(start) && !/\p{N}\s*$/u.test(end)));
        };
        const written = pairs.filter(({ text }) => text !== '');
        const filled = pairs.filter(({ cell }) => this.cellText(cell) !== '');
        // Text that fills one line of its cell on both pages can be two rows of a narrow column
        const isLong = ({ cell, other }) => [cell, other].some(({ blocks }) => blocks.some(({ lines }) => lines && lines.length > 1));
        // (A sentence that goes on is a row's rest too where its label isn't written again)
        const isUnlabelled = filled.includes(pairs[0]) && !written.includes(pairs[0]) && !above.cells[0].vMergeStart && !above.cells[0].vMergeContinue &&
            written.every(({ cell, other }) => {
                const { lines } = cell.blocks[cell.blocks.length - 1];
                if (!lines || lines[0].words.length < 2) return false;
                // Two words can be an entry of their own, unless the next one had no room beside them
                const [end, [start]] = [lines[lines.length - 1], other.blocks[0].lines || []];
                return lines[0].words.length > 2 || (written.length === 1 && Boolean(start) && /^\p{Ll}/u.test(start.text) && end.x1 + this.neededRoom(end, start) >= cell.box.area.right - 1.5);
            });
        // A new sentence goes on there too, where every other row has a label
        const isProse = text => text.split(/\s+/).length > 4;
        const others = [...table.rows, ...next.rows].filter(row => row !== below);
        const isAlwaysFilled = k => others.length > 2 && filled.includes(pairs[k]) && !written.includes(pairs[k]) &&
            others.every(({ cells }) => !cells[k] || cells[k].vMergeContinue || this.cellText(cells[k]) !== '');
        const isOnlyRest = isAlwaysFilled(0) && !above.cells[0].vMergeStart && !above.cells[0].vMergeContinue && !below.cells[0].vMergeStart &&
            written.every(({ cell, text }) => isProse(text) && isProse(this.cellText(cell)));
        // or a name, whose next word had no room beside the last
        const isBrokenName = written.length === 1 && isAlwaysFilled(0) && !above.cells[0].vMergeStart && !above.cells[0].vMergeContinue && !below.cells[0].vMergeStart && written.every(({ cell, other }) => {
            const [last, first] = [cell.blocks[cell.blocks.length - 1], other.blocks[0]];
            const [end] = (last.lines || []).slice(-1);
            const [start] = first.lines || [];
            return Boolean(end && start) && this.runsOnInto(last, first) && end.words.length > 1 && /\p{L}$/u.test(end.text) && /^\p{L}/u.test(start.text) && end.x1 + this.neededRoom(end, start) >= cell.box.area.right - 1.5;
        });
        // Nor is a row begun where a sentence of several lines has no end yet and a cell that all others fill is done
        const isUnfinished = pairs.some((_, k) => isAlwaysFilled(k)) && written.every(({ cell, other, text }) => {
            const { lines, runs } = cell.blocks[cell.blocks.length - 1];
            return Boolean(lines) && lines.length > 1 && lines[0].words.length > 2 && /[\p{L},]\s*$/u.test(runs.map(run => run.text || '').join('')) &&
                isProse(text) && this.runsOnInto(cell.blocks[cell.blocks.length - 1], other.blocks[0]);
        });
        const isCut = written.length > 0 && (isOnlyRest || isBrokenName || isUnfinished || (written.every(carriesOn) && (isUnlabelled || written.some(isLong))));
        // Without a line at the page's end, the rows' other lines tell that a row goes on, if its
        // first text isn't followed by another one
        const isOpen = table.isOpenAtFoot && next.isOpenAtTop && !table.hasOpenRows && !next.hasOpenRows && written.length > 0 && written.every(pair => filled.includes(pair)) &&
            (written.some(carriesOn) || (written.length < filled.length && !written.includes(filled[0])));
        const append = ({ cell, other }) => {
            const last = cell.blocks[cell.blocks.length - 1];
            const blocks = [...other.blocks];
            if (this.runsOnInto(last, blocks[0])) cell.blocks[cell.blocks.length - 1] = this.joinParagraphs(last, blocks.shift(), page);
            cell.blocks.push(...blocks);
        };
        if (isCut || isOpen) {
            written.forEach(append);
            above.height = Math.min(MOST_ROW_HEIGHT, above.height + below.height);
            above.cells.forEach((cell, i) => {
                cell.borders = { ...cell.borders, bottom: below.cells[i].borders.bottom };
                // What is merged further down is so with this row now
                if (below.cells[i].vMergeStart && !cell.vMergeStart && !cell.vMergeContinue) cell.vMergeStart = true;
                for (const row of next.rows) for (const later of row.cells) if (later.box === below.cells[i].box) later.box = cell.box;
            });
            next.rows.shift();
            return;
        }
        // Cells merged down go on where the next page has them merged too, with no text or the rest of it
        for (const pair of pairs) {
            const { cell, own, other, text } = pair;
            const isMerged = own.vMergeStart || own.vMergeContinue;
            // A number alone is the first row's under a heading merged down
            if (!isMerged || !(text === '' ? other.vMergeStart : carriesOn(pair) && /\p{L}/u.test(text))) continue;
            if (text !== '') append(pair);
            const { box } = other;
            for (const row of next.rows) {
                for (const later of row.cells) {
                    if (later.box !== box) continue;
                    Object.assign(later, { vMergeContinue: true, vMergeStart: false, blocks: [{ type: 'paragraph', runs: [] }], box: own.box });
                }
            }
        }
    }

    /**
     * Write a box around more text than half a page with a row for each paragraph and no line between
     * them, so that it can go on over a page even if the editor keeps a row whole. A paragraph that is
     * as long by itself is written without the box.
     */
    partTallBoxes(elements) {
        const lettersOf = block => (block.type === 'table' ? sum(block.rows.map(row => this.rowText(row).length)) : sum(block.runs.map(run => (run.text || '').length)));
        const heightOf = block => {
            if (block.type === 'table') return block.bottom - block.top;
            const pictures = most(block.runs.filter(run => run.type === 'image').map(run => run.height), 0);
            return (block.spaceBefore || 0) + pictures + sum((block.lines || []).map(line => line.size * SINGLE_LINE * (block.lineSpacing || 1)));
        };
        const isTall = blocks => sum(blocks.map(lettersOf)) > MOST_BOX_TEXT || sum(blocks.map(heightOf)) > MOST_BOX_HEIGHT;
        return elements.flatMap(element => {
            if (element.type !== 'table' || element.xs.length !== 2) return [element];
            const isLong = ({ header, cells: [cell] }) => !header && isTall(cell.blocks);
            if (!element.rows.some(isLong)) return [element];
            const parts = [];
            let rows = [];
            const close = () => {
                if (rows.length > 0) parts.push({ ...element, rows });
                rows = [];
            };
            for (const row of element.rows) {
                if (!isLong(row)) {
                    rows.push(row);
                    continue;
                }
                const [cell] = row.cells;
                const { height, ...own } = row;
                // What stays in the box, from one paragraph too long for it to the next
                let run = [];
                const closeRun = () => {
                    run.forEach((block, i) => rows.push({
                        ...own, cells: [{ ...cell, vAlign: 'top', blocks: [block], borders: { ...cell.borders, ...(i > 0 ? { top: null } : {}), ...(i < run.length - 1 ? { bottom: null } : {}) } }]
                    }));
                    run = [];
                };
                for (const block of cell.blocks) {
                    if (block.type === 'table' || !isTall([block])) {
                        run.push(block);
                        continue;
                    }
                    closeRun();
                    close();
                    parts.push(block);
                    this.addFinding('pdfDrawings', block.runs.map(({ text }) => text || '').join(''), element.page);
                }
                closeRun();
            }
            close();
            return parts;
        });
    }

    // ---- Pictures and the finished document ----------------------------------------------------

    imageRun(picture, scale = 1) {
        return { type: 'image', data: picture.data, width: halfPoint(boxWidth(picture) * scale), height: halfPoint(boxHeight(picture) * scale) };
    }

    /**
     * Gather pictures that stand level with each other, side by side
     * @returns {Array<Array<Object>>} Groups, from the top down, each from left to right
     */
    levelPictures(pictures) {
        const groups = [];
        for (const picture of [...pictures].sort((a, b) => a.y0 - b.y0)) {
            const group = groups.find(others => others.every(other => (other.x1 <= picture.x0 + 1 || other.x0 >= picture.x1 - 1) &&
                Math.min(other.y1, picture.y1) - Math.max(other.y0, picture.y0) > Math.min(boxHeight(other), boxHeight(picture)) * 0.6 &&
                Math.max(boxHeight(other), boxHeight(picture)) < Math.min(boxHeight(other), boxHeight(picture)) * 3));
            if (group) group.push(picture);
            else groups.push([picture]);
        }
        return groups.map(group => group.sort((a, b) => a.x0 - b.x0));
    }

    /** A paragraph holding a picture, or several side by side at tab stops, placed across the page as they were */
    pictureParagraph(group, area) {
        const width = area.right - area.left;
        const picture = { ...group.reduce(unionBoxes), data: group[0].data };
        const scale = Math.min(1, width / boxWidth(picture));
        const paragraph = {
            type: 'paragraph', alignment: 'left', top: picture.y0, bottom: picture.y1, runs: [this.imageRun(group[0], scale)]
        };
        if (group.length > 1) {
            const start = scale === 1 ? Math.max(0, Math.round(picture.x0 - area.left)) : 0;
            if (start > 8) paragraph.leftIndent = start;
            paragraph.tabStops = group.slice(1).map(other => ({
                position: Math.round(((paragraph.leftIndent || 0) + (other.x0 - picture.x0) * scale) * 10) / 10, alignment: 0, leader: 0 }));
            paragraph.positionalTabStops = true;
            for (const other of group.slice(1)) paragraph.runs.push({ type: 'tab' }, this.imageRun(other, scale));
            return paragraph;
        }
        const [before, after] = [picture.x0 - area.left, area.right - picture.x1];
        if (scale === 1 && before > 8) {
            if (Math.abs(before - after) <= 6) paragraph.alignment = 'center';
            else if (after <= 4) paragraph.alignment = 'right';
            else paragraph.leftIndent = Math.round(before);
        }
        return paragraph;
    }

    /**
     * The widths of a table's columns, with room for each column's longest word: the editor keeps a
     * margin at both sides of a cell, for which other programs leave less, and would break an amount or
     * a date in two. What a column gains the others give, first those whose lines have more room than they need.
     * @param {number} space - The width the table can take, to which a wider one is scaled
     * @returns {number[]} As they were, where all words fit
     */
    roomyWidths({ rows, columnWidths }, space) {
        const total = sum(columnWidths);
        const scale = Math.min(1, space / total);
        const widths = columnWidths.map(width => width * scale);
        const [needed, usual, kept] = Array.from({ length: 3 }, () => widths.map(() => 0));
        for (const { cells } of rows) {
            let column = 0;
            for (const { colspan = 1, blocks } of cells) {
                for (const { type, lines, runs = [], leftIndent = 0 } of colspan === 1 && blocks || []) {
                    // A picture or a table in a cell keeps the room it has
                    const picture = most(runs.filter(run => run.type === 'image').map(run => run.width + leftIndent + CELL_ROOM), 0);
                    kept[column] = Math.max(kept[column], Math.min(widths[column], type === 'table' ? Infinity : picture));
                    if (type !== 'paragraph') continue;
                    for (const line of lines || []) {
                        // (A blank to fill in can go on in the next line)
                        const written = line.words.filter(word => /[^\s._…·‥]/.test(word.text));
                        if (written.length === 0) continue;
                        const room = CELL_ROOM + leftIndent;
                        needed[column] = Math.max(needed[column], room + most(written.map(word => word.x1 - word.x0)));
                        usual[column] = Math.max(usual[column], room + line.x1 - line.x0);
                    }
                }
                column += colspan;
            }
        }
        const lacks = widths.map((width, i) => Math.max(0, needed[i] - width));
        if (!lacks.some(lack => lack > 0)) return columnWidths;
        const found = widths.map((width, i) => width + lacks[i]);
        let missing = sum(lacks);
        for (const wanted of [usual, needed]) {
            const spare = found.map((width, i) => (lacks[i] > 0 ? 0 : Math.max(0, width - Math.max(wanted[i], needed[i], kept[i]))));
            const taken = Math.min(1, missing / (sum(spare) || Infinity));
            spare.forEach((own, i) => { found[i] -= own * taken; });
            missing -= sum(spare) * taken;
        }
        // Where the others have too little to give, all that lack room get a part of it
        const share = missing / sum(lacks);
        return found.map((width, i) => Math.round((width - lacks[i] * share) * 10) / 10);
    }

    /**
     * Leave out what only the parser used, and size what comes from larger pages to the paper written:
     * pages that are pictures, pictures, and the places of tabs and indents
     */
    finishElement(element, pageSetup, isInCell = false) {
        if (element.type === 'pageBreak') return element;
        const paperHeight = pageSetup.landscape ? A4_POINTS[0] : A4_POINTS[1];
        const textWidth = (pageSetup.landscape ? A4_POINTS[1] : A4_POINTS[0]) - pageSetup.leftMargin - pageSetup.rightMargin;
        // The line a picture stands on needs some room below it
        const height = paperHeight - pageSetup.topMargin - pageSetup.bottomMargin - 16;
        if (element.type === 'pagePicture') {
            const { picture } = element.page;
            const paper = pageSetup.landscape ? [A4_POINTS[1], A4_POINTS[0]] : A4_POINTS;
            const room = [paper[0] - pageSetup.leftMargin - pageSetup.rightMargin - 1,
                height];
            const scale = Math.min(1, room[0] / boxWidth(picture), room[1] / boxHeight(picture));
            return {
                type: 'paragraph', alignment: 'center',
                runs: [{ type: 'image', data: picture.data, width: Math.floor(boxWidth(picture) * scale), height: Math.floor(boxHeight(picture) * scale) }]
            };
        }
        if (element.type === 'table') {
            return {
                type: 'table', columnWidths: this.roomyWidths(element, isInCell ? Infinity : textWidth),
                rows: element.rows.map(({ xs, ...row }) => ({
                    ...row,
                    cells: row.cells.map(({ box, blocks, ...cell }) => {
                        const finished = blocks.map(block => this.finishElement(block, pageSetup, true));
                        const isNested = finished.some(({ type }) => type === 'table');
                        return { ...cell, paragraphs: finished.filter(({ type }) => type === 'paragraph'), ...(isNested ? { blocks: finished } : {}) };
                    })
                }))
            };
        }
        const { lines, part, top, bottom, area, page, sourceWidth, ...paragraph } = element;
        const share = sourceWidth > textWidth * 1.02 ? textWidth / sourceWidth : 1;
        if (share < 1) {
            for (const key of ['leftIndent', 'rightIndent', 'firstLineIndent']) if (paragraph[key]) paragraph[key] = Math.round(paragraph[key] * share);
            if (paragraph.tabStops) paragraph.tabStops = paragraph.tabStops.map(stop => ({ ...stop, position: Math.round(stop.position * share * 10) / 10 }));
        }
        const images = paragraph.runs.filter(run => run.type === 'image');
        const tallest = most(images.map(run => run.height), 0);
        const widest = sum(images.map(run => run.width));
        const scale = Math.min(isInCell ? share : 1, tallest > height ? height / tallest : 1, widest > textWidth ? textWidth / widest : 1);
        if (images.length === 0 || scale === 1) return paragraph;
        return {
            ...paragraph,
            runs: paragraph.runs.map(run => (run.type === 'image' ? { ...run, width: halfPoint(run.width * scale), height: halfPoint(run.height * scale) } : run))
        };
    }

    /** Report the fonts whose name the PDF doesn't give, with the one written instead */
    reportFonts(pages) {
        const reported = new Set();
        for (const page of pages) {
            for (const { font } of page.chars) {
                if (font.known || reported.has(font.id)) continue;
                reported.add(font.id);
                this.addFinding('pdfFonts', `${font.name || '?'} → ${font.family}`);
            }
        }
    }
}
