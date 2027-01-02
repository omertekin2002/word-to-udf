/**
 * Main Application Logic
 * Handles UI interactions and orchestrates the conversion process
 */

// The file types converted, and the message for a file of each that can't be read and has no more
// particular one in PARSE_FAILURE_KEYS
const SOURCE_TYPE_KEYS = {
    docx: 'error.parse',
    pdf: 'error.pdfParse'
};

// Messages for the parse failures DocxParser and PdfParser tell apart with error.code
const PARSE_FAILURE_KEYS = {
    corrupt: 'error.corrupt',
    embeddedOnly: 'error.embeddedOnly',
    encrypted: 'error.encrypted',
    legacyDoc: 'error.legacyDoc',
    tooLarge: 'error.tooLarge',
    pdfCorrupt: 'error.pdfCorrupt',
    pdfEncrypted: 'error.pdfEncrypted',
    pdfProtected: 'error.pdfProtected',
    pdfLibrary: 'error.pdfLibrary',
    pdfTooLarge: 'error.pdfTooLarge'
};

// Messages for files refused by their extension that say what the file is and how to get a
// .docx from it. The file isn't read: a .doc renamed to .docx is caught by the parser instead.
const REFUSED_TYPE_KEYS = {
    doc: 'error.legacyDoc',
    docm: 'error.otherWordFormat',
    dot: 'error.otherWordFormat',
    dotm: 'error.otherWordFormat',
    dotx: 'error.otherWordFormat',
    odt: 'error.otherTextFormat',
    rtf: 'error.otherTextFormat',
    udf: 'error.alreadyUdf'
};

/** Whether a file is of a type the page converts, going by its name */
function isConvertible(filename) {
    return Object.prototype.hasOwnProperty.call(SOURCE_TYPE_KEYS, getFileExtension(filename));
}

/**
 * The error for a file that isn't a .docx or .pdf: a specific one for the formats in
 * REFUSED_TYPE_KEYS (any case), the generic error.invalidType for anything else
 * @param {string} filename
 * @returns {string} An i18n key
 */
function refusedTypeKey(filename) {
    const extension = filename.includes('.') ? getFileExtension(filename) : '';
    return Object.prototype.hasOwnProperty.call(REFUSED_TYPE_KEYS, extension) ? REFUSED_TYPE_KEYS[extension] : 'error.invalidType';
}

// Messages for the conversion findings DocxParser and PdfParser (pdf...) report, by finding code
const FINDING_KEYS = {
    damagedParts: 'notes.damagedParts',
    headersFooters: 'notes.headersFooters',
    pageNumbers: 'notes.pageNumbers',
    headerFooterOnEveryPage: 'notes.headerFooterOnEveryPage',
    comments: 'notes.comments',
    hiddenText: 'notes.hiddenText',
    coveredText: 'notes.coveredText',
    clippedText: 'notes.clippedText',
    sameColorText: 'notes.sameColorText',
    doubtfulText: 'notes.doubtfulText',
    tinyText: 'notes.tinyText',
    nestedTables: 'notes.nestedTables',
    missingImage: 'notes.missingImage',
    unsupportedImage: 'notes.unsupportedImage',
    damagedImage: 'notes.damagedImage',
    croppedImages: 'notes.croppedImages',
    rotatedImages: 'notes.rotatedImages',
    pictureEffects: 'notes.pictureEffects',
    unconvertedDrawing: 'notes.unconvertedDrawing',
    groupedDrawings: 'notes.groupedDrawings',
    shrunkImages: 'notes.shrunkImages',
    notesMoved: 'notes.notesMoved',
    endnotesMoved: 'notes.endnotesMoved',
    noteNumbering: 'notes.noteNumbering',
    noteRestarts: 'notes.noteRestarts',
    noteTables: 'notes.noteTables',
    lineSpacing: 'notes.lineSpacing',
    tabStops: 'notes.tabStops',
    positionalTabs: 'notes.positionalTabs',
    marginIndents: 'notes.marginIndents',
    rightToLeft: 'notes.rightToLeft',
    symbols: 'notes.symbols',
    tableBorders: 'notes.tableBorders',
    tablePlacement: 'notes.tablePlacement',
    tableWidth: 'notes.tableWidth',
    tableStyleConditional: 'notes.tableStyleConditional',
    rowHeights: 'notes.rowHeights',
    rowPageBreaks: 'notes.rowPageBreaks',
    cellLayout: 'notes.cellLayout',
    tableShading: 'notes.tableShading',
    verticalText: 'notes.verticalText',
    equations: 'notes.equations',
    embeddedContent: 'notes.embeddedContent',
    trackedChanges: 'notes.trackedChanges',
    sectionLayout: 'notes.sectionLayout',
    paperSize: 'notes.paperSize',
    pageDecorations: 'notes.pageDecorations',
    pageLayout: 'notes.pageLayout',
    subscript: 'notes.subscript',
    doubleStrikethrough: 'notes.doubleStrikethrough',
    underlineStyles: 'notes.underlineStyles',
    listMarkers: 'notes.listMarkers',
    listNumbersAsText: 'notes.listNumbersAsText',
    listMarkerFormatting: 'notes.listMarkerFormatting',
    paragraphBorders: 'notes.paragraphBorders',
    paragraphShading: 'notes.paragraphShading',
    paragraphBoxes: 'notes.paragraphBoxes',
    textFrames: 'notes.textFrames',
    textBoxes: 'notes.textBoxes',
    floatingImages: 'notes.floatingImages',
    dropCaps: 'notes.dropCaps',
    joinedParagraphs: 'notes.joinedParagraphs',
    characterSpacing: 'notes.characterSpacing',
    characterBorders: 'notes.characterBorders',
    textEffects: 'notes.textEffects',
    hyperlinks: 'notes.hyperlinks',
    formFields: 'notes.formFields',
    placeholderText: 'notes.placeholderText',
    mergeFields: 'notes.mergeFields',
    fieldResults: 'notes.fieldResults',
    fieldNumbering: 'notes.fieldNumbering',
    emptyFields: 'notes.emptyFields',
    boundControls: 'notes.boundControls',
    underlinedTabs: 'notes.underlinedTabs',
    phoneticGuides: 'notes.phoneticGuides',
    unrecognizedContent: 'notes.unrecognizedContent',
    pdfXfaForm: 'notes.pdfXfaForm',
    pdfLostPages: 'notes.pdfLostPages',
    pdfUncountedPages: 'notes.pdfUncountedPages',
    pdfDamagedPages: 'notes.pdfDamagedPages',
    pdfMissingText: 'notes.pdfMissingText',
    pdfLostPictures: 'notes.pdfLostPictures',
    pdfFormFields: 'notes.pdfFormFields',
    pdfCoveredText: 'notes.pdfCoveredText',
    pdfWhiteText: 'notes.pdfWhiteText',
    pdfCutText: 'notes.pdfCutText',
    pdfFadedText: 'notes.pdfFadedText',
    pdfScannedPages: 'notes.pdfScannedPages',
    pdfUnreadableText: 'notes.pdfUnreadableText',
    pdfUnreadableLines: 'notes.pdfUnreadableLines',
    pdfCrossedText: 'notes.pdfCrossedText',
    pdfFigureText: 'notes.pdfFigureText',
    pdfSymbols: 'notes.pdfSymbols',
    pdfTinyText: 'notes.pdfTinyText',
    pdfBarcodes: 'notes.pdfBarcodes',
    pdfTurkishLetters: 'notes.pdfTurkishLetters',
    pdfLetterOrder: 'notes.pdfLetterOrder',
    pdfSignature: 'notes.pdfSignature',
    pdfPageNumberWritten: 'notes.pdfPageNumberWritten',
    pdfPageNumbers: 'notes.pdfPageNumbers',
    pdfRotatedText: 'notes.pdfRotatedText',
    pdfOverlaps: 'notes.pdfOverlaps',
    pdfDrawings: 'notes.pdfDrawings',
    pdfComments: 'notes.pdfComments',
    pdfAttachments: 'notes.pdfAttachments',
    pdfLinks: 'notes.pdfLinks',
    pdfHyphenation: 'notes.pdfHyphenation',
    pdfFractions: 'notes.pdfFractions',
    pdfLineNumbers: 'notes.pdfLineNumbers',
    pdfLayout: 'notes.pdfLayout',
    pdfHeadersFooters: 'notes.pdfHeadersFooters',
    pdfVaryingHeaders: 'notes.pdfVaryingHeaders',
    pdfBlankPages: 'notes.pdfBlankPages',
    pdfFootnotes: 'notes.pdfFootnotes',
    pdfColumns: 'notes.pdfColumns',
    pdfPageSetup: 'notes.pdfPageSetup',
    pdfTables: 'notes.pdfTables',
    pdfPicturePlacement: 'notes.pdfPicturePlacement',
    pdfVerticalText: 'notes.pdfVerticalText',
    pdfDropCaps: 'notes.pdfDropCaps',
    pdfFonts: 'notes.pdfFonts',
    pdfSubscript: 'notes.pdfSubscript'
};

// How much each finding matters to the reader, ranked as the conversion receipt is: `content` when
// text or content was left out or changed (what the court reads), `layout` when structure or
// layout changed, `formatting` when formatting was approximated. The notes list the tiers in
// NOTE_TIERS order. A code missing here is shown with `content`, so a new finding is never
// listed lower than it may belong.
const FINDING_TIERS = {
    damagedParts: 'content',
    headersFooters: 'content',
    // Its words and the total go, and it may stand elsewhere
    pageNumbers: 'content',
    comments: 'content',
    hiddenText: 'content',
    // Text or a part of a picture a shape hid in Word, which the UDF shows
    coveredText: 'content',
    clippedText: 'content',
    sameColorText: 'content',
    // Text that may not have been seen in Word, which the UDF shows
    doubtfulText: 'content',
    tinyText: 'content',
    missingImage: 'content',
    unsupportedImage: 'content',
    damagedImage: 'content',
    croppedImages: 'content',
    unconvertedDrawing: 'content',
    // A group's lines and shapes are left out, and its pictures no longer sit together
    groupedDrawings: 'content',
    equations: 'content',
    embeddedContent: 'content',
    trackedChanges: 'content',
    formFields: 'content',
    placeholderText: 'content',
    // A merge template's «field names», or one previewed record's data, read as ordinary text
    mergeFields: 'content',
    fieldResults: 'content',
    fieldNumbering: 'content',
    emptyFields: 'content',
    // The text of the document's data store, in place of the text the control showed
    boundControls: 'content',
    phoneticGuides: 'content',
    unrecognizedContent: 'content',
    hyperlinks: 'content',
    symbols: 'content',
    noteNumbering: 'content',
    noteRestarts: 'content',
    // The list's number text, such as "MADDE 1:" or "(1)", can change, like noteNumbering's
    listMarkers: 'content',
    headerFooterOnEveryPage: 'layout',
    nestedTables: 'layout',
    notesMoved: 'layout',
    endnotesMoved: 'layout',
    noteTables: 'layout',
    lineSpacing: 'layout',
    tabStops: 'layout',
    // The text after a positional tab may not line up where Word aligns it
    positionalTabs: 'layout',
    // The markers read as in Word; only the automatic list is gone
    listNumbersAsText: 'layout',
    // The paragraph's lines may wrap differently once it no longer reaches into the margin
    marginIndents: 'layout',
    // Tabs, first lines and mixed words run from the left in the UDF
    rightToLeft: 'layout',
    tablePlacement: 'layout',
    tableWidth: 'layout',
    tableStyleConditional: 'layout',
    rowHeights: 'layout',
    rowPageBreaks: 'layout',
    cellLayout: 'layout',
    // Shading Word draws behind a table's or a row's cells, left out
    tableShading: 'layout',
    verticalText: 'layout',
    sectionLayout: 'layout',
    paperSize: 'layout',
    pageLayout: 'layout',
    textFrames: 'layout',
    textBoxes: 'layout',
    floatingImages: 'layout',
    dropCaps: 'layout',
    joinedParagraphs: 'layout',
    rotatedImages: 'layout',
    // Whole and in proportion, but its small print may be hard to read
    shrunkImages: 'layout',
    tableBorders: 'formatting',
    subscript: 'formatting',
    doubleStrikethrough: 'formatting',
    underlineStyles: 'formatting',
    // The line of an underlined tab is drawn with spaces, and may be a little shorter
    underlinedTabs: 'formatting',
    listMarkerFormatting: 'formatting',
    paragraphBorders: 'formatting',
    paragraphShading: 'formatting',
    // The text is now in a table's cells
    paragraphBoxes: 'layout',
    characterSpacing: 'formatting',
    characterBorders: 'formatting',
    textEffects: 'formatting',
    pageDecorations: 'formatting',
    pictureEffects: 'formatting',
    pdfXfaForm: 'content',
    pdfLostPages: 'content',
    pdfUncountedPages: 'content',
    pdfDamagedPages: 'content',
    pdfMissingText: 'content',
    pdfLostPictures: 'content',
    pdfFormFields: 'content',
    pdfCoveredText: 'content',
    pdfWhiteText: 'content',
    pdfCutText: 'content',
    pdfFadedText: 'content',
    pdfScannedPages: 'content',
    pdfUnreadableText: 'content',
    pdfUnreadableLines: 'content',
    pdfCrossedText: 'content',
    pdfFigureText: 'content',
    pdfSymbols: 'content',
    pdfTinyText: 'content',
    // A picture of the bars; its number is no longer text
    pdfBarcodes: 'content',
    pdfTurkishLetters: 'content',
    pdfLetterOrder: 'content',
    pdfSignature: 'content',
    pdfPageNumberWritten: 'content',
    pdfPageNumbers: 'content',
    pdfRotatedText: 'content',
    pdfOverlaps: 'content',
    pdfDrawings: 'content',
    pdfComments: 'content',
    pdfAttachments: 'content',
    pdfLinks: 'content',
    pdfHyphenation: 'content',
    pdfFractions: 'content',
    pdfLineNumbers: 'content',
    pdfLayout: 'layout',
    pdfHeadersFooters: 'layout',
    pdfVaryingHeaders: 'layout',
    pdfBlankPages: 'layout',
    pdfFootnotes: 'layout',
    pdfColumns: 'layout',
    pdfPageSetup: 'layout',
    pdfTables: 'layout',
    pdfPicturePlacement: 'layout',
    pdfVerticalText: 'layout',
    pdfDropCaps: 'formatting',
    pdfFonts: 'formatting',
    pdfSubscript: 'formatting'
};

// The tiers, in the order the notes list them, with the heading each group of notes gets
const NOTE_TIERS = [
    { tier: 'content', key: 'notes.tierContent' },
    { tier: 'layout', key: 'notes.tierLayout' },
    { tier: 'formatting', key: 'notes.tierFormatting' }
];

/**
 * The tier a finding's note is listed under: its FINDING_TIERS entry, else `content`
 * @param {string} code
 * @returns {string} One of NOTE_TIERS' tiers
 */
function findingTier(code) {
    const tier = Object.prototype.hasOwnProperty.call(FINDING_TIERS, code) ? FINDING_TIERS[code] : null;
    return NOTE_TIERS.some(entry => entry.tier === tier) ? tier : 'content';
}

// The conversion's real steps, in order; the bar fills one share per step
const PROGRESS_STAGES = ['progress.parsing', 'progress.converting', 'progress.complete'];

// Findings whose examples are document text, shown in quotes; the others are format names
const QUOTED_EXAMPLE_CODES = ['headersFooters', 'hiddenText', 'nestedTables', 'missingImage', 'damagedImage', 'croppedImages', 'rotatedImages', 'pictureEffects', 'unconvertedDrawing', 'groupedDrawings', 'shrunkImages', 'notesMoved', 'endnotesMoved', 'noteTables', 'lineSpacing', 'tabStops', 'positionalTabs', 'marginIndents', 'rightToLeft',
    'tablePlacement', 'tableWidth', 'tableStyleConditional', 'rowHeights', 'rowPageBreaks', 'cellLayout', 'tableShading', 'verticalText', 'equations', 'embeddedContent', 'trackedChanges', 'sectionLayout',
    'subscript', 'doubleStrikethrough', 'underlineStyles', 'listMarkers', 'listNumbersAsText', 'listMarkerFormatting', 'paragraphBorders', 'paragraphShading', 'paragraphBoxes', 'textFrames', 'textBoxes', 'floatingImages', 'dropCaps', 'joinedParagraphs', 'characterSpacing',
    'characterBorders', 'textEffects', 'hyperlinks', 'placeholderText', 'fieldNumbering', 'boundControls', 'underlinedTabs',
    'pdfFormFields', 'pdfCrossedText', 'pdfFigureText', 'pdfSymbols', 'pdfTinyText', 'pdfBarcodes', 'pdfLetterOrder', 'pdfSubscript', 'pdfPageNumberWritten', 'pdfPageNumbers', 'pdfRotatedText', 'pdfOverlaps', 'pdfComments', 'pdfHyphenation', 'pdfFractions', 'pdfHeadersFooters', 'pdfVaryingHeaders', 'pdfFootnotes', 'pdfColumns', 'pdfTables'];

// What separates the parts of a location line
const LOCATION_SEPARATOR = ' · ';

/**
 * The translated parts of a finding location's line, before its example: the note it is in,
 * where it is, and the heading it is under. A document-wide location has none.
 * @param {Object} location - See DocxParser.addFinding
 * @returns {Array<[string, Object]>} [dictionary key, params] pairs, in order
 */
function locationParts(location) {
    const parts = [];
    if (location.note && (location.note.kind === 'footnote' || location.note.kind === 'endnote')) {
        parts.push([`notes.location.${location.note.kind}`, {}]);
    }
    if (location.kind === 'paragraph') {
        parts.push(['notes.location.paragraph', { paragraph: location.paragraph }]);
    } else if (location.kind === 'cell') {
        parts.push(['notes.location.cell', { table: location.table, row: location.row, cell: location.cell }]);
    } else if (location.kind === 'header' || location.kind === 'footer') {
        parts.push([`notes.location.${location.kind}`, {}]);
    } else if (location.kind === 'page') {
        // A PDF's findings: its pages are what the reader can count
        parts.push(['notes.location.page', { page: location.page }]);
    } else {
        return [];
    }
    if (typeof location.heading === 'string' && location.heading !== '') {
        parts.push(['notes.location.heading', { heading: location.heading }]);
    }
    return parts;
}

/**
 * The notes on a conversion, as the page lists them and the receipt (js/receipt.js) writes them:
 * the findings app.js has a message for, grouped by tier (see FINDING_TIERS) in NOTE_TIERS order,
 * keeping the parser's order within a tier; a tier with no notes has no group. Both are built from
 * this, so the screen and the saved receipt can't drift apart.
 * Each note has its message key, its count (null for one), and the label and lines under it: one
 * line per place when the finding is located somewhere in particular (`parts` from
 * locationParts(), then its example), else one line per example. Examples are document text,
 * already quoted the way the notes show them (QUOTED_EXAMPLE_CODES). `located` says that a line
 * counts paragraphs or tables, which notes.locationHelp explains; a PDF's page numbers need no help.
 * @param {Array<{code: string, count: number, examples: Array<string>,
 *   occurrences?: Array<{example: string, location: Object}>}>} findings
 * @returns {Array<{tier: string, key: string, notes: Array<{code: string, key: string, count: ?number,
 *   located: boolean, label: ?string, lines: Array<{parts: Array<[string, Object]>, example: ?string}>}>}>}
 */
function noteGroups(findings) {
    const known = findings.filter(finding => Object.prototype.hasOwnProperty.call(FINDING_KEYS, finding.code));
    const groups = [];
    for (const { tier, key } of NOTE_TIERS) {
        const notes = known.filter(finding => findingTier(finding.code) === tier).map(noteEntry);
        if (notes.length > 0) groups.push({ tier, key, notes });
    }
    return groups;
}

/**
 * One finding as a note: see noteGroups()
 * @param {{code: string, count: number, examples: Array<string>, occurrences?: Array}} finding
 */
function noteEntry({ code, count, examples, occurrences = [] }) {
    const shown = text => (QUOTED_EXAMPLE_CODES.includes(code) ? `“${text}”` : text);
    const places = occurrences
        .map(({ example, location }) => ({ parts: locationParts(location || {}), example: example ? shown(example) : null }))
        .filter(place => place.parts.length > 0);
    const hasPlaces = places.length > 0;
    return {
        code,
        key: FINDING_KEYS[code],
        count: count > 1 ? count : null,
        located: places.some(({ parts }) => parts.some(([key]) => key !== 'notes.location.page')),
        label: hasPlaces ? 'notes.where' : (examples.length > 0 ? 'notes.examples' : null),
        lines: hasPlaces ? places : examples.map(example => ({ parts: [], example: shown(example) }))
    };
}

class WordToUdfApp {
    constructor() {
        // DOM Elements
        this.uploadCard = document.getElementById('uploadCard');
        this.uploadZone = document.getElementById('uploadZone');
        this.fileInput = document.getElementById('fileInput');
        this.fileInfo = document.getElementById('fileInfo');
        this.fileIcon = document.getElementById('fileIcon');
        this.fileName = document.getElementById('fileName');
        this.fileSize = document.getElementById('fileSize');
        this.fileNote = document.getElementById('fileNote');
        this.removeFile = document.getElementById('removeFile');
        this.convertBtn = document.getElementById('convertBtn');
        this.progressContainer = document.getElementById('progressContainer');
        this.progressBar = document.getElementById('progressBar');
        this.progressFill = document.getElementById('progressFill');
        this.progressText = document.getElementById('progressText');
        this.progressPage = document.getElementById('progressPage');
        this.downloadSection = document.getElementById('downloadSection');
        this.downloadBtn = document.getElementById('downloadBtn');
        this.resultStatus = document.getElementById('resultStatus');
        this.convertAnother = document.getElementById('convertAnother');
        this.replaceSourceBtn = document.getElementById('replaceSource');
        this.replaceInput = document.getElementById('replaceInput');
        this.resultSourceFile = document.getElementById('resultSourceFile');
        this.resultConverted = document.getElementById('resultConverted');
        this.resultOutput = document.getElementById('resultOutput');
        this.resultSourceHash = document.getElementById('resultSourceHash');
        this.resultOutputHash = document.getElementById('resultOutputHash');
        this.resultConvertedAt = document.getElementById('resultConvertedAt');
        this.saveNotesBtn = document.getElementById('saveNotesBtn');
        this.printNotesBtn = document.getElementById('printNotesBtn');
        this.receiptNoNotes = document.getElementById('receiptNoNotes');
        this.conversionNotes = document.getElementById('conversionNotes');
        this.conversionNotesList = document.getElementById('conversionNotesList');
        this.conversionNotesHelp = document.getElementById('conversionNotesHelp');
        this.editorChecks = document.getElementById('editorChecks');
        this.editorChecksList = document.getElementById('editorChecksList');
        this.errorMessage = document.getElementById('errorMessage');
        this.errorText = document.getElementById('errorText');

        // State
        this.selectedFile = null;
        this.convertedBlob = null;
        this.outputFilename = 'document.udf';
        // What the receipt (js/receipt.js) of the result on screen is written from; null without one
        this.receipt = null;
        // Bumped by every new conversion and every change of file; a conversion whose
        // number is no longer current belongs to a file that was removed or replaced
        this.conversionRun = 0;

        // Initialize
        this.init();
    }

    init() {
        this.bindEvents();
    }

    bindEvents() {
        // File input change
        this.fileInput.addEventListener('change', (e) => this.handleFileSelect(e));

        // Drag and drop: the whole card takes a file, as the upload zone is hidden while a file or a result is shown
        this.uploadCard.addEventListener('dragover', (e) => this.handleDragOver(e));
        this.uploadCard.addEventListener('dragleave', (e) => {
            if (!this.uploadCard.contains(e.relatedTarget)) this.uploadCard.classList.remove('drag-over');
        });
        this.uploadCard.addEventListener('drop', (e) => this.handleDrop(e));
        // A link dropped on the upload zone, such as an attachment dragged out of a web mail, isn't a file:
        // the browser would leave the page for it
        for (const type of ['dragover', 'drop']) this.uploadZone.addEventListener(type, (e) => e.preventDefault());
        // Anywhere else the browser would open a dropped file in place of the page, or in a new tab
        for (const type of ['dragover', 'drop']) document.addEventListener(type, (e) => this.refuseDrop(e));

        // Remove file
        this.removeFile.addEventListener('click', () => this.handleRemoveFile());

        // Convert button
        this.convertBtn.addEventListener('click', () => this.handleConvert());

        // Download button
        this.downloadBtn.addEventListener('click', () => this.handleDownload());

        // The notes as a receipt: saved as a .txt, or printed
        this.saveNotesBtn.addEventListener('click', () => this.handleSaveNotes());
        this.printNotesBtn.addEventListener('click', () => this.handlePrintNotes());

        // Convert another
        this.convertAnother.addEventListener('click', () => this.handleConvertAnother());

        // Replace source: pick a new revision and convert it in place of the current result.
        // The input is emptied first, so choosing a file of the same name still counts as a change
        this.replaceSourceBtn.addEventListener('click', () => {
            this.replaceInput.value = '';
            this.replaceInput.click();
        });
        this.replaceInput.addEventListener('change', (e) => {
            const files = e.target.files;
            if (files.length > 0) this.replaceSource(files[0]);
        });
    }

    /** Whether a drag brings files, and not text or a link, which the page leaves to the browser */
    carriesFiles({ dataTransfer }) {
        return Boolean(dataTransfer) && (Array.from(dataTransfer.types || []).includes('Files') || dataTransfer.files.length > 0);
    }

    /** Whether a conversion is running: it is cancelled with KALDIR / REMOVE, not by a drop */
    isConverting() {
        return !this.progressContainer.classList.contains('hidden');
    }

    handleDragOver(e) {
        // Left to refuseDrop, which shows that nothing can be dropped here
        if (!this.carriesFiles(e) || this.isConverting()) return;
        e.preventDefault();
        e.stopPropagation();
        this.uploadCard.classList.add('drag-over');
    }

    handleDrop(e) {
        this.uploadCard.classList.remove('drag-over');
        if (!this.carriesFiles(e) || this.isConverting()) return;
        e.preventDefault();
        e.stopPropagation();

        const files = e.dataTransfer.files;
        if (files.length === 0) return;
        const [file] = files;
        if (!this.downloadSection.classList.contains('hidden')) {
            // On a result, a new source: converted straight away, as with KAYNAĞI DEĞİŞTİR / REPLACE SOURCE.
            // Of several files, which one was meant is the user's to confirm first
            if (files.length === 1 || !isConvertible(file.name)) {
                this.replaceSource(file);
                return;
            }
            this.handleConvertAnother();
        }
        this.processFile(file);
        // One that can't be converted has its own message
        if (files.length > 1 && this.selectedFile === file) setTranslatedText(this.fileNote, 'file.onlyOne', { name: file.name });
    }

    /** Keep the browser from opening a file dropped where the page takes none */
    refuseDrop(e) {
        if (!this.carriesFiles(e)) return;
        e.preventDefault();
        e.dataTransfer.dropEffect = 'none';
    }

    /** Take away the message that the other files of a drop weren't taken */
    clearFileNote() {
        delete this.fileNote.dataset.i18n;
        this.fileNote.textContent = '';
    }

    handleFileSelect(e) {
        const files = e.target.files;
        if (files.length > 0) {
            this.processFile(files[0]);
        }
    }

    processFile(file) {
        // Validate file type
        if (!isConvertible(file.name)) {
            this.showError(refusedTypeKey(file.name));
            return;
        }

        this.cancelConversion();
        this.clearFileNote();
        this.selectedFile = file;
        this.outputFilename = toUdfFilename(file.name);

        // Update UI
        this.fileName.textContent = file.name;
        setTranslatedText(this.fileSize, 'fileSize.shown', { size: { fileSize: file.size } });
        this.fileIcon.setAttribute('href', getFileExtension(file.name) === 'pdf' ? '#i-pdf' : '#i-docx');
        this.uploadZone.classList.add('hidden');
        this.fileInfo.classList.remove('hidden');
        this.convertBtn.disabled = false;
        this.hideError();
        // The focused file input went with the upload zone; the next step is converting
        this.focusIfLost(this.convertBtn, this.uploadZone);
    }

    /**
     * Remove the selected file. During a conversion this cancels it: a PDF stops being read at its
     * next page, and a Word document's parser can't stop mid-way, so its result is discarded when
     * it arrives.
     */
    handleRemoveFile() {
        this.cancelConversion();
        this.clearFileNote();
        this.selectedFile = null;
        this.fileInput.value = '';
        this.fileInfo.classList.add('hidden');
        this.progressContainer.classList.add('hidden');
        this.resetProgress();
        this.uploadZone.classList.remove('hidden');
        this.convertBtn.classList.remove('hidden');
        this.convertBtn.disabled = true;
        this.hideError();
        // Choosing a file is the next step, whichever of the now hidden or disabled controls had focus
        this.focusIfLost(this.fileInput, this.fileInfo, this.progressContainer, this.downloadSection, this.convertBtn);
    }

    /**
     * Move focus to `target` when the focused control is gone: focus is on <body>, or inside one
     * of the parts just hidden. A place the user moved focus to on purpose is left alone.
     * @param {HTMLElement} target - The control for the next step
     * @param {...HTMLElement} hiddenParts - What the step hid or disabled
     */
    focusIfLost(target, ...hiddenParts) {
        const focused = window.document.activeElement;
        if (!focused || focused === window.document.body || hiddenParts.some(part => part.contains(focused))) {
            target.focus();
        }
    }

    /** Make any conversion still running stale, so nothing it produces is shown */
    cancelConversion() {
        this.conversionRun++;
    }

    /**
     * Replace the source of the result on screen with a new file (usually a new revision of
     * the same document) and convert it straight away. The old download, source line and
     * notes go at once, before any work; a file of another type leaves them in place and
     * gets the same message as on the upload zone.
     * @param {File} file
     * @returns {Promise<void>|undefined} The conversion, when one starts
     */
    replaceSource(file) {
        if (!isConvertible(file.name)) {
            this.showError(refusedTypeKey(file.name));
            return;
        }
        this.clearResult();
        this.processFile(file);
        return this.handleConvert();
    }

    async handleConvert() {
        const file = this.selectedFile;
        if (!file) return;

        // Tie this run to its file: the name is taken now, and once the file is removed or
        // replaced (or "convert another" is pressed) the run drops whatever it produces
        const run = ++this.conversionRun;
        const isStale = () => run !== this.conversionRun;
        const outputFilename = toUdfFilename(file.name);
        const type = getFileExtension(file.name);
        // What the result will say about its source, read from the file this run converts
        const source = {
            name: file.name,
            size: { fileSize: file.size },
            lastModified: Number.isFinite(file.lastModified) ? file.lastModified : null,
            output: outputFilename
        };

        // The parser reports any failure with an English message (and an error.code for the
        // failures it can name); show the translated message for the step that failed and
        // keep the raw error for the console
        let isParsing = true;

        try {
            // Show progress. The status region is revealed empty and filled a frame later:
            // screen readers announce changes to a live region, not what a region shows
            // when it first appears
            this.convertBtn.classList.add('hidden');
            delete this.progressText.dataset.i18n;
            this.progressText.textContent = '';
            this.progressContainer.classList.remove('hidden');
            this.hideError();
            this.clearResult();
            // KALDIR / REMOVE stays visible and cancels the run, so it takes the focus the
            // hidden convert button (or replace button, for a replacement) had
            this.focusIfLost(this.removeFile, this.convertBtn, this.downloadSection);
            await nextFrame();
            if (isStale()) return;

            // The parser and generator keep state across their awaits, and a cancelled run
            // can't be stopped, so each run gets its own: a discarded run never touches the next
            const parser = this.createParser(type);
            const generator = this.createGenerator();

            // Read the document, once the browser has painted that it is doing so
            await this.showStage('progress.parsing');
            if (isStale()) return;
            // The receipt's fingerprint of the source, read now: a file saved again while it is
            // converted can't be read afterwards
            const sourceHashing = sha256Hex(file);
            const document = await parser.parse(file, {
                onPage: (page, pages) => {
                    if (!isStale()) this.showPage(page, pages);
                },
                isCancelled: isStale
            });
            if (isStale()) return;

            // Build the UDF
            isParsing = false;
            await this.showStage('progress.converting');
            if (isStale()) return;
            const blob = await generator.generate(document);
            if (isStale()) return;

            // Fingerprint the source and the .udf for the receipt, in the browser
            const [sourceHash, outputHash] = await Promise.all([sourceHashing, sha256Hex(blob)]);
            if (isStale()) return;

            this.convertedBlob = blob;
            this.outputFilename = outputFilename;
            this.updateProgress('progress.complete');

            // Show download section, with notes on what the conversion dropped or simplified,
            // and take keyboard and screen-reader users to the result, unless they moved focus
            // out of the converter while it ran
            this.progressContainer.classList.add('hidden');
            this.fileInfo.classList.add('hidden');
            this.clearFileNote();
            const convertedAt = Date.now();
            const findings = document.findings || [];
            this.showSource(source, convertedAt, { sourceHash, outputHash });
            const noteCount = this.showNotes(findings);
            // What to check in the UYAP editor, from the content.xml just zipped. The page and
            // the receipt take the same list, so they can't drift apart
            const checks = editorChecks(generator.xml);
            this.showChecks(checks);
            this.receipt = { source, convertedAt, sourceHash, outputHash, findings, checks };
            this.downloadSection.classList.remove('hidden');
            this.focusIfLost(this.downloadBtn, this.uploadCard);

            // Say once that it finished and how many notes follow. Like the progress status,
            // the region is revealed empty and filled a frame later, so it is announced
            await nextFrame();
            if (isStale()) return;
            this.announceResult(noteCount);

        } catch (error) {
            // A conversion of a file that is gone has nothing to report
            if (isStale()) return;
            console.error('Conversion error:', error);
            // Damaged, password-protected, .doc, Strict Open XML and too-large files get a message saying
            // what to do. The generator only finds a document too large (see js/udf-generator.js).
            let failureKey = isParsing ? SOURCE_TYPE_KEYS[type] : 'error.generic';
            if (error && Object.prototype.hasOwnProperty.call(PARSE_FAILURE_KEYS, error.code)) {
                failureKey = PARSE_FAILURE_KEYS[!isParsing && type === 'pdf' && error.code === 'tooLarge' ? 'pdfTooLarge' : error.code];
            } else if (isParsing && await isUnreadableFile(file)) {
                failureKey = 'error.fileChanged';
            }
            if (isStale()) return;
            this.progressContainer.classList.add('hidden');
            this.convertBtn.classList.remove('hidden');
            this.showError(failureKey);
            // The role="alert" message announces itself; put focus back on the convert button
            // (from KALDIR / REMOVE, or from a hidden control), unless the user has moved it
            // out of the converter
            this.focusIfLost(this.convertBtn, this.uploadCard);
        }
    }

    /**
     * @param {string} [type] - The file's extension: 'pdf', or 'docx'
     * @returns {DocxParser|PdfParser} Both give the same document model
     */
    createParser(type = 'docx') {
        return type === 'pdf' ? new PdfParser() : new DocxParser();
    }

    createGenerator() {
        return new UdfGenerator();
    }

    /**
     * Show a stage and give the browser a frame to paint it before the work starts
     * @param {string} messageKey - One of PROGRESS_STAGES
     */
    async showStage(messageKey) {
        this.updateProgress(messageKey);
        await nextFrame();
    }

    /**
     * Fill the bar to a stage's share and show its text
     * @param {string} messageKey - One of PROGRESS_STAGES
     */
    updateProgress(messageKey) {
        const stage = PROGRESS_STAGES.indexOf(messageKey) + 1;
        this.setProgressValue(Math.round(stage / PROGRESS_STAGES.length * 100));
        setTranslatedText(this.progressText, messageKey);
        this.progressPage.classList.add('hidden');
    }

    /**
     * Show which of a PDF's pages is being read, and fill the bar from the reading stage's share
     * toward the next one's. The line is kept apart from the status text, so a screen reader isn't
     * told every page; the bar's value says it to those who ask.
     * @param {number} page - From 1
     * @param {number} pages
     */
    showPage(page, pages) {
        this.setProgressValue(Math.round((1 + (page - 1) / pages) / PROGRESS_STAGES.length * 100));
        setTranslatedText(this.progressPage, 'progress.page', { page, pages });
        this.progressPage.classList.toggle('hidden', pages < 2);
    }

    resetProgress() {
        this.progressPage.classList.add('hidden');
        this.setProgressValue(0);
    }

    setProgressValue(percent) {
        this.progressFill.style.width = `${percent}%`;
        this.progressBar.setAttribute('aria-valuenow', String(percent));
    }

    handleDownload() {
        if (this.convertedBlob) {
            downloadBlob(this.convertedBlob, this.outputFilename);
        }
    }

    /** Save the receipt of the result on screen as a .txt, in the page's current language */
    handleSaveNotes() {
        if (!this.receipt) return;
        const text = buildReceipt(this.receipt);
        downloadBlob(new Blob([text], { type: RECEIPT_TYPE }), receiptFilename(this.receipt.source.name));
    }

    /** Print the result as its receipt: the print stylesheet leaves out everything else */
    handlePrintNotes() {
        if (!this.receipt) return;
        window.print();
    }

    handleConvertAnother() {
        // Drop the result, then reset the file, progress and buttons as removing the file does
        this.clearResult();
        this.handleRemoveFile();
    }

    /** Drop the result: its download, receipt, announcement, source line, notes and checks go together */
    clearResult() {
        this.convertedBlob = null;
        this.receipt = null;
        this.downloadSection.classList.add('hidden');
        this.clearAnnouncement();
        this.clearSource();
        this.clearNotes();
        this.clearChecks();
    }

    /**
     * Fill the result's status region with one sentence: the conversion finished, and how many
     * notes are listed with it. A language change rewrites it in place.
     * @param {number} noteCount - The notes listed under the download button
     */
    announceResult(noteCount) {
        if (noteCount === 0) {
            setTranslatedText(this.resultStatus, 'result.announce');
        } else if (noteCount === 1) {
            setTranslatedText(this.resultStatus, 'result.announceOneNote');
        } else {
            setTranslatedText(this.resultStatus, 'result.announceNotes', { count: noteCount });
        }
    }

    clearAnnouncement() {
        delete this.resultStatus.dataset.i18n;
        delete this.resultStatus.dataset.i18nParams;
        this.resultStatus.textContent = '';
    }

    /**
     * Say which file and revision the result came from. The name is the user's, so it only
     * ever goes in through textContent; the times are written in the page language, and again
     * on every language change.
     * @param {{name: string, size: string, lastModified: ?number, output: string}} source
     * @param {number} convertedAt - When the conversion finished (ms since the epoch)
     * @param {{sourceHash: ?string, outputHash: ?string}} [hashes] - SHA-256 of the source and the
     *   .udf, printed with the result; a missing one has no line
     */
    showSource({ name, size, lastModified, output }, convertedAt, { sourceHash = null, outputHash = null } = {}) {
        if (lastModified === null) {
            setTranslatedText(this.resultSourceFile, 'result.sourceUndated', { name, size });
        } else {
            setTranslatedText(this.resultSourceFile, 'result.source', { name, size, modified: { dateTime: lastModified } });
        }
        setTranslatedText(this.resultConverted, 'result.converted', { time: { time: convertedAt } });
        setTranslatedText(this.resultOutput, 'result.output', { output });
        // Printed only: the receipt's full date and the fingerprints
        setTranslatedText(this.resultConvertedAt, 'receipt.converted', { time: { dateTime: convertedAt } });
        for (const [line, key, hash] of [[this.resultSourceHash, 'receipt.sourceHash', sourceHash],
            [this.resultOutputHash, 'receipt.outputHash', outputHash]]) {
            if (hash) setTranslatedText(line, key, { hash });
            line.classList.toggle('hidden', !hash);
        }
    }

    clearSource() {
        for (const line of [this.resultSourceFile, this.resultConverted, this.resultOutput,
            this.resultConvertedAt, this.resultSourceHash, this.resultOutputHash]) {
            delete line.dataset.i18n;
            delete line.dataset.i18nParams;
            line.textContent = '';
        }
        this.resultSourceHash.classList.add('hidden');
        this.resultOutputHash.classList.add('hidden');
    }

    /**
     * List the parser's findings under the download button; hidden when there are none. The notes
     * are grouped by tier (see FINDING_TIERS): content first, then layout, then formatting, each
     * group under its heading, keeping the parser's order within it; a tier with no notes has no
     * group. A finding located somewhere in particular lists where, one line per place with its
     * example; otherwise its examples are listed. Examples and headings are document text, so they
     * only ever go in through textContent.
     * @param {Array<{code: string, count: number, examples: Array<string>,
     *   occurrences?: Array<{example: string, location: Object}>}>} findings
     * @returns {number} How many notes are listed
     */
    showNotes(findings) {
        this.clearNotes();
        const groups = noteGroups(findings);
        if (groups.length === 0) {
            // Printed only: the receipt says there are no notes
            this.receiptNoNotes.classList.remove('hidden');
            return 0;
        }

        let noteCount = 0;
        for (const { tier, key, notes } of groups) {
            const group = document.createElement('div');
            group.className = `conversion-notes-tier conversion-notes-tier-${tier}`;
            group.dataset.tier = tier;
            const heading = document.createElement('h5');
            heading.className = 'conversion-notes-tier-title';
            setTranslatedText(heading, key);
            const list = document.createElement('ul');
            list.className = 'conversion-notes-tier-list';
            group.append(heading, list);
            this.conversionNotesList.appendChild(group);

            for (const note of notes) {
                list.appendChild(this.noteItem(note));
                noteCount++;
            }
        }
        this.conversionNotesHelp.classList.toggle('hidden', !groups.some(group => group.notes.some(note => note.located)));
        this.conversionNotes.classList.remove('hidden');
        return noteCount;
    }

    /**
     * One note's list item: its text, count line, and its location or example lines
     * @param {Object} note - An entry of noteGroups()' notes
     * @returns {HTMLLIElement}
     */
    noteItem({ code, key, count, label, lines }) {
        const item = document.createElement('li');
        item.className = 'conversion-note';
        item.dataset.code = code;

        const message = document.createElement('p');
        message.className = 'conversion-note-text';
        setTranslatedText(message, key);
        item.appendChild(message);

        if (count !== null) {
            const countLine = document.createElement('p');
            countLine.className = 'conversion-note-count';
            setTranslatedText(countLine, 'notes.count', { count });
            item.appendChild(countLine);
        }

        if (label !== null) {
            const labelLine = document.createElement('p');
            labelLine.className = 'conversion-note-examples-label';
            setTranslatedText(labelLine, label);
            item.appendChild(labelLine);

            const list = document.createElement('ul');
            list.className = 'conversion-note-examples';
            for (const { parts, example } of lines) {
                const entry = document.createElement('li');
                if (parts.length > 0) {
                    entry.className = 'conversion-note-location';
                    parts.forEach(([partKey, params], i) => {
                        if (i > 0) entry.append(LOCATION_SEPARATOR);
                        const part = document.createElement('span');
                        setTranslatedText(part, partKey, params);
                        entry.appendChild(part);
                    });
                    if (example !== null) entry.append(LOCATION_SEPARATOR + example);
                } else {
                    entry.textContent = example;
                }
                list.appendChild(entry);
            }
            item.appendChild(list);
        }
        return item;
    }

    clearNotes() {
        this.conversionNotesList.replaceChildren();
        this.conversionNotesHelp.classList.add('hidden');
        this.conversionNotes.classList.add('hidden');
        this.receiptNoNotes.classList.add('hidden');
    }

    /**
     * List what to check in the UYAP editor under the notes, one line per check with its count
     * where it has one; hidden when there is nothing to check. Shown with or without notes.
     * @param {Array<{id: string, key: string, count: ?number}>} checks - See editorChecks()
     */
    showChecks(checks) {
        this.clearChecks();
        if (checks.length === 0) return;
        for (const { id, key, count } of checks) {
            const item = document.createElement('li');
            item.className = 'editor-check';
            item.dataset.check = id;
            const message = document.createElement('p');
            message.className = 'conversion-note-text';
            setTranslatedText(message, key);
            item.appendChild(message);
            if (count !== null) {
                const countLine = document.createElement('p');
                countLine.className = 'conversion-note-count';
                setTranslatedText(countLine, 'notes.count', { count });
                item.appendChild(countLine);
            }
            this.editorChecksList.appendChild(item);
        }
        this.editorChecks.classList.remove('hidden');
    }

    clearChecks() {
        this.editorChecksList.replaceChildren();
        this.editorChecks.classList.add('hidden');
    }

    showError(messageKey) {
        setTranslatedText(this.errorText, messageKey);
        this.errorMessage.classList.remove('hidden');
    }

    hideError() {
        this.errorMessage.classList.add('hidden');
    }
}

// Initialize app when DOM is ready
document.addEventListener('DOMContentLoaded', () => {
    window.app = new WordToUdfApp();
});
