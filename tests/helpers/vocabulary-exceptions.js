/**
 * The vocabulary test's known exceptions (tests/vocabulary.test.js): what the generator writes that
 * Docs.md (saidsurucu/UDF-Toolkit at 15496404) doesn't give. Each is unverified until checked in the
 * official UYAP editor, so each must map to a check the page lists for the UYAP editor
 * (js/editor-checks.js), which tests/editor-checks.test.js enforces.
 */

/**
 * Known exceptions: attributes the generator writes that Docs.md does not name. Kept apart
 * from the documented allowlist so they stay visible, and allowed only on these elements.
 *
 * Every documented <content> formatting attribute (family, size, bold, italic, underline,
 * foreground, background) is a Java Swing StyleConstants key name, and these two are StyleConstants
 * keys too, so the editor plausibly reads them. That is inference, not documentation:
 * they're unverified until checked in the official UYAP editor. They're still written,
 * since dropping superscript would turn every note mark into a full-size digit.
 */
const UNDOCUMENTED_EXCEPTIONS = {
    content: [
        'superscript', // footnote and endnote reference marks and note numbers, and superscript runs (w:vertAlign)
        'strikethrough' // w:strike and w:dstrike
    ]
};

/**
 * Known exceptions: values the generator writes for an attribute in DOCUMENTED_VALUES that
 * Docs.md doesn't list. Both predate the agents (the initial commit 8327a95) and may come from
 * real UYAP files, so they're kept, not changed: they stay unverified until checked in the
 * official UYAP editor (decision #11). Each must still be written somewhere in the corpus.
 */
const UNDOCUMENTED_VALUE_EXCEPTIONS = {
    // A `1-` list level (decimal, "%1-") and a list paragraph whose level numbering.xml doesn't
    // define and whose numId is odd (js/udf-generator.js numberType and buildListAttrs). "Numara Türleri"
    // lists ten NUMBER_TYPE_* values, and this isn't one.
    'paragraph NumberType': ['NUMBER_TYPE_NUMBER_TRE'],
    // A table with no visible edge (js/udf-generator.js tableElement, `const border = ...`).
    // "Tablo" gives a table's border as borderCell or borderTable; borderNone is documented only on <cell>.
    'table border': ['borderNone']
};

module.exports = { UNDOCUMENTED_EXCEPTIONS, UNDOCUMENTED_VALUE_EXCEPTIONS };
