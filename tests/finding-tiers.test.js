const { test } = require('node:test');
const assert = require('node:assert/strict');
const { buildDocx } = require('./helpers');
const { PAGE_URL, loadPage, fileOf } = require('./helpers/page');

// The conversion notes are ranked: what changed the text or left content out first, then structure
// and layout, then approximated formatting. Each tier with notes gets a heading; an empty one gets none.

const TIERS = ['content', 'layout', 'formatting'];
const HEADING_KEYS = { content: 'notes.tierContent', layout: 'notes.tierLayout', formatting: 'notes.tierFormatting' };

/** The tier groups as shown: each one's tier, heading and note codes, in order */
function groups(document) {
    return [...document.querySelectorAll('#conversionNotesList > .conversion-notes-tier')].map(group => ({
        tier: group.dataset.tier,
        heading: group.querySelector('.conversion-notes-tier-title').textContent,
        codes: [...group.querySelectorAll('li.conversion-note')].map(item => item.dataset.code)
    }));
}

const finding = code => ({ code, count: 1, examples: [] });

test('every finding code the parsers report has exactly one tier, and the map has no other codes', async () => {
    const { run } = await loadPage({ app: true });
    const codes = [...run('FINDING_CODES'), ...run('PDF_FINDING_CODES')];
    const tiers = run('FINDING_TIERS');
    assert.deepEqual(Object.keys(tiers).sort(), [...codes].sort());
    for (const code of codes) assert.ok(TIERS.includes(tiers[code]), `${code} has tier ${tiers[code]}`);
    assert.deepEqual([...run('NOTE_TIERS')].map(entry => entry.tier), TIERS);
});

test('the tier headings exist in both languages and differ between them', async () => {
    const { strings } = await loadPage();
    for (const key of Object.values(HEADING_KEYS)) {
        assert.ok(strings.tr[key] && strings.en[key], key);
        assert.notEqual(strings.tr[key], strings.en[key], key);
    }
});

test('notes are grouped content, layout, formatting, keep the parser\'s order within a tier, and an empty tier has no heading', async () => {
    const { window, document, strings } = await loadPage({ app: true });
    // In the parser's order: layout and formatting codes come before content ones
    const count = window.app.showNotes(['lineSpacing', 'tableBorders', 'trackedChanges', 'underlineStyles', 'hiddenText', 'tabStops']
        .map(finding));
    assert.equal(count, 6);
    const expected = lang => [
        { tier: 'content', heading: strings[lang]['notes.tierContent'], codes: ['trackedChanges', 'hiddenText'] },
        { tier: 'layout', heading: strings[lang]['notes.tierLayout'], codes: ['lineSpacing', 'tabStops'] },
        { tier: 'formatting', heading: strings[lang]['notes.tierFormatting'], codes: ['tableBorders', 'underlineStyles'] }
    ];
    assert.deepEqual(groups(document), expected('tr'));

    // The headings follow the language toggle, like the notes
    document.querySelector('[data-set-lang="en"]').click();
    assert.deepEqual(groups(document), expected('en'));
    assert.equal(document.querySelector('.conversion-notes-tier-title').textContent, 'Content omitted or changed');
    document.querySelector('[data-set-lang="tr"]').click();
    assert.deepEqual(groups(document), expected('tr'));

    // No layout notes: no layout heading
    window.app.showNotes([finding('paragraphShading'), finding('comments')]);
    assert.deepEqual(groups(document).map(group => [group.tier, group.codes]),
        [['content', ['comments']], ['formatting', ['paragraphShading']]]);
    assert.equal(document.querySelectorAll('.conversion-notes-tier-title').length, 2);

    // A heading is a heading, under the notes' own title
    assert.equal(document.querySelector('.conversion-notes-tier-title').localName, 'h5');
    assert.equal(document.getElementById('conversionNotesTitle').localName, 'h4');
});

test('a finding code with no tier is listed under the content heading', async () => {
    const { window, document, run } = await loadPage({ app: true });
    run('delete FINDING_TIERS.lineSpacing; FINDING_TIERS.tabStops = "unknown";');
    window.app.showNotes([finding('tableBorders'), finding('lineSpacing'), finding('rowHeights'), finding('tabStops'), finding('comments')]);
    assert.deepEqual(groups(document).map(group => [group.tier, group.codes]), [
        ['content', ['lineSpacing', 'tabStops', 'comments']],
        ['layout', ['rowHeights']],
        ['formatting', ['tableBorders']]
    ]);
});

test('a real conversion lists tracked changes under content, ahead of line spacing and a double underline', async () => {
    const { window, document, strings } = await loadPage({ url: `${PAGE_URL}?lang=en`, app: true });
    const REV = 'w:author="Avukat" w:date="2026-01-01T00:00:00Z"';
    const docx = await buildDocx(
        '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr><w:r><w:t>Tam satır</w:t></w:r></w:p>' +
        '<w:p><w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t>Çift çizgili</w:t></w:r></w:p>' +
        `<w:p><w:r><w:t xml:space="preserve">Metin </w:t></w:r><w:ins w:id="1" ${REV}><w:r><w:t>eklendi</w:t></w:r></w:ins></w:p>`);
    window.app.processFile(fileOf('dilekce.docx', docx));
    await window.app.handleConvert();

    assert.deepEqual(groups(document), [
        { tier: 'content', heading: strings.en['notes.tierContent'], codes: ['trackedChanges'] },
        { tier: 'layout', heading: strings.en['notes.tierLayout'], codes: ['lineSpacing'] },
        { tier: 'formatting', heading: strings.en['notes.tierFormatting'], codes: ['underlineStyles'] }
    ]);
    // The announced count is still every note
    assert.equal(document.getElementById('resultStatus').textContent, 'Conversion complete. 3 notes on this conversion.');
});
