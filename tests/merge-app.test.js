const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { PAGE_URL, loadPage, fileOf, visible } = require('./helpers/page');

// The MERGE section: choosing files, putting them in order, and the merged file

/** A .udf file whose body is one paragraph */
async function udf(name, text, header = '') {
    const pool = `${header}${header && '\n'}${text}\n`;
    const run = (value, start) => `<paragraph><content startOffset="${start}" length="${value.length}" /></paragraph>`;
    const zip = new JSZip();
    zip.file('content.xml', `<template format_id="1.8"><content><![CDATA[${pool}]]></content><properties /><elements resolver="hvl-default">` +
        `${header && `<header>${run(header, 0)}</header>`}${run(text, header ? header.length + 1 : 0)}</elements><styles /></template>`);
    return fileOf(name, await zip.generateAsync({ type: 'nodebuffer' }));
}

const get = (document, id) => document.getElementById(id);

function choose(window, document, files) {
    const input = get(document, 'mergeInput');
    Object.defineProperty(input, 'files', { configurable: true, value: files });
    input.dispatchEvent(new window.Event('change'));
}

function drop(window, document, files) {
    const event = new window.Event('drop', { bubbles: true, cancelable: true });
    event.dataTransfer = { files };
    get(document, 'mergeZone').dispatchEvent(event);
}

const names = document => [...document.querySelectorAll('#mergeList .merge-file-name')].map(name => name.textContent);
const button = (document, row, index) => document.querySelectorAll('#mergeList li')[row].querySelectorAll('button')[index];
const [UP, DOWN, REMOVE] = [0, 1, 2];

/** Record downloads instead of saving them */
function captureDownloads({ window, run }) {
    const downloads = [];
    window.recordDownload = (blob, filename) => downloads.push({ blob, filename });
    run('downloadBlob = window.recordDownload');
    return downloads;
}

async function contentOf(blob) {
    const zip = await JSZip.loadAsync(Buffer.from(await blob.arrayBuffer()));
    return (await zip.file('content.xml').async('string')).match(/<!\[CDATA\[([\s\S]*?)\]\]>/)[1];
}

async function mergeNow(page) {
    await page.window.mergeApp.handleMerge();
}

test('files are listed in the order they were added, and merging waits for two', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    assert.ok(!visible(get(document, 'mergeFiles')));
    assert.ok(get(document, 'mergeBtn').disabled);

    choose(window, document, [await udf('dava.udf', 'Dava')]);
    assert.deepEqual(names(document), ['dava.udf']);
    assert.ok(visible(get(document, 'mergeFiles')));
    assert.ok(get(document, 'mergeBtn').disabled);
    assert.ok(visible(get(document, 'mergeNeedTwo')));

    drop(window, document, [await udf('ek-1.udf', 'Ek 1'), await udf('EK-2.UDF', 'Ek 2')]);
    assert.deepEqual(names(document), ['dava.udf', 'ek-1.udf', 'EK-2.UDF']);
    assert.ok(!get(document, 'mergeBtn').disabled);
    assert.ok(!visible(get(document, 'mergeNeedTwo')));
    assert.equal(get(document, 'mergeStatus').textContent, strings.tr['merge.added'].replace('{count}', 3));
});

test('the merged file holds the files in the listed order and is named after the first', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const downloads = captureDownloads(page);
    choose(window, document, [await udf('ek.udf', 'Ek metni'), await udf('dava.udf', 'Dava metni')]);
    button(document, 1, UP).click();
    assert.deepEqual(names(document), ['dava.udf', 'ek.udf']);

    await mergeNow(page);
    assert.ok(visible(get(document, 'mergeResult')));
    assert.equal(get(document, 'mergeOutput').textContent, 'İndirilecek: dava-birlesik.udf');
    get(document, 'mergeDownloadBtn').click();
    assert.equal(downloads[0].filename, 'dava-birlesik.udf');
    assert.equal(await contentOf(downloads[0].blob), 'Dava metni\nEk metni\n');
    assert.ok(!visible(get(document, 'mergeNotes')), 'nothing was dropped');
});

test('the list\'s sizes follow the language', async () => {
    const { window, document } = await loadPage({ app: true });
    choose(window, document, [Object.assign(await udf('a.udf', 'A'), { size: 1536 })]);
    const size = document.querySelector('#mergeList .file-size');
    assert.equal(size.textContent, '1,5 KB');
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(size.textContent, '1.5 KB');
});

test('moving keeps the focus on the button used, or on its pair at the end of the list', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    choose(window, document, [await udf('a.udf', 'A'), await udf('b.udf', 'B'), await udf('c.udf', 'C')]);
    assert.ok(button(document, 0, UP).disabled);
    assert.ok(button(document, 2, DOWN).disabled);

    button(document, 0, DOWN).click();
    assert.deepEqual(names(document), ['b.udf', 'a.udf', 'c.udf']);
    assert.equal(document.activeElement, button(document, 1, DOWN));
    button(document, 1, DOWN).click();
    assert.deepEqual(names(document), ['b.udf', 'c.udf', 'a.udf']);
    assert.equal(document.activeElement, button(document, 2, UP));
    assert.match(get(document, 'mergeStatus').textContent, /a\.udf.*3/);
});

test('removing a file moves the focus on, and removing the last brings back the empty state', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    choose(window, document, [await udf('a.udf', 'A'), await udf('b.udf', 'B')]);
    button(document, 0, REMOVE).click();
    assert.deepEqual(names(document), ['b.udf']);
    assert.equal(document.activeElement, button(document, 0, REMOVE));
    button(document, 0, REMOVE).click();
    assert.ok(!visible(get(document, 'mergeFiles')));
    assert.equal(document.activeElement, get(document, 'mergeInput'));
});

test('any change to the list or its option drops the merged file', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    choose(window, document, [await udf('a.udf', 'A'), await udf('b.udf', 'B')]);
    const changes = [
        () => button(document, 0, DOWN).click(),
        async () => choose(window, document, [await udf('c.udf', 'C')]),
        () => button(document, 2, REMOVE).click(),
        () => get(document, 'mergePageBreaks').click()
    ];
    for (const change of changes) {
        await mergeNow(page);
        assert.ok(visible(get(document, 'mergeResult')));
        await change();
        assert.ok(!visible(get(document, 'mergeResult')));
        assert.equal(window.mergeApp.merged, null);
    }
});

test('a merge still running when the list changes shows nothing', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    choose(window, document, [await udf('a.udf', 'A'), await udf('b.udf', 'B')]);
    const running = window.mergeApp.handleMerge();
    assert.ok(get(document, 'mergeBtn').disabled, 'one merge at a time');
    button(document, 0, REMOVE).click();
    await running;
    assert.ok(!visible(get(document, 'mergeResult')));
    choose(window, document, [await udf('c.udf', 'C')]);
    assert.ok(!get(document, 'mergeBtn').disabled);
});

test('the page break option is passed on, on by default', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    const seen = [];
    window.mergeApp.createMerger = () => ({ merge: async (files, options) => { seen.push(options.pageBreaks); return { blob: null, findings: [] }; } });
    choose(window, document, [await udf('a.udf', 'A'), await udf('b.udf', 'B')]);
    await mergeNow(page);
    get(document, 'mergePageBreaks').click();
    await mergeNow(page);
    assert.deepEqual(seen, [true, false]);
});

test('files that aren\'t .udf are named and left out, and the rest are added', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    choose(window, document, [fileOf('dilekce.docx', 'x'), await udf('a.udf', 'A'), fileOf('<b>ek</b>.pdf', 'x')]);
    assert.deepEqual(names(document), ['a.udf']);
    assert.ok(visible(get(document, 'mergeError')));
    assert.equal(get(document, 'mergeErrorText').textContent, strings.tr['merge.error.wrongType'].replace('{names}', 'dilekce.docx, <b>ek</b>.pdf'));
    choose(window, document, [await udf('b.udf', 'B')]);
    assert.ok(!visible(get(document, 'mergeError')));
});

test('a file that can\'t be read is named in the page\'s language, and the raw error goes to the console', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings, errors } = page;
    choose(window, document, [await udf('a.udf', 'A'), fileOf('bozuk.udf', 'düz metin')]);
    await mergeNow(page);
    assert.ok(!visible(get(document, 'mergeResult')));
    assert.equal(get(document, 'mergeErrorText').textContent, strings.tr['merge.error.notUdf'].replace('{name}', 'bozuk.udf'));
    document.querySelector('[data-set-lang="en"]').click();
    assert.equal(get(document, 'mergeErrorText').textContent, strings.en['merge.error.notUdf'].replace('{name}', 'bozuk.udf'));
    assert.ok(errors.length > 0);
    assert.ok(!get(document, 'mergeBtn').disabled, 'it can be tried again');
});

test('what the merged file doesn\'t keep is listed with its files, and follows the language', async () => {
    const page = await loadPage({ url: `${PAGE_URL}?lang=en`, app: true });
    const { window, document, strings } = page;
    choose(window, document, [await udf('a.udf', 'A', 'Büro A'), await udf('b.udf', 'B', 'Büro B')]);
    await mergeNow(page);
    const note = document.querySelector('#mergeNotesList .conversion-note');
    assert.equal(note.dataset.code, 'mergeHeaders');
    assert.equal(note.querySelector('.conversion-note-text').textContent, strings.en['merge.notes.mergeHeaders']);
    assert.deepEqual([...note.querySelectorAll('.conversion-note-examples li')].map(item => item.textContent), ['b.udf']);
    assert.equal(get(document, 'mergeOutput').textContent, 'Downloads as: a-merged.udf');
    assert.equal(get(document, 'mergeStatus').textContent, strings.en['merge.announce'].replace('{count}', 1));
    document.querySelector('[data-set-lang="tr"]').click();
    assert.equal(note.querySelector('.conversion-note-text').textContent, strings.tr['merge.notes.mergeHeaders']);
});

test('starting again empties the list', async () => {
    const page = await loadPage({ app: true });
    const { window, document } = page;
    choose(window, document, [await udf('a.udf', 'A'), await udf('b.udf', 'B')]);
    await mergeNow(page);
    get(document, 'mergeAnother').click();
    assert.deepEqual(names(document), []);
    assert.ok(!visible(get(document, 'mergeResult')));
    assert.ok(get(document, 'mergeBtn').disabled);
    assert.equal(document.activeElement, get(document, 'mergeInput'));
});

test('every merge failure and note has a message in both languages', async () => {
    const { strings, run } = await loadPage({ app: true });
    assert.deepEqual(Object.keys(run('MERGE_FAILURE_KEYS')).sort(), Object.keys(run('MERGE_FAILURES')).sort());
    assert.deepEqual(Object.keys(run('MERGE_FINDING_KEYS')).sort(), [...run('MERGE_FINDING_CODES')].sort());
    for (const key of [...Object.values(run('MERGE_FAILURE_KEYS')), ...Object.values(run('MERGE_FINDING_KEYS'))]) {
        for (const lang of ['tr', 'en']) assert.ok(strings[lang][key], `${lang} ${key}`);
    }
    for (const key of Object.values(run('MERGE_FAILURE_KEYS'))) assert.match(strings.tr[key], /\{name\}/, key);
});

test('files that changed after they were added are all named, and stay in the list', async () => {
    const page = await loadPage({ app: true });
    const { window, document, strings } = page;
    const refuse = async () => { throw Object.assign(new Error('could not be read'), { name: 'NotReadableError' }); };
    const changed = name => ({ name, size: 10, arrayBuffer: refuse, slice: () => ({ arrayBuffer: refuse }) });
    choose(window, document, [changed('dava.udf'), await udf('ek-1.udf', 'Ek 1'), changed('ek-2.udf')]);
    await mergeNow(page);
    assert.equal(get(document, 'mergeErrorText').textContent, strings.tr['merge.error.fileChanged'].replace('{names}', 'dava.udf, ek-2.udf'));
    assert.ok(visible(get(document, 'mergeError')));
    assert.equal(names(document).length, 3);
    assert.ok(!get(document, 'mergeBtn').disabled);
});
