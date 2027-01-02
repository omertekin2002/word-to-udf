const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

test('no text can put a character XML forbids into the document', () => {
    const source = fs.readFileSync(path.join(__dirname, '..', 'js', 'utils.js'), 'utf8');
    const { escapeXml, cdata } = vm.runInNewContext(`${source}; ({ escapeXml, cdata })`);
    assert.equal(escapeXml('a\uFFFEb\u0001c\uD800 \u{1F600}'), 'a\uFFFDb\uFFFDc\uFFFD \u{1F600}');
    assert.equal(cdata('a\uFFFFb'), '<![CDATA[a\uFFFDb]]>');
});
