const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const {execFileSync} = require('node:child_process');

const {extractAttachmentContent} = require('../dist/attachmentContent.js');
const {writeTemp, pdfBytes, xlsxBytes} = require('./support');

test('a plain-text attachment is read verbatim', async () => {
    const result = await extractAttachmentContent(writeTemp('note.txt', 'line one\nline two'));
    assert.deepEqual(result, {type: 'text', format: 'txt', text: 'line one\nline two'});
});

test('a text file in UTF-16, as Excel saves Unicode Text, is read as text', async () => {
    const saved = Buffer.from('\uFEFFPort\t運賃\r\nLax\t900', 'utf16le');
    assert.equal((await extractAttachmentContent(writeTemp('rates.txt', saved))).text, 'Port\t運賃\r\nLax\t900');
    assert.equal((await extractAttachmentContent(writeTemp('rates.csv', saved.swap16()))).text, 'Port\t運賃\r\nLax\t900');
});

test('an HTML attachment is read as text', async () => {
    const result = await extractAttachmentContent(writeTemp('page.html', '<p>Hi</p>'));
    assert.equal(result.type, 'text');
    assert.equal(result.text, '<p>Hi</p>');
});

test('an image comes back as base64 with its mime type', async () => {
    const result = await extractAttachmentContent(writeTemp('photo.png', 'not a real png, just bytes'));
    assert.equal(result.type, 'image');
    assert.equal(result.mimeType, 'image/png');
    assert.equal(result.data, Buffer.from('not a real png, just bytes').toString('base64'));
});

test('an unhandled extension is reported rather than guessed at', async () => {
    const result = await extractAttachmentContent(writeTemp('archive.zip', 'PK...'));
    assert.equal(result.type, 'text');
    assert.equal(result.format, 'zip');
    assert.equal(result.text, '');
    assert.match(result.note, /no text extractor/i);
});

test('a sparse spreadsheet row keeps each value under its own column', async () => {
    const strings = ['Item', 'Small', 'Large', 'Notes', 'Widget', 'on request'].map(text => `<si><t>${text}</t></si>`).join('');
    const rows = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>'
        + '<row r="2"><c r="A2" t="s"><v>4</v></c><c r="D2" t="s"><v>5</v></c></row>';
    const result = await extractAttachmentContent(writeTemp('sheet.xlsx', xlsxBytes({Prices: `<sheetData>${rows}</sheetData>`}, {strings})));
    assert.equal(result.format, 'xlsx');
    assert.equal(result.text, '# Prices\nItem\tSmall\tLarge\tNotes\nWidget\t\t\ton request');
});

test("a PDF's text is read, each page closed by its marker", async () => {
    const result = await extractAttachmentContent(writeTemp('offer.pdf', pdfBytes(['First page', 'Second page'])));
    assert.equal(result.type, 'text');
    assert.equal(result.format, 'pdf');
    assert.match(result.text, /First page\s+-- 1 of 2 --\s+Second page\s+-- 2 of 2 --/);
});

/** What `code` prints, in a process where the PDF library's native module can't load, as on Windows on ARM. */
function withoutNativeModule(code, ...args) {
    const block = `const Module = require('node:module'), load = Module._load;
        Module._load = (name, ...rest) => { if (name.startsWith('@napi-rs/')) throw new Error('no build for this system'); return load(name, ...rest); };`;
    const tools = JSON.stringify(path.join(__dirname, '../dist/index.js'));
    return execFileSync(process.execPath, ['-e', `${block}\nconst tools = require(${tools});\n${code}`, ...args], {
        encoding: 'utf8',
        stdio: ['ignore', 'pipe', 'ignore']
    });
}

test('the tools load where the PDF library cannot, and without it until a PDF is read', () => {
    assert.equal(withoutNativeModule('process.stdout.write(`${tools.OUTLOOK_TOOL_NAMES.length} ${Object.keys(require.cache).some(file => file.includes("pdf-parse"))}`)'), '17 false');
});

test('a PDF is read on a system the library has no native module for', () => {
    const file = writeTemp('offer.pdf', pdfBytes(['First page']));
    assert.match(withoutNativeModule('tools.readPdfText(process.argv[1]).then(text => process.stdout.write(text))', file), /^First page\s+-- 1 of 1 --/);
});

test('a PDF with no text layer is reported as a scan, not returned as its page markers', async () => {
    const result = await extractAttachmentContent(writeTemp('scan.pdf', pdfBytes(['', ''])));
    assert.equal(result.type, 'text');
    assert.equal(result.format, 'pdf');
    assert.equal(result.text, '', 'two bare markers are not text');
    assert.match(result.note, /no text layer/);
});

test('a PDF with one readable page among scanned ones is still read', async () => {
    const result = await extractAttachmentContent(writeTemp('mixed.pdf', pdfBytes(['', 'Signed on page two'])));
    assert.match(result.text, /-- 1 of 2 --\s+Signed on page two/);
    assert.equal(result.note, undefined);
});

test('an image format image blocks cannot carry is reported, not sent', async () => {
    const result = await extractAttachmentContent(writeTemp('scan.tiff', 'II*\u0000 pretend TIFF bytes'));
    assert.equal(result.type, 'text');
    assert.equal(result.format, 'tiff');
    assert.match(result.note, /JPEG, PNG, GIF and WebP only/);
});

test('an image too large for an image block is reported, not read', async () => {
    const result = await extractAttachmentContent(writeTemp('huge.png', Buffer.alloc(8 * 1024 * 1024)));
    assert.equal(result.type, 'text');
    assert.equal(result.data, undefined);
    assert.match(result.note, /open the file at its path/);
});
