// Reading a workbook as text: what a cell is taken to say, and that no file, however it
// was made, costs more than its limits allow.
const test = require('node:test');
const assert = require('node:assert/strict');

const {readXlsxText} = require('../dist/index.js');
const {writeTemp, xlsxBytes, zipBytes} = require('./support');

/** The text of a workbook made by `xlsxBytes`. */
const read = (sheets, options) => readXlsxText(writeTemp('book.xlsx', xlsxBytes(sheets, options)));

/** A row of cells, each the XML after `<c r="…"`. */
const row = (n, cells) => `<row r="${n}">${Object.entries(cells).map(([column, cell]) => `<c r="${column}${n}"${cell}</c>`).join('')}</row>`;

test('a figure reads as the sheet shows it, not as it is stored', async () => {
    const styles = '<numFmts><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00&quot;/mile&quot;"/></numFmts>'
        + '<cellStyleXfs><xf numFmtId="14"/></cellStyleXfs>'
        + '<cellXfs><xf numFmtId="0"/><xf numFmtId="9"/><xf numFmtId="164"/><xf numFmtId="38"/></cellXfs>';
    const cells = {
        A: '><v>0.30000000000000004</v>',
        B: ' s="1"><v>0.35</v>',
        C: ' s="2"><v>1234.5</v>',
        D: ' s="3"><v>-1200</v>',
        E: ' t="b"><v>1</v>',
        F: '><f>A1-A1</f><v>0</v>',
        G: ' t="str"><f>B1</f><v>as text</v>',
        H: ' t="e"><v>#N/A</v>',
    };
    assert.equal(
        await read({Rates: `<sheetData>${row(1, cells)}</sheetData>`}, {styles}),
        '# Rates\n0.3\t35%\t$1,234.50/mile\t(1,200)\tTRUE\t0\tas text\t#N/A',
    );
});

test('a cell keeps its own format when a table style has another by the same id', async () => {
    const styles = '<numFmts><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>'
        + '<cellXfs><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/></cellXfs>'
        + '<dxfs><dxf><numFmt numFmtId="14" formatCode="0.00%"/></dxf><dxf><numFmt numFmtId="164" formatCode="&quot;$&quot;0"/></dxf></dxfs>';
    assert.equal(
        await read({
            Rates: `<sheetData>${row(1, {
                A: ' s="1"><v>46027</v>',
                B: ' s="2"><v>0.5</v>'
            })}</sheetData>`
        }, {styles}),
        '# Rates\n2026-01-05\t50.0%',
    );
});

test('a date is the day the sheet shows, whatever time zone reads it', async () => {
    const styles = '<cellXfs><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="22"/></cellXfs>';
    const sheet = {Dates: `<sheetData>${row(1, {A: ' s="1"><v>46027</v>', B: ' s="2"><v>46027.75</v>'})}</sheetData>`};
    const here = process.env.TZ;
    try {
        for (const zone of ['America/Los_Angeles', 'Asia/Tokyo']) {
            process.env.TZ = zone;
            assert.equal(await read(sheet, {styles}), '# Dates\n2026-01-05\t2026-01-05 18:00', zone);
        }
        assert.match(await read(sheet, {styles, date1904: true}), /^# Dates\n2030-01-06\t/, 'counted from 1904');
    } finally {
        if (here === undefined) delete process.env.TZ;
        else process.env.TZ = here;
    }
});

test('what is merged over several cells is in each, and an empty merge is left alone', async () => {
    const rows = row(1, {A: ' t="inlineStr"><is><t>Port</t></is>', B: ' t="inlineStr"><is><t>Rates</t></is>'})
        + row(2, {A: ' t="inlineStr"><is><t>Savannah</t></is>', B: '><v>20</v>'})
        + row(3, {B: '><v>40</v>'});
    assert.equal(
        await read({Sheet: `<sheetData>${rows}</sheetData><mergeCells count="3"><mergeCell ref="B1:C1"/><mergeCell ref="A2:A3"/><mergeCell ref="D1:E3"/></mergeCells>`}),
        '# Sheet\nPort\tRates\tRates\nSavannah\t20\nSavannah\t40',
    );
});

test('a cell stays one cell: its runs are joined, and a line break in it does not start a row', async () => {
    const strings = '<si><r><t xml:space="preserve">Long </t></r><r><rPr><b/></rPr><t>Beach</t></r></si>'
        + '<si><t>Savannah &amp;\r\nGA</t></si><si><t>運賃</t><rPh sb="0" eb="2"><t>ウンチン</t></rPh></si><si><t>a_x000D__x005F_x0041_</t></si>';
    const cells = {
        A: ' t="s"><v>0</v>',
        B: ' t="s"><v>1</v>',
        C: ' t="s"><v>2</v>',
        D: ' t="s"><v>3</v>',
        E: ' t="inlineStr"><is><r><t xml:space="preserve">in </t></r><r><t>line</t></r></is>',
    };
    assert.equal(
        await read({Sheet: `<sheetData>${row(1, cells)}</sheetData>`}, {strings}),
        '# Sheet\nLong Beach\tSavannah & GA\t運賃\ta _x0041_\tin line',
    );
});

test('sheets come in the workbook\'s order, less the rows with nothing in them', async () => {
    const one = text => `<sheetData><row r="1"/>${row(4, {B: ` t="inlineStr"><is><t>${text}</t></is>`})}</sheetData>`;
    assert.equal(await read({
        'B &amp; C': one('first'),
        A: one('second'),
        Empty: '<sheetData/>'
    }), '# B & C\n\tfirst\n# A\n\tsecond\n# Empty');
});

test('two kilobytes that merge a whole sheet into one cell are read as that cell', async () => {
    const file = xlsxBytes({Sheet: `<sheetData>${row(1, {A: '><v>1</v>'})}</sheetData><mergeCells><mergeCell ref="A1:XFD1048576"/></mergeCells>`});
    assert.ok(file.length < 2048);
    const text = await readXlsxText(writeTemp('book.xlsx', file));
    assert.equal(text.split('\n').length, 2, 'the heading, and the only row with a value of its own');
});

test('a workbook too large to read in full ends by saying so', async () => {
    const wide = Array.from({length: 4000}, (_, i) => row(i + 1, {XFD: '><v>1</v>'})).join('');
    const file = xlsxBytes({
        Wide: `<sheetData>${wide}</sheetData>`,
        After: `<sheetData>${row(1, {A: '><v>2</v>'})}</sheetData>`
    });
    assert.ok(file.length < 64 * 1024);
    const text = await readXlsxText(writeTemp('book.xlsx', file));
    assert.match(text, /\n\[The workbook is too large to read in full: the rest of it is left out\.]$/);
    assert.ok(text.length < 4 * 1024 * 1024, 'far less than the 64 MB of tabs it asks for');

    const long = `<si><t>${'x'.repeat(30_000)}</t></si>`;
    const everywhere = `<row r="1">${'<c t="s"><v>0</v></c>'.repeat(16_384)}</row>`;
    const repeated = await read({Sheet: `<sheetData>${everywhere}</sheetData>`}, {strings: long});
    assert.ok(repeated.length < 11 * 1024 * 1024, 'one long text in every column is cut short too');
});

test('rows that nothing closes take no longer than their length', {timeout: 30_000}, async () => {
    const text = await read({Sheet: `<sheetData>${'<row>'.repeat(1_000_000)}`});
    assert.equal(text, '# Sheet');
});

test('a file that cannot be read says what is wrong with it', async () => {
    const refusal = contents => readXlsxText(writeTemp('book.xlsx', contents)).then(() => 'it was read', error => error.message);
    assert.match(await refusal('not a workbook'), /damaged, or is not a workbook/);
    assert.match(await refusal(xlsxBytes({Sheet: '<sheetData/>'}).subarray(0, 400)), /damaged, or is not a workbook/);
    assert.match(await refusal(zipBytes({'readme.txt': 'a zip, but no workbook'})), /damaged, or is not a workbook/);
    // A workbook with a password is an OLE file, with the zip encrypted inside.
    assert.match(await refusal(Buffer.from('d0cf11e0a1b11ae1'.padEnd(1024, '0'), 'hex')), /password/);
});
