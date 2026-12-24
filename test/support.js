// What the test files share. Not a test itself: the runner takes `*.test.js`.
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const zlib = require('node:zlib');
const {createGmailBridge} = require('@dawnlit/outlook-bridge');

/** Gmail's own bridge, signed in to `email`. A test that calls it stands in for Google in `fetch`. */
function gmailBridge(email) {
    const record = {
        id: '1',
        refreshToken: 'refresh',
        clientId: 'c',
        email,
        scope: 'https://www.googleapis.com/auth/gmail.modify'
    };
    return createGmailBridge({
        appName: 'test',
        client: () => ({clientId: 'c', clientSecret: ''}),
        store: {
            load: () => [record], save() {
            }, remove() {
            }
        },
        open() {
        },
    });
}

/** Every directory `tempPath` made, removed when the test process exits. */
const scratchDirs = [];
process.on('exit', () => {
    for (const dir of scratchDirs) fs.rmSync(dir, {recursive: true, force: true});
});

/** A path for `name` in a fresh directory, which is removed when the test process exits. */
function tempPath(name) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-mcp-test-'));
    scratchDirs.push(dir);
    return path.join(dir, name);
}

/** A file holding `contents`, in a directory of its own. */
function writeTemp(name, contents) {
    const file = tempPath(name);
    fs.writeFileSync(file, contents);
    return file;
}

/**
 * A minimal PDF with one page per entry of `pageTexts`. An empty entry makes a
 * page with nothing to read on it, as a scanned page has.
 */
function pdfBytes(pageTexts) {
    const fontNumber = pageTexts.length * 2 + 3;
    const objects = ['<< /Type /Catalog /Pages 2 0 R >>', ''];
    const kids = [];
    for (const text of pageTexts) {
        const stream = text ? `BT /F1 18 Tf 20 100 Td (${text}) Tj ET` : '';
        const pageNumber = objects.length + 1;
        kids.push(`${pageNumber} 0 R`);
        objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 144] /Contents ${pageNumber + 1} 0 R /Resources << /Font << /F1 ${fontNumber} 0 R >> >> >>`);
        objects.push(`<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`);
    }
    objects[1] = `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${pageTexts.length} >>`;
    objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
    let pdf = '%PDF-1.4\n';
    const offsets = objects.map((object, i) => {
        const offset = pdf.length;
        pdf += `${i + 1} 0 obj\n${object}\nendobj\n`;
        return offset;
    });
    const xref = pdf.length;
    pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
        + offsets.map(offset => `${String(offset).padStart(10, '0')} 00000 n \n`).join('')
        + `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
    return Buffer.from(pdf, 'latin1');
}

/** A zip of `parts`, each a name and its contents. */
function zipBytes(parts) {
    const files = [];
    const directory = [];
    let offset = 0;
    for (const [name, contents] of Object.entries(parts)) {
        const data = zlib.deflateRawSync(contents);
        // What a file's own header and its entry in the directory both hold.
        const about = Buffer.alloc(26);
        about.writeUInt16LE(20, 0);
        about.writeUInt16LE(8, 4);
        about.writeUInt32LE(zlib.crc32(contents), 10);
        about.writeUInt32LE(data.length, 14);
        about.writeUInt32LE(Buffer.byteLength(contents), 18);
        about.writeUInt16LE(Buffer.byteLength(name), 22);
        const where = Buffer.alloc(14);
        where.writeUInt32LE(offset, 10);
        const file = Buffer.concat([Buffer.from('PK\x03\x04'), about, Buffer.from(name), data]);
        files.push(file);
        directory.push(Buffer.from('PK\x01\x02\x14\0'), about, where, Buffer.from(name));
        offset += file.length;
    }
    const end = Buffer.alloc(22);
    end.write('PK\x05\x06');
    end.writeUInt16LE(files.length, 8);
    end.writeUInt16LE(files.length, 10);
    end.writeUInt32LE(Buffer.concat(directory).length, 12);
    end.writeUInt32LE(offset, 16);
    return Buffer.concat([...files, ...directory, end]);
}

/**
 * A minimal .xlsx. `sheets` is each worksheet's XML by the sheet's name, and `strings`
 * and `styles` what the shared strings and the style sheet hold.
 */
function xlsxBytes(sheets, {strings = '', styles = '', date1904 = false} = {}) {
    const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const names = Object.keys(sheets);
    return zipBytes({
        '_rels/.rels': `<Relationships><Relationship Id="r1" Type="${type}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        'xl/workbook.xml': `<workbook xmlns:r="${type}"><workbookPr date1904="${Number(date1904)}"/><sheets>`
            + names.map((name, i) => `<sheet name="${name}" sheetId="${i + 1}" r:id="s${i}"/>`).join('') + '</sheets></workbook>',
        'xl/_rels/workbook.xml.rels': '<Relationships>'
            + names.map((_, i) => `<Relationship Id="s${i}" Type="${type}/worksheet" Target="worksheets/sheet${i}.xml"/>`).join('')
            + `<Relationship Id="t1" Type="${type}/sharedStrings" Target="sharedStrings.xml"/>`
            + `<Relationship Id="t2" Type="${type}/styles" Target="/xl/styles.xml"/></Relationships>`,
        'xl/sharedStrings.xml': `<sst>${strings}</sst>`,
        'xl/styles.xml': `<styleSheet>${styles}</styleSheet>`,
        ...Object.fromEntries(names.map((name, i) => [`xl/worksheets/sheet${i}.xml`, `<worksheet>${sheets[name]}</worksheet>`])),
    });
}

module.exports = {gmailBridge, tempPath, writeTemp, pdfBytes, zipBytes, xlsxBytes};
