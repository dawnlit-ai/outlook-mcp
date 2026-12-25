// Text extraction from a PDF on disk. pdf-parse holds a worker open behind the
// parser, so every caller has to destroy it — owning that dance here is the
// point of the function, and the reason a third call site can't get it wrong.
import fs from 'fs';

/**
 * pdf-parse, loaded for the first PDF, as it is most of what this package takes to start.
 * It needs a `DOMMatrix` to load, from a native module some systems have no build of, as
 * Windows on ARM. Only drawing a page uses it, so an empty one will do there.
 */
function pdfParse(): typeof import('pdf-parse') {
    try {
        return require('pdf-parse');
    } catch (error) {
        if ('DOMMatrix' in globalThis) throw error;
        Object.assign(globalThis, {
            DOMMatrix: class DOMMatrix {
            }
        });
        try {
            return require('pdf-parse');
        } finally {
            Reflect.deleteProperty(globalThis, 'DOMMatrix');
        }
    }
}

/**
 * Extract the full text of the PDF at `filePath`, or '' if it has none.
 * pdf-parse closes every page with a `-- 1 of 3 --` marker, so the joined text
 * of a scan is never empty: whether there is anything to read is asked of the
 * pages themselves.
 */
export async function readPdfText(filePath: string): Promise<string> {
    const {PDFParse} = pdfParse();
    const parser = new PDFParse({data: fs.readFileSync(filePath)});
    try {
        const parsed = await parser.getText();
        return parsed.pages.some(page => page.text.trim()) ? parsed.text : '';
    } finally {
        await parser.destroy();
    }
}
