// Flattening a workbook on disk to text a model can read, each cell as the sheet shows
// it. Empty cells stay as empty columns on purpose: a figure's meaning is often the
// column it sits under, and collapsing the gaps would silently shift every later value
// left.
//
// The workbook is usually a stranger's attachment, so all that is read of it has a
// limit. Two kilobytes can merge every cell of a sheet into one, and a reader that makes
// room for them all runs out of memory and takes the server down with it.
import fs from 'fs';
import path from 'path';
import { builtInFormat, type NumberFormat, numberFormat } from './numberFormat';
import { attribute, tags, textAt } from './xml';
import { openZip, type ZipReader } from './zip';

/** The most read of the file, once inflated. */
const MAX_BYTES = 128 * 1024 * 1024;

/** The most cells gone through, counting the empty ones a row spans and those a merge covers. */
const MAX_CELLS = 2_000_000;

/** The most text given back. The tools cap what they return well below this. */
const MAX_CHARS = 10 * 1024 * 1024;

/** The most sheets read, and links to other parts followed. */
const MAX_SHEETS = 1_000;
const MAX_LINKS = 10_000;

/** Excel's own limits: columns, the characters in a cell, and cell styles. */
const LAST_COLUMN = 16_384;
const MAX_CELL_CHARS = 32_767;
const MAX_STYLES = 65_536;

const CUT_SHORT = '[The workbook is too large to read in full: the rest of it is left out.]';

/** What is left to spend on a workbook. */
interface Allowance {
    bytes: number;
    cells: number;
    chars: number;
}

/** What a cell needs of the rest of its workbook. */
interface Workbook {
    /** The texts that cells refer to by number. */
    strings: readonly string[];
    /** How each cell style shows a number, by the style's index. */
    formatOf: (style: number) => NumberFormat;
}

/**
 * Every sheet of the workbook at `filePath`, as a `# name` heading and tab-separated
 * rows, less the rows with nothing in them. Figures are as the sheet shows them, 51%
 * rather than 0.51, but for dates, which are YYYY-MM-DD; what is merged over several
 * cells is in each of them; and a line break inside a cell is a space. A workbook too
 * large to read in full ends with a line saying so. Throws for a file that isn't a
 * workbook, or that has a password.
 */
export async function readXlsxText(filePath: string): Promise<string> {
    const zip = openZip(await fs.promises.readFile(filePath));
    const left: Allowance = {bytes: MAX_BYTES, cells: MAX_CELLS, chars: MAX_CHARS};

    const bookPart = (await relationships(zip, '', left)).find(r => r.type.endsWith('/officeDocument'))?.target ?? 'xl/workbook.xml';
    const book = await readPart(zip, bookPart, left);
    if (!book) throw new Error('The file is damaged, or is not a workbook.');
    const related = await relationships(zip, bookPart, left);
    const partOfType = async (type: string): Promise<string> => {
        const target = related.find(r => r.type.endsWith(type))?.target;
        return target ? readPart(zip, target, left) : '';
    };
    const workbook: Workbook = {
        strings: sharedStrings(await partOfType('/sharedStrings')),
        formatOf: cellFormats(await partOfType('/styles'), isDate1904(book)),
    };

    const sheets = worksheets(book, related);
    const lines: string[] = [];
    let cutShort = sheets.length > MAX_SHEETS;
    for (const {name, target} of sheets.slice(0, MAX_SHEETS)) {
        const part = await zip(target, left.bytes);
        if (!part) continue;
        left.bytes -= part.text.length;
        lines.push(`# ${name}`);
        if (!addRows(lines, part.text, workbook, left) || !part.whole) {
            cutShort = true;
            break;
        }
    }
    if (cutShort) lines.push(CUT_SHORT);
    return lines.join('\n');
}

/** A part that is no use without its end; '' when there is none by that name. */
async function readPart(zip: ZipReader, name: string, left: Allowance): Promise<string> {
    const part = await zip(name, left.bytes);
    if (!part) return '';
    if (!part.whole) throw new Error('The workbook is too large to read.');
    left.bytes -= part.text.length;
    return part.text;
}

interface Relationship {
    id: string;
    type: string;
    /** The name of the part it leads to. */
    target: string;
}

/** What a part links to, by its `_rels` file. */
async function relationships(zip: ZipReader, part: string, left: Allowance): Promise<Relationship[]> {
    const dir = path.posix.dirname(part);
    const xml = await readPart(zip, path.posix.join(dir, '_rels', `${path.posix.basename(part)}.rels`), left);
    const found: Relationship[] = [];
    for (const tag of tags(xml)) {
        if (found.length === MAX_LINKS) break;
        const target = tag.name === 'Relationship' ? attribute(tag, 'Target') : undefined;
        if (!target || attribute(tag, 'TargetMode') === 'External') continue;
        found.push({
            id: attribute(tag, 'Id') ?? '',
            type: attribute(tag, 'Type') ?? '',
            target: target.startsWith('/') ? target.slice(1) : path.posix.join(dir, target),
        });
    }
    return found;
}

/** Whether the workbook counts its days from 1904. */
function isDate1904(book: string): boolean {
    for (const tag of tags(book)) {
        if (tag.name === 'workbookPr') return ['1', 'true'].includes(attribute(tag, 'date1904') ?? '');
    }
    return false;
}

/** The sheets that hold cells, in the workbook's order: a chart can be a sheet of its own. */
function worksheets(book: string, related: readonly Relationship[]): { name: string; target: string }[] {
    const targets = new Map(related.filter(r => r.type.endsWith('/worksheet')).map(r => [r.id, r.target]));
    const sheets: { name: string; target: string }[] = [];
    for (const tag of tags(book)) {
        const target = tag.name === 'sheet' ? targets.get(attribute(tag, 'id') ?? '') : undefined;
        if (target) sheets.push({name: attribute(tag, 'name') ?? '', target});
    }
    return sheets;
}

/** Each string's text, all its runs together, less the phonetic guide East Asian text can carry. */
function sharedStrings(xml: string): string[] {
    const strings: string[] = [];
    let text = '';
    let isPhonetic = false;
    for (const tag of tags(xml)) {
        if (tag.name === 'rPh') isPhonetic = !tag.closing && !tag.empty;
        else if (tag.name === 't' && !tag.closing && !tag.empty && !isPhonetic) text += textAt(xml, tag.end);
        else if (tag.name === 'si' && (tag.closing || tag.empty)) {
            strings.push(asOneLine(text));
            text = '';
        }
    }
    return strings;
}

/** How each cell style shows a number, by the style sheet. */
function cellFormats(xml: string, date1904: boolean): Workbook['formatOf'] {
    const custom = new Map<number, string>();
    const styles: number[] = [];
    let isCellStyle = false;
    for (const tag of tags(xml)) {
        if (tag.name === 'cellXfs') {
            // The styles of tables and conditional formatting come next, with formats
            // of their own under the same ids.
            if (tag.closing) break;
            isCellStyle = !tag.empty;
        } else if (tag.closing) continue;
        else if (tag.name === 'numFmt') custom.set(Number(attribute(tag, 'numFmtId')), attribute(tag, 'formatCode') ?? '');
        else if (tag.name === 'xf' && isCellStyle && styles.length < MAX_STYLES) styles.push(Number(attribute(tag, 'numFmtId') ?? 0));
    }
    // A code takes far longer to make sense of than to use, and most cells share a few.
    const formats = new Map<number, NumberFormat>();
    return style => {
        const id = styles[style] ?? 0;
        const format = formats.get(id) ?? numberFormat(custom.get(id) ?? builtInFormat(id), date1904);
        formats.set(id, format);
        return format;
    };
}

/** Add a sheet's rows to `lines`. False when the allowance ran out before the sheet did. */
function addRows(lines: string[], xml: string, workbook: Workbook, left: Allowance): boolean {
    const merges = mergesIn(xml, left);
    let row = 0;
    /** The row's text, by column less one. */
    let cells: string[] = [];
    let column = 0;
    let type = '';
    let style = 0;
    let inlineText = '';
    let isPhonetic = false;

    const put = (text: string): void => {
        if (text && column > 0 && column <= LAST_COLUMN) cells[column - 1] = text;
    };
    const endRow = (): void => {
        if (cells.length > 0) {
            merges.fill(cells, row);
            left.cells -= cells.length;
            const line = toLine(cells, left.chars);
            left.chars -= line.length + 1;
            lines.push(line);
            cells = [];
        }
        column = 0;
    };

    for (const tag of tags(xml)) {
        if (tag.name === 'row') {
            endRow();
            if (left.cells <= 0 || left.chars <= 0) return false;
            if (!tag.closing) row = Number(attribute(tag, 'r')) || row + 1;
        } else if (tag.name === 'c' && !tag.closing) {
            left.cells--;
            column = columnNumber(attribute(tag, 'r') ?? '') || column + 1;
            type = attribute(tag, 't') ?? 'n';
            style = Number(attribute(tag, 's') ?? 0);
            inlineText = '';
        } else if (tag.name === 'v' && !tag.closing) {
            put(shownText(textAt(xml, tag.end), type, style, workbook));
        } else if (tag.name === 'rPh') {
            isPhonetic = !tag.closing && !tag.empty;
        } else if (tag.name === 't' && !tag.closing && !tag.empty && !isPhonetic) {
            inlineText += textAt(xml, tag.end);
        } else if (tag.name === 'is' && tag.closing) {
            put(asOneLine(inlineText));
        } else if (tag.name === 'sheetData' && tag.closing) {
            break;
        }
    }
    endRow();
    return true;
}

/** A row as tab-separated text, less the columns at its end that would take it over `maxChars`. */
function toLine(cells: string[], maxChars: number): string {
    let length = cells.length;
    // forEach passes over the columns that hold nothing.
    cells.forEach(text => {
        length += text.length;
    });
    while (length > maxChars && cells.length > 1) length -= (cells.pop()?.length ?? 0) + 1;
    return cells.join('\t').slice(0, maxChars);
}

/** Cells shown as one, holding what the first of them does. */
interface Merge {
    top: number;
    bottom: number;
    first: number;
    last: number;
    text?: string;
}

/** The merged cells of a sheet, for its rows to be filled from as they are read, top to bottom. */
function mergesIn(xml: string, left: Allowance): { fill(cells: string[], row: number): void } {
    const waiting: Merge[] = [];
    // They are listed after the rows, and most sheets have none.
    const start = xml.indexOf('mergeCells');
    for (const tag of tags(xml, start === -1 ? xml.length : start)) {
        if (left.cells <= 0 || (tag.name === 'mergeCells' && tag.closing)) break;
        const ref = tag.name === 'mergeCell' && /^([A-Z]{1,3})(\d{1,7}):([A-Z]{1,3})(\d{1,7})$/.exec(attribute(tag, 'ref') ?? '');
        if (!ref) continue;
        left.cells--;
        waiting.push({
            top: Number(ref[2]),
            bottom: Number(ref[4]),
            first: columnNumber(ref[1]),
            last: columnNumber(ref[3])
        });
    }
    waiting.sort((a, b) => b.top - a.top);

    let current: Merge[] = [];
    return {
        fill(cells, row) {
            while (waiting.length > 0 && waiting[waiting.length - 1].top <= row) current.push(waiting.pop()!);
            current = current.filter(merge => merge.bottom >= row);
            left.cells -= current.length;
            for (const merge of current) {
                if (merge.top === row) merge.text = cells[merge.first - 1];
                if (merge.text === undefined) continue;
                for (let column = merge.first; column <= merge.last && left.cells > 0; column++, left.cells--) {
                    cells[column - 1] ??= merge.text;
                }
            }
        },
    };
}

/** B12 → 2, and 0 for what names no column. */
function columnNumber(cell: string): number {
    const letters = /^[A-Z]{1,3}(?![A-Z])/.exec(cell)?.[0] ?? '';
    const column = [...letters].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);
    return column <= LAST_COLUMN ? column : 0;
}

/** What a cell shows, from what it holds. */
function shownText(value: string, type: string, style: number, {strings, formatOf}: Workbook): string {
    if (type === 's') return strings[Number(value)] ?? '';
    if (type === 'b') return value === '1' ? 'TRUE' : 'FALSE';
    const n = Number(value);
    if (type === 'n' && value.trim() && Number.isFinite(n)) return formatOf(style)(n).trim();
    // A formula's text, an error such as #N/A, or a date written as one.
    return asOneLine(value);
}

/** A cell's text without the line breaks and tabs that would break up its row, and with `_x000D_`-style escapes read. */
function asOneLine(text: string): string {
    const read = text.includes('_x')
        ? text.replace(/_x([\da-f]{4})_/gi, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)))
        : text;
    const held = read.slice(0, MAX_CELL_CHARS).trim();
    return /[\t\r\n]/.test(held) ? held.split(/[\t\r\n]+/).map(line => line.trim()).filter(Boolean).join(' ') : held;
}
