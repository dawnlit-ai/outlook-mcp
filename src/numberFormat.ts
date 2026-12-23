// A number as a spreadsheet shows it. A sheet holds 0.51 where it shows 51%, and 46027
// where it shows a date, so a figure's format is part of what it says.

/** The longest format code Excel takes. */
const MAX_CODE_LENGTH = 255;

export type NumberFormat = (n: number) => string;

/**
 * The formats Excel builds in, which a workbook uses by id without writing them out.
 * The currency ones follow the machine's locale in Excel; they are read as dollars.
 */
const BUILT_IN: Readonly<Record<number, string>> = {
    1: '0',
    2: '0.00',
    3: '#,##0',
    4: '#,##0.00',
    5: '"$"#,##0_);("$"#,##0)',
    6: '"$"#,##0_);[Red]("$"#,##0)',
    7: '"$"#,##0.00_);("$"#,##0.00)',
    8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
    9: '0%',
    10: '0.00%',
    11: '0.00E+00',
    12: '# ?/?',
    13: '# ??/??',
    14: 'mm-dd-yy',
    15: 'd-mmm-yy',
    16: 'd-mmm',
    17: 'mmm-yy',
    18: 'h:mm AM/PM',
    19: 'h:mm:ss AM/PM',
    20: 'h:mm',
    21: 'h:mm:ss',
    22: 'm/d/yy h:mm',
    37: '#,##0_);(#,##0)',
    38: '#,##0_);[Red](#,##0)',
    39: '#,##0.00_);(#,##0.00)',
    40: '#,##0.00_);[Red](#,##0.00)',
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
    45: 'mm:ss',
    46: '[h]:mm:ss',
    47: 'mm:ss.0',
    48: '##0.0E+0',
    49: '@',
};

/** The code of a format Excel builds in. The East Asian dates, whose codes depend on the locale, are read as dates. */
export function builtInFormat(id: number): string {
    return BUILT_IN[id] ?? ((id >= 27 && id <= 36) || (id >= 50 && id <= 58) ? 'yyyy-mm-dd' : 'General');
}

/**
 * How a format code shows numbers: with its currency sign, grouping, decimals, percent
 * and the words around them. Dates come out as YYYY-MM-DD and times as 24-hour HH:MM,
 * which read one way in every locale. Zero is shown as any positive number is, since an
 * accounting format's lone dash reads as no value. `date1904` is for a workbook that
 * counts its days from 1904, as old ones from a Mac do.
 */
export function numberFormat(code: string, date1904: boolean): NumberFormat {
    if (code.length > MAX_CODE_LENGTH) return plain;
    // A `;` inside quotes or brackets doesn't end a section.
    const sections = code.match(/(?:"[^"]*"|\\.|\[[^\]]*\]|[^;"\\[])+|(?<=^|;)(?=;|$)/g) ?? [code];
    const positive = sectionFormat(sections[0], false, date1904);
    if (sections.length === 1) return positive;
    const negative = sectionFormat(sections[1], true, date1904);
    return n => (n < 0 ? negative : positive)(n);
}

/** How one section shows numbers. The negative one shows the sign itself, as a minus or parentheses. */
function sectionFormat(section: string, isNegative: boolean, date1904: boolean): NumberFormat {
    const unsigned = (n: number): number => isNegative ? -n : n;
    // The code less the text it shows.
    const bare = section.replace(/"[^"]*"|\\.|\[[^\]]*\]|[_*]./g, '').replace(/AM\/PM|A\/P/gi, '');
    if (/general/i.test(bare)) {
        const [before, after] = literals(section.replace(/general/i, '\0')).split('\0');
        return n => `${before}${plain(unsigned(n))}${after}`;
    }
    if (/\[(h+|m+|s+)\]/i.test(section)) return n => elapsed(n, /s/i.test(bare));
    if (/[ydhsm]/i.test(bare)) return dateTime(bare, date1904);
    if (!/[0#?]/.test(bare)) {
        // Text alone, such as "Call", shows as it is. A section left empty hides the
        // number, which is shown all the same.
        const shown = literals(section).trim();
        return shown && shown !== '@' ? () => shown : plain;
    }
    // A fraction: the same number in decimal, and plainer.
    if (/[0#?]\s*\/\s*[0#?\d]/.test(bare)) return plain;
    const show = digits(section);
    return n => show(unsigned(n));
}

/** The text a section shows around its number, whose place a NUL marks. */
function literals(section: string): string {
    let shown = '';
    for (let i = 0; i < section.length; i++) {
        const ch = section[i];
        if (ch === '"') {
            const close = section.indexOf('"', i + 1);
            shown += section.slice(i + 1, close < 0 ? undefined : close);
            i = close < 0 ? section.length : close;
        } else if (ch === '\\') {
            shown += section[++i] ?? '';
        } else if (ch === '_' || ch === '*') {
            // Padding as wide as the next character, or a fill: nothing to read.
            i++;
        } else if (ch === '[') {
            const close = section.indexOf(']', i);
            const inner = section.slice(i + 1, close < 0 ? undefined : close);
            // [$€-1809] shows €; [Red], [>=100] and [$-409] show nothing.
            if (inner.startsWith('$')) shown += inner.slice(1).split('-')[0];
            i = close < 0 ? section.length : close;
        } else {
            shown += ch;
        }
    }
    return shown;
}

/** How a section with digit placeholders shows a number, and the text around it. */
function digits(section: string): NumberFormat {
    // The placeholders become one run where the first of them stands; everything
    // else is text shown as it is, the % signs included.
    let pattern = '';
    let marked = '';
    for (let i = 0; i < section.length; i++) {
        const ch = section[i];
        const next = section[i + 1] ?? '';
        if (ch === '"' || ch === '[') {
            const close = section.indexOf(ch === '"' ? '"' : ']', i + 1);
            marked += section.slice(i, close < 0 ? undefined : close + 1);
            i = close < 0 ? section.length : close;
        } else if (ch === '\\' || ch === '_' || ch === '*') {
            marked += ch + next;
            i++;
        } else if (/[0#?]/.test(ch) || (/[.,]/.test(ch) && (pattern || /[0#?]/.test(next))) || (pattern && /e/i.test(ch) && /[+-]/.test(next))) {
            if (!pattern) marked += '\0';
            pattern += ch;
            if (/e/i.test(ch)) pattern += section[++i];
        } else {
            marked += ch;
        }
    }
    const [before, after = ''] = literals(marked).split('\0');
    const percents = (before + after).split('%').length - 1;
    const thousands = /[0#?](,+)(?![0#?])/.exec(pattern)?.[1].length ?? 0;
    const decimals = Math.min(/\.([0#?]*)/.exec(pattern)?.[1].length ?? 0, 100);
    const isScientific = /E[+-]/i.test(pattern);
    const isGrouped = /[0#?],+[0#?]/.test(pattern);
    return n => {
        const scaled = Math.abs(n) * 100 ** percents / 1000 ** thousands;
        const [whole, fraction] = isScientific
            ? [scaled.toExponential(decimals).toUpperCase()]
            : fixed(scaled, decimals).split('.');
        const grouped = isGrouped ? whole.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : whole;
        return `${n < 0 ? '-' : ''}${before}${grouped}${fraction === undefined ? '' : `.${fraction}`}${after}`;
    };
}

/** Rounded in decimal, not binary: 1.005 to two places is 1.01, as the sheet shows it. */
function fixed(value: number, decimals: number): string {
    const rounded = Number(`${Math.round(Number(`${value}e${decimals}`))}e-${decimals}`);
    return (Number.isFinite(rounded) ? rounded : value).toFixed(decimals);
}

/** A number with the float noise off it: 0.30000000000000004 is 0.3. */
function plain(n: number): string {
    return String(Number(n.toPrecision(15)));
}

function dateTime(code: string, date1904: boolean): NumberFormat {
    const hasTime = /[hs]/i.test(code);
    // m is minutes beside h or s, and months otherwise.
    const hasDate = /[yd]/i.test(code) || !hasTime;
    const timeEnd = /s/i.test(code) ? 19 : 16;
    return n => {
        // Excel counts 1900 as a leap year, so its days after February 1900 are one ahead.
        const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, n < 61 ? 31 : 30);
        const at = new Date(epoch + Math.round(n * 86_400) * 1000);
        // Past the dates a Date holds, where Excel shows ####.
        if (Number.isNaN(at.getTime())) return plain(n);
        const iso = at.toISOString();
        return [hasDate ? iso.slice(0, 10) : '', hasTime ? iso.slice(11, timeEnd) : ''].filter(Boolean).join(' ');
    };
}

/** [h]:mm — a length of time, which runs past 24 hours. */
function elapsed(days: number, withSeconds: boolean): string {
    const total = Math.round(Math.abs(days) * 86_400);
    const pad = (n: number): string => String(n).padStart(2, '0');
    const clock = `${Math.floor(total / 3600)}:${pad(Math.floor(total / 60) % 60)}${withSeconds ? `:${pad(total % 60)}` : ''}`;
    return days < 0 ? `-${clock}` : clock;
}
